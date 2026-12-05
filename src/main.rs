//! Comparaison de fichiers par hash entre deux dossiers (version Rust).
//!
//! Optimisations par rapport à la version Python :
//! - hash parallèle (rayon) ;
//! - pré-filtre par taille : un fichier dont la taille n'existe pas de l'autre
//!   côté ne peut pas être commun, il n'est donc pas lu (désactivable avec --full) ;
//! - gros buffers de lecture, blake3 disponible (défaut).

use anyhow::{bail, Context, Result};
use clap::{Parser, ValueEnum};
use comfy_table::{presets::UTF8_FULL, Table};
use indicatif::{ProgressBar, ProgressStyle};
use rayon::prelude::*;
use rust_xlsxwriter::Workbook;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fs::File;
use std::io::{Read, Seek, SeekFrom, Write};
use std::path::{Path, PathBuf};
use walkdir::WalkDir;

#[derive(Copy, Clone, ValueEnum)]
enum Algo {
    Blake3,
    Md5,
    Sha1,
    Sha256,
}

#[derive(Parser)]
#[command(
    about = "Compare les fichiers de deux dossiers en utilisant leurs hash.",
    args_conflicts_with_subcommands = true
)]
struct Cli {
    #[command(subcommand)]
    cmd: Option<Cmd>,
    #[command(flatten)]
    args: Args,
}

#[derive(clap::Subcommand)]
enum Cmd {
    /// Hash un dossier et écrit la liste (à lancer sur chaque machine)
    Scan {
        /// Dossier à scanner
        dir: PathBuf,
        /// Fichier de liste de sortie (ex: source.hashes)
        #[arg(short, long)]
        output: PathBuf,
        #[arg(short, long, value_enum, default_value = "blake3")]
        algorithm: Algo,
        #[arg(long)]
        cache: Option<PathBuf>,
        #[arg(short = 'j', long, default_value_t = 4)]
        jobs: usize,
    },
    /// Compare deux listes produites par `scan` (instantané)
    Diff {
        /// Liste du dossier 1 (« source »)
        source: PathBuf,
        /// Liste du dossier 2 (« destination »)
        destination: PathBuf,
        #[arg(short, long)]
        output: Option<PathBuf>,
    },
}

#[derive(clap::Args)]
struct Args {
    /// Premier dossier à comparer
    directory1: Option<PathBuf>,
    /// Deuxième dossier à comparer
    directory2: Option<PathBuf>,
    /// Algorithme de hash
    #[arg(short, long, value_enum, default_value = "blake3")]
    algorithm: Algo,
    /// Fichier Excel de sortie (défaut: comparaison_hash_YYYYMMDD_HHMMSS.xlsx)
    #[arg(short, long)]
    output: Option<PathBuf>,
    /// Hasher aussi les fichiers dont la taille est unique (hash visible pour tous, plus lent)
    #[arg(long)]
    full: bool,
    /// Fichier de cache des hash (clé: chemin+taille+mtime); accélère les relances
    #[arg(long)]
    cache: Option<PathBuf>,
    /// Nombre de threads de hash (défaut: 4; sur NFS/disques durs, plus = plus lent)
    #[arg(short = 'j', long)]
    jobs: Option<usize>,
}

struct Entry {
    rel: PathBuf,
    abs: PathBuf,
    size: u64,
    mtime: u128,
}

const QUICK_MIN: u64 = 256 * 1024;
const QUICK_CHUNK: u64 = 64 * 1024;

fn list_files(dir: &Path) -> Vec<Entry> {
    WalkDir::new(dir)
        .into_iter()
        .filter_map(|e| match e {
            Ok(e) => Some(e),
            Err(err) => {
                eprintln!("Erreur de parcours: {err}");
                None
            }
        })
        .filter(|e| e.file_type().is_file())
        .filter_map(|e| {
            let md = e.metadata().ok()?;
            let size = md.len();
            let mtime = md
                .modified()
                .ok()
                .and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok())
                .map(|d| d.as_nanos())
                .unwrap_or(0);
            let abs = e.path().to_path_buf();
            let rel = abs.strip_prefix(dir).ok()?.to_path_buf();
            Some(Entry { rel, abs, size, mtime })
        })
        .collect()
}

fn hash_file(path: &Path, algo: Algo, pb: &ProgressBar) -> std::io::Result<String> {
    use md5::Digest;
    let mut f = File::open(path)?;
    let mut buf = vec![0u8; 4 << 20];

    macro_rules! run {
        ($h:expr) => {{
            let mut h = $h;
            loop {
                let n = f.read(&mut buf)?;
                if n == 0 {
                    break;
                }
                h.update(&buf[..n]);
                pb.inc(n as u64);
            }
            hex::encode(h.finalize())
        }};
    }

    Ok(match algo {
        Algo::Blake3 => {
            let mut h = blake3::Hasher::new();
            loop {
                let n = f.read(&mut buf)?;
                if n == 0 {
                    break;
                }
                h.update(&buf[..n]);
                pb.inc(n as u64);
            }
            h.finalize().to_hex().to_string()
        }
        Algo::Md5 => run!(md5::Md5::new()),
        Algo::Sha1 => run!(sha1::Sha1::new()),
        Algo::Sha256 => run!(sha2::Sha256::new()),
    })
}

/// Hash rapide: début + fin du fichier (128 Ko lus au plus).
fn quick_hash(path: &Path, size: u64) -> std::io::Result<[u8; 32]> {
    let mut f = File::open(path)?;
    let mut h = blake3::Hasher::new();
    let mut buf = vec![0u8; QUICK_CHUNK as usize];
    f.read_exact(&mut buf)?;
    h.update(&buf);
    f.seek(SeekFrom::Start(size - QUICK_CHUNK))?;
    f.read_exact(&mut buf)?;
    h.update(&buf);
    Ok(*h.finalize().as_bytes())
}

type Cache = HashMap<PathBuf, (u64, u128, String)>;

fn algo_name(a: Algo) -> &'static str {
    match a {
        Algo::Blake3 => "blake3",
        Algo::Md5 => "md5",
        Algo::Sha1 => "sha1",
        Algo::Sha256 => "sha256",
    }
}

fn load_cache(path: &Path, algo: Algo) -> Cache {
    let mut m = Cache::new();
    if let Ok(txt) = std::fs::read_to_string(path) {
        for l in txt.lines() {
            let p: Vec<&str> = l.splitn(5, '\t').collect();
            if p.len() == 5 && p[0] == algo_name(algo) {
                if let (Ok(sz), Ok(mt)) = (p[1].parse(), p[2].parse()) {
                    m.insert(PathBuf::from(p[3]), (sz, mt, p[4].to_string()));
                }
            }
        }
    }
    m
}

fn save_cache(path: &Path, algo: Algo, cache: &Cache) -> std::io::Result<()> {
    let mut f = std::io::BufWriter::new(File::create(path)?);
    for (p, (sz, mt, h)) in cache {
        let ps = p.to_string_lossy();
        if !ps.contains(['\t', '\n']) {
            writeln!(f, "{}\t{sz}\t{mt}\t{ps}\t{h}", algo_name(algo))?;
        }
    }
    Ok(())
}

/// Retourne, pour chaque dossier, {hash: [chemins relatifs]} des fichiers candidats.
fn resolve(
    files: [&[Entry]; 2],
    algo: Algo,
    full: bool,
    cache_path: Option<&Path>,
) -> [BTreeMap<String, Vec<PathBuf>>; 2] {
    let all: Vec<(usize, &Entry)> = (0..2).flat_map(|s| files[s].iter().map(move |e| (s, e))).collect();

    // Étape 1: filtre par taille
    let mut cand = all;
    if !full {
        let sizes: [HashSet<u64>; 2] = [0, 1].map(|s| files[s].iter().map(|e| e.size).collect());
        cand.retain(|(s, e)| sizes[1 - s].contains(&e.size));

        // Étape 2: hash rapide (début+fin) pour les gros fichiers
        let (small, big): (Vec<_>, Vec<_>) = cand.into_iter().partition(|(_, e)| e.size <= QUICK_MIN);
        let pb = ProgressBar::new(big.len() as u64);
        pb.set_style(ProgressStyle::with_template("{msg} [{bar:40.cyan/blue}] {pos}/{len}").unwrap());
        pb.set_message("Pré-hash (début/fin)");
        let quick: Vec<Option<[u8; 32]>> = big
            .par_iter()
            .map(|(_, e)| {
                let r = quick_hash(&e.abs, e.size);
                pb.inc(1);
                r.map_err(|err| eprintln!("Erreur lecture {}: {err}", e.abs.display())).ok()
            })
            .collect();
        pb.finish_and_clear();
        let mut seen: HashMap<(u64, [u8; 32]), [bool; 2]> = HashMap::new();
        for ((s, e), q) in big.iter().zip(&quick) {
            if let Some(q) = q {
                seen.entry((e.size, *q)).or_default()[*s] = true;
            }
        }
        cand = small;
        for ((s, e), q) in big.into_iter().zip(quick) {
            if let Some(q) = q {
                if seen[&(e.size, q)] == [true, true] {
                    cand.push((s, e));
                }
            }
        }
    }
    println!("{} fichiers à hasher entièrement", cand.len());
    let mut out = [BTreeMap::new(), BTreeMap::new()];
    for (s, e, h) in full_hash(cand, algo, cache_path) {
        out[s].entry(h).or_insert_with(Vec::new).push(e.rel.clone());
    }
    out
}

/// Hash complet (cache, pool unique, gros fichiers d'abord).
fn full_hash<'a>(
    cand: Vec<(usize, &'a Entry)>,
    algo: Algo,
    cache_path: Option<&Path>,
) -> Vec<(usize, &'a Entry, String)> {
    let cache = std::sync::Arc::new(std::sync::Mutex::new(
        cache_path.map(|p| load_cache(p, algo)).unwrap_or_default(),
    ));
    if let Some(p) = cache_path {
        let (c, p) = (cache.clone(), p.to_path_buf());
        let _ = ctrlc::set_handler(move || {
            if let Ok(c) = c.lock() {
                let _ = save_cache(&p, algo, &c);
                eprintln!("\nInterrompu: cache sauvegardé ({} entrées)", c.len());
            }
            std::process::exit(130);
        });
    }
    let mut results: Vec<(usize, &Entry, String)> = Vec::new();
    let mut todo: Vec<(usize, &Entry)> = Vec::new();
    for (s, e) in cand {
        let hit = cache.lock().unwrap().get(&e.abs).cloned();
        match hit {
            Some((sz, mt, h)) if sz == e.size && mt == e.mtime => results.push((s, e, h)),
            _ => todo.push((s, e)),
        }
    }
    if !results.is_empty() {
        println!("{} hash lus depuis le cache", results.len());
    }
    todo.sort_by(|a, b| b.1.size.cmp(&a.1.size));
    let total: u64 = todo.iter().map(|(_, e)| e.size).sum();
    let pb = ProgressBar::new(total);
    pb.set_style(
        ProgressStyle::with_template(
            "{spinner} Hash [{bar:40.cyan/blue}] {bytes}/{total_bytes} {bytes_per_sec} (reste {eta})",
        )
        .unwrap(),
    );
    let fresh: Vec<(usize, &Entry, String)> = todo
        .par_iter()
        .filter_map(|(s, e)| match hash_file(&e.abs, algo, &pb) {
            Ok(h) => {
                if cache_path.is_some() {
                    cache.lock().unwrap().insert(e.abs.clone(), (e.size, e.mtime, h.clone()));
                }
                Some((*s, *e, h))
            }
            Err(err) => {
                eprintln!("Erreur lors de la lecture de {}: {err}", e.abs.display());
                None
            }
        })
        .collect();
    pb.finish_and_clear();

    if let Some(p) = cache_path {
        if let Err(err) = save_cache(p, algo, &cache.lock().unwrap()) {
            eprintln!("Impossible d'écrire le cache: {err}");
        }
    }
    results.into_iter().chain(fresh).collect()
}

struct Row1 {
    hash: String,
    file: String,
}
struct Both {
    hash: String,
    f1: String,
    f2: String,
}

fn short(h: &str) -> String {
    if h.is_empty() {
        "-".into()
    } else {
        format!("{}...", &h[..h.len().min(16)])
    }
}

fn dir_name(p: &Path) -> String {
    p.canonicalize()
        .ok()
        .and_then(|c| c.file_name().map(|n| n.to_string_lossy().into_owned()))
        .unwrap_or_else(|| p.display().to_string())
}

fn clean_sheet_name(name: &str) -> String {
    name.chars()
        .map(|c| if "\\/?*[]:".contains(c) { '_' } else { c })
        .take(31)
        .collect()
}

fn print_list(title: &str, rows: &[Row1]) {
    if rows.is_empty() {
        return;
    }
    let mut t = Table::new();
    t.load_preset(UTF8_FULL).set_header(["Hash", "Fichier"]);
    for r in rows.iter().take(50) {
        t.add_row([short(&r.hash), r.file.clone()]);
    }
    if rows.len() > 50 {
        t.add_row(["...".to_string(), format!("({} autres fichiers)", rows.len() - 50)]);
    }
    println!("\n{title}\n{t}");
}

fn report(
    name1: &str,
    name2: &str,
    n1: usize,
    n2: usize,
    h1: &BTreeMap<String, Vec<PathBuf>>,
    h2: &BTreeMap<String, Vec<PathBuf>>,
    unhashed1: Vec<PathBuf>,
    unhashed2: Vec<PathBuf>,
    output: Option<PathBuf>,
) -> Result<()> {
    let mut only1: Vec<Row1> = Vec::new();
    let mut only2: Vec<Row1> = Vec::new();
    let mut both: Vec<Both> = Vec::new();

    for (h, paths) in h1 {
        match h2.get(h) {
            Some(p2) => {
                for a in paths {
                    for b in p2 {
                        both.push(Both {
                            hash: h.clone(),
                            f1: a.display().to_string(),
                            f2: b.display().to_string(),
                        });
                    }
                }
            }
            None => only1.extend(paths.iter().map(|p| Row1 { hash: h.clone(), file: p.display().to_string() })),
        }
    }
    for (h, paths) in h2 {
        if !h1.contains_key(h) {
            only2.extend(paths.iter().map(|p| Row1 { hash: h.clone(), file: p.display().to_string() }));
        }
    }
    only1.extend(unhashed1.iter().map(|p| Row1 { hash: String::new(), file: p.display().to_string() }));
    only2.extend(unhashed2.iter().map(|p| Row1 { hash: String::new(), file: p.display().to_string() }));
    both.sort_by(|a, b| a.f1.cmp(&b.f1));
    only1.sort_by(|a, b| a.file.cmp(&b.file));
    only2.sort_by(|a, b| a.file.cmp(&b.file));

    let common: HashSet<&String> = h1.keys().filter(|k| h2.contains_key(*k)).collect();

    // Affichage
    println!("\n== Statistiques ==");
    println!("Fichiers dossier 1: {}", n1);
    println!("Fichiers dossier 2: {}", n2);
    println!("Hash communs: {}", common.len());
    println!("Fichiers identiques (paires): {}", both.len());
    println!("Uniquement dans {name1}: {}", only1.len());
    println!("Uniquement dans {name2}: {}", only2.len());

    if !both.is_empty() {
        let mut t = Table::new();
        t.load_preset(UTF8_FULL)
            .set_header(["Hash".to_string(), format!("Fichier dans {name1}"), format!("Fichier dans {name2}")]);
        for r in both.iter().take(50) {
            t.add_row([short(&r.hash), r.f1.clone(), r.f2.clone()]);
        }
        if both.len() > 50 {
            t.add_row(["...".to_string(), format!("({} autres fichiers)", both.len() - 50), String::new()]);
        }
        println!("\nFichiers identiques (même hash)\n{t}");
    }
    print_list(&format!("Fichiers uniquement dans {name1}"), &only1);
    print_list(&format!("Fichiers uniquement dans {name2}"), &only2);

    // Export Excel
    let output = output.unwrap_or_else(|| {
        PathBuf::from(format!("comparaison_hash_{}.xlsx", chrono::Local::now().format("%Y%m%d_%H%M%S")))
    });
    let mut wb = Workbook::new();

    let ws = wb.add_worksheet().set_name("Statistiques")?;
    let stats: [(&str, u64); 6] = [
        ("total_files_dir1", n1 as u64),
        ("total_files_dir2", n2 as u64),
        ("common_hashes", common.len() as u64),
        ("files_in_both_count", both.len() as u64),
        ("only_in_dir1", only1.len() as u64),
        ("only_in_dir2", only2.len() as u64),
    ];
    for (i, (k, v)) in stats.iter().enumerate() {
        ws.write(0, i as u16, *k)?;
        ws.write(1, i as u16, *v as f64)?;
    }

    if !both.is_empty() {
        let ws = wb.add_worksheet().set_name("Fichiers Identiques")?;
        for (c, h) in ["hash", "fichier_dossier1", "fichier_dossier2", "dossier1", "dossier2"].iter().enumerate() {
            ws.write(0, c as u16, *h)?;
        }
        for (i, r) in both.iter().enumerate() {
            let row = i as u32 + 1;
            ws.write(row, 0, &r.hash)?;
            ws.write(row, 1, &r.f1)?;
            ws.write(row, 2, &r.f2)?;
            ws.write(row, 3, name1)?;
            ws.write(row, 4, name2)?;
        }
    }
    for (rows, name) in [(&only1, name1), (&only2, name2)] {
        if rows.is_empty() {
            continue;
        }
        let ws = wb.add_worksheet().set_name(clean_sheet_name(&format!("Uniquement {name}")))?;
        for (c, h) in ["hash", "fichier", "dossier"].iter().enumerate() {
            ws.write(0, c as u16, *h)?;
        }
        for (i, r) in rows.iter().enumerate() {
            let row = i as u32 + 1;
            ws.write(row, 0, &r.hash)?;
            ws.write(row, 1, &r.file)?;
            ws.write(row, 2, name)?;
        }
    }
    wb.save(&output).with_context(|| format!("écriture de {}", output.display()))?;
    println!("\n✓ Résultats exportés vers: {}", output.display());

    Ok(())
}

fn esc(p: &str) -> String {
    p.replace('\\', "\\\\").replace('\t', "\\t").replace('\n', "\\n")
}
fn unesc(p: &str) -> String {
    let mut o = String::new();
    let mut it = p.chars();
    while let Some(c) = it.next() {
        if c == '\\' {
            match it.next() {
                Some('t') => o.push('\t'),
                Some('n') => o.push('\n'),
                Some(x) => o.push(x),
                None => {}
            }
        } else {
            o.push(c);
        }
    }
    o
}

/// Hash tous les fichiers d'un dossier et écrit la liste dans `output`.
fn scan(dir: &Path, output: &Path, algo: Algo, cache: Option<&Path>) -> Result<()> {
    if !dir.is_dir() {
        bail!("'{}' n'est pas un dossier.", dir.display());
    }
    println!("Scan de {} (algo {})", dir.display(), algo_name(algo));
    let files = list_files(dir);
    println!("{} fichiers", files.len());
    let cand: Vec<(usize, &Entry)> = files.iter().map(|e| (0, e)).collect();
    let mut res = full_hash(cand, algo, cache);
    res.sort_by(|a, b| a.1.rel.cmp(&b.1.rel));
    let mut f = std::io::BufWriter::new(File::create(output)?);
    writeln!(f, "#hash_compare v1\talgo={}", algo_name(algo))?;
    for (_, e, h) in &res {
        writeln!(f, "{h}\t{}\t{}", e.size, esc(&e.rel.to_string_lossy()))?;
    }
    f.flush()?;
    if res.len() < files.len() {
        eprintln!("Attention: {} fichiers illisibles ignorés", files.len() - res.len());
    }
    println!("✓ {} hash écrits dans {}", res.len(), output.display());
    Ok(())
}

fn read_list(path: &Path) -> Result<(String, BTreeMap<String, Vec<PathBuf>>, usize)> {
    let txt = std::fs::read_to_string(path).with_context(|| format!("lecture de {}", path.display()))?;
    let mut lines = txt.lines();
    let algo = lines
        .next()
        .and_then(|l| l.strip_prefix("#hash_compare v1\talgo="))
        .with_context(|| format!("{} n'est pas une liste produite par `scan`", path.display()))?
        .to_string();
    let mut map: BTreeMap<String, Vec<PathBuf>> = BTreeMap::new();
    let mut n = 0;
    for l in lines {
        let p: Vec<&str> = l.splitn(3, '\t').collect();
        if p.len() == 3 {
            map.entry(p[0].to_string()).or_default().push(PathBuf::from(unesc(p[2])));
            n += 1;
        }
    }
    Ok((algo, map, n))
}

fn diff(source: &Path, dest: &Path, output: Option<PathBuf>) -> Result<()> {
    let (a1, h1, n1) = read_list(source)?;
    let (a2, h2, n2) = read_list(dest)?;
    if a1 != a2 {
        bail!("Algorithmes différents: {a1} (source) et {a2} (destination). Refaites le scan avec le même -a.");
    }
    report("source", "destination", n1, n2, &h1, &h2, vec![], vec![], output)
}

fn main() -> Result<()> {
    let cli = Cli::parse();
    match cli.cmd {
        Some(Cmd::Scan { dir, output, algorithm, cache, jobs }) => {
            rayon::ThreadPoolBuilder::new().num_threads(jobs).build_global()?;
            return scan(&dir, &output, algorithm, cache.as_deref());
        }
        Some(Cmd::Diff { source, destination, output }) => return diff(&source, &destination, output),
        None => {}
    }
    let mut args = cli.args;
    let (Some(d1), Some(d2)) = (args.directory1.take(), args.directory2.take()) else {
        bail!("Usage: hash_compare <dossier1> <dossier2> | scan <dossier> -o <liste> | diff <source> <destination>");
    };
    args.directory1 = Some(d1);
    args.directory2 = Some(d2);
    let (dir1, dir2) = (args.directory1.clone().unwrap(), args.directory2.clone().unwrap());
    for d in [&dir1, &dir2] {
        if !d.exists() {
            bail!("Le dossier '{}' n'existe pas.", d.display());
        }
        if !d.is_dir() {
            bail!("'{}' n'est pas un dossier.", d.display());
        }
    }

    let threads = args.jobs.unwrap_or_else(|| {
        4
    });
    rayon::ThreadPoolBuilder::new().num_threads(threads).build_global()?;

    let name1 = dir_name(&dir1);
    let name2 = dir_name(&dir2);

    println!("Comparaison des dossiers:");
    println!("  Dossier 1: {}", dir1.display());
    println!("  Dossier 2: {}", dir2.display());
    println!("  Threads: {threads}{}\n", if args.full { " (mode --full)" } else { "" });

    // Parcours des deux dossiers en parallèle
    let (files1, files2) = rayon::join(|| list_files(&dir1), || list_files(&dir2));
    println!("{} fichiers dans le dossier 1, {} dans le dossier 2", files1.len(), files2.len());

    let [h1, h2] = resolve([&files1, &files2], args.algorithm, args.full, args.cache.as_deref());

    // Fichiers non hashés = forcément uniques à leur dossier
    let hashed1: HashSet<&PathBuf> = h1.values().flatten().collect();
    let hashed2: HashSet<&PathBuf> = h2.values().flatten().collect();
    let unhashed = |files: &[Entry], hashed: &HashSet<&PathBuf>| -> Vec<PathBuf> {
        files.iter().filter(|e| !hashed.contains(&e.rel)).map(|e| e.rel.clone()).collect()
    };
    let (u1, u2) = (unhashed(&files1, &hashed1), unhashed(&files2, &hashed2));
    report(&name1, &name2, files1.len(), files2.len(), &h1, &h2, u1, u2, args.output)
}

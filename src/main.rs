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
use indicatif::{ParallelProgressIterator, ProgressBar, ProgressStyle};
use rayon::prelude::*;
use rust_xlsxwriter::Workbook;
use std::collections::{BTreeMap, HashSet};
use std::fs::File;
use std::io::Read;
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
#[command(about = "Compare les fichiers de deux dossiers en utilisant leurs hash.")]
struct Args {
    /// Premier dossier à comparer
    directory1: PathBuf,
    /// Deuxième dossier à comparer
    directory2: PathBuf,
    /// Algorithme de hash
    #[arg(short, long, value_enum, default_value = "blake3")]
    algorithm: Algo,
    /// Fichier Excel de sortie (défaut: comparaison_hash_YYYYMMDD_HHMMSS.xlsx)
    #[arg(short, long)]
    output: Option<PathBuf>,
    /// Hasher aussi les fichiers dont la taille est unique (hash visible pour tous, plus lent)
    #[arg(long)]
    full: bool,
    /// Nombre de threads de hash (défaut: 2x les cœurs, utile sur NFS)
    #[arg(short = 'j', long)]
    jobs: Option<usize>,
}

struct Entry {
    rel: PathBuf,
    abs: PathBuf,
    size: u64,
}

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
            let size = e.metadata().ok()?.len();
            let abs = e.path().to_path_buf();
            let rel = abs.strip_prefix(dir).ok()?.to_path_buf();
            Some(Entry { rel, abs, size })
        })
        .collect()
}

fn hash_file(path: &Path, algo: Algo) -> std::io::Result<String> {
    use md5::Digest;
    let mut f = File::open(path)?;
    let mut buf = vec![0u8; 1 << 20];

    macro_rules! run {
        ($h:expr) => {{
            let mut h = $h;
            loop {
                let n = f.read(&mut buf)?;
                if n == 0 {
                    break;
                }
                h.update(&buf[..n]);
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
            }
            h.finalize().to_hex().to_string()
        }
        Algo::Md5 => run!(md5::Md5::new()),
        Algo::Sha1 => run!(sha1::Sha1::new()),
        Algo::Sha256 => run!(sha2::Sha256::new()),
    })
}

/// Hash les entrées en parallèle, retourne {hash: [chemins relatifs]}.
fn hash_entries(entries: &[&Entry], algo: Algo, label: &str) -> BTreeMap<String, Vec<PathBuf>> {
    let pb = ProgressBar::new(entries.len() as u64);
    pb.set_style(
        ProgressStyle::with_template("{spinner} {msg} [{bar:40.cyan/blue}] {pos}/{len} ({eta})")
            .unwrap(),
    );
    pb.set_message(label.to_string());

    let hashed: Vec<(String, PathBuf)> = entries
        .par_iter()
        .progress_with(pb)
        .filter_map(|e| match hash_file(&e.abs, algo) {
            Ok(h) => Some((h, e.rel.clone())),
            Err(err) => {
                eprintln!("Erreur lors de la lecture de {}: {err}", e.abs.display());
                None
            }
        })
        .collect();

    let mut map: BTreeMap<String, Vec<PathBuf>> = BTreeMap::new();
    for (h, p) in hashed {
        map.entry(h).or_default().push(p);
    }
    map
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

fn main() -> Result<()> {
    let args = Args::parse();
    for d in [&args.directory1, &args.directory2] {
        if !d.exists() {
            bail!("Le dossier '{}' n'existe pas.", d.display());
        }
        if !d.is_dir() {
            bail!("'{}' n'est pas un dossier.", d.display());
        }
    }

    let threads = args.jobs.unwrap_or_else(|| {
        std::thread::available_parallelism().map(|n| n.get() * 2).unwrap_or(8)
    });
    rayon::ThreadPoolBuilder::new().num_threads(threads).build_global()?;

    let name1 = dir_name(&args.directory1);
    let name2 = dir_name(&args.directory2);

    println!("Comparaison des dossiers:");
    println!("  Dossier 1: {}", args.directory1.display());
    println!("  Dossier 2: {}", args.directory2.display());
    println!("  Threads: {threads}{}\n", if args.full { " (mode --full)" } else { "" });

    // Parcours des deux dossiers en parallèle
    let (files1, files2) = rayon::join(|| list_files(&args.directory1), || list_files(&args.directory2));
    println!("{} fichiers dans le dossier 1, {} dans le dossier 2", files1.len(), files2.len());

    // Pré-filtre par taille
    let sizes1: HashSet<u64> = files1.iter().map(|e| e.size).collect();
    let sizes2: HashSet<u64> = files2.iter().map(|e| e.size).collect();
    let keep = |e: &&Entry, other: &HashSet<u64>| args.full || other.contains(&e.size);
    let to_hash1: Vec<&Entry> = files1.iter().filter(|e| keep(e, &sizes2)).collect();
    let to_hash2: Vec<&Entry> = files2.iter().filter(|e| keep(e, &sizes1)).collect();
    let skipped = files1.len() + files2.len() - to_hash1.len() - to_hash2.len();
    if skipped > 0 {
        println!("{skipped} fichiers ignorés pour le hash (taille unique)");
    }

    let h1 = hash_entries(&to_hash1, args.algorithm, &format!("Hash {name1}"));
    let h2 = hash_entries(&to_hash2, args.algorithm, &format!("Hash {name2}"));

    // Fichiers non hashés = forcément uniques à leur dossier
    let hashed1: HashSet<&PathBuf> = h1.values().flatten().collect();
    let hashed2: HashSet<&PathBuf> = h2.values().flatten().collect();

    let mut only1: Vec<Row1> = Vec::new();
    let mut only2: Vec<Row1> = Vec::new();
    let mut both: Vec<Both> = Vec::new();

    for (h, paths) in &h1 {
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
    for (h, paths) in &h2 {
        if !h1.contains_key(h) {
            only2.extend(paths.iter().map(|p| Row1 { hash: h.clone(), file: p.display().to_string() }));
        }
    }
    only1.extend(files1.iter().filter(|e| !hashed1.contains(&e.rel) && !keep(&e, &sizes2)).map(|e| Row1 {
        hash: String::new(),
        file: e.rel.display().to_string(),
    }));
    only2.extend(files2.iter().filter(|e| !hashed2.contains(&e.rel) && !keep(&e, &sizes1)).map(|e| Row1 {
        hash: String::new(),
        file: e.rel.display().to_string(),
    }));
    both.sort_by(|a, b| a.f1.cmp(&b.f1));
    only1.sort_by(|a, b| a.file.cmp(&b.file));
    only2.sort_by(|a, b| a.file.cmp(&b.file));

    let common: HashSet<&String> = h1.keys().filter(|k| h2.contains_key(*k)).collect();

    // Affichage
    println!("\n== Statistiques ==");
    println!("Fichiers dossier 1: {}", files1.len());
    println!("Fichiers dossier 2: {}", files2.len());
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
    let output = args.output.unwrap_or_else(|| {
        PathBuf::from(format!("comparaison_hash_{}.xlsx", chrono::Local::now().format("%Y%m%d_%H%M%S")))
    });
    let mut wb = Workbook::new();

    let ws = wb.add_worksheet().set_name("Statistiques")?;
    let stats: [(&str, u64); 6] = [
        ("total_files_dir1", files1.len() as u64),
        ("total_files_dir2", files2.len() as u64),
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
            ws.write(row, 3, &name1)?;
            ws.write(row, 4, &name2)?;
        }
    }
    for (rows, name) in [(&only1, &name1), (&only2, &name2)] {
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

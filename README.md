# Hash Compare

Script Python pour comparer les fichiers de deux dossiers en utilisant leurs hash (MD5, SHA1, SHA256).

## Installation

```bash
pip install -r requirements.txt
```

## Utilisation

```bash
python hash_compare.py /chemin/dossier1 /chemin/dossier2
```

### Options

- `--algorithm` ou `-a` : Algorithme de hash (`md5`, `sha1`, `sha256`). Par défaut: `sha256`
- `--output` ou `-o` : Nom du fichier Excel de sortie. Par défaut: `comparaison_hash_YYYYMMDD_HHMMSS.xlsx`

### Exemples

```bash
# Comparaison basique
python hash_compare.py ./dossier1 ./dossier2

# Avec MD5
python hash_compare.py ./dossier1 ./dossier2 --algorithm md5

# Avec nom de fichier personnalisé
python hash_compare.py ./dossier1 ./dossier2 --output resultat.xlsx
```

## Sortie

- **Terminal** : Affichage visuel avec statistiques et tableaux colorés
- **Excel** : Fichier avec 4 feuilles :
  - Statistiques
  - Fichiers identiques
  - Fichiers uniquement dans le dossier 1
  - Fichiers uniquement dans le dossier 2


## Version Rust (rapide)

```bash
cargo build --release
./target/release/hash_compare dossier1 dossier2 [-a blake3|md5|sha1|sha256] [-o out.xlsx] [-j threads] [--cache cache.tsv] [--full]
```

- Hash parallèle (rayon), blake3 par défaut.
- Pré-filtre par taille : les fichiers dont la taille est unique ne sont pas lus (colonne hash vide). `--full` force le hash de tous les fichiers.
- Pré-hash (64 Ko début + 64 Ko fin) pour écarter les fichiers de même taille mais différents sans les lire entièrement.
- `--cache fichier.tsv` : réutilise les hash des fichiers inchangés (chemin + taille + mtime) aux exécutions suivantes.
- Gros fichiers traités en premier, progression en octets avec débit.

## Mode distribué (recommandé pour de gros volumes en NFS)

Chaque machine hashe ses propres fichiers **en local** (aucune lecture réseau), puis on compare les deux listes :

```bash
# sur la machine du dossier 1 (ex: Unraid)
./hash_compare scan /mnt/user/Media/dossier -o source.hashes
# sur la machine du dossier 2
./hash_compare scan /chemin/dossier -o destination.hashes
# n'importe où, après avoir copié les 2 listes au même endroit (instantané)
./hash_compare diff source.hashes destination.hashes -o resultat.xlsx
```

- Les deux scans doivent utiliser le même algorithme (`-a`, blake3 par défaut) ; `diff` refuse sinon.
- Dans `diff`, le dossier 1 s'appelle « source » et le dossier 2 « destination ».
- Binaire statique à copier sur une machine sans Rust :
  `rustup target add x86_64-unknown-linux-musl && cargo build --release --target x86_64-unknown-linux-musl`
  → `target/x86_64-unknown-linux-musl/release/hash_compare`
- `scan` accepte `--cache` et `-j` (défaut 4 ; sur disques mécaniques, 2 à 4 suffisent).

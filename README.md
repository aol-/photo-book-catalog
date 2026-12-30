# Photo Book Catalog

Zero-pip-dependency Python 3 photo-centric book inventory web application with a standalone **Mobile QR Quick-Snap Web App (`/snap`)** and optional Google Photos shared album sync engine. Built specifically for specialized, closely-related book libraries (such as horticulture, botany, natural history, or craft reference collections) where generic bookstore genres are too broad.

## Key Features

- **Mobile QR Quick-Snap Web App (`/snap`) + Live Desktop QR Companion (No Google Photos Needed)** — Click **📱 Phone Snap** on desktop to display a zero-dependency pure-SVG ISO/IEC 18004 QR code (with optional pre-filled Shelf/Group tag and optional `SNAP_PIN`). Scan with any phone to open the installable fullscreen `/snap` PWA featuring a live guided rear-camera viewfinder (90° alignment brackets, torch toggle, optional live `BarcodeDetector` EAN-13 ISBN detection), multi-shot single-book staging (*Cover + Back ISBN + Spine* → *Send Book & Next*), a **`⚡ 1-Shot Rapid`** mode for continuous shelf scanning, direct OS Camera & **Photo-Roll Batch** (1–40 photos, chunked background uploads), IndexedDB crash/reload queue persistence, exponential-backoff auto-retry with offline/online recovery, server-side idempotent upload receipts (`client_job_id` so retried batches never double-create books), and real-time sync back to the desktop catalog.
- **Duplicate ISBN & Fuzzy Title Detection + UI Warning Badges** — Indexed ISBN-10/ISBN-13 cross-format lookup and normalized fuzzy title + author-surname matching via `GET /api/books/duplicates` and `POST /api/books/duplicates/check`, live pre-add duplicate warnings while typing in the ISBN/Title modal, inline `⚠ DUP` badges across Gallery, Ledger, Dossier, and `/snap`, a 1-click **Possible Duplicates** filter chip, and safe 1-click merge inside the Volume Detail modal.
- **Hardened SQLite WAL Concurrency & Indexed Queries** — Persistent WAL mode with upfront `busy_timeout`, `BEGIN IMMEDIATE` write-transaction retry helper, `wal_autocheckpoint=1000`, and targeted indexes on ISBN-13, ISBN-10, case-insensitive titles, specialties/roles, photo SHA-256 hashes, and upload receipts.
- **Google Photos Shared Album Sync + Desktop Upload & ISBN Intake** — Also supports polling any connected Google Photos shared album (`https://photos.app.goo.gl/...`) on a configurable interval (90s default), desktop drag-and-drop / guided webcam upload, and instant ISBN/title lookup.
- **Automatic Background Noise Trimming & Upright Square Perspective Alignment** — Automatically locates the 4 physical corners and true upright reading edge of each photographed book (Gemini Vision decoupled corners + cyclic-shift orientation, with a pure-Python local CV fallback) and perspective-rectifies via ImageMagick 7 or FFmpeg so desks, cables, and boxes are trimmed away and every book sits upright, 90°-squared, and centered. Preserves uncropped `{id}_orig.jpg` originals non-destructively with 1-click **Trim & Align** / **Revert** controls and a `--realign-existing` CLI batch flag.
- **Permanent Local sRGB JPEG Archive** — Archives full-resolution (`<=1600px`) and thumbnail (`<=480px`) baseline `SOF0` sRGB JPEGs locally with cache-busted `?v=<sha>` URLs so book imagery never expires.
- **Multi-Book Photo Segmentation & Cover/ISBN Vision** — Partitions rapid multi-book photo sessions into distinct physical volumes, reads covers and barcodes via Gemini Vision, validates ISBN-10/ISBN-13 check digits mathematically, and enriches bibliographic records via Open Library and Google Books APIs.
- **Closely-Related Grouping & Companion Pairing Engine** — Organizes overlapping collections across 5 dynamic lenses (Micro-Specialty Clusters, Plant/Taxa Focus, Functional Book Roles, Author/Press/Shelf Lineage, and Publication Era & Region) and computes named companion pairings (*Theory ↔ Practice*, *Shared Taxa*, *Author Sibling*, *Era Dialogue*, plus manual *Curated Pins*).
- **Layered Curator Annotations** — Preserves the generated `Default Description` intact while letting curators attach timestamped, categorized annotations (*Curator Note*, *Botanical Bookmark*, *Cross-Reference*, *Provenance*, *Condition Note*).
- **5 Top-Bar Visual Styles & Interactive SVG Telemetry** — Switch seamlessly between **Photo Gallery**, **Botanical Shelf**, **Groupings & Pairings**, **Archival Ledger**, and **Curator Dossier** views (defaulting to warm **Herbarium Parchment** with 1-click **Obsidian Dark** toggle and unclipped centered cover framing), paired with clickable SVG statistics charts.
- **Streamlined Reviewer Feedback Bubble, Discord Action Button & Verified Change-Log Email Loop** — Non-blocking floating feedback dock on the right edge keeps the UI dropdown-free with **Reviewer Name**, optional **Contact Email** (stored privately in SQLite and masked in public APIs/exports), and **Feedback**; relays submissions to Discord with a signed action button opening an HMAC-verified comparison console against the browsable **Site Change Log** (`SITE LOG` modal + CLI flags) before sending verified SMTP update emails and updating the Discord message to **Emailed**.
- **Vault Health Diagnostics (`--doctor [--json]` & `GET /api/health`)** — Strictly read-only vault integrity inspector reporting SQLite `PRAGMA quick_check`, WAL mode, DB/WAL/SHM/photo/snapshot byte sizes, missing or orphaned photo file detection, snapshot validation counts, and duplicate-candidate totals via CLI (`--doctor [--json]`) and HTTP (`GET /api/health`).
- **Zero-Dependency Native & Scholarly Citation Exports** — Generates 4-worksheet styled Excel workbooks (`.xlsx`, including masked Reviewer Feedback), illustrated multi-page PDF catalogs (`.pdf`) with embedded JPEG cover thumbnails and highlighted annotations, UTF-8 BOM CSV (`.csv`), full JSON archives (`.json`), LaTeX-escaped **BibTeX** (`GET /api/export/bibtex` → `.bib`), and **CSL-JSON 1.0.2** (`GET /api/export/csl.json` → `.csl.json`) bibliographies (with private contact emails stripped).
- **Point-in-Time Snapshot & Corruption Recovery Vault** — Records SHA-256 verified SQLite WAL online backups automatically on scans, edits, and destructive operations, with inline diff previews, downloadable `.zip` backup bundles, and reversible 1-click rollback (saving an automatic `pre_restore_safety` snapshot first).

## Quick Start

```bash
cp .env.example .env
# Add your GEMINI_API_KEY (optional: SNAP_PIN, GOOGLE_PHOTOS_ALBUM_URL, Discord, & SMTP)
python3 photo_book_catalog.py --static-dir . --port 8904
# Open http://127.0.0.1:8904  (or http://<your-lan-ip>:8904/snap on your phone)
```

### Vault Diagnostics (`--doctor`)

```bash
python3 photo_book_catalog.py --data-dir ./data --doctor
python3 photo_book_catalog.py --data-dir ./data --doctor --json
```

### Batch Trim & Square-Align Existing Photos

```bash
python3 photo_book_catalog.py --realign-existing
```

### Run Unit Tests

```bash
python3 -m unittest test_photo_book_catalog.py -v
```

## License

GPL-3.0-or-later. See [LICENSE](LICENSE).

# Photo Book Catalog

Zero-pip-dependency Python 3 photo-centric book inventory web application and Google Photos shared album sync engine. Built specifically for specialized, closely-related book libraries (such as horticulture, botany, natural history, or craft reference collections) where generic bookstore genres are too broad.

## Key Features

- **Google Photos Shared Album Sync + Guided In-App Camera & ISBN Intake** — Polls any connected Google Photos shared album (`https://photos.app.goo.gl/...`) on a configurable interval (90s default), includes a live guided in-app camera viewfinder with aligned book-framing brackets (`getUserMedia` + mobile rear-camera fallback), and supports drag-and-drop multi-photo upload and ISBN lookup.
- **Automatic Background Noise Trimming & Upright Square Perspective Alignment** — Automatically locates the 4 physical corners of each photographed book (Gemini Vision decoupled native corners + upright top-edge orientation detection, with a pure-Python local computer-vision fallback), trims away desks, boxes, cables, and surrounding background clutter, and perspective-rectifies via ImageMagick 7 or FFmpeg so every volume sits upright, squared (90° edges), and dead-centered. Preserves uncropped `{id}_orig.jpg` originals non-destructively with 1-click **Trim & Align** / **Revert** controls and a `--realign-existing` batch CLI flag.
- **Permanent Local sRGB JPEG Archive** — Archives full-resolution (`<=1600px`) and thumbnail (`<=480px`) baseline `SOF0` sRGB JPEGs locally with cache-busted `?v=<sha>` URLs so book imagery never expires and updates instantaneously.
- **Multi-Book Photo Segmentation & Cover/ISBN Vision** — Automatically partitions rapid multi-book photo sessions into distinct physical volumes (keeping front cover, spine, back ISBN barcode, copyright page, and interior plates together), reads covers and barcodes via Gemini Vision, validates ISBN-10/ISBN-13 check digits mathematically, and enriches bibliographic records via Open Library and Google Books APIs.
- **Closely-Related Grouping & Companion Pairing Engine** — Organizes overlapping collections across 5 dynamic lenses (Micro-Specialty Clusters, Plant/Taxa Focus, Functional Book Roles, Author/Press/Shelf Lineage, and Publication Era & Region) and computes named companion pairings (*Theory ↔ Practice*, *Shared Taxa*, *Author Sibling*, *Era Dialogue*, plus manual *Curated Pins*).
- **Layered Curator Annotations** — Preserves the generated `Default Description` intact while letting curators attach timestamped, categorized annotations (*Curator Note*, *Botanical Bookmark*, *Cross-Reference*, *Provenance*, *Condition Note*).
- **5 Top-Bar Visual Styles & Interactive SVG Telemetry** — Switch seamlessly between **Photo Gallery**, **Botanical Shelf**, **Groupings & Pairings**, **Archival Ledger**, and **Curator Dossier** views (defaulting to warm **Herbarium Parchment** with 1-click **Obsidian Dark** toggle and unclipped centered cover framing), paired with clickable SVG statistics charts.
- **Streamlined Reviewer Feedback Bubble, Discord Action Button & Verified Change-Log Email Loop** — Non-blocking floating feedback dock on the right edge keeps the UI dropdown-free with **Reviewer Name**, optional **Contact Email** (stored privately in SQLite and masked in public APIs/exports), and **Feedback**; relays submissions to Discord with a signed action button opening an HMAC-verified comparison console against the browsable **Site Change Log** (`SITE LOG` modal + CLI flags) before sending verified SMTP update emails and updating the Discord message to **Emailed**.
- **Zero-Dependency Native Exports** — Generates 4-worksheet styled Excel workbooks (`.xlsx`, including masked Reviewer Feedback), illustrated multi-page PDF catalogs (`.pdf`) with embedded JPEG cover thumbnails and highlighted annotations, UTF-8 BOM CSV (`.csv`), and full JSON archives (`.json`).
- **Point-in-Time Snapshot & Corruption Recovery Vault** — Records SHA-256 verified SQLite WAL online backups automatically on scans, edits, and destructive operations, with inline diff previews, downloadable `.zip` backup bundles, and reversible 1-click rollback (saving an automatic `pre_restore_safety` snapshot first).

## Quick Start

```bash
cp .env.example .env
# Add your GEMINI_API_KEY (and optional GOOGLE_PHOTOS_ALBUM_URL, Discord, & SMTP settings)
python3 photo_book_catalog.py --static-dir . --port 8904
# Open http://127.0.0.1:8904
```

### Batch Trim & Square-Align Existing Photos

```bash
python3 photo_book_catalog.py --realign-existing
```

### Logging Site Changes via CLI

```bash
python3 photo_book_catalog.py \
  --log-change-title "Added Automatic Book Trimming & Alignment" \
  --log-change-desc "Trimmed background clutter and squared book covers automatically." \
  --log-change-path "/?view=gallery" \
  --log-change-version "v1.3.0"
```

### Run Unit Tests

```bash
python3 -m unittest test_photo_book_catalog.py -v
```

## License

GPL-3.0-or-later. See [LICENSE](LICENSE).

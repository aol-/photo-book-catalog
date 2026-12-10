# Photo Book Catalog

Zero-pip-dependency Python 3 photo-centric book inventory web application and Google Photos shared album sync engine. Built specifically for specialized, closely-related book libraries (such as horticulture, botany, natural history, or craft reference collections) where generic bookstore genres are too broad.

## Key Features

- **Google Photos Shared Album Sync + Direct Photo/ISBN Intake** — Polls any connected Google Photos shared album (`https://photos.app.goo.gl/...`) on a configurable interval (90s default) and supports direct multi-photo drag-and-drop / mobile camera capture and ISBN lookup.
- **Permanent Local sRGB JPEG Archive** — Downloads and archives full-resolution (`<=1600px`) and thumbnail (`<=480px`) baseline sRGB JPEGs locally (auto-oriented via ImageMagick when present, with raw JPEG fallback) so book imagery never breaks when temporary cloud URLs expire.
- **Multi-Book Photo Segmentation & Cover/ISBN Vision** — Automatically partitions rapid multi-book photo sessions into distinct physical volumes (keeping front cover, spine, back ISBN barcode, copyright page, and interior plates together), reads covers and barcodes via Gemini Vision, validates ISBN-10/ISBN-13 check digits mathematically, and enriches bibliographic records via Open Library and Google Books APIs.
- **Closely-Related Grouping & Companion Pairing Engine** — Organizes overlapping collections across 5 dynamic lenses (Micro-Specialty Clusters, Plant/Taxa Focus, Functional Book Roles, Author/Press/Shelf Lineage, and Publication Era & Region) and computes named companion pairings (*Theory ↔ Practice*, *Shared Taxa*, *Author Sibling*, *Era Dialogue*, plus manual *Curated Pins*).
- **Layered Curator Annotations** — Preserves the generated `Default Description` intact while letting curators attach timestamped, categorized annotations (*Curator Note*, *Botanical Bookmark*, *Cross-Reference*, *Provenance*, *Condition Note*).
- **5 Top-Bar Visual Styles & Interactive SVG Telemetry** — Switch seamlessly between **Photo Gallery**, **Botanical Shelf**, **Groupings & Pairings**, **Archival Ledger**, and **Curator Dossier** views (starting in the warm **Herbarium Parchment** light theme with 1-click **Obsidian Dark** switching), paired with clickable SVG statistics charts.
- **Streamlined 2-Field Reviewer Feedback Bubble & Auto-Triaged Discord Relay** — Non-blocking floating feedback dock on the right edge asks only for **Reviewer Name** and **Feedback** (zero dropdowns), preserves unsent drafts across view switches, supports `Ctrl+Enter` send & `Esc` dismiss, silently attaches active view/theme/open-volume context, persists notes in SQLite with Excel/CSV/JSON export, and automatically triages tone/topic/headline before relaying rich embeds to Discord (`DISCORD_WEBHOOK_URL`).
- **Zero-Dependency Native Exports** — Generates 4-worksheet styled Excel workbooks (`.xlsx`, including Reviewer Feedback), illustrated multi-page PDF catalogs (`.pdf`) with embedded JPEG cover thumbnails and highlighted annotations, UTF-8 BOM CSV (`.csv`), and full JSON archives (`.json`).
- **Point-in-Time Snapshot & Corruption Recovery Vault** — Records SHA-256 verified SQLite WAL online backups automatically on scans, edits, and destructive operations, with inline diff previews, downloadable `.zip` backup bundles, and reversible 1-click rollback (saving an automatic `pre_restore_safety` snapshot first).

## Quick Start

```bash
cp .env.example .env
# Add your GEMINI_API_KEY (and optional GOOGLE_PHOTOS_ALBUM_URL)
python3 photo_book_catalog.py --static-dir . --port 8904
# Open http://127.0.0.1:8904
```

### Run Unit Tests

```bash
python3 -m unittest test_photo_book_catalog.py -v
```

## License

GPL-3.0-or-later. See [LICENSE](LICENSE).

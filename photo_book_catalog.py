#!/usr/bin/env python3
"""
Photo Book Catalog — Photo-Centric Book Inventory & Mobile Quick-Snap
=============================================================================
Zero-pip-dependency Python 3 web service & Google Photos album sync engine.
Runs locally on 127.0.0.1:8904 (or behind any reverse proxy) with optional
built-in static frontend serving (`--static-dir`), including `/snap`.

Core Pipeline:
  1. Background Google Photos shared album poller (90s interval +
     25s multi-photo settle window + instant manual Sync) plus direct multi-photo
     upload and ISBN lookup intake.
  2. Permanent local sRGB baseline JPEG archival (`data/photos/`) via ImageMagick
     auto-orientation + raw JPEG fallback so imagery never expires.
  3. Gemini Vision multi-book photo segmentation (separating rapid multi-book
     sessions while keeping cover + spine + back ISBN + copyright shots together)
     and botanical/horticultural cover & ISBN OCR analysis.
  4. Mathematical ISBN-10/13 check-digit validation + Open Library & Google Books
     bibliographic enrichment.
  5. Multi-dimensional Grouping & Companion Pairing Engine tailored for closely-
     related book libraries (Micro-Specialty, Plant Taxa, Book Role, Lineage,
     Era/Region, plus Theory <-> Practice, Shared Taxa, Author Sibling, and
     Curated Pin pairings).
  6. Layered Curator Annotations preserved cleanly beneath Default Descriptions.
  7. Native zero-dependency exports: 3-sheet styled Excel (.xlsx), illustrated
     cover-thumbnail PDF (.pdf), UTF-8 BOM CSV (.csv), and full JSON (.json).
  8. Immutable Point-in-Time Snapshot & Revision Vault (SQLite WAL online backup,
     SHA-256 verification, live diff preview, downloadable zip backup, and
     reversible 1-click rollback with automatic pre-restore safety checkpoints).
"""

from __future__ import annotations

import argparse
import base64
import contextlib
import csv
import datetime as dt
import difflib
import hashlib
import hmac
import html as html_mod
import io
import json
import math
import mimetypes
import os
import re
import secrets
import shutil
import smtplib
import sqlite3
import struct
import subprocess
import sys
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
from collections import Counter, defaultdict
from email.message import EmailMessage
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Iterator
from xml.sax.saxutils import escape as xml_escape

VERSION = "1.6.0"


# ---------------------------------------------------------------------------
# Environment & Runtime Paths
# ---------------------------------------------------------------------------

def load_dotenv_file(path: Path) -> None:
    if not path.exists():
        return
    try:
        for raw_line in path.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = k.strip()
            v = v.strip().strip('"').strip("'")
            if k and k not in os.environ:
                os.environ[k] = v
    except Exception as exc:
        print(f"[ENV WARN] Failed loading {path}: {exc}", file=sys.stderr)


def _safe_env_int(name: str, default: int, lo: int = 1, hi: int = 65535) -> int:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return default
    try:
        val = int(raw)
        if lo <= val <= hi:
            return val
    except ValueError:
        pass
    return default


BASE_DIR = Path(__file__).resolve().parent
load_dotenv_file(BASE_DIR / ".env")

PORT = _safe_env_int("PORT", 8904)
BIND_HOST = os.environ.get("BIND_HOST", "127.0.0.1")
COLLECTION_NAME = os.environ.get("COLLECTION_NAME", "my-books").strip() or "my-books"
DATA_DIR = Path(os.environ.get("DATA_DIR", str(BASE_DIR / "data")))
STATIC_DIR: Path | None = None

GEMINI_MODELS = [
    "models/gemini-3-flash-preview",
    "models/gemini-2.5-flash",
    "models/gemini-flash-latest",
]

MAX_POST_BYTES = 36 * 1024 * 1024  # 36 MiB for multi-photo uploads
DEFAULT_POLL_INTERVAL = 90
DEFAULT_SETTLE_SECONDS = 25
AUTO_EDIT_SNAPSHOT_THRESHOLD = 5
MAX_AUTO_SNAPSHOTS = 60

DB_LOCK = threading.RLock()
SCAN_LOCK = threading.Lock()
_EDIT_COUNTER_LOCK = threading.Lock()
_EDITS_SINCE_SNAPSHOT = 0

CANONICAL_SPECIALTIES = [
    "Plant Propagation & Grafting",
    "Soil Science & Composting",
    "Arboriculture & Woody Plants",
    "Herbaceous Perennials & Bulbs",
    "Orchids, Succulents & Tropicals",
    "Floras, Taxonomy & Plant ID",
    "Landscape & Garden Design",
    "Pomology, Vegetables & Edibles",
    "Herbs, Ethnobotany & Medicinals",
    "Ecological & Native Flora",
    "Greenhouse & Controlled Environment",
    "Plant Pathology, Pests & IPM",
    "Botanical Art & Garden History",
    "General Horticulture & Reference",
]

CANONICAL_ROLES = [
    "Field Guide / Flora",
    "Practical Manual",
    "Botanical Monograph",
    "Reference Encyclopedia",
    "Garden Design & Aesthetics",
    "Scientific / Academic",
    "Historical / Botanical Art",
]

THEORY_ROLES = {
    "Botanical Monograph",
    "Scientific / Academic",
    "Reference Encyclopedia",
}
PRACTICE_ROLES = {
    "Practical Manual",
    "Field Guide / Flora",
    "Garden Design & Aesthetics",
}

VALID_PHOTO_ROLES = {
    "cover",
    "back_isbn",
    "spine",
    "copyright_page",
    "interior_plate",
    "detail",
}

VALID_NOTE_TYPES = {
    "curator_note",
    "provenance",
    "botanical_bookmark",
    "garden_crossref",
    "condition_note",
}

VALID_FEEDBACK_CATEGORIES = {
    "general",
    "design_ui",
    "groupings",
    "catalog_data",
    "feature_idea",
}

VALID_FEEDBACK_SENTIMENTS = {
    "praise",
    "suggestion",
    "issue",
}

_FEEDBACK_RATE_LOCK = threading.Lock()
_FEEDBACK_IP_TIMESTAMPS: dict[str, list[float]] = {}
EMAIL_RE = re.compile(r"^[^@\s<>\"']+@[^@\s<>\"']+\.[^@\s<>\"']+$")

ALLOWED_GPHOTO_HOSTS = {
    "photos.app.goo.gl",
    "photos.google.com",
}


def db_path() -> Path:
    return DATA_DIR / "catalog.db"


def config_path() -> Path:
    return DATA_DIR / "config.json"


def photos_dir() -> Path:
    d = DATA_DIR / "photos"
    d.mkdir(parents=True, exist_ok=True)
    return d


def snapshots_dir() -> Path:
    d = DATA_DIR / "snapshots"
    d.mkdir(parents=True, exist_ok=True)
    return d


def now_iso() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def make_id(prefix: str) -> str:
    return f"{prefix}_{secrets.token_hex(5)}"


# ---------------------------------------------------------------------------
# Database Layer (SQLite WAL)
# ---------------------------------------------------------------------------

def get_db(read_only: bool = False) -> sqlite3.Connection:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(db_path()), timeout=15.0, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    # Set busy_timeout FIRST before any PRAGMA or statement so concurrent WAL access waits cleanly.
    conn.execute("PRAGMA busy_timeout=15000;")
    conn.execute("PRAGMA foreign_keys=ON;")
    conn.execute("PRAGMA temp_store=MEMORY;")
    conn.execute("PRAGMA cache_size=-8000;")
    if not read_only:
        conn.execute("PRAGMA synchronous=NORMAL;")
    return conn


@contextlib.contextmanager
def db_write_transaction(retries: int = 4) -> Iterator[sqlite3.Connection]:
    """Acquire DB_LOCK and run a BEGIN IMMEDIATE WAL write transaction with transient-lock retry."""
    with DB_LOCK:
        conn = get_db()
        try:
            for attempt in range(max(1, retries)):
                try:
                    conn.execute("BEGIN IMMEDIATE;")
                    break
                except sqlite3.OperationalError as exc:
                    if "locked" in str(exc).lower() and attempt + 1 < retries:
                        time.sleep(0.05 * (attempt + 1))
                        continue
                    raise
            yield conn
            conn.commit()
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
            raise
        finally:
            conn.close()


def init_db() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    photos_dir()
    snapshots_dir()
    with DB_LOCK:
        conn = get_db()
        try:
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA wal_autocheckpoint=1000;")
            conn.execute("PRAGMA synchronous=NORMAL;")
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS books (
                    id TEXT PRIMARY KEY,
                    title TEXT NOT NULL,
                    subtitle TEXT NOT NULL DEFAULT '',
                    authors_json TEXT NOT NULL DEFAULT '[]',
                    contributors_json TEXT NOT NULL DEFAULT '[]',
                    isbn_13 TEXT NOT NULL DEFAULT '',
                    isbn_10 TEXT NOT NULL DEFAULT '',
                    publisher TEXT NOT NULL DEFAULT '',
                    publication_year INTEGER,
                    edition TEXT NOT NULL DEFAULT '',
                    binding_format TEXT NOT NULL DEFAULT '',
                    page_count INTEGER,
                    language TEXT NOT NULL DEFAULT 'en',
                    lc_classification TEXT NOT NULL DEFAULT '',
                    dewey_decimal TEXT NOT NULL DEFAULT '',
                    physical_condition TEXT NOT NULL DEFAULT '',
                    condition_notes TEXT NOT NULL DEFAULT '',
                    default_description TEXT NOT NULL DEFAULT '',
                    primary_specialty TEXT NOT NULL DEFAULT 'General Horticulture & Reference',
                    book_role TEXT NOT NULL DEFAULT 'Reference Encyclopedia',
                    plant_taxa_json TEXT NOT NULL DEFAULT '[]',
                    key_topics_json TEXT NOT NULL DEFAULT '[]',
                    climate_region TEXT NOT NULL DEFAULT '',
                    skill_depth TEXT NOT NULL DEFAULT '',
                    custom_group TEXT NOT NULL DEFAULT '',
                    primary_photo_id TEXT NOT NULL DEFAULT '',
                    publisher_cover_url TEXT NOT NULL DEFAULT '',
                    source_type TEXT NOT NULL DEFAULT 'google_photos',
                    ai_model TEXT NOT NULL DEFAULT '',
                    enrichment_sources TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_books_created ON books(created_at DESC);
                CREATE INDEX IF NOT EXISTS idx_books_isbn13 ON books(isbn_13) WHERE isbn_13 != '';
                CREATE INDEX IF NOT EXISTS idx_books_isbn10 ON books(isbn_10) WHERE isbn_10 != '';
                CREATE INDEX IF NOT EXISTS idx_books_title_nocase ON books(title COLLATE NOCASE);
                CREATE INDEX IF NOT EXISTS idx_books_specialty_role ON books(primary_specialty, book_role);

                CREATE TABLE IF NOT EXISTS book_photos (
                    id TEXT PRIMARY KEY,
                    book_id TEXT NOT NULL REFERENCES books(id) ON DELETE CASCADE,
                    gphoto_media_id TEXT UNIQUE,
                    source_url TEXT NOT NULL DEFAULT '',
                    file_name TEXT NOT NULL,
                    thumb_name TEXT NOT NULL,
                    width INTEGER NOT NULL DEFAULT 0,
                    height INTEGER NOT NULL DEFAULT 0,
                    photo_role TEXT NOT NULL DEFAULT 'cover',
                    sort_order INTEGER NOT NULL DEFAULT 0,
                    captured_ts_ms INTEGER NOT NULL DEFAULT 0,
                    sha256 TEXT NOT NULL DEFAULT '',
                    align_status TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_book_photos_book ON book_photos(book_id, sort_order);
                CREATE INDEX IF NOT EXISTS idx_book_photos_sha256 ON book_photos(sha256) WHERE sha256 != '';

                CREATE TABLE IF NOT EXISTS book_annotations (
                    id TEXT PRIMARY KEY,
                    book_id TEXT NOT NULL REFERENCES books(id) ON DELETE CASCADE,
                    note_type TEXT NOT NULL DEFAULT 'curator_note',
                    content TEXT NOT NULL,
                    author_label TEXT NOT NULL DEFAULT 'Curator',
                    is_pinned INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_book_annotations_book ON book_annotations(book_id, created_at);
                CREATE INDEX IF NOT EXISTS idx_book_annotations_pinned ON book_annotations(book_id, is_pinned DESC, created_at DESC);

                CREATE TABLE IF NOT EXISTS book_pairings (
                    id TEXT PRIMARY KEY,
                    book_a_id TEXT NOT NULL REFERENCES books(id) ON DELETE CASCADE,
                    book_b_id TEXT NOT NULL REFERENCES books(id) ON DELETE CASCADE,
                    pairing_type TEXT NOT NULL,
                    affinity_score REAL NOT NULL DEFAULT 0.0,
                    reason TEXT NOT NULL,
                    is_manual INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL,
                    UNIQUE(book_a_id, book_b_id)
                );
                CREATE INDEX IF NOT EXISTS idx_pairings_a ON book_pairings(book_a_id);
                CREATE INDEX IF NOT EXISTS idx_pairings_b ON book_pairings(book_b_id);
                CREATE INDEX IF NOT EXISTS idx_pairings_score ON book_pairings(is_manual DESC, affinity_score DESC);

                CREATE TABLE IF NOT EXISTS seen_album_media (
                    media_id TEXT PRIMARY KEY,
                    first_seen_at REAL NOT NULL,
                    processed_at TEXT NOT NULL DEFAULT '',
                    book_id TEXT NOT NULL DEFAULT '',
                    raw_url TEXT NOT NULL DEFAULT '',
                    width INTEGER NOT NULL DEFAULT 0,
                    height INTEGER NOT NULL DEFAULT 0,
                    ts_ms INTEGER NOT NULL DEFAULT 0,
                    status TEXT NOT NULL DEFAULT 'pending',
                    error_msg TEXT NOT NULL DEFAULT ''
                );
                CREATE INDEX IF NOT EXISTS idx_seen_album_status ON seen_album_media(status, first_seen_at);

                CREATE TABLE IF NOT EXISTS activity_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ts TEXT NOT NULL,
                    level TEXT NOT NULL,
                    msg TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS snap_upload_receipts (
                    client_job_id TEXT PRIMARY KEY,
                    snap_session_id TEXT NOT NULL DEFAULT '',
                    endpoint TEXT NOT NULL DEFAULT '/api/books/upload',
                    response_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_snap_receipts_created ON snap_upload_receipts(created_at DESC);

                CREATE TABLE IF NOT EXISTS reviewer_feedback (
                    id TEXT PRIMARY KEY,
                    reviewer_name TEXT NOT NULL DEFAULT 'Guest Reviewer',
                    contact_email TEXT NOT NULL DEFAULT '',
                    category TEXT NOT NULL DEFAULT 'general',
                    sentiment TEXT NOT NULL DEFAULT 'suggestion',
                    view_context TEXT NOT NULL DEFAULT '',
                    book_id TEXT NOT NULL DEFAULT '',
                    book_title TEXT NOT NULL DEFAULT '',
                    message TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'open',
                    discord_message_id TEXT NOT NULL DEFAULT '',
                    discord_via TEXT NOT NULL DEFAULT '',
                    notified_at TEXT NOT NULL DEFAULT '',
                    notified_change_id TEXT NOT NULL DEFAULT '',
                    notified_summary TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_reviewer_feedback_created ON reviewer_feedback(created_at DESC);

                CREATE TABLE IF NOT EXISTS site_changelog (
                    id TEXT PRIMARY KEY,
                    version_tag TEXT NOT NULL DEFAULT '',
                    title TEXT NOT NULL,
                    description TEXT NOT NULL,
                    target_path TEXT NOT NULL DEFAULT '/',
                    feedback_id TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_site_changelog_created ON site_changelog(created_at DESC);
                """
            )
            # Safe additive column migrations for pre-existing databases
            existing_fb_cols = {
                str(r["name"]) for r in conn.execute("PRAGMA table_info(reviewer_feedback)").fetchall()
            }
            for col_name, col_def in (
                ("contact_email", "TEXT NOT NULL DEFAULT ''"),
                ("discord_message_id", "TEXT NOT NULL DEFAULT ''"),
                ("discord_via", "TEXT NOT NULL DEFAULT ''"),
                ("notified_at", "TEXT NOT NULL DEFAULT ''"),
                ("notified_change_id", "TEXT NOT NULL DEFAULT ''"),
                ("notified_summary", "TEXT NOT NULL DEFAULT ''"),
            ):
                if col_name not in existing_fb_cols:
                    conn.execute(f"ALTER TABLE reviewer_feedback ADD COLUMN {col_name} {col_def}")

            existing_bp_cols = {
                str(r["name"]) for r in conn.execute("PRAGMA table_info(book_photos)").fetchall()
            }
            if "align_status" not in existing_bp_cols:
                try:
                    conn.execute("ALTER TABLE book_photos ADD COLUMN align_status TEXT NOT NULL DEFAULT ''")
                except sqlite3.OperationalError:
                    pass

            # Seed initial Site Change Log milestones if empty
            if conn.execute("SELECT COUNT(*) AS c FROM site_changelog").fetchone()["c"] == 0:
                seed_ts = now_iso()
                seeds = [
                    (
                        "chg_seed000100",
                        "v1.0.0",
                        "Photo-Centric Book Vault, 5 Visual Styles, Groupings, Exports & Snapshots",
                        "Launched the photo-centric book inventory vault with Google Photos album sync, Gemini Vision cover & ISBN scanning, Open Library/Google Books enrichment, 5 visual views, closely-related groupings & companion pairings, layered Curator Annotations, native Excel/PDF/CSV/JSON exports, and SHA-256 verified SQLite snapshots.",
                        "/?view=gallery",
                        seed_ts,
                    ),
                    (
                        "chg_seed000110",
                        "v1.1.0",
                        "Herbarium Parchment Default Theme & Streamlined Feedback Bubble",
                        "Updated initial visits to open in the warm Herbarium Parchment theme (with 1-click Obsidian toggle) and added a streamlined right-side Reviewer Feedback bubble with draft auto-save and automatic context capture.",
                        "/?view=shelf",
                        seed_ts,
                    ),
                    (
                        "chg_seed000120",
                        "v1.2.0",
                        "Contact Email Opt-In, Site Change Log & Verified Change Notifications",
                        "Added optional contact email on the Reviewer Feedback bubble, a browsable Site Change Log, and a verified change-comparison workflow so reviewers can receive an accurate email link and description whenever their requested update ships.",
                        "/?changelog=1",
                        seed_ts,
                    ),
                ]
                for row in seeds:
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO site_changelog (id, version_tag, title, description, target_path, feedback_id, created_at)
                        VALUES (?, ?, ?, ?, ?, '', ?)
                        """,
                        row,
                    )
            conn.commit()
        finally:
            conn.close()


def mask_email(addr: str) -> str:
    s = (addr or "").strip()
    if "@" not in s:
        return ""
    local, dom = s.split("@", 1)
    if len(local) <= 1:
        return f"*@{dom}"
    return f"{local[0]}***@{dom}"


def _get_notify_secret() -> bytes:
    env_sec = os.environ.get("NOTIFY_HMAC_SECRET", "").strip()
    if env_sec:
        return env_sec.encode("utf-8")
    p = DATA_DIR / "notify_secret"
    if p.exists():
        raw = p.read_text(encoding="utf-8").strip()
        if len(raw) >= 32:
            return raw.encode("utf-8")
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    raw = secrets.token_hex(32)
    p.write_text(raw, encoding="utf-8")
    os.chmod(p, 0o600)
    return raw.encode("utf-8")


def sign_feedback_notify_token(fb_id: str) -> str:
    return hmac.new(_get_notify_secret(), f"notify:{fb_id}".encode("utf-8"), hashlib.sha256).hexdigest()[:32]


def verify_feedback_notify_token(fb_id: str, sig: str) -> bool:
    if not fb_id or not sig:
        return False
    expected = sign_feedback_notify_token(fb_id)
    return hmac.compare_digest(str(sig).strip().lower(), expected.lower())


def list_changelog_entries(conn: sqlite3.Connection | None = None, limit: int = 60) -> list[dict[str, Any]]:
    close_after = conn is None
    if conn is None:
        conn = get_db()
    try:
        rows = conn.execute(
            "SELECT * FROM site_changelog ORDER BY created_at DESC, id DESC LIMIT ?", (limit,)
        ).fetchall()
        return [
            {
                "id": r["id"],
                "version_tag": r["version_tag"],
                "title": r["title"],
                "description": r["description"],
                "target_path": r["target_path"] or "/",
                "feedback_id": r["feedback_id"] or "",
                "created_at": r["created_at"],
            }
            for r in rows
        ]
    except sqlite3.OperationalError:
        return []
    finally:
        if close_after:
            conn.close()


def add_changelog_entry(
    title: str,
    description: str,
    target_path: str = "/",
    version_tag: str = "",
    feedback_id: str = "",
) -> dict[str, Any]:
    clean_title = (title or "").strip()[:160]
    clean_desc = (description or "").strip()[:2400]
    if not clean_title or not clean_desc:
        raise ValueError("Both title and description are required for a site changelog entry")
    clean_path = (target_path or "/").strip()
    if not clean_path.startswith("/"):
        clean_path = "/" + clean_path
    clean_ver = (version_tag or "").strip()[:32] or dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d")
    cid = make_id("chg")
    ts = now_iso()
    with DB_LOCK:
        conn = get_db()
        try:
            conn.execute(
                """
                INSERT INTO site_changelog (id, version_tag, title, description, target_path, feedback_id, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (cid, clean_ver, clean_title, clean_desc, clean_path[:180], (feedback_id or "").strip()[:32], ts),
            )
            conn.commit()
        finally:
            conn.close()
    add_log(f"Site Change Log recorded: '{clean_title}' [{cid}]", "success")
    return {
        "id": cid,
        "version_tag": clean_ver,
        "title": clean_title,
        "description": clean_desc,
        "target_path": clean_path[:180],
        "feedback_id": (feedback_id or "").strip()[:32],
        "created_at": ts,
    }


def add_log(msg: str, level: str = "info") -> None:
    ts = now_iso()
    try:
        with DB_LOCK:
            conn = get_db()
            try:
                conn.execute(
                    "INSERT INTO activity_logs (ts, level, msg) VALUES (?, ?, ?)",
                    (ts, level, msg[:600]),
                )
                conn.execute(
                    "DELETE FROM activity_logs WHERE id NOT IN "
                    "(SELECT id FROM activity_logs ORDER BY id DESC LIMIT 120)"
                )
                conn.commit()
            finally:
                conn.close()
    except Exception:
        pass
    print(f"[{ts}] [{level.upper()}] {msg}", flush=True)


def get_album_config() -> dict[str, Any]:
    default_cfg: dict[str, Any] = {
        "collection_name": COLLECTION_NAME,
        "album_url": os.environ.get("GOOGLE_PHOTOS_ALBUM_URL", "").strip(),
        "album_title": COLLECTION_NAME,
        "poll_interval_sec": int(os.environ.get("POLL_INTERVAL_SECONDS", str(DEFAULT_POLL_INTERVAL))),
        "settle_sec": int(os.environ.get("SETTLE_SECONDS", str(DEFAULT_SETTLE_SECONDS))),
        "last_poll_at": None,
        "last_poll_status": "not_connected",
        "album_photo_count": 0,
        "connected": False,
    }
    p = config_path()
    if p.exists():
        try:
            saved = json.loads(p.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                default_cfg.update(saved)
        except Exception:
            pass
    if default_cfg.get("album_url"):
        default_cfg["connected"] = True
        if default_cfg.get("last_poll_status") == "not_connected":
            default_cfg["last_poll_status"] = "connected"
    else:
        default_cfg["connected"] = False
    return default_cfg


def save_album_config(updates: dict[str, Any]) -> dict[str, Any]:
    with DB_LOCK:
        cfg = get_album_config()
        cfg.update(updates)
        cfg["connected"] = bool((cfg.get("album_url") or "").strip())
        tmp = config_path().with_suffix(".tmp")
        tmp.write_text(json.dumps(cfg, indent=2), encoding="utf-8")
        tmp.replace(config_path())
        return cfg


# ---------------------------------------------------------------------------
# ISBN Validation & Conversion
# ---------------------------------------------------------------------------

def clean_isbn_raw(raw: str | None) -> str:
    if not raw:
        return ""
    s = re.sub(r"[^0-9Xx]", "", str(raw)).upper()
    return s


def validate_isbn10(isbn: str) -> bool:
    if len(isbn) != 10 or not re.fullmatch(r"\d{9}[\dX]", isbn):
        return False
    total = 0
    for i, ch in enumerate(isbn):
        val = 10 if ch == "X" else int(ch)
        total += (10 - i) * val
    return total % 11 == 0


def validate_isbn13(isbn: str) -> bool:
    if len(isbn) != 13 or not isbn.isdigit():
        return False
    if not (isbn.startswith("978") or isbn.startswith("979")):
        return False
    total = sum((1 if i % 2 == 0 else 3) * int(ch) for i, ch in enumerate(isbn))
    return total % 10 == 0


def isbn10_to_13(isbn10: str) -> str:
    if not validate_isbn10(isbn10):
        return ""
    core = "978" + isbn10[:9]
    total = sum((1 if i % 2 == 0 else 3) * int(ch) for i, ch in enumerate(core))
    check = (10 - (total % 10)) % 10
    return f"{core}{check}"


def isbn13_to_10(isbn13: str) -> str:
    if not validate_isbn13(isbn13) or not isbn13.startswith("978"):
        return ""
    core = isbn13[3:12]
    total = sum((10 - i) * int(ch) for i, ch in enumerate(core))
    rem = (11 - (total % 11)) % 11
    check = "X" if rem == 10 else str(rem)
    return f"{core}{check}"


def clean_and_convert_isbns(raw_13: str = "", raw_10: str = "") -> tuple[str, str]:
    """Validates ISBN-13 / ISBN-10 candidates and cross-derives the counterpart when possible."""
    candidates = [clean_isbn_raw(raw_13), clean_isbn_raw(raw_10)]
    valid13 = ""
    valid10 = ""
    for c in candidates:
        if not c:
            continue
        if len(c) == 13 and validate_isbn13(c) and not valid13:
            valid13 = c
        elif len(c) == 10 and validate_isbn10(c) and not valid10:
            valid10 = c
    if valid13 and not valid10:
        valid10 = isbn13_to_10(valid13)
    elif valid10 and not valid13:
        valid13 = isbn10_to_13(valid10)
    return valid13, valid10


# ---------------------------------------------------------------------------
# HTTP Helper
# ---------------------------------------------------------------------------

def http_json(
    method: str,
    url: str,
    headers: dict[str, str] | None = None,
    body: dict | bytes | None = None,
    timeout: int = 35,
) -> tuple[int, dict[str, str], Any]:
    data = None
    req_headers = dict(headers or {})
    req_headers.setdefault("User-Agent", f"PhotoBookCatalog/{VERSION} (+https://github.com/aol-/photo-book-catalog)")
    if isinstance(body, dict):
        data = json.dumps(body).encode("utf-8")
        req_headers.setdefault("Content-Type", "application/json")
    elif isinstance(body, (bytes, bytearray)):
        data = bytes(body)

    req = urllib.request.Request(url, data=data, headers=req_headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            parsed = json.loads(raw) if raw.strip() else {}
            return resp.status, dict(resp.headers.items()), parsed
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"HTTP {e.code} {method} {url}: {raw[:500]}") from e


# ---------------------------------------------------------------------------
# Image Archival & Baseline sRGB JPEG Normalization
# ---------------------------------------------------------------------------

def parse_jpeg_info(data: bytes) -> tuple[int, int, int, bool]:
    """Returns (width, height, num_components, is_baseline_sof0) from JPEG bytes."""
    if len(data) < 4 or data[0:2] != b"\xff\xd8":
        return 0, 0, 0, False
    pos = 2
    n = len(data)
    while pos < n - 1:
        if data[pos] != 0xFF:
            pos += 1
            continue
        while pos < n and data[pos] == 0xFF:
            pos += 1
        if pos >= n:
            break
        marker = data[pos]
        pos += 1
        if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
            continue
        if pos + 2 > n:
            break
        seg_len = struct.unpack(">H", data[pos : pos + 2])[0]
        if seg_len < 2 or pos + seg_len > n:
            break
        if marker in (0xC0, 0xC1, 0xC2, 0xC3):
            if seg_len >= 8:
                h, w, comps = struct.unpack(">HHB", data[pos + 3 : pos + 8])
                return w, h, comps, (marker in (0xC0, 0xC1))
        pos += seg_len
    return 0, 0, 0, False


def _find_magick_bin() -> str | None:
    for name in ("magick", "convert"):
        found = shutil.which(name)
        if found:
            return found
    return None


def _find_ffmpeg_bin() -> str | None:
    return shutil.which("ffmpeg")


def _quality_to_ffmpeg_q(quality: int) -> str:
    # Map JPEG quality 50..98 to mjpeg -q:v 2..8
    q = max(2, min(8, int(round(2 + (95 - max(50, min(95, quality))) * 6 / 45))))
    return str(q)


def normalize_to_jpeg(raw_bytes: bytes, max_dim: int = 1600, quality: int = 88) -> bytes:
    """Normalizes any image format to baseline sRGB JPEG (auto-oriented, EXIF-stripped)."""
    magick_bin = _find_magick_bin()
    if magick_bin:
        cmd = [
            magick_bin,
            "-",
            "-auto-orient",
            "-colorspace",
            "sRGB",
            "-strip",
            "-resize",
            f"{max_dim}x{max_dim}>",
            "-interlace",
            "none",
            "-quality",
            str(quality),
            "jpeg:-",
        ]
        try:
            proc = subprocess.run(
                cmd,
                input=raw_bytes,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=30,
                check=False,
            )
            if proc.returncode == 0 and proc.stdout.startswith(b"\xff\xd8"):
                return proc.stdout
        except Exception as exc:
            add_log(f"ImageMagick normalization fallback triggered: {exc}", "warn")

    ffmpeg_bin = _find_ffmpeg_bin()
    if ffmpeg_bin:
        vf = f"scale='min({max_dim},iw)':'min({max_dim},ih)':force_original_aspect_ratio=decrease"
        cmd = [
            ffmpeg_bin,
            "-hide_banner",
            "-loglevel",
            "error",
            "-i",
            "pipe:0",
            "-vf",
            vf,
            "-frames:v",
            "1",
            "-pix_fmt",
            "yuvj420p",
            "-q:v",
            _quality_to_ffmpeg_q(quality),
            "-f",
            "image2pipe",
            "-vcodec",
            "mjpeg",
            "pipe:1",
        ]
        try:
            proc = subprocess.run(
                cmd,
                input=raw_bytes,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=30,
                check=False,
            )
            if proc.returncode == 0 and proc.stdout.startswith(b"\xff\xd8"):
                return proc.stdout
        except Exception as exc:
            add_log(f"FFmpeg normalization fallback triggered: {exc}", "warn")

    if raw_bytes.startswith(b"\xff\xd8"):
        return raw_bytes
    raise ValueError("Unsupported image format and neither ImageMagick nor FFmpeg is available for transcoding")


def warp_book_quad_to_jpeg(
    oriented_jpeg: bytes,
    quad: list[tuple[float, float]],
    out_w: int,
    out_h: int,
    quality: int = 90,
) -> bytes:
    """Perspective-warps clockwise upright quad [tl, tr, br, bl] onto an exact square/centered baseline JPEG."""
    if len(quad) != 4:
        raise ValueError("quad must contain 4 (x, y) corners")
    tl, tr, br, bl = quad
    ow = max(64, min(1600, int(round(out_w / 2.0) * 2)))
    oh = max(64, min(1600, int(round(out_h / 2.0) * 2)))

    magick_bin = _find_magick_bin()
    if magick_bin:
        pts = (
            f"{tl[0]:.2f},{tl[1]:.2f} 0,0  "
            f"{tr[0]:.2f},{tr[1]:.2f} {ow},0  "
            f"{br[0]:.2f},{br[1]:.2f} {ow},{oh}  "
            f"{bl[0]:.2f},{bl[1]:.2f} 0,{oh}"
        )
        cmd = [
            magick_bin,
            "-",
            "-auto-orient",
            "-virtual-pixel",
            "edge",
            "-define",
            f"distort:viewport={ow}x{oh}+0+0",
            "-distort",
            "Perspective",
            pts,
            "+repage",
            "-colorspace",
            "sRGB",
            "-strip",
            "-interlace",
            "none",
            "-quality",
            str(quality),
            "jpeg:-",
        ]
        try:
            proc = subprocess.run(
                cmd,
                input=oriented_jpeg,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=35,
                check=False,
            )
            if proc.returncode == 0 and proc.stdout.startswith(b"\xff\xd8"):
                rw, rh, comps, is_base = parse_jpeg_info(proc.stdout)
                if rw == ow and rh == oh and comps == 3 and is_base:
                    return proc.stdout
        except Exception as exc:
            add_log(f"ImageMagick perspective warp fallback triggered: {exc}", "warn")

    ffmpeg_bin = _find_ffmpeg_bin()
    if ffmpeg_bin:
        # FFmpeg perspective corner order: (x0,y0)=TL, (x1,y1)=TR, (x2,y2)=BL, (x3,y3)=BR
        vf = (
            f"perspective=x0={tl[0]:.2f}:y0={tl[1]:.2f}:"
            f"x1={tr[0]:.2f}:y1={tr[1]:.2f}:"
            f"x2={bl[0]:.2f}:y2={bl[1]:.2f}:"
            f"x3={br[0]:.2f}:y3={br[1]:.2f}:sense=source,"
            f"scale={ow}:{oh}:flags=lanczos"
        )
        cmd = [
            ffmpeg_bin,
            "-hide_banner",
            "-loglevel",
            "error",
            "-f",
            "image2pipe",
            "-i",
            "pipe:0",
            "-vf",
            vf,
            "-frames:v",
            "1",
            "-pix_fmt",
            "yuvj420p",
            "-q:v",
            _quality_to_ffmpeg_q(quality),
            "-f",
            "image2pipe",
            "-vcodec",
            "mjpeg",
            "pipe:1",
        ]
        try:
            proc = subprocess.run(
                cmd,
                input=oriented_jpeg,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=35,
                check=False,
            )
            if proc.returncode == 0 and proc.stdout.startswith(b"\xff\xd8"):
                rw, rh, comps, is_base = parse_jpeg_info(proc.stdout)
                if rw == ow and rh == oh and comps == 3 and is_base:
                    return proc.stdout
        except Exception as exc:
            add_log(f"FFmpeg perspective warp failed: {exc}", "warn")

    raise RuntimeError("Perspective warp unavailable or failed")


def validate_and_compute_rectified_quad(
    quad: list[tuple[float, float]],
    w0: int,
    h0: int,
    inset_ratio: float = 0.0035,
) -> tuple[list[tuple[float, float]], int, int] | None:
    """Validates clockwise convexity, area, and proportions of [tl, tr, br, bl], returning refined quad + (out_w, out_h)."""
    if len(quad) != 4 or w0 < 32 or h0 < 32:
        return None
    clamped = [
        (max(0.0, min(float(w0), float(x))), max(0.0, min(float(h0), float(y))))
        for (x, y) in quad
    ]
    # Shoelace signed area in screen coordinates (x right, y down): clockwise => positive
    area2 = 0.0
    for i in range(4):
        x1, y1 = clamped[i]
        x2, y2 = clamped[(i + 1) % 4]
        area2 += x1 * y2 - x2 * y1
    signed_area = 0.5 * area2
    frame_area = float(w0 * h0)
    if signed_area < 0.08 * frame_area:
        return None

    # Strict convexity: every consecutive cross product must be positive
    for i in range(4):
        p0 = clamped[i]
        p1 = clamped[(i + 1) % 4]
        p2 = clamped[(i + 2) % 4]
        cross = (p1[0] - p0[0]) * (p2[1] - p1[1]) - (p1[1] - p0[1]) * (p2[0] - p1[0])
        if cross <= 0.0:
            return None

    tl, tr, br, bl = clamped
    top_w = math.hypot(tr[0] - tl[0], tr[1] - tl[1])
    bot_w = math.hypot(br[0] - bl[0], br[1] - bl[1])
    left_h = math.hypot(bl[0] - tl[0], bl[1] - tl[1])
    right_h = math.hypot(br[0] - tr[0], br[1] - tr[1])
    if max(top_w, bot_w) < 32.0 or max(left_h, right_h) < 32.0:
        return None
    if min(top_w, bot_w) / max(top_w, bot_w) < 0.45:
        return None
    if min(left_h, right_h) / max(left_h, right_h) < 0.45:
        return None

    est_w = 0.5 * (top_w + bot_w)
    est_h = 0.5 * (left_h + right_h)
    aspect = est_w / max(1.0, est_h)
    if not (0.15 <= aspect <= 2.4):
        return None

    # Gently pull interior edges inward toward centroid to shave rounded-corner background slivers
    cx = sum(p[0] for p in clamped) / 4.0
    cy = sum(p[1] for p in clamped) / 4.0
    bx = 0.015 * w0
    by = 0.015 * h0
    refined: list[tuple[float, float]] = []
    for x, y in clamped:
        nx = x + (cx - x) * inset_ratio if (bx < x < w0 - bx) else x
        ny = y + (cy - y) * inset_ratio if (by < y < h0 - by) else y
        refined.append((max(0.0, min(float(w0), nx)), max(0.0, min(float(h0), ny))))

    scale = min(1600.0 / max(est_w, est_h), 1.25)
    out_w = max(64, min(1600, int(round(est_w * scale / 2.0) * 2)))
    out_h = max(64, min(1600, int(round(est_h * scale / 2.0) * 2)))
    return refined, out_w, out_h


def _quad_needs_warp(quad: list[tuple[float, float]], w0: int, h0: int, top_edge: str) -> bool:
    if top_edge != "top":
        return True
    area2 = 0.0
    for i in range(4):
        x1, y1 = quad[i]
        x2, y2 = quad[(i + 1) % 4]
        area2 += x1 * y2 - x2 * y1
    area_frac = (0.5 * area2) / max(1.0, float(w0 * h0))
    if area_frac < 0.965:
        return True
    tl, tr, br, bl = quad
    top_tilt = abs(math.degrees(math.atan2(tr[1] - tl[1], max(1.0, tr[0] - tl[0]))))
    left_tilt = abs(math.degrees(math.atan2(bl[0] - tl[0], max(1.0, bl[1] - tl[1]))))
    return max(top_tilt, left_tilt) > 0.8


def detect_book_quad_gemini(
    oriented_jpeg: bytes,
    w0: int,
    h0: int,
) -> tuple[list[tuple[float, float]], int, int, dict[str, Any]] | None:
    """Uses Gemini Vision with decoupled native corners + upright top-edge detection."""
    if not os.environ.get("GEMINI_API_KEY", "").strip():
        return None
    probe = normalize_to_jpeg(oriented_jpeg, max_dim=1024, quality=82)
    prompt = """You are a precision book-scanner geometry detector.
Locate the single physical book in this image.

STEP 1 — 4 PHYSICAL CORNERS IN CURRENT PHOTO COORDINATES (0..1000):
Give the 4 outer physical corners of the book cover/board AS CURRENTLY POSITIONED IN THE PHOTO (do NOT mentally rotate coordinates):
- "image_top_left": corner of the book closest to the upper-left of the photo (x in 0..1000 left-to-right, y in 0..1000 top-to-bottom)
- "image_top_right": corner of the book closest to the upper-right of the photo
- "image_bottom_right": corner of the book closest to the lower-right of the photo
- "image_bottom_left": corner of the book closest to the lower-left of the photo
IMPORTANT: Trace the true physical outer edges of the entire book cover/spine/back (including dark edges, barcodes, and borders near the edge of the book) while excluding all background desk, table, box, foam, cables, chair, hands, or papers. Never cut inside any cover text or ISBN barcode!

STEP 2 — WHICH SIDE OF THE PHOTO IS THE TOP OF THE BOOK?
Look at the printed title, text, author name, and barcode orientation on the book. If you hold the book upright in normal right-side-up reading orientation, which side of the CURRENT photo contains the TOP edge of the book?
- "top": book is already right-side-up (top of letters points toward top of photo)
- "right": book is sideways with the top of the book/letters pointing toward the RIGHT edge of the photo
- "bottom": book is upside-down (top of letters points toward bottom of photo)
- "left": book is sideways with the top of the book/letters pointing toward the LEFT edge of the photo

Return ONLY valid JSON:
{
  "book_detected": true,
  "confidence": 0.98,
  "book_top_edge_in_photo": "top",
  "image_top_left": {"x": 120, "y": 85},
  "image_top_right": {"x": 880, "y": 80},
  "image_bottom_right": {"x": 890, "y": 920},
  "image_bottom_left": {"x": 110, "y": 925}
}"""
    parts = [
        {"text": prompt},
        {
            "inline_data": {
                "mime_type": "image/jpeg",
                "data": base64.b64encode(probe).decode("ascii"),
            }
        },
    ]
    geom, model = _call_gemini_json(parts, temperature=0.0, timeout=25, thinking_budget=512)
    if not geom.get("book_detected"):
        return None
    conf = float(geom.get("confidence") or 0.0)
    if conf < 0.55:
        return None

    def _pt(key: str) -> tuple[float, float]:
        obj = geom.get(key) or {}
        return (float(obj["x"]) * w0 / 1000.0, float(obj["y"]) * h0 / 1000.0)

    raw_q = [
        _pt("image_top_left"),
        _pt("image_top_right"),
        _pt("image_bottom_right"),
        _pt("image_bottom_left"),
    ]
    top_edge = str(geom.get("book_top_edge_in_photo") or "top").strip().lower()
    if top_edge not in ("top", "right", "bottom", "left"):
        top_edge = "top"
    shift = {"top": 0, "right": 1, "bottom": 2, "left": 3}[top_edge]
    upright_q = [raw_q[(i + shift) % 4] for i in range(4)]

    validated = validate_and_compute_rectified_quad(upright_q, w0, h0, inset_ratio=0.0035)
    if not validated:
        return None
    refined_q, out_w, out_h = validated
    return refined_q, out_w, out_h, {
        "method": "gemini_perspective",
        "model": model,
        "confidence": conf,
        "top_edge": top_edge,
    }


def _decode_small_rgb24(oriented_jpeg: bytes, max_dim: int = 240) -> tuple[int, int, bytes] | None:
    """Decodes JPEG into a compact <=max_dim raw RGB24 buffer via ImageMagick or FFmpeg."""
    w0, h0, _, _ = parse_jpeg_info(oriented_jpeg)
    if w0 < 16 or h0 < 16:
        return None
    scale = min(1.0, float(max_dim) / float(max(w0, h0)))
    sw = max(16, int(round(w0 * scale)))
    sh = max(16, int(round(h0 * scale)))

    magick_bin = _find_magick_bin()
    if magick_bin:
        try:
            proc = subprocess.run(
                [
                    magick_bin, "-", "-auto-orient", "-colorspace", "sRGB",
                    "-resize", f"{sw}x{sh}!", "-depth", "8", "rgb:-",
                ],
                input=oriented_jpeg,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=15,
                check=False,
            )
            if proc.returncode == 0 and len(proc.stdout) == sw * sh * 3:
                return sw, sh, proc.stdout
        except Exception:
            pass

    ffmpeg_bin = _find_ffmpeg_bin()
    if ffmpeg_bin:
        try:
            proc = subprocess.run(
                [
                    ffmpeg_bin, "-hide_banner", "-loglevel", "error",
                    "-f", "image2pipe", "-i", "pipe:0",
                    "-vf", f"scale={sw}:{sh}",
                    "-frames:v", "1", "-f", "rawvideo", "-pix_fmt", "rgb24", "pipe:1",
                ],
                input=oriented_jpeg,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=15,
                check=False,
            )
            if proc.returncode == 0 and len(proc.stdout) == sw * sh * 3:
                return sw, sh, proc.stdout
        except Exception:
            pass
    return None


def detect_book_quad_local_cv(
    oriented_jpeg: bytes,
    w0: int,
    h0: int,
) -> tuple[list[tuple[float, float]], int, int, dict[str, Any]] | None:
    """Pure-stdlib offline CV fallback: segments foreground book from border background and deskews via min-area rotated rect."""
    decoded = _decode_small_rgb24(oriented_jpeg, max_dim=220)
    if not decoded:
        return None
    sw, sh, rgb = decoded
    total_px = sw * sh
    if total_px < 400:
        return None

    # Sample 3px outer border ring into quantized RGB background clusters
    buckets: Counter[tuple[int, int, int]] = Counter()
    border_w = max(2, min(4, min(sw, sh) // 20))
    for y in range(sh):
        for x in range(sw):
            if y < border_w or y >= sh - border_w or x < border_w or x >= sw - border_w:
                off = (y * sw + x) * 3
                buckets[(rgb[off] >> 4, rgb[off + 1] >> 4, rgb[off + 2] >> 4)] += 1
    bg_protos = [((k[0] << 4) + 8, (k[1] << 4) + 8, (k[2] << 4) + 8) for k, _ in buckets.most_common(6)]
    if not bg_protos:
        return None

    # Foreground mask by RGB Euclidean distance from nearest border background prototype
    thresh_sq = 30 * 30
    mask = bytearray(total_px)
    for idx in range(total_px):
        off = idx * 3
        r, g, b = rgb[off], rgb[off + 1], rgb[off + 2]
        min_d2 = 999999
        for br, bg, bb in bg_protos:
            d2 = (r - br) * (r - br) + (g - bg) * (g - bg) + (b - bb) * (b - bb)
            if d2 < min_d2:
                min_d2 = d2
                if min_d2 < thresh_sq:
                    break
        if min_d2 >= thresh_sq:
            mask[idx] = 1

    # 3x3 neighbor majority cleanup to reject isolated background noise speckles
    clean = bytearray(total_px)
    fg_count = 0
    for y in range(1, sh - 1):
        row = y * sw
        for x in range(1, sw - 1):
            if not mask[row + x]:
                continue
            nbrs = (
                mask[row - sw + x - 1] + mask[row - sw + x] + mask[row - sw + x + 1]
                + mask[row + x - 1] + mask[row + x + 1]
                + mask[row + sw + x - 1] + mask[row + sw + x] + mask[row + sw + x + 1]
            )
            if nbrs >= 4:
                clean[row + x] = 1
                fg_count += 1

    fg_frac = fg_count / float(total_px)
    if not (0.10 <= fg_frac <= 0.93):
        return None

    # Collect outer boundary points of the foreground mask
    boundary: list[tuple[float, float]] = []
    for y in range(1, sh - 1):
        row = y * sw
        for x in range(1, sw - 1):
            if not clean[row + x]:
                continue
            if not (
                clean[row - sw + x] and clean[row + sw + x]
                and clean[row + x - 1] and clean[row + x + 1]
            ):
                boundary.append((float(x), float(y)))
    if len(boundary) < 24:
        return None

    def _eval_angle(deg: float) -> tuple[float, float, float, float, float]:
        rad = math.radians(deg)
        ca, sa = math.cos(rad), math.sin(rad)
        min_u = min_v = 1e9
        max_u = max_v = -1e9
        for x, y in boundary:
            u = x * ca + y * sa
            v = -x * sa + y * ca
            if u < min_u:
                min_u = u
            if u > max_u:
                max_u = u
            if v < min_v:
                min_v = v
            if v > max_v:
                max_v = v
        return (max_u - min_u) * (max_v - min_v), min_u, max_u, min_v, max_v

    best_deg = 0.0
    best_res = _eval_angle(0.0)
    for d in range(-25, 26):
        res = _eval_angle(float(d))
        if res[0] < best_res[0]:
            best_res = res
            best_deg = float(d)
    # Fine refinement around best angle
    for step in range(-4, 5):
        cand = best_deg + step * 0.25
        res = _eval_angle(cand)
        if res[0] < best_res[0]:
            best_res = res
            best_deg = cand

    _, min_u, max_u, min_v, max_v = best_res
    rad = math.radians(best_deg)
    ca, sa = math.cos(rad), math.sin(rad)
    sx = float(w0) / float(sw)
    sy = float(h0) / float(sh)

    def _inv(u: float, v: float) -> tuple[float, float]:
        x = u * ca - v * sa
        y = u * sa + v * ca
        return (x * sx, y * sy)

    quad = [
        _inv(min_u, min_v),
        _inv(max_u, min_v),
        _inv(max_u, max_v),
        _inv(min_u, max_v),
    ]
    validated = validate_and_compute_rectified_quad(quad, w0, h0, inset_ratio=0.002)
    if not validated:
        return None
    refined_q, out_w, out_h = validated
    return refined_q, out_w, out_h, {
        "method": "local_cv_perspective",
        "angle_deg": round(best_deg, 2),
        "top_edge": "top",
    }


def auto_trim_and_align_book_jpeg(oriented_jpeg: bytes) -> tuple[bytes, dict[str, Any]]:
    """Trims surrounding background clutter and aligns the book upright, square, and centered."""
    w0, h0, _, _ = parse_jpeg_info(oriented_jpeg)
    if w0 < 64 or h0 < 64:
        return normalize_to_jpeg(oriented_jpeg, max_dim=1600, quality=88), {
            "aligned": False,
            "method": "passthrough",
        }

    detected = None
    if os.environ.get("GEMINI_API_KEY", "").strip():
        try:
            detected = detect_book_quad_gemini(oriented_jpeg, w0, h0)
        except Exception as exc:
            add_log(f"Gemini book boundary detection fallback triggered: {exc}", "warn")
    if detected is None:
        try:
            detected = detect_book_quad_local_cv(oriented_jpeg, w0, h0)
        except Exception as exc:
            add_log(f"Local CV book boundary detection skipped: {exc}", "warn")

    if detected is not None:
        quad, out_w, out_h, meta = detected
        top_edge = str(meta.get("top_edge") or "top")
        if _quad_needs_warp(quad, w0, h0, top_edge):
            try:
                warped = warp_book_quad_to_jpeg(oriented_jpeg, quad, out_w, out_h, quality=90)
                meta.update(
                    {
                        "aligned": True,
                        "in_size": [w0, h0],
                        "out_size": [out_w, out_h],
                    }
                )
                return warped, meta
            except Exception as exc:
                add_log(f"Book perspective rectification fallback triggered: {exc}", "warn")

    return normalize_to_jpeg(oriented_jpeg, max_dim=1600, quality=88), {
        "aligned": False,
        "method": "passthrough",
        "in_size": [w0, h0],
    }


def decode_data_url(data_url: str) -> bytes:
    s = (data_url or "").strip()
    if s.startswith("data:") and "," in s:
        s = s.split(",", 1)[1]
    return base64.b64decode(s)


def store_photo_bytes(
    raw_bytes: bytes,
    photo_id: str | None = None,
    auto_align: bool = True,
) -> dict[str, Any]:
    """Saves original backup plus trimmed, square-aligned full-res (<=1600px) & thumbnail (<=480px) baseline sRGB JPEGs."""
    pid = photo_id or make_id("ph")
    oriented_orig = normalize_to_jpeg(raw_bytes, max_dim=1800, quality=92)
    pdir = photos_dir()
    orig_path = pdir / f"{pid}_orig.jpg"
    if not orig_path.exists():
        orig_path.write_bytes(oriented_orig)

    if auto_align:
        full_jpeg, align_meta = auto_trim_and_align_book_jpeg(oriented_orig)
        align_status = "aligned" if align_meta.get("aligned") else "original"
    else:
        full_jpeg = normalize_to_jpeg(oriented_orig, max_dim=1600, quality=88)
        align_meta = {"aligned": False, "method": "disabled"}
        align_status = "original"

    thumb_jpeg = normalize_to_jpeg(full_jpeg, max_dim=480, quality=85)
    w, h, _, _ = parse_jpeg_info(full_jpeg)
    sha = hashlib.sha256(full_jpeg).hexdigest()

    file_name = f"{pid}.jpg"
    thumb_name = f"{pid}_thumb.jpg"
    (pdir / file_name).write_bytes(full_jpeg)
    (pdir / thumb_name).write_bytes(thumb_jpeg)
    return {
        "id": pid,
        "file_name": file_name,
        "thumb_name": thumb_name,
        "width": w,
        "height": h,
        "sha256": sha,
        "align_status": align_status,
        "align_meta": align_meta,
        "has_original": True,
        "full_bytes": full_jpeg,
        "thumb_bytes": thumb_jpeg,
    }


def realign_stored_photo(photo_id: str, mode: str = "align") -> dict[str, Any]:
    """Re-trims & square-aligns (mode='align') or reverts to uncropped original (mode='revert') non-destructively."""
    pdir = photos_dir()
    with DB_LOCK:
        conn = get_db()
        try:
            row = conn.execute("SELECT * FROM book_photos WHERE id = ?", (photo_id,)).fetchone()
        finally:
            conn.close()
    if not row:
        raise FileNotFoundError(f"Photo {photo_id} not found")

    cur_path = pdir / row["file_name"]
    thumb_path = pdir / row["thumb_name"]
    orig_path = pdir / f"{photo_id}_orig.jpg"
    if not orig_path.exists():
        if not cur_path.exists():
            raise FileNotFoundError(f"Photo file {row['file_name']} missing on disk")
        orig_path.write_bytes(cur_path.read_bytes())

    orig_bytes = orig_path.read_bytes()
    clean_mode = (mode or "align").strip().lower()
    if clean_mode == "revert":
        full_jpeg = normalize_to_jpeg(orig_bytes, max_dim=1600, quality=88)
        align_status = "original"
        meta: dict[str, Any] = {"aligned": False, "method": "reverted"}
    else:
        full_jpeg, meta = auto_trim_and_align_book_jpeg(orig_bytes)
        align_status = "aligned" if meta.get("aligned") else "original"

    thumb_jpeg = normalize_to_jpeg(full_jpeg, max_dim=480, quality=85)
    w, h, _, _ = parse_jpeg_info(full_jpeg)
    sha = hashlib.sha256(full_jpeg).hexdigest()
    cur_path.write_bytes(full_jpeg)
    thumb_path.write_bytes(thumb_jpeg)

    with DB_LOCK:
        conn = get_db()
        try:
            conn.execute(
                "UPDATE book_photos SET width = ?, height = ?, sha256 = ?, align_status = ? WHERE id = ?",
                (w, h, sha, align_status, photo_id),
            )
            conn.execute("UPDATE books SET updated_at = ? WHERE id = ?", (now_iso(), row["book_id"]))
            conn.commit()
        finally:
            conn.close()

    return {
        "photo_id": photo_id,
        "book_id": row["book_id"],
        "mode": clean_mode,
        "align_status": align_status,
        "width": w,
        "height": h,
        "sha256": sha,
        "meta": meta,
    }


# ---------------------------------------------------------------------------
# Google Photos Shared Album Extractor
# ---------------------------------------------------------------------------

def validate_google_photos_url(url: str) -> str:
    clean = (url or "").strip()
    if not clean:
        raise ValueError("Album URL is empty")
    parsed = urllib.parse.urlparse(clean)
    if parsed.scheme != "https":
        raise ValueError("Google Photos album URL must use https://")
    host = (parsed.hostname or "").lower()
    if host not in ALLOWED_GPHOTO_HOSTS:
        raise ValueError(
            "URL must be a Google Photos shared album link (https://photos.app.goo.gl/... or https://photos.google.com/share/...)"
        )
    if host == "photos.google.com" and not (
        parsed.path.startswith("/share/") or parsed.path.startswith("/u/")
    ):
        raise ValueError("Google Photos URL must be a shared album link (/share/... or photos.app.goo.gl/...)")
    return clean


def parse_google_photos_html(html_text: str) -> dict[str, Any]:
    """Parses Google Photos shared album HTML (works for both 0-photo empty albums & populated albums)."""
    title = ""
    og_m = re.search(
        r'<meta\s+property=["\']og:title["\']\s+content=["\']([^"\']+)["\']',
        html_text,
        re.IGNORECASE,
    )
    if not og_m:
        og_m = re.search(
            r'<meta\s+content=["\']([^"\']+)["\']\s+property=["\']og:title["\']',
            html_text,
            re.IGNORECASE,
        )
    if og_m:
        title = html_mod.unescape(og_m.group(1)).strip()
    else:
        t_m = re.search(r"<title>(.*?)</title>", html_text, re.IGNORECASE | re.S)
        if t_m:
            title = html_mod.unescape(t_m.group(1)).strip()
    title = re.sub(r"\s*[-–—]\s*Google Photos\s*$", "", title, flags=re.IGNORECASE).strip()

    is_gphotos_page = (
        "AF_initDataCallback" in html_text
        or "photos.google.com" in html_text
        or "lh3.googleusercontent.com" in html_text
    )

    pattern = re.compile(
        r'\["(AF1Qip[A-Za-z0-9_\-]{10,})",\["(https://lh3\.googleusercontent\.com/pw/[^"]+)",(\d+),(\d+)'
    )
    items: list[dict[str, Any]] = []
    seen: set[str] = set()
    now_ms = int(time.time() * 1000)
    for m in pattern.finditer(html_text):
        mid, url, w_s, h_s = m.group(1), m.group(2), int(m.group(3)), int(m.group(4))
        if mid in seen:
            continue
        if w_s < 200 or h_s < 200:
            continue
        tail = html_text[m.end() : m.end() + 260]
        ts_m = re.search(r"\],(\d{13})", tail)
        ts_ms = int(ts_m.group(1)) if ts_m else now_ms
        seen.add(mid)
        items.append(
            {
                "id": mid,
                "url": url,
                "width": w_s,
                "height": h_s,
                "ts_ms": ts_ms,
            }
        )
    return {
        "is_valid": is_gphotos_page,
        "album_title": title or COLLECTION_NAME,
        "items": items,
    }


def fetch_google_photos_album(album_url: str) -> dict[str, Any]:
    clean_url = validate_google_photos_url(album_url)
    req = urllib.request.Request(
        clean_url,
        headers={
            "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    with urllib.request.urlopen(req, timeout=25) as resp:
        final_url = resp.geturl()
        final_host = (urllib.parse.urlparse(final_url).hostname or "").lower()
        if final_host not in ALLOWED_GPHOTO_HOSTS and not final_host.endswith(".google.com"):
            raise ValueError(f"Unexpected redirect host: {final_host}")
        html_text = resp.read().decode("utf-8", errors="replace")
    parsed = parse_google_photos_html(html_text)
    if not parsed["is_valid"]:
        raise ValueError("Could not verify a Google Photos shared album at that URL")
    parsed["resolved_url"] = final_url
    return parsed


def download_gphoto_bytes(lh3_url: str, max_dim: int = 1600) -> bytes:
    clean = lh3_url.split("=")[0]
    url = f"{clean}=w{max_dim}"
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) Chrome/126.0.0.0 Safari/537.36",
            "Accept": "image/jpeg,*/*;q=0.8",
        },
    )
    with urllib.request.urlopen(req, timeout=35) as resp:
        return resp.read()


# ---------------------------------------------------------------------------
# Gemini Vision: Multi-Book Partitioning + Cover & ISBN Extraction
# ---------------------------------------------------------------------------

def _call_gemini_json(
    parts: list[dict[str, Any]],
    temperature: float = 0.15,
    timeout: int = 45,
    thinking_budget: int | None = None,
) -> tuple[dict[str, Any], str]:
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is not configured in .env")

    base_gen_cfg: dict[str, Any] = {
        "temperature": temperature,
        "responseMimeType": "application/json",
    }

    last_err: Exception | None = None
    for model in GEMINI_MODELS:
        ep = f"https://generativelanguage.googleapis.com/v1beta/{model}:generateContent?key={api_key}"
        gen_cfg = dict(base_gen_cfg)
        used_thinking = False
        if thinking_budget is not None and ("gemini-3" in model or "gemini-2.5" in model):
            gen_cfg["thinkingConfig"] = {"thinkingBudget": int(thinking_budget)}
            used_thinking = True

        for attempt in range(2 if used_thinking else 1):
            payload = {
                "contents": [{"role": "user", "parts": parts}],
                "generationConfig": gen_cfg,
            }
            try:
                _, _, resp = http_json(
                    "POST",
                    ep,
                    headers={"Content-Type": "application/json"},
                    body=payload,
                    timeout=timeout,
                )
                text = resp["candidates"][0]["content"]["parts"][0]["text"].strip()
                text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text, flags=re.S).strip()
                parsed = json.loads(text)
                if isinstance(parsed, dict):
                    return parsed, model
            except Exception as exc:
                last_err = exc
                if attempt == 0 and used_thinking and "HTTP 400" in str(exc):
                    gen_cfg = dict(base_gen_cfg)
                    continue
                break
    raise RuntimeError(f"Gemini Vision call failed across all models: {last_err}")


def partition_photos_into_books(
    photo_records: list[dict[str, Any]],
    mode: str = "auto",
) -> list[list[dict[str, Any]]]:
    """
    Partitions chronologically ordered photos into distinct physical books.
    mode='single_book' -> all photos belong to 1 book
    mode='one_per_photo' -> each photo is a separate book
    mode='auto' -> splits on >10m time gaps, then uses Gemini Vision on chunks up to 8
                   so rapid multi-book photography never merges distinct titles.
    """
    if not photo_records:
        return []
    ordered = sorted(photo_records, key=lambda x: x.get("captured_ts_ms", 0))
    if len(ordered) == 1 or mode == "single_book":
        return [ordered]
    if mode == "one_per_photo":
        return [[p] for p in ordered]

    # Split into coarse capture sessions separated by > 10 minutes
    sessions: list[list[dict[str, Any]]] = [[ordered[0]]]
    gap_ms = 10 * 60 * 1000
    for item in ordered[1:]:
        prev_ts = sessions[-1][-1].get("captured_ts_ms", 0)
        cur_ts = item.get("captured_ts_ms", 0)
        if prev_ts and cur_ts and abs(cur_ts - prev_ts) > gap_ms:
            sessions.append([item])
        else:
            sessions[-1].append(item)

    if not os.environ.get("GEMINI_API_KEY", "").strip():
        return [[p] for p in ordered]

    final_groups: list[list[dict[str, Any]]] = []
    for session in sessions:
        if len(session) == 1:
            final_groups.append(session)
            continue
        # Process session in chunks of up to 8 photos
        for start in range(0, len(session), 8):
            chunk = session[start : start + 8]
            if len(chunk) == 1:
                final_groups.append(chunk)
                continue
            try:
                parts: list[dict[str, Any]] = [
                    {
                        "text": (
                            f"You are examining {len(chunk)} photos taken in sequence while cataloging physical books "
                            "(indexed 0 through "
                            f"{len(chunk) - 1}). Group consecutive or matching photos that belong to the SAME physical book "
                            "(for example: front cover + back cover/ISBN barcode + spine + copyright page + interior botanical plate "
                            "of one book belong together). Separate DIFFERENT books into distinct groups even if they are on the same topic.\n"
                            "Return ONLY valid JSON in this exact schema:\n"
                            '{"books": [{"photo_indices": [0, 1], "roles": ["cover", "back_isbn"]}, {"photo_indices": [2], "roles": ["cover"]}]}\n'
                            "Allowed roles: cover, back_isbn, spine, copyright_page, interior_plate, detail. "
                            f"Every index 0..{len(chunk) - 1} must appear exactly once."
                        )
                    }
                ]
                for idx, item in enumerate(chunk):
                    img_b = item.get("thumb_bytes") or item.get("full_bytes")
                    parts.append({"text": f"Photo {idx}:"})
                    parts.append(
                        {
                            "inline_data": {
                                "mime_type": "image/jpeg",
                                "data": base64.b64encode(img_b).decode("ascii"),
                            }
                        }
                    )
                res, _ = _call_gemini_json(parts, temperature=0.1)
                raw_books = res.get("books") or []
                seen_idx: set[int] = set()
                chunk_groups: list[list[dict[str, Any]]] = []
                for gb in raw_books:
                    idxs = gb.get("photo_indices") or []
                    roles = gb.get("roles") or []
                    grp: list[dict[str, Any]] = []
                    for pos_i, p_idx in enumerate(idxs):
                        if isinstance(p_idx, int) and 0 <= p_idx < len(chunk) and p_idx not in seen_idx:
                            seen_idx.add(p_idx)
                            rec = dict(chunk[p_idx])
                            if pos_i < len(roles) and str(roles[pos_i]) in VALID_PHOTO_ROLES:
                                rec["photo_role"] = str(roles[pos_i])
                            grp.append(rec)
                    if grp:
                        chunk_groups.append(grp)
                # Append any missed index safely as its own book
                for idx in range(len(chunk)):
                    if idx not in seen_idx:
                        chunk_groups.append([chunk[idx]])
                final_groups.extend(chunk_groups)
            except Exception as exc:
                add_log(f"Gemini batch partitioning fallback (1 photo/book): {exc}", "warn")
                final_groups.extend([[p] for p in chunk])

    return final_groups


def analyze_book_photos_with_gemini(jpeg_bytes_list: list[bytes]) -> dict[str, Any]:
    """Extracts cover metadata, ISBNs, physical condition, and fine-grained horticultural taxonomy."""
    spec_list = "; ".join(CANONICAL_SPECIALTIES)
    role_list = "; ".join(CANONICAL_ROLES)
    prompt = f"""You are a master horticultural librarian, rare book cataloger, and OCR specialist.
Examine these {len(jpeg_bytes_list)} photo(s) (indexed 0 to {len(jpeg_bytes_list) - 1}) of a single physical book.
Carefully read ALL visible text on the cover, spine, back cover, copyright page, and barcodes (including EAN-13 978/979 ISBN digits).
Never hallucinate an ISBN: if no ISBN or 978/979 barcode digits are clearly readable, return "".

Because this library specializes in closely-related horticulture, botany, and gardening books, DO NOT lump everything into generic "Gardening". Assign the most accurate granular specialty from this taxonomy (or an equally specific sub-discipline if clearly outside horticulture):
Specialties: {spec_list}
Book Roles: {role_list}

Return ONLY a valid JSON object with these exact keys:
{{
  "title": "Exact full title of the book",
  "subtitle": "Subtitle if present, else empty string",
  "authors": ["Primary Author", "Co-Author if any"],
  "contributors": ["Illustrator / Photographer / Editor if visible"],
  "isbn_13": "13-digit ISBN (digits only, or empty string)",
  "isbn_10": "10-digit ISBN (digits/X only, or empty string)",
  "publisher": "Publisher or press name (e.g. Timber Press, Royal Horticultural Society, Kew, etc.)",
  "publication_year": 2005,
  "edition": "Edition string if visible (e.g. '1st Edition', 'Revised 3rd Ed.') or empty string",
  "binding_format": "One of: Hardcover, Paperback, Trade Paperback, Spiral / Field Binding, Oversized Folio, Cloth / Leather",
  "page_count": null,
  "language": "en",
  "physical_condition": "One of: Fine / Like New, Very Good, Good, Fair / Reading Copy, Antiquarian / Worn",
  "condition_notes": "Brief factual note on dust jacket, edges, binding, or inscriptions visible in the photos",
  "default_description": "Rich, authoritative 2-4 sentence bibliographic description covering the book's scope, botanical focus, visual/reference approach, and practical or scholarly value.",
  "primary_specialty": "Best granular sub-discipline from Specialties list above",
  "book_role": "Best functional role from Book Roles list above",
  "plant_taxa": ["Specific genera, families, plant groups, or crop types covered, e.g. 'Acer', 'Japanese Maples', 'Woody Ornamentals' (2-5 items)"],
  "key_topics": ["5-8 granular subject/technique tags, e.g. 'grafting', 'hardwood cuttings', 'shade gardens', 'USDA Zone 5-8'"],
  "climate_region": "Target region/climate/hardiness scope (e.g. 'Temperate / North America', 'USDA Zones 4-8', 'Mediterranean', 'Tropical', 'Global / General')",
  "skill_depth": "One of: Foundational, Intermediate Practitioner, Advanced / Specialist Reference",
  "best_cover_index": 0,
  "photo_roles": ["cover"]
}}
Ensure photo_roles has length {len(jpeg_bytes_list)} using only: cover, back_isbn, spine, copyright_page, interior_plate, detail.
Set best_cover_index to the index of the clearest front cover photo (0 if only 1 photo)."""

    parts: list[dict[str, Any]] = [{"text": prompt}]
    for idx, img_b in enumerate(jpeg_bytes_list[:8]):
        parts.append({"text": f"Image {idx}:"})
        parts.append(
            {
                "inline_data": {
                    "mime_type": "image/jpeg",
                    "data": base64.b64encode(img_b).decode("ascii"),
                }
            }
        )

    parsed, model = _call_gemini_json(parts, temperature=0.15)
    parsed["_model"] = model
    return parsed


# ---------------------------------------------------------------------------
# Bibliographic API Enrichment (Open Library + Google Books)
# ---------------------------------------------------------------------------

def _parse_year(val: Any) -> int | None:
    if isinstance(val, int) and 1450 <= val <= 2035:
        return val
    m = re.search(r"\b(1[5-9]\d{2}|20[0-3]\d)\b", str(val or ""))
    return int(m.group(1)) if m else None


def _extract_lc_and_dewey_from_ol(ol_book: dict[str, Any]) -> tuple[str, str]:
    cls = ol_book.get("classifications") or {}
    lc = ""
    dewey = ""
    if isinstance(cls.get("lc_classifications"), list) and cls["lc_classifications"]:
        lc = str(cls["lc_classifications"][0]).strip()
    if isinstance(cls.get("dewey_decimal_class"), list) and cls["dewey_decimal_class"]:
        dewey = str(cls["dewey_decimal_class"][0]).strip()
    return lc, dewey


def enrich_openlibrary(isbn: str = "", title: str = "", author: str = "") -> dict[str, Any]:
    out: dict[str, Any] = {}
    try:
        if isbn:
            url = f"https://openlibrary.org/api/books?bibkeys=ISBN:{urllib.parse.quote(isbn)}&format=json&jscmd=data"
            _, _, data = http_json("GET", url, timeout=8)
            entry = data.get(f"ISBN:{isbn}") if isinstance(data, dict) else None
            if isinstance(entry, dict) and entry.get("title"):
                lc, dewey = _extract_lc_and_dewey_from_ol(entry)
                authors = [a.get("name", "").strip() for a in (entry.get("authors") or []) if a.get("name")]
                pubs = [p.get("name", "").strip() for p in (entry.get("publishers") or []) if p.get("name")]
                subjs = [s.get("name", "").strip() for s in (entry.get("subjects") or [])[:10] if s.get("name")]
                ids = entry.get("identifiers") or {}
                i13 = (ids.get("isbn_13") or [""])[0]
                i10 = (ids.get("isbn_10") or [""])[0]
                cover = entry.get("cover") or {}
                out = {
                    "title": str(entry.get("title") or "").strip(),
                    "subtitle": str(entry.get("subtitle") or "").strip(),
                    "authors": authors,
                    "publisher": pubs[0] if pubs else "",
                    "publication_year": _parse_year(entry.get("publish_date")),
                    "page_count": entry.get("number_of_pages") if isinstance(entry.get("number_of_pages"), int) else None,
                    "isbn_13": str(i13),
                    "isbn_10": str(i10),
                    "lc_classification": lc,
                    "dewey_decimal": dewey,
                    "subjects": subjs,
                    "publisher_cover_url": str(cover.get("large") or cover.get("medium") or ""),
                    "source": "openlibrary",
                }
                return out

        if title:
            q_params = {"title": title, "limit": "3"}
            if author:
                q_params["author"] = author
            url = f"https://openlibrary.org/search.json?{urllib.parse.urlencode(q_params)}"
            _, _, data = http_json("GET", url, timeout=8)
            docs = data.get("docs") or []
            if docs:
                doc = docs[0]
                isbns = doc.get("isbn") or []
                i13 = next((x for x in isbns if len(clean_isbn_raw(x)) == 13), "")
                i10 = next((x for x in isbns if len(clean_isbn_raw(x)) == 10), "")
                cover_i = doc.get("cover_i")
                lc_list = doc.get("lcc") or []
                ddc_list = doc.get("ddc") or []
                out = {
                    "title": str(doc.get("title") or "").strip(),
                    "authors": [str(a).strip() for a in (doc.get("author_name") or [])[:4] if str(a).strip()],
                    "publisher": str((doc.get("publisher") or [""])[0]).strip(),
                    "publication_year": _parse_year(doc.get("first_publish_year")),
                    "page_count": doc.get("number_of_pages_median") if isinstance(doc.get("number_of_pages_median"), int) else None,
                    "isbn_13": i13,
                    "isbn_10": i10,
                    "lc_classification": str(lc_list[0]).strip() if lc_list else "",
                    "dewey_decimal": str(ddc_list[0]).strip() if ddc_list else "",
                    "subjects": [str(s).strip() for s in (doc.get("subject") or [])[:10] if str(s).strip()],
                    "publisher_cover_url": f"https://covers.openlibrary.org/b/id/{cover_i}-L.jpg" if cover_i else "",
                    "source": "openlibrary",
                }
    except Exception:
        pass
    return out


def enrich_google_books(isbn: str = "", title: str = "", author: str = "") -> dict[str, Any]:
    out: dict[str, Any] = {}
    try:
        if isbn:
            q = f"isbn:{isbn}"
        elif title:
            q = f'intitle:"{title}"'
            if author:
                q += f'+inauthor:"{author}"'
        else:
            return {}
        url = f"https://www.googleapis.com/books/v1/volumes?q={urllib.parse.quote(q)}&maxResults=3"
        _, _, data = http_json("GET", url, timeout=8)
        items = data.get("items") or []
        if not items:
            return {}
        vi = items[0].get("volumeInfo") or {}
        i13, i10 = "", ""
        for ident in vi.get("industryIdentifiers") or []:
            itype = ident.get("type", "")
            ival = str(ident.get("identifier", "")).strip()
            if itype == "ISBN_13":
                i13 = ival
            elif itype == "ISBN_10":
                i10 = ival
        img_links = vi.get("imageLinks") or {}
        cover_url = str(
            img_links.get("large")
            or img_links.get("medium")
            or img_links.get("thumbnail")
            or img_links.get("smallThumbnail")
            or ""
        ).replace("http://", "https://")
        out = {
            "title": str(vi.get("title") or "").strip(),
            "subtitle": str(vi.get("subtitle") or "").strip(),
            "authors": [str(a).strip() for a in (vi.get("authors") or []) if str(a).strip()],
            "publisher": str(vi.get("publisher") or "").strip(),
            "publication_year": _parse_year(vi.get("publishedDate")),
            "page_count": vi.get("pageCount") if isinstance(vi.get("pageCount"), int) and vi.get("pageCount") > 0 else None,
            "language": str(vi.get("language") or "en").strip(),
            "isbn_13": i13,
            "isbn_10": i10,
            "description": re.sub(r"<[^>]+>", " ", str(vi.get("description") or "")).strip(),
            "subjects": [str(c).strip() for c in (vi.get("categories") or []) if str(c).strip()],
            "publisher_cover_url": cover_url,
            "source": "google_books",
        }
    except Exception:
        pass
    return out


def enrich_bibliographic_metadata(record: dict[str, Any]) -> dict[str, Any]:
    """Merges verified Open Library & Google Books data without overwriting photo-observed accuracy."""
    isbn13, isbn10 = clean_and_convert_isbns(record.get("isbn_13", ""), record.get("isbn_10", ""))
    lookup_isbn = isbn13 or isbn10
    title = str(record.get("title") or "").strip()
    authors = record.get("authors") or []
    first_author = authors[0] if authors else ""

    sources = [s for s in str(record.get("enrichment_sources") or "").split(",") if s]

    gb = enrich_google_books(isbn=lookup_isbn, title=title, author=first_author)
    ol = enrich_openlibrary(isbn=lookup_isbn, title=title, author=first_author)

    merged = dict(record)
    for ext in (ol, gb):
        if not ext:
            continue
        if ext.get("source") and ext["source"] not in sources:
            sources.append(ext["source"])
        ext_i13, ext_i10 = clean_and_convert_isbns(ext.get("isbn_13", ""), ext.get("isbn_10", ""))
        if not isbn13 and ext_i13:
            isbn13 = ext_i13
        if not isbn10 and ext_i10:
            isbn10 = ext_i10
        if not merged.get("title") and ext.get("title"):
            merged["title"] = ext["title"]
        if not merged.get("subtitle") and ext.get("subtitle"):
            merged["subtitle"] = ext["subtitle"]
        if not merged.get("authors") and ext.get("authors"):
            merged["authors"] = ext["authors"]
        if not merged.get("publisher") and ext.get("publisher"):
            merged["publisher"] = ext["publisher"]
        if not merged.get("publication_year") and ext.get("publication_year"):
            merged["publication_year"] = ext["publication_year"]
        if not merged.get("page_count") and ext.get("page_count"):
            merged["page_count"] = ext["page_count"]
        if not merged.get("lc_classification") and ext.get("lc_classification"):
            merged["lc_classification"] = ext["lc_classification"]
        if not merged.get("dewey_decimal") and ext.get("dewey_decimal"):
            merged["dewey_decimal"] = ext["dewey_decimal"]
        if not merged.get("publisher_cover_url") and ext.get("publisher_cover_url"):
            merged["publisher_cover_url"] = ext["publisher_cover_url"]
        if (not merged.get("default_description") or len(str(merged.get("default_description"))) < 40) and ext.get("description"):
            merged["default_description"] = str(ext["description"])[:1200]
        if ext.get("subjects"):
            existing_topics = list(merged.get("key_topics") or [])
            seen_t = {t.lower() for t in existing_topics}
            for subj in ext["subjects"][:5]:
                s_clean = str(subj).strip()
                if s_clean and len(s_clean) <= 45 and s_clean.lower() not in seen_t and len(existing_topics) < 10:
                    existing_topics.append(s_clean)
                    seen_t.add(s_clean.lower())
            merged["key_topics"] = existing_topics

    isbn13, isbn10 = clean_and_convert_isbns(isbn13, isbn10)
    merged["isbn_13"] = isbn13
    merged["isbn_10"] = isbn10
    merged["enrichment_sources"] = ",".join(sources)
    return merged


def classify_text_with_gemini_if_available(record: dict[str, Any]) -> dict[str, Any]:
    """Enriches an ISBN-only or text-looked-up book with fine-grained horticultural taxonomy via Gemini."""
    if not os.environ.get("GEMINI_API_KEY", "").strip():
        return record
    spec_list = "; ".join(CANONICAL_SPECIALTIES)
    role_list = "; ".join(CANONICAL_ROLES)
    prompt = (
        "Classify this book for a closely-related horticultural/botanical library catalog.\n"
        f"Title: {record.get('title', '')}\n"
        f"Subtitle: {record.get('subtitle', '')}\n"
        f"Authors: {', '.join(record.get('authors') or [])}\n"
        f"Publisher: {record.get('publisher', '')} ({record.get('publication_year') or ''})\n"
        f"Description: {record.get('default_description', '')[:800]}\n"
        f"Subjects: {', '.join(record.get('key_topics') or [])}\n\n"
        f"Specialties: {spec_list}\nRoles: {role_list}\n"
        "Return ONLY valid JSON with keys: primary_specialty, book_role, plant_taxa (array of 2-5 strings), "
        "key_topics (array of 5-8 granular strings), climate_region, skill_depth, default_description (2-3 crisp sentences if current is sparse)."
    )
    try:
        parsed, model = _call_gemini_json([{"text": prompt}], temperature=0.2)
        out = dict(record)
        if parsed.get("primary_specialty"):
            out["primary_specialty"] = str(parsed["primary_specialty"]).strip()
        if parsed.get("book_role"):
            out["book_role"] = str(parsed["book_role"]).strip()
        if isinstance(parsed.get("plant_taxa"), list) and parsed["plant_taxa"]:
            out["plant_taxa"] = [str(x).strip() for x in parsed["plant_taxa"][:6] if str(x).strip()]
        if isinstance(parsed.get("key_topics"), list) and parsed["key_topics"]:
            out["key_topics"] = [str(x).strip() for x in parsed["key_topics"][:8] if str(x).strip()]
        if parsed.get("climate_region"):
            out["climate_region"] = str(parsed["climate_region"]).strip()
        if parsed.get("skill_depth"):
            out["skill_depth"] = str(parsed["skill_depth"]).strip()
        if (not out.get("default_description") or len(out["default_description"]) < 50) and parsed.get("default_description"):
            out["default_description"] = str(parsed["default_description"]).strip()
        out["ai_model"] = model
        return out
    except Exception:
        return record


# ---------------------------------------------------------------------------
# Closely-Related Book Grouping & Companion Pairing Engine
# ---------------------------------------------------------------------------

def _norm_tokens(items: list[str]) -> set[str]:
    out: set[str] = set()
    stop = {"the", "and", "for", "with", "from", "book", "books", "guide", "gardening", "plants", "plant", "garden", "gardens", "horticulture"}
    for it in items:
        s = re.sub(r"[^a-z0-9\s-]", " ", str(it or "").lower()).strip()
        if s and s not in stop and len(s) > 2:
            out.add(s)
        for tok in s.split():
            if len(tok) > 3 and tok not in stop:
                out.add(tok)
    return out


def _norm_author_set(authors: list[str]) -> set[str]:
    out: set[str] = set()
    for a in authors:
        s = re.sub(r"[^a-z0-9\s]", "", str(a or "").lower()).strip()
        if len(s) >= 3:
            out.add(s)
    return out


def recompute_automatic_pairings(conn: sqlite3.Connection) -> None:
    """Recomputes weighted affinity pairings across closely-related books while keeping manual pins."""
    rows = conn.execute("SELECT * FROM books ORDER BY created_at ASC").fetchall()
    books = [_row_to_book_base(r) for r in rows]

    # Preserve manual pairs
    manual_pairs: set[tuple[str, str]] = set()
    for pr in conn.execute("SELECT book_a_id, book_b_id FROM book_pairings WHERE is_manual = 1"):
        a, b = sorted((pr["book_a_id"], pr["book_b_id"]))
        manual_pairs.add((a, b))

    conn.execute("DELETE FROM book_pairings WHERE is_manual = 0")
    if len(books) < 2:
        return

    # Compute document frequency of topics/taxa for IDF weighting
    doc_freq: Counter[str] = Counter()
    book_features: dict[str, dict[str, Any]] = {}
    for b in books:
        taxa_toks = _norm_tokens(b["plant_taxa"])
        topic_toks = _norm_tokens(b["key_topics"])
        for t in taxa_toks | topic_toks:
            doc_freq[t] += 1
        book_features[b["id"]] = {
            "authors": _norm_author_set(b["authors"]),
            "taxa": taxa_toks,
            "taxa_raw": {t.lower(): t for t in b["plant_taxa"]},
            "topics": topic_toks,
            "topics_raw": {t.lower(): t for t in b["key_topics"]},
            "specialty": (b["primary_specialty"] or "").strip(),
            "role": (b["book_role"] or "").strip(),
            "custom_group": (b["custom_group"] or "").strip().lower(),
            "lc_prefix": re.sub(r"\s+", "", (b["lc_classification"] or "").upper())[:5],
            "year": b["publication_year"],
        }

    n_books = len(books)
    candidates: list[tuple[float, str, str, str, str]] = []

    for i in range(n_books):
        ba = books[i]
        fa = book_features[ba["id"]]
        for j in range(i + 1, n_books):
            bb = books[j]
            fb = book_features[bb["id"]]
            pair_key = tuple(sorted((ba["id"], bb["id"])))
            if pair_key in manual_pairs:
                continue

            score = 0.0
            reasons: list[str] = []
            ptype = "specialty_companion"

            shared_authors = fa["authors"] & fb["authors"]
            if shared_authors:
                score += 0.45
                author_label = next(
                    (a for a in ba["authors"] if re.sub(r"[^a-z0-9\s]", "", a.lower()).strip() in shared_authors),
                    ba["authors"][0] if ba["authors"] else "Shared Author",
                )
                reasons.append(f"Author companion ({author_label})")
                ptype = "author_sibling"

            if fa["custom_group"] and fa["custom_group"] == fb["custom_group"]:
                score += 0.40
                reasons.append(f"Same shelf group ({ba['custom_group']})")

            shared_taxa = fa["taxa"] & fb["taxa"]
            if shared_taxa:
                taxa_union = fa["taxa"] | fb["taxa"]
                taxa_jacc = len(shared_taxa) / max(1, len(taxa_union))
                score += 0.30 + 0.18 * taxa_jacc
                nice_taxa = []
                for tk in sorted(shared_taxa):
                    nice_taxa.append(fa["taxa_raw"].get(tk) or fb["taxa_raw"].get(tk) or tk.title())
                reasons.append(f"Shared taxa: {', '.join(nice_taxa[:3])}")
                if ptype == "specialty_companion":
                    ptype = "shared_taxa"

            same_specialty = bool(
                fa["specialty"]
                and fa["specialty"] == fb["specialty"]
                and fa["specialty"] != "General Horticulture & Reference"
            )
            if same_specialty:
                score += 0.28
                reasons.append(f"Specialty: {fa['specialty']}")

            # Complementary Theory <-> Practice pairing within shared domain
            if same_specialty or shared_taxa:
                ra, rb = fa["role"], fb["role"]
                is_tp = (ra in THEORY_ROLES and rb in PRACTICE_ROLES) or (
                    rb in THEORY_ROLES and ra in PRACTICE_ROLES
                )
                if is_tp:
                    score += 0.24
                    ptype = "theory_practice"
                    reasons.insert(0, f"Theory <-> Practice ({ra} + {rb})")

            # IDF-weighted topic overlap
            shared_topics = fa["topics"] & fb["topics"]
            if shared_topics:
                idf_sum = sum(math.log((n_books + 1) / (doc_freq[t] + 0.5)) + 0.5 for t in shared_topics)
                norm_idf = min(0.35, idf_sum * 0.09)
                score += norm_idf
                if len(reasons) < 2:
                    nice_topics = [
                        fa["topics_raw"].get(t) or fb["topics_raw"].get(t) or t
                        for t in sorted(shared_topics)[:3]
                    ]
                    reasons.append(f"Shared topics: {', '.join(nice_topics)}")

            if fa["lc_prefix"] and len(fa["lc_prefix"]) >= 4 and fa["lc_prefix"] == fb["lc_prefix"]:
                score += 0.15
                reasons.append(f"Call class {fa['lc_prefix']}")

            if (same_specialty or shared_taxa) and fa["year"] and fb["year"]:
                gap = abs(int(fa["year"]) - int(fb["year"]))
                if gap >= 25:
                    score += 0.10
                    if ptype == "specialty_companion":
                        ptype = "era_dialogue"
                    y1, y2 = sorted((int(fa["year"]), int(fb["year"])))
                    reasons.append(f"Classic <-> Modern dialogue ({y1} & {y2})")

            score = min(0.99, round(score, 3))
            if score >= 0.32 and reasons:
                candidates.append((score, pair_key[0], pair_key[1], ptype, " • ".join(reasons[:3])))

    # Select top curated pairs (max 3 auto pairings per book to prevent clutter)
    candidates.sort(key=lambda x: x[0], reverse=True)
    deg: Counter[str] = Counter()
    ts = now_iso()
    for score, a_id, b_id, ptype, reason in candidates:
        if deg[a_id] >= 3 or deg[b_id] >= 3:
            continue
        conn.execute(
            """
            INSERT OR IGNORE INTO book_pairings
                (id, book_a_id, book_b_id, pairing_type, affinity_score, reason, is_manual, created_at)
            VALUES (?, ?, ?, ?, ?, ?, 0, ?)
            """,
            (make_id("pr"), a_id, b_id, ptype, score, reason, ts),
        )
        deg[a_id] += 1
        deg[b_id] += 1


def build_groupings(books: list[dict[str, Any]]) -> dict[str, list[dict[str, Any]]]:
    """Builds 5 distinct multi-lens groupings tailored for closely-related book libraries."""
    def pack(mapping: dict[str, list[str]], label_prefix: str = "") -> list[dict[str, Any]]:
        out = []
        for name, ids in mapping.items():
            uniq = list(dict.fromkeys(ids))
            if uniq:
                out.append({"name": name, "count": len(uniq), "book_ids": uniq, "axis": label_prefix})
        out.sort(key=lambda x: (-x["count"], x["name"].lower()))
        return out

    by_spec: dict[str, list[str]] = defaultdict(list)
    by_taxa: dict[str, list[str]] = defaultdict(list)
    by_role: dict[str, list[str]] = defaultdict(list)
    by_lineage: dict[str, list[str]] = defaultdict(list)
    by_era_region: dict[str, list[str]] = defaultdict(list)

    for b in books:
        bid = b["id"]
        spec = b.get("primary_specialty") or "General Horticulture & Reference"
        by_spec[spec].append(bid)

        role = b.get("book_role") or "Reference Encyclopedia"
        by_role[role].append(bid)

        taxa = b.get("plant_taxa") or []
        if taxa:
            for t in taxa[:4]:
                clean_t = str(t).strip()
                if clean_t:
                    by_taxa[clean_t].append(bid)
        else:
            by_taxa["General Flora / Unassigned"].append(bid)

        if b.get("custom_group"):
            by_lineage[f"Shelf: {b['custom_group']}"].append(bid)
        for a in (b.get("authors") or [])[:2]:
            if a:
                by_lineage[f"Author: {a}"].append(bid)
        if b.get("publisher"):
            by_lineage[f"Press: {b['publisher']}"].append(bid)

        yr = b.get("publication_year")
        if isinstance(yr, int):
            if yr < 1970:
                era = "Pre-1970 Classics & Vintage"
            elif yr < 2000:
                era = "1970–1999 Foundational References"
            else:
                era = "2000–Present Modern Editions"
        else:
            era = "Undated Editions"
        by_era_region[era].append(bid)
        if b.get("climate_region"):
            by_era_region[f"Region: {b['climate_region']}"].append(bid)

    return {
        "by_specialty": pack(by_spec, "specialty"),
        "by_taxa": pack(by_taxa, "taxa"),
        "by_role": pack(by_role, "role"),
        "by_lineage": pack(by_lineage, "lineage"),
        "by_era_region": pack(by_era_region, "era_region"),
    }


def build_stats(books: list[dict[str, Any]], pairings: list[dict[str, Any]]) -> dict[str, Any]:
    total_books = len(books)
    total_photos = sum(len(b.get("photos") or []) for b in books)
    total_annotations = sum(len(b.get("annotations") or []) for b in books)
    annotated_books = sum(1 for b in books if (b.get("annotations") or []))
    isbn_verified = sum(1 for b in books if b.get("isbn_13") or b.get("isbn_10"))
    multi_photo_books = sum(1 for b in books if len(b.get("photos") or []) >= 2)
    paired_book_ids: set[str] = set()
    for p in pairings:
        paired_book_ids.add(p["book_a_id"])
        paired_book_ids.add(p["book_b_id"])

    spec_counts = Counter(b.get("primary_specialty") or "General Horticulture & Reference" for b in books)
    role_counts = Counter(b.get("book_role") or "Reference Encyclopedia" for b in books)
    fmt_counts = Counter(b.get("binding_format") or "Unspecified" for b in books)
    cond_counts = Counter(b.get("physical_condition") or "Unspecified" for b in books)
    pub_counts = Counter(b.get("publisher") for b in books if b.get("publisher"))
    author_counts = Counter(a for b in books for a in (b.get("authors") or []) if a)
    decade_counts: Counter[str] = Counter()
    years: list[int] = []
    for b in books:
        yr = b.get("publication_year")
        if isinstance(yr, int) and 1450 <= yr <= 2035:
            years.append(yr)
            dec = (yr // 10) * 10
            decade_counts[f"{dec}s"] += 1

    return {
        "total_books": total_books,
        "total_photos": total_photos,
        "total_annotations": total_annotations,
        "annotated_books": annotated_books,
        "isbn_verified_books": isbn_verified,
        "multi_photo_books": multi_photo_books,
        "paired_books": len(paired_book_ids),
        "total_pairings": len(pairings),
        "specialty_count": len(spec_counts),
        "earliest_year": min(years) if years else None,
        "latest_year": max(years) if years else None,
        "by_specialty": [{"label": k, "count": v} for k, v in spec_counts.most_common()],
        "by_role": [{"label": k, "count": v} for k, v in role_counts.most_common()],
        "by_format": [{"label": k, "count": v} for k, v in fmt_counts.most_common()],
        "by_condition": [{"label": k, "count": v} for k, v in cond_counts.most_common()],
        "by_decade": sorted([{"label": k, "count": v} for k, v in decade_counts.items()], key=lambda x: x["label"]),
        "top_publishers": [{"label": k, "count": v} for k, v in pub_counts.most_common(8)],
        "top_authors": [{"label": k, "count": v} for k, v in author_counts.most_common(8)],
    }


# ---------------------------------------------------------------------------
# Duplicate ISBN & Fuzzy Title Detection Engine
# ---------------------------------------------------------------------------

_LEADING_ARTICLE_RE = re.compile(r"^(?:the|a|an)\s+", re.IGNORECASE)
_NON_ALNUM_RE = re.compile(r"[^a-z0-9]+")


def _normalize_title_for_dup(title: str) -> str:
    raw = unicodedata.normalize("NFKD", str(title or ""))
    ascii_ish = "".join(ch for ch in raw if not unicodedata.combining(ch)).lower().strip()
    cleaned = _NON_ALNUM_RE.sub(" ", ascii_ish).strip()
    stripped = _LEADING_ARTICLE_RE.sub("", cleaned).strip()
    return stripped if len(stripped) >= 4 else cleaned


def _author_surnames(authors: list[str] | None) -> set[str]:
    out: set[str] = set()
    for a in authors or []:
        parts = _NON_ALNUM_RE.sub(" ", str(a or "").lower()).split()
        if parts and len(parts[-1]) >= 2:
            out.add(parts[-1])
    return out


def _title_similarity(
    title_a: str,
    title_b: str,
    authors_a: list[str] | None = None,
    authors_b: list[str] | None = None,
) -> tuple[float, str, str]:
    """Return (score 0..1, match_type, reason) comparing two book titles (+ optional authors)."""
    na = _normalize_title_for_dup(title_a)
    nb = _normalize_title_for_dup(title_b)
    if not na or not nb:
        return 0.0, "", ""

    surnames_a = _author_surnames(authors_a)
    surnames_b = _author_surnames(authors_b)
    shared_authors = sorted(surnames_a & surnames_b)

    if na == nb:
        if shared_authors:
            return 1.0, "exact_title", f"Exact title match + shared author ({shared_authors[0].title()})"
        return 0.99, "exact_title", "Exact normalized title match"

    seq = difflib.SequenceMatcher(None, na, nb).ratio()
    ta = _norm_tokens(title_a)
    tb = _norm_tokens(title_b)
    tok_jacc = (len(ta & tb) / len(ta | tb)) if (ta and tb) else 0.0
    score = max(seq, 0.55 * seq + 0.45 * tok_jacc)

    shorter, longer = (na, nb) if len(na) <= len(nb) else (nb, na)
    if len(shorter) >= 10 and " " in shorter and longer.startswith(shorter + " "):
        score = max(score, 0.86)

    if min(len(na), len(nb)) < 6:
        score *= 0.6

    if shared_authors and score >= 0.62:
        score = min(0.98, score + 0.10)
        reason = f"{int(round(score * 100))}% title match + shared author ({shared_authors[0].title()})"
    else:
        reason = f"{int(round(score * 100))}% fuzzy title similarity"
    return round(score, 3), "fuzzy_title", reason


def _book_thumb_url(book: dict[str, Any]) -> str:
    photos = book.get("photos") or []
    if photos:
        pid = book.get("primary_photo_id")
        match = next((p for p in photos if p.get("id") == pid), photos[0])
        return str(match.get("thumb_url") or "")
    return str(book.get("publisher_cover_url") or "")


def _safe_dup_threshold(val: Any, default: float) -> float:
    try:
        t = float(val)
    except (TypeError, ValueError):
        return default
    if not math.isfinite(t):
        return default
    return max(0.55, min(0.99, t))


def compute_catalog_duplicates(
    books: list[dict[str, Any]],
    threshold: float = 0.78,
) -> dict[str, Any]:
    """Detect exact ISBN duplicates and fuzzy title duplicates across an in-memory book list."""
    threshold = _safe_dup_threshold(threshold, 0.78)
    pairs: list[dict[str, Any]] = []
    seen_pairs: set[tuple[str, str]] = set()
    by_book_id: dict[str, list[dict[str, Any]]] = defaultdict(list)

    def _record(a: dict[str, Any], b: dict[str, Any], match_type: str, score: float, reason: str) -> None:
        key = tuple(sorted((a["id"], b["id"])))
        if key in seen_pairs:
            return
        seen_pairs.add(key)
        severity = "high" if (match_type in ("exact_isbn", "exact_title") or score >= 0.88) else "medium"
        pair_obj = {
            "book_a_id": a["id"],
            "book_b_id": b["id"],
            "book_a_title": a["title"],
            "book_b_title": b["title"],
            "match_type": match_type,
            "severity": severity,
            "similarity": round(score, 3),
            "reason": reason,
        }
        pairs.append(pair_obj)
        by_book_id[a["id"]].append(
            {
                "book_id": b["id"],
                "title": b["title"],
                "authors": b.get("authors") or [],
                "isbn_13": b.get("isbn_13") or "",
                "publication_year": b.get("publication_year"),
                "thumb_url": _book_thumb_url(b),
                "match_type": match_type,
                "severity": severity,
                "similarity": round(score, 3),
                "reason": reason,
            }
        )
        by_book_id[b["id"]].append(
            {
                "book_id": a["id"],
                "title": a["title"],
                "authors": a.get("authors") or [],
                "isbn_13": a.get("isbn_13") or "",
                "publication_year": a.get("publication_year"),
                "thumb_url": _book_thumb_url(a),
                "match_type": match_type,
                "severity": severity,
                "similarity": round(score, 3),
                "reason": reason,
            }
        )

    # Pass 1: Exact ISBN-13 / ISBN-10 index (O(N))
    isbn_buckets: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for b in books:
        i13, i10 = clean_and_convert_isbns(b.get("isbn_13", ""), b.get("isbn_10", ""))
        canon = i13 or clean_isbn_raw(b.get("isbn_13", "")) or i10 or clean_isbn_raw(b.get("isbn_10", ""))
        if canon:
            isbn_buckets[canon].append(b)
    for canon, grp in isbn_buckets.items():
        if len(grp) < 2:
            continue
        for i in range(len(grp)):
            for j in range(i + 1, len(grp)):
                _record(grp[i], grp[j], "exact_isbn", 1.0, f"Exact ISBN match ({canon})")

    # Pass 2: Exact & fuzzy title comparisons
    n = len(books)
    for i in range(n):
        a = books[i]
        for j in range(i + 1, n):
            b = books[j]
            if tuple(sorted((a["id"], b["id"]))) in seen_pairs:
                continue
            score, mtype, reason = _title_similarity(
                a.get("title", ""),
                b.get("title", ""),
                a.get("authors"),
                b.get("authors"),
            )
            if score >= threshold:
                _record(a, b, mtype, score, reason)

    pairs.sort(key=lambda p: (-p["similarity"], p["book_a_title"].lower()))
    for bid in by_book_id:
        by_book_id[bid].sort(key=lambda m: (-m["similarity"], m["title"].lower()))

    return {
        "pairs": pairs,
        "by_book_id": dict(by_book_id),
        "duplicate_pair_count": len(pairs),
        "affected_book_count": len(by_book_id),
    }


def find_duplicate_books(
    conn: sqlite3.Connection | None = None,
    *,
    isbn_13: str = "",
    isbn_10: str = "",
    title: str = "",
    authors: list[str] | None = None,
    exclude_book_id: str = "",
    threshold: float = 0.72,
    limit: int = 10,
) -> list[dict[str, Any]]:
    """Find potential duplicate books by indexed ISBN match or fuzzy title similarity."""
    close_after = conn is None
    if conn is None:
        conn = get_db(read_only=True)
    try:
        threshold = _safe_dup_threshold(threshold, 0.72)
        cand_i13, cand_i10 = clean_and_convert_isbns(isbn_13, isbn_10)
        raw_i13 = cand_i13 or clean_isbn_raw(isbn_13)
        raw_i10 = cand_i10 or clean_isbn_raw(isbn_10)
        cand_title = (title or "").strip()

        matches: dict[str, dict[str, Any]] = {}

        def _thumb_for_book(bid: str, primary_pid: str, pub_cover: str) -> str:
            pr = None
            if primary_pid:
                pr = conn.execute("SELECT id, sha256 FROM book_photos WHERE id = ?", (primary_pid,)).fetchone()
            if not pr:
                pr = conn.execute(
                    "SELECT id, sha256 FROM book_photos WHERE book_id = ? ORDER BY sort_order ASC LIMIT 1",
                    (bid,),
                ).fetchone()
            if pr:
                vtag = str(pr["sha256"] or "")[:10]
                return f"/api/photos/{pr['id']}?thumb=1&v={vtag}" if vtag else f"/api/photos/{pr['id']}?thumb=1"
            return str(pub_cover or "")

        # 1. Fast indexed exact ISBN lookup (handles ISBN-10 <-> ISBN-13 equivalence)
        if raw_i13 or raw_i10:
            clauses: list[str] = []
            params: list[Any] = []
            if raw_i13:
                clauses.append("(isbn_13 != '' AND isbn_13 = ?)")
                params.append(raw_i13)
            if raw_i10:
                clauses.append("(isbn_10 != '' AND isbn_10 = ?)")
                params.append(raw_i10)
            sql = f"SELECT * FROM books WHERE ({' OR '.join(clauses)})"
            if exclude_book_id:
                sql += " AND id != ?"
                params.append(exclude_book_id)
            for row in conn.execute(sql, params).fetchall():
                bid = row["id"]
                matched_code = raw_i13 if (raw_i13 and row["isbn_13"] == raw_i13) else (row["isbn_10"] or raw_i10)
                matches[bid] = {
                    "book_id": bid,
                    "title": row["title"],
                    "subtitle": row["subtitle"],
                    "authors": _safe_json_list(row["authors_json"]),
                    "isbn_13": row["isbn_13"],
                    "isbn_10": row["isbn_10"],
                    "publication_year": row["publication_year"],
                    "custom_group": row["custom_group"],
                    "thumb_url": _thumb_for_book(bid, row["primary_photo_id"], row["publisher_cover_url"]),
                    "match_type": "exact_isbn",
                    "severity": "high",
                    "similarity": 1.0,
                    "reason": f"Exact ISBN match ({matched_code})",
                }

        # 2. Fuzzy title (+ author) matching
        if cand_title:
            rows = conn.execute(
                "SELECT id, title, subtitle, authors_json, isbn_13, isbn_10, publication_year, custom_group, primary_photo_id, publisher_cover_url FROM books"
            ).fetchall()
            for row in rows:
                bid = row["id"]
                if bid == exclude_book_id or bid in matches:
                    continue
                row_authors = _safe_json_list(row["authors_json"])
                score, mtype, reason = _title_similarity(cand_title, row["title"], authors, row_authors)
                if score >= threshold:
                    severity = "high" if (mtype == "exact_title" or score >= 0.88) else "medium"
                    matches[bid] = {
                        "book_id": bid,
                        "title": row["title"],
                        "subtitle": row["subtitle"],
                        "authors": row_authors,
                        "isbn_13": row["isbn_13"],
                        "isbn_10": row["isbn_10"],
                        "publication_year": row["publication_year"],
                        "custom_group": row["custom_group"],
                        "thumb_url": _thumb_for_book(bid, row["primary_photo_id"], row["publisher_cover_url"]),
                        "match_type": mtype,
                        "severity": severity,
                        "similarity": score,
                        "reason": reason,
                    }

        ranked = sorted(matches.values(), key=lambda m: (-m["similarity"], m["title"].lower()))
        return ranked[: max(1, min(limit, 25))]
    finally:
        if close_after:
            conn.close()


# ---------------------------------------------------------------------------
# Catalog Queries & Serialization
# ---------------------------------------------------------------------------

def _safe_json_list(raw: str | None) -> list[str]:
    if not raw:
        return []
    try:
        v = json.loads(raw)
        if isinstance(v, list):
            return [str(x).strip() for x in v if str(x).strip()]
    except Exception:
        pass
    return []


def _row_to_book_base(row: sqlite3.Row) -> dict[str, Any]:
    return {
        "id": row["id"],
        "title": row["title"],
        "subtitle": row["subtitle"],
        "authors": _safe_json_list(row["authors_json"]),
        "contributors": _safe_json_list(row["contributors_json"]),
        "isbn_13": row["isbn_13"],
        "isbn_10": row["isbn_10"],
        "publisher": row["publisher"],
        "publication_year": row["publication_year"],
        "edition": row["edition"],
        "binding_format": row["binding_format"],
        "page_count": row["page_count"],
        "language": row["language"],
        "lc_classification": row["lc_classification"],
        "dewey_decimal": row["dewey_decimal"],
        "physical_condition": row["physical_condition"],
        "condition_notes": row["condition_notes"],
        "default_description": row["default_description"],
        "primary_specialty": row["primary_specialty"],
        "book_role": row["book_role"],
        "plant_taxa": _safe_json_list(row["plant_taxa_json"]),
        "key_topics": _safe_json_list(row["key_topics_json"]),
        "climate_region": row["climate_region"],
        "skill_depth": row["skill_depth"],
        "custom_group": row["custom_group"],
        "primary_photo_id": row["primary_photo_id"],
        "publisher_cover_url": row["publisher_cover_url"],
        "source_type": row["source_type"],
        "ai_model": row["ai_model"],
        "enrichment_sources": row["enrichment_sources"],
        "created_at": row["created_at"],
        "updated_at": row["updated_at"],
    }


def get_full_catalog(conn: sqlite3.Connection | None = None) -> dict[str, Any]:
    close_after = conn is None
    if conn is None:
        conn = get_db(read_only=True)
    try:
        book_rows = conn.execute("SELECT * FROM books ORDER BY created_at DESC").fetchall()
        photo_rows = conn.execute("SELECT * FROM book_photos ORDER BY sort_order ASC, created_at ASC").fetchall()
        ann_rows = conn.execute("SELECT * FROM book_annotations ORDER BY is_pinned DESC, created_at DESC").fetchall()
        pair_rows = conn.execute("SELECT * FROM book_pairings ORDER BY is_manual DESC, affinity_score DESC").fetchall()

        photos_by_book: dict[str, list[dict[str, Any]]] = defaultdict(list)
        pdir = photos_dir()
        for pr in photo_rows:
            vtag = str(pr["sha256"] or "")[:10]
            q_full = f"?v={vtag}" if vtag else ""
            q_thumb = f"?thumb=1&v={vtag}" if vtag else "?thumb=1"
            align_st = pr["align_status"] if "align_status" in pr.keys() else ""
            photos_by_book[pr["book_id"]].append(
                {
                    "id": pr["id"],
                    "book_id": pr["book_id"],
                    "gphoto_media_id": pr["gphoto_media_id"],
                    "file_name": pr["file_name"],
                    "thumb_name": pr["thumb_name"],
                    "url": f"/api/photos/{pr['id']}{q_full}",
                    "thumb_url": f"/api/photos/{pr['id']}{q_thumb}",
                    "width": pr["width"],
                    "height": pr["height"],
                    "photo_role": pr["photo_role"],
                    "sort_order": pr["sort_order"],
                    "captured_ts_ms": pr["captured_ts_ms"],
                    "sha256": pr["sha256"],
                    "align_status": align_st,
                    "has_original": (pdir / f"{pr['id']}_orig.jpg").exists(),
                    "created_at": pr["created_at"],
                }
            )

        anns_by_book: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for ar in ann_rows:
            anns_by_book[ar["book_id"]].append(
                {
                    "id": ar["id"],
                    "book_id": ar["book_id"],
                    "note_type": ar["note_type"],
                    "content": ar["content"],
                    "author_label": ar["author_label"],
                    "is_pinned": bool(ar["is_pinned"]),
                    "created_at": ar["created_at"],
                    "updated_at": ar["updated_at"],
                }
            )

        books: list[dict[str, Any]] = []
        book_map: dict[str, dict[str, Any]] = {}
        for br in book_rows:
            b = _row_to_book_base(br)
            b["photos"] = photos_by_book.get(b["id"], [])
            if not b["primary_photo_id"] and b["photos"]:
                b["primary_photo_id"] = b["photos"][0]["id"]
            b["annotations"] = anns_by_book.get(b["id"], [])
            b["pairings"] = []
            books.append(b)
            book_map[b["id"]] = b

        pairings: list[dict[str, Any]] = []
        for pr in pair_rows:
            a_id, b_id = pr["book_a_id"], pr["book_b_id"]
            if a_id not in book_map or b_id not in book_map:
                continue
            p_obj = {
                "id": pr["id"],
                "book_a_id": a_id,
                "book_b_id": b_id,
                "book_a_title": book_map[a_id]["title"],
                "book_b_title": book_map[b_id]["title"],
                "pairing_type": pr["pairing_type"],
                "affinity_score": pr["affinity_score"],
                "reason": pr["reason"],
                "is_manual": bool(pr["is_manual"]),
                "created_at": pr["created_at"],
            }
            pairings.append(p_obj)
            book_map[a_id]["pairings"].append(
                {
                    "id": pr["id"],
                    "partner_id": b_id,
                    "partner_title": book_map[b_id]["title"],
                    "pairing_type": pr["pairing_type"],
                    "affinity_score": pr["affinity_score"],
                    "reason": pr["reason"],
                    "is_manual": bool(pr["is_manual"]),
                }
            )
            book_map[b_id]["pairings"].append(
                {
                    "id": pr["id"],
                    "partner_id": a_id,
                    "partner_title": book_map[a_id]["title"],
                    "pairing_type": pr["pairing_type"],
                    "affinity_score": pr["affinity_score"],
                    "reason": pr["reason"],
                    "is_manual": bool(pr["is_manual"]),
                }
            )

        groupings = build_groupings(books)
        stats = build_stats(books, pairings)
        dup_info = compute_catalog_duplicates(books)
        for b in books:
            b["possible_duplicates"] = dup_info["by_book_id"].get(b["id"], [])
        stats["duplicate_pair_count"] = dup_info["duplicate_pair_count"]
        stats["possible_duplicate_books"] = dup_info["affected_book_count"]
        feedback_list: list[dict[str, Any]] = []
        try:
            fb_rows = conn.execute("SELECT * FROM reviewer_feedback ORDER BY created_at DESC").fetchall()
            for fr in fb_rows:
                keys = fr.keys()
                raw_email = fr["contact_email"] if "contact_email" in keys else ""
                feedback_list.append(
                    {
                        "id": fr["id"],
                        "reviewer_name": fr["reviewer_name"],
                        "has_email": bool(raw_email),
                        "masked_email": mask_email(raw_email),
                        "category": fr["category"],
                        "sentiment": fr["sentiment"],
                        "view_context": fr["view_context"],
                        "book_id": fr["book_id"],
                        "book_title": fr["book_title"],
                        "message": fr["message"],
                        "status": fr["status"],
                        "notified_at": fr["notified_at"] if "notified_at" in keys else "",
                        "notified_change_id": fr["notified_change_id"] if "notified_change_id" in keys else "",
                        "created_at": fr["created_at"],
                    }
                )
        except sqlite3.OperationalError:
            feedback_list = []
        changelog_list = list_changelog_entries(conn, limit=60)
        stats["feedback_total"] = len(feedback_list)
        stats["feedback_open"] = sum(1 for f in feedback_list if f["status"] == "open")
        return {
            "books": books,
            "pairings": pairings,
            "groupings": groupings,
            "stats": stats,
            "feedback": feedback_list,
            "changelog": changelog_list,
        }
    finally:
        if close_after:
            conn.close()


def filter_catalog(catalog: dict[str, Any], qs: dict[str, list[str]]) -> dict[str, Any]:
    q = (qs.get("q", [""])[0] or "").strip().lower()
    specialty = (qs.get("specialty", [""])[0] or "").strip()
    role = (qs.get("role", [""])[0] or "").strip()
    annotated = (qs.get("annotated", [""])[0] or "").strip().lower() in ("1", "true", "yes")
    if not (q or specialty or role or annotated):
        return catalog

    filtered_books: list[dict[str, Any]] = []
    for b in catalog["books"]:
        if specialty and b.get("primary_specialty") != specialty:
            continue
        if role and b.get("book_role") != role:
            continue
        if annotated and not b.get("annotations"):
            continue
        if q:
            hay = " ".join(
                [
                    b.get("title", ""),
                    b.get("subtitle", ""),
                    " ".join(b.get("authors") or []),
                    b.get("isbn_13", ""),
                    b.get("isbn_10", ""),
                    b.get("publisher", ""),
                    b.get("primary_specialty", ""),
                    b.get("book_role", ""),
                    " ".join(b.get("plant_taxa") or []),
                    " ".join(b.get("key_topics") or []),
                    b.get("custom_group", ""),
                    b.get("default_description", ""),
                    " ".join(a.get("content", "") for a in (b.get("annotations") or [])),
                ]
            ).lower()
            if q not in hay:
                continue
        filtered_books.append(b)

    keep_ids = {b["id"] for b in filtered_books}
    filtered_pairings = [
        p for p in catalog["pairings"] if p["book_a_id"] in keep_ids and p["book_b_id"] in keep_ids
    ]
    return {
        "books": filtered_books,
        "pairings": filtered_pairings,
        "groupings": build_groupings(filtered_books),
        "stats": build_stats(filtered_books, filtered_pairings),
        "feedback": catalog.get("feedback") or [],
        "changelog": catalog.get("changelog") or [],
    }


# ---------------------------------------------------------------------------
# Immutable Point-in-Time Snapshot & Revision Vault
# ---------------------------------------------------------------------------

class SnapshotManager:
    @staticmethod
    def _file_sha256(path: Path) -> str:
        h = hashlib.sha256()
        with path.open("rb") as fh:
            for chunk in iter(lambda: fh.read(65536), b""):
                h.update(chunk)
        return h.hexdigest()

    @classmethod
    def create_snapshot(cls, trigger: str = "manual", label: str = "") -> dict[str, Any]:
        ts_slug = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%d_%H%M%S")
        snap_id = f"snap_{ts_slug}_{secrets.token_hex(3)}"
        sdir = snapshots_dir() / snap_id
        sdir.mkdir(parents=True, exist_ok=True)
        snap_db = sdir / "catalog.sqlite"
        snap_json = sdir / "catalog_export.json"
        manifest_file = sdir / "manifest.json"

        with DB_LOCK:
            src = get_db()
            dst = sqlite3.connect(str(snap_db), timeout=15.0)
            try:
                dst.execute("PRAGMA journal_mode=DELETE;")
                src.backup(dst, pages=100, sleep=0.01)
                dst.commit()
                chk = dst.execute("PRAGMA integrity_check;").fetchone()
                if not chk or str(chk[0]).lower() != "ok":
                    raise RuntimeError(f"Snapshot integrity check failed: {chk}")
                catalog = get_full_catalog(src)
            finally:
                dst.close()
                src.close()

        sha = cls._file_sha256(snap_db)
        size_bytes = snap_db.stat().st_size
        snap_json.write_text(json.dumps(catalog, indent=2), encoding="utf-8")

        photo_manifest: dict[str, str] = {}
        for b in catalog["books"]:
            for ph in b.get("photos") or []:
                photo_manifest[ph["id"]] = ph.get("sha256", "")

        manifest = {
            "id": snap_id,
            "created_at": now_iso(),
            "trigger": trigger,
            "label": (label or "").strip() or f"{trigger.replace('_', ' ').title()} Snapshot",
            "sha256": sha,
            "size_bytes": size_bytes,
            "integrity": "verified",
            "book_count": len(catalog["books"]),
            "photo_count": sum(len(b.get("photos") or []) for b in catalog["books"]),
            "annotation_count": sum(len(b.get("annotations") or []) for b in catalog["books"]),
            "pairing_count": len(catalog["pairings"]),
            "photo_manifest": photo_manifest,
        }
        manifest_file.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
        cls.prune_old_auto_snapshots()
        add_log(
            f"Snapshot {snap_id} created ({trigger}: {manifest['book_count']} books, {manifest['annotation_count']} annotations)",
            "info",
        )
        return manifest

    @classmethod
    def ensure_baseline(cls) -> None:
        if not cls.list_snapshots():
            cls.create_snapshot(trigger="baseline", label="Initial Empty Vault Baseline")

    @classmethod
    def list_snapshots(cls) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        sroot = snapshots_dir()
        if not sroot.exists():
            return out
        for child in sorted(sroot.iterdir(), reverse=True):
            if not child.is_dir():
                continue
            mf = child / "manifest.json"
            dbf = child / "catalog.sqlite"
            if not mf.exists() or not dbf.exists():
                continue
            try:
                meta = json.loads(mf.read_text(encoding="utf-8"))
                meta["exists"] = True
                meta.pop("photo_manifest", None)
                out.append(meta)
            except Exception:
                continue
        out.sort(key=lambda x: x.get("created_at", ""), reverse=True)
        return out

    @classmethod
    def prune_old_auto_snapshots(cls) -> None:
        snaps = cls.list_snapshots()
        auto_snaps = [s for s in snaps if s.get("trigger") not in ("manual", "baseline")]
        if len(auto_snaps) <= MAX_AUTO_SNAPSHOTS:
            return
        for old in auto_snaps[MAX_AUTO_SNAPSHOTS:]:
            sid = old.get("id", "")
            if sid and re.fullmatch(r"snap_[0-9a-zA-Z_]+", sid):
                shutil.rmtree(snapshots_dir() / sid, ignore_errors=True)

    @classmethod
    def _resolve_snapshot_dir(cls, snap_id: str) -> Path:
        if not re.fullmatch(r"snap_[0-9a-zA-Z_]+", snap_id or ""):
            raise ValueError("Invalid snapshot ID")
        sdir = snapshots_dir() / snap_id
        if not (sdir / "catalog.sqlite").exists() or not (sdir / "manifest.json").exists():
            raise FileNotFoundError(f"Snapshot {snap_id} not found")
        return sdir

    @classmethod
    def verify_snapshot(cls, snap_id: str) -> tuple[Path, dict[str, Any]]:
        sdir = cls._resolve_snapshot_dir(snap_id)
        manifest = json.loads((sdir / "manifest.json").read_text(encoding="utf-8"))
        dbf = sdir / "catalog.sqlite"
        actual_sha = cls._file_sha256(dbf)
        if manifest.get("sha256") and actual_sha != manifest["sha256"]:
            raise RuntimeError("Snapshot SHA-256 checksum mismatch! File may be corrupted.")
        dbf_uri = f"file:{urllib.parse.quote(str(dbf))}?mode=ro"
        conn = sqlite3.connect(dbf_uri, uri=True, timeout=10.0)
        try:
            chk = conn.execute("PRAGMA integrity_check;").fetchone()
            if not chk or str(chk[0]).lower() != "ok":
                raise RuntimeError(f"Snapshot SQLite integrity check failed: {chk}")
        finally:
            conn.close()
        return sdir, manifest

    @classmethod
    def diff_snapshot(cls, snap_id: str) -> dict[str, Any]:
        sdir, manifest = cls.verify_snapshot(snap_id)
        dbf = sdir / "catalog.sqlite"
        dbf_uri = f"file:{urllib.parse.quote(str(dbf))}?mode=ro"
        snap_conn = sqlite3.connect(dbf_uri, uri=True, timeout=10.0)
        snap_conn.row_factory = sqlite3.Row
        try:
            snap_cat = get_full_catalog(snap_conn)
        finally:
            snap_conn.close()

        with DB_LOCK:
            live_cat = get_full_catalog()

        snap_books = {b["id"]: b for b in snap_cat["books"]}
        live_books = {b["id"]: b for b in live_cat["books"]}

        # What restoring THIS snapshot would change relative to live DB:
        would_restore_deleted = [
            {"id": bid, "title": b["title"], "authors": b["authors"]}
            for bid, b in snap_books.items()
            if bid not in live_books
        ]
        would_remove_newer = [
            {"id": bid, "title": b["title"], "authors": b["authors"]}
            for bid, b in live_books.items()
            if bid not in snap_books
        ]
        modified_books = []
        for bid in set(snap_books.keys()) & set(live_books.keys()):
            sb, lb = snap_books[bid], live_books[bid]
            changed_fields = []
            for fld in ("title", "subtitle", "isbn_13", "primary_specialty", "book_role", "default_description", "custom_group"):
                if sb.get(fld) != lb.get(fld):
                    changed_fields.append(fld)
            if len(sb.get("annotations") or []) != len(lb.get("annotations") or []):
                changed_fields.append("annotations")
            if len(sb.get("photos") or []) != len(lb.get("photos") or []):
                changed_fields.append("photos")
            if changed_fields:
                modified_books.append({"id": bid, "title": lb["title"], "changed_fields": changed_fields})

        snap_ann_total = sum(len(b.get("annotations") or []) for b in snap_cat["books"])
        live_ann_total = sum(len(b.get("annotations") or []) for b in live_cat["books"])

        return {
            "snapshot_id": snap_id,
            "manifest": {k: v for k, v in manifest.items() if k != "photo_manifest"},
            "live_book_count": len(live_books),
            "snapshot_book_count": len(snap_books),
            "would_restore_books": would_restore_deleted,
            "would_remove_books": would_remove_newer,
            "modified_books": modified_books,
            "annotation_delta": snap_ann_total - live_ann_total,
        }

    @classmethod
    def build_snapshot_zip(cls, snap_id: str) -> bytes:
        sdir, _ = cls.verify_snapshot(snap_id)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for fname in ("catalog.sqlite", "manifest.json", "catalog_export.json"):
                fp = sdir / fname
                if fp.exists():
                    zf.write(fp, arcname=f"{snap_id}/{fname}")
        return buf.getvalue()

    @classmethod
    def restore_snapshot(cls, snap_id: str) -> dict[str, Any]:
        sdir, manifest = cls.verify_snapshot(snap_id)
        # Always save a pre-restore safety snapshot first so rollback is 100% reversible
        safety = cls.create_snapshot(
            trigger="pre_restore_safety",
            label=f"Auto-Safety before restoring {snap_id}",
        )
        dbf = sdir / "catalog.sqlite"
        dbf_uri = f"file:{urllib.parse.quote(str(dbf))}?mode=ro"
        with DB_LOCK:
            src = sqlite3.connect(dbf_uri, uri=True, timeout=15.0)
            dst = get_db()
            try:
                src.backup(dst)
                dst.commit()
                dst.execute("PRAGMA journal_mode=WAL;")
                dst.execute("PRAGMA wal_autocheckpoint=1000;")
                dst.execute("PRAGMA wal_checkpoint(TRUNCATE);")
                chk = dst.execute("PRAGMA integrity_check;").fetchone()
                if not chk or str(chk[0]).lower() != "ok":
                    raise RuntimeError(f"Post-restore integrity check failed: {chk}")
            finally:
                src.close()
                dst.close()

        add_log(
            f"Restored revision {snap_id} ({manifest.get('book_count', 0)} books); pre-restore safety saved as {safety['id']}",
            "success",
        )
        return {"restored_id": snap_id, "safety_snapshot_id": safety["id"]}


def note_edit_for_milestone_snapshot(reason: str = "Catalog edits checkpoint") -> None:
    global _EDITS_SINCE_SNAPSHOT
    should_snap = False
    with _EDIT_COUNTER_LOCK:
        _EDITS_SINCE_SNAPSHOT += 1
        if _EDITS_SINCE_SNAPSHOT >= AUTO_EDIT_SNAPSHOT_THRESHOLD:
            _EDITS_SINCE_SNAPSHOT = 0
            should_snap = True
    if should_snap:
        try:
            SnapshotManager.create_snapshot(trigger="auto_edit", label=reason)
        except Exception as exc:
            add_log(f"Auto-edit snapshot failed: {exc}", "warn")


# ---------------------------------------------------------------------------
# Book Creation, Rescan, Merge, Split, and Album Sync Pipeline
# ---------------------------------------------------------------------------

def _normalize_specialty(raw: str) -> str:
    s = (raw or "").strip()
    if not s:
        return "General Horticulture & Reference"
    low = s.lower()
    for canon in CANONICAL_SPECIALTIES:
        if canon.lower() == low:
            return canon
    # Partial keyword mapping for close matches
    kw_map = [
        (("propagat", "graft", "seed", "cutting"), "Plant Propagation & Grafting"),
        (("soil", "compost", "mycorrhiz", "fertiliz", "humus"), "Soil Science & Composting"),
        (("tree", "shrub", "arbor", "prun", "woody", "conifer", "maple", "oak"), "Arboriculture & Woody Plants"),
        (("perennial", "bulb", "grass", "border", "annual", "dahlia", "iris"), "Herbaceous Perennials & Bulbs"),
        (("orchid", "succulent", "cact", "tropical", "houseplant", "epiphyte", "fern", "bonsai"), "Orchids, Succulents & Tropicals"),
        (("flora", "taxonom", "identif", "field guide", "key to", "botany"), "Floras, Taxonomy & Plant ID"),
        (("design", "landscape", "japanese", "architect", "aesthetic", "courtyard"), "Landscape & Garden Design"),
        (("vegetab", "fruit", "orchard", "pomolog", "edible", "berry", "kitchen garden"), "Pomology, Vegetables & Edibles"),
        (("herb", "ethnobot", "medicinal", "culinary", "spice", "dye"), "Herbs, Ethnobotany & Medicinals"),
        (("native", "ecolog", "pollinat", "prairie", "meadow", "rewild", "wildflower"), "Ecological & Native Flora"),
        (("greenhouse", "hydropon", "conservatory", "indoor", "terrarium"), "Greenhouse & Controlled Environment"),
        (("pest", "disease", "patholog", "ipm", "weed", "insect", "fung"), "Plant Pathology, Pests & IPM"),
        (("illustration", "botanical art", "history", "herbarium", "vintage"), "Botanical Art & Garden History"),
    ]
    for kws, canon in kw_map:
        if any(k in low for k in kws):
            return canon
    return s[:64]


def _normalize_role(raw: str) -> str:
    s = (raw or "").strip()
    if not s:
        return "Reference Encyclopedia"
    low = s.lower()
    for canon in CANONICAL_ROLES:
        if canon.lower() == low:
            return canon
    if any(k in low for k in ("field", "flora", "ident")):
        return "Field Guide / Flora"
    if any(k in low for k in ("manual", "how", "practical", "cultiv", "handbook")):
        return "Practical Manual"
    if "monograph" in low:
        return "Botanical Monograph"
    if any(k in low for k in ("encyclop", "dictionary", "compend", "reference")):
        return "Reference Encyclopedia"
    if any(k in low for k in ("design", "landscape", "aesthetic")):
        return "Garden Design & Aesthetics"
    if any(k in low for k in ("scientif", "academ", "textbook", "physiol")):
        return "Scientific / Academic"
    if any(k in low for k in ("histor", "art", "illustrat")):
        return "Historical / Botanical Art"
    return s[:48]


def create_book_from_stored_photos(
    stored_photos: list[dict[str, Any]],
    source_type: str = "google_photos",
    custom_group: str = "",
) -> dict[str, Any]:
    """Runs Gemini Vision + ISBN bibliographic enrichment and inserts a new book + photos into SQLite."""
    jpeg_list = [p["full_bytes"] for p in stored_photos[:8]]
    ai: dict[str, Any] = {}
    sources: list[str] = []
    try:
        ai = analyze_book_photos_with_gemini(jpeg_list)
        sources.append("gemini_vision")
    except Exception as exc:
        add_log(f"Gemini Vision analysis failed (storing raw photo record): {exc}", "warn")
        ai = {
            "title": f"Uncataloged Volume ({dt.datetime.now().strftime('%Y-%m-%d %H:%M')})",
            "default_description": "Photo archived. Run Re-Scan with AI or edit details manually to complete cataloging.",
        }

    isbn13, isbn10 = clean_and_convert_isbns(ai.get("isbn_13", ""), ai.get("isbn_10", ""))
    record = {
        "title": str(ai.get("title") or "Untitled Volume").strip(),
        "subtitle": str(ai.get("subtitle") or "").strip(),
        "authors": [str(a).strip() for a in (ai.get("authors") or []) if str(a).strip()][:8],
        "contributors": [str(c).strip() for c in (ai.get("contributors") or []) if str(c).strip()][:8],
        "isbn_13": isbn13,
        "isbn_10": isbn10,
        "publisher": str(ai.get("publisher") or "").strip(),
        "publication_year": _parse_year(ai.get("publication_year")),
        "edition": str(ai.get("edition") or "").strip(),
        "binding_format": str(ai.get("binding_format") or "").strip(),
        "page_count": ai.get("page_count") if isinstance(ai.get("page_count"), int) and ai.get("page_count") > 0 else None,
        "language": str(ai.get("language") or "en").strip()[:12],
        "lc_classification": "",
        "dewey_decimal": "",
        "physical_condition": str(ai.get("physical_condition") or "").strip(),
        "condition_notes": str(ai.get("condition_notes") or "").strip(),
        "default_description": str(ai.get("default_description") or "").strip(),
        "primary_specialty": _normalize_specialty(str(ai.get("primary_specialty") or "")),
        "book_role": _normalize_role(str(ai.get("book_role") or "")),
        "plant_taxa": [str(x).strip() for x in (ai.get("plant_taxa") or []) if str(x).strip()][:8],
        "key_topics": [str(x).strip() for x in (ai.get("key_topics") or []) if str(x).strip()][:10],
        "climate_region": str(ai.get("climate_region") or "").strip(),
        "skill_depth": str(ai.get("skill_depth") or "").strip(),
        "custom_group": (custom_group or "").strip(),
        "publisher_cover_url": "",
        "ai_model": str(ai.get("_model") or ""),
        "enrichment_sources": ",".join(sources),
    }

    # Authoritative enrichment via Open Library + Google Books
    record = enrich_bibliographic_metadata(record)

    photo_roles = ai.get("photo_roles") if isinstance(ai.get("photo_roles"), list) else []
    best_idx = ai.get("best_cover_index", 0)
    if not isinstance(best_idx, int) or not (0 <= best_idx < len(stored_photos)):
        best_idx = 0
    primary_photo_id = stored_photos[best_idx]["id"]

    book_id = make_id("bk")
    ts = now_iso()

    with DB_LOCK:
        conn = get_db()
        try:
            conn.execute(
                """
                INSERT INTO books (
                    id, title, subtitle, authors_json, contributors_json, isbn_13, isbn_10,
                    publisher, publication_year, edition, binding_format, page_count, language,
                    lc_classification, dewey_decimal, physical_condition, condition_notes,
                    default_description, primary_specialty, book_role, plant_taxa_json,
                    key_topics_json, climate_region, skill_depth, custom_group,
                    primary_photo_id, publisher_cover_url, source_type, ai_model,
                    enrichment_sources, created_at, updated_at
                ) VALUES (
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                )
                """,
                (
                    book_id,
                    record["title"],
                    record["subtitle"],
                    json.dumps(record["authors"]),
                    json.dumps(record["contributors"]),
                    record["isbn_13"],
                    record["isbn_10"],
                    record["publisher"],
                    record["publication_year"],
                    record["edition"],
                    record["binding_format"],
                    record["page_count"],
                    record["language"],
                    record["lc_classification"],
                    record["dewey_decimal"],
                    record["physical_condition"],
                    record["condition_notes"],
                    record["default_description"],
                    record["primary_specialty"],
                    record["book_role"],
                    json.dumps(record["plant_taxa"]),
                    json.dumps(record["key_topics"]),
                    record["climate_region"],
                    record["skill_depth"],
                    record["custom_group"],
                    primary_photo_id,
                    record["publisher_cover_url"],
                    source_type,
                    record["ai_model"],
                    record["enrichment_sources"],
                    ts,
                    ts,
                ),
            )
            for idx, ph in enumerate(stored_photos):
                role = ph.get("photo_role") or (
                    str(photo_roles[idx]) if idx < len(photo_roles) and str(photo_roles[idx]) in VALID_PHOTO_ROLES else "cover"
                )
                conn.execute(
                    """
                    INSERT INTO book_photos (
                        id, book_id, gphoto_media_id, source_url, file_name, thumb_name,
                        width, height, photo_role, sort_order, captured_ts_ms, sha256, align_status, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        ph["id"],
                        book_id,
                        ph.get("gphoto_media_id"),
                        ph.get("source_url", ""),
                        ph["file_name"],
                        ph["thumb_name"],
                        ph.get("width", 0),
                        ph.get("height", 0),
                        role,
                        idx,
                        int(ph.get("captured_ts_ms", 0) or 0),
                        ph.get("sha256", ""),
                        ph.get("align_status", ""),
                        ts,
                    ),
                )
            recompute_automatic_pairings(conn)
            dup_warnings = find_duplicate_books(
                conn,
                isbn_13=record["isbn_13"],
                isbn_10=record["isbn_10"],
                title=record["title"],
                authors=record["authors"],
                exclude_book_id=book_id,
                threshold=0.78,
                limit=5,
            )
            conn.commit()
        finally:
            conn.close()

    primary_thumb = ""
    if stored_photos and primary_photo_id:
        p0 = stored_photos[best_idx]
        vtag = str(p0.get("sha256") or "")[:10]
        primary_thumb = f"/api/photos/{primary_photo_id}?thumb=1&v={vtag}" if vtag else f"/api/photos/{primary_photo_id}?thumb=1"
    add_log(
        f"Cataloged '{record['title']}' [{record['primary_specialty']}] ({len(stored_photos)} photo(s), ISBN={record['isbn_13'] or 'n/a'})",
        "success",
    )
    return {
        "book_id": book_id,
        "title": record["title"],
        "authors": record["authors"],
        "primary_specialty": record["primary_specialty"],
        "isbn_13": record["isbn_13"],
        "primary_photo_id": primary_photo_id,
        "thumb_url": primary_thumb,
        "duplicate_warnings": dup_warnings,
        "created_at": ts,
    }


def create_book_by_isbn_or_query(isbn_or_query: str, custom_group: str = "") -> dict[str, Any]:
    raw = (isbn_or_query or "").strip()
    if not raw:
        raise ValueError("Provide an ISBN-10, ISBN-13, or Title")
    i13, i10 = clean_and_convert_isbns(raw, raw)
    seed: dict[str, Any] = {
        "title": "" if (i13 or i10) else raw,
        "subtitle": "",
        "authors": [],
        "contributors": [],
        "isbn_13": i13,
        "isbn_10": i10,
        "publisher": "",
        "publication_year": None,
        "edition": "",
        "binding_format": "",
        "page_count": None,
        "language": "en",
        "lc_classification": "",
        "dewey_decimal": "",
        "physical_condition": "",
        "condition_notes": "",
        "default_description": "",
        "primary_specialty": "General Horticulture & Reference",
        "book_role": "Reference Encyclopedia",
        "plant_taxa": [],
        "key_topics": [],
        "climate_region": "",
        "skill_depth": "",
        "custom_group": (custom_group or "").strip(),
        "publisher_cover_url": "",
        "ai_model": "",
        "enrichment_sources": "",
    }
    record = enrich_bibliographic_metadata(seed)
    if not record.get("title"):
        raise ValueError(f"No matching book found for '{raw}' in Open Library or Google Books")
    record = classify_text_with_gemini_if_available(record)
    record["primary_specialty"] = _normalize_specialty(record.get("primary_specialty", ""))
    record["book_role"] = _normalize_role(record.get("book_role", ""))

    # Download publisher cover into local photos archive if available
    stored_photos: list[dict[str, Any]] = []
    if record.get("publisher_cover_url"):
        try:
            req = urllib.request.Request(
                record["publisher_cover_url"],
                headers={"User-Agent": "PhotoBookCatalog/1.0", "Accept": "image/jpeg,*/*;q=0.8"},
            )
            with urllib.request.urlopen(req, timeout=12) as resp:
                img_b = resp.read()
            if len(img_b) > 1500:
                ph = store_photo_bytes(img_b, auto_align=False)
                ph["source_url"] = record["publisher_cover_url"]
                ph["photo_role"] = "cover"
                stored_photos.append(ph)
        except Exception:
            pass

    book_id = make_id("bk")
    ts = now_iso()
    primary_photo_id = stored_photos[0]["id"] if stored_photos else ""

    with DB_LOCK:
        conn = get_db()
        try:
            conn.execute(
                """
                INSERT INTO books (
                    id, title, subtitle, authors_json, contributors_json, isbn_13, isbn_10,
                    publisher, publication_year, edition, binding_format, page_count, language,
                    lc_classification, dewey_decimal, physical_condition, condition_notes,
                    default_description, primary_specialty, book_role, plant_taxa_json,
                    key_topics_json, climate_region, skill_depth, custom_group,
                    primary_photo_id, publisher_cover_url, source_type, ai_model,
                    enrichment_sources, created_at, updated_at
                ) VALUES (
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                )
                """,
                (
                    book_id,
                    record["title"],
                    record["subtitle"],
                    json.dumps(record["authors"]),
                    json.dumps(record["contributors"]),
                    record["isbn_13"],
                    record["isbn_10"],
                    record["publisher"],
                    record["publication_year"],
                    record["edition"],
                    record["binding_format"],
                    record["page_count"],
                    record["language"],
                    record["lc_classification"],
                    record["dewey_decimal"],
                    record["physical_condition"],
                    record["condition_notes"],
                    record["default_description"],
                    record["primary_specialty"],
                    record["book_role"],
                    json.dumps(record["plant_taxa"]),
                    json.dumps(record["key_topics"]),
                    record["climate_region"],
                    record["skill_depth"],
                    record["custom_group"],
                    primary_photo_id,
                    record["publisher_cover_url"],
                    "isbn_lookup",
                    record["ai_model"],
                    record["enrichment_sources"],
                    ts,
                    ts,
                ),
            )
            for idx, ph in enumerate(stored_photos):
                conn.execute(
                    """
                    INSERT INTO book_photos (
                        id, book_id, gphoto_media_id, source_url, file_name, thumb_name,
                        width, height, photo_role, sort_order, captured_ts_ms, sha256, align_status, created_at
                    ) VALUES (?, ?, NULL, ?, ?, ?, ?, ?, 'cover', ?, 0, ?, ?, ?)
                    """,
                    (
                        ph["id"],
                        book_id,
                        ph.get("source_url", ""),
                        ph["file_name"],
                        ph["thumb_name"],
                        ph.get("width", 0),
                        ph.get("height", 0),
                        idx,
                        ph.get("sha256", ""),
                        ph.get("align_status", ""),
                        ts,
                    ),
                )
            recompute_automatic_pairings(conn)
            dup_warnings = find_duplicate_books(
                conn,
                isbn_13=record["isbn_13"],
                isbn_10=record["isbn_10"],
                title=record["title"],
                authors=record["authors"],
                exclude_book_id=book_id,
                threshold=0.78,
                limit=5,
            )
            conn.commit()
        finally:
            conn.close()

    primary_thumb = ""
    if stored_photos and primary_photo_id:
        vtag = str(stored_photos[0].get("sha256") or "")[:10]
        primary_thumb = f"/api/photos/{primary_photo_id}?thumb=1&v={vtag}" if vtag else f"/api/photos/{primary_photo_id}?thumb=1"
    SnapshotManager.create_snapshot(trigger="auto_scan", label=f"ISBN Add: {record['title'][:48]}")
    add_log(f"Cataloged via ISBN/Query: '{record['title']}' (ISBN={record['isbn_13'] or 'n/a'})", "success")
    return {
        "book_id": book_id,
        "title": record["title"],
        "authors": record["authors"],
        "primary_specialty": record["primary_specialty"],
        "isbn_13": record["isbn_13"],
        "primary_photo_id": primary_photo_id,
        "thumb_url": primary_thumb,
        "duplicate_warnings": dup_warnings,
        "created_at": ts,
    }


def run_album_scan(immediate: bool = False) -> dict[str, Any]:
    """Polls the connected Google Photos shared album, archives new photos, segments books, catalogs, and snapshots."""
    cfg = get_album_config()
    album_url = (cfg.get("album_url") or "").strip()
    if not album_url:
        return {"ok": True, "connected": False, "status": "not_connected", "created": 0}

    if not SCAN_LOCK.acquire(blocking=False):
        return {"ok": True, "connected": True, "status": "already_scanning", "created": 0}

    try:
        parsed = fetch_google_photos_album(album_url)
        items = parsed["items"]
        album_title = parsed["album_title"]
        now_ts = time.time()
        settle_sec = int(cfg.get("settle_sec", DEFAULT_SETTLE_SECONDS))

        ready_rows: list[dict[str, Any]] = []
        with DB_LOCK:
            conn = get_db()
            try:
                existing = {
                    r["media_id"]: dict(r)
                    for r in conn.execute("SELECT * FROM seen_album_media").fetchall()
                }
                for it in items:
                    mid = it["id"]
                    if mid not in existing:
                        conn.execute(
                            """
                            INSERT INTO seen_album_media (media_id, first_seen_at, raw_url, width, height, ts_ms, status)
                            VALUES (?, ?, ?, ?, ?, ?, 'pending')
                            """,
                            (mid, now_ts, it["url"], it["width"], it["height"], it["ts_ms"]),
                        )
                        existing[mid] = {
                            "media_id": mid,
                            "first_seen_at": now_ts,
                            "raw_url": it["url"],
                            "width": it["width"],
                            "height": it["height"],
                            "ts_ms": it["ts_ms"],
                            "status": "pending",
                        }
                    elif existing[mid]["status"] == "pending":
                        # Refresh potentially rotating lh3 URL
                        conn.execute(
                            "UPDATE seen_album_media SET raw_url = ? WHERE media_id = ?",
                            (it["url"], mid),
                        )
                        existing[mid]["raw_url"] = it["url"]
                conn.commit()

                pending = [v for v in existing.values() if v["status"] == "pending"]
                if pending:
                    newest_seen = max(float(v["first_seen_at"]) for v in pending)
                    if immediate or (now_ts - newest_seen >= settle_sec):
                        ready_rows = pending
                    else:
                        status_msg = f"waiting_settle ({len(pending)} new photo(s))"
                        save_album_config(
                            {
                                "album_title": album_title,
                                "album_photo_count": len(items),
                                "last_poll_at": now_iso(),
                                "last_poll_status": status_msg,
                            }
                        )
                        return {
                            "ok": True,
                            "connected": True,
                            "album_title": album_title,
                            "album_photo_count": len(items),
                            "pending_count": len(pending),
                            "created": 0,
                            "status": status_msg,
                        }
            finally:
                conn.close()

        created_books: list[dict[str, Any]] = []
        if ready_rows:
            add_log(f"Downloading {len(ready_rows)} new photo(s) from Google Photos album '{album_title}'...", "info")
            stored_batch: list[dict[str, Any]] = []
            for row in ready_rows:
                try:
                    raw_b = download_gphoto_bytes(row["raw_url"], max_dim=1600)
                    ph = store_photo_bytes(raw_b)
                    ph["gphoto_media_id"] = row["media_id"]
                    ph["source_url"] = row["raw_url"]
                    ph["captured_ts_ms"] = int(row.get("ts_ms") or 0)
                    stored_batch.append(ph)
                except Exception as exc:
                    add_log(f"Failed downloading album photo {row['media_id']}: {exc}", "error")
                    with DB_LOCK:
                        conn = get_db()
                        try:
                            conn.execute(
                                "UPDATE seen_album_media SET status = 'error', error_msg = ? WHERE media_id = ?",
                                (str(exc)[:300], row["media_id"]),
                            )
                            conn.commit()
                        finally:
                            conn.close()

            if stored_batch:
                book_groups = partition_photos_into_books(stored_batch, mode="auto")
                for grp in book_groups:
                    try:
                        res = create_book_from_stored_photos(grp, source_type="google_photos")
                        created_books.append(res)
                        ts_done = now_iso()
                        with DB_LOCK:
                            conn = get_db()
                            try:
                                for ph in grp:
                                    conn.execute(
                                        """
                                        UPDATE seen_album_media
                                        SET status = 'cataloged', processed_at = ?, book_id = ?, error_msg = ''
                                        WHERE media_id = ?
                                        """,
                                        (ts_done, res["book_id"], ph["gphoto_media_id"]),
                                    )
                                conn.commit()
                            finally:
                                conn.close()
                    except Exception as exc:
                        add_log(f"Failed cataloging photo batch: {exc}", "error")

            if created_books:
                SnapshotManager.create_snapshot(
                    trigger="auto_scan",
                    label=f"Album Sync: +{len(created_books)} volume(s) from {album_title}",
                )

        status_msg = f"synced (+{len(created_books)} new)" if created_books else ("empty_album" if len(items) == 0 else "up_to_date")
        save_album_config(
            {
                "album_title": album_title,
                "album_photo_count": len(items),
                "last_poll_at": now_iso(),
                "last_poll_status": status_msg,
            }
        )
        return {
            "ok": True,
            "connected": True,
            "album_title": album_title,
            "album_photo_count": len(items),
            "created": len(created_books),
            "books": created_books,
            "status": status_msg,
        }
    except Exception as exc:
        add_log(f"Album scan error: {exc}", "error")
        save_album_config(
            {
                "last_poll_at": now_iso(),
                "last_poll_status": f"error: {str(exc)[:120]}",
            }
        )
        return {"ok": False, "error": str(exc)}
    finally:
        SCAN_LOCK.release()


def _background_poller_loop() -> None:
    time.sleep(5)
    while True:
        cfg = get_album_config()
        interval = max(30, int(cfg.get("poll_interval_sec", DEFAULT_POLL_INTERVAL)))
        if cfg.get("album_url"):
            try:
                run_album_scan(immediate=False)
            except Exception as exc:
                add_log(f"Background poller exception: {exc}", "error")
        time.sleep(interval)


# ---------------------------------------------------------------------------
# Zero-Dependency Native Exports: Excel (.xlsx), Illustrated PDF (.pdf), CSV, JSON
# ---------------------------------------------------------------------------

def _xml_clean(val: Any) -> str:
    s = str(val if val is not None else "")
    # Strip illegal XML 1.0 control characters
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
    return xml_escape(s)


def _col_letter(idx: int) -> str:
    out = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _build_worksheet_xml(
    headers: list[str],
    rows: list[list[Any]],
    col_widths: list[int],
    freeze_header: bool = True,
    autofilter: bool = True,
) -> str:
    last_col = _col_letter(len(headers) - 1)
    last_row = max(1, len(rows) + 1)

    cols_xml = "".join(
        f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(col_widths)
    )
    pane_xml = (
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        "</sheetView></sheetViews>"
        if freeze_header
        else '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
    )

    row_xmls: list[str] = []
    # Header row (style 1 = bold white on dark botanical green)
    hdr_cells = []
    for c_idx, h in enumerate(headers):
        ref = f"{_col_letter(c_idx)}1"
        hdr_cells.append(f'<c r="{ref}" s="1" t="inlineStr"><is><t>{_xml_clean(h)}</t></is></c>')
    row_xmls.append(f'<row r="1" ht="24" customHeight="1">{"".join(hdr_cells)}</row>')

    # Data rows
    for r_idx, row in enumerate(rows, start=2):
        style_base = 3 if (r_idx % 2 == 1) else 2
        cells = []
        for c_idx, val in enumerate(row):
            ref = f"{_col_letter(c_idx)}{r_idx}"
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                cells.append(f'<c r="{ref}" s="{style_base}"><v>{val}</v></c>')
            else:
                txt = _xml_clean(val)
                cells.append(f'<c r="{ref}" s="{style_base}" t="inlineStr"><is><t xml:space="preserve">{txt}</t></is></c>')
        row_xmls.append(f'<row r="{r_idx}">{"".join(cells)}</row>')

    af_xml = f'<autoFilter ref="A1:{last_col}{last_row}"/>' if autofilter else ""

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"{pane_xml}"
        f"<cols>{cols_xml}</cols>"
        f"<sheetData>{''.join(row_xmls)}</sheetData>"
        f"{af_xml}"
        "</worksheet>"
    )


def build_xlsx_bytes(catalog: dict[str, Any]) -> bytes:
    """Generates a native styled 3-worksheet Excel .xlsx workbook using pure Python stdlib."""
    books = catalog.get("books") or []
    pairings = catalog.get("pairings") or []
    stats = catalog.get("stats") or {}
    groupings = catalog.get("groupings") or {}

    # Sheet 1: Library Catalog
    s1_headers = [
        "ID", "Title", "Subtitle", "Authors", "ISBN-13", "ISBN-10", "Publisher", "Year",
        "Edition", "Format", "Condition", "Primary Specialty", "Book Role",
        "Plant / Taxa Focus", "Key Topics", "Climate / Region", "Call Number", "Pages",
        "Custom Group", "Default Description", "Curator Annotations", "Paired Books",
        "Photos", "Added Date",
    ]
    s1_widths = [14, 34, 24, 24, 16, 13, 22, 8, 14, 16, 16, 28, 22, 26, 28, 20, 14, 8, 18, 46, 46, 30, 8, 20]
    s1_rows = []
    for b in books:
        ann_text = "\n\n".join(
            f"[{a.get('note_type', 'note').upper()} | {a.get('created_at', '')[:10]}] {a.get('content', '')}"
            for a in (b.get("annotations") or [])
        )
        paired_text = "; ".join(
            f"{p.get('partner_title', '')} ({p.get('pairing_type', '')})"
            for p in (b.get("pairings") or [])
        )
        call_num = " / ".join(x for x in (b.get("lc_classification"), b.get("dewey_decimal")) if x)
        s1_rows.append([
            b.get("id", ""),
            b.get("title", ""),
            b.get("subtitle", ""),
            "; ".join(b.get("authors") or []),
            b.get("isbn_13", ""),
            b.get("isbn_10", ""),
            b.get("publisher", ""),
            b.get("publication_year") if b.get("publication_year") is not None else "",
            b.get("edition", ""),
            b.get("binding_format", ""),
            b.get("physical_condition", ""),
            b.get("primary_specialty", ""),
            b.get("book_role", ""),
            ", ".join(b.get("plant_taxa") or []),
            ", ".join(b.get("key_topics") or []),
            b.get("climate_region", ""),
            call_num,
            b.get("page_count") if b.get("page_count") is not None else "",
            b.get("custom_group", ""),
            b.get("default_description", ""),
            ann_text,
            paired_text,
            len(b.get("photos") or []),
            str(b.get("created_at", ""))[:19],
        ])

    # Sheet 2: Groupings & Pairings
    s2_headers = ["Section", "Category / Pairing Type", "Volume A / Group", "Volume B / Members", "Affinity %", "Relationship / Notes"]
    s2_widths = [18, 24, 34, 42, 12, 48]
    s2_rows = []
    book_title_map = {b["id"]: b["title"] for b in books}
    for grp in groupings.get("by_specialty") or []:
        titles = "; ".join(book_title_map.get(bid, bid) for bid in grp.get("book_ids") or [])
        s2_rows.append(["Specialty Cluster", "Micro-Specialty", grp["name"], titles, grp["count"], f"{grp['count']} volume(s)"])
    for p in pairings:
        s2_rows.append([
            "Book Pairing",
            p.get("pairing_type", ""),
            p.get("book_a_title", ""),
            p.get("book_b_title", ""),
            round(float(p.get("affinity_score", 0.0)) * 100, 1),
            p.get("reason", ""),
        ])

    # Sheet 3: Inventory Statistics
    s3_headers = ["Dimension", "Category / Metric", "Count / Value"]
    s3_widths = [24, 38, 16]
    s3_rows = [
        ["Overview", "Total Cataloged Volumes", stats.get("total_books", 0)],
        ["Overview", "Total Archived Photos", stats.get("total_photos", 0)],
        ["Overview", "Specialty Clusters", stats.get("specialty_count", 0)],
        ["Overview", "Book Pairings", stats.get("total_pairings", 0)],
        ["Overview", "Annotated Volumes", stats.get("annotated_books", 0)],
        ["Overview", "Total Curator Annotations", stats.get("total_annotations", 0)],
        ["Overview", "ISBN-Verified Volumes", stats.get("isbn_verified_books", 0)],
        ["Overview", "Multi-Photo Volumes", stats.get("multi_photo_books", 0)],
    ]
    for item in stats.get("by_specialty") or []:
        s3_rows.append(["By Specialty", item["label"], item["count"]])
    for item in stats.get("by_role") or []:
        s3_rows.append(["By Book Role", item["label"], item["count"]])
    for item in stats.get("by_format") or []:
        s3_rows.append(["By Binding Format", item["label"], item["count"]])
    for item in stats.get("by_decade") or []:
        s3_rows.append(["By Publication Decade", item["label"], item["count"]])

    sheet1_xml = _build_worksheet_xml(s1_headers, s1_rows, s1_widths)
    sheet2_xml = _build_worksheet_xml(s2_headers, s2_rows, s2_widths)
    sheet3_xml = _build_worksheet_xml(s3_headers, s3_rows, s3_widths)

    # Sheet 4: Reviewer Feedback
    s4_headers = ["ID", "Submitted At", "Reviewer", "Sentiment", "Category", "Active View", "Referenced Book", "Status", "Feedback Message"]
    s4_widths = [14, 20, 22, 14, 18, 16, 30, 12, 56]
    s4_rows = [
        [
            fb.get("id", ""),
            str(fb.get("created_at", ""))[:19],
            fb.get("reviewer_name", "Guest Reviewer"),
            fb.get("sentiment", "suggestion"),
            fb.get("category", "general"),
            fb.get("view_context", ""),
            fb.get("book_title", ""),
            fb.get("status", "open"),
            fb.get("message", ""),
        ]
        for fb in (catalog.get("feedback") or [])
    ]
    sheet4_xml = _build_worksheet_xml(s4_headers, s4_rows, s4_widths)

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="Library Catalog" sheetId="1" r:id="rId1"/>'
        '<sheet name="Groupings &amp; Pairings" sheetId="2" r:id="rId2"/>'
        '<sheet name="Inventory Summary" sheetId="3" r:id="rId3"/>'
        '<sheet name="Reviewer Feedback" sheetId="4" r:id="rId4"/>'
        "</sheets>"
        "</workbook>"
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>'
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<fonts count=\"2\">"
        '<font><sz val="10"/><name val="Calibri"/><color rgb="FF18221D"/></font>'
        '<font><b/><sz val="10"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>'
        "</fonts>"
        "<fills count=\"4\">"
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF123524"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF3F8F5"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        "<borders count=\"2\">"
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border><left style="thin"><color rgb="FFD5E2DA"/></left><right style="thin"><color rgb="FFD5E2DA"/></right>'
        '<top style="thin"><color rgb="FFD5E2DA"/></top><bottom style="thin"><color rgb="FFD5E2DA"/></bottom><diagonal/></border>'
        "</borders>"
        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
        "<cellXfs count=\"4\">"
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">'
        '<alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment vertical="top" wrapText="1"/></xf>'
        "</cellXfs>"
        "</styleSheet>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml)
        zf.writestr("xl/worksheets/sheet3.xml", sheet3_xml)
        zf.writestr("xl/worksheets/sheet4.xml", sheet4_xml)
    return buf.getvalue()


def _pdf_escape(text: str) -> bytes:
    """Encodes text to WinAnsi (cp1252) and escapes PDF string delimiters."""
    s = (
        str(text or "")
        .replace("\u2014", "--")
        .replace("\u2013", "-")
        .replace("\u2018", "'")
        .replace("\u2019", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2194", "<->")
        .replace("\u2022", "-")
    )
    raw = s.encode("cp1252", errors="replace")
    out = bytearray()
    for b in raw:
        if b in (ord("("), ord(")"), ord("\\")):
            out.append(ord("\\"))
            out.append(b)
        elif b < 32:
            out.append(32)
        else:
            out.append(b)
    return bytes(out)


def _wrap_text(text: str, max_chars: int) -> list[str]:
    clean = re.sub(r"\s+", " ", str(text or "").strip())
    if not clean:
        return []
    words = clean.split(" ")
    lines: list[str] = []
    cur = ""
    for w in words:
        if not cur:
            cur = w[:max_chars] if len(w) > max_chars else w
        elif len(cur) + 1 + len(w) <= max_chars:
            cur += " " + w
        else:
            lines.append(cur)
            cur = w[:max_chars] if len(w) > max_chars else w
    if cur:
        lines.append(cur)
    return lines


def build_pdf_bytes(catalog: dict[str, Any], pdir: Path | None = None) -> bytes:
    """
    Pure-Python native PDF 1.4 illustrated book catalog generator with embedded
    baseline sRGB JPEG cover thumbnails (/Filter /DCTDecode /ColorSpace /DeviceRGB).
    US Letter (612 x 792 pt).
    """
    pdir = pdir or photos_dir()
    books = catalog.get("books") or []
    stats = catalog.get("stats") or {}
    cfg = get_album_config()
    col_label = (cfg.get("album_title") or COLLECTION_NAME).upper()

    # Collect embedded baseline RGB JPEG thumbnails
    image_objs: dict[str, dict[str, Any]] = {}
    for b in books:
        pid = b.get("primary_photo_id") or ""
        if not pid and b.get("photos"):
            pid = b["photos"][0]["id"]
        if not pid or pid in image_objs:
            continue
        thumb_path = pdir / f"{pid}_thumb.jpg"
        if not thumb_path.exists():
            thumb_path = pdir / f"{pid}.jpg"
        if thumb_path.exists():
            jbytes = thumb_path.read_bytes()
            w, h, comps, is_base = parse_jpeg_info(jbytes)
            if w > 0 and h > 0 and comps == 3 and is_base:
                image_objs[pid] = {
                    "name": f"Im{len(image_objs) + 1}",
                    "bytes": jbytes,
                    "w": w,
                    "h": h,
                }

    pages_streams: list[bytes] = []
    cur_ops: list[bytes] = []
    y = 756.0
    margin_l = 42.0
    page_w = 612.0
    usable_w = page_w - 2 * margin_l

    def draw_rect(x: float, ry: float, rw: float, rh: float, fill_rgb: tuple[float, float, float] | None = None, stroke_rgb: tuple[float, float, float] | None = None, lw: float = 0.6) -> None:
        parts = ["q"]
        if fill_rgb:
            parts.append(f"{fill_rgb[0]:.3f} {fill_rgb[1]:.3f} {fill_rgb[2]:.3f} rg")
        if stroke_rgb:
            parts.append(f"{lw:.2f} w {stroke_rgb[0]:.3f} {stroke_rgb[1]:.3f} {stroke_rgb[2]:.3f} RG")
        op = "B" if (fill_rgb and stroke_rgb) else ("f" if fill_rgb else "S")
        parts.append(f"{x:.2f} {ry:.2f} {rw:.2f} {rh:.2f} re {op} Q")
        cur_ops.append((" ".join(parts) + "\n").encode("ascii"))

    def draw_text(x: float, ty: float, text: str, font: str = "F1", size: float = 9.5, rgb: tuple[float, float, float] = (0.10, 0.14, 0.12)) -> None:
        esc = _pdf_escape(text)
        cur_ops.append(
            f"BT {rgb[0]:.3f} {rgb[1]:.3f} {rgb[2]:.3f} rg /{font} {size:.1f} Tf {x:.2f} {ty:.2f} Td (".encode("ascii")
            + esc
            + b") Tj ET\n"
        )

    def start_new_page() -> None:
        nonlocal cur_ops, y
        if cur_ops:
            pages_streams.append(b"".join(cur_ops))
        cur_ops = []
        # Subtle running header on continuation pages
        draw_text(margin_l, 766, f"{col_label} // PHOTO-CENTRIC BOOK INVENTORY CATALOG", "F2", 8.0, (0.07, 0.25, 0.17))
        draw_rect(margin_l, 760, usable_w, 0.7, fill_rgb=(0.80, 0.86, 0.83))
        y = 744.0

    # --- Page 1 Hero Header ---
    draw_rect(margin_l, 690, usable_w, 66, fill_rgb=(0.06, 0.18, 0.13))
    draw_text(margin_l + 14, 734, f"{col_label} // PHOTO-CENTRIC BOOK INVENTORY", "F2", 14.5, (1.0, 1.0, 1.0))
    draw_text(
        margin_l + 14,
        716,
        f"Generated {dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}  |  Illustrated Catalog & Curator Annotations",
        "F1",
        8.5,
        (0.75, 0.92, 0.84),
    )
    kpi_line = (
        f"Volumes: {stats.get('total_books', 0)}   |   Photos: {stats.get('total_photos', 0)}   |   "
        f"Specialties: {stats.get('specialty_count', 0)}   |   Pairings: {stats.get('total_pairings', 0)}   |   "
        f"Annotated: {stats.get('annotated_books', 0)}"
    )
    draw_text(margin_l + 14, 700, kpi_line, "F4", 8.5, (0.98, 0.84, 0.38))
    y = 674.0

    # Compact specialty summary strip on Page 1
    top_specs = (stats.get("by_specialty") or [])[:6]
    if top_specs:
        draw_text(margin_l, y, "SPECIALTY DISTRIBUTION", "F2", 8.5, (0.07, 0.25, 0.17))
        y -= 13
        max_c = max(s["count"] for s in top_specs) or 1
        for sp in top_specs:
            bar_w = (sp["count"] / max_c) * 210.0
            draw_text(margin_l, y, f"{sp['label'][:36]}", "F1", 8.0, (0.20, 0.26, 0.23))
            draw_rect(margin_l + 185, y - 1.5, max(4.0, bar_w), 7.5, fill_rgb=(0.09, 0.48, 0.33))
            draw_text(margin_l + 185 + bar_w + 6, y, str(sp["count"]), "F2", 8.0, (0.07, 0.25, 0.17))
            y -= 12.5
        y -= 8
        draw_rect(margin_l, y + 4, usable_w, 0.8, fill_rgb=(0.80, 0.86, 0.83))
        y -= 10

    if not books:
        draw_rect(margin_l, y - 48, usable_w, 48, fill_rgb=(0.95, 0.97, 0.96), stroke_rgb=(0.80, 0.86, 0.83))
        draw_text(margin_l + 14, y - 22, "Library Vault Ready (0 Volumes Cataloged)", "F2", 11.0, (0.08, 0.24, 0.17))
        draw_text(
            margin_l + 14,
            y - 37,
            "Add book photos to the connected Google Photos album or upload cover/ISBN photos to populate this illustrated catalog.",
            "F1",
            8.5,
            (0.32, 0.39, 0.36),
        )
    else:
        for idx, b in enumerate(books, start=1):
            desc_lines = _wrap_text(b.get("default_description") or "No description yet.", 78)[:5]
            anns = b.get("annotations") or []
            ann_lines: list[str] = []
            for a in anns[:3]:
                prefix = f"[{a.get('note_type', 'note').replace('_', ' ').upper()}] "
                ann_lines.extend(_wrap_text(prefix + (a.get("content") or ""), 74)[:3])
            ann_lines = ann_lines[:6]

            paired_str = ""
            if b.get("pairings"):
                paired_str = "Paired with: " + "; ".join(
                    f"{p.get('partner_title', '')[:34]} ({p.get('pairing_type', '').replace('_', ' ')})"
                    for p in b["pairings"][:2]
                )

            # Estimate card height dynamically
            text_h = 46 + len(desc_lines) * 10.5
            if ann_lines:
                text_h += 18 + len(ann_lines) * 10.0
            if paired_str:
                text_h += 14
            card_h = max(108.0, text_h + 14.0)

            if y - card_h < 48.0:
                start_new_page()

            card_bottom = y - card_h
            draw_rect(margin_l, card_bottom, usable_w, card_h, fill_rgb=(0.985, 0.992, 0.988), stroke_rgb=(0.82, 0.88, 0.85), lw=0.7)

            # Left column: embedded JPEG cover thumbnail or clean placeholder
            box_x, box_y, box_w, box_h = margin_l + 10.0, y - 100.0, 68.0, 90.0
            pid = b.get("primary_photo_id") or (b["photos"][0]["id"] if b.get("photos") else "")
            im = image_objs.get(pid)
            if im:
                scale = min(box_w / im["w"], box_h / im["h"])
                dw, dh = im["w"] * scale, im["h"] * scale
                ix = box_x + (box_w - dw) / 2.0
                iy = box_y + (box_h - dh) / 2.0
                cur_ops.append(
                    f"q {dw:.2f} 0 0 {dh:.2f} {ix:.2f} {iy:.2f} cm /{im['name']} Do Q\n".encode("ascii")
                )
                draw_rect(ix, iy, dw, dh, stroke_rgb=(0.72, 0.78, 0.75), lw=0.5)
            else:
                draw_rect(box_x, box_y, box_w, box_h, fill_rgb=(0.91, 0.95, 0.93), stroke_rgb=(0.76, 0.84, 0.80))
                draw_text(box_x + 12, box_y + 46, "NO PHOTO", "F4", 7.5, (0.42, 0.50, 0.46))

            # Right column: bibliographic metadata
            tx = margin_l + 90.0
            ty = y - 16.0
            title_full = b.get("title", "Untitled")
            if b.get("subtitle"):
                title_full += f": {b['subtitle']}"
            draw_text(tx, ty, f"{idx:02d}. {title_full[:72]}", "F2", 10.5, (0.05, 0.17, 0.12))
            ty -= 12.5

            meta_bits = []
            if b.get("authors"):
                meta_bits.append(", ".join(b["authors"][:3]))
            if b.get("publisher"):
                meta_bits.append(b["publisher"])
            if b.get("publication_year"):
                meta_bits.append(str(b["publication_year"]))
            if b.get("isbn_13") or b.get("isbn_10"):
                meta_bits.append(f"ISBN {b.get('isbn_13') or b.get('isbn_10')}")
            draw_text(tx, ty, "  |  ".join(meta_bits)[:92], "F3", 8.2, (0.28, 0.36, 0.32))
            ty -= 11.5

            tag_line = f"{b.get('primary_specialty', '')}  •  {b.get('book_role', '')}"
            if b.get("plant_taxa"):
                tag_line += "  •  Taxa: " + ", ".join(b["plant_taxa"][:3])
            draw_text(tx, ty, tag_line[:94], "F4", 7.6, (0.06, 0.40, 0.27))
            ty -= 12.5

            for dl in desc_lines:
                draw_text(tx, ty, dl, "F1", 8.4, (0.14, 0.18, 0.16))
                ty -= 10.5

            if ann_lines:
                ann_box_h = 14.0 + len(ann_lines) * 10.0
                draw_rect(tx - 3, ty - ann_box_h + 7, usable_w - 98, ann_box_h, fill_rgb=(0.99, 0.96, 0.87), stroke_rgb=(0.86, 0.72, 0.36), lw=0.5)
                draw_text(tx + 2, ty - 2, "CURATOR ANNOTATIONS", "F2", 7.2, (0.55, 0.36, 0.04))
                ty -= 11.5
                for al in ann_lines:
                    draw_text(tx + 2, ty, al, "F1", 8.0, (0.24, 0.18, 0.06))
                    ty -= 10.0
                ty -= 4.0

            if paired_str:
                draw_text(tx, ty, paired_str[:92], "F3", 7.8, (0.10, 0.32, 0.44))

            y = card_bottom - 10.0

    if cur_ops:
        pages_streams.append(b"".join(cur_ops))

    # Add Page X of Y footers to every page stream
    total_pages = len(pages_streams)
    final_streams: list[bytes] = []
    for p_idx, strm in enumerate(pages_streams, start=1):
        footer = (
            f"BT 0.45 0.52 0.49 rg /F4 7.5 Tf {margin_l:.2f} 24.00 Td "
            f"(Unlisted Photo Book Inventory  -  Page {p_idx} of {total_pages}) Tj ET\n"
        ).encode("ascii")
        final_streams.append(strm + footer)

    # Assemble PDF 1.4 object table
    objects: list[bytes] = []

    def add_obj(body: bytes) -> int:
        objects.append(body)
        return len(objects)

    # Reserve IDs: 1=Catalog, 2=Pages, 3..6=Fonts
    add_obj(b"")  # 1
    add_obj(b"")  # 2
    f1 = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
    f2 = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>")
    f3 = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique /Encoding /WinAnsiEncoding >>")
    f4 = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>")

    xobj_entries: list[str] = []
    for im in image_objs.values():
        jb = im["bytes"]
        header = (
            f"<< /Type /XObject /Subtype /Image /Width {im['w']} /Height {im['h']} "
            f"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length {len(jb)} >>\nstream\n"
        ).encode("ascii")
        oid = add_obj(header + jb + b"\nendstream")
        xobj_entries.append(f"/{im['name']} {oid} 0 R")

    xobj_dict = f"/XObject << {' '.join(xobj_entries)} >>" if xobj_entries else ""
    res_id = add_obj(
        f"<< /Font << /F1 {f1} 0 R /F2 {f2} 0 R /F3 {f3} 0 R /F4 {f4} 0 R >> {xobj_dict} >>".encode("ascii")
    )

    page_ids: list[int] = []
    for strm in final_streams:
        cid = add_obj(
            f"<< /Length {len(strm)} >>\nstream\n".encode("ascii") + strm + b"\nendstream"
        )
        pid = add_obj(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources {res_id} 0 R /Contents {cid} 0 R >>".encode("ascii")
        )
        page_ids.append(pid)

    kids = " ".join(f"{pid} 0 R" for pid in page_ids)
    objects[0] = b"<< /Type /Catalog /Pages 2 0 R >>"
    objects[1] = f"<< /Type /Pages /Kids [ {kids} ] /Count {len(page_ids)} >>".encode("ascii")

    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets: list[int] = [0]
    for idx, obj in enumerate(objects, start=1):
        offsets.append(len(out))
        out.extend(f"{idx} 0 obj\n".encode("ascii"))
        out.extend(obj)
        out.extend(b"\nendobj\n")

    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return bytes(out)


def build_csv_bytes(catalog: dict[str, Any]) -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow([
        "ID", "Title", "Subtitle", "Authors", "ISBN-13", "ISBN-10", "Publisher", "Year",
        "Edition", "Format", "Condition", "Primary Specialty", "Book Role",
        "Plant Taxa", "Key Topics", "Climate Region", "LC Classification", "Dewey Decimal",
        "Pages", "Custom Group", "Default Description", "Curator Annotations",
        "Paired Books", "Photo Count", "Created At",
    ])
    for b in catalog.get("books") or []:
        anns = " | ".join(
            f"[{a.get('note_type', 'note')}] {a.get('content', '')}" for a in (b.get("annotations") or [])
        )
        pairs = "; ".join(
            f"{p.get('partner_title', '')} ({p.get('pairing_type', '')})" for p in (b.get("pairings") or [])
        )
        writer.writerow([
            b.get("id", ""), b.get("title", ""), b.get("subtitle", ""),
            "; ".join(b.get("authors") or []), b.get("isbn_13", ""), b.get("isbn_10", ""),
            b.get("publisher", ""), b.get("publication_year") or "", b.get("edition", ""),
            b.get("binding_format", ""), b.get("physical_condition", ""),
            b.get("primary_specialty", ""), b.get("book_role", ""),
            ", ".join(b.get("plant_taxa") or []), ", ".join(b.get("key_topics") or []),
            b.get("climate_region", ""), b.get("lc_classification", ""), b.get("dewey_decimal", ""),
            b.get("page_count") or "", b.get("custom_group", ""),
            b.get("default_description", ""), anns, pairs,
            len(b.get("photos") or []), b.get("created_at", ""),
        ])
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


_PRIVATE_EMAIL_RE = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
_BIBTEX_ESCAPE_MAP = {
    "\\": r"\textbackslash{}",
    "{": r"\{",
    "}": r"\}",
    "&": r"\&",
    "%": r"\%",
    "$": r"\$",
    "#": r"\#",
    "_": r"\_",
    "^": r"\textasciicircum{}",
    "~": r"\textasciitilde{}",
}
_CSL_CORP_RE = re.compile(
    r"\b(?:press|society|university|institute|garden|gardens|museum|department|association|royal|"
    r"committee|herbarium|academy|botanical|foundation|council|commission|guild|club|editorial|editors)\b",
    re.IGNORECASE,
)
_NAME_SUFFIXES = {"jr.", "jr", "sr.", "sr", "ii", "iii", "iv", "v", "phd", "ph.d.", "md", "m.d."}
_CITEKEY_STOPWORDS = {"a", "an", "the", "of", "in", "on", "for", "to", "and", "with", "by", "from", "at"}


def _scrub_private_emails(text: Any) -> str:
    s = str(text or "")
    if "@" not in s:
        return s
    return _PRIVATE_EMAIL_RE.sub("[redacted-email]", s)


def _escape_bibtex(text: Any) -> str:
    cleaned = re.sub(r"[\r\n\t]+", " ", _scrub_private_emails(text))
    cleaned = re.sub(r" {2,}", " ", cleaned).strip()
    return "".join(_BIBTEX_ESCAPE_MAP.get(ch, ch) for ch in cleaned)


def _coerce_positive_int(val: Any) -> int | None:
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, int):
        return val if val > 0 else None
    if isinstance(val, str):
        s = val.strip()
        if s.isdigit():
            n = int(s)
            return n if n > 0 else None
    return None


def _escape_bibtex_author(name: Any) -> str:
    cleaned = re.sub(r"[\r\n\t]+", " ", _scrub_private_emails(name)).strip()
    if not cleaned:
        return ""
    escaped = _escape_bibtex(cleaned)
    if "&" in cleaned or re.search(r"\band\b", cleaned, re.IGNORECASE) or _CSL_CORP_RE.search(cleaned):
        return "{" + escaped + "}"
    return escaped


def _ascii_slug_token(text: str, max_len: int = 16) -> str:
    folded = unicodedata.normalize("NFKD", str(text or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]", "", folded.lower())[:max_len]


def _make_citation_key(book: dict[str, Any], used: set[str]) -> str:
    authors = [str(a).strip() for a in (book.get("authors") or []) if str(a).strip()]
    surname = ""
    for raw_author in authors:
        stripped = _PRIVATE_EMAIL_RE.sub("", raw_author).strip(" ,;<>()")
        if not stripped:
            continue
        if "," in stripped:
            cand_surname = _ascii_slug_token(stripped.split(",", 1)[0])
        else:
            tokens = [t for t in re.split(r"\s+", stripped) if t]
            if tokens and tokens[-1].lower() in _NAME_SUFFIXES and len(tokens) > 1:
                tokens = tokens[:-1]
            cand_surname = _ascii_slug_token(tokens[-1] if tokens else stripped)
        if cand_surname:
            surname = cand_surname
            break

    year_val = _coerce_positive_int(book.get("publication_year"))
    year_part = str(year_val) if year_val is not None else "nd"

    title_words = re.findall(r"[A-Za-z0-9]+", unicodedata.normalize("NFKD", str(book.get("title") or "")).encode("ascii", "ignore").decode("ascii"))
    sig_word = ""
    for w in title_words:
        wl = w.lower()
        if wl not in _CITEKEY_STOPWORDS and len(wl) >= 2:
            sig_word = wl[:14]
            break
    if not sig_word and title_words:
        sig_word = title_words[0].lower()[:14]

    base = f"{surname or 'anon'}{year_part}{sig_word}"
    if not re.fullmatch(r"[a-z0-9_-]+", base):
        base = _ascii_slug_token(str(book.get("id") or "book"), max_len=24) or "book"

    if base not in used:
        used.add(base)
        return base
    for suffix_idx in range(26):
        cand = f"{base}{chr(ord('a') + suffix_idx)}"
        if cand not in used:
            used.add(cand)
            return cand
    n = 2
    while True:
        cand = f"{base}_{n}"
        if cand not in used:
            used.add(cand)
            return cand
        n += 1


def _parse_csl_name(raw_name: Any) -> dict[str, str]:
    cleaned = re.sub(r"\s+", " ", _scrub_private_emails(raw_name)).strip()
    if not cleaned:
        return {}
    if _CSL_CORP_RE.search(cleaned) or "&" in cleaned or re.search(r"\band\b", cleaned, re.IGNORECASE):
        return {"literal": cleaned}
    if "," in cleaned:
        parts = [p.strip() for p in cleaned.split(",", 1)]
        if parts[0]:
            out: dict[str, str] = {"family": parts[0]}
            if len(parts) > 1 and parts[1]:
                out["given"] = parts[1]
            return out
    tokens = cleaned.split(" ")
    if len(tokens) == 1:
        return {"literal": cleaned}
    suffix = ""
    if tokens[-1].lower() in _NAME_SUFFIXES and len(tokens) >= 3:
        suffix = tokens.pop()
    out = {"family": tokens[-1], "given": " ".join(tokens[:-1])}
    if suffix:
        out["suffix"] = suffix
    return out


def _book_citation_keywords(book: dict[str, Any]) -> list[str]:
    seen: set[str] = set()
    out: list[str] = []
    raw_items: list[str] = []
    if book.get("primary_specialty"):
        raw_items.append(str(book["primary_specialty"]))
    if book.get("book_role"):
        raw_items.append(str(book["book_role"]))
    for k in (book.get("plant_taxa") or []):
        raw_items.append(str(k))
    for k in (book.get("key_topics") or []):
        raw_items.append(str(k))
    for item in raw_items:
        clean = re.sub(r"\s+", " ", _scrub_private_emails(item)).strip()
        low = clean.lower()
        if clean and low not in seen:
            seen.add(low)
            out.append(clean)
    return out


def _book_citation_notes(book: dict[str, Any]) -> str:
    parts: list[str] = []
    lc = _scrub_private_emails(book.get("lc_classification") or "").strip()
    dewey = _scrub_private_emails(book.get("dewey_decimal") or "").strip()
    if lc:
        parts.append(f"LC: {lc}")
    if dewey:
        parts.append(f"Dewey: {dewey}")
    for ann in (book.get("annotations") or []):
        content = re.sub(r"\s+", " ", _scrub_private_emails(ann.get("content") or "")).strip()
        if not content:
            continue
        ntype = re.sub(r"\s+", " ", _scrub_private_emails(ann.get("note_type") or "note")).strip()
        parts.append(f"[{ntype}] {content}")
    return " | ".join(parts)


def build_bibtex_bytes(catalog: dict[str, Any]) -> bytes:
    """Build a properly escaped BibTeX (.bib) export from catalog books (never leaking private emails)."""
    books = catalog.get("books") or []
    safe_col = re.sub(r"[\r\n]+", " ", _scrub_private_emails(COLLECTION_NAME)).strip() or "library"
    lines = [
        f"% Photo Book Catalog BibTeX Export (v{VERSION})",
        f"% Collection: {safe_col}",
        f"% Exported: {now_iso()} | Books: {len(books)}",
        "",
    ]
    used_keys: set[str] = set()
    for b in books:
        citekey = _make_citation_key(b, used_keys)
        title = str(b.get("title") or "").strip()
        subtitle = str(b.get("subtitle") or "").strip()
        full_title = f"{title}: {subtitle}" if (title and subtitle) else (title or subtitle or "Untitled")

        fields: list[tuple[str, str]] = [("title", _escape_bibtex(full_title))]
        authors = [_escape_bibtex_author(a) for a in (b.get("authors") or [])]
        authors = [a for a in authors if a]
        if authors:
            fields.append(("author", " and ".join(authors)))
        editors = [_escape_bibtex_author(e) for e in (b.get("contributors") or [])]
        editors = [e for e in editors if e]
        if editors:
            fields.append(("editor", " and ".join(editors)))
        if b.get("publisher"):
            fields.append(("publisher", _escape_bibtex(b["publisher"])))
        year_val = _coerce_positive_int(b.get("publication_year"))
        if year_val is not None:
            fields.append(("year", str(year_val)))
        if b.get("edition"):
            fields.append(("edition", _escape_bibtex(b["edition"])))
        isbn = str(b.get("isbn_13") or b.get("isbn_10") or "").strip()
        if isbn:
            fields.append(("isbn", _escape_bibtex(isbn)))
        pages_val = _coerce_positive_int(b.get("page_count"))
        if pages_val is not None:
            fields.append(("pagetotal", str(pages_val)))
        if b.get("language"):
            fields.append(("language", _escape_bibtex(b["language"])))
        kws = _book_citation_keywords(b)
        if kws:
            fields.append(("keywords", _escape_bibtex(", ".join(kws))))
        if b.get("default_description"):
            fields.append(("abstract", _escape_bibtex(b["default_description"])))
        note_str = _book_citation_notes(b)
        if note_str:
            fields.append(("note", _escape_bibtex(note_str)))

        lines.append(f"@book{{{citekey},")
        for idx, (k, v) in enumerate(fields):
            comma = "," if idx + 1 < len(fields) else ""
            lines.append(f"  {k} = {{{v}}}{comma}")
        lines.append("}")
        lines.append("")
    return "\n".join(lines).encode("utf-8")


def build_csl_json_bytes(catalog: dict[str, Any]) -> bytes:
    """Build a CSL-JSON 1.0.2 bibliography array from catalog books (never leaking private emails)."""
    books = catalog.get("books") or []
    items: list[dict[str, Any]] = []
    used_keys: set[str] = set()
    for b in books:
        citekey = _make_citation_key(b, used_keys)
        title = re.sub(r"\s+", " ", _scrub_private_emails(b.get("title") or "")).strip()
        subtitle = re.sub(r"\s+", " ", _scrub_private_emails(b.get("subtitle") or "")).strip()
        full_title = f"{title}: {subtitle}" if (title and subtitle) else (title or subtitle or "Untitled")

        entry: dict[str, Any] = {
            "id": citekey,
            "type": "book",
            "title": full_title,
        }
        if title and subtitle:
            entry["title-short"] = title

        csl_authors = [p for p in (_parse_csl_name(a) for a in (b.get("authors") or [])) if p]
        if csl_authors:
            entry["author"] = csl_authors
        csl_editors = [p for p in (_parse_csl_name(e) for e in (b.get("contributors") or [])) if p]
        if csl_editors:
            entry["editor"] = csl_editors

        publisher = re.sub(r"\s+", " ", _scrub_private_emails(b.get("publisher") or "")).strip()
        if publisher:
            entry["publisher"] = publisher

        year_val = _coerce_positive_int(b.get("publication_year"))
        if year_val is not None:
            entry["issued"] = {"date-parts": [[year_val]]}

        edition = re.sub(r"\s+", " ", _scrub_private_emails(b.get("edition") or "")).strip()
        if edition:
            entry["edition"] = edition

        isbn = _scrub_private_emails(b.get("isbn_13") or b.get("isbn_10") or "").strip()
        if isbn:
            entry["ISBN"] = isbn

        pages_val = _coerce_positive_int(b.get("page_count"))
        if pages_val is not None:
            entry["number-of-pages"] = str(pages_val)

        lang = _scrub_private_emails(b.get("language") or "").strip()
        if lang:
            entry["language"] = lang

        call_num = _scrub_private_emails(b.get("lc_classification") or b.get("dewey_decimal") or "").strip()
        if call_num:
            entry["call-number"] = call_num

        kws = _book_citation_keywords(b)
        if kws:
            entry["keyword"] = ", ".join(kws)

        desc = re.sub(r"\s+", " ", _scrub_private_emails(b.get("default_description") or "")).strip()
        if desc:
            entry["abstract"] = desc

        note_str = _book_citation_notes(b)
        if note_str:
            entry["note"] = note_str

        items.append(entry)
    return (json.dumps(items, indent=2, ensure_ascii=False) + "\n").encode("utf-8")


def _safe_json_str_list(raw: Any) -> list[str]:
    if not raw:
        return []
    try:
        parsed = json.loads(raw) if isinstance(raw, str) else raw
        if isinstance(parsed, list):
            return [str(x).strip() for x in parsed if str(x).strip()]
    except Exception:
        pass
    return []


def run_vault_doctor(data_dir: Path | None = None, *, include_paths: bool = True) -> dict[str, Any]:
    """Strictly read-only vault health & integrity diagnostic (never creates or mutates files)."""
    ddir = (Path(data_dir) if data_dir is not None else DATA_DIR).resolve()
    db_file = ddir / "catalog.db"
    wal_file = ddir / "catalog.db-wal"
    shm_file = ddir / "catalog.db-shm"
    pdir = ddir / "photos"
    sdir = ddir / "snapshots"

    def _safe_file_size(p: Path) -> int:
        try:
            return p.stat().st_size if p.is_file() else 0
        except OSError:
            return 0

    def _safe_dir_bytes(d: Path, recursive: bool = False) -> int:
        if not d.is_dir():
            return 0
        total = 0
        try:
            it = d.rglob("*") if recursive else d.iterdir()
            for entry in it:
                try:
                    if entry.is_file() and not entry.is_symlink():
                        total += entry.stat().st_size
                except OSError:
                    continue
        except OSError:
            pass
        return total

    db_exists = db_file.is_file()
    db_bytes = _safe_file_size(db_file)
    wal_bytes = _safe_file_size(wal_file)
    shm_bytes = _safe_file_size(shm_file)
    photos_dir_bytes = _safe_dir_bytes(pdir, recursive=False)
    snapshots_dir_bytes = _safe_dir_bytes(sdir, recursive=True)

    errors: list[str] = []
    warnings: list[str] = []
    checks: list[dict[str, Any]] = []

    def _safe_exc_msg(exc: BaseException) -> str:
        if include_paths:
            return str(exc)
        if isinstance(exc, OSError) and exc.strerror:
            msg = str(exc.strerror)
        else:
            msg = str(exc)
        for p in (str(pdir), str(sdir), str(db_file), str(ddir)):
            if p and p in msg:
                msg = msg.replace(p, "<vault>")
        return msg

    # 1. Snapshots inspection (strictly read-only)
    snapshot_count = 0
    corrupt_snapshots: list[str] = []
    if sdir.is_dir():
        try:
            snap_children = sorted(sdir.iterdir())
        except OSError as exc:
            errors.append(f"Cannot read snapshots directory: {_safe_exc_msg(exc)}")
            snap_children = []
        for child in snap_children:
            if not child.is_dir() or child.is_symlink():
                continue
            mf = child / "manifest.json"
            dbf = child / "catalog.sqlite"
            if mf.is_file() and dbf.is_file() and not mf.is_symlink() and not dbf.is_symlink():
                try:
                    parsed_mf = json.loads(mf.read_text(encoding="utf-8"))
                    db_sz = dbf.stat().st_size
                    with dbf.open("rb") as fh:
                        header = fh.read(16)
                    if isinstance(parsed_mf, dict) and db_sz >= 100 and header == b"SQLite format 3\x00":
                        snapshot_count += 1
                    else:
                        corrupt_snapshots.append(child.name)
                except Exception:
                    corrupt_snapshots.append(child.name)
            elif child.name.startswith("snap_"):
                corrupt_snapshots.append(child.name)
    if corrupt_snapshots:
        warnings.append(f"{len(corrupt_snapshots)} snapshot directory(ies) incomplete or corrupt: {', '.join(corrupt_snapshots[:5])}")

    # 2. Disk photo inventory (strictly read-only)
    disk_photo_files: list[str] = []
    if pdir.is_dir():
        try:
            for entry in sorted(pdir.iterdir(), key=lambda p: p.name):
                if entry.is_file() or entry.is_symlink():
                    disk_photo_files.append(entry.name)
        except OSError as exc:
            errors.append(f"Cannot read photos directory: {_safe_exc_msg(exc)}")

    wal_mode = "missing"
    qc_ok = False
    qc_msgs: list[str] = []
    book_count = 0
    photo_record_count = 0
    missing_photos: list[dict[str, Any]] = []
    orphaned_photos: list[str] = []
    dup_pair_count = 0
    dup_affected_count = 0

    if not db_exists:
        err_msg = f"SQLite catalog database not found ({db_file.name})"
        errors.append(err_msg)
        qc_msgs = [err_msg]
        checks.append({"name": "sqlite_database", "status": "error", "detail": err_msg})
    else:
        db_uri = f"file:{urllib.parse.quote(str(db_file), safe='/')}?mode=ro"
        conn: sqlite3.Connection | None = None
        try:
            try:
                conn = sqlite3.connect(db_uri, uri=True, timeout=5.0, check_same_thread=False)
                conn.row_factory = sqlite3.Row
                conn.execute("PRAGMA busy_timeout=5000;")
                jm_row = conn.execute("PRAGMA journal_mode;").fetchone()
            except sqlite3.OperationalError:
                if wal_bytes > 0:
                    raise
                if conn is not None:
                    try:
                        conn.close()
                    except Exception:
                        pass
                conn = sqlite3.connect(db_uri + "&immutable=1", uri=True, timeout=5.0, check_same_thread=False)
                conn.row_factory = sqlite3.Row
                jm_row = conn.execute("PRAGMA journal_mode;").fetchone()
            wal_mode = str(jm_row[0]).lower() if jm_row else "unknown"
            qc_rows = conn.execute("PRAGMA quick_check;").fetchall()
            qc_msgs = [str(r[0]) for r in qc_rows]
            qc_ok = len(qc_msgs) == 1 and qc_msgs[0].lower() == "ok"
            if not qc_ok:
                errors.append(f"SQLite PRAGMA quick_check failed: {'; '.join(qc_msgs[:5])}")
            checks.append({
                "name": "sqlite_quick_check",
                "status": "ok" if qc_ok else "error",
                "detail": qc_msgs[0] if qc_msgs else "empty result",
            })
            if wal_mode != "wal":
                warnings.append(f"SQLite journal_mode is '{wal_mode}' (expected 'wal')")
            checks.append({
                "name": "sqlite_wal_mode",
                "status": "ok" if wal_mode == "wal" else "warn",
                "detail": f"journal_mode={wal_mode} (db={db_bytes}B, wal={wal_bytes}B, shm={shm_bytes}B)",
            })

            tables = {
                str(r[0])
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
            }
            required_tables = {"books", "book_photos"}
            missing_tables = sorted(required_tables - tables)
            if missing_tables:
                err_msg = f"Missing required SQLite table(s): {', '.join(missing_tables)}"
                errors.append(err_msg)
                checks.append({"name": "sqlite_schema", "status": "error", "detail": err_msg})
            else:
                checks.append({"name": "sqlite_schema", "status": "ok", "detail": f"{len(tables)} tables present"})
                book_rows = conn.execute(
                    "SELECT id, title, authors_json, isbn_13, isbn_10, publication_year FROM books ORDER BY created_at DESC"
                ).fetchall()
                book_count = len(book_rows)
                light_books = [
                    {
                        "id": str(r["id"]),
                        "title": str(r["title"] or ""),
                        "authors": _safe_json_str_list(r["authors_json"]),
                        "isbn_13": str(r["isbn_13"] or ""),
                        "isbn_10": str(r["isbn_10"] or ""),
                        "publication_year": r["publication_year"],
                        "primary_photo_id": "",
                        "photos": [],
                    }
                    for r in book_rows
                ]
                dup_info = compute_catalog_duplicates(light_books, threshold=0.78)
                dup_pair_count = int(dup_info["duplicate_pair_count"])
                dup_affected_count = int(dup_info["affected_book_count"])
                if dup_pair_count > 0:
                    warnings.append(
                        f"{dup_pair_count} possible duplicate pair(s) detected across {dup_affected_count} book(s)"
                    )

                pdir_resolved = pdir.resolve()
                photo_rows = conn.execute(
                    "SELECT id, book_id, file_name, thumb_name FROM book_photos ORDER BY id ASC"
                ).fetchall()
                photo_record_count = len(photo_rows)
                expected_names: set[str] = set()
                for pr in photo_rows:
                    pid = str(pr["id"] or "")
                    bid = str(pr["book_id"] or "")
                    fname = str(pr["file_name"] or "").strip()
                    tname = str(pr["thumb_name"] or "").strip()
                    if pid:
                        expected_names.add(f"{pid}_orig.jpg")
                    for kind, nm in (("full", fname), ("thumb", tname)):
                        if not nm:
                            if kind == "full":
                                missing_photos.append({"photo_id": pid, "book_id": bid, "kind": kind, "file_name": ""})
                            continue
                        if Path(nm).name != nm or nm in (".", ".."):
                            missing_photos.append({"photo_id": pid, "book_id": bid, "kind": kind, "file_name": nm})
                            continue
                        expected_names.add(nm)
                        fp = pdir / nm
                        try:
                            if fp.is_symlink() or fp.resolve().parent != pdir_resolved or not fp.is_file() or fp.stat().st_size <= 0:
                                missing_photos.append({"photo_id": pid, "book_id": bid, "kind": kind, "file_name": nm})
                        except OSError:
                            missing_photos.append({"photo_id": pid, "book_id": bid, "kind": kind, "file_name": nm})

                orphaned_photos = [nm for nm in disk_photo_files if nm not in expected_names]
                if missing_photos:
                    errors.append(f"{len(missing_photos)} referenced photo file(s) missing, symlinked, or empty on disk")
                if orphaned_photos:
                    warnings.append(f"{len(orphaned_photos)} orphaned photo file(s) in photos/ not referenced in catalog.db")
        except (sqlite3.DatabaseError, OSError) as exc:
            safe_exc = _safe_exc_msg(exc)
            err_msg = f"Failed reading SQLite database: {safe_exc}"
            errors.append(err_msg)
            wal_mode = "error"
            qc_ok = False
            qc_msgs = [safe_exc]
            checks.append({"name": "sqlite_quick_check", "status": "error", "detail": safe_exc})
        finally:
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

    checks.append({
        "name": "photo_files",
        "status": "error" if missing_photos else ("warn" if orphaned_photos else "ok"),
        "detail": (
            f"records={photo_record_count}, disk={len(disk_photo_files)}, "
            f"missing={len(missing_photos)}, orphaned={len(orphaned_photos)}"
        ),
    })
    checks.append({
        "name": "snapshots",
        "status": "warn" if corrupt_snapshots else "ok",
        "detail": f"valid={snapshot_count}, corrupt={len(corrupt_snapshots)}",
    })
    checks.append({
        "name": "duplicate_candidates",
        "status": "warn" if dup_pair_count > 0 else "ok",
        "detail": f"pairs={dup_pair_count}, affected_books={dup_affected_count}",
    })

    ok = len(errors) == 0
    status = "error" if not ok else ("warn" if warnings else "ok")
    storage_obj: dict[str, Any] = {
        "db_exists": db_exists,
        "db_bytes": db_bytes,
        "wal_bytes": wal_bytes,
        "shm_bytes": shm_bytes,
        "total_db_bytes": db_bytes + wal_bytes + shm_bytes,
        "photos_dir_bytes": photos_dir_bytes,
        "snapshots_dir_bytes": snapshots_dir_bytes,
    }
    if include_paths:
        storage_obj["data_dir"] = str(ddir)

    return {
        "ok": ok,
        "status": status,
        "version": VERSION,
        "ts": now_iso(),
        "collection": COLLECTION_NAME,
        "wal_mode": wal_mode,
        "quick_check": {
            "ok": qc_ok,
            "result": qc_msgs[0] if qc_msgs else "error",
            "messages": qc_msgs[:20],
        },
        "db_bytes": db_bytes,
        "wal_bytes": wal_bytes,
        "shm_bytes": shm_bytes,
        "book_count": book_count,
        "photo_record_count": photo_record_count,
        "snapshot_count": snapshot_count,
        "duplicate_candidate_count": dup_pair_count,
        "duplicate_affected_books": dup_affected_count,
        "storage": storage_obj,
        "photos": {
            "db_records": photo_record_count,
            "disk_files": len(disk_photo_files),
            "missing_count": len(missing_photos),
            "missing_files": missing_photos[:50],
            "orphaned_count": len(orphaned_photos),
            "orphaned_files": orphaned_photos[:50],
        },
        "snapshots": {
            "count": snapshot_count,
            "corrupt_count": len(corrupt_snapshots),
            "corrupt_dirs": corrupt_snapshots[:20],
        },
        "duplicates": {
            "candidate_pair_count": dup_pair_count,
            "affected_book_count": dup_affected_count,
        },
        "checks": checks,
        "errors": errors,
        "warnings": warnings,
    }


def format_vault_doctor_report(report: dict[str, Any]) -> str:
    st = report.get("storage") or {}
    ph = report.get("photos") or {}
    sn = report.get("snapshots") or {}
    dp = report.get("duplicates") or {}
    qc = report.get("quick_check") or {}
    lines = [
        f"=== Photo Book Catalog Vault Doctor v{report.get('version', VERSION)} ({str(report.get('status', 'unknown')).upper()}) ===",
        f"Collection : {report.get('collection', COLLECTION_NAME)}",
        f"Data Dir   : {st.get('data_dir', str(DATA_DIR))}",
        f"SQLite     : quick_check={qc.get('result', 'unknown')} | journal_mode={report.get('wal_mode', 'unknown')}",
        f"DB Sizes   : db={st.get('db_bytes', 0)} B | wal={st.get('wal_bytes', 0)} B | shm={st.get('shm_bytes', 0)} B",
        f"Catalog    : books={report.get('book_count', 0)} | photo_records={ph.get('db_records', 0)} | disk_photos={ph.get('disk_files', 0)}",
        f"Photo Audit: missing={ph.get('missing_count', 0)} | orphaned={ph.get('orphaned_count', 0)}",
        f"Snapshots  : valid={sn.get('count', 0)} | corrupt={sn.get('corrupt_count', 0)} | bytes={st.get('snapshots_dir_bytes', 0)} B",
        f"Duplicates : candidate_pairs={dp.get('candidate_pair_count', 0)} | affected_books={dp.get('affected_book_count', 0)}",
    ]
    for err in report.get("errors") or []:
        lines.append(f"  [ERROR] {err}")
    for warn in report.get("warnings") or []:
        lines.append(f"  [WARN]  {warn}")
    if not report.get("errors") and not report.get("warnings"):
        lines.append("  All vault integrity checks passed cleanly.")
    return "\n".join(lines)


def build_feedback_csv_bytes(feedback_list: list[dict[str, Any]]) -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow([
        "ID", "Submitted At", "Reviewer", "Sentiment", "Category",
        "Active View", "Referenced Book", "Status", "Feedback Message",
    ])
    for fb in feedback_list:
        writer.writerow([
            fb.get("id", ""),
            fb.get("created_at", ""),
            fb.get("reviewer_name", "Guest Reviewer"),
            fb.get("sentiment", "suggestion"),
            fb.get("category", "general"),
            fb.get("view_context", ""),
            fb.get("book_title", ""),
            fb.get("status", "open"),
            fb.get("message", ""),
        ])
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


def check_feedback_rate_limit(client_ip: str) -> None:
    now = time.time()
    with _FEEDBACK_RATE_LOCK:
        recent = [t for t in _FEEDBACK_IP_TIMESTAMPS.get(client_ip, []) if now - t < 60.0]
        if len(recent) >= 15:
            raise ValueError("Too many feedback submissions in the last minute. Please wait a moment.")
        recent.append(now)
        _FEEDBACK_IP_TIMESTAMPS[client_ip] = recent


def is_discord_configured() -> bool:
    webhook_url = os.environ.get("DISCORD_WEBHOOK_URL", "").strip()
    bot_token = os.environ.get("DISCORD_BOT_TOKEN", "").strip()
    channel_id = os.environ.get("DISCORD_CHANNEL_ID", "").strip()
    return bool(webhook_url or (bot_token and channel_id))


def heuristic_triage_feedback(message: str) -> dict[str, str]:
    """Deterministic zero-latency classifier for reviewer feedback when no manual dropdowns exist."""
    low = (message or "").lower()
    if any(k in low for k in ("broken", "bug", "error", "crash", "doesn't work", "didn't work", "won't", "missing image", "overlap", "cut off", "wrong isbn", "issue")):
        sentiment = "issue"
    elif any(k in low for k in ("love", "great", "awesome", "beautiful", "fantastic", "clean", "nice", "well done", "looks good", "looks great", "impressed")) and not any(
        k in low for k in ("but ", "however", "could ", "should ", "would be nice", "wish ", "maybe ")
    ):
        sentiment = "praise"
    else:
        sentiment = "suggestion"

    if any(k in low for k in ("group", "pair", "cluster", "taxon", "specialty", "shelf", "category", "tag")):
        category = "groupings"
    elif any(k in low for k in ("color", "parchment", "dark", "theme", "font", "layout", "style", "gallery", "ledger", "dossier", "mobile", "spacing", "button")):
        category = "design_ui"
    elif any(k in low for k in ("isbn", "cover", "photo", "author", "title", "description", "annotation", "edition", "scan")):
        category = "catalog_data"
    elif any(k in low for k in ("export", "excel", "xlsx", "pdf", "csv", "snapshot", "backup", "search", "filter", "add ", "feature")):
        category = "feature_idea"
    else:
        category = "general"

    first_line = re.sub(r"\s+", " ", (message or "").strip().splitlines()[0] if (message or "").strip() else "")
    headline = (first_line[:68].rstrip(" .,;:") + "...") if len(first_line) > 70 else first_line
    return {"sentiment": sentiment, "category": category, "headline": headline}


def auto_triage_feedback(message: str) -> dict[str, str]:
    """Uses fast Gemini classification when configured, falling back cleanly to heuristic_triage_feedback."""
    base = heuristic_triage_feedback(message)
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key or len((message or "").strip()) < 8:
        return base

    prompt = (
        "Classify this reviewer feedback for a photo-centric book inventory webpage.\n"
        f"Feedback: {message[:1200]}\n\n"
        "Return ONLY valid JSON with keys:\n"
        '{"sentiment": "praise|suggestion|issue", '
        '"category": "general|design_ui|groupings|catalog_data|feature_idea", '
        '"headline": "Crisp 5-9 word title summarizing the core point"}'
    )
    payload = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"},
    }
    for model in ("models/gemini-3.1-flash-lite", "models/gemini-3-flash-preview"):
        ep = f"https://generativelanguage.googleapis.com/v1beta/{model}:generateContent?key={api_key}"
        try:
            _, _, resp = http_json("POST", ep, headers={"Content-Type": "application/json"}, body=payload, timeout=6)
            txt = resp["candidates"][0]["content"]["parts"][0]["text"].strip()
            txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", txt, flags=re.S).strip()
            parsed = json.loads(txt)
            if isinstance(parsed, dict):
                sent = str(parsed.get("sentiment") or "").strip().lower()
                cat = str(parsed.get("category") or "").strip().lower()
                hl = str(parsed.get("headline") or "").strip()[:90]
                return {
                    "sentiment": sent if sent in VALID_FEEDBACK_SENTIMENTS else base["sentiment"],
                    "category": cat if cat in VALID_FEEDBACK_CATEGORIES else base["category"],
                    "headline": hl or base["headline"],
                }
        except Exception:
            continue
    return base


def get_smtp_config() -> dict[str, Any]:
    host = os.environ.get("SMTP_HOST", "").strip()
    port = int(os.environ.get("SMTP_PORT", "587") or "587")
    tls = os.environ.get("SMTP_TLS", "1").strip().lower() not in ("0", "false", "no")
    use_ssl = os.environ.get("SMTP_SSL", "0").strip().lower() in ("1", "true", "yes")
    user = os.environ.get("SMTP_USER", "").strip()
    pwd = os.environ.get("SMTP_PASS", "").strip()
    from_addr = os.environ.get("SMTP_FROM", "").strip() or user
    sender_name = os.environ.get("SMTP_SENDER_NAME", "").strip() or f"{COLLECTION_NAME} Library"
    return {
        "host": host,
        "port": port,
        "tls": tls,
        "ssl": use_ssl,
        "user": user,
        "pass": pwd,
        "from": from_addr,
        "sender_name": sender_name,
    }


def is_smtp_configured() -> bool:
    cfg = get_smtp_config()
    return bool(cfg["host"] and cfg["from"] and (cfg["user"] and cfg["pass"] if "gmail" in cfg["host"].lower() else True))


def send_feedback_update_email(
    to_email: str,
    reviewer_name: str,
    original_feedback: str,
    subject: str,
    change_description: str,
    change_link: str,
) -> None:
    cfg = get_smtp_config()
    if not cfg["host"] or not cfg["from"]:
        raise RuntimeError("SMTP is not configured on this server (set SMTP_HOST, SMTP_USER, SMTP_PASS, SMTP_FROM in .env)")
    if not EMAIL_RE.fullmatch((to_email or "").strip()):
        raise ValueError("Invalid recipient email address")

    greeting_name = (reviewer_name or "").strip()
    hi_line = f"Hi {greeting_name}," if greeting_name and greeting_name.lower() != "guest reviewer" else "Hi there,"
    app_label = cfg["sender_name"]

    plain_body = (
        f"{hi_line}\n\n"
        f"Thank you for reviewing the {app_label} and sharing your feedback! "
        f"We've updated the site based on your input:\n\n"
        f"WHAT CHANGED:\n{change_description.strip()}\n\n"
        f"VIEW THE UPDATE:\n{change_link.strip()}\n\n"
        f"---\n"
        f"Your original feedback:\n\"{original_feedback.strip()}\"\n\n"
        f"Feel free to explore the updated page and drop additional notes anytime.\n"
        f"— {app_label}\n"
    )

    html_body = f"""<!DOCTYPE html>
<html lang="en">
<body style="margin:0;padding:24px 12px;background:#f4efe4;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;color:#152820;">
  <div style="max-width:600px;margin:0 auto;background:#fcf9f2;border:1px solid #cdd8d1;border-radius:12px;overflow:hidden;box-shadow:0 8px 24px rgba(20,40,32,0.08);">
    <div style="background:#0f3a2a;padding:18px 24px;color:#ecf8f2;">
      <div style="font-family:monospace;font-size:11px;letter-spacing:0.08em;color:#86efac;text-transform:uppercase;">{html_mod.escape(app_label)} &bull; Site Update</div>
      <div style="font-size:20px;font-weight:700;margin-top:4px;font-family:Georgia,serif;">Your Feedback Is Live</div>
    </div>
    <div style="padding:22px 24px;line-height:1.6;font-size:15px;">
      <p style="margin:0 0 14px;">{html_mod.escape(hi_line)}</p>
      <p style="margin:0 0 16px;color:#354f43;">Thank you for reviewing the library catalog and sharing your input. Here is what was updated on the site:</p>
      <div style="background:#ffffff;border:1px solid #cdd8d1;border-left:4px solid #0f7a53;border-radius:6px;padding:14px 16px;margin:0 0 18px;white-space:pre-wrap;">{html_mod.escape(change_description.strip())}</div>
      <div style="margin:20px 0 22px;">
        <a href="{html_mod.escape(change_link.strip())}" style="display:inline-block;background:#0f7a53;color:#ffffff;text-decoration:none;font-weight:700;font-size:14px;padding:11px 20px;border-radius:8px;">View the Update &rarr;</a>
        <div style="margin-top:8px;font-family:monospace;font-size:12px;color:#5f786c;word-break:break-all;">{html_mod.escape(change_link.strip())}</div>
      </div>
      <div style="border-top:1px dashed #cdd8d1;padding-top:14px;margin-top:16px;font-size:13px;color:#546b60;">
        <div style="font-family:monospace;font-size:11px;text-transform:uppercase;letter-spacing:0.05em;margin-bottom:5px;color:#9a6700;">Your Original Feedback</div>
        <blockquote style="margin:0;padding:8px 12px;background:#f6f1e6;border-radius:6px;font-style:italic;white-space:pre-wrap;">{html_mod.escape(original_feedback.strip())}</blockquote>
      </div>
    </div>
  </div>
</body>
</html>"""

    em = EmailMessage()
    em["Subject"] = subject.strip()[:200]
    from_addr = cfg["from"]
    em["From"] = f"{app_label} <{from_addr}>" if app_label and "<" not in from_addr else from_addr
    em["To"] = to_email.strip()
    em.set_content(plain_body)
    em.add_alternative(html_body, subtype="html")

    if cfg["ssl"]:
        with smtplib.SMTP_SSL(cfg["host"], cfg["port"], timeout=20) as smtp:
            if cfg["user"] and cfg["pass"]:
                smtp.login(cfg["user"], cfg["pass"])
            smtp.send_message(em)
    else:
        with smtplib.SMTP(cfg["host"], cfg["port"], timeout=20) as smtp:
            if cfg["tls"]:
                smtp.starttls()
            if cfg["user"] and cfg["pass"]:
                smtp.login(cfg["user"], cfg["pass"])
            smtp.send_message(em)


def build_change_link(target_path: str = "/", change_id: str = "") -> str:
    base = (os.environ.get("PUBLIC_APP_URL", "").strip() or f"http://127.0.0.1:{PORT}").rstrip("/")
    raw_path = (target_path or "/").strip()
    if not raw_path.startswith("/"):
        raw_path = "/" + raw_path
    parsed = urllib.parse.urlparse(raw_path)
    qs = urllib.parse.parse_qs(parsed.query)
    if change_id:
        qs["change"] = [change_id]
    new_q = urllib.parse.urlencode(qs, doseq=True)
    path_part = parsed.path or "/"
    return f"{base}{path_part}" + (f"?{new_q}" if new_q else "")


def heuristic_compare_feedback_to_changelog(
    fb_row: dict[str, Any],
    changelog: list[dict[str, Any]],
) -> dict[str, Any]:
    """Deterministic requested-change vs site-changelog comparison fallback."""
    fb_id = str(fb_row.get("id") or "")
    req_text = str(fb_row.get("message") or "").strip()
    req_ts = str(fb_row.get("created_at") or "")
    stop = {
        "the", "and", "for", "with", "that", "this", "from", "have", "would", "could",
        "should", "please", "make", "page", "site", "when", "into", "your", "more", "some",
        "very", "just", "like", "looks", "really", "also", "want", "need", "book", "books",
    }

    def toks(s: str) -> set[str]:
        return {w for w in re.findall(r"[a-z0-9]{3,}", s.lower()) if w not in stop}

    req_toks = toks(req_text)
    best_entry: dict[str, Any] | None = None
    best_score = 0.0
    explicit_link = False

    for chg in changelog:
        if chg.get("feedback_id") and chg["feedback_id"] == fb_id:
            best_entry = chg
            best_score = 1.0
            explicit_link = True
            break
        chg_toks = toks(f"{chg.get('title', '')} {chg.get('description', '')}")
        if not req_toks or not chg_toks:
            continue
        inter = req_toks & chg_toks
        if not inter:
            continue
        score = len(inter) / max(1, min(len(req_toks), len(chg_toks)))
        # Prefer changelog entries recorded after the feedback was submitted
        if req_ts and str(chg.get("created_at") or "") >= req_ts:
            score = min(0.99, score + 0.12)
        if score > best_score:
            best_score = score
            best_entry = chg

    if explicit_link and best_entry:
        status = "verified"
        conf = 96
        notes = f"Explicitly linked to site log entry '{best_entry['title']}' ({best_entry['id']})."
    elif best_entry and best_score >= 0.42:
        status = "verified"
        conf = min(92, int(round(best_score * 100)))
        notes = f"Matched reviewer request against site log entry '{best_entry['title']}' ({best_entry['id']})."
    elif best_entry and best_score >= 0.22:
        status = "partial"
        conf = int(round(best_score * 100))
        notes = f"Partial overlap with '{best_entry['title']}'; review the draft below to confirm accuracy before emailing."
    else:
        status = "unmatched"
        conf = 0
        best_entry = None
        notes = "No matching entry was found in the Site Change Log yet. Record the shipped change in the Site Log below before emailing the reviewer."

    if best_entry:
        link = build_change_link(best_entry.get("target_path", "/"), best_entry["id"])
        subject = f"Update on your {COLLECTION_NAME} feedback: {best_entry['title']}"
        desc = f"{best_entry['title']} — {best_entry['description']}"
        cid = best_entry["id"]
        ctitle = best_entry["title"]
    else:
        link = build_change_link("/?changelog=1")
        subject = f"Update on your {COLLECTION_NAME} library feedback"
        desc = ""
        cid = ""
        ctitle = ""

    return {
        "match_status": status,
        "confidence": conf,
        "matched_change_id": cid,
        "matched_change_title": ctitle,
        "comparison_notes": notes,
        "change_url": link,
        "email_subject": subject,
        "email_description": desc,
    }


def compare_feedback_with_site_log(fb_id: str) -> tuple[dict[str, Any], dict[str, Any], list[dict[str, Any]]]:
    """Loads feedback, site_changelog, and activity_logs and runs fact-checked Gemini + fallback comparison."""
    with DB_LOCK:
        conn = get_db()
        try:
            row = conn.execute("SELECT * FROM reviewer_feedback WHERE id = ?", (fb_id,)).fetchone()
            if not row:
                raise FileNotFoundError(f"Feedback {fb_id} not found")
            fb_row = dict(row)
            changelog = list_changelog_entries(conn, limit=40)
            act_rows = [
                dict(r)
                for r in conn.execute("SELECT ts, level, msg FROM activity_logs ORDER BY id DESC LIMIT 35").fetchall()
            ]
        finally:
            conn.close()

    fallback = heuristic_compare_feedback_to_changelog(fb_row, changelog)
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key or not changelog:
        return fb_row, fallback, changelog

    chg_by_id = {c["id"]: c for c in changelog}
    chg_text = "\n".join(
        f"- ID={c['id']} | Date={c['created_at']} | LinkedFeedback={c['feedback_id'] or 'none'} | "
        f"Title={c['title']} | Path={c['target_path']} | Description={c['description']}"
        for c in changelog[:25]
    )
    act_text = "\n".join(f"- [{a['ts']}] {a['msg']}" for a in act_rows[:20])

    prompt = (
        "You are verifying whether a reviewer's requested change has actually been shipped according to the Site Change Log, "
        "so we NEVER send inaccurate or hallucinated information in a follow-up email.\n\n"
        f"REVIEWER REQUEST (ID={fb_row['id']}, submitted {fb_row['created_at']}):\n"
        f"Reviewer: {fb_row['reviewer_name']}\n"
        f"Viewing context: {fb_row.get('view_context') or 'n/a'}\n"
        f"Open volume: {fb_row.get('book_title') or 'none'}\n"
        f"Requested change: {fb_row['message']}\n\n"
        f"SITE CHANGE LOG (newest first):\n{chg_text}\n\n"
        f"RECENT CATALOG ACTIVITY LOGS:\n{act_text}\n\n"
        "Strict rules:\n"
        "1. Compare the Requested Change directly against the Site Change Log (and catalog activity logs if it was a specific book fix).\n"
        "2. Set match_status='verified' ONLY if a specific recorded Site Change Log entry (or catalog activity) genuinely implements what was asked.\n"
        "3. Set match_status='partial' if only part of the request is present in the log, and state strictly what actually shipped.\n"
        "4. Set match_status='unmatched' if NO logged change addresses the request yet — do NOT invent unlogged changes.\n"
        "5. If matched, set matched_change_id to the exact ID from SITE CHANGE LOG (or '' if unmatched).\n\n"
        "Return ONLY valid JSON with exact keys:\n"
        '{"match_status":"verified|partial|unmatched","confidence":0,"matched_change_id":"chg_... or empty",'
        '"comparison_notes":"1-2 factual sentences comparing Requested Change vs Site Log entry",'
        '"email_subject":"Friendly concise subject line",'
        '"email_description":"Accurate 2-4 sentence explanation grounded ONLY in the matched site log change (or empty string if unmatched)"}'
    )
    payload = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"},
    }
    for model in ("models/gemini-3-flash-preview", "models/gemini-3.1-flash-lite"):
        ep = f"https://generativelanguage.googleapis.com/v1beta/{model}:generateContent?key={api_key}"
        try:
            _, _, resp = http_json("POST", ep, headers={"Content-Type": "application/json"}, body=payload, timeout=10)
            txt = resp["candidates"][0]["content"]["parts"][0]["text"].strip()
            txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", txt, flags=re.S).strip()
            parsed = json.loads(txt)
            if isinstance(parsed, dict):
                ms = str(parsed.get("match_status") or "").strip().lower()
                if ms not in ("verified", "partial", "unmatched"):
                    ms = fallback["match_status"]
                cid = str(parsed.get("matched_change_id") or "").strip()
                matched_obj = chg_by_id.get(cid)
                if not matched_obj and ms != "unmatched" and fallback.get("matched_change_id"):
                    matched_obj = chg_by_id.get(fallback["matched_change_id"])
                    cid = matched_obj["id"] if matched_obj else ""
                conf = int(parsed.get("confidence", fallback["confidence"]) or 0)
                conf = max(0, min(100, conf))
                link = build_change_link(
                    matched_obj["target_path"] if matched_obj else "/?changelog=1",
                    cid if matched_obj else "",
                )
                return (
                    fb_row,
                    {
                        "match_status": ms,
                        "confidence": conf,
                        "matched_change_id": cid if matched_obj else "",
                        "matched_change_title": matched_obj["title"] if matched_obj else "",
                        "comparison_notes": str(parsed.get("comparison_notes") or fallback["comparison_notes"]).strip(),
                        "change_url": link,
                        "email_subject": str(parsed.get("email_subject") or fallback["email_subject"]).strip()[:180],
                        "email_description": str(parsed.get("email_description") or (fallback["email_description"] if ms != "unmatched" else "")).strip(),
                    },
                    changelog,
                )
        except Exception:
            continue
    return fb_row, fallback, changelog


def _build_discord_feedback_payload(
    fb_item: dict[str, Any],
    *,
    include_button: bool = True,
    notified_change_title: str = "",
) -> dict[str, Any]:
    sentiment_meta = {
        "praise": (0x10B981, "Looks Great"),
        "suggestion": (0xD97706, "Suggestion"),
        "issue": (0xE11D48, "Issue"),
    }
    category_meta = {
        "general": "General Feedback",
        "design_ui": "Visual Styles & Theme",
        "groupings": "Groupings & Pairings",
        "catalog_data": "Book Metadata / Photos",
        "feature_idea": "Exports & Features",
    }
    color, sent_label = sentiment_meta.get(str(fb_item.get("sentiment") or "suggestion"), (0xD97706, "Suggestion"))
    if fb_item.get("notified_at"):
        color = 0x10B981
    cat_label = category_meta.get(str(fb_item.get("category") or "general"), "General Feedback")
    reviewer = str(fb_item.get("reviewer_name") or "Guest Reviewer").strip() or "Guest Reviewer"
    contact_email = str(fb_item.get("contact_email") or "").strip()
    view_ctx = str(fb_item.get("view_context") or "default").strip() or "default"
    headline = str(fb_item.get("headline") or "").strip()
    embed_title = headline if headline else f"Feedback from {reviewer}"
    if fb_item.get("notified_at"):
        embed_title = f"[Update Emailed] {embed_title}"
    app_url = os.environ.get("PUBLIC_APP_URL", "").strip()

    fields: list[dict[str, Any]] = [
        {"name": "Reviewer", "value": reviewer[:100], "inline": True},
        {"name": "Auto-Tag", "value": f"{sent_label} • {cat_label}", "inline": True},
    ]
    if contact_email:
        fields.append({"name": "Contact Email", "value": contact_email[:120], "inline": False})
    fields.append({"name": "Viewing", "value": view_ctx[:120], "inline": False})
    if fb_item.get("book_title"):
        fields.append({"name": "Open Volume", "value": str(fb_item["book_title"])[:256], "inline": False})
    if fb_item.get("notified_at"):
        note_txt = f"Emailed {contact_email} at {str(fb_item['notified_at'])[:19]} UTC"
        if notified_change_title:
            note_txt += f"\nMatched Site Log: {notified_change_title[:140]}"
        fields.append({"name": "Update Notification", "value": note_txt, "inline": False})

    embed: dict[str, Any] = {
        "title": embed_title[:256],
        "description": str(fb_item.get("message") or "")[:3500],
        "color": color,
        "fields": fields,
        "footer": {"text": f"{COLLECTION_NAME} • {fb_item.get('id', '')}"},
        "timestamp": fb_item.get("created_at") or now_iso(),
    }
    if app_url:
        embed["url"] = app_url

    payload: dict[str, Any] = {
        "content": f"**New `{COLLECTION_NAME}` Feedback** from **{reviewer}**",
        "embeds": [embed],
    }

    if include_button and contact_email and fb_item.get("id"):
        sig = sign_feedback_notify_token(str(fb_item["id"]))
        notify_base = (app_url or f"http://127.0.0.1:{PORT}").rstrip("/")
        notify_url = f"{notify_base}/api/feedback/{fb_item['id']}/notify?sig={sig}"
        btn_label = (
            f"Update Emailed to {reviewer[:24]} (Receipt)"
            if fb_item.get("notified_at")
            else f"Verify Site Log & Email {reviewer[:28]}"
        )
        payload["components"] = [
            {
                "type": 1,
                "components": [
                    {
                        "type": 2,
                        "style": 5,
                        "label": btn_label[:80],
                        "url": notify_url,
                    }
                ],
            }
        ]
    return payload


def _discord_http_request(method: str, url: str, headers: dict[str, str], payload: dict[str, Any]) -> tuple[int, dict[str, Any]]:
    body_bytes = json.dumps(payload).encode("utf-8")
    for attempt in range(2):
        req = urllib.request.Request(url, data=body_bytes, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                raw = resp.read().decode("utf-8", errors="replace")
                parsed = json.loads(raw) if raw.strip() else {}
                return resp.status, parsed if isinstance(parsed, dict) else {}
        except urllib.error.HTTPError as exc:
            raw = exc.read().decode("utf-8", errors="replace")
            if exc.code == 429 and attempt == 0:
                retry_after = 2.0
                try:
                    retry_after = min(max(float(json.loads(raw).get("retry_after", 2.0)), 0.5), 10.0)
                except Exception:
                    pass
                time.sleep(retry_after)
                continue
            return exc.code, {"error": raw[:300]}
    return 0, {"error": "request_failed"}


def send_feedback_to_discord(fb_item: dict[str, Any]) -> bool:
    """
    Relays reviewer feedback to Discord. When contact_email is present,
    attaches a native Discord ActionRow button pointing to the signed Site Log comparison & email page.
    Tries Webhook (?wait=true&with_components=true) first, automatically falling back to DISCORD_BOT_TOKEN
    if the webhook rejects components, and saves discord_message_id so the message can be live-updated after emailing.
    """
    webhook_url = os.environ.get("DISCORD_WEBHOOK_URL", "").strip()
    bot_token = os.environ.get("DISCORD_BOT_TOKEN", "").strip()
    channel_id = os.environ.get("DISCORD_CHANNEL_ID", "").strip()
    if not (webhook_url or (bot_token and channel_id)):
        return False

    has_email = bool(str(fb_item.get("contact_email") or "").strip())
    payload = _build_discord_feedback_payload(fb_item, include_button=has_email)

    msg_id = ""
    sent_via = ""

    # Path 1: Discord Bot channel message (guaranteed components/button support + PATCH support when email is present)
    # Path 2: Webhook with ?wait=true&with_components=true (preserves custom username)
    if has_email and bot_token and channel_id:
        bot_headers = {
            "User-Agent": "DiscordBot (PhotoBookCatalog, 1.2)",
            "Content-Type": "application/json",
            "Authorization": f"Bot {bot_token}",
        }
        st, resp = _discord_http_request(
            "POST", f"https://discord.com/api/v10/channels/{channel_id}/messages", bot_headers, payload
        )
        if st in (200, 201, 204):
            msg_id = str(resp.get("id") or "")
            sent_via = "bot"
        else:
            add_log(f"Discord bot post HTTP {st} ({resp.get('error', '')}), falling back to webhook", "warn")

    if not sent_via and webhook_url:
        wh_payload = dict(payload)
        wh_payload["username"] = f"{COLLECTION_NAME} Feedback"
        sep = "&" if "?" in webhook_url else "?"
        wh_url = f"{webhook_url}{sep}wait=true" + ("&with_components=true" if has_email else "")
        wh_headers = {
            "User-Agent": "DiscordBot (PhotoBookCatalog, 1.2)",
            "Content-Type": "application/json",
        }
        st, resp = _discord_http_request("POST", wh_url, wh_headers, wh_payload)
        if st not in (200, 201, 204) and has_email:
            # Non-app webhook may reject components; fall back cleanly without components
            wh_no_btn = _build_discord_feedback_payload(fb_item, include_button=False)
            wh_no_btn["username"] = f"{COLLECTION_NAME} Feedback"
            st, resp = _discord_http_request("POST", f"{webhook_url}{sep}wait=true", wh_headers, wh_no_btn)
        if st in (200, 201, 204):
            msg_id = str(resp.get("id") or "")
            sent_via = "webhook"

    if not sent_via and bot_token and channel_id:
        bot_headers = {
            "User-Agent": "DiscordBot (PhotoBookCatalog, 1.2)",
            "Content-Type": "application/json",
            "Authorization": f"Bot {bot_token}",
        }
        st, resp = _discord_http_request(
            "POST", f"https://discord.com/api/v10/channels/{channel_id}/messages", bot_headers, payload
        )
        if st in (200, 201, 204):
            msg_id = str(resp.get("id") or "")
            sent_via = "bot"

    if sent_via:
        if msg_id and fb_item.get("id"):
            try:
                with DB_LOCK:
                    conn = get_db()
                    try:
                        conn.execute(
                            "UPDATE reviewer_feedback SET discord_message_id = ?, discord_via = ? WHERE id = ?",
                            (msg_id, sent_via, fb_item["id"]),
                        )
                        conn.commit()
                    finally:
                        conn.close()
            except Exception:
                pass
        add_log(f"Relayed reviewer feedback {fb_item.get('id', '')} to Discord via {sent_via}", "info")
        return True
    return False


def update_discord_feedback_after_notify(fb_row: dict[str, Any], change_title: str = "") -> bool:
    """Live-updates the original Discord feedback message to mark it Emailed."""
    msg_id = str(fb_row.get("discord_message_id") or "").strip()
    via = str(fb_row.get("discord_via") or "").strip()
    if not msg_id:
        return False
    payload = _build_discord_feedback_payload(fb_row, include_button=True, notified_change_title=change_title)
    if via == "bot":
        bot_token = os.environ.get("DISCORD_BOT_TOKEN", "").strip()
        channel_id = os.environ.get("DISCORD_CHANNEL_ID", "").strip()
        if not (bot_token and channel_id):
            return False
        headers = {
            "User-Agent": "DiscordBot (PhotoBookCatalog, 1.2)",
            "Content-Type": "application/json",
            "Authorization": f"Bot {bot_token}",
        }
        st, _ = _discord_http_request(
            "PATCH", f"https://discord.com/api/v10/channels/{channel_id}/messages/{msg_id}", headers, payload
        )
        return st in (200, 201, 204)
    if via == "webhook":
        webhook_url = os.environ.get("DISCORD_WEBHOOK_URL", "").strip()
        if not webhook_url:
            return False
        base_wh = webhook_url.split("?")[0].rstrip("/")
        headers = {
            "User-Agent": "DiscordBot (PhotoBookCatalog, 1.2)",
            "Content-Type": "application/json",
        }
        st, _ = _discord_http_request("PATCH", f"{base_wh}/messages/{msg_id}?with_components=true", headers, payload)
        return st in (200, 201, 204)
    return False


def render_feedback_notify_page(
    fb_row: dict[str, Any],
    comparison: dict[str, Any],
    changelog: list[dict[str, Any]],
    sig: str,
    banner_msg: str = "",
    banner_kind: str = "ok",
) -> bytes:
    """Renders the HMAC-authenticated Requested Change vs Site Log Comparison & 1-Click Email Dispatch Page."""
    status = comparison.get("match_status", "unmatched")
    conf = comparison.get("confidence", 0)
    status_badge = {
        "verified": ("#0f7a53", "#e6f5ee", f"VERIFIED SITE LOG MATCH ({conf}%)"),
        "partial": ("#9a6700", "#fef3d6", f"PARTIAL SITE LOG MATCH ({conf}%) — REVIEW DRAFT"),
        "unmatched": ("#be123c", "#fde8ee", "NO MATCHING SITE LOG ENTRY YET — RECORD CHANGE FIRST"),
    }.get(status, ("#9a6700", "#fef3d6", status.upper()))

    fb_id = html_mod.escape(fb_row["id"])
    sig_esc = html_mod.escape(sig)
    reviewer_esc = html_mod.escape(fb_row.get("reviewer_name") or "Guest Reviewer")
    email_esc = html_mod.escape(fb_row.get("contact_email") or "")
    req_esc = html_mod.escape(fb_row.get("message") or "")
    notified_at = str(fb_row.get("notified_at") or "")
    smtp_ok = is_smtp_configured()

    chg_options = ['<option value="">— Select a Site Change Log entry to populate email —</option>']
    chg_json_map: dict[str, dict[str, str]] = {}
    for c in changelog:
        sel = "selected" if c["id"] == comparison.get("matched_change_id") else ""
        chg_options.append(
            f'<option value="{html_mod.escape(c["id"])}" {sel}>[{html_mod.escape(c["version_tag"] or c["created_at"][:10])}] {html_mod.escape(c["title"])}</option>'
        )
        chg_json_map[c["id"]] = {
            "title": c["title"],
            "description": f"{c['title']} — {c['description']}",
            "url": build_change_link(c.get("target_path", "/"), c["id"]),
            "subject": f"Update on your {COLLECTION_NAME} feedback: {c['title']}",
        }

    banner_html = ""
    if banner_msg:
        bg = "#e6f5ee" if banner_kind == "ok" else "#fde8ee"
        fg = "#0f7a53" if banner_kind == "ok" else "#be123c"
        banner_html = f'<div style="padding:12px 15px;border-radius:9px;background:{bg};border:1px solid {fg};color:{fg};font-weight:700;margin-bottom:16px;">{html_mod.escape(banner_msg)}</div>'

    already_sent_html = ""
    if notified_at:
        already_sent_html = (
            f'<div style="padding:11px 14px;border-radius:9px;background:#e6f5ee;border:1px solid #0f7a53;color:#0f5132;margin-bottom:14px;font-size:13px;">'
            f'<strong>Already Notified:</strong> Email sent to <code>{email_esc}</code> on <code>{html_mod.escape(notified_at[:19])} UTC</code>.'
            f'</div>'
        )

    smtp_warn_html = ""
    if not smtp_ok:
        smtp_warn_html = '<div style="padding:11px 14px;border-radius:9px;background:#fde8ee;border:1px solid #be123c;color:#be123c;margin-bottom:14px;font-size:13px;"><strong>SMTP Not Configured:</strong> Set <code>SMTP_HOST</code>, <code>SMTP_USER</code>, <code>SMTP_PASS</code>, and <code>SMTP_FROM</code> in <code>.env</code> to send emails.</div>'

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta name="robots" content="noindex, nofollow, noarchive">
  <title>Verify Site Log &amp; Email Reviewer // {html_mod.escape(COLLECTION_NAME)}</title>
  <style>
    * {{ box-sizing: border-box; }}
    body {{ margin:0; padding:24px 16px 64px; background:#f4efe4; color:#152820; font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif; line-height:1.5; }}
    .wrap {{ max-width:920px; margin:0 auto; }}
    .card {{ background:#fcf9f2; border:1px solid rgba(24,78,56,0.22); border-radius:12px; padding:20px; margin-bottom:16px; box-shadow:0 10px 26px rgba(20,40,32,0.08); }}
    .hdr {{ display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px; margin-bottom:14px; }}
    .badge {{ display:inline-block; padding:5px 11px; border-radius:999px; font-family:monospace; font-size:12px; font-weight:700; color:{status_badge[0]}; background:{status_badge[1]}; border:1px solid {status_badge[0]}; }}
    .grid2 {{ display:grid; grid-template-columns:repeat(auto-fit, minmax(300px, 1fr)); gap:14px; margin-bottom:16px; }}
    .box {{ background:#ffffff; border:1px solid rgba(24,78,56,0.18); border-radius:9px; padding:14px; }}
    .lbl {{ display:block; font-family:monospace; font-size:11px; text-transform:uppercase; letter-spacing:0.06em; color:#5a7467; margin-bottom:5px; font-weight:700; }}
    input, textarea, select {{ width:100%; padding:9px 11px; border-radius:7px; border:1px solid rgba(24,78,56,0.28); background:#ffffff; color:#152820; font-size:14px; font-family:inherit; margin-bottom:10px; }}
    textarea {{ min-height:110px; resize:vertical; }}
    .btn {{ cursor:pointer; display:inline-flex; align-items:center; gap:7px; padding:10px 18px; border-radius:8px; border:1px solid #0f7a53; background:#0f7a53; color:#ffffff; font-family:monospace; font-weight:700; font-size:13px; text-decoration:none; }}
    .btn:hover:not(:disabled) {{ filter:brightness(1.07); }}
    .btn:disabled {{ opacity:0.5; cursor:not-allowed; }}
    .btn-sec {{ background:#f6f1e6; color:#152820; border-color:rgba(24,78,56,0.3); }}
    pre {{ white-space:pre-wrap; font-family:inherit; margin:0; font-size:14px; }}
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hdr">
      <div>
        <div style="font-family:monospace;font-size:11px;color:#5a7467;letter-spacing:0.06em;">{html_mod.escape(COLLECTION_NAME.upper())} // FEEDBACK &harr; SITE LOG VERIFICATION</div>
        <h1 style="margin:3px 0 0;font-family:Georgia,serif;font-size:26px;">Verify Change &amp; Email Reviewer</h1>
      </div>
      <span class="badge">{html_mod.escape(status_badge[2])}</span>
    </div>

    {banner_html}
    {already_sent_html}
    {smtp_warn_html}

    <div class="grid2">
      <div class="box">
        <span class="lbl">1. Reviewer's Requested Change</span>
        <div style="font-size:13px;color:#4a6357;margin-bottom:8px;">
          <strong>{reviewer_esc}</strong> &bull; <code>{email_esc or 'No email provided'}</code><br>
          Submitted {html_mod.escape(str(fb_row.get('created_at', ''))[:19])} UTC &bull; View: {html_mod.escape(str(fb_row.get('view_context') or 'default'))}
        </div>
        <pre style="background:#f6f1e6;padding:10px 12px;border-radius:7px;border-left:3px solid #9a6700;">{req_esc}</pre>
      </div>
      <div class="box">
        <span class="lbl">2. Site Log Comparison Audit</span>
        <div style="font-size:14px;margin-bottom:8px;"><strong>{html_mod.escape(comparison.get('matched_change_title') or 'No Matched Site Log Entry Yet')}</strong></div>
        <div style="font-size:13px;color:#354f43;background:#f6f1e6;padding:10px 12px;border-radius:7px;border-left:3px solid {status_badge[0]};">
          {html_mod.escape(comparison.get('comparison_notes') or '')}
        </div>
      </div>
    </div>

    <div class="card">
      <span class="lbl">3. Review &amp; Send Verified Update Email</span>
      <form method="POST" action="/api/feedback/{fb_id}/notify?sig={sig_esc}">
        <input type="hidden" name="action" value="send_email">
        <label class="lbl" for="chgSelect">Match Against Specific Site Change Log Entry</label>
        <select id="chgSelect" name="change_id" onchange="applyChangelogSelection(this.value)">
          {''.join(chg_options)}
        </select>
        <label class="lbl" for="emSubj">Email Subject</label>
        <input id="emSubj" name="subject" required value="{html_mod.escape(comparison.get('email_subject') or '')}">
        <label class="lbl" for="emLink">Direct Link to Shipped Change</label>
        <input id="emLink" name="change_url" required value="{html_mod.escape(comparison.get('change_url') or build_change_link('/'))}">
        <label class="lbl" for="emDesc">Verified Description of Change Made (sent to {email_esc})</label>
        <textarea id="emDesc" name="description" required placeholder="Describe the verified change made on the site...">{html_mod.escape(comparison.get('email_description') or '')}</textarea>
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
          <a class="btn btn-sec" href="{html_mod.escape(build_change_link('/'))}">&larr; Open Library</a>
          <button class="btn" type="submit" {'' if (email_esc and smtp_ok) else 'disabled'}>&#9993; {'RE-SEND UPDATE EMAIL' if notified_at else 'CONFIRM &amp; EMAIL REVIEWER NOW'}</button>
        </div>
      </form>
    </div>

    <details class="card" {'open' if status == 'unmatched' else ''}>
      <summary style="cursor:pointer;font-family:monospace;font-size:12px;font-weight:700;color:#0f7a53;">+ RECORD A NEW SITE LOG CHANGE &amp; RE-COMPARE</summary>
      <form method="POST" action="/api/feedback/{fb_id}/notify?sig={sig_esc}" style="margin-top:12px;">
        <input type="hidden" name="action" value="add_changelog">
        <label class="lbl">Change Title</label>
        <input name="title" required placeholder="e.g. Added Page Count Sort to Archival Ledger">
        <label class="lbl">What Changed on the Site</label>
        <textarea name="description" required placeholder="Clear description of the shipped update so the verification match and reviewer email stay 100% accurate..."></textarea>
        <label class="lbl">Target Page Path / View (optional)</label>
        <input name="target_path" value="/?view=gallery" placeholder="/?view=ledger">
        <button class="btn btn-sec" type="submit">SAVE TO SITE LOG &amp; RE-VERIFY MATCH</button>
      </form>
    </details>
  </div>
  <script>
    const CHG_MAP = {json.dumps(chg_json_map)};
    function applyChangelogSelection(cid) {{
      const entry = CHG_MAP[cid];
      if (!entry) return;
      document.getElementById('emSubj').value = entry.subject;
      document.getElementById('emLink').value = entry.url;
      document.getElementById('emDesc').value = entry.description;
    }}
  </script>
</body>
</html>"""
    return html_doc.encode("utf-8")


def dispatch_feedback_to_discord_async(fb_item: dict[str, Any]) -> None:
    def _worker() -> None:
        try:
            enriched = dict(fb_item)
            triage = auto_triage_feedback(str(enriched.get("message") or ""))
            enriched["sentiment"] = triage["sentiment"]
            enriched["category"] = triage["category"]
            enriched["headline"] = triage["headline"]
            with DB_LOCK:
                conn = get_db()
                try:
                    conn.execute(
                        "UPDATE reviewer_feedback SET category = ?, sentiment = ? WHERE id = ?",
                        (enriched["category"], enriched["sentiment"], enriched["id"]),
                    )
                    conn.commit()
                finally:
                    conn.close()
            if is_discord_configured():
                send_feedback_to_discord(enriched)
        except Exception as exc:
            add_log(f"Discord async triage/relay error: {exc}", "warn")

    threading.Thread(target=_worker, name="discord-feedback-relay", daemon=True).start()


# ---------------------------------------------------------------------------
# Pure-Python ISO/IEC 18004 QR Code SVG Generator & Mobile Quick-Snap Sessions
# ---------------------------------------------------------------------------

QR_M_TABLE: dict[int, tuple[int, int, int, int, int, int, list[int]]] = {
    1:  (26,  10, 1, 16, 0, 0,  []),
    2:  (44,  16, 1, 28, 0, 0,  [6, 18]),
    3:  (70,  26, 1, 44, 0, 0,  [6, 22]),
    4:  (100, 18, 2, 32, 0, 0,  [6, 26]),
    5:  (134, 24, 2, 43, 0, 0,  [6, 30]),
    6:  (172, 16, 4, 27, 0, 0,  [6, 34]),
    7:  (196, 18, 4, 31, 0, 0,  [6, 22, 38]),
    8:  (242, 22, 2, 38, 2, 39, [6, 24, 42]),
    9:  (292, 22, 3, 36, 2, 37, [6, 26, 46]),
    10: (346, 26, 4, 43, 1, 44, [6, 28, 50]),
}

_QR_GF_EXP = [0] * 512
_QR_GF_LOG = [0] * 256
_qr_x = 1
for _qr_i in range(255):
    _QR_GF_EXP[_qr_i] = _qr_x
    _QR_GF_LOG[_qr_x] = _qr_i
    _qr_x <<= 1
    if _qr_x & 0x100:
        _qr_x ^= 0x11D
for _qr_i in range(255, 512):
    _QR_GF_EXP[_qr_i] = _QR_GF_EXP[_qr_i - 255]


def _qr_gf_mul(a: int, b: int) -> int:
    return 0 if (a == 0 or b == 0) else _QR_GF_EXP[_QR_GF_LOG[a] + _QR_GF_LOG[b]]


def _qr_rs_encode(data: list[int], nsym: int) -> list[int]:
    g = [1]
    for i in range(nsym):
        root = _QR_GF_EXP[i]
        ng = [0] * (len(g) + 1)
        for j, c in enumerate(g):
            ng[j] ^= c
            ng[j + 1] ^= _qr_gf_mul(c, root)
        g = ng
    res = list(data) + [0] * nsym
    for i in range(len(data)):
        coef = res[i]
        if coef != 0:
            for j in range(1, len(g)):
                res[i + j] ^= _qr_gf_mul(g[j], coef)
    return res[len(data):]


def qr_matrix(text: str) -> list[list[int]]:
    """Encodes UTF-8 text into a standard ISO/IEC 18004 QR Code matrix (Byte mode, ECC Level M)."""
    raw = (text or "").encode("utf-8")
    n = len(raw)
    ver = 0
    for v, info in QR_M_TABLE.items():
        cap = info[2] * info[3] + info[4] * info[5]
        cc_bits = 8 if v <= 9 else 16
        if n <= (cap * 8 - 4 - cc_bits) // 8:
            ver = v
            break
    if not ver:
        raise ValueError("QR payload exceeds Version 10 ECC-M capacity")

    _, ec_cw, nb1, dc1, nb2, dc2, aligns = QR_M_TABLE[ver]
    total_data_cw = nb1 * dc1 + nb2 * dc2
    cc_bits = 8 if ver <= 9 else 16

    bits: list[int] = [0, 1, 0, 0]  # Byte mode indicator
    for shift in range(cc_bits - 1, -1, -1):
        bits.append((n >> shift) & 1)
    for b in raw:
        for shift in range(7, -1, -1):
            bits.append((b >> shift) & 1)
    max_bits = total_data_cw * 8
    for _ in range(min(4, max_bits - len(bits))):
        bits.append(0)
    while len(bits) % 8 != 0:
        bits.append(0)
    codewords: list[int] = []
    for i in range(0, len(bits), 8):
        val = 0
        for bit in bits[i : i + 8]:
            val = (val << 1) | bit
        codewords.append(val)
    pads = (0xEC, 0x11)
    pi = 0
    while len(codewords) < total_data_cw:
        codewords.append(pads[pi % 2])
        pi += 1

    blocks_d: list[list[int]] = []
    blocks_e: list[list[int]] = []
    pos = 0
    for _ in range(nb1):
        blk = codewords[pos : pos + dc1]
        pos += dc1
        blocks_d.append(blk)
        blocks_e.append(_qr_rs_encode(blk, ec_cw))
    for _ in range(nb2):
        blk = codewords[pos : pos + dc2]
        pos += dc2
        blocks_d.append(blk)
        blocks_e.append(_qr_rs_encode(blk, ec_cw))

    final_cw: list[int] = []
    for col in range(max(dc1, dc2)):
        for blk in blocks_d:
            if col < len(blk):
                final_cw.append(blk[col])
    for col in range(ec_cw):
        for blk in blocks_e:
            final_cw.append(blk[col])

    stream_bits: list[int] = []
    for cw in final_cw:
        for shift in range(7, -1, -1):
            stream_bits.append((cw >> shift) & 1)
    rem_bits = {2: 7, 3: 7, 4: 7, 5: 7, 6: 7}.get(ver, 0)
    stream_bits.extend([0] * rem_bits)

    size = 17 + 4 * ver
    mat = [[0] * size for _ in range(size)]
    is_fn = [[False] * size for _ in range(size)]

    def set_fn(r: int, c: int, val: int) -> None:
        if 0 <= r < size and 0 <= c < size:
            mat[r][c] = val
            is_fn[r][c] = True

    def place_finder(tr: int, tc: int) -> None:
        for dr in range(-1, 8):
            for dc in range(-1, 8):
                if 0 <= dr <= 6 and 0 <= dc <= 6:
                    v = 1 if (dr in (0, 6) or dc in (0, 6) or (2 <= dr <= 4 and 2 <= dc <= 4)) else 0
                else:
                    v = 0
                set_fn(tr + dr, tc + dc, v)

    place_finder(0, 0)
    place_finder(0, size - 7)
    place_finder(size - 7, 0)

    for i in range(8, size - 8):
        set_fn(6, i, 1 if i % 2 == 0 else 0)
        set_fn(i, 6, 1 if i % 2 == 0 else 0)

    for ar in aligns:
        for ac in aligns:
            if (ar < 9 and ac < 9) or (ar < 9 and ac > size - 10) or (ar > size - 10 and ac < 9):
                continue
            for dr in range(-2, 3):
                for dc in range(-2, 3):
                    set_fn(ar + dr, ac + dc, 1 if (max(abs(dr), abs(dc)) in (0, 2)) else 0)

    for i in range(9):
        if i != 6:
            if not is_fn[8][i]:
                set_fn(8, i, 0)
            if not is_fn[i][8]:
                set_fn(i, 8, 0)
    for i in range(8):
        set_fn(8, size - 1 - i, 0)
        set_fn(size - 1 - i, 8, 0)
    set_fn(size - 8, 8, 1)  # Dark module

    if ver >= 7:
        vinfo = ver << 12
        rem = vinfo
        for i in range(17, 11, -1):
            if rem & (1 << i):
                rem ^= 0x1F25 << (i - 12)
        vbits = vinfo | rem
        for i in range(18):
            b = (vbits >> i) & 1
            r, c = size - 11 + (i % 3), i // 3
            set_fn(r, c, b)
            set_fn(c, r, b)

    bi = 0
    up = True
    col = size - 1
    while col > 0:
        if col == 6:
            col -= 1
        rows = range(size - 1, -1, -1) if up else range(size)
        for r in rows:
            for dc in (0, -1):
                cc = col + dc
                if not is_fn[r][cc]:
                    mat[r][cc] = stream_bits[bi] if bi < len(stream_bits) else 0
                    bi += 1
        up = not up
        col -= 2

    def write_format(m: list[list[int]], mask_id: int) -> None:
        # ECC Level M = 00; BCH(15,5) poly 0x537 XOR 0x5412, written MSB-first
        data5 = (0b00 << 3) | mask_id
        rem = data5 << 10
        for i in range(14, 9, -1):
            if rem & (1 << i):
                rem ^= 0x537 << (i - 10)
        fmt = ((data5 << 10) | rem) ^ 0x5412
        coords_tl = [
            (8, 0), (8, 1), (8, 2), (8, 3), (8, 4), (8, 5), (8, 7), (8, 8),
            (7, 8), (5, 8), (4, 8), (3, 8), (2, 8), (1, 8), (0, 8),
        ]
        for idx, (r, c) in enumerate(coords_tl):
            m[r][c] = (fmt >> (14 - idx)) & 1
        for k in range(7):
            m[size - 1 - k][8] = (fmt >> (14 - k)) & 1
        for k in range(8):
            m[8][size - 8 + k] = (fmt >> (7 - k)) & 1

    mask_fns = [
        lambda r, c: (r + c) % 2 == 0,
        lambda r, c: r % 2 == 0,
        lambda r, c: c % 3 == 0,
        lambda r, c: (r + c) % 3 == 0,
    ]
    best_m: list[list[int]] = mat
    best_pen = 10**9
    for mid, fn in enumerate(mask_fns):
        cand = [row[:] for row in mat]
        for r in range(size):
            for c in range(size):
                if not is_fn[r][c] and fn(r, c):
                    cand[r][c] ^= 1
        write_format(cand, mid)
        pen = 0
        for r in range(size):
            run = 1
            for c in range(1, size):
                if cand[r][c] == cand[r][c - 1]:
                    run += 1
                    if run == 5:
                        pen += 3
                    elif run > 5:
                        pen += 1
                else:
                    run = 1
        if pen < best_pen:
            best_pen = pen
            best_m = cand
    return best_m


def build_qr_svg(
    text: str,
    module_px: int = 7,
    quiet_modules: int = 4,
    dark: str = "#0b2e1f",
    light: str = "#ffffff",
) -> str:
    """Renders a crisp single-path inline SVG QR code with standard 4-module quiet zone."""
    mat = qr_matrix(text)
    sz = len(mat)
    dim = (sz + 2 * quiet_modules) * module_px
    cmds: list[str] = []
    for r in range(sz):
        c = 0
        y = (r + quiet_modules) * module_px
        while c < sz:
            if mat[r][c]:
                start = c
                while c < sz and mat[r][c]:
                    c += 1
                x = (start + quiet_modules) * module_px
                w = (c - start) * module_px
                cmds.append(f"M{x} {y}h{w}v{module_px}h-{w}z")
            else:
                c += 1
    path_d = "".join(cmds)
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {dim} {dim}" '
        f'width="{dim}" height="{dim}" role="img" aria-label="Quick-Snap QR Code" shape-rendering="crispEdges">'
        f'<rect width="{dim}" height="{dim}" fill="{light}"/>'
        f'<path d="{path_d}" fill="{dark}"/>'
        f"</svg>"
    )


SNAP_LOCK = threading.Lock()
SNAP_SESSIONS: dict[str, dict[str, Any]] = {}
SNAP_SID_RE = re.compile(r"^sn_[0-9a-f]{6,20}$")
CLIENT_JOB_ID_RE = re.compile(r"^cjob_[0-9a-zA-Z_-]{6,64}$")
_INFLIGHT_JOB_LOCK = threading.Lock()
_INFLIGHT_JOBS: dict[str, threading.Event] = {}


def _acquire_inflight_client_job(client_job_id: str) -> tuple[bool, threading.Event | None]:
    """
    Coordinate concurrent requests carrying the same valid client_job_id.
    Returns (is_owner, event). Non-owners should wait on event then replay the persisted receipt.
    """
    clean = (client_job_id or "").strip()
    if not CLIENT_JOB_ID_RE.match(clean):
        return True, None
    with _INFLIGHT_JOB_LOCK:
        existing = _INFLIGHT_JOBS.get(clean)
        if existing is not None:
            return False, existing
        ev = threading.Event()
        _INFLIGHT_JOBS[clean] = ev
        return True, ev


def _release_inflight_client_job(client_job_id: str, ev: threading.Event | None) -> None:
    clean = (client_job_id or "").strip()
    if not clean or ev is None:
        return
    with _INFLIGHT_JOB_LOCK:
        if _INFLIGHT_JOBS.get(clean) is ev:
            _INFLIGHT_JOBS.pop(clean, None)
    ev.set()


def get_snap_upload_receipt(client_job_id: str) -> dict[str, Any] | None:
    clean = (client_job_id or "").strip()
    if not CLIENT_JOB_ID_RE.match(clean):
        return None
    conn = get_db(read_only=True)
    try:
        row = conn.execute(
            "SELECT response_json, created_at FROM snap_upload_receipts WHERE client_job_id = ?",
            (clean,),
        ).fetchone()
        if not row:
            return None
        parsed = json.loads(row["response_json"])
        if isinstance(parsed, dict):
            parsed["idempotent_replay"] = True
            parsed["client_job_id"] = clean
            return parsed
        return None
    except Exception:
        return None
    finally:
        conn.close()


def save_snap_upload_receipt(
    client_job_id: str,
    response_payload: dict[str, Any],
    *,
    snap_session_id: str = "",
    endpoint: str = "/api/books/upload",
) -> None:
    clean = (client_job_id or "").strip()
    if not CLIENT_JOB_ID_RE.match(clean):
        return
    compact_payload = {k: v for k, v in response_payload.items() if k != "bootstrap"}
    compact_payload["client_job_id"] = clean
    encoded = json.dumps(compact_payload, ensure_ascii=False)
    ts = now_iso()
    try:
        with db_write_transaction() as conn:
            conn.execute(
                """
                INSERT OR REPLACE INTO snap_upload_receipts (client_job_id, snap_session_id, endpoint, response_json, created_at)
                VALUES (?, ?, ?, ?, ?)
                """,
                (clean, (snap_session_id or "").strip()[:32], endpoint, encoded, ts),
            )
            conn.execute(
                """
                DELETE FROM snap_upload_receipts
                WHERE client_job_id NOT IN (
                    SELECT client_job_id FROM snap_upload_receipts ORDER BY created_at DESC LIMIT 500
                )
                """
            )
    except Exception:
        pass


def verify_snap_pin(provided_pin: str) -> bool:
    expected = os.environ.get("SNAP_PIN", "").strip()
    if not expected:
        return True
    return hmac.compare_digest(expected, (provided_pin or "").strip())


def resolve_public_origin(handler: BaseHTTPRequestHandler | None = None) -> str:
    env_url = os.environ.get("PUBLIC_APP_URL", "").strip().rstrip("/")
    if env_url:
        return env_url
    if handler is not None:
        host = (handler.headers.get("X-Forwarded-Host") or handler.headers.get("Host") or "").strip()
        proto = (handler.headers.get("X-Forwarded-Proto") or "http").strip().lower()
        if proto not in ("http", "https"):
            proto = "http"
        if host:
            return f"{proto}://{host}".rstrip("/")
    return f"http://127.0.0.1:{PORT}"


def _prune_snap_sessions_locked() -> None:
    cutoff = time.time() - 86400.0
    stale = [k for k, v in SNAP_SESSIONS.items() if float(v.get("_ts", 0)) < cutoff]
    for k in stale:
        SNAP_SESSIONS.pop(k, None)
    if len(SNAP_SESSIONS) > 100:
        ordered = sorted(SNAP_SESSIONS.items(), key=lambda kv: float(kv[1].get("_ts", 0)))
        for k, _ in ordered[: len(SNAP_SESSIONS) - 100]:
            SNAP_SESSIONS.pop(k, None)


def _format_snap_session_view(raw: dict[str, Any], origin: str) -> dict[str, Any]:
    sid = raw["sid"]
    group = str(raw.get("custom_group") or "").strip()
    snap_url = f"{origin.rstrip('/')}/snap?sid={sid}"
    if group:
        snap_url += f"&group={urllib.parse.quote(group)}"
    return {
        "sid": sid,
        "snap_url": snap_url,
        "qr_svg": build_qr_svg(snap_url),
        "custom_group": group,
        "created_at": raw["created_at"],
        "last_seen_at": raw["last_seen_at"],
        "phone_connected": bool(raw.get("phone_connected")),
        "phone_label": str(raw.get("phone_label") or ""),
        "uploading_count": int(raw.get("uploading_count") or 0),
        "books_created": list(raw.get("books_created") or []),
    }


def get_or_create_snap_session(
    sid: str = "",
    origin: str = "",
    custom_group: str = "",
) -> dict[str, Any]:
    clean_sid = sid.strip() if SNAP_SID_RE.match((sid or "").strip()) else ""
    clean_origin = (origin or resolve_public_origin(None)).rstrip("/")
    clean_group = (custom_group or "").strip()[:80]
    now_t = time.time()
    ts = now_iso()

    with SNAP_LOCK:
        _prune_snap_sessions_locked()
        if clean_sid and clean_sid in SNAP_SESSIONS:
            sess = SNAP_SESSIONS[clean_sid]
            sess["_ts"] = now_t
            if custom_group is not None and custom_group != "":
                sess["custom_group"] = clean_group
            elif custom_group == "" and not sess.get("phone_connected"):
                # Allow desktop clearing the optional Shelf tag
                sess["custom_group"] = ""
        else:
            new_sid = clean_sid or make_id("sn")
            sess = {
                "sid": new_sid,
                "custom_group": clean_group,
                "created_at": ts,
                "last_seen_at": "",
                "phone_connected": False,
                "phone_label": "",
                "uploading_count": 0,
                "books_created": [],
                "_ts": now_t,
            }
            SNAP_SESSIONS[new_sid] = sess
        return _format_snap_session_view(sess, clean_origin)


def update_snap_session_heartbeat(
    sid: str,
    origin: str = "",
    uploading_count: int = 0,
    custom_group: str = "",
    phone_label: str = "",
) -> dict[str, Any]:
    clean_sid = sid.strip() if SNAP_SID_RE.match((sid or "").strip()) else make_id("sn")
    clean_origin = (origin or resolve_public_origin(None)).rstrip("/")
    now_t = time.time()
    ts = now_iso()

    with SNAP_LOCK:
        _prune_snap_sessions_locked()
        sess = SNAP_SESSIONS.get(clean_sid)
        if not sess:
            sess = {
                "sid": clean_sid,
                "custom_group": (custom_group or "").strip()[:80],
                "created_at": ts,
                "last_seen_at": ts,
                "phone_connected": True,
                "phone_label": (phone_label or "Phone Scanner").strip()[:60],
                "uploading_count": max(0, int(uploading_count)),
                "books_created": [],
                "_ts": now_t,
            }
            SNAP_SESSIONS[clean_sid] = sess
        else:
            sess["phone_connected"] = True
            sess["last_seen_at"] = ts
            sess["uploading_count"] = max(0, int(uploading_count))
            if phone_label:
                sess["phone_label"] = phone_label.strip()[:60]
            if custom_group:
                sess["custom_group"] = custom_group.strip()[:80]
            sess["_ts"] = now_t
        return _format_snap_session_view(sess, clean_origin)


def record_snap_session_books(
    sid: str,
    created_books: list[dict[str, Any]],
    origin: str = "",
) -> None:
    clean_sid = (sid or "").strip()
    if not SNAP_SID_RE.match(clean_sid) or not created_books:
        return
    now_t = time.time()
    ts = now_iso()
    with SNAP_LOCK:
        _prune_snap_sessions_locked()
        sess = SNAP_SESSIONS.get(clean_sid)
        if not sess:
            sess = {
                "sid": clean_sid,
                "custom_group": "",
                "created_at": ts,
                "last_seen_at": ts,
                "phone_connected": True,
                "phone_label": "Phone Scanner",
                "uploading_count": 0,
                "books_created": [],
                "_ts": now_t,
            }
            SNAP_SESSIONS[clean_sid] = sess
        sess["phone_connected"] = True
        sess["last_seen_at"] = ts
        sess["_ts"] = now_t
        existing_ids = {b.get("book_id") for b in sess["books_created"]}
        for b in created_books:
            if b.get("book_id") and b["book_id"] not in existing_ids:
                sess["books_created"].insert(0, b)
                existing_ids.add(b["book_id"])
        sess["books_created"] = sess["books_created"][:50]


# ---------------------------------------------------------------------------
# HTTP Server & REST API
# ---------------------------------------------------------------------------

class HLibHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt: str, *args: Any) -> None:
        # Quiet standard access logs except errors
        pass

    def _send_common_headers(self) -> None:
        self.send_header("X-Robots-Tag", "noindex, nofollow, noarchive")
        self.send_header("X-Content-Type-Options", "nosniff")

    def _send_json(self, payload: Any, status: int = 200) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self._send_common_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(
        self,
        data: bytes,
        content_type: str,
        status: int = 200,
        filename: str | None = None,
        cache_control: str = "no-store",
        etag: str | None = None,
    ) -> None:
        self.send_response(status)
        self._send_common_headers()
        self.send_header("Content-Type", content_type)
        self.send_header("Cache-Control", cache_control)
        if etag:
            self.send_header("ETag", etag)
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(data)

    def _read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length > MAX_POST_BYTES:
            raise ValueError(f"Request body exceeds {MAX_POST_BYTES // (1024 * 1024)} MiB limit")
        if length <= 0:
            return {}
        raw = self.rfile.read(length).decode("utf-8", errors="replace")
        ctype = (self.headers.get("Content-Type") or "").lower()
        if "application/x-www-form-urlencoded" in ctype:
            qs = urllib.parse.parse_qs(raw, keep_blank_values=True)
            return {k: v[0] if v else "" for k, v in qs.items()}
        parsed = json.loads(raw)
        if not isinstance(parsed, dict):
            raise ValueError("JSON body must be an object")
        return parsed

    def _bootstrap_payload(self) -> dict[str, Any]:
        with DB_LOCK:
            conn = get_db()
            try:
                catalog = get_full_catalog(conn)
                pending_count = conn.execute(
                    "SELECT COUNT(*) AS c FROM seen_album_media WHERE status = 'pending'"
                ).fetchone()["c"]
                logs = [
                    dict(r)
                    for r in conn.execute(
                        "SELECT id, ts, level, msg FROM activity_logs ORDER BY id DESC LIMIT 40"
                    ).fetchall()
                ]
            finally:
                conn.close()
        cfg = get_album_config()
        snaps = SnapshotManager.list_snapshots()
        return {
            "ok": True,
            "version": VERSION,
            "collection_name": cfg.get("collection_name", COLLECTION_NAME),
            "books": catalog["books"],
            "pairings": catalog["pairings"],
            "groupings": catalog["groupings"],
            "stats": catalog["stats"],
            "taxonomy": {
                "specialties": CANONICAL_SPECIALTIES,
                "roles": CANONICAL_ROLES,
                "note_types": sorted(VALID_NOTE_TYPES),
                "photo_roles": sorted(VALID_PHOTO_ROLES),
            },
            "album_status": {
                "connected": bool(cfg.get("album_url")),
                "album_url": cfg.get("album_url", ""),
                "album_title": cfg.get("album_title", COLLECTION_NAME),
                "album_photo_count": cfg.get("album_photo_count", 0),
                "pending_count": pending_count,
                "poll_interval_sec": cfg.get("poll_interval_sec", DEFAULT_POLL_INTERVAL),
                "last_poll_at": cfg.get("last_poll_at"),
                "last_poll_status": cfg.get("last_poll_status"),
                "gemini_configured": bool(os.environ.get("GEMINI_API_KEY", "").strip()),
                "logs": logs,
            },
            "snapshots_summary": {
                "count": len(snaps),
                "latest": snaps[0] if snaps else None,
            },
            "feedback": catalog.get("feedback") or [],
            "changelog": catalog.get("changelog") or [],
            "feedback_summary": {
                "total": len(catalog.get("feedback") or []),
                "open_count": sum(1 for f in (catalog.get("feedback") or []) if f.get("status") == "open"),
                "discord_configured": is_discord_configured(),
                "smtp_configured": is_smtp_configured(),
            },
        }

    def do_HEAD(self) -> None:
        self.do_GET()

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        try:
            if path == "/api/health":
                report = run_vault_doctor(DATA_DIR, include_paths=False)
                self._send_json(report, 200 if report["ok"] else 503)
                return

            if path == "/api/bootstrap":
                self._send_json(self._bootstrap_payload())
                return

            if path == "/api/books/duplicates":
                raw_q = (qs.get("q", [""])[0] or "").strip()
                raw_isbn = (qs.get("isbn", [""])[0] or "").strip()
                raw_i13 = (qs.get("isbn_13", [""])[0] or "").strip()
                raw_i10 = (qs.get("isbn_10", [""])[0] or "").strip()
                raw_title = (qs.get("title", [""])[0] or "").strip()
                raw_author = (qs.get("author", [""])[0] or "").strip()
                exclude_id = (qs.get("exclude_id", [""])[0] or "").strip()
                thresh_s = (qs.get("threshold", [""])[0] or "").strip()

                if raw_q or raw_isbn or raw_i13 or raw_i10 or raw_title:
                    threshold = _safe_dup_threshold(thresh_s, 0.72) if thresh_s else 0.72
                    if raw_q:
                        qi13, qi10 = clean_and_convert_isbns(raw_q, raw_q)
                        if qi13 or qi10:
                            raw_i13 = raw_i13 or qi13
                            raw_i10 = raw_i10 or qi10
                        elif not raw_title:
                            raw_title = raw_q
                    if raw_isbn:
                        ri13, ri10 = clean_and_convert_isbns(raw_isbn, raw_isbn)
                        raw_i13 = raw_i13 or ri13 or raw_isbn
                        raw_i10 = raw_i10 or ri10
                    authors_list = [a.strip() for a in raw_author.split(",") if a.strip()] if raw_author else None
                    matches = find_duplicate_books(
                        isbn_13=raw_i13,
                        isbn_10=raw_i10,
                        title=raw_title,
                        authors=authors_list,
                        exclude_book_id=exclude_id,
                        threshold=threshold,
                    )
                    self._send_json(
                        {
                            "ok": True,
                            "mode": "candidate",
                            "has_duplicates": len(matches) > 0,
                            "matches": matches,
                        }
                    )
                    return

                cat = get_full_catalog()
                cat_threshold = _safe_dup_threshold(thresh_s, 0.78) if thresh_s else 0.78
                dup_info = compute_catalog_duplicates(cat["books"], threshold=cat_threshold)
                self._send_json(
                    {
                        "ok": True,
                        "mode": "catalog",
                        "duplicate_pair_count": dup_info["duplicate_pair_count"],
                        "affected_book_count": dup_info["affected_book_count"],
                        "pairs": dup_info["pairs"],
                        "by_book_id": dup_info["by_book_id"],
                    }
                )
                return

            if path == "/api/snap/receipt":
                provided_pin = (self.headers.get("X-Snap-Pin") or qs.get("pin", [""])[0] or "").strip()
                if not verify_snap_pin(provided_pin):
                    self._send_json({"ok": False, "error": "Invalid Quick-Snap PIN"}, 403)
                    return
                cjob_id = (qs.get("client_job_id", [""])[0] or "").strip()
                if not CLIENT_JOB_ID_RE.match(cjob_id):
                    self._send_json({"ok": False, "error": "Invalid client_job_id"}, 400)
                    return
                receipt = get_snap_upload_receipt(cjob_id)
                self._send_json({"ok": True, "found": receipt is not None, "receipt": receipt})
                return

            if path == "/api/config/album":
                cfg = get_album_config()
                self._send_json({"ok": True, "config": cfg})
                return

            if path == "/api/snapshots":
                self._send_json({"ok": True, "snapshots": SnapshotManager.list_snapshots()})
                return

            if path == "/api/changelog":
                with DB_LOCK:
                    entries = list_changelog_entries(limit=60)
                self._send_json({"ok": True, "changelog": entries})
                return

            if path == "/api/snap/info":
                with DB_LOCK:
                    conn = get_db()
                    try:
                        total_books = int(conn.execute("SELECT COUNT(*) AS c FROM books").fetchone()["c"])
                    finally:
                        conn.close()
                self._send_json(
                    {
                        "ok": True,
                        "collection_name": COLLECTION_NAME,
                        "total_books": total_books,
                        "pin_required": bool(os.environ.get("SNAP_PIN", "").strip()),
                    }
                )
                return

            if path == "/api/snap/session":
                sid = (qs.get("sid", [""])[0] or "").strip()
                group = (qs.get("group", [""])[0] or "").strip()[:80]
                origin = resolve_public_origin(self)
                sess = get_or_create_snap_session(sid=sid, origin=origin, custom_group=group)
                self._send_json({"ok": True, "session": sess})
                return

            if path == "/api/snap/qr.svg":
                sid = (qs.get("sid", [""])[0] or "").strip()
                group = (qs.get("group", [""])[0] or "").strip()[:80]
                origin = resolve_public_origin(self)
                sess = get_or_create_snap_session(sid=sid, origin=origin, custom_group=group)
                self._send_bytes(
                    sess["qr_svg"].encode("utf-8"),
                    "image/svg+xml; charset=utf-8",
                    cache_control="no-store",
                )
                return

            if path == "/api/feedback":
                with DB_LOCK:
                    cat = get_full_catalog()
                self._send_json({"ok": True, "feedback": cat.get("feedback") or []})
                return

            m_fb_notify = re.fullmatch(r"/api/feedback/(fb_[0-9a-f]+)/notify", path)
            if m_fb_notify:
                fid = m_fb_notify.group(1)
                sig = (qs.get("sig", [""])[0] or "").strip()
                if not verify_feedback_notify_token(fid, sig):
                    self._send_json({"ok": False, "error": "Invalid or missing signature"}, 403)
                    return
                fb_row, comparison, changelog = compare_feedback_with_site_log(fid)
                if (qs.get("format", [""])[0] or "").lower() == "json":
                    self._send_json({"ok": True, "feedback": fb_row, "comparison": comparison, "changelog": changelog})
                    return
                page_bytes = render_feedback_notify_page(fb_row, comparison, changelog, sig)
                self._send_bytes(page_bytes, "text/html; charset=utf-8", cache_control="no-store")
                return

            if path == "/api/feedback/export":
                fmt = (qs.get("format", ["csv"])[0] or "csv").strip().lower()
                with DB_LOCK:
                    cat = get_full_catalog()
                fb_list = cat.get("feedback") or []
                date_str = dt.datetime.now().strftime("%Y-%m-%d")
                slug = re.sub(r"[^a-z0-9_-]+", "-", COLLECTION_NAME.lower()).strip("-") or "library"
                if fmt == "json":
                    data = json.dumps(fb_list, indent=2, ensure_ascii=False).encode("utf-8")
                    self._send_bytes(data, "application/json; charset=utf-8", filename=f"{slug}-feedback-{date_str}.json")
                    return
                data = build_feedback_csv_bytes(fb_list)
                self._send_bytes(data, "text/csv; charset=utf-8", filename=f"{slug}-feedback-{date_str}.csv")
                return

            m_diff = re.fullmatch(r"/api/snapshots/(snap_[0-9a-zA-Z_]+)/diff", path)
            if m_diff:
                self._send_json({"ok": True, "diff": SnapshotManager.diff_snapshot(m_diff.group(1))})
                return

            m_dl = re.fullmatch(r"/api/snapshots/(snap_[0-9a-zA-Z_]+)/download", path)
            if m_dl:
                sid = m_dl.group(1)
                zbytes = SnapshotManager.build_snapshot_zip(sid)
                self._send_bytes(zbytes, "application/zip", filename=f"{sid}.zip")
                return

            m_photo = re.fullmatch(r"/api/photos/(ph_[0-9a-f]+)", path)
            if m_photo:
                pid = m_photo.group(1)
                is_orig = (qs.get("orig", ["0"])[0] or "").lower() in ("1", "true", "yes")
                is_thumb = (qs.get("thumb", ["0"])[0] or "").lower() in ("1", "true", "yes")
                if is_orig:
                    fp = photos_dir() / f"{pid}_orig.jpg"
                    if not fp.exists():
                        fp = photos_dir() / f"{pid}.jpg"
                else:
                    fp = photos_dir() / (f"{pid}_thumb.jpg" if is_thumb else f"{pid}.jpg")
                    if not fp.exists() and is_thumb:
                        fp = photos_dir() / f"{pid}.jpg"
                if not fp.exists():
                    self._send_json({"ok": False, "error": "Photo not found"}, 404)
                    return
                data = fp.read_bytes()
                etag = f'"{hashlib.md5(data).hexdigest()}"'
                if self.headers.get("If-None-Match") == etag:
                    self.send_response(304)
                    self._send_common_headers()
                    self.send_header("ETag", etag)
                    self.end_headers()
                    return
                self._send_bytes(
                    data,
                    "image/jpeg",
                    cache_control="public, max-age=31536000, immutable",
                    etag=etag,
                )
                return

            if path == "/api/export/bibtex":
                with DB_LOCK:
                    cat = get_full_catalog()
                cat = filter_catalog(cat, qs)
                date_str = dt.datetime.now().strftime("%Y-%m-%d")
                slug = re.sub(r"[^a-z0-9_-]+", "-", COLLECTION_NAME.lower()).strip("-") or "library"
                data = build_bibtex_bytes(cat)
                self._send_bytes(
                    data,
                    "application/x-bibtex; charset=utf-8",
                    filename=f"{slug}-catalog-{date_str}.bib",
                )
                return

            if path == "/api/export/csl.json":
                with DB_LOCK:
                    cat = get_full_catalog()
                cat = filter_catalog(cat, qs)
                date_str = dt.datetime.now().strftime("%Y-%m-%d")
                slug = re.sub(r"[^a-z0-9_-]+", "-", COLLECTION_NAME.lower()).strip("-") or "library"
                data = build_csl_json_bytes(cat)
                self._send_bytes(
                    data,
                    "application/vnd.citationstyles.csl+json; charset=utf-8",
                    filename=f"{slug}-catalog-{date_str}.csl.json",
                )
                return

            if path == "/api/export":
                fmt = (qs.get("format", ["xlsx"])[0] or "xlsx").strip().lower()
                with DB_LOCK:
                    cat = get_full_catalog()
                cat = filter_catalog(cat, qs)
                date_str = dt.datetime.now().strftime("%Y-%m-%d")
                slug = re.sub(r"[^a-z0-9_-]+", "-", COLLECTION_NAME.lower()).strip("-") or "library"
                if fmt == "xlsx":
                    data = build_xlsx_bytes(cat)
                    self._send_bytes(
                        data,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename=f"{slug}-catalog-{date_str}.xlsx",
                    )
                    return
                if fmt == "pdf":
                    data = build_pdf_bytes(cat, photos_dir())
                    self._send_bytes(data, "application/pdf", filename=f"{slug}-catalog-{date_str}.pdf")
                    return
                if fmt == "csv":
                    data = build_csv_bytes(cat)
                    self._send_bytes(data, "text/csv; charset=utf-8", filename=f"{slug}-catalog-{date_str}.csv")
                    return
                if fmt == "json":
                    data = json.dumps(cat, indent=2, ensure_ascii=False).encode("utf-8")
                    self._send_bytes(data, "application/json; charset=utf-8", filename=f"{slug}-catalog-{date_str}.json")
                    return
                if fmt in ("bibtex", "bib"):
                    data = build_bibtex_bytes(cat)
                    self._send_bytes(
                        data,
                        "application/x-bibtex; charset=utf-8",
                        filename=f"{slug}-catalog-{date_str}.bib",
                    )
                    return
                if fmt in ("csl", "csljson", "csl.json"):
                    data = build_csl_json_bytes(cat)
                    self._send_bytes(
                        data,
                        "application/vnd.citationstyles.csl+json; charset=utf-8",
                        filename=f"{slug}-catalog-{date_str}.csl.json",
                    )
                    return
                self._send_json({"ok": False, "error": f"Unsupported export format: {fmt}"}, 400)
                return

            # Optional local static file serving (for standalone open-source execution)
            if STATIC_DIR is not None and not path.startswith("/api/"):
                if path in ("", "/"):
                    rel = "index.html"
                elif path in ("/snap", "/snap/"):
                    rel = "snap.html"
                else:
                    rel = path.lstrip("/")
                target = (STATIC_DIR / rel).resolve()
                if str(target).startswith(str(STATIC_DIR.resolve())) and target.is_file():
                    ctype, _ = mimetypes.guess_type(str(target))
                    self._send_bytes(target.read_bytes(), ctype or "application/octet-stream", cache_control="no-cache")
                    return

            self._send_json({"ok": False, "error": "Not found"}, 404)
        except FileNotFoundError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 404)
        except ValueError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 400)
        except Exception as exc:
            add_log(f"GET {path} error: {exc}", "error")
            self._send_json({"ok": False, "error": str(exc)}, 500)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            body = self._read_json_body()

            if path == "/api/config/album":
                album_url = (body.get("album_url") or "").strip()
                if not album_url:
                    cfg = save_album_config({"album_url": "", "last_poll_status": "not_connected", "album_photo_count": 0})
                    add_log("Disconnected Google Photos album URL", "info")
                    self._send_json({"ok": True, "config": cfg})
                    return
                validated = fetch_google_photos_album(album_url)
                cfg = save_album_config(
                    {
                        "album_url": album_url,
                        "album_title": validated["album_title"],
                        "album_photo_count": len(validated["items"]),
                        "last_poll_at": now_iso(),
                        "last_poll_status": "empty_album" if not validated["items"] else "connected",
                    }
                )
                add_log(
                    f"Connected Google Photos album '{validated['album_title']}' ({len(validated['items'])} photo(s))",
                    "success",
                )
                sync_res = None
                if validated["items"]:
                    sync_res = run_album_scan(immediate=True)
                self._send_json({"ok": True, "config": cfg, "sync": sync_res, "bootstrap": self._bootstrap_payload()})
                return

            if path == "/api/album/sync":
                res = run_album_scan(immediate=True)
                self._send_json({"ok": res.get("ok", True), "sync": res, "bootstrap": self._bootstrap_payload()})
                return

            if path == "/api/snap/session":
                sid = str(body.get("sid") or "").strip()
                group = str(body.get("custom_group") or body.get("group") or "").strip()[:80]
                origin = resolve_public_origin(self)
                sess = get_or_create_snap_session(sid=sid, origin=origin, custom_group=group)
                self._send_json({"ok": True, "session": sess})
                return

            if path == "/api/snap/heartbeat":
                if not verify_snap_pin(str(body.get("pin") or "")):
                    self._send_json({"ok": False, "error": "Invalid Quick-Snap PIN"}, 403)
                    return
                sid = str(body.get("sid") or "").strip()
                group = str(body.get("custom_group") or "").strip()[:80]
                phone_label = str(body.get("phone_label") or "").strip()[:60]
                uploading_count = max(0, min(99, int(body.get("uploading_count") or 0)))
                origin = resolve_public_origin(self)
                sess = update_snap_session_heartbeat(
                    sid=sid,
                    origin=origin,
                    uploading_count=uploading_count,
                    custom_group=group,
                    phone_label=phone_label,
                )
                self._send_json({"ok": True, "session": sess})
                return

            if path == "/api/books/duplicates/check":
                raw_q = str(body.get("query") or "").strip()
                raw_isbn = str(body.get("isbn") or "").strip()
                raw_i13 = str(body.get("isbn_13") or "").strip()
                raw_i10 = str(body.get("isbn_10") or "").strip()
                raw_title = str(body.get("title") or "").strip()
                exclude_id = str(body.get("exclude_book_id") or "").strip()
                raw_authors = body.get("authors")
                if isinstance(raw_authors, str):
                    authors_list = [a.strip() for a in raw_authors.split(",") if a.strip()]
                elif isinstance(raw_authors, list):
                    authors_list = [str(a).strip() for a in raw_authors if str(a).strip()]
                else:
                    authors_list = None
                threshold = _safe_dup_threshold(body.get("threshold", 0.72), 0.72)
                if raw_q:
                    qi13, qi10 = clean_and_convert_isbns(raw_q, raw_q)
                    if qi13 or qi10:
                        raw_i13 = raw_i13 or qi13
                        raw_i10 = raw_i10 or qi10
                    elif not raw_title:
                        raw_title = raw_q
                if raw_isbn:
                    ri13, ri10 = clean_and_convert_isbns(raw_isbn, raw_isbn)
                    raw_i13 = raw_i13 or ri13 or raw_isbn
                    raw_i10 = raw_i10 or ri10
                if not (raw_i13 or raw_i10 or raw_title):
                    raise ValueError("Provide an ISBN or title to check for duplicates")
                matches = find_duplicate_books(
                    isbn_13=raw_i13,
                    isbn_10=raw_i10,
                    title=raw_title,
                    authors=authors_list,
                    exclude_book_id=exclude_id,
                    threshold=threshold,
                )
                self._send_json({"ok": True, "has_duplicates": len(matches) > 0, "matches": matches})
                return

            if path == "/api/books/upload":
                source_type = str(body.get("source_type") or "direct_upload").strip()
                if source_type not in ("direct_upload", "mobile_snap"):
                    source_type = "direct_upload"
                if source_type == "mobile_snap" and not verify_snap_pin(str(body.get("pin") or "")):
                    self._send_json({"ok": False, "error": "Invalid Quick-Snap PIN"}, 403)
                    return
                client_job_id = str(body.get("client_job_id") or "").strip()
                inflight_ev: threading.Event | None = None
                if client_job_id:
                    existing_receipt = get_snap_upload_receipt(client_job_id)
                    if existing_receipt is not None:
                        if not body.get("compact"):
                            existing_receipt["bootstrap"] = self._bootstrap_payload()
                        self._send_json(existing_receipt)
                        return
                    is_owner, ev = _acquire_inflight_client_job(client_job_id)
                    if not is_owner and ev is not None:
                        ev.wait(timeout=60.0)
                        existing_receipt = get_snap_upload_receipt(client_job_id)
                        if existing_receipt is not None:
                            if not body.get("compact"):
                                existing_receipt["bootstrap"] = self._bootstrap_payload()
                            self._send_json(existing_receipt)
                            return
                        # Prior owner failed without saving receipt; re-acquire ownership cleanly
                        is_owner, ev = _acquire_inflight_client_job(client_job_id)
                        if is_owner:
                            inflight_ev = ev
                    elif is_owner:
                        inflight_ev = ev
                try:
                    if client_job_id:
                        existing_receipt = get_snap_upload_receipt(client_job_id)
                        if existing_receipt is not None:
                            if not body.get("compact"):
                                existing_receipt["bootstrap"] = self._bootstrap_payload()
                            self._send_json(existing_receipt)
                            return
                    images = body.get("images") or []
                    if not isinstance(images, list) or not images:
                        raise ValueError("Provide at least one image in 'images'")
                    group_mode = str(body.get("group_mode") or "auto").strip()
                    if group_mode not in ("auto", "single_book", "one_per_photo"):
                        group_mode = "auto"
                    custom_group = str(body.get("custom_group") or "").strip()
                    auto_align = bool(body.get("auto_align", True))
                    snap_sid = str(body.get("snap_session_id") or "").strip()
                    stored: list[dict[str, Any]] = []
                    base_ms = int(time.time() * 1000)
                    for idx, item in enumerate(images[:20]):
                        if not isinstance(item, dict):
                            raise ValueError(f"Invalid image entry at index {idx}")
                        raw_b = decode_data_url(item.get("data_url", ""))
                        ph = store_photo_bytes(raw_b, auto_align=auto_align)
                        ph["captured_ts_ms"] = base_ms + idx * 1000
                        stored.append(ph)
                    groups = partition_photos_into_books(stored, mode=group_mode)
                    created = [
                        create_book_from_stored_photos(grp, source_type=source_type, custom_group=custom_group)
                        for grp in groups
                    ]
                    if snap_sid:
                        record_snap_session_books(snap_sid, created, origin=resolve_public_origin(self))
                    SnapshotManager.create_snapshot(
                        trigger="auto_scan",
                        label=f"{'Mobile Snap' if source_type == 'mobile_snap' else 'Photo Upload'}: +{len(created)} volume(s)",
                    )
                    resp_payload: dict[str, Any] = {"ok": True, "created": created}
                    if client_job_id:
                        save_snap_upload_receipt(
                            client_job_id,
                            resp_payload,
                            snap_session_id=snap_sid,
                            endpoint="/api/books/upload",
                        )
                        resp_payload["client_job_id"] = client_job_id
                    if not body.get("compact"):
                        resp_payload["bootstrap"] = self._bootstrap_payload()
                    self._send_json(resp_payload)
                finally:
                    _release_inflight_client_job(client_job_id, inflight_ev)
                return

            if path == "/api/books/isbn":
                source_type = str(body.get("source_type") or "isbn_lookup").strip()
                if source_type == "mobile_snap" and not verify_snap_pin(str(body.get("pin") or "")):
                    self._send_json({"ok": False, "error": "Invalid Quick-Snap PIN"}, 403)
                    return
                client_job_id = str(body.get("client_job_id") or "").strip()
                inflight_ev = None
                if client_job_id:
                    existing_receipt = get_snap_upload_receipt(client_job_id)
                    if existing_receipt is not None:
                        if not body.get("compact"):
                            existing_receipt["bootstrap"] = self._bootstrap_payload()
                        self._send_json(existing_receipt)
                        return
                    is_owner, ev = _acquire_inflight_client_job(client_job_id)
                    if not is_owner and ev is not None:
                        ev.wait(timeout=60.0)
                        existing_receipt = get_snap_upload_receipt(client_job_id)
                        if existing_receipt is not None:
                            if not body.get("compact"):
                                existing_receipt["bootstrap"] = self._bootstrap_payload()
                            self._send_json(existing_receipt)
                            return
                        is_owner, ev = _acquire_inflight_client_job(client_job_id)
                        if is_owner:
                            inflight_ev = ev
                    elif is_owner:
                        inflight_ev = ev
                try:
                    if client_job_id:
                        existing_receipt = get_snap_upload_receipt(client_job_id)
                        if existing_receipt is not None:
                            if not body.get("compact"):
                                existing_receipt["bootstrap"] = self._bootstrap_payload()
                            self._send_json(existing_receipt)
                            return
                    q = str(body.get("query") or body.get("isbn") or "").strip()
                    custom_group = str(body.get("custom_group") or "").strip()
                    snap_sid = str(body.get("snap_session_id") or "").strip()
                    res = create_book_by_isbn_or_query(q, custom_group=custom_group)
                    if snap_sid:
                        record_snap_session_books(snap_sid, [res], origin=resolve_public_origin(self))
                    resp_payload = {"ok": True, "created": res}
                    if client_job_id:
                        save_snap_upload_receipt(
                            client_job_id,
                            resp_payload,
                            snap_session_id=snap_sid,
                            endpoint="/api/books/isbn",
                        )
                        resp_payload["client_job_id"] = client_job_id
                    if not body.get("compact"):
                        resp_payload["bootstrap"] = self._bootstrap_payload()
                    self._send_json(resp_payload)
                finally:
                    _release_inflight_client_job(client_job_id, inflight_ev)
                return

            # Attach photo to existing book
            m_add_ph = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)/photos", path)
            if m_add_ph:
                bid = m_add_ph.group(1)
                raw_b = decode_data_url(body.get("data_url", ""))
                role = str(body.get("photo_role") or "detail").strip()
                if role not in VALID_PHOTO_ROLES:
                    role = "detail"
                auto_align = bool(body.get("auto_align", True))
                ph = store_photo_bytes(raw_b, auto_align=auto_align)
                ts = now_iso()
                with DB_LOCK:
                    conn = get_db()
                    try:
                        if not conn.execute("SELECT 1 FROM books WHERE id = ?", (bid,)).fetchone():
                            raise FileNotFoundError("Book not found")
                        mx = conn.execute("SELECT COALESCE(MAX(sort_order), -1) AS m FROM book_photos WHERE book_id = ?", (bid,)).fetchone()["m"]
                        conn.execute(
                            """
                            INSERT INTO book_photos (id, book_id, gphoto_media_id, source_url, file_name, thumb_name, width, height, photo_role, sort_order, captured_ts_ms, sha256, align_status, created_at)
                            VALUES (?, ?, NULL, '', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (ph["id"], bid, ph["file_name"], ph["thumb_name"], ph["width"], ph["height"], role, mx + 1, int(time.time() * 1000), ph["sha256"], ph.get("align_status", ""), ts),
                        )
                        conn.execute("UPDATE books SET updated_at = ? WHERE id = ?", (ts, bid))
                        conn.commit()
                    finally:
                        conn.close()
                note_edit_for_milestone_snapshot("Photo attached checkpoint")
                self._send_json({"ok": True, "photo_id": ph["id"], "align_status": ph.get("align_status", ""), "bootstrap": self._bootstrap_payload()})
                return

            # Re-trim & square-align (or revert) a single photo
            m_realign_ph = re.fullmatch(r"/api/photos/(ph_[0-9a-f]+)/realign", path)
            if m_realign_ph:
                pid = m_realign_ph.group(1)
                mode = str(body.get("mode") or "align").strip().lower()
                if mode not in ("align", "revert"):
                    mode = "align"
                res = realign_stored_photo(pid, mode=mode)
                add_log(
                    f"Photo {pid} {'reverted to original' if mode == 'revert' else 'trimmed & square-aligned'} ({res['width']}x{res['height']})",
                    "success",
                )
                self._send_json({"ok": True, "result": res, "bootstrap": self._bootstrap_payload()})
                return

            # Re-trim & square-align (or revert) all photos on a book
            m_realign_bk = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)/realign", path)
            if m_realign_bk:
                bid = m_realign_bk.group(1)
                mode = str(body.get("mode") or "align").strip().lower()
                if mode not in ("align", "revert"):
                    mode = "align"
                with DB_LOCK:
                    conn = get_db()
                    try:
                        if not conn.execute("SELECT 1 FROM books WHERE id = ?", (bid,)).fetchone():
                            raise FileNotFoundError("Book not found")
                        pids = [
                            r["id"]
                            for r in conn.execute(
                                "SELECT id FROM book_photos WHERE book_id = ? ORDER BY sort_order ASC", (bid,)
                            ).fetchall()
                        ]
                    finally:
                        conn.close()
                if not pids:
                    raise ValueError("No photos attached to this volume")
                results = [realign_stored_photo(pid, mode=mode) for pid in pids]
                add_log(
                    f"Re-aligned {len(results)} photo(s) on volume {bid} (mode={mode})",
                    "success",
                )
                self._send_json({"ok": True, "results": results, "bootstrap": self._bootstrap_payload()})
                return

            # Split one photo off a multi-photo book into its own newly scanned book
            m_split = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)/split-photo", path)
            if m_split:
                bid = m_split.group(1)
                pid = str(body.get("photo_id") or "").strip()
                SnapshotManager.create_snapshot(trigger="pre_split", label=f"Pre-split safety ({bid})")
                with DB_LOCK:
                    conn = get_db()
                    try:
                        photos = conn.execute(
                            "SELECT * FROM book_photos WHERE book_id = ? ORDER BY sort_order ASC", (bid,)
                        ).fetchall()
                        if len(photos) < 2:
                            raise ValueError("Cannot split a book that only has 1 photo")
                        target = next((dict(p) for p in photos if p["id"] == pid), None)
                        if not target:
                            raise FileNotFoundError("Photo not found on this book")
                        fp = photos_dir() / target["file_name"]
                        if not fp.exists():
                            raise FileNotFoundError("Stored photo file missing on disk")
                        raw_bytes = fp.read_bytes()
                        conn.execute("DELETE FROM book_photos WHERE id = ?", (pid,))
                        remaining = [p["id"] for p in photos if p["id"] != pid]
                        conn.execute(
                            "UPDATE books SET primary_photo_id = ?, updated_at = ? WHERE id = ? AND primary_photo_id = ?",
                            (remaining[0], now_iso(), bid, pid),
                        )
                        conn.commit()
                    finally:
                        conn.close()
                new_ph = store_photo_bytes(raw_bytes, auto_align=False)
                old_orig = photos_dir() / f"{pid}_orig.jpg"
                if old_orig.exists():
                    (photos_dir() / f"{new_ph['id']}_orig.jpg").write_bytes(old_orig.read_bytes())
                new_ph["align_status"] = target.get("align_status", "")
                new_ph["gphoto_media_id"] = target.get("gphoto_media_id")
                new_ph["captured_ts_ms"] = target.get("captured_ts_ms", 0)
                res = create_book_from_stored_photos([new_ph], source_type="split")
                self._send_json({"ok": True, "new_book": res, "bootstrap": self._bootstrap_payload()})
                return

            # Merge another book into this book
            m_merge = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)/merge", path)
            if m_merge:
                target_id = m_merge.group(1)
                source_id = str(body.get("source_book_id") or "").strip()
                if not source_id or source_id == target_id:
                    raise ValueError("Provide a distinct source_book_id to merge")
                SnapshotManager.create_snapshot(trigger="pre_merge", label=f"Pre-merge safety ({source_id} -> {target_id})")
                with DB_LOCK:
                    conn = get_db()
                    try:
                        if not conn.execute("SELECT 1 FROM books WHERE id = ?", (target_id,)).fetchone():
                            raise FileNotFoundError("Target book not found")
                        if not conn.execute("SELECT 1 FROM books WHERE id = ?", (source_id,)).fetchone():
                            raise FileNotFoundError("Source book not found")
                        mx = conn.execute("SELECT COALESCE(MAX(sort_order), -1) AS m FROM book_photos WHERE book_id = ?", (target_id,)).fetchone()["m"]
                        src_photos = conn.execute("SELECT id FROM book_photos WHERE book_id = ? ORDER BY sort_order ASC", (source_id,)).fetchall()
                        for off, sp in enumerate(src_photos, start=1):
                            conn.execute("UPDATE book_photos SET book_id = ?, sort_order = ? WHERE id = ?", (target_id, mx + off, sp["id"]))
                        conn.execute("UPDATE book_annotations SET book_id = ? WHERE book_id = ?", (target_id, source_id))
                        conn.execute("DELETE FROM books WHERE id = ?", (source_id,))
                        conn.execute("UPDATE books SET updated_at = ? WHERE id = ?", (now_iso(), target_id))
                        recompute_automatic_pairings(conn)
                        conn.commit()
                    finally:
                        conn.close()
                add_log(f"Merged volume {source_id} into {target_id}", "info")
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            # Re-scan book's stored photos with Gemini + ISBN enrichment (preserving curator annotations!)
            m_rescan = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)/rescan", path)
            if m_rescan:
                bid = m_rescan.group(1)
                with DB_LOCK:
                    conn = get_db()
                    try:
                        b_row = conn.execute("SELECT * FROM books WHERE id = ?", (bid,)).fetchone()
                        if not b_row:
                            raise FileNotFoundError("Book not found")
                        p_rows = conn.execute("SELECT * FROM book_photos WHERE book_id = ? ORDER BY sort_order ASC", (bid,)).fetchall()
                    finally:
                        conn.close()
                jpegs = []
                for pr in p_rows[:8]:
                    fp = photos_dir() / pr["file_name"]
                    if fp.exists():
                        jpegs.append(fp.read_bytes())
                if not jpegs:
                    raise ValueError("No archived photos available on this book to rescan")
                ai = analyze_book_photos_with_gemini(jpegs)
                isbn13, isbn10 = clean_and_convert_isbns(ai.get("isbn_13", ""), ai.get("isbn_10", ""))
                rec = enrich_bibliographic_metadata(
                    {
                        "title": str(ai.get("title") or b_row["title"]).strip(),
                        "subtitle": str(ai.get("subtitle") or "").strip(),
                        "authors": [str(a).strip() for a in (ai.get("authors") or []) if str(a).strip()][:8],
                        "contributors": [str(c).strip() for c in (ai.get("contributors") or []) if str(c).strip()][:8],
                        "isbn_13": isbn13 or b_row["isbn_13"],
                        "isbn_10": isbn10 or b_row["isbn_10"],
                        "publisher": str(ai.get("publisher") or "").strip(),
                        "publication_year": _parse_year(ai.get("publication_year")),
                        "edition": str(ai.get("edition") or "").strip(),
                        "binding_format": str(ai.get("binding_format") or "").strip(),
                        "page_count": ai.get("page_count") if isinstance(ai.get("page_count"), int) else None,
                        "language": str(ai.get("language") or "en").strip(),
                        "lc_classification": b_row["lc_classification"],
                        "dewey_decimal": b_row["dewey_decimal"],
                        "physical_condition": str(ai.get("physical_condition") or "").strip(),
                        "condition_notes": str(ai.get("condition_notes") or "").strip(),
                        "default_description": str(ai.get("default_description") or "").strip(),
                        "primary_specialty": _normalize_specialty(str(ai.get("primary_specialty") or "")),
                        "book_role": _normalize_role(str(ai.get("book_role") or "")),
                        "plant_taxa": [str(x).strip() for x in (ai.get("plant_taxa") or []) if str(x).strip()][:8],
                        "key_topics": [str(x).strip() for x in (ai.get("key_topics") or []) if str(x).strip()][:10],
                        "climate_region": str(ai.get("climate_region") or "").strip(),
                        "skill_depth": str(ai.get("skill_depth") or "").strip(),
                        "publisher_cover_url": b_row["publisher_cover_url"],
                        "enrichment_sources": "gemini_vision",
                    }
                )
                with DB_LOCK:
                    conn = get_db()
                    try:
                        conn.execute(
                            """
                            UPDATE books SET
                                title=?, subtitle=?, authors_json=?, contributors_json=?, isbn_13=?, isbn_10=?,
                                publisher=?, publication_year=?, edition=?, binding_format=?, page_count=?,
                                language=?, lc_classification=?, dewey_decimal=?, physical_condition=?,
                                condition_notes=?, default_description=?, primary_specialty=?, book_role=?,
                                plant_taxa_json=?, key_topics_json=?, climate_region=?, skill_depth=?,
                                publisher_cover_url=?, ai_model=?, enrichment_sources=?, updated_at=?
                            WHERE id=?
                            """,
                            (
                                rec["title"], rec["subtitle"], json.dumps(rec["authors"]), json.dumps(rec["contributors"]),
                                rec["isbn_13"], rec["isbn_10"], rec["publisher"], rec["publication_year"],
                                rec["edition"], rec["binding_format"], rec["page_count"], rec["language"],
                                rec["lc_classification"], rec["dewey_decimal"], rec["physical_condition"],
                                rec["condition_notes"], rec["default_description"], rec["primary_specialty"],
                                rec["book_role"], json.dumps(rec["plant_taxa"]), json.dumps(rec["key_topics"]),
                                rec["climate_region"], rec["skill_depth"], rec["publisher_cover_url"],
                                str(ai.get("_model") or ""), rec["enrichment_sources"], now_iso(), bid,
                            ),
                        )
                        recompute_automatic_pairings(conn)
                        conn.commit()
                    finally:
                        conn.close()
                add_log(f"Re-scanned '{rec['title']}' (annotations preserved)", "success")
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            # Add Annotation layered beneath Default Description
            m_ann = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)/annotations", path)
            if m_ann:
                bid = m_ann.group(1)
                content = str(body.get("content") or "").strip()
                if not content:
                    raise ValueError("Annotation content cannot be empty")
                note_type = str(body.get("note_type") or "curator_note").strip()
                if note_type not in VALID_NOTE_TYPES:
                    note_type = "curator_note"
                author_label = str(body.get("author_label") or "Curator").strip()[:48] or "Curator"
                is_pinned = 1 if body.get("is_pinned", True) else 0
                ann_id = make_id("an")
                ts = now_iso()
                with DB_LOCK:
                    conn = get_db()
                    try:
                        if not conn.execute("SELECT 1 FROM books WHERE id = ?", (bid,)).fetchone():
                            raise FileNotFoundError("Book not found")
                        conn.execute(
                            """
                            INSERT INTO book_annotations (id, book_id, note_type, content, author_label, is_pinned, created_at, updated_at)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (ann_id, bid, note_type, content, author_label, is_pinned, ts, ts),
                        )
                        conn.execute("UPDATE books SET updated_at = ? WHERE id = ?", (ts, bid))
                        conn.commit()
                    finally:
                        conn.close()
                note_edit_for_milestone_snapshot("Curator annotations milestone")
                self._send_json({"ok": True, "annotation_id": ann_id, "bootstrap": self._bootstrap_payload()})
                return

            # Pin manual companion pairing
            if path == "/api/pairings":
                a_id = str(body.get("book_a_id") or "").strip()
                b_id = str(body.get("book_b_id") or "").strip()
                reason = str(body.get("reason") or "Curated companion pairing").strip()[:220]
                if not a_id or not b_id or a_id == b_id:
                    raise ValueError("Select two distinct books to pair")
                lo, hi = sorted((a_id, b_id))
                pid = make_id("pr")
                ts = now_iso()
                with DB_LOCK:
                    conn = get_db()
                    try:
                        conn.execute("DELETE FROM book_pairings WHERE book_a_id = ? AND book_b_id = ?", (lo, hi))
                        conn.execute(
                            """
                            INSERT INTO book_pairings (id, book_a_id, book_b_id, pairing_type, affinity_score, reason, is_manual, created_at)
                            VALUES (?, ?, ?, 'curated_pin', 1.0, ?, 1, ?)
                            """,
                            (pid, lo, hi, reason, ts),
                        )
                        conn.commit()
                    finally:
                        conn.close()
                note_edit_for_milestone_snapshot("Manual pairing checkpoint")
                self._send_json({"ok": True, "pairing_id": pid, "bootstrap": self._bootstrap_payload()})
                return

            if path == "/api/snapshots":
                label = str(body.get("label") or "").strip()[:120]
                snap = SnapshotManager.create_snapshot(trigger="manual", label=label or "Manual Checkpoint")
                self._send_json({"ok": True, "snapshot": snap, "snapshots": SnapshotManager.list_snapshots()})
                return

            if path == "/api/feedback":
                xff = (self.headers.get("X-Forwarded-For") or "").split(",")[0].strip()
                client_ip = xff or (self.client_address[0] if self.client_address else "unknown")
                check_feedback_rate_limit(client_ip)
                message = str(body.get("message") or "").strip()
                if not message:
                    raise ValueError("Please enter your feedback message")
                if len(message) > 3000:
                    raise ValueError("Feedback message must be 3000 characters or fewer")
                reviewer_name = str(body.get("reviewer_name") or "").strip()[:64] or "Guest Reviewer"
                contact_email = str(body.get("contact_email") or "").strip()[:160]
                if contact_email and not EMAIL_RE.fullmatch(contact_email):
                    raise ValueError("Please enter a valid contact email address (or leave it blank)")
                category = str(body.get("category") or "general").strip().lower()
                if category not in VALID_FEEDBACK_CATEGORIES:
                    category = "general"
                sentiment = str(body.get("sentiment") or "suggestion").strip().lower()
                if sentiment not in VALID_FEEDBACK_SENTIMENTS:
                    sentiment = "suggestion"
                view_context = str(body.get("view_context") or "").strip()[:120]
                book_id = str(body.get("book_id") or "").strip()[:32]
                book_title = ""
                fb_id = make_id("fb")
                ts = now_iso()
                with DB_LOCK:
                    conn = get_db()
                    try:
                        if book_id:
                            row = conn.execute("SELECT title FROM books WHERE id = ?", (book_id,)).fetchone()
                            if row:
                                book_title = str(row["title"])
                            else:
                                book_id = ""
                        conn.execute(
                            """
                            INSERT INTO reviewer_feedback (
                                id, reviewer_name, contact_email, category, sentiment, view_context,
                                book_id, book_title, message, status, created_at
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'open', ?)
                            """,
                            (fb_id, reviewer_name, contact_email, category, sentiment, view_context, book_id, book_title, message, ts),
                        )
                        conn.commit()
                    finally:
                        conn.close()
                add_log(
                    f"Reviewer feedback submitted by {reviewer_name} ({'with email' if contact_email else 'no email'})",
                    "info",
                )
                note_edit_for_milestone_snapshot("Reviewer feedback checkpoint")
                fb_item = {
                    "id": fb_id,
                    "reviewer_name": reviewer_name,
                    "contact_email": contact_email,
                    "category": category,
                    "sentiment": sentiment,
                    "view_context": view_context,
                    "book_id": book_id,
                    "book_title": book_title,
                    "message": message,
                    "status": "open",
                    "created_at": ts,
                }
                dispatch_feedback_to_discord_async(fb_item)
                public_item = {k: v for k, v in fb_item.items() if k != "contact_email"}
                public_item["has_email"] = bool(contact_email)
                self._send_json({"ok": True, "feedback_item": public_item, "bootstrap": self._bootstrap_payload()})
                return

            m_fb_notify_post = re.fullmatch(r"/api/feedback/(fb_[0-9a-f]+)/notify", path)
            if m_fb_notify_post:
                fid = m_fb_notify_post.group(1)
                qs_post = urllib.parse.parse_qs(parsed.query)
                sig = (qs_post.get("sig", [""])[0] or str(body.get("sig") or "")).strip()
                if not verify_feedback_notify_token(fid, sig):
                    self._send_json({"ok": False, "error": "Invalid or missing signature"}, 403)
                    return

                action = str(body.get("action") or "send_email").strip().lower()
                if action == "add_changelog":
                    chg = add_changelog_entry(
                        title=str(body.get("title") or ""),
                        description=str(body.get("description") or ""),
                        target_path=str(body.get("target_path") or "/"),
                        feedback_id=fid,
                    )
                    fb_row, comparison, changelog = compare_feedback_with_site_log(fid)
                    page_bytes = render_feedback_notify_page(
                        fb_row,
                        comparison,
                        changelog,
                        sig,
                        banner_msg=f"Recorded '{chg['title']}' in the Site Change Log and re-verified match!",
                        banner_kind="ok",
                    )
                    self._send_bytes(page_bytes, "text/html; charset=utf-8", cache_control="no-store")
                    return

                # Send verified update email to reviewer
                fb_row, comparison, changelog = compare_feedback_with_site_log(fid)
                to_email = str(fb_row.get("contact_email") or "").strip()
                if not to_email:
                    raise ValueError("This reviewer did not provide a contact email address")
                subject = str(body.get("subject") or comparison.get("email_subject") or "").strip()
                desc = str(body.get("description") or comparison.get("email_description") or "").strip()
                link = str(body.get("change_url") or comparison.get("change_url") or build_change_link("/")).strip()
                change_id = str(body.get("change_id") or comparison.get("matched_change_id") or "").strip()
                if not subject or not desc:
                    raise ValueError("Both email subject and verified change description are required")

                send_feedback_update_email(
                    to_email=to_email,
                    reviewer_name=str(fb_row.get("reviewer_name") or "Guest Reviewer"),
                    original_feedback=str(fb_row.get("message") or ""),
                    subject=subject,
                    change_description=desc,
                    change_link=link,
                )
                ts_sent = now_iso()
                with DB_LOCK:
                    conn = get_db()
                    try:
                        conn.execute(
                            """
                            UPDATE reviewer_feedback
                            SET status = 'resolved', notified_at = ?, notified_change_id = ?, notified_summary = ?
                            WHERE id = ?
                            """,
                            (ts_sent, change_id, desc[:600], fid),
                        )
                        conn.commit()
                    finally:
                        conn.close()
                fb_row["notified_at"] = ts_sent
                fb_row["notified_change_id"] = change_id
                fb_row["status"] = "resolved"
                matched_title = next((c["title"] for c in changelog if c["id"] == change_id), comparison.get("matched_change_title", ""))
                update_discord_feedback_after_notify(fb_row, change_title=matched_title)
                add_log(f"Emailed verified site update to {fb_row['reviewer_name']} ({mask_email(to_email)}) for {fid}", "success")

                ctype = (self.headers.get("Content-Type") or "").lower()
                if "application/json" in ctype:
                    self._send_json({"ok": True, "notified_at": ts_sent, "change_id": change_id})
                    return
                page_bytes = render_feedback_notify_page(
                    fb_row,
                    comparison,
                    changelog,
                    sig,
                    banner_msg=f"Sent verified update email to {to_email} and updated the Discord comment!",
                    banner_kind="ok",
                )
                self._send_bytes(page_bytes, "text/html; charset=utf-8", cache_control="no-store")
                return

            m_rest = re.fullmatch(r"/api/snapshots/(snap_[0-9a-zA-Z_]+)/restore", path)
            if m_rest:
                res = SnapshotManager.restore_snapshot(m_rest.group(1))
                self._send_json({"ok": True, "restore": res, "bootstrap": self._bootstrap_payload()})
                return

            self._send_json({"ok": False, "error": "Not found"}, 404)
        except FileNotFoundError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 404)
        except ValueError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 400)
        except Exception as exc:
            add_log(f"POST {path} error: {exc}", "error")
            self._send_json({"ok": False, "error": str(exc)}, 500)

    def do_PATCH(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            body = self._read_json_body()

            m_bk = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)", path)
            if m_bk:
                bid = m_bk.group(1)
                allowed_scalar = {
                    "title", "subtitle", "publisher", "edition", "binding_format",
                    "language", "lc_classification", "dewey_decimal", "physical_condition",
                    "condition_notes", "default_description", "primary_specialty", "book_role",
                    "climate_region", "skill_depth", "custom_group", "primary_photo_id",
                }
                sets: list[str] = []
                vals: list[Any] = []
                for k in allowed_scalar:
                    if k in body:
                        v = str(body[k] or "").strip()
                        if k == "primary_specialty":
                            v = _normalize_specialty(v)
                        elif k == "book_role":
                            v = _normalize_role(v)
                        sets.append(f"{k} = ?")
                        vals.append(v)

                if "isbn_13" in body or "isbn_10" in body:
                    i13, i10 = clean_and_convert_isbns(body.get("isbn_13", ""), body.get("isbn_10", ""))
                    if "isbn_13" in body:
                        sets.append("isbn_13 = ?")
                        vals.append(i13 or clean_isbn_raw(body.get("isbn_13", "")))
                    if "isbn_10" in body:
                        sets.append("isbn_10 = ?")
                        vals.append(i10 or clean_isbn_raw(body.get("isbn_10", "")))

                if "publication_year" in body:
                    sets.append("publication_year = ?")
                    vals.append(_parse_year(body["publication_year"]))
                if "page_count" in body:
                    pc = body["page_count"]
                    sets.append("page_count = ?")
                    vals.append(int(pc) if str(pc or "").strip().isdigit() else None)

                for list_k, col_k in (
                    ("authors", "authors_json"),
                    ("contributors", "contributors_json"),
                    ("plant_taxa", "plant_taxa_json"),
                    ("key_topics", "key_topics_json"),
                ):
                    if list_k in body:
                        raw_l = body[list_k]
                        if isinstance(raw_l, str):
                            arr = [x.strip() for x in raw_l.split(",") if x.strip()]
                        elif isinstance(raw_l, list):
                            arr = [str(x).strip() for x in raw_l if str(x).strip()]
                        else:
                            arr = []
                        sets.append(f"{col_k} = ?")
                        vals.append(json.dumps(arr))

                if not sets:
                    raise ValueError("No editable fields supplied")
                sets.append("updated_at = ?")
                vals.append(now_iso())
                vals.append(bid)

                with DB_LOCK:
                    conn = get_db()
                    try:
                        cur = conn.execute(f"UPDATE books SET {', '.join(sets)} WHERE id = ?", vals)
                        if cur.rowcount == 0:
                            raise FileNotFoundError("Book not found")
                        recompute_automatic_pairings(conn)
                        conn.commit()
                    finally:
                        conn.close()
                note_edit_for_milestone_snapshot("Metadata edit milestone")
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            m_ann = re.fullmatch(r"/api/annotations/(an_[0-9a-f]+)", path)
            if m_ann:
                aid = m_ann.group(1)
                sets = []
                vals = []
                if "content" in body:
                    c = str(body["content"] or "").strip()
                    if not c:
                        raise ValueError("Annotation content cannot be empty")
                    sets.append("content = ?")
                    vals.append(c)
                if "note_type" in body:
                    nt = str(body["note_type"] or "curator_note").strip()
                    if nt in VALID_NOTE_TYPES:
                        sets.append("note_type = ?")
                        vals.append(nt)
                if "is_pinned" in body:
                    sets.append("is_pinned = ?")
                    vals.append(1 if body["is_pinned"] else 0)
                if "author_label" in body:
                    sets.append("author_label = ?")
                    vals.append(str(body["author_label"] or "Curator").strip()[:48] or "Curator")
                if not sets:
                    raise ValueError("No fields to update")
                sets.append("updated_at = ?")
                vals.append(now_iso())
                vals.append(aid)
                with DB_LOCK:
                    conn = get_db()
                    try:
                        cur = conn.execute(f"UPDATE book_annotations SET {', '.join(sets)} WHERE id = ?", vals)
                        if cur.rowcount == 0:
                            raise FileNotFoundError("Annotation not found")
                        conn.commit()
                    finally:
                        conn.close()
                note_edit_for_milestone_snapshot("Annotation update milestone")
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            m_fb = re.fullmatch(r"/api/feedback/(fb_[0-9a-f]+)", path)
            if m_fb:
                fid = m_fb.group(1)
                status = str(body.get("status") or "").strip().lower()
                if status not in ("open", "resolved"):
                    raise ValueError("Status must be 'open' or 'resolved'")
                with DB_LOCK:
                    conn = get_db()
                    try:
                        cur = conn.execute("UPDATE reviewer_feedback SET status = ? WHERE id = ?", (status, fid))
                        if cur.rowcount == 0:
                            raise FileNotFoundError("Feedback entry not found")
                        conn.commit()
                    finally:
                        conn.close()
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            self._send_json({"ok": False, "error": "Not found"}, 404)
        except FileNotFoundError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 404)
        except ValueError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 400)
        except Exception as exc:
            add_log(f"PATCH {path} error: {exc}", "error")
            self._send_json({"ok": False, "error": str(exc)}, 500)

    def do_DELETE(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            m_bk = re.fullmatch(r"/api/books/(bk_[0-9a-f]+)", path)
            if m_bk:
                bid = m_bk.group(1)
                SnapshotManager.create_snapshot(trigger="pre_delete", label=f"Pre-delete safety ({bid})")
                with DB_LOCK:
                    conn = get_db()
                    try:
                        row = conn.execute("SELECT title FROM books WHERE id = ?", (bid,)).fetchone()
                        if not row:
                            raise FileNotFoundError("Book not found")
                        conn.execute("DELETE FROM books WHERE id = ?", (bid,))
                        recompute_automatic_pairings(conn)
                        conn.commit()
                    finally:
                        conn.close()
                add_log(f"Deleted volume '{row['title']}' (pre-delete snapshot preserved)", "warn")
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            m_ann = re.fullmatch(r"/api/annotations/(an_[0-9a-f]+)", path)
            if m_ann:
                aid = m_ann.group(1)
                with DB_LOCK:
                    conn = get_db()
                    try:
                        cur = conn.execute("DELETE FROM book_annotations WHERE id = ?", (aid,))
                        if cur.rowcount == 0:
                            raise FileNotFoundError("Annotation not found")
                        conn.commit()
                    finally:
                        conn.close()
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            m_pr = re.fullmatch(r"/api/pairings/(pr_[0-9a-f]+)", path)
            if m_pr:
                pid = m_pr.group(1)
                with DB_LOCK:
                    conn = get_db()
                    try:
                        conn.execute("DELETE FROM book_pairings WHERE id = ?", (pid,))
                        conn.commit()
                    finally:
                        conn.close()
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            m_fb = re.fullmatch(r"/api/feedback/(fb_[0-9a-f]+)", path)
            if m_fb:
                fid = m_fb.group(1)
                with DB_LOCK:
                    conn = get_db()
                    try:
                        cur = conn.execute("DELETE FROM reviewer_feedback WHERE id = ?", (fid,))
                        if cur.rowcount == 0:
                            raise FileNotFoundError("Feedback entry not found")
                        conn.commit()
                    finally:
                        conn.close()
                self._send_json({"ok": True, "bootstrap": self._bootstrap_payload()})
                return

            self._send_json({"ok": False, "error": "Not found"}, 404)
        except FileNotFoundError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 404)
        except Exception as exc:
            add_log(f"DELETE {path} error: {exc}", "error")
            self._send_json({"ok": False, "error": str(exc)}, 500)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Photo-Centric Book Inventory Server")
    p.add_argument("--port", type=int, default=PORT, help="TCP listen port")
    p.add_argument("--bind", default=BIND_HOST, help="Bind interface")
    p.add_argument("--data-dir", default=str(DATA_DIR), help="Persistent database, photos & snapshots directory")
    p.add_argument("--collection-name", default=COLLECTION_NAME, help="Default album/collection display name")
    p.add_argument("--static-dir", default="", help="Optional directory to serve index.html/static assets directly")
    p.add_argument("--log-change-title", default="", help="Record a Site Change Log title and exit")
    p.add_argument("--log-change-desc", default="", help="Description for --log-change-title")
    p.add_argument("--log-change-path", default="/", help="Deep-link path for --log-change-title (e.g. /?view=shelf)")
    p.add_argument("--log-change-version", default="", help="Optional version tag for --log-change-title")
    p.add_argument("--log-change-feedback", default="", help="Optional feedback ID linked to this site change")
    p.add_argument("--realign-existing", action="store_true", help="Backup originals, trim background & square-align all existing photos, then exit")
    p.add_argument("--doctor", action="store_true", help="Run read-only vault integrity diagnostics (SQLite quick_check, photo audit, DB/WAL sizes, snapshots, duplicates) and exit")
    p.add_argument("--json", dest="json_out", action="store_true", help="Emit structured JSON output (for --doctor)")
    p.add_argument("--version", action="version", version=f"photo-book-catalog {VERSION}")
    args = p.parse_args(argv)
    if args.doctor and (args.realign_existing or args.log_change_title):
        p.error("--doctor cannot be combined with mutating flags (--realign-existing / --log-change-title)")
    return args


def main(argv: list[str] | None = None) -> None:
    global PORT, BIND_HOST, DATA_DIR, COLLECTION_NAME, STATIC_DIR
    args = parse_args(argv)
    PORT = args.port
    BIND_HOST = args.bind
    DATA_DIR = Path(args.data_dir).resolve()
    COLLECTION_NAME = args.collection_name.strip() or "my-books"
    if args.static_dir:
        STATIC_DIR = Path(args.static_dir).resolve()
    elif (BASE_DIR / "index.html").exists() and os.environ.get("SERVE_STATIC", "0") in ("1", "true", "True"):
        STATIC_DIR = BASE_DIR

    if args.doctor:
        report = run_vault_doctor(DATA_DIR, include_paths=True)
        if args.json_out:
            print(json.dumps(report, indent=2))
        else:
            print(format_vault_doctor_report(report))
        if not report["ok"]:
            raise SystemExit(1)
        return

    init_db()

    if args.log_change_title:
        entry = add_changelog_entry(
            title=args.log_change_title,
            description=args.log_change_desc or args.log_change_title,
            target_path=args.log_change_path,
            version_tag=args.log_change_version,
            feedback_id=args.log_change_feedback,
        )
        print(json.dumps({"ok": True, "changelog_entry": entry}, indent=2))
        return

    if args.realign_existing:
        snap = SnapshotManager.create_snapshot(trigger="manual", label="Pre-realign photo backup")
        with DB_LOCK:
            conn = get_db()
            try:
                rows = conn.execute("SELECT id, book_id, width, height FROM book_photos ORDER BY created_at ASC").fetchall()
            finally:
                conn.close()
        out_results = []
        for r in rows:
            res = realign_stored_photo(r["id"], mode="align")
            out_results.append(res)
            add_log(
                f"Retroactively aligned {r['id']}: {r['width']}x{r['height']} -> {res['width']}x{res['height']} ({res['align_status']})",
                "success" if res["align_status"] == "aligned" else "info",
            )
        print(json.dumps({"ok": True, "snapshot_id": snap["id"], "processed": len(out_results), "results": out_results}, indent=2))
        return

    SnapshotManager.ensure_baseline()

    t = threading.Thread(target=_background_poller_loop, name="gphotos-poller", daemon=True)
    t.start()

    srv = ThreadingHTTPServer((BIND_HOST, PORT), HLibHandler)
    add_log(
        f"Photo Book Inventory Server listening on http://{BIND_HOST}:{PORT} (collection={COLLECTION_NAME}, data={DATA_DIR})",
        "success",
    )
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()

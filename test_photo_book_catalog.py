#!/usr/bin/env python3
"""Unit & integration test suite for the Photo-Centric Book Inventory Server."""

import io
import json
import os
import shutil
import sqlite3
import subprocess
import tempfile
import unittest
from unittest import mock
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import photo_book_catalog as server


def make_minimal_baseline_jpeg(width: int = 32, height: int = 44) -> bytes:
    """Creates a real baseline RGB JPEG using ImageMagick if available, else a valid 1x1 baseline sRGB JPEG."""
    magick = shutil.which("magick") or shutil.which("convert")
    if magick:
        cmd = [magick, "-size", f"{width}x{height}", "xc:#1f6f4a", "-colorspace", "sRGB", "-interlace", "none", "jpeg:-"]
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)
        if proc.returncode == 0 and proc.stdout.startswith(b"\xff\xd8"):
            return proc.stdout
    # Valid 1x1 baseline sRGB JPEG (SOF0, 3 components)
    return bytes.fromhex(
        "ffd8ffe000104a46494600010101004800480000ffdb00430003020203020203030303"
        "04030304050805050404050a070706080c0a0c0c0b0a0b0b0d0e12100d0e110e0b0b10"
        "16101113141515150c0f171816141812141514ffc00011080001000103012200021101"
        "031101ffc4001f0000010501010101010100000000000000000102030405060708090a"
        "0bffc400b5100002010303020403050504040000017d01020300041105122131410613"
        "516107227114328191a1082342b1c11552d1f02433627282090a161718191a25262728"
        "292a3435363738393a434445464748494a535455565758595a636465666768696a7374"
        "75767778797a838485868788898a92939495969798999aa2a3a4a5a6a7a8a9aab2b3b4"
        "b5b6b7b8b9bac2c3c4c5c6c7c8c9cad2d3d4d5d6d7d8d9dae1e2e3e4e5e6e7e8e9eaf1"
        "f2f3f4f5f6f7f8f9faffda000c03010002110311003f00f7fa28a2803fffd9"
    )


class TestPhotoBookInventory(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = Path(tempfile.mkdtemp(prefix="pbc_test_"))
        self.orig_data_dir = server.DATA_DIR
        self.orig_collection = server.COLLECTION_NAME
        server.DATA_DIR = self.tmpdir
        server.COLLECTION_NAME = "botanical-books"
        server.init_db()
        server.SnapshotManager.ensure_baseline()

    def tearDown(self) -> None:
        server.DATA_DIR = self.orig_data_dir
        server.COLLECTION_NAME = self.orig_collection
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def _insert_sample_books(self) -> tuple[str, str, str]:
        ts = server.now_iso()
        jpeg = make_minimal_baseline_jpeg()
        ph1 = server.store_photo_bytes(jpeg)
        ph2 = server.store_photo_bytes(jpeg)
        ph3 = server.store_photo_bytes(jpeg)

        with server.DB_LOCK:
            conn = server.get_db()
            try:
                books = [
                    (
                        "bk_0000000001", "Manual of Woody Landscape Plants", "Their Identification, Ornamental Characteristics, Culture, Propagation and Uses",
                        json.dumps(["Michael A. Dirr"]), json.dumps([]), "9781588748683", "1588748685",
                        "Stipes Publishing", 2009, "6th Edition", "Hardcover", 1325, "en", "SB435", "635.976",
                        "Very Good", "Light shelf wear",
                        "Encyclopedic reference covering identification, propagation, and hardiness of temperate woody trees and shrubs.",
                        "Arboriculture & Woody Plants", "Reference Encyclopedia",
                        json.dumps(["Acer", "Quercus", "Woody Ornamentals"]),
                        json.dumps(["woody plants", "identification", "cold hardiness", "grafting", "landscape trees"]),
                        "Temperate / North America", "Advanced / Specialist Reference", "Woody Reference", ph1["id"], "", "google_photos", "", "openlibrary", ts, ts,
                    ),
                    (
                        "bk_0000000002", "Japanese Maples", "The Complete Guide to Selection and Cultivation",
                        json.dumps(["J. D. Vertrees", "Peter Gregory"]), json.dumps([]), "9780881929324", "0881929328",
                        "Timber Press", 2009, "4th Edition", "Hardcover", 404, "en", "SB413", "635.977",
                        "Fine / Like New", "Clean dust jacket",
                        "Practical cultivation and cultivar guide devoted to Acer palmatum and companion Asian maples.",
                        "Arboriculture & Woody Plants", "Practical Manual",
                        json.dumps(["Acer", "Acer palmatum", "Japanese Maples"]),
                        json.dumps(["pruning", "grafting", "cultivars", "shade gardens", "bonsai"]),
                        "Temperate / USDA Zones 5-8", "Intermediate Practitioner", "Woody Reference", ph2["id"], "", "google_photos", "", "google_books", ts, ts,
                    ),
                    (
                        "bk_0000000003", "Teaming with Microbes", "The Organic Gardener's Guide to the Soil Food Web",
                        json.dumps(["Jeff Lowenfels", "Wayne Lewis"]), json.dumps([]), "9781604691139", "1604691131",
                        "Timber Press", 2010, "Revised", "Hardcover", 220, "en", "S596", "631.46",
                        "Good", "",
                        "Explains how bacteria, fungi, mycorrhizae, and protozoa nourish garden soil without synthetic fertilizers.",
                        "Soil Science & Composting", "Practical Manual",
                        json.dumps(["Mycorrhizae", "Soil Food Web"]),
                        json.dumps(["compost tea", "rhizosphere", "organic mulch", "soil biology"]),
                        "Global / General", "Intermediate Practitioner", "", ph3["id"], "", "google_photos", "", "google_books", ts, ts,
                    ),
                ]
                for row in books:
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
                        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                        """,
                        row,
                    )
                for bid, ph in (("bk_0000000001", ph1), ("bk_0000000002", ph2), ("bk_0000000003", ph3)):
                    conn.execute(
                        """
                        INSERT INTO book_photos (id, book_id, gphoto_media_id, source_url, file_name, thumb_name, width, height, photo_role, sort_order, captured_ts_ms, sha256, created_at)
                        VALUES (?, ?, NULL, '', ?, ?, ?, ?, 'cover', 0, 0, ?, ?)
                        """,
                        (ph["id"], bid, ph["file_name"], ph["thumb_name"], ph["width"], ph["height"], ph["sha256"], ts),
                    )
                conn.execute(
                    """
                    INSERT INTO book_annotations (id, book_id, note_type, content, author_label, is_pinned, created_at, updated_at)
                    VALUES ('an_0000000001', 'bk_0000000002', 'botanical_bookmark', 'Page 142 has exact late-winter side-veneer grafting notes for Bloodgood Acer palmatum.', 'Curator', 1, ?, ?)
                    """,
                    (ts, ts),
                )
                server.recompute_automatic_pairings(conn)
                conn.commit()
            finally:
                conn.close()
        return "bk_0000000001", "bk_0000000002", "bk_0000000003"

    def test_isbn_validation_and_conversion(self) -> None:
        i13, i10 = server.clean_and_convert_isbns("978-0-88192-932-4", "")
        self.assertEqual(i13, "9780881929324")
        self.assertEqual(i10, "0881929328")

        i13_b, i10_b = server.clean_and_convert_isbns("", "0-88192-932-8")
        self.assertEqual(i13_b, "9780881929324")
        self.assertEqual(i10_b, "0881929328")

        # Invalid checksum should be rejected
        bad13, bad10 = server.clean_and_convert_isbns("9780881929329", "0881929321")
        self.assertEqual(bad13, "")
        self.assertEqual(bad10, "")

    def test_google_photos_parser_empty_and_populated(self) -> None:
        empty_html = '<html><head><meta property="og:title" content="botanical-books - Google Photos"></head><body>AF_initDataCallback({key:"ds:1",data:[]})</body></html>'
        parsed_empty = server.parse_google_photos_html(empty_html)
        self.assertTrue(parsed_empty["is_valid"])
        self.assertEqual(parsed_empty["album_title"], "botanical-books")
        self.assertEqual(parsed_empty["items"], [])

        pop_html = (
            '<html><head><meta property="og:title" content="botanical-books - Google Photos"></head><body>'
            'AF_initDataCallback(["AF1QipAbCdEfGhIjKlMnOpQrStUvWxYz",["https://lh3.googleusercontent.com/pw/AP1GczTestPhoto1",1600,1200],1765300000000],'
            '["AF1QipZyXwVuTsRqPoNmLkJiHgFeDcBa",["https://lh3.googleusercontent.com/pw/AP1GczTestPhoto2",1200,1600],1765300015000])</body></html>'
        )
        parsed_pop = server.parse_google_photos_html(pop_html)
        self.assertEqual(len(parsed_pop["items"]), 2)
        self.assertEqual(parsed_pop["items"][0]["id"], "AF1QipAbCdEfGhIjKlMnOpQrStUvWxYz")

        with self.assertRaises(ValueError):
            server.validate_google_photos_url("https://evil.example.com/share/123")

    def test_closely_related_groupings_and_theory_practice_pairing(self) -> None:
        b1, b2, _ = self._insert_sample_books()
        cat = server.get_full_catalog()
        self.assertEqual(len(cat["books"]), 3)
        self.assertGreaterEqual(len(cat["pairings"]), 1)

        # Dirr (Reference Encyclopedia) + Vertrees (Practical Manual) share Arboriculture + Acer -> theory_practice!
        pair = next((p for p in cat["pairings"] if {p["book_a_id"], p["book_b_id"]} == {b1, b2}), None)
        self.assertIsNotNone(pair)
        self.assertEqual(pair["pairing_type"], "theory_practice")
        self.assertGreater(pair["affinity_score"], 0.7)

        # Verify all 5 grouping lenses exist and populate
        for axis in ("by_specialty", "by_taxa", "by_role", "by_lineage", "by_era_region"):
            self.assertIn(axis, cat["groupings"])
            self.assertGreater(len(cat["groupings"][axis]), 0)

        # Verify curator annotation preserved separately from default_description
        vertrees = next(b for b in cat["books"] if b["id"] == b2)
        self.assertIn("Acer palmatum", vertrees["default_description"])
        self.assertEqual(len(vertrees["annotations"]), 1)
        self.assertIn("side-veneer grafting", vertrees["annotations"][0]["content"])

    def test_native_xlsx_pdf_csv_exports(self) -> None:
        self._insert_sample_books()
        cat = server.get_full_catalog()

        # 1. Native 4-sheet Excel .xlsx (including Reviewer Feedback sheet)
        xlsx_bytes = server.build_xlsx_bytes(cat)
        self.assertTrue(xlsx_bytes.startswith(b"PK\x03\x04"))
        with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zf:
            names = set(zf.namelist())
            self.assertIn("xl/worksheets/sheet1.xml", names)
            self.assertIn("xl/worksheets/sheet2.xml", names)
            self.assertIn("xl/worksheets/sheet3.xml", names)
            self.assertIn("xl/worksheets/sheet4.xml", names)
            # Parse every XML member to verify well-formedness
            for name in names:
                if name.endswith(".xml") or name.endswith(".rels"):
                    ET.fromstring(zf.read(name))
            s1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn("Manual of Woody Landscape Plants", s1)
            self.assertIn("side-veneer grafting", s1)

        # 2. Native Illustrated PDF with embedded JPEG cover thumbnails
        pdf_bytes = server.build_pdf_bytes(cat, server.photos_dir())
        self.assertTrue(pdf_bytes.startswith(b"%PDF-1.4\n"))
        self.assertIn(b"/Filter /DCTDecode", pdf_bytes)
        self.assertIn(b"CURATOR ANNOTATIONS", pdf_bytes)
        self.assertIn(b"Japanese Maples", pdf_bytes)
        self.assertIn(b"%%EOF", pdf_bytes)

        # 3. CSV with UTF-8 BOM
        csv_bytes = server.build_csv_bytes(cat)
        self.assertTrue(csv_bytes.startswith(b"\xef\xbb\xbf"))
        self.assertIn(b"Teaming with Microbes", csv_bytes)

    def test_snapshot_diff_and_corruption_rollback(self) -> None:
        self._insert_sample_books()
        snap_good = server.SnapshotManager.create_snapshot(trigger="manual", label="Good 3-Book State")
        self.assertEqual(snap_good["book_count"], 3)
        self.assertEqual(snap_good["annotation_count"], 1)

        # Simulate accidental deletion / data corruption in live DB
        with server.DB_LOCK:
            conn = server.get_db()
            try:
                conn.execute("DELETE FROM books")
                conn.commit()
            finally:
                conn.close()
        self.assertEqual(len(server.get_full_catalog()["books"]), 0)

        # Diff should show 3 books would be restored
        diff = server.SnapshotManager.diff_snapshot(snap_good["id"])
        self.assertEqual(diff["live_book_count"], 0)
        self.assertEqual(diff["snapshot_book_count"], 3)
        self.assertEqual(len(diff["would_restore_books"]), 3)

        # Restore revision and verify pre_restore_safety checkpoint was automatically recorded
        res = server.SnapshotManager.restore_snapshot(snap_good["id"])
        self.assertEqual(res["restored_id"], snap_good["id"])
        self.assertTrue(res["safety_snapshot_id"].startswith("snap_"))

        recovered = server.get_full_catalog()
        self.assertEqual(len(recovered["books"]), 3)
        self.assertEqual(recovered["stats"]["total_annotations"], 1)

        # Verify downloadable snapshot zip
        zbytes = server.SnapshotManager.build_snapshot_zip(snap_good["id"])
        with zipfile.ZipFile(io.BytesIO(zbytes), "r") as zf:
            self.assertIn(f"{snap_good['id']}/catalog.sqlite", zf.namelist())
            self.assertIn(f"{snap_good['id']}/manifest.json", zf.namelist())

    def test_reviewer_feedback_storage_and_export(self) -> None:
        b1, _, _ = self._insert_sample_books()
        ts = server.now_iso()
        with server.DB_LOCK:
            conn = server.get_db()
            try:
                conn.execute(
                    """
                    INSERT INTO reviewer_feedback (
                        id, reviewer_name, category, sentiment, view_context,
                        book_id, book_title, message, status, created_at
                    ) VALUES ('fb_0000000001', 'Elena', 'design_ui', 'praise', 'shelf', ?, 'Manual of Woody Landscape Plants', 'Parchment theme looks great on Botanical Shelf view!', 'open', ?)
                    """,
                    (b1, ts),
                )
                conn.commit()
            finally:
                conn.close()

        cat = server.get_full_catalog()
        self.assertEqual(len(cat["feedback"]), 1)
        self.assertEqual(cat["stats"]["feedback_open"], 1)

        csv_bytes = server.build_feedback_csv_bytes(cat["feedback"])
        self.assertTrue(csv_bytes.startswith(b"\xef\xbb\xbf"))
        self.assertIn(b"Parchment theme looks great", csv_bytes)

        xlsx_bytes = server.build_xlsx_bytes(cat)
        with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zf:
            s4 = zf.read("xl/worksheets/sheet4.xml").decode("utf-8")
            self.assertIn("Parchment theme looks great", s4)
            self.assertIn("Elena", s4)

    def test_discord_feedback_relay(self) -> None:
        captured: dict = {}

        class _FakeResp:
            status = 204
            def __enter__(self): return self
            def __exit__(self, *args): return False

        def fake_urlopen(req, timeout=15):
            captured["url"] = req.full_url
            captured["ua"] = req.get_header("User-agent")
            captured["body"] = json.loads(req.data.decode("utf-8"))
            return _FakeResp()

        fb_item = {
            "id": "fb_test123456",
            "reviewer_name": "Elena",
            "category": "groupings",
            "sentiment": "suggestion",
            "headline": "Add USDA hardiness zone filter to shelf view",
            "view_context": "Botanical Shelf • Parchment",
            "book_title": "Japanese Maples",
            "message": "Love the Botanical Shelf — could we filter by USDA hardiness zone too?",
            "created_at": server.now_iso(),
        }
        with mock.patch.dict(os.environ, {"DISCORD_WEBHOOK_URL": "https://discord.com/api/webhooks/mock/token", "PUBLIC_APP_URL": "https://example.org"}):
            with mock.patch("urllib.request.urlopen", side_effect=fake_urlopen):
                ok = server.send_feedback_to_discord(fb_item)
        self.assertTrue(ok)
        self.assertEqual(captured["url"], "https://discord.com/api/webhooks/mock/token")
        self.assertEqual(captured["ua"], "DiscordBot (PhotoBookCatalog, 1.1)")
        self.assertEqual(captured["body"]["embeds"][0]["title"], "Add USDA hardiness zone filter to shelf view")
        self.assertIn("USDA hardiness zone", captured["body"]["embeds"][0]["description"])

    def test_feedback_heuristic_triage_and_minimal_ui_contract(self) -> None:
        t_praise = server.heuristic_triage_feedback("Love the Parchment color scheme, looks clean and warm!")
        self.assertEqual(t_praise["sentiment"], "praise")
        self.assertEqual(t_praise["category"], "design_ui")

        t_issue = server.heuristic_triage_feedback("The cover photo looks cut off and broken on mobile")
        self.assertEqual(t_issue["sentiment"], "issue")

        t_grp = server.heuristic_triage_feedback("Could we pair conifer books by specialty cluster?")
        self.assertEqual(t_grp["sentiment"], "suggestion")
        self.assertEqual(t_grp["category"], "groupings")

        # Verify index.html feedback panel has ONLY Reviewer Name & Feedback inputs (zero <select> dropdowns)
        idx_path = Path(__file__).resolve().parent / "index.html"
        html = idx_path.read_text(encoding="utf-8")
        panel_start = html.index('id="feedbackPanel"')
        panel_end = html.index('id="feedbackCallout"')
        panel_html = html[panel_start:panel_end]
        self.assertIn('id="fbName"', panel_html)
        self.assertIn('id="fbMessage"', panel_html)
        self.assertNotIn("<select", panel_html)


if __name__ == "__main__":
    unittest.main()

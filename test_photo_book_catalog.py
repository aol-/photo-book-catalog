#!/usr/bin/env python3
"""Unit & integration test suite for the Photo-Centric Book Inventory Server."""

import base64
import io
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import threading
import unittest
from unittest import mock
import urllib.error
import urllib.request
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
        server.COLLECTION_NAME = "my-books"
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
        empty_html = '<html><head><meta property="og:title" content="my-books - Google Photos"></head><body>AF_initDataCallback({key:"ds:1",data:[]})</body></html>'
        parsed_empty = server.parse_google_photos_html(empty_html)
        self.assertTrue(parsed_empty["is_valid"])
        self.assertEqual(parsed_empty["album_title"], "my-books")
        self.assertEqual(parsed_empty["items"], [])

        pop_html = (
            '<html><head><meta property="og:title" content="my-books - Google Photos"></head><body>'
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
        captured_calls: list[dict] = []

        class _FakeResp:
            status = 200
            def __enter__(self): return self
            def __exit__(self, *args): return False
            def read(self): return json.dumps({"id": "999888777666"}).encode("utf-8")

        def fake_urlopen(req, timeout=15):
            captured_calls.append({
                "url": req.full_url,
                "method": req.get_method(),
                "ua": req.get_header("User-agent"),
                "body": json.loads(req.data.decode("utf-8")),
            })
            return _FakeResp()

        fb_item = {
            "id": "fb_test123456",
            "reviewer_name": "Elena",
            "contact_email": "elena@example.org",
            "category": "groupings",
            "sentiment": "suggestion",
            "headline": "Add USDA hardiness zone filter to shelf view",
            "view_context": "Botanical Shelf • Parchment",
            "book_title": "Japanese Maples",
            "message": "Love the Botanical Shelf — could we filter by USDA hardiness zone too?",
            "created_at": server.now_iso(),
        }
        with mock.patch.dict(os.environ, {
            "DISCORD_BOT_TOKEN": "mock-bot-token",
            "DISCORD_CHANNEL_ID": "1234567890",
            "PUBLIC_APP_URL": "https://example.org",
        }, clear=False):
            with mock.patch("urllib.request.urlopen", side_effect=fake_urlopen):
                ok = server.send_feedback_to_discord(fb_item)
        self.assertTrue(ok)
        self.assertEqual(len(captured_calls), 1)
        call = captured_calls[0]
        self.assertIn("/channels/1234567890/messages", call["url"])
        self.assertEqual(call["ua"], "DiscordBot (PhotoBookCatalog, 1.2)")
        self.assertEqual(call["body"]["embeds"][0]["title"], "Add USDA hardiness zone filter to shelf view")
        # Verify Discord ActionRow Link Button attached with signed HMAC notify URL
        btn = call["body"]["components"][0]["components"][0]
        self.assertEqual(btn["style"], 5)
        self.assertIn("/api/feedback/fb_test123456/notify?sig=", btn["url"])
        sig = btn["url"].split("sig=")[1]
        self.assertTrue(server.verify_feedback_notify_token("fb_test123456", sig))
        self.assertFalse(server.verify_feedback_notify_token("fb_test123456", "bad_signature"))

        # Verify no button when contact_email is omitted
        fb_no_email = dict(fb_item, contact_email="")
        p_no_btn = server._build_discord_feedback_payload(fb_no_email, include_button=False)
        self.assertNotIn("components", p_no_btn)

    def test_site_log_comparison_privacy_and_email_delivery(self) -> None:
        # 1. Insert feedback with private contact email
        ts = server.now_iso()
        with server.DB_LOCK:
            conn = server.get_db()
            try:
                conn.execute(
                    """
                    INSERT INTO reviewer_feedback (
                        id, reviewer_name, contact_email, category, sentiment, view_context,
                        book_id, book_title, message, status, created_at
                    ) VALUES ('fb_cmp000001', 'Elena', 'elena.gardener@example.org', 'groupings', 'suggestion', 'Botanical Shelf', '', '', 'Please add a USDA hardiness zone filter to the Botanical Shelf view.', 'open', ?)
                    """,
                    (ts,),
                )
                conn.commit()
            finally:
                conn.close()

        # 2. Verify public catalog NEVER leaks raw contact_email
        cat = server.get_full_catalog()
        fb_pub = next(f for f in cat["feedback"] if f["id"] == "fb_cmp000001")
        self.assertNotIn("contact_email", fb_pub)
        self.assertTrue(fb_pub["has_email"])
        self.assertEqual(fb_pub["masked_email"], "e***@example.org")

        # 3. Before the requested change is logged, comparison MUST flag unmatched/partial (never claim verified!)
        with mock.patch.dict(os.environ, {"GEMINI_API_KEY": ""}, clear=False):
            _, cmp_before, _ = server.compare_feedback_with_site_log("fb_cmp000001")
            self.assertNotEqual(cmp_before["match_status"], "verified")

            # 4. Log the actual shipped site change and re-compare -> VERIFIED!
            chg = server.add_changelog_entry(
                title="Added USDA Hardiness Zone Filter on Botanical Shelf",
                description="Reviewers can now filter the Botanical Shelf view by USDA hardiness zone directly from the filter bar.",
                target_path="/?view=shelf",
            )
            fb_row, cmp_after, changelog = server.compare_feedback_with_site_log("fb_cmp000001")
            self.assertEqual(cmp_after["match_status"], "verified")
            self.assertEqual(cmp_after["matched_change_id"], chg["id"])
            self.assertIn(f"change={chg['id']}", cmp_after["change_url"])
            self.assertIn("view=shelf", cmp_after["change_url"])

        # 5. Verify HTML verification console renders side-by-side comparison & email preview
        sig = server.sign_feedback_notify_token("fb_cmp000001")
        page = server.render_feedback_notify_page(fb_row, cmp_after, changelog, sig).decode("utf-8")
        self.assertIn("VERIFIED SITE LOG MATCH", page)
        self.assertIn("elena.gardener@example.org", page)
        self.assertIn("Added USDA Hardiness Zone Filter", page)

        # 6. Verify SMTP multipart email dispatch (mocked smtplib.SMTP)
        sent_msgs: list = []

        class _FakeSMTP:
            def __init__(self, host, port, timeout=20): pass
            def __enter__(self): return self
            def __exit__(self, *args): return False
            def starttls(self): pass
            def login(self, u, p): pass
            def send_message(self, msg): sent_msgs.append(msg)

        with mock.patch.dict(os.environ, {
            "SMTP_HOST": "smtp.gmail.com",
            "SMTP_PORT": "587",
            "SMTP_TLS": "1",
            "SMTP_USER": "curator@example.org",
            "SMTP_PASS": "testapppassword1",
            "SMTP_FROM": "curator@example.org",
            "SMTP_SENDER_NAME": "Botanical Library",
        }):
            with mock.patch("smtplib.SMTP", _FakeSMTP):
                server.send_feedback_update_email(
                    to_email="elena.gardener@example.org",
                    reviewer_name="Elena",
                    original_feedback=fb_row["message"],
                    subject=cmp_after["email_subject"],
                    change_description=cmp_after["email_description"],
                    change_link=cmp_after["change_url"],
                )
        self.assertEqual(len(sent_msgs), 1)
        self.assertEqual(sent_msgs[0]["To"], "elena.gardener@example.org")
        self.assertIn("USDA Hardiness Zone Filter", sent_msgs[0].get_body(preferencelist=("plain",)).get_content())

    def test_feedback_heuristic_triage_and_minimal_ui_contract(self) -> None:
        t_praise = server.heuristic_triage_feedback("Love the Parchment color scheme, looks clean and warm!")
        self.assertEqual(t_praise["sentiment"], "praise")
        self.assertEqual(t_praise["category"], "design_ui")

        t_issue = server.heuristic_triage_feedback("The cover photo looks cut off and broken on mobile")
        self.assertEqual(t_issue["sentiment"], "issue")

        t_grp = server.heuristic_triage_feedback("Could we pair conifer books by specialty cluster?")
        self.assertEqual(t_grp["sentiment"], "suggestion")
        self.assertEqual(t_grp["category"], "groupings")

        # Verify index.html feedback panel has Reviewer Name, Contact Email, Feedback, and ZERO <select> dropdowns
        idx_path = Path(__file__).resolve().parent / "index.html"
        html = idx_path.read_text(encoding="utf-8")
        panel_start = html.index('id="feedbackPanel"')
        panel_end = html.index('id="feedbackCallout"')
        panel_html = html[panel_start:panel_end]
        self.assertIn('id="fbName"', panel_html)
        self.assertIn('id="fbEmail"', panel_html)
        self.assertIn('id="fbMessage"', panel_html)
        self.assertNotIn("<select", panel_html)
        self.assertIn('data-theme="parchment"', html)
        for token in ('id="btnOpenCamera"', 'id="cameraStage"', 'id="uploadAutoAlign"', 'id="btnRealignBook"'):
            self.assertIn(token, html)

    def test_book_photo_background_trim_and_square_alignment(self) -> None:
        ffmpeg = shutil.which("ffmpeg")
        magick = shutil.which("magick") or shutil.which("convert")
        if not (ffmpeg or magick):
            self.skipTest("Neither ffmpeg nor ImageMagick installed for perspective warp test")

        # 1. Generate synthetic 640x480 image: warm wood-like background with a tilted, off-center green book rectangle
        if ffmpeg:
            src_tilted = subprocess.check_output(
                [
                    ffmpeg, "-hide_banner", "-loglevel", "error",
                    "-f", "lavfi", "-i",
                    "color=c=#8b6f4e:s=640x480:d=1,"
                    "drawbox=x=180:y=80:w=220:h=300:c=#1d5e3c:t=fill,"
                    "drawbox=x=200:y=105:w=180:h=50:c=#f5efe2:t=fill,"
                    "rotate=angle=0.14:fillcolor=#8b6f4e",
                    "-frames:v", "1", "-pix_fmt", "yuvj420p", "-f", "image2pipe", "-vcodec", "mjpeg", "-",
                ]
            )
            # Landscape 480x360 image with a 90-deg sideways book (book top edge on RIGHT -> RED corner at top-right)
            src_sideways = subprocess.check_output(
                [
                    ffmpeg, "-hide_banner", "-loglevel", "error",
                    "-f", "lavfi", "-i",
                    "color=c=#666666:s=480x360:d=1,"
                    "drawbox=x=100:y=40:w=320:h=260:c=#eeeeee:t=fill,"
                    "drawbox=x=340:y=40:w=80:h=80:c=red:t=fill,"
                    "drawbox=x=340:y=220:w=80:h=80:c=green:t=fill,"
                    "drawbox=x=100:y=40:w=80:h=80:c=blue:t=fill,"
                    "drawbox=x=100:y=220:w=80:h=80:c=yellow:t=fill",
                    "-frames:v", "1", "-pix_fmt", "yuvj420p", "-f", "image2pipe", "-vcodec", "mjpeg", "-",
                ]
            )
        else:
            src_tilted = subprocess.check_output(
                [
                    magick, "-size", "640x480", "xc:#8b6f4e",
                    "-fill", "#1d5e3c", "-draw", "rectangle 180,80 400,380",
                    "-fill", "#f5efe2", "-draw", "rectangle 200,105 380,155",
                    "-background", "#8b6f4e", "-rotate", "8", "-gravity", "center", "-extent", "640x480",
                    "-interlace", "none", "jpeg:-",
                ]
            )
            src_sideways = subprocess.check_output(
                [
                    magick, "-size", "480x360", "xc:#666666",
                    "-fill", "#eeeeee", "-draw", "rectangle 100,40 420,300",
                    "-fill", "red", "-draw", "rectangle 340,40 420,120",
                    "-fill", "lime", "-draw", "rectangle 340,220 420,300",
                    "-fill", "blue", "-draw", "rectangle 100,40 180,120",
                    "-fill", "yellow", "-draw", "rectangle 100,220 180,300",
                    "-interlace", "none", "jpeg:-",
                ]
            )

        # Part A: Local CV fallback (GEMINI_API_KEY unset) trims background, squares tilt, preserves _orig.jpg & supports revert
        with mock.patch.dict(os.environ, {"GEMINI_API_KEY": ""}):
            ph = server.store_photo_bytes(src_tilted, auto_align=True)
        self.assertEqual(ph["align_status"], "aligned")
        self.assertTrue((server.photos_dir() / f"{ph['id']}_orig.jpg").exists())
        w_al, h_al, comps, is_base = server.parse_jpeg_info(ph["full_bytes"])
        self.assertEqual(comps, 3)
        self.assertTrue(is_base)
        self.assertLess(w_al * h_al, 640 * 480)
        self.assertGreater(h_al, w_al)  # Upright rectangular book proportions preserved

        # Insert into DB and test cache-busted ?v= URL and revert -> restore 640x480 original
        bk_id = self._insert_sample_books()[0]
        with server.DB_LOCK:
            conn = server.get_db()
            try:
                conn.execute(
                    """
                    INSERT INTO book_photos (
                        id, book_id, gphoto_media_id, source_url, file_name, thumb_name,
                        width, height, photo_role, sort_order, captured_ts_ms, sha256, align_status, created_at
                    ) VALUES (?, ?, NULL, '', ?, ?, ?, ?, 'cover', 5, 0, ?, ?, ?)
                    """,
                    (ph["id"], bk_id, ph["file_name"], ph["thumb_name"], ph["width"], ph["height"], ph["sha256"], ph["align_status"], server.now_iso()),
                )
                conn.commit()
            finally:
                conn.close()

        cat_before = server.get_full_catalog()
        p_before = [p for p in [b for b in cat_before["books"] if b["id"] == bk_id][0]["photos"] if p["id"] == ph["id"]][0]
        self.assertEqual(p_before["align_status"], "aligned")
        self.assertTrue(p_before["has_original"])
        self.assertIn("?v=", p_before["url"])
        self.assertIn("thumb=1&v=", p_before["thumb_url"])

        rev = server.realign_stored_photo(ph["id"], mode="revert")
        self.assertEqual(rev["align_status"], "original")
        self.assertEqual((rev["width"], rev["height"]), (640, 480))
        self.assertNotEqual(rev["sha256"], ph["sha256"])

        cat_after = server.get_full_catalog()
        p_after = [p for p in [b for b in cat_after["books"] if b["id"] == bk_id][0]["photos"] if p["id"] == ph["id"]][0]
        self.assertNotEqual(p_after["url"], p_before["url"])

        # Part B: Mocked Gemini Vision 4-corner + sideways book_top_edge_in_photo='right' cyclic-shift rectification
        fake_geom = {
            "book_detected": True,
            "confidence": 0.99,
            "book_top_edge_in_photo": "right",
            "image_top_left": {"x": 208, "y": 111},
            "image_top_right": {"x": 875, "y": 111},
            "image_bottom_right": {"x": 875, "y": 833},
            "image_bottom_left": {"x": 208, "y": 833},
        }
        with mock.patch.dict(os.environ, {"GEMINI_API_KEY": "fake-key"}), \
             mock.patch.object(server, "_call_gemini_json", return_value=(fake_geom, "models/gemini-3-flash-preview")):
            ph_rot = server.store_photo_bytes(src_sideways, auto_align=True)

        self.assertEqual(ph_rot["align_status"], "aligned")
        self.assertEqual(ph_rot["align_meta"].get("top_edge"), "right")
        rw, rh, r_comps, r_base = server.parse_jpeg_info(ph_rot["full_bytes"])
        self.assertEqual(r_comps, 3)
        self.assertTrue(r_base)
        # Landscape 320x260 sideways book rotated 90 deg CCW becomes portrait (width ~260, height ~320 -> rh > rw)
        self.assertGreater(rh, rw)
        # Verify sideways image_top_right (RED) landed at upright TOP-LEFT of rectified output!
        dec = server._decode_small_rgb24(ph_rot["full_bytes"], max_dim=120)
        self.assertIsNotNone(dec)
        sw, sh, rgb = dec
        off_tl = (10 * sw + 10) * 3
        r_tl, g_tl, b_tl = rgb[off_tl], rgb[off_tl + 1], rgb[off_tl + 2]
        self.assertGreater(r_tl, 180)
        self.assertLess(g_tl, 80)
        self.assertLess(b_tl, 80)

    def test_mobile_qr_quicksnap_session_and_svg_qr_decode(self) -> None:
        test_url = "https://catalog.example.org/snap?sid=sn_a1b2c3d4e5&group=Greenhouse"
        mat = server.qr_matrix(test_url)
        sz = len(mat)
        self.assertGreaterEqual(sz, 21)
        svg = server.build_qr_svg(test_url)
        self.assertTrue(svg.startswith("<svg"))
        self.assertIn("<path d=", svg)

        # Verify pure-Python QR matrix decodes byte-for-byte via zbarimg when installed
        zbar = shutil.which("zbarimg")
        ffmpeg = shutil.which("ffmpeg")
        if zbar and ffmpeg:
            qz = 4
            scale = 6
            w = (sz + 2 * qz) * scale
            rgb = bytearray([255] * (w * w * 3))
            for r in range(sz):
                for c in range(sz):
                    if mat[r][c]:
                        for dy in range(scale):
                            for dx in range(scale):
                                off = (((r + qz) * scale + dy) * w + ((c + qz) * scale + dx)) * 3
                                rgb[off : off + 3] = b"\x00\x00\x00"
            png = subprocess.run(
                [
                    ffmpeg, "-hide_banner", "-loglevel", "error",
                    "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{w}x{w}", "-i", "pipe:0",
                    "-f", "image2pipe", "-vcodec", "png", "pipe:1",
                ],
                input=bytes(rgb), stdout=subprocess.PIPE, check=True,
            ).stdout
            decoded = subprocess.run(
                [zbar, "--quiet", "--raw", "-"],
                input=png, stdout=subprocess.PIPE, check=True,
            ).stdout.decode("utf-8").strip()
            self.assertEqual(decoded, test_url)

        # Session lifecycle, heartbeat, live book recording, and optional SNAP_PIN
        sess = server.get_or_create_snap_session(origin="https://catalog.example.org", custom_group="Greenhouse")
        sid = sess["sid"]
        self.assertTrue(sid.startswith("sn_"))
        self.assertIn(f"/snap?sid={sid}", sess["snap_url"])
        self.assertIn("group=Greenhouse", sess["snap_url"])
        self.assertFalse(sess["phone_connected"])

        hb = server.update_snap_session_heartbeat(sid=sid, origin="https://catalog.example.org", uploading_count=2, phone_label="iPhone")
        self.assertTrue(hb["phone_connected"])
        self.assertEqual(hb["phone_label"], "iPhone")
        self.assertEqual(hb["uploading_count"], 2)

        server.record_snap_session_books(
            sid,
            [{"book_id": "bk_9999999999", "title": "Dirr's Hardy Trees", "primary_specialty": "Arboriculture & Woody Plants", "isbn_13": "9781604692259", "thumb_url": "/api/photos/ph_1?thumb=1&v=abc"}],
            origin="https://catalog.example.org",
        )
        sess2 = server.get_or_create_snap_session(sid=sid, origin="https://catalog.example.org")
        self.assertEqual(len(sess2["books_created"]), 1)
        self.assertEqual(sess2["books_created"][0]["title"], "Dirr's Hardy Trees")

        with mock.patch.dict(os.environ, {"SNAP_PIN": ""}):
            self.assertTrue(server.verify_snap_pin(""))
        with mock.patch.dict(os.environ, {"SNAP_PIN": "4829"}):
            self.assertFalse(server.verify_snap_pin("0000"))
            self.assertTrue(server.verify_snap_pin("4829"))

        # UI contracts on snap.html and index.html
        base_dir = Path(__file__).resolve().parent
        snap_html = (base_dir / "snap.html").read_text(encoding="utf-8")
        self.assertIn('data-theme="parchment"', snap_html)
        for token in (
            'id="stagedStrip"',
            'id="rollBatchInput"',
            'id="snapAutoAlign"',
            'id="snapRapidMode"',
            'id="btnQueueStagedBook"',
            'id="recoveryBanner"',
            'id="btnRetryAllFailed"',
            'id="btnClearDoneJobs"',
            'client_job_id',
            'pbc_snap_queue_v1',
            'checkServerReceipt',
            'MAX_AUTO_RETRIES',
        ):
            self.assertIn(token, snap_html)
        idx_html = (base_dir / "index.html").read_text(encoding="utf-8")
        for token in (
            'id="btnPhoneSnap"',
            'id="qrSnapModal"',
            'id="qrSvgBox"',
            'id="filterDuplicates"',
            'id="isbnDupWarning"',
            'badge-float dup',
            'mergeDuplicateBook',
        ):
            self.assertIn(token, idx_html)
        panel_html = idx_html[idx_html.index('id="feedbackPanel"') : idx_html.index('id="feedbackCallout"')]
        self.assertNotIn("<select", panel_html)

    def test_sqlite_wal_indexes_and_concurrent_reads_writes(self) -> None:
        conn = server.get_db(read_only=True)
        try:
            mode = str(conn.execute("PRAGMA journal_mode;").fetchone()[0]).lower()
            self.assertEqual(mode, "wal")
            busy = int(conn.execute("PRAGMA busy_timeout;").fetchone()[0])
            self.assertGreaterEqual(busy, 15000)
            fk = int(conn.execute("PRAGMA foreign_keys;").fetchone()[0])
            self.assertEqual(fk, 1)
            indexes = {
                str(r["name"])
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='index'").fetchall()
            }
            for expected_idx in (
                "idx_books_created",
                "idx_books_isbn13",
                "idx_books_isbn10",
                "idx_books_title_nocase",
                "idx_books_specialty_role",
                "idx_book_photos_sha256",
                "idx_book_annotations_pinned",
                "idx_pairings_score",
                "idx_seen_album_status",
                "idx_snap_receipts_created",
            ):
                self.assertIn(expected_idx, indexes)
        finally:
            conn.close()

        self._insert_sample_books()
        errors: list[Exception] = []

        def writer(worker_id: int) -> None:
            try:
                for i in range(8):
                    with server.db_write_transaction() as wconn:
                        wconn.execute(
                            "INSERT INTO activity_logs (ts, level, msg) VALUES (?, 'info', ?)",
                            (server.now_iso(), f"worker-{worker_id}-iter-{i}"),
                        )
            except Exception as exc:
                errors.append(exc)

        def reader() -> None:
            try:
                for _ in range(10):
                    cat = server.get_full_catalog()
                    self.assertGreaterEqual(len(cat["books"]), 3)
            except Exception as exc:
                errors.append(exc)

        threads = [
            threading.Thread(target=writer, args=(1,)),
            threading.Thread(target=writer, args=(2,)),
            threading.Thread(target=reader),
            threading.Thread(target=reader),
        ]
        for t in threads:
            t.start()
        for t in threads:
            t.join(timeout=15)
        self.assertEqual(errors, [])

    def test_duplicate_isbn_and_fuzzy_title_detection(self) -> None:
        b1, b2, _b3 = self._insert_sample_books()

        # 1. Exact ISBN-13 match
        m_i13 = server.find_duplicate_books(isbn_13="978-0-88192-932-4")
        self.assertEqual(len(m_i13), 1)
        self.assertEqual(m_i13[0]["book_id"], b2)
        self.assertEqual(m_i13[0]["match_type"], "exact_isbn")
        self.assertEqual(m_i13[0]["severity"], "high")
        self.assertEqual(m_i13[0]["similarity"], 1.0)

        # 2. Cross-format ISBN-10 input matches stored ISBN-13 record
        m_i10 = server.find_duplicate_books(isbn_10="0-88192-932-8")
        self.assertEqual(len(m_i10), 1)
        self.assertEqual(m_i10[0]["book_id"], b2)
        self.assertEqual(m_i10[0]["match_type"], "exact_isbn")

        # 3. Fuzzy title match with leading article + punctuation + author surname boost
        m_fuzzy = server.find_duplicate_books(
            title="The Manual of Woody Landscape Plant (6th Ed.)",
            authors=["Michael Dirr"],
        )
        self.assertTrue(any(m["book_id"] == b1 for m in m_fuzzy))
        hit = next(m for m in m_fuzzy if m["book_id"] == b1)
        self.assertEqual(hit["match_type"], "fuzzy_title")
        self.assertGreaterEqual(hit["similarity"], 0.80)

        # 4. Exclude self returns empty
        self.assertEqual(server.find_duplicate_books(isbn_13="9780881929324", exclude_book_id=b2), [])

        # 5. Unrelated title returns no false positives
        self.assertEqual(server.find_duplicate_books(title="Principles of Quantum Electrodynamics"), [])

        # 6. Insert a near-duplicate record and verify full-catalog scan flags both books
        ts = server.now_iso()
        with server.db_write_transaction() as conn:
            conn.execute(
                """
                INSERT INTO books (
                    id, title, subtitle, authors_json, isbn_13, isbn_10, created_at, updated_at
                ) VALUES ('bk_dup0000001', 'Japanese Maples: 4th Edition', '', '["J. D. Vertrees"]', '9780881929324', '', ?, ?)
                """,
                (ts, ts),
            )
        cat = server.get_full_catalog()
        self.assertGreaterEqual(cat["stats"]["duplicate_pair_count"], 1)
        self.assertGreaterEqual(cat["stats"]["possible_duplicate_books"], 2)
        b2_obj = next(b for b in cat["books"] if b["id"] == b2)
        self.assertTrue(any(d["book_id"] == "bk_dup0000001" for d in b2_obj["possible_duplicates"]))

    def test_http_endpoints_duplicates_and_snap_idempotent_retry(self) -> None:
        self._insert_sample_books()
        srv = server.ThreadingHTTPServer(("127.0.0.1", 0), server.HLibHandler)
        port = srv.server_address[1]
        t = threading.Thread(target=srv.serve_forever, daemon=True)
        t.start()

        def req_json(method: str, path: str, body: dict | None = None, extra_headers: dict | None = None) -> tuple[int, dict]:
            data = json.dumps(body).encode("utf-8") if body is not None else None
            headers = {"Content-Type": "application/json"} if data is not None else {}
            if extra_headers:
                headers.update(extra_headers)
            r = urllib.request.Request(f"http://127.0.0.1:{port}{path}", data=data, headers=headers, method=method)
            try:
                with urllib.request.urlopen(r, timeout=10) as resp:
                    return resp.status, json.loads(resp.read().decode("utf-8"))
            except urllib.error.HTTPError as err:
                with err:
                    return err.code, json.loads(err.read().decode("utf-8"))

        try:
            # 1. /api/health reports version & WAL mode
            code, health = req_json("GET", "/api/health")
            self.assertEqual(code, 200)
            self.assertTrue(health["ok"])
            self.assertEqual(health["version"], server.VERSION)
            self.assertEqual(health["wal_mode"], "wal")

            # 2. GET /api/books/duplicates candidate query & POST /api/books/duplicates/check
            code, d_isbn = req_json("GET", "/api/books/duplicates?q=9780881929324")
            self.assertEqual(code, 200)
            self.assertTrue(d_isbn["has_duplicates"])
            self.assertEqual(d_isbn["matches"][0]["match_type"], "exact_isbn")

            code, d_post = req_json(
                "POST",
                "/api/books/duplicates/check",
                {"title": "Teaming with Microbes", "authors": ["Jeff Lowenfels"]},
            )
            self.assertEqual(code, 200)
            self.assertTrue(d_post["has_duplicates"])
            self.assertEqual(d_post["matches"][0]["match_type"], "exact_title")

            # Malformed / non-finite thresholds fall back cleanly instead of returning 400/500
            for bad_thresh in ("abc", "nan", "inf", "-inf"):
                tc, td = req_json("GET", f"/api/books/duplicates?threshold={bad_thresh}")
                self.assertEqual(tc, 200)
                self.assertTrue(td["ok"])
                self.assertEqual(td["mode"], "catalog")
                tc2, td2 = req_json("GET", f"/api/books/duplicates?title=Japanese+Maples&threshold={bad_thresh}")
                self.assertEqual(tc2, 200)
                self.assertTrue(td2["has_duplicates"])

            # 3. /api/books/upload idempotent retry replay via client_job_id (no duplicate books!)
            jpeg_b64 = base64.b64encode(make_minimal_baseline_jpeg()).decode("ascii")
            data_url = f"data:image/jpeg;base64,{jpeg_b64}"
            fake_ai = {
                "title": "Japanese Maples",
                "authors": ["J. D. Vertrees"],
                "isbn_13": "9780881929324",
                "primary_specialty": "Arboriculture & Woody Plants",
                "book_role": "Practical Manual",
                "default_description": "Test Japanese Maples copy.",
            }
            cjob = "cjob_retrytest_123456"
            with mock.patch.dict(os.environ, {"SNAP_PIN": "4829", "GEMINI_API_KEY": ""}), \
                 mock.patch.object(server, "analyze_book_photos_with_gemini", return_value=fake_ai), \
                 mock.patch.object(server, "enrich_bibliographic_metadata", side_effect=lambda rec: rec):
                # Wrong PIN rejected with 403
                bad_code, bad_res = req_json(
                    "POST",
                    "/api/books/upload",
                    {
                        "images": [{"filename": "a.jpg", "data_url": data_url}],
                        "source_type": "mobile_snap",
                        "pin": "0000",
                        "client_job_id": cjob,
                        "compact": True,
                    },
                )
                self.assertEqual(bad_code, 403)
                self.assertFalse(bad_res["ok"])

                # Valid upload creates 1 book & flags duplicate_warnings against existing ISBN
                c1, r1 = req_json(
                    "POST",
                    "/api/books/upload",
                    {
                        "images": [{"filename": "a.jpg", "data_url": data_url}],
                        "group_mode": "single_book",
                        "auto_align": False,
                        "source_type": "mobile_snap",
                        "pin": "4829",
                        "client_job_id": cjob,
                        "compact": True,
                    },
                )
                self.assertEqual(c1, 200)
                self.assertEqual(len(r1["created"]), 1)
                self.assertGreaterEqual(len(r1["created"][0]["duplicate_warnings"]), 1)
                first_book_id = r1["created"][0]["book_id"]

                # Simulated mobile network retry with same client_job_id replays receipt without creating a 2nd book!
                c2, r2 = req_json(
                    "POST",
                    "/api/books/upload",
                    {
                        "images": [{"filename": "a.jpg", "data_url": data_url}],
                        "group_mode": "single_book",
                        "auto_align": False,
                        "source_type": "mobile_snap",
                        "pin": "4829",
                        "client_job_id": cjob,
                        "compact": True,
                    },
                )
                self.assertEqual(c2, 200)
                self.assertTrue(r2.get("idempotent_replay"))
                self.assertEqual(r2["created"][0]["book_id"], first_book_id)

                # Receipt recovery probe MUST enforce SNAP_PIN when configured!
                rc_no_pin, rrec_no_pin = req_json("GET", f"/api/snap/receipt?client_job_id={cjob}")
                self.assertEqual(rc_no_pin, 403)
                self.assertFalse(rrec_no_pin["ok"])

                rc, rrec = req_json("GET", f"/api/snap/receipt?client_job_id={cjob}", extra_headers={"X-Snap-Pin": "4829"})
                self.assertEqual(rc, 200)
                self.assertTrue(rrec["found"])
                self.assertEqual(rrec["receipt"]["created"][0]["book_id"], first_book_id)

                # Concurrent overlapping upload with the SAME client_job_id deduplicates via in-flight lock
                overlap_job = "cjob_overlap_987654"
                slow_started = threading.Event()
                allow_finish = threading.Event()
                call_count = {"n": 0}

                def slow_ai(_jpegs):
                    call_count["n"] += 1
                    slow_started.set()
                    allow_finish.wait(timeout=5.0)
                    return dict(fake_ai, title="Slow Concurrent Book", isbn_13="")

                res_pair: list[tuple[int, dict]] = []
                with mock.patch.object(server, "analyze_book_photos_with_gemini", side_effect=slow_ai):
                    payload_ov = {
                        "images": [{"filename": "ov.jpg", "data_url": data_url}],
                        "group_mode": "single_book",
                        "auto_align": False,
                        "source_type": "mobile_snap",
                        "pin": "4829",
                        "client_job_id": overlap_job,
                        "compact": True,
                    }
                    t_a = threading.Thread(target=lambda: res_pair.append(req_json("POST", "/api/books/upload", payload_ov)))
                    t_a.start()
                    self.assertTrue(slow_started.wait(timeout=5.0))
                    t_b = threading.Thread(target=lambda: res_pair.append(req_json("POST", "/api/books/upload", payload_ov)))
                    t_b.start()
                    allow_finish.set()
                    t_a.join(timeout=10.0)
                    t_b.join(timeout=10.0)
                self.assertEqual(call_count["n"], 1)
                self.assertEqual(len(res_pair), 2)
                self.assertEqual(res_pair[0][1]["created"][0]["book_id"], res_pair[1][1]["created"][0]["book_id"])

            # Confirm total books is 5 (3 initial + 1 first upload + 1 concurrent overlap upload)
            self.assertEqual(len(server.get_full_catalog()["books"]), 5)

            # 4. Malformed upload entry returns clean 400
            mc, mres = req_json("POST", "/api/books/upload", {"images": ["not-an-object"]})
            self.assertEqual(mc, 400)
            self.assertFalse(mres["ok"])
        finally:
            srv.shutdown()
            srv.server_close()

    def test_vault_doctor_cli_and_api_health(self) -> None:
        self._insert_sample_books()
        script = Path(server.__file__).resolve()

        # 1. Healthy vault via run_vault_doctor() & CLI --doctor --json (even with bad PORT env)
        rep = server.run_vault_doctor(self.tmpdir)
        self.assertTrue(rep["ok"])
        self.assertEqual(rep["status"], "ok")
        self.assertTrue(rep["quick_check"]["ok"])
        self.assertEqual(rep["wal_mode"], "wal")
        self.assertGreater(rep["db_bytes"], 0)
        self.assertGreaterEqual(rep["snapshot_count"], 1)
        self.assertEqual(rep["book_count"], 3)
        self.assertEqual(rep["photos"]["missing_count"], 0)
        self.assertEqual(rep["photos"]["orphaned_count"], 0)
        self.assertEqual(rep["duplicate_candidate_count"], 0)

        env = dict(os.environ, PORT="not_a_port")
        proc = subprocess.run(
            [sys.executable, str(script), "--data-dir", str(self.tmpdir), "--doctor", "--json"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            env=env,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        cli_rep = json.loads(proc.stdout)
        self.assertTrue(cli_rep["ok"])
        self.assertTrue(cli_rep["quick_check"]["ok"])
        self.assertEqual(cli_rep["book_count"], 3)

        # Human-readable --doctor exits 0
        proc_txt = subprocess.run(
            [sys.executable, str(script), "--data-dir", str(self.tmpdir), "--doctor"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            check=False,
        )
        self.assertEqual(proc_txt.returncode, 0, proc_txt.stderr)
        self.assertIn("Vault Doctor", proc_txt.stdout)

        # 2. Strictly read-only on non-existent --data-dir (must NOT create directory or DB)
        missing_dir = self.tmpdir / "never_create_me"
        proc_miss = subprocess.run(
            [sys.executable, str(script), "--data-dir", str(missing_dir), "--doctor", "--json"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            check=False,
        )
        self.assertEqual(proc_miss.returncode, 1)
        self.assertFalse(missing_dir.exists())
        miss_rep = json.loads(proc_miss.stdout)
        self.assertFalse(miss_rep["ok"])
        self.assertFalse(miss_rep["storage"]["db_exists"])

        # 3. Corrupt SQLite file reports quick_check failure cleanly (exit 1, valid JSON)
        corrupt_dir = self.tmpdir / "corrupt_vault"
        corrupt_dir.mkdir(parents=True, exist_ok=True)
        (corrupt_dir / "catalog.db").write_bytes(b"NOT A VALID SQLITE DATABASE FILE" * 16)
        proc_corrupt = subprocess.run(
            [sys.executable, str(script), "--data-dir", str(corrupt_dir), "--doctor", "--json"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            check=False,
        )
        self.assertEqual(proc_corrupt.returncode, 1)
        corrupt_rep = json.loads(proc_corrupt.stdout)
        self.assertFalse(corrupt_rep["ok"])
        self.assertFalse(corrupt_rep["quick_check"]["ok"])

        # 4. Orphaned photo file + duplicate candidate -> status="warn", ok=True
        orphan = self.tmpdir / "photos" / "ph_stray_orphan.jpg"
        orphan.write_bytes(make_minimal_baseline_jpeg())
        ts = server.now_iso()
        with server.DB_LOCK:
            conn = server.get_db()
            try:
                conn.execute(
                    """
                    INSERT INTO books (id, title, authors_json, isbn_13, created_at, updated_at)
                    VALUES ('bk_dup_doc', 'Japanese Maples', '["J. D. Vertrees"]', '9780881929324', ?, ?)
                    """,
                    (ts, ts),
                )
                conn.commit()
            finally:
                conn.close()

        rep_warn = server.run_vault_doctor(self.tmpdir)
        self.assertTrue(rep_warn["ok"])
        self.assertEqual(rep_warn["status"], "warn")
        self.assertEqual(rep_warn["photos"]["orphaned_count"], 1)
        self.assertIn("ph_stray_orphan.jpg", rep_warn["photos"]["orphaned_files"])
        self.assertGreaterEqual(rep_warn["duplicate_candidate_count"], 1)

        # 5. Live GET /api/health returns full diagnostics without leaking host data_dir, and 503 when photo is missing
        srv = server.ThreadingHTTPServer(("127.0.0.1", 0), server.HLibHandler)
        port = srv.server_address[1]
        th = threading.Thread(target=srv.serve_forever, daemon=True)
        th.start()
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/health", timeout=5) as resp:
                self.assertEqual(resp.status, 200)
                h_ok = json.loads(resp.read().decode("utf-8"))
            self.assertTrue(h_ok["ok"])
            self.assertTrue(h_ok["quick_check"]["ok"])
            self.assertNotIn("data_dir", h_ok["storage"])
            self.assertEqual(h_ok["photos"]["orphaned_count"], 1)
            self.assertGreaterEqual(h_ok["duplicate_candidate_count"], 1)

            # Delete one referenced photo file -> GET /api/health returns 503 with missing_count >= 1
            cat = server.get_full_catalog()
            victim_book = next(b for b in cat["books"] if b["photos"])
            victim_name = victim_book["photos"][0]["file_name"]
            (self.tmpdir / "photos" / victim_name).unlink()
            with self.assertRaises(urllib.error.HTTPError) as err_cm:
                urllib.request.urlopen(f"http://127.0.0.1:{port}/api/health", timeout=5)
            try:
                self.assertEqual(err_cm.exception.code, 503)
                h_bad = json.loads(err_cm.exception.read().decode("utf-8"))
            finally:
                err_cm.exception.close()
            self.assertFalse(h_bad["ok"])
            self.assertEqual(h_bad["status"], "error")
            self.assertGreaterEqual(h_bad["photos"]["missing_count"], 1)
        finally:
            srv.shutdown()
            srv.server_close()

        # 6. Cycle 2 regressions: corrupt snapshot SQLite, symlinked photo escape, include_paths=False OSError scrubbing, conflicting flags
        # a) Corrupt snapshot SQLite (valid manifest.json + garbage catalog.sqlite) flagged as corrupt, NOT valid
        bad_snap = self.tmpdir / "snapshots" / "snap_20261230_000000_corrupt"
        bad_snap.mkdir(parents=True, exist_ok=True)
        (bad_snap / "manifest.json").write_text(json.dumps({"id": bad_snap.name, "created_at": ts}), encoding="utf-8")
        (bad_snap / "catalog.sqlite").write_bytes(b"NOT A SQLITE DB" * 20)
        rep_snap = server.run_vault_doctor(self.tmpdir)
        self.assertGreaterEqual(rep_snap["snapshots"]["corrupt_count"], 1)
        self.assertIn(bad_snap.name, rep_snap["snapshots"]["corrupt_dirs"])
        self.assertEqual(rep_snap["snapshots"]["count"], 1)  # only baseline is valid

        # b) Symlinked photo escaping photos/ rejected
        symlink_vault = self.tmpdir / "symlink_vault"
        orig_dir = server.DATA_DIR
        try:
            server.DATA_DIR = symlink_vault
            server.init_db()
            ext_target = self.tmpdir / "outside_secret.txt"
            ext_target.write_text("do not serve", encoding="utf-8")
            (symlink_vault / "photos" / "ph_escape.jpg").symlink_to(ext_target)
            with server.DB_LOCK:
                c = server.get_db()
                try:
                    c.execute(
                        "INSERT INTO books (id, title, created_at, updated_at) VALUES ('bk_sym', 'Symlink Test', ?, ?)",
                        (ts, ts),
                    )
                    c.execute(
                        """
                        INSERT INTO book_photos (id, book_id, file_name, thumb_name, created_at)
                        VALUES ('ph_escape', 'bk_sym', 'ph_escape.jpg', '', ?)
                        """,
                        (ts,),
                    )
                    c.commit()
                finally:
                    c.close()
            rep_sym = server.run_vault_doctor(symlink_vault)
            self.assertFalse(rep_sym["ok"])
            self.assertGreaterEqual(rep_sym["photos"]["missing_count"], 1)

            # c) include_paths=False scrubs host path from OSError (chmod 000 photos/)
            pdir_perm = symlink_vault / "photos"
            pdir_perm.chmod(0o000)
            try:
                rep_perm = server.run_vault_doctor(symlink_vault, include_paths=False)
                serialized = json.dumps(rep_perm)
                self.assertNotIn(str(symlink_vault), serialized)
            finally:
                pdir_perm.chmod(0o755)
        finally:
            server.DATA_DIR = orig_dir

        # d) Conflicting --doctor + mutating flags rejected with exit 2
        for bad_args in (["--doctor", "--realign-existing"], ["--doctor", "--log-change-title", "Nope"]):
            proc_conf = subprocess.run(
                [sys.executable, str(script), "--data-dir", str(self.tmpdir), *bad_args],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                check=False,
            )
            self.assertEqual(proc_conf.returncode, 2)

    def test_scholarly_citation_exports_bibtex_and_csl_json(self) -> None:
        self._insert_sample_books()
        ts = server.now_iso()
        with server.DB_LOCK:
            conn = server.get_db()
            try:
                # Special-characters stress book + duplicate citekey sibling + private emails to verify scrubbing
                conn.execute(
                    """
                    INSERT INTO books (
                        id, title, subtitle, authors_json, contributors_json, isbn_13, publisher,
                        publication_year, edition, page_count, language, lc_classification,
                        default_description, primary_specialty, book_role, plant_taxa_json, key_topics_json,
                        created_at, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        "bk_0000000004",
                        r"Cacti & Succulents: 100% {Hardy} #1 $50_Guide \ ^ ~",
                        "Cold-Frame Trials",
                        json.dumps(["Jane O'Connor", "Royal Botanic Gardens, Kew", "John Smith Jr."]),
                        json.dumps(["Editorial Committee"]),
                        "9780123456786",
                        "Timber & Press_Co",
                        2024,
                        "2nd Ed.",
                        312,
                        "en",
                        "SB438",
                        "Field notes on hardy cacti. Contact curator.private@example.org for seeds.",
                        "Orchids, Succulents & Tropicals",
                        "Scientific / Academic",
                        json.dumps(["Opuntia", "Agave"]),
                        json.dumps(["cold hardiness", "grit mix"]),
                        ts,
                        ts,
                    ),
                )
                # Colliding citekey book (same first author surname, year, and title lead word)
                conn.execute(
                    """
                    INSERT INTO books (
                        id, title, authors_json, publication_year, default_description, created_at, updated_at
                    ) VALUES ('bk_0000000005', 'Japanese Maples Revised', '["J. D. Vertrees"]', 2009, 'Companion edition.', ?, ?)
                    """,
                    (ts, ts),
                )
                # Private reviewer feedback with secret contact_email must NEVER leak into citation exports
                conn.execute(
                    """
                    INSERT INTO reviewer_feedback (
                        id, reviewer_name, contact_email, category, sentiment, book_id, book_title, message, created_at
                    ) VALUES ('fb_deadbeef01', 'Private Reviewer', 'secret.reviewer@private-vault.test', 'catalog_data', 'suggestion', 'bk_0000000001', 'Manual of Woody Landscape Plants', 'Fix edition typo', ?)
                    """,
                    (ts,),
                )
                conn.execute(
                    """
                    INSERT INTO book_annotations (id, book_id, note_type, content, author_label, is_pinned, created_at, updated_at)
                    VALUES ('an_0000000002', 'bk_0000000004', 'provenance', 'Loaned from friend.email@private-vault.test in 2025.', 'Curator', 1, ?, ?)
                    """,
                    (ts, ts),
                )
                conn.commit()
            finally:
                conn.close()

        srv = server.ThreadingHTTPServer(("127.0.0.1", 0), server.HLibHandler)
        port = srv.server_address[1]
        th = threading.Thread(target=srv.serve_forever, daemon=True)
        th.start()
        try:
            # 1. GET /api/export/bibtex
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/export/bibtex", timeout=5) as resp:
                self.assertEqual(resp.status, 200)
                self.assertIn("x-bibtex", resp.headers.get("Content-Type", "").lower())
                self.assertIn(".bib", resp.headers.get("Content-Disposition", ""))
                bib_text = resp.read().decode("utf-8")

            citekeys = re.findall(r"^@book\{([^,]+),", bib_text, flags=re.MULTILINE)
            self.assertEqual(len(citekeys), 5)
            self.assertEqual(len(set(citekeys)), 5)  # Strictly unique citekeys!
            # Proper LaTeX/BibTeX escaping verified
            self.assertIn(r"Cacti \& Succulents: 100\% \{Hardy\} \#1 \$50\_Guide \textbackslash{} \textasciicircum{} \textasciitilde{}: Cold-Frame Trials", bib_text)
            self.assertIn("{Royal Botanic Gardens, Kew}", bib_text)
            self.assertIn(" and ", bib_text)
            # Zero private email leakage
            self.assertNotIn("secret.reviewer@private-vault.test", bib_text)
            self.assertNotIn("curator.private@example.org", bib_text)
            self.assertNotIn("friend.email@private-vault.test", bib_text)
            self.assertIn("[redacted-email]", bib_text)

            # Verify balanced braces across entire BibTeX file
            depth = 0
            i = 0
            while i < len(bib_text):
                ch = bib_text[i]
                if ch == "\\" and i + 1 < len(bib_text) and bib_text[i + 1] in ("{", "}"):
                    i += 2
                    continue
                if ch == "{":
                    depth += 1
                elif ch == "}":
                    depth -= 1
                    self.assertGreaterEqual(depth, 0)
                i += 1
            self.assertEqual(depth, 0)

            # 2. GET /api/export/csl.json
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/export/csl.json", timeout=5) as resp:
                self.assertEqual(resp.status, 200)
                self.assertIn("csl+json", resp.headers.get("Content-Type", "").lower())
                self.assertIn(".csl.json", resp.headers.get("Content-Disposition", ""))
                csl_raw = resp.read().decode("utf-8")

            self.assertNotIn("secret.reviewer@private-vault.test", csl_raw)
            self.assertNotIn("curator.private@example.org", csl_raw)
            self.assertNotIn("friend.email@private-vault.test", csl_raw)
            csl_items = json.loads(csl_raw)
            self.assertIsInstance(csl_items, list)
            self.assertEqual(len(csl_items), 5)
            self.assertEqual(len({it["id"] for it in csl_items}), 5)
            cacti_item = next(it for it in csl_items if "Cacti & Succulents" in it["title"])
            self.assertEqual(cacti_item["type"], "book")
            self.assertEqual(cacti_item["issued"], {"date-parts": [[2024]]})
            self.assertEqual(cacti_item["ISBN"], "9780123456786")
            self.assertEqual(cacti_item["number-of-pages"], "312")
            self.assertEqual(cacti_item["call-number"], "SB438")
            self.assertIn({"literal": "Royal Botanic Gardens, Kew"}, cacti_item["author"])
            self.assertIn({"family": "Smith", "given": "John", "suffix": "Jr."}, cacti_item["author"])
            self.assertIn("[redacted-email]", cacti_item["abstract"])
            self.assertIn("[redacted-email]", cacti_item["note"])

            # 3. Filtered query & /api/export?format=... aliases
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/export/csl.json?q=Microbes", timeout=5) as resp:
                filt_csl = json.loads(resp.read().decode("utf-8"))
            self.assertEqual(len(filt_csl), 1)
            self.assertIn("Teaming with Microbes", filt_csl[0]["title"])

            with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/export?format=bibtex&q=Microbes", timeout=5) as resp:
                filt_bib = resp.read().decode("utf-8")
            self.assertEqual(len(re.findall(r"^@book\{", filt_bib, flags=re.MULTILINE)), 1)
        finally:
            srv.shutdown()
            srv.server_close()

        # 4. Cycle 2 regressions: note_type email scrubbing, email-only first author citekey,
        #    ampersand author bracing, and clean string-integer year/page coercion
        edge_cat = {
            "books": [
                {
                    "id": "bk_edge_1",
                    "title": "Alpine Flora",
                    "authors": ["alice@secret.org", "Jane Smith", "Bob & Carol"],
                    "publication_year": "2023",
                    "page_count": "150",
                    "annotations": [{"note_type": "owner@secret.org", "content": "Checked note."}],
                },
                {
                    "id": "bk_edge_2",
                    "title": "Meadow Grasses",
                    "authors": ["only.email@secret.org"],
                    "publication_year": "2024",
                },
            ]
        }
        edge_bib = server.build_bibtex_bytes(edge_cat).decode("utf-8")
        edge_csl_raw = server.build_csl_json_bytes(edge_cat).decode("utf-8")
        edge_csl = json.loads(edge_csl_raw)

        self.assertNotIn("owner@secret.org", edge_bib)
        self.assertNotIn("owner@secret.org", edge_csl_raw)
        self.assertNotIn("alice@secret.org", edge_bib)
        self.assertNotIn("alice@secret.org", edge_csl_raw)
        self.assertIn("@book{smith2023alpine,", edge_bib)
        self.assertIn("@book{anon2024meadow,", edge_bib)
        self.assertIn(r"{Bob \& Carol}", edge_bib)
        self.assertIn("year = {2023}", edge_bib)
        self.assertIn("pagetotal = {150}", edge_bib)
        self.assertEqual(edge_csl[0]["id"], "smith2023alpine")
        self.assertEqual(edge_csl[0]["issued"], {"date-parts": [[2023]]})
        self.assertEqual(edge_csl[0]["number-of-pages"], "150")
        self.assertNotIn("owner@secret.org", edge_csl[0]["note"])
        self.assertEqual(edge_csl[1]["id"], "anon2024meadow")


if __name__ == "__main__":
    unittest.main()

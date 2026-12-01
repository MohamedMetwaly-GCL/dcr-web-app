"""Unit tests for FIX-DRIVE-DOWNLOAD-01:
1. Exact Drive filenames & UTF-8/Arabic Content-Disposition (_safe_disposition, api_stream, api_folder_zip, api_view_info).
2. RBAC-gated POST /api/drive/bulk-zip (project/doc_type/download RBAC, Submit/Reply/NOC/Legacy, ZIP hierarchy,
   archive naming, MAX_ZIP_BYTES 413 guard, FILE_DOWNLOAD audit logging).
3. Frontend parity in html_render.py (updBulk + bulkDownload RBAC, _normalizeRowAttachments, /api/drive/bulk-zip,
   no raw drive.google.com/uc in bulkDownload, EN/AR i18n keys, and node --check on inline <script> blocks).
"""

import datetime
import io
import os
import re
import subprocess
import tempfile
import unittest
import zipfile
from unittest.mock import MagicMock, patch
from urllib.parse import quote

os.environ.setdefault("DATABASE_URL", "")
os.environ.setdefault("SECRET_KEY", "synthetic-test-secret-key-123456789012345678901234")
os.environ.setdefault("MAGIC_SECRET", "synthetic-test-magic-secret-only")
os.environ.setdefault("GEMINI_API_KEY", "synthetic-test-gemini-key-only")

import app as app_mod
import blueprints.drive_viewer as dv
import html_render
import i18n
from app import app


class _FakeMediaResp:
    def __init__(self, content=b"hello", status_code=200, headers=None):
        self.content = content
        self.status_code = status_code
        self.headers = headers or {"Content-Length": str(len(content))}

    def iter_content(self, chunk_size=65536):
        for i in range(0, len(self.content), chunk_size):
            yield self.content[i:i + chunk_size]


def _render_test_register(lang="en", editable=True, can_dl=True, can_drive=False, role="editor"):
    user = {
        "username": "dc_tester",
        "role": role,
        "can_download": can_dl,
        "can_view_drive_links": can_drive,
    }
    proj = {
        "id": "PEM-058",
        "name": "PEM-058 Cairo Festival City",
        "code": "PEM058",
        "workspace_id": "ENG",
        "data": {"code": "PEM058", "name": "PEM-058 Cairo Festival City"},
    }
    dts = [
        {"id": "DS", "project_id": "PEM-058", "code": "DS", "name": "Document Submittal", "sort_order": 0, "has_reply_cycle": True},
        {"id": "NOC", "project_id": "PEM-058", "code": "NOC", "name": "NOC Register", "sort_order": 1, "has_reply_cycle": False},
    ]
    with patch("html_render.can_edit", return_value=editable), \
         patch("html_render.is_project_admin", return_value=(role in ("admin", "superadmin"))), \
         patch("html_render.get_allowed_doc_type_filter", return_value=None), \
         patch("html_render.db.can_user_download", return_value=can_dl), \
         patch("html_render.db.can_user_view_drive_links", return_value=can_drive), \
         patch("html_render.db.get_doc_types", return_value=dts), \
         patch("html_render.db.get_logo", return_value=None), \
         patch("html_render.db.get_workspaces", return_value=[{"id": "ENG", "name": "Engineering"}]), \
         patch("html_render.db.get_user_workspaces", return_value=[{"id": "ENG", "name": "Engineering", "role": role}]), \
         app.test_request_context(f"/app?p=PEM-058&lang={lang}"):
        return html_render.render_register(user, proj, active_ws_id="ENG", lang=lang)


def _auth_patches(user):
    return (
        patch.object(app_mod, "current_user", return_value=user),
        patch("auth.current_user", return_value=user),
        patch("blueprints.drive_viewer.current_user", return_value=user),
    )


class TestDriveDownloadFilenames(unittest.TestCase):

    def test_01_safe_disposition_encodes_slashes_and_arabic_utf8(self):
        hdr = dv._safe_disposition("attachment", "A/B تقرير_2026.pdf")
        self.assertIn("filename*=UTF-8''" + quote("A/B تقرير_2026.pdf", safe=""), hdr)
        self.assertIn("%2F", hdr)
        self.assertNotIn("A/B", hdr.split("filename*=")[1])

    def test_02_api_stream_appends_pdf_for_google_workspace_exports(self):
        client = app.test_client()
        u = {"username": "dc_user", "role": "editor"}
        rec = {
            "_id": "rec-gdoc",
            "_project_id": "P1",
            "_dt_id": "DS",
            "docNo": "DS-001",
            "attachments": {
                "submission": {"file_id": "gdoc123", "file_name": "Method Statement"},
            },
        }

        def fake_get_file(token, fid, fields="", http=None):
            return {
                "id": "gdoc123",
                "name": "Method Statement / Rev 1",
                "mimeType": "application/vnd.google-apps.document",
                "size": 0,
                "parents": [],
                "trashed": False,
            }

        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer.drive_upload.get_file", side_effect=fake_get_file), \
             patch("blueprints.drive_viewer._drive_media", return_value=_FakeMediaResp(b"%PDF-1.4")), \
             patch("blueprints.drive_viewer.db.log_action"):
            resp = client.get("/api/drive/stream/rec-gdoc/submission/gdoc123?dl=1")
            self.assertEqual(resp.status_code, 200)
            cd = resp.headers.get("Content-Disposition", "")
            expected_enc = quote("Method Statement / Rev 1.pdf", safe="")
            self.assertIn(f"filename*=UTF-8''{expected_enc}", cd)

        # Should not double-append .pdf if name already ends with .PDF
        def fake_get_file_pdf(token, fid, fields="", http=None):
            return {
                "id": "gdoc123",
                "name": "Existing.PDF",
                "mimeType": "application/vnd.google-apps.spreadsheet",
                "size": 0,
                "parents": [],
                "trashed": False,
            }

        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer.drive_upload.get_file", side_effect=fake_get_file_pdf), \
             patch("blueprints.drive_viewer._drive_media", return_value=_FakeMediaResp(b"%PDF-1.4")), \
             patch("blueprints.drive_viewer.db.log_action"):
            resp = client.get("/api/drive/stream/rec-gdoc/submission/gdoc123?dl=1")
            self.assertEqual(resp.status_code, 200)
            cd = resp.headers.get("Content-Disposition", "")
            self.assertIn("Existing.PDF", cd)
            self.assertNotIn("Existing.PDF.pdf", cd)

    def test_03_api_folder_zip_fetches_real_drive_folder_name_for_legacy_arabic(self):
        client = app.test_client()
        u = {"username": "dc_user", "role": "editor"}
        rec = {
            "_id": "rec-leg-folder",
            "_project_id": "P1",
            "_dt_id": "DS",
            "docNo": "DS-045",
            "fileLocation": "https://drive.google.com/drive/folders/folderABC123",
        }
        drive_files = [
            {"id": "f1", "name": "Drawing_01.pdf", "size": 12, "mimeType": "application/pdf", "subfolder": "SubA"},
            {"id": "f2", "name": "تقرير_فني.pdf", "size": 10, "mimeType": "application/pdf", "subfolder": ""},
        ]

        def fake_get_file(token, fid, fields="", http=None):
            if fid == "folderABC123":
                return {"id": "folderABC123", "name": "اعتماد_المخططات_DS045"}
            return {"id": fid, "name": "file"}

        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer.drive_upload.get_file", side_effect=fake_get_file), \
             patch("blueprints.drive_viewer._list_folder", return_value=drive_files), \
             patch("blueprints.drive_viewer._drive_media", return_value=_FakeMediaResp(b"PDFDATA")), \
             patch("blueprints.drive_viewer.db.log_action"):
            resp = client.get("/api/drive/folder-zip/rec-leg-folder/legacy")
            self.assertEqual(resp.status_code, 200)
            cd = resp.headers.get("Content-Disposition", "")
            self.assertNotIn("documents.zip", cd)
            expected_zip = quote("اعتماد_المخططات_DS045.zip", safe="")
            self.assertIn(f"filename*=UTF-8''{expected_zip}", cd)
            with zipfile.ZipFile(io.BytesIO(resp.data), "r") as zf:
                names = set(zf.namelist())
                self.assertIn("SubA/Drawing_01.pdf", names)
                self.assertIn("تقرير_فني.pdf", names)

            # api_view_info should also return the real folder name
            vresp = client.get("/api/drive/view-info/rec-leg-folder/legacy")
            self.assertEqual(vresp.status_code, 200)
            self.assertEqual(vresp.get_json()["name"], "اعتماد_المخططات_DS045")


class TestBulkZipEndpoint(unittest.TestCase):

    def _sample_records(self):
        return {
            "rec-1": {
                "_id": "rec-1",
                "_project_id": "PEM-058",
                "_dt_id": "DS",
                "docNo": "PEM058-DS-001",
                "attachments": {
                    "submission": {
                        "folder_id": "fldSub1",
                        "is_folder": True,
                        "folder_name": "DS-001 Submit Package",
                    },
                    "approval": {
                        "file_id": "filRep1",
                        "file_name": "Reply_Approved.pdf",
                    },
                },
            },
            "rec-2": {
                "_id": "rec-2",
                "_project_id": "PEM-058",
                "_dt_id": "DS",
                "docNo": "PEM058-DS-002",
                "fileLocation": "https://drive.google.com/file/d/filLeg2/view",
            },
            "rec-noc": {
                "_id": "rec-noc",
                "_project_id": "PEM-058",
                "_dt_id": "NOC",
                "nocNo": "NOC-007",
                "attachments": {
                    "part_a": {"file_id": "filNocA", "file_name": "PartA_Form.pdf"},
                    "part_b": {"file_id": "filNocB", "file_name": "PartB_Reply.pdf"},
                },
            },
        }

    def test_01_bulk_zip_payload_validation_and_auth(self):
        client = app.test_client()
        # Unauthenticated
        p1, p2, p3 = _auth_patches(None)
        with p1, p2, p3:
            r = client.post("/api/drive/bulk-zip", json={"items": [{"record_id": "rec-1", "slot": "approval"}]})
            self.assertEqual(r.status_code, 403)

        u = {"username": "dc_user", "role": "editor"}
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3:
            # Empty list -> 400
            r = client.post("/api/drive/bulk-zip", json={"items": []})
            self.assertEqual(r.status_code, 400)
            # Too many items -> 400
            too_many = [{"record_id": f"r-{i}", "slot": "approval"} for i in range(dv.MAX_BULK_ITEMS + 1)]
            r = client.post("/api/drive/bulk-zip", json={"items": too_many})
            self.assertEqual(r.status_code, 400)

    def test_02_bulk_zip_rbac_enforcement(self):
        client = app.test_client()
        u = {"username": "viewer_u", "role": "viewer"}
        recs = self._sample_records()

        # 1) can_view_project = False -> 403
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", side_effect=lambda rid: recs.get(rid)), \
             patch("blueprints.drive_viewer.can_view_project", return_value=False), \
             patch("blueprints.drive_viewer.db.log_action"):
            r = client.post("/api/drive/bulk-zip", json={"items": [{"record_id": "rec-1", "slot": "approval"}]})
            self.assertEqual(r.status_code, 403)

        # 2) can_access_doc_type = False -> 403
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", side_effect=lambda rid: recs.get(rid)), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=False):
            r = client.post("/api/drive/bulk-zip", json={"items": [{"record_id": "rec-1", "slot": "approval"}]})
            self.assertEqual(r.status_code, 403)

        # 3) can_download = False -> 403
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", side_effect=lambda rid: recs.get(rid)), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=False), \
             patch("blueprints.drive_viewer._is_workspace_admin", return_value=False), \
             patch("blueprints.drive_viewer.db.can_user_download", return_value=False), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False):
            r = client.post("/api/drive/bulk-zip", json={"items": [{"record_id": "rec-1", "slot": "approval"}]})
            self.assertEqual(r.status_code, 403)

    def test_03_bulk_zip_submit_reply_noc_legacy_structure_naming_and_audit(self):
        client = app.test_client()
        u = {"username": "dc_eng", "role": "editor"}
        recs = self._sample_records()

        def fake_list_folder(token, http, fid, doc_no="", stored_files=None):
            if fid == "fldSub1":
                return [
                    {"id": "fSubA111", "name": "Calc.pdf", "size": 100, "mimeType": "application/pdf", "subfolder": "Calcs"},
                    {"id": "fSubB222", "name": "Calc.pdf", "size": 120, "mimeType": "application/pdf", "subfolder": "Calcs"},
                ]
            return []

        file_metas = {
            "filRep1": {"id": "filRep1", "name": "Consultant_Reply_R0.pdf", "size": 200, "mimeType": "application/pdf"},
            "filLeg2": {"id": "filLeg2", "name": "Legacy_Drawing.pdf", "size": 150, "mimeType": "application/pdf"},
            "filNocA": {"id": "filNocA", "name": "NOC_PartA_Sheet", "size": 0, "mimeType": "application/vnd.google-apps.spreadsheet"},
            "filNocB": {"id": "filNocB", "name": "NOC_PartB_Approval.pdf", "size": 80, "mimeType": "application/pdf"},
        }

        audit_calls = []

        def fake_log_action(username, action, **kwargs):
            audit_calls.append((username, action, kwargs))

        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", side_effect=lambda rid: recs.get(rid)), \
             patch("blueprints.drive_viewer.db.get_project", return_value={"id": "PEM-058", "code": "PEM058"}), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer._list_folder", side_effect=fake_list_folder), \
             patch("blueprints.drive_viewer.drive_upload.get_file", side_effect=lambda t, fid, fields="", http=None: file_metas[fid]), \
             patch("blueprints.drive_viewer._drive_media", return_value=_FakeMediaResp(b"DATA")), \
             patch("blueprints.drive_viewer.db.log_action", side_effect=fake_log_action):
            r = client.post("/api/drive/bulk-zip", json={
                "project_id": "PEM-058",
                "tab_code": "DS",
                "items": [
                    {"record_id": "rec-1", "slot": "submission"},
                    {"record_id": "rec-1", "slot": "approval"},
                    {"record_id": "rec-2", "slot": "legacy"},
                    {"record_id": "rec-noc", "slot": "part_a"},
                    {"record_id": "rec-noc", "slot": "part_b"},
                ],
            })
            self.assertEqual(r.status_code, 200)
            today = datetime.date.today().strftime("%Y%m%d")
            cd = r.headers.get("Content-Disposition", "")
            # Items span two doc types (DS + NOC) in PEM-058 -> PEM058_Selected_<YYYYMMDD>.zip
            self.assertIn(f"PEM058_Selected_{today}.zip", cd)

            with zipfile.ZipFile(io.BytesIO(r.data), "r") as zf:
                names = set(zf.namelist())
                # Submit folder with subfolder & collision dedup
                self.assertIn("PEM058-DS-001/Submit/Calcs/Calc.pdf", names)
                self.assertIn("PEM058-DS-001/Submit/Calcs/fSubB2_Calc.pdf", names)
                # Reply slot
                self.assertIn("PEM058-DS-001/Reply/Consultant_Reply_R0.pdf", names)
                # Single legacy slot omits <slot_label>
                self.assertIn("PEM058-DS-002/Legacy_Drawing.pdf", names)
                # NOC slots + Google Workspace export .pdf suffix
                self.assertIn("NOC-007/Part_A/NOC_PartA_Sheet.pdf", names)
                self.assertIn("NOC-007/Part_B/NOC_PartB_Approval.pdf", names)

            # Audit log recorded per distinct (pid, dt_id)
            dl_audits = [c for c in audit_calls if c[1] == "FILE_DOWNLOAD"]
            self.assertEqual(len(dl_audits), 2)
            by_dt = {c[2]["dt_id"]: c for c in dl_audits}
            self.assertIn("DS", by_dt)
            self.assertIn("NOC", by_dt)
            self.assertEqual(by_dt["DS"][0], "dc_eng")
            self.assertEqual(by_dt["DS"][2]["project_id"], "PEM-058")
            self.assertIn("4 file(s)", by_dt["DS"][2]["detail"])
            self.assertIn("2 record(s)", by_dt["DS"][2]["detail"])
            self.assertEqual(by_dt["NOC"][2]["project_id"], "PEM-058")
            self.assertIn("2 file(s)", by_dt["NOC"][2]["detail"])
            self.assertIn("1 record(s)", by_dt["NOC"][2]["detail"])

    def test_04_bulk_zip_single_record_uses_resolved_folder_name(self):
        client = app.test_client()
        u = {"username": "dc_eng", "role": "editor"}
        recs = self._sample_records()

        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", side_effect=lambda rid: recs.get(rid)), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer._list_folder", return_value=[{"id": "f1", "name": "Spec.pdf", "size": 10, "mimeType": "application/pdf"}]), \
             patch("blueprints.drive_viewer._drive_media", return_value=_FakeMediaResp(b"DATA")), \
             patch("blueprints.drive_viewer.db.log_action"):
            r = client.post("/api/drive/bulk-zip", json={
                "project_id": "PEM-058",
                "tab_code": "DS",
                "items": [{"record_id": "rec-1", "slot": "submission"}],
            })
            self.assertEqual(r.status_code, 200)
            cd = r.headers.get("Content-Disposition", "")
            self.assertIn(quote("DS-001 Submit Package.zip", safe=""), cd)

    def test_05_bulk_zip_max_bytes_413(self):
        client = app.test_client()
        u = {"username": "dc_eng", "role": "editor"}
        recs = self._sample_records()

        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", side_effect=lambda rid: recs.get(rid)), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer.drive_upload.get_file", return_value={"id": "filRep1", "name": "Huge.pdf", "size": dv.MAX_ZIP_BYTES + 1, "mimeType": "application/pdf"}):
            r = client.post("/api/drive/bulk-zip", json={
                "project_id": "PEM-058",
                "tab_code": "DS",
                "items": [{"record_id": "rec-1", "slot": "approval"}],
            })
            self.assertEqual(r.status_code, 413)
            self.assertIn("1 GB", r.get_json().get("error", ""))


class TestFrontendBulkDownloadParity(unittest.TestCase):

    def test_01_updbulk_and_bulkdownload_contracts(self):
        html_en = _render_test_register(lang="en", editable=True, can_dl=True)
        html_ar = _render_test_register(lang="ar", editable=True, can_dl=True)

        # updBulk gates #btn-bulk-dl on canDownloadUI()
        upd_match = re.search(r"function updBulk\(\)\{.*?\n\}", html_en, re.S)
        self.assertIsNotNone(upd_match)
        self.assertIn("canDownloadUI()", upd_match.group(0))

        # bulkDownload uses _normalizeRowAttachments, /api/drive/bulk-zip, and never raw drive.google.com/uc
        bulk_idx = html_en.index("function _parseContentDispositionFilename")
        bulk_end = html_en.index("// Project Modal", bulk_idx)
        bulk_js = html_en[bulk_idx:bulk_end]
        self.assertIn("_normalizeRowAttachments(", bulk_js)
        self.assertIn("/api/drive/bulk-zip", bulk_js)
        self.assertIn("canDownloadUI()", bulk_js)
        self.assertIn("docDownloadHref(", bulk_js)
        self.assertIn("filename\\*", bulk_js)
        self.assertNotIn("drive.google.com/uc", bulk_js)
        self.assertNotIn("window.open(", bulk_js)

        # Verify all new EN and AR i18n keys exist
        new_keys = [
            "reg.bulk_dl_scope_title",
            "reg.bulk_dl_scope_all",
            "reg.bulk_dl_scope_reply",
            "reg.bulk_dl_scope_submit",
            "reg.bulk_dl_preparing",
            "reg.bulk_dl_ready",
            "reg.bulk_dl_too_large",
            "reg.bulk_dl_err",
            "reg.bulk_dl_no_perm",
        ]
        for k in new_keys:
            en_val = i18n.t(k, "en")
            ar_val = i18n.t(k, "ar")
            self.assertNotEqual(en_val, k)
            self.assertNotEqual(ar_val, k)
            self.assertTrue(en_val.strip())
            self.assertTrue(ar_val.strip())

        # Verify inline <script> blocks in both EN and AR pass `node --check`
        for lang_code, doc_html in (("en", html_en), ("ar", html_ar)):
            scripts = re.findall(r"<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>", doc_html, flags=re.S | re.I)
            self.assertTrue(scripts, f"Expected inline scripts in {lang_code} HTML")
            for idx, body in enumerate(scripts):
                if not body.strip():
                    continue
                with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
                    tf.write(body)
                    tmp_path = tf.name
                try:
                    proc = subprocess.run(["node", "--check", tmp_path], capture_output=True, text=True)
                    self.assertEqual(proc.returncode, 0, f"node --check failed ({lang_code} script #{idx}): {proc.stderr}")
                finally:
                    os.unlink(tmp_path)


class TestDriveSecurityRegressions(unittest.TestCase):

    def test_01_zip_slip_traversal_sanitized_in_folder_zip_and_bulk_zip(self):
        client = app.test_client()
        u = {"username": "dc_eng", "role": "editor"}
        rec = {
            "_id": "rec-hostile",
            "_project_id": "PEM-058",
            "_dt_id": "DS",
            "docNo": "../DS-001",
            "attachments": {
                "submission": {"folder_id": "fldHostile", "is_folder": True, "folder_name": "Hostile"},
            },
        }
        hostile_files = [
            {"id": "f1", "name": "../../../evil.txt", "size": 10, "mimeType": "text/plain", "subfolder": "../.."},
            {"id": "f2", "name": "..\\..\\secret.pdf", "size": 10, "mimeType": "application/pdf", "subfolder": "x\\..\\y"},
            {"id": "f3", "name": "..", "size": 10, "mimeType": "text/plain", "subfolder": "././."},
        ]

        # 1) api_folder_zip
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer._list_folder", return_value=hostile_files), \
             patch("blueprints.drive_viewer._drive_media", side_effect=lambda *a, **kw: _FakeMediaResp(b"SAFE")), \
             patch("blueprints.drive_viewer.db.log_action"):
            r = client.get("/api/drive/folder-zip/rec-hostile/submission")
            self.assertEqual(r.status_code, 200)
            with zipfile.ZipFile(io.BytesIO(r.data), "r") as zf:
                for arc in zf.namelist():
                    self.assertFalse(arc.startswith("/"))
                    self.assertNotIn("..", arc.split("/"))

        # 2) api_bulk_zip
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer._list_folder", return_value=hostile_files), \
             patch("blueprints.drive_viewer._drive_media", side_effect=lambda *a, **kw: _FakeMediaResp(b"SAFE")), \
             patch("blueprints.drive_viewer.db.log_action"):
            r = client.post("/api/drive/bulk-zip", json={
                "items": [{"record_id": "rec-hostile", "slot": "submission"}],
            })
            self.assertEqual(r.status_code, 200)
            with zipfile.ZipFile(io.BytesIO(r.data), "r") as zf:
                for arc in zf.namelist():
                    self.assertFalse(arc.startswith("/"))
                    self.assertNotIn("..", arc.split("/"))

    def test_02_spoofed_client_project_id_and_tab_code_ignored(self):
        client = app.test_client()
        u = {"username": "dc_eng", "role": "editor"}
        recs = {
            "r1": {
                "_id": "r1", "_project_id": "REAL-P1", "_dt_id": "DS", "docNo": "DS-01",
                "attachments": {"approval": {"file_id": "fid1", "file_name": "A.pdf"}},
            },
            "r2": {
                "_id": "r2", "_project_id": "REAL-P1", "_dt_id": "DS", "docNo": "DS-02",
                "attachments": {"approval": {"file_id": "fid2", "file_name": "B.pdf"}},
            },
        }
        audit_calls = []

        def fake_get_proj(pid):
            if pid == "SECRET-PROJ":
                return {"id": "SECRET-PROJ", "code": "TOPSECRET"}
            return {"id": "REAL-P1", "code": "REAL01"}

        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", side_effect=lambda rid: recs.get(rid)), \
             patch("blueprints.drive_viewer.db.get_project", side_effect=fake_get_proj), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer.drive_upload.get_file", side_effect=lambda t, fid, fields="", http=None: {"id": fid, "name": f"{fid}.pdf", "size": 10, "mimeType": "application/pdf"}), \
             patch("blueprints.drive_viewer._drive_media", side_effect=lambda *a, **kw: _FakeMediaResp(b"DATA")), \
             patch("blueprints.drive_viewer.db.log_action", side_effect=lambda *a, **kw: audit_calls.append((a, kw))):
            r = client.post("/api/drive/bulk-zip", json={
                "project_id": "SECRET-PROJ",
                "tab_code": "SPOOFED-TAB",
                "items": [
                    {"record_id": "r1", "slot": "approval"},
                    {"record_id": "r2", "slot": "approval"},
                ],
            })
            self.assertEqual(r.status_code, 200)
            cd = r.headers.get("Content-Disposition", "")
            self.assertNotIn("TOPSECRET", cd)
            self.assertNotIn("SPOOFED-TAB", cd)
            self.assertIn("REAL01_DS_Selected_", cd)
            self.assertEqual(len(audit_calls), 1)
            self.assertEqual(audit_calls[0][1]["project_id"], "REAL-P1")
            self.assertEqual(audit_calls[0][1]["dt_id"], "DS")

    def test_03_mid_stream_overflow_returns_413_and_closes_drive_response(self):
        client = app.test_client()
        u = {"username": "dc_eng", "role": "editor"}
        rec = {
            "_id": "rec-stream",
            "_project_id": "PEM-058",
            "_dt_id": "DS",
            "docNo": "DS-99",
            "attachments": {
                "submission": {"folder_id": "fldStream", "is_folder": True, "folder_name": "BigExport"},
                "approval": {"file_id": "gdocBig", "file_name": "BigDoc"},
            },
        }

        class _ClosableResp(_FakeMediaResp):
            def __init__(self, content):
                super().__init__(content=content)
                self.closed = False

            def close(self):
                self.closed = True

        # 1) api_folder_zip mid-stream overflow
        resp_folder = _ClosableResp(b"X" * 200)
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.MAX_ZIP_BYTES", 50), \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer._list_folder", return_value=[{"id": "g1", "name": "Doc", "size": 0, "mimeType": "application/vnd.google-apps.document"}]), \
             patch("blueprints.drive_viewer._drive_media", return_value=resp_folder):
            r = client.get("/api/drive/folder-zip/rec-stream/submission")
            self.assertEqual(r.status_code, 413)
            self.assertTrue(resp_folder.closed)

        # 2) api_bulk_zip mid-stream overflow
        resp_bulk = _ClosableResp(b"Y" * 200)
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.MAX_ZIP_BYTES", 50), \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer.drive_upload.get_file", return_value={"id": "gdocBig", "name": "BigDoc", "size": 0, "mimeType": "application/vnd.google-apps.document"}), \
             patch("blueprints.drive_viewer._drive_media", return_value=resp_bulk):
            r = client.post("/api/drive/bulk-zip", json={"items": [{"record_id": "rec-stream", "slot": "approval"}]})
            self.assertEqual(r.status_code, 413)
            self.assertTrue(resp_bulk.closed)

    def test_04_control_chars_and_newlines_in_archive_name_return_200(self):
        client = app.test_client()
        u = {"username": "dc_eng", "role": "editor"}
        rec = {
            "_id": "rec-crlf",
            "_project_id": "PEM-058",
            "_dt_id": "DS",
            "docNo": "DS-10",
            "attachments": {
                "submission": {"folder_id": "fldCrlf", "is_folder": True, "folder_name": "Bad\r\nX-Inject: 1"},
            },
        }
        p1, p2, p3 = _auth_patches(u)
        with p1, p2, p3, \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=rec), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer.db.can_user_view_drive_links", return_value=False), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", MagicMock())), \
             patch("blueprints.drive_viewer._list_folder", return_value=[{"id": "f1", "name": "Ok.pdf", "size": 5, "mimeType": "application/pdf"}]), \
             patch("blueprints.drive_viewer._drive_media", side_effect=lambda *a, **kw: _FakeMediaResp(b"OK")), \
             patch("blueprints.drive_viewer.db.log_action"):
            r = client.get("/api/drive/folder-zip/rec-crlf/submission")
            self.assertEqual(r.status_code, 200)
            cd = r.headers.get("Content-Disposition", "")
            self.assertNotIn("\r", cd)
            self.assertNotIn("\n", cd)

            r2 = client.post("/api/drive/bulk-zip", json={"items": [{"record_id": "rec-crlf", "slot": "submission"}]})
            self.assertEqual(r2.status_code, 200)
            cd2 = r2.headers.get("Content-Disposition", "")
            self.assertNotIn("\r", cd2)
            self.assertNotIn("\n", cd2)


if __name__ == "__main__":
    unittest.main(verbosity=2)

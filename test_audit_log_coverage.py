"""test_audit_log_coverage.py - Isolated tests for AUDIT-LOG-COVERAGE-02.

Verifies:
1. Anti-flood thread-safe TTL deduplication in db.py (high-frequency view/download/beacon dedup,
   no suppression for mutating actions, bounded cache size).
2. Document Viewer & File Download logging (FILE_VIEW, FILE_DOWNLOAD including resumed Range,
   no initial double-log, api_office_preview, api_folder_zip, api_audit_log_event allowlist).
3. Project lifecycle (PROJECT_CREATE/EDIT/DELETE), PR (PR_ITEMS_SAVE/PR_DOCX_IMPORT),
   and Drive Sync (DRIVE_SYNC) audit coverage.
4. Frontend hooks (dvSelect, copyDriveUrlToClipboard, #dv-open-drive-btn, #dv-open-file-btn),
   ACTION_COLORS, EN/AR i18n parity, and `node --check` on rendered EN/AR inline scripts.
"""
import os
os.environ["DATABASE_URL"] = ""
os.environ["SECRET_KEY"] = "synthetic-test-secret-key-123456789012345678901234"
os.environ["MAGIC_SECRET"] = "synthetic-test-magic-secret-only"
os.environ["GEMINI_API_KEY"] = "synthetic-test-gemini-key-only"

import base64
import io
import re
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import db
import i18n
import html_render
from app import app
import blueprints.drive_viewer as dv_mod
import blueprints.projects as proj_mod
import blueprints.records as rec_mod


class _FakeResponse:
    def __init__(self, content=b"%PDF-1.4 sample", status_code=200, headers=None):
        self.content = content
        self.status_code = status_code
        self.headers = headers or {"Content-Length": str(len(content))}

    def iter_content(self, chunk_size=1024):
        yield self.content


class TestAuditDedupGuard(unittest.TestCase):
    """Verify thread-safe TTL deduplication guard in db.py."""

    def setUp(self):
        db._clear_audit_dedup_cache()

    def tearDown(self):
        db._clear_audit_dedup_cache()

    def test_duplicate_view_and_download_suppressed_within_ttl(self):
        writes = []
        with patch.object(db, "exe", side_effect=lambda sql, params=None: writes.append(params)):
            db.log_action("alice", "FILE_VIEW", project_id="P1", record_id="R1", detail="Previewed 'a.pdf'")
            db.log_action("alice", "FILE_VIEW", project_id="P1", record_id="R1", detail="Previewed 'a.pdf'")
            self.assertEqual(len(writes), 1)

            # Different file/detail is NOT suppressed
            db.log_action("alice", "FILE_VIEW", project_id="P1", record_id="R1", detail="Previewed 'b.pdf'")
            self.assertEqual(len(writes), 2)

            # Duplicate FILE_DOWNLOAD suppressed within TTL
            db.log_action("alice", "FILE_DOWNLOAD", project_id="P1", record_id="R1", detail="Downloaded 'a.pdf'")
            db.log_action("alice", "FILE_DOWNLOAD", project_id="P1", record_id="R1", detail="Downloaded 'a.pdf'")
            self.assertEqual(len(writes), 3)

    def test_mutating_actions_are_never_deduplicated(self):
        writes = []
        with patch.object(db, "exe", side_effect=lambda sql, params=None: writes.append(params)):
            for act in ("ADD", "EDIT", "DELETE", "BULK_SUBTAB", "PROJECT_EDIT", "PR_ITEMS_SAVE"):
                db.log_action("alice", act, project_id="P1", record_id="R1", detail="same detail")
                db.log_action("alice", act, project_id="P1", record_id="R1", detail="same detail")
        self.assertEqual(len(writes), 12)

    def test_dedup_cache_stays_bounded(self):
        # Flood with 150 unique entries while max_size=50
        for i in range(150):
            suppressed = db._should_dedup_audit(
                "alice", "FILE_VIEW", project_id="P1", record_id=f"R{i}", detail=f"f{i}.pdf",
                ttl_sec=6.0, max_size=50, now=100.0 + i * 0.001,
            )
            self.assertFalse(suppressed)
        self.assertLessEqual(len(db._audit_dedup_cache), 50)


class TestDriveViewerAndEventBeaconAudit(unittest.TestCase):
    """Verify FILE_VIEW, FILE_DOWNLOAD (including resumed Range), and /api/audit/log_event."""

    def setUp(self):
        self.app = app
        self.app.config["TESTING"] = True
        self.client = self.app.test_client()
        db._clear_audit_dedup_cache()
        with dv_mod._initial_view_lock:
            dv_mod._initial_view_cache.clear()

    def _sample_ctx(self, kind="folder", can_download=True):
        return {
            "user": {"username": "dc_user", "role": "editor"},
            "pid": "P1",
            "dt_id": "DS",
            "rec": {"_id": "REC-1", "docNo": "DS-001"},
            "slot": "submittal",
            "kind": kind,
            "target_id": "FLD-1",
            "entry": {"folder_id": "FLD-1", "folder_name": "DS-001_REV00"},
            "url": "https://drive.google.com/drive/folders/FLD-1",
            "can_download": can_download,
            "can_open_drive": True,
            "rev": 0,
            "rev_label": "REV00",
            "is_current_rev": True,
            "revisions": [],
            "rev_query": None,
        }

    def test_view_info_logs_file_view_and_avoids_initial_stream_double_log(self):
        ctx = self._sample_ctx()
        files = [
            {"id": "F1", "name": "drawing1.pdf", "size": 100, "mimeType": "application/pdf"},
            {"id": "F2", "name": "drawing2.pdf", "size": 200, "mimeType": "application/pdf"},
        ]
        logged = []
        with patch("app.current_user", return_value=ctx["user"]), \
             patch("app.can_view_project", return_value=True), \
             patch.object(dv_mod, "_context", return_value=(ctx, None)), \
             patch.object(dv_mod, "_hooks", return_value=("tok", None)), \
             patch.object(dv_mod, "_list_folder", return_value=files), \
             patch.object(dv_mod, "_authorize_file", side_effect=lambda c, t, h, fid: next((x for x in files if x["id"] == fid), None)), \
             patch.object(dv_mod, "_drive_media", return_value=_FakeResponse(b"%PDF-1.4")), \
             patch.object(db, "log_action", side_effect=lambda *a, **kw: logged.append((a, kw))):
            r1 = self.client.get("/api/drive/view-info/REC-1/submittal")
            self.assertEqual(r1.status_code, 200)
            self.assertEqual(len(logged), 1)
            self.assertEqual(logged[0][0][1], "FILE_VIEW")

            # Initial auto-load of files[0] (F1) via inline stream must NOT double-log
            r2 = self.client.get("/api/drive/stream/REC-1/submittal/F1")
            self.assertEqual(r2.status_code, 200)
            self.assertEqual(len(logged), 1)

            # Switching to files[1] (F2) inline DOES log FILE_VIEW with filename in detail
            r3 = self.client.get("/api/drive/stream/REC-1/submittal/F2")
            self.assertEqual(r3.status_code, 200)
            self.assertEqual(len(logged), 2)
            self.assertEqual(logged[1][0][1], "FILE_VIEW")
            self.assertIn("drawing2.pdf", logged[1][1]["detail"])

    def test_stream_download_logs_resumed_range_and_dedups_flood(self):
        ctx = self._sample_ctx()
        meta = {"id": "F1", "name": "spec.pdf", "size": 5000, "mimeType": "application/pdf"}
        writes = []
        with patch("app.current_user", return_value=ctx["user"]), \
             patch("app.can_view_project", return_value=True), \
             patch.object(dv_mod, "_context", return_value=(ctx, None)), \
             patch.object(dv_mod, "_hooks", return_value=("tok", None)), \
             patch.object(dv_mod, "_authorize_file", return_value=meta), \
             patch.object(dv_mod, "_drive_media", return_value=_FakeResponse(b"%PDF-1.4")), \
             patch.object(db, "exe", side_effect=lambda sql, params=None: writes.append(params)):
            # Resumed download Range: bytes=1024- MUST be logged as FILE_DOWNLOAD
            r1 = self.client.get("/api/drive/stream/REC-1/submittal/F1?dl=1", headers={"Range": "bytes=1024-"})
            self.assertEqual(r1.status_code, 200)
            self.assertEqual(len(writes), 1)
            self.assertEqual(writes[0][1], "FILE_DOWNLOAD")
            self.assertIn("spec.pdf", writes[0][9])

            # Second Range request immediately after is deduplicated by TTL guard
            r2 = self.client.get("/api/drive/stream/REC-1/submittal/F1?dl=1", headers={"Range": "bytes=2048-"})
            self.assertEqual(r2.status_code, 200)
            self.assertEqual(len(writes), 1)

    def test_inline_stream_mid_file_range_chunk_does_not_log_file_view(self):
        ctx = self._sample_ctx()
        meta = {"id": "F1", "name": "spec.pdf", "size": 500000, "mimeType": "application/pdf"}
        logged = []
        with patch("app.current_user", return_value=ctx["user"]), \
             patch("app.can_view_project", return_value=True), \
             patch.object(dv_mod, "_context", return_value=(ctx, None)), \
             patch.object(dv_mod, "_hooks", return_value=("tok", None)), \
             patch.object(dv_mod, "_authorize_file", return_value=meta), \
             patch.object(dv_mod, "_drive_media", return_value=_FakeResponse(b"%PDF-1.4")), \
             patch.object(db, "log_action", side_effect=lambda *a, **kw: logged.append((a, kw))):
            # Mid-file PDF.js/browser Range chunk MUST NOT emit FILE_VIEW
            r_mid = self.client.get(
                "/api/drive/stream/REC-1/submittal/F1",
                headers={"Range": "bytes=65536-131071"},
            )
            self.assertEqual(r_mid.status_code, 200)
            self.assertEqual(len(logged), 0)

            # Initial Range bytes=0-65535 (when not consumed by view-info) DOES emit FILE_VIEW
            r_init = self.client.get(
                "/api/drive/stream/REC-1/submittal/F1",
                headers={"Range": "bytes=0-65535"},
            )
            self.assertEqual(r_init.status_code, 200)
            self.assertEqual(len(logged), 1)
            self.assertEqual(logged[0][0][1], "FILE_VIEW")

    def test_office_preview_logs_file_view_and_folder_zip_logs_file_download(self):
        ctx = self._sample_ctx()
        xlsx_meta = {"id": "FX", "name": "boq.csv", "size": 50, "mimeType": "text/csv"}
        logged = []
        with patch("app.current_user", return_value=ctx["user"]), \
             patch("app.can_view_project", return_value=True), \
             patch.object(dv_mod, "_context", return_value=(ctx, None)), \
             patch.object(dv_mod, "_hooks", return_value=("tok", None)), \
             patch.object(dv_mod, "_authorize_file", return_value=xlsx_meta), \
             patch.object(dv_mod, "_drive_media", return_value=_FakeResponse(b"col1,col2\n1,2\n")), \
             patch.object(dv_mod, "_list_folder", return_value=[xlsx_meta]), \
             patch.object(db, "log_action", side_effect=lambda *a, **kw: logged.append((a, kw))):
            r_off = self.client.get("/api/drive/office-preview/REC-1/submittal/FX")
            self.assertEqual(r_off.status_code, 200)
            self.assertEqual(logged[0][0][1], "FILE_VIEW")

            r_zip = self.client.get("/api/drive/folder-zip/REC-1/submittal")
            self.assertEqual(r_zip.status_code, 200)
            self.assertEqual(logged[1][0][1], "FILE_DOWNLOAD")
            self.assertIn("1 files", logged[1][1]["detail"])

    def test_api_audit_log_event_allowlist_and_access_check(self):
        user = {"username": "dc_user", "role": "editor"}
        logged = []
        with patch("app.current_user", return_value=user), \
             patch("app.can_view_project", side_effect=lambda pid, u=None: pid == "P1"), \
             patch.object(db, "log_action", side_effect=lambda *a, **kw: logged.append(kw)):
            for ev in ("FILE_VIEW", "DRIVE_LINK_COPY", "DRIVE_OPEN_EXTERNAL"):
                r = self.client.post("/api/audit/log_event", json={
                    "event": ev, "project_id": "P1", "dt_id": "DS", "record_id": "R1",
                    "doc_no": "DS-001", "detail": f"test {ev}",
                })
                self.assertEqual(r.status_code, 200)
            self.assertEqual([x["action"] for x in logged], ["FILE_VIEW", "DRIVE_LINK_COPY", "DRIVE_OPEN_EXTERNAL"])
            self.assertEqual(logged[0]["record_id"], "R1")

            # Unknown event rejected with 400
            r_bad = self.client.post("/api/audit/log_event", json={"event": "ARBITRARY_HACK", "project_id": "P1"})
            self.assertEqual(r_bad.status_code, 400)

            # Unauthorized project rejected with 403
            r_forb = self.client.post("/api/audit/log_event", json={"event": "FILE_VIEW", "project_id": "OTHER_PROJ"})
            self.assertEqual(r_forb.status_code, 403)


class TestProjectPrAndDriveSyncCoverage(unittest.TestCase):
    """Verify PROJECT_*, PR_*, and DRIVE_SYNC audit logging."""

    def setUp(self):
        self.app = app
        self.app.config["TESTING"] = True
        self.client = self.app.test_client()

    def test_project_create_edit_settings_delete_audit_logs(self):
        super_u = {"username": "superadmin", "role": "superadmin"}
        logged = []
        with patch("app.current_user", return_value=super_u), \
             patch("app.is_project_admin", return_value=True), \
             patch("auth.current_user", return_value=super_u), \
             patch.object(proj_mod, "current_user", return_value=super_u), \
             patch.object(proj_mod, "is_superadmin", return_value=True), \
             patch.object(proj_mod, "can_edit", return_value=True), \
             patch.object(db, "create_project"), \
             patch.object(db, "save_project"), \
             patch.object(db, "delete_project"), \
             patch.object(db, "update_project_settings"), \
             patch.object(db, "get_master_drive_root_id", return_value=""), \
             patch.object(db, "get_project", return_value={"id": "PRJ-1", "name": "Tower A", "code": "TA", "workspace_id": "ENG"}), \
             patch.object(db, "log_action", side_effect=lambda *a, **kw: logged.append((a, kw))):
            # 1. PROJECT_CREATE
            r1 = self.client.post("/api/projects/create", json={"id": "PRJ-1", "name": "Tower A", "code": "TA", "workspace_id": "ENG"})
            self.assertEqual(r1.status_code, 200)
            # 2. PROJECT_EDIT via api_save_project
            r2 = self.client.post("/api/project/PRJ-1", json={"name": "Tower A Revised", "code": "TA"})
            self.assertEqual(r2.status_code, 200)
            # 3. PROJECT_EDIT via update_project_settings_route
            r3 = self.client.post("/api/project/PRJ-1/settings", json={"client": "ACME"})
            self.assertEqual(r3.status_code, 200)
            # 4. PROJECT_DELETE
            r4 = self.client.post("/api/projects/delete/PRJ-1")
            self.assertEqual(r4.status_code, 200)

        actions = [a[1] if len(a) > 1 else kw.get("action") for a, kw in logged]
        self.assertEqual(actions, ["PROJECT_CREATE", "PROJECT_EDIT", "PROJECT_EDIT", "PROJECT_DELETE"])
        # Delete detail captured project name before deletion
        del_detail = logged[3][1].get("detail", "")
        self.assertIn("Tower A", del_detail)

    def test_pr_items_save_and_pr_docx_import_audit_logs(self):
        editor = {"username": "proc_eng", "role": "editor"}
        logged = []
        fake_row = {"_id": "REC-PR-1", "_project_id": "P1", "_dt_id": "PR", "docNo": "PR-001"}
        with patch("app.current_user", return_value=editor), \
             patch("app.can_view_project", return_value=True), \
             patch.object(rec_mod, "current_user", return_value=editor), \
             patch.object(rec_mod, "can_edit", return_value=True), \
             patch.object(rec_mod, "can_access_doc_type", return_value=True), \
             patch.object(rec_mod, "_is_pr_doc_type", return_value=True), \
             patch.object(rec_mod, "scan_and_validate_file", return_value=(True, None)), \
             patch.object(rec_mod, "parse_pr_docx", return_value={"header": {}, "items": [{"item_name": "Valve"}, {"item_name": "Pump"}], "warnings": []}), \
             patch.object(db, "get_record_by_id", return_value=fake_row), \
             patch.object(db, "save_pr_items", return_value=2), \
             patch.object(db, "log_action", side_effect=lambda *a, **kw: logged.append(kw)):
            r1 = self.client.post("/api/pr_items/REC-PR-1", json={"items": [
                {"row_type": "item", "item_name": "Valve", "quantity": 5},
                {"row_type": "item", "item_name": "Pump", "quantity": 2},
            ]})
            self.assertEqual(r1.status_code, 200)

            b64_payload = base64.b64encode(b"PK\x03\x04fake-docx").decode("ascii")
            r2 = self.client.post("/api/pr_items/parse_docx/P1/PR", json={"file_b64": b64_payload, "filename": "PR_001.docx"})
            self.assertEqual(r2.status_code, 200)

        self.assertEqual(logged[0]["action"], "PR_ITEMS_SAVE")
        self.assertEqual(logged[0]["doc_no"], "PR-001")
        self.assertIn("2 PR item", logged[0]["detail"])
        self.assertEqual(logged[1]["action"], "PR_DOCX_IMPORT")
        self.assertIn("PR_001.docx", logged[1]["detail"])
        self.assertIn("2 row", logged[1]["detail"])

    def test_drive_sync_and_reclassify_legacy_audit_logs(self):
        editor = {"username": "dc_lead", "role": "editor"}
        logged = []
        fake_thread = MagicMock()
        with patch("app.current_user", return_value=editor), \
             patch("app.can_view_project", return_value=True), \
             patch("app.can_edit", return_value=True), \
             patch.object(db, "get_project", return_value={"id": "P1", "drive_folder_id": "OLD_FLD"}), \
             patch.object(db, "update_project_settings"), \
             patch.object(db, "clear_project_drive_caches"), \
             patch("threading.Thread", return_value=fake_thread), \
             patch("drive_service.get_last_sync_diagnostics", return_value={"reclassified_count": 3, "reclassify_skipped_sample": []}), \
             patch("drive_service.reclassify_project_legacy_reply_links", return_value={"reclassified_count": 4, "scanned_count": 10}), \
             patch.object(db, "log_action", side_effect=lambda *a, **kw: logged.append(kw)):
            r1 = self.client.post("/api/drive/sync/P1", json={"folder_id": "NEW_FLD_123"})
            self.assertEqual(r1.status_code, 200)
            r2 = self.client.post("/api/drive/reclassify-legacy/P1")
            self.assertEqual(r2.status_code, 200)

        self.assertEqual([x["action"] for x in logged], ["DRIVE_SYNC", "DRIVE_SYNC"])
        self.assertIn("NEW_FLD_123", logged[0]["detail"])
        self.assertIn("reclassified=4", logged[1]["detail"])


class TestFrontendAuditHooksAndSyntax(unittest.TestCase):
    """Verify rendered EN/AR Register & Dashboard hooks, ACTION_COLORS, and node --check."""

    def _render_register_html(self, lang):
        user = {"username": "dc_tester", "role": "superadmin", "can_download": True, "can_view_drive_links": True}
        proj = {"id": "P1", "name": "Project 1", "code": "P1", "workspace_id": "ENG", "data": {"code": "P1", "name": "Project 1"}}
        dts = [{"id": "DS", "project_id": "P1", "code": "DS", "name": "Document Submittal", "sort_order": 0, "has_reply_cycle": True}]
        with patch("html_render.can_edit", return_value=True), \
             patch("html_render.is_project_admin", return_value=True), \
             patch("html_render.get_allowed_doc_type_filter", return_value=None), \
             patch("html_render.db.can_user_download", return_value=True), \
             patch("html_render.db.can_user_view_drive_links", return_value=True), \
             patch("html_render.db.get_doc_types", return_value=dts), \
             patch("html_render.db.get_logo", return_value=None), \
             patch("html_render.db.get_workspaces", return_value=[{"id": "ENG", "name": "Engineering"}]), \
             patch("html_render.db.get_user_workspaces", return_value=[{"id": "ENG", "name": "Engineering", "role": "superadmin"}]), \
             app.test_request_context(f"/app?p=P1&lang={lang}"):
            return html_render.render_register(user, proj, active_ws_id="ENG", lang=lang)

    def test_register_frontend_hooks_and_dashboard_action_colors(self):
        for lang in ("en", "ar"):
            reg_html = self._render_register_html(lang)
            for token in (
                "function _emitAuditBeacon(",
                "navigator.sendBeacon",
                "keepalive: true",
                "_emitAuditBeacon('DRIVE_LINK_COPY'",
                "_emitAuditBeacon('FILE_VIEW'",
                "_emitAuditBeacon('DRIVE_OPEN_EXTERNAL'",
                "dv-open-file-btn",
                "dv-open-drive-btn",
                "dv-copy-drive-btn",
            ):
                self.assertIn(token, reg_html, f"Missing {token} in register HTML ({lang})")

        # Verify ACTION_COLORS & i18n parity for all newly logged actions
        new_actions = [
            "FILE_VIEW", "DRIVE_LINK_COPY", "DRIVE_OPEN_EXTERNAL",
            "PROJECT_CREATE", "PROJECT_EDIT", "PROJECT_DELETE",
            "PR_ITEMS_SAVE", "PR_DOCX_IMPORT", "DRIVE_SYNC",
        ]
        ws_list = [{"id": "ENG", "code": "ENG", "name": "Engineering", "name_ar": "الهندسة", "icon": "🏗️", "type": "epc"}]
        with patch.object(db, "get_user_workspaces", return_value=ws_list), \
             patch.object(db, "get_projects_for_user", return_value=[]), \
             patch.object(db, "get_workspaces", return_value=ws_list):
            dash_html = html_render.render_dashboard({"username": "sa", "role": "superadmin", "primary_workspace": "ENG"}, active_ws_id="ENG", lang="en")
        for act in new_actions:
            self.assertIn(f"'{act}':", dash_html, f"Missing {act} in ACTION_COLORS")
            self.assertNotEqual(i18n.t_audit_action(act, "en"), i18n.t_audit_action(act, "ar"))

    def test_register_inline_scripts_pass_node_check_en_and_ar(self):
        node_bin = shutil.which("node")
        if not node_bin:
            self.skipTest("node binary not available on PATH")
        script_re = re.compile(r"<script(?:\s[^>]*)?>(.*?)</script>", re.DOTALL | re.IGNORECASE)
        checked = 0
        for lang in ("en", "ar"):
            html = self._render_register_html(lang)
            for idx, code in enumerate(script_re.findall(html)):
                if not code.strip():
                    continue
                with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
                    tf.write(code)
                    tmp_path = tf.name
                try:
                    res = subprocess.run([node_bin, "--check", tmp_path], capture_output=True, text=True, timeout=15)
                    self.assertEqual(res.returncode, 0, f"node --check failed for register ({lang}) script #{idx}:\n{res.stderr}")
                    checked += 1
                finally:
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
        self.assertGreaterEqual(checked, 4)


if __name__ == "__main__":
    unittest.main(verbosity=2)

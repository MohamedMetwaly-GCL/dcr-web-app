"""test_audit_log_search_rbac.py - Isolated tests for AUDIT-LOG-SEARCH-RBAC-01.

Verifies:
1. RBAC fail-closed behavior and workspace-admin OR-rule scoping in db.py and app.py.
2. Server-side search (`q`), inclusive date bounds (`date_from`/`date_to`), validation,
   limit/offset clamping, exact `total` / `has_more`, and safe `pg_trgm` schema setup.
3. UI parity and EN/AR localization across all 3 Audit Log views (`#tab-audit`, `#om-aud-*`, `#tab-hse-audit`).
4. `node --check` syntax validation of all inline `<script>` blocks in EN and AR HTML.
"""
import os
os.environ["DATABASE_URL"] = ""
os.environ["SECRET_KEY"] = "synthetic-test-secret-key-123456789012345678901234"
os.environ["MAGIC_SECRET"] = "synthetic-test-magic-secret-only"
os.environ["GEMINI_API_KEY"] = "synthetic-test-gemini-key-only"

import re
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import patch

import db
import i18n
import html_render
from app import app


class TestAuditDbQueryBuilderAndSchema(unittest.TestCase):
    """Verify db._build_audit_where, get_audit_log, count_audit_log, and ensure_audit_schema."""

    def test_workspace_admin_or_rule_sql_and_params(self):
        where, params, empty = db._build_audit_where(
            allowed_project_ids=["P-OM-1", "P-OM-2"],
            allowed_usernames=["om_user1", "om_admin"],
            scope_mode="workspace_admin",
        )
        self.assertFalse(empty)
        self.assertIn("project_id = ANY(%s)", where)
        self.assertIn("(project_id IS NULL AND username = ANY(%s))", where)
        self.assertIn(" OR ", where)
        self.assertEqual(params, [["P-OM-1", "P-OM-2"], ["om_user1", "om_admin"]])

    def test_workspace_admin_empty_lists_handled_safely(self):
        # Empty projects, non-empty users -> FALSE OR (project_id IS NULL AND username = ANY(%s))
        where, params, empty = db._build_audit_where(
            allowed_project_ids=[],
            allowed_usernames=["om_user1"],
            scope_mode="workspace_admin",
        )
        self.assertFalse(empty)
        self.assertIn("FALSE", where)
        self.assertIn("(project_id IS NULL AND username = ANY(%s))", where)
        self.assertEqual(params, [["om_user1"]])

        # Non-empty projects, empty users -> (project_id = ANY(%s)) OR FALSE
        where2, params2, empty2 = db._build_audit_where(
            allowed_project_ids=["P-OM-1"],
            allowed_usernames=[],
            scope_mode="workspace_admin",
        )
        self.assertFalse(empty2)
        self.assertIn("project_id = ANY(%s)", where2)
        self.assertIn("FALSE", where2)
        self.assertEqual(params2, [["P-OM-1"]])

        # Both empty -> empty_shortcut True
        where3, params3, empty3 = db._build_audit_where(
            allowed_project_ids=[],
            allowed_usernames=[],
            scope_mode="workspace_admin",
        )
        self.assertTrue(empty3)
        self.assertEqual(where3, "WHERE FALSE")
        self.assertEqual(params3, [])

    def test_search_ilike_and_date_bounds_parameterized(self):
        injection = "DOC-01'; DROP TABLE audit_log; --"
        where, params, empty = db._build_audit_where(
            search=injection,
            date_from="2026-01-01",
            date_to="2026-01-31",
        )
        self.assertFalse(empty)
        # Injection string must NEVER be interpolated into SQL text
        self.assertNotIn("DROP TABLE", where)
        for col in (
            "doc_no", "detail", "username", "action", "field_name",
            "old_value", "new_value", "project_id", "ip_address", "device",
        ):
            self.assertIn(f"COALESCE({col}, '')", db._AUDIT_SEARCH_EXPR)
        self.assertIn(f"{db._AUDIT_SEARCH_EXPR} ILIKE %s ESCAPE '\\'", where)
        self.assertIn("ts >= %s::date", where)
        self.assertIn("ts < (%s::date + INTERVAL '1 day')", where)
        expected_like = "%" + injection.replace("_", "\\_") + "%"
        self.assertEqual(params, [expected_like, "2026-01-01", "2026-01-31"])

    def test_search_escapes_like_wildcards(self):
        where, params, empty = db._build_audit_where(search="FILE_VIEW 100% \\path")
        self.assertFalse(empty)
        self.assertIn("ILIKE %s ESCAPE '\\'", where)
        self.assertEqual(params, ["%FILE\\_VIEW 100\\% \\\\path%"])

    def test_ensure_audit_schema_aligns_trgm_index_with_search_expr(self):
        executed = []
        with patch.object(db, "exe", side_effect=lambda sql, params=None: executed.append(sql)):
            db.ensure_audit_schema()
        self.assertTrue(any("DROP INDEX IF EXISTS idx_audit_search_trgm;" in s for s in executed))
        v2_stmts = [s for s in executed if "idx_audit_search_trgm_v2" in s]
        self.assertEqual(len(v2_stmts), 1)
        self.assertIn(f"USING GIN ({db._AUDIT_SEARCH_EXPR} gin_trgm_ops)", v2_stmts[0])

    def test_get_audit_log_include_total_and_count_audit_log(self):
        fake_rows = [
            {"id": 1, "ts": "2026-05-01 10:00:00", "username": "alice", "action": "ADD", "project_id": "P1"}
        ]
        calls = []

        def fake_q(sql, params=None, one=False):
            calls.append((sql, list(params or []), one))
            if one:
                return {"cnt": 42}
            return fake_rows

        with patch.object(db, "q", side_effect=fake_q):
            rows, total = db.get_audit_log(
                search="RFI", date_from="2026-05-01", date_to="2026-05-02",
                limit=50, offset=10, include_total=True,
            )
            self.assertEqual(rows, fake_rows)
            self.assertEqual(total, 42)
            self.assertEqual(len(calls), 2)
            # SELECT query uses LIMIT %s OFFSET %s with 50, 10
            self.assertEqual(calls[0][1][-2:], [50, 10])
            # COUNT query uses identical WHERE params without LIMIT/OFFSET
            self.assertEqual(calls[1][1], calls[0][1][:-2])

            cnt = db.count_audit_log(search="RFI", date_from="2026-05-01", date_to="2026-05-02")
            self.assertEqual(cnt, 42)

    def test_ensure_audit_schema_handles_pg_trgm_restriction_gracefully(self):
        executed = []

        def fake_exe(sql, params=None):
            executed.append(sql)
            if "pg_trgm" in sql:
                raise PermissionError("permission denied to create extension pg_trgm")

        with patch.object(db, "exe", side_effect=fake_exe):
            # Must NOT raise even if CREATE EXTENSION fails
            db.ensure_audit_schema()
        self.assertTrue(any("idx_audit_user" in s for s in executed))
        self.assertTrue(any("pg_trgm" in s for s in executed))


class TestAuditApiRbacAndParams(unittest.TestCase):
    """Verify /api/audit RBAC fail-closed behavior, scoping, validation, and pagination."""

    def setUp(self):
        self.app = app
        self.app.config["TESTING"] = True
        self.client = self.app.test_client()

    def test_non_admin_gets_403(self):
        viewer = {"username": "viewer1", "role": "viewer"}
        with patch("app.current_user", return_value=viewer), \
             patch.object(db, "is_user_workspace_admin", return_value=False):
            resp = self.client.get("/api/audit")
            self.assertEqual(resp.status_code, 403)

    def test_scoped_admin_fails_closed_on_exception_never_unscoped(self):
        ws_admin = {"username": "om_admin", "role": "admin"}
        with patch("app.current_user", return_value=ws_admin), \
             patch("app.is_superadmin", return_value=False), \
             patch.object(db, "is_user_workspace_admin", return_value=True), \
             patch.object(db, "get_admin_workspaces_for_user", side_effect=RuntimeError("DB down")), \
             patch.object(db, "get_audit_log") as mock_get_audit:
            resp = self.client.get("/api/audit")
            self.assertEqual(resp.status_code, 500)
            mock_get_audit.assert_not_called()

    def test_superadmin_workspace_filter_fails_closed_on_exception(self):
        super_u = {"username": "superadmin", "role": "superadmin"}
        with patch("app.current_user", return_value=super_u), \
             patch("app.is_superadmin", return_value=True), \
             patch.object(db, "get_workspaces", return_value=[{"id": "OM", "name": "O&M", "name_ar": "التشغيل"}]), \
             patch.object(db, "get_projects", side_effect=RuntimeError("DB error")), \
             patch.object(db, "get_audit_log") as mock_get_audit:
            resp = self.client.get("/api/audit?workspace_id=OM")
            self.assertEqual(resp.status_code, 500)
            mock_get_audit.assert_not_called()

    def test_scoped_admin_sees_own_projects_including_superadmin_and_null_proj_for_dept_users_only(self):
        """Simulate full dataset with ENG, OM, superadmin, and NULL project_id login rows."""
        ws_admin = {"username": "om_admin", "role": "admin"}
        all_dataset = [
            {"id": 1, "ts": "2026-06-01 09:00:00", "username": "om_user1", "action": "ADD", "project_id": "OM-1", "doc_no": "OM-RFI-01"},
            {"id": 2, "ts": "2026-06-01 09:05:00", "username": "superadmin", "action": "EDIT", "project_id": "OM-1", "doc_no": "OM-RFI-01"},
            {"id": 3, "ts": "2026-06-01 09:10:00", "username": "om_user1", "action": "LOGIN", "project_id": None, "doc_no": None},
            {"id": 4, "ts": "2026-06-01 09:15:00", "username": "eng_user1", "action": "ADD", "project_id": "ENG-1", "doc_no": "ENG-RFI-01"},
            {"id": 5, "ts": "2026-06-01 09:20:00", "username": "eng_user1", "action": "LOGIN", "project_id": None, "doc_no": None},
            {"id": 6, "ts": "2026-06-01 09:25:00", "username": "superadmin", "action": "LOGIN", "project_id": None, "doc_no": None},
        ]

        def fake_scoped_get_audit_log(
            project_id=None, username=None, action=None, limit=100, offset=0,
            allowed_project_ids=None, allowed_usernames=None, search=None,
            date_from=None, date_to=None, scope_mode=None, include_total=False,
        ):
            self.assertEqual(scope_mode, "workspace_admin")
            self.assertEqual(allowed_project_ids, ["OM-1"])
            self.assertEqual(allowed_usernames, ["om_admin", "om_user1"])
            filtered = [
                r for r in all_dataset
                if (r["project_id"] in allowed_project_ids)
                or (r["project_id"] is None and r["username"] in allowed_usernames)
            ]
            return (filtered[offset:offset + limit], len(filtered)) if include_total else filtered

        with patch("app.current_user", return_value=ws_admin), \
             patch("app.is_superadmin", return_value=False), \
             patch.object(db, "is_user_workspace_admin", return_value=True), \
             patch.object(db, "get_admin_workspaces_for_user", return_value=["OM"]), \
             patch.object(db, "get_projects", return_value=[{"id": "OM-1", "name": "OM Contract 1", "code": "OM1"}]), \
             patch.object(db, "get_users_for_admin", return_value=[{"username": "om_admin"}, {"username": "om_user1"}]), \
             patch.object(db, "get_audit_log", side_effect=fake_scoped_get_audit_log), \
             patch.object(db, "get_audit_actions", return_value=["ADD", "EDIT", "LOGIN"]):
            resp = self.client.get("/api/audit")
            self.assertEqual(resp.status_code, 200)
            data = resp.get_json()
            ids = [r["id"] for r in data["rows"]]
            # Sees OM-1 by om_user1 (1), OM-1 by superadmin (2), and NULL-project LOGIN by om_user1 (3)
            self.assertEqual(ids, [1, 2, 3])
            # NEVER sees ENG-1 (4), eng_user1 LOGIN (5), or superadmin LOGIN (6)
            self.assertNotIn(4, ids)
            self.assertNotIn(5, ids)
            self.assertNotIn(6, ids)
            self.assertEqual(data["total"], 3)
            self.assertFalse(data["has_more"])
            self.assertNotIn("workspaces", data)

    def test_malformed_dates_rejected_with_400(self):
        super_u = {"username": "superadmin", "role": "superadmin"}
        with patch("app.current_user", return_value=super_u), \
             patch("app.is_superadmin", return_value=True):
            for bad_qs in [
                "date_from=2026-13-01",
                "date_from=2026-02-30",
                "date_from=2026-1-1",
                "date_from=not-a-date",
                "date_to=2026/05/01",
                "date_to=2026-04-31",
            ]:
                resp = self.client.get(f"/api/audit?{bad_qs}")
                self.assertEqual(resp.status_code, 400, f"Expected 400 for {bad_qs}")

    def test_query_params_clamping_and_pagination_metadata(self):
        super_u = {"username": "superadmin", "role": "superadmin"}
        captured = {}

        def fake_get_audit_log(**kwargs):
            captured.update(kwargs)
            rows = [{"id": i, "ts": "2026-06-01 10:00:00", "username": "u", "action": "ADD"} for i in range(25)]
            return rows, 60

        with patch("app.current_user", return_value=super_u), \
             patch("app.is_superadmin", return_value=True), \
             patch.object(db, "get_workspaces", return_value=[{"id": "ENG", "name": "Engineering", "name_ar": "الهندسة"}]), \
             patch.object(db, "get_audit_log", side_effect=fake_get_audit_log), \
             patch.object(db, "get_all_users", return_value=[{"username": "u"}]), \
             patch.object(db, "get_projects", return_value=[]), \
             patch.object(db, "get_audit_actions", return_value=["ADD"]):
            # Test limit < 25 clamped to 25, negative offset clamped to 0, q truncated to 120 chars
            long_q = "x" * 180
            resp = self.client.get(f"/api/audit?q={long_q}&limit=5&offset=-20&date_from=2026-06-01&date_to=2026-06-30")
            self.assertEqual(resp.status_code, 200)
            data = resp.get_json()
            self.assertEqual(captured["limit"], 25)
            self.assertEqual(captured["offset"], 0)
            self.assertEqual(len(captured["search"]), 120)
            self.assertEqual(captured["date_from"], "2026-06-01")
            self.assertEqual(captured["date_to"], "2026-06-30")
            self.assertEqual(data["total"], 60)
            self.assertEqual(data["limit"], 25)
            self.assertEqual(data["offset"], 0)
            self.assertTrue(data["has_more"])
            self.assertEqual(data["workspaces"], [{"id": "ENG", "name": "Engineering", "name_ar": "الهندسة"}])

            # Test limit > 200 clamped to 200 and has_more=False on last page
            resp2 = self.client.get("/api/audit?limit=999&offset=40")
            self.assertEqual(resp2.status_code, 200)
            data2 = resp2.get_json()
            self.assertEqual(captured["limit"], 200)
            self.assertEqual(captured["offset"], 40)
            self.assertFalse(data2["has_more"])


class TestAuditUiParityAndScriptSyntax(unittest.TestCase):
    """Verify UI parity across all 3 Audit views, EN/AR action translations, and JS syntax."""

    def _render_dashboard_html(self, active_ws_id, lang, role="superadmin"):
        u = {"username": "tester", "role": role, "primary_workspace": active_ws_id}
        ws_list = [
            {"id": "ENG", "code": "ENG", "name": "Engineering", "name_ar": "الهندسة", "icon": "🏗️", "type": "epc"},
            {"id": "OM", "code": "OM", "name": "O&M", "name_ar": "التشغيل والصيانة", "icon": "🔧", "type": "om"},
            {"id": "HSE", "code": "HSE", "name": "HSE", "name_ar": "السلامة", "icon": "🦺", "type": "hse"},
        ]
        with patch.object(db, "get_user_workspaces", return_value=ws_list), \
             patch.object(db, "get_projects_for_user", return_value=[]), \
             patch.object(db, "get_workspaces", return_value=ws_list), \
             patch.object(db, "get_workspace", side_effect=lambda wid: next((w for w in ws_list if w["id"] == wid), ws_list[0])):
            return html_render.render_dashboard(u, active_ws_id=active_ws_id, lang=lang)

    def test_all_three_audit_views_have_search_dates_clear_total_and_action_helper(self):
        for lang in ("en", "ar"):
            # 1. Main Dashboard (#tab-audit)
            eng_html = self._render_dashboard_html("ENG", lang, role="superadmin")
            for token in (
                'id="aud-q"', 'id="aud-from"', 'id="aud-to"', 'id="aud-clear"',
                'id="aud-ws"', 'id="aud-count"', 'debouncedAudit()', 'clearAuditFilters()',
                'window.tAuditAction', 'dash.aud_showing_range',
            ):
                self.assertIn(token, eng_html, f"Missing {token} in ENG ({lang})")

            # Non-superadmin should NOT have workspace dropdown #aud-ws
            eng_admin_html = self._render_dashboard_html("ENG", lang, role="admin")
            self.assertNotIn('id="aud-ws"', eng_admin_html)

            # 2. O&M Dashboard (#tab-om-audit)
            om_html = self._render_dashboard_html("OM", lang, role="superadmin")
            for token in (
                'id="om-aud-q"', 'id="om-aud-from"', 'id="om-aud-to"', 'id="om-aud-clear"',
                'id="om-aud-count"', 'debouncedOmAudit()', 'clearOmAuditFilters()',
                'window.tAuditAction', 'dash.aud_showing_range',
            ):
                self.assertIn(token, om_html, f"Missing {token} in OM ({lang})")

            # 3. HSE Dashboard (#tab-hse-audit)
            hse_html = self._render_dashboard_html("HSE", lang, role="superadmin")
            for token in (
                'id="hse-aud-q"', 'id="hse-aud-from"', 'id="hse-aud-to"', 'id="hse-aud-clear"',
                'id="hse-aud-count"', 'id="hse-aud-page"', 'debouncedHseAudit()', 'clearHseAuditFilters()',
                'window.tAuditAction', 'dash.aud_showing_range',
            ):
                self.assertIn(token, hse_html, f"Missing {token} in HSE ({lang})")

    def test_audit_action_localization_en_ar_and_fallback(self):
        required_actions = [
            "ADD", "EDIT", "DELETE", "BULK_SUBTAB", "DOC_VIEW", "DRIVE_LINK_CLICK",
            "FILE_VIEW", "FILE_DOWNLOAD", "FILE_UPLOAD", "FILE_REJECTED",
            "DRIVE_LINK_COPY", "DRIVE_OPEN_EXTERNAL", "EXPORT_EXCEL", "EXPORT_PDF",
            "IMPORT_EXCEL", "IMPORT_PROJECT", "LOGIN", "LOGOUT", "LOGIN_FAIL",
            "USER_ADD", "USER_UPDATE", "USER_DELETE", "WORKSPACE_CREATE",
            "WORKSPACE_UPDATE", "PROJECT_CREATE", "PROJECT_EDIT", "PROJECT_DELETE",
            "PR_ITEMS_SAVE", "PR_DOCX_IMPORT", "DRIVE_SYNC", "PROJECT VIEW",
        ]
        for act in required_actions:
            en_val = i18n.t_audit_action(act, "en")
            ar_val = i18n.t_audit_action(act, "ar")
            self.assertTrue(en_val and en_val != "undefined", f"Missing EN label for {act}")
            self.assertTrue(ar_val and ar_val != "undefined", f"Missing AR label for {act}")
            self.assertNotEqual(en_val, ar_val, f"AR label should differ from EN for {act}")

        # Unknown action falls back safely to raw string
        self.assertEqual(i18n.t_audit_action("CUSTOM_FUTURE_EVENT", "en"), "CUSTOM_FUTURE_EVENT")
        self.assertEqual(i18n.t_audit_action("CUSTOM_FUTURE_EVENT", "ar"), "CUSTOM_FUTURE_EVENT")

    def test_inline_scripts_pass_node_check_en_and_ar(self):
        node_bin = shutil.which("node")
        if not node_bin:
            self.skipTest("node binary not available on PATH")

        script_re = re.compile(r"<script(?:\s[^>]*)?>(.*?)</script>", re.DOTALL | re.IGNORECASE)
        checked_blocks = 0

        for ws_id in ("ENG", "OM", "HSE"):
            for lang in ("en", "ar"):
                html = self._render_dashboard_html(ws_id, lang, role="superadmin")
                blocks = script_re.findall(html)
                self.assertGreater(len(blocks), 0, f"No <script> blocks in {ws_id} ({lang})")
                for idx, code in enumerate(blocks):
                    if not code.strip():
                        continue
                    with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
                        tf.write(code)
                        tmp_path = tf.name
                    try:
                        res = subprocess.run(
                            [node_bin, "--check", tmp_path],
                            capture_output=True, text=True, timeout=15,
                        )
                        self.assertEqual(
                            res.returncode, 0,
                            f"node --check failed for {ws_id} ({lang}) script #{idx}:\n{res.stderr}",
                        )
                        checked_blocks += 1
                    finally:
                        try:
                            os.remove(tmp_path)
                        except OSError:
                            pass

        self.assertGreaterEqual(checked_blocks, 6)


if __name__ == "__main__":
    unittest.main(verbosity=2)

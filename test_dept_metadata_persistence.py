import json
import os
import unittest
from unittest.mock import patch

os.environ.setdefault("SECRET_KEY", "test_secret_key_12345678901234567890123456789012")

import db
import html_render
import i18n
from app import app
import blueprints.users as users_mod


class InMemoryWorkspaceStore:
    """Minimal in-memory store simulating PostgreSQL workspaces INSERT ON CONFLICT DO NOTHING & UPDATE."""

    def __init__(self):
        self.rows = {}

    def exe(self, sql, params=None):
        s = " ".join((sql or "").split())
        if s.startswith("INSERT INTO workspaces"):
            if "WHERE NOT EXISTS" in s and len(params) == 11:
                ws_id, code, name, name_ar, icon, ws_type, s_ord, desc, chk_id, chk_code, chk_name = params
                exists = any(
                    r["id"].upper() == chk_id.upper()
                    or r["code"].upper() == chk_code.upper()
                    or r["name"].lower() == chk_name.lower()
                    for r in self.rows.values()
                )
                if not exists and ws_id not in self.rows:
                    self.rows[ws_id] = {
                        "id": ws_id,
                        "code": code,
                        "name": name,
                        "name_ar": name_ar,
                        "icon": icon,
                        "type": ws_type,
                        "sort_order": s_ord,
                        "is_active": True,
                        "description": desc or "",
                    }
                return
            ws_id, code, name, name_ar, icon, ws_type, sort_order, desc = params
            if "ON CONFLICT (id) DO NOTHING" in s:
                if ws_id not in self.rows:
                    self.rows[ws_id] = {
                        "id": ws_id,
                        "code": code,
                        "name": name,
                        "name_ar": name_ar,
                        "icon": icon,
                        "type": ws_type,
                        "sort_order": sort_order,
                        "is_active": True,
                        "description": desc or "",
                    }
            elif "ON CONFLICT(id) DO UPDATE" in s:
                self.rows[ws_id] = {
                    "id": ws_id,
                    "code": code,
                    "name": name,
                    "name_ar": name_ar,
                    "icon": icon,
                    "type": ws_type,
                    "sort_order": sort_order,
                    "is_active": True,
                    "description": desc or "",
                }
        elif s.startswith("UPDATE workspaces SET "):
            # Parse simple db.update_workspace SQL: UPDATE workspaces SET f1 = %s, ... WHERE id = %s
            set_part, where_part = s[len("UPDATE workspaces SET "):].split(" WHERE id = %s")
            ws_id = params[-1]
            if ws_id in self.rows:
                assignments = [a.strip() for a in set_part.split(",")]
                for idx, assign in enumerate(assignments):
                    col = assign.split("=")[0].strip()
                    self.rows[ws_id][col] = params[idx]

    def get_all(self, active_only=True):
        items = list(self.rows.values())
        if active_only:
            items = [r for r in items if r.get("is_active", True)]
        return sorted(items, key=lambda r: (r.get("sort_order", 0), r.get("id", "")))

    def get_one(self, ws_id):
        return self.rows.get(ws_id)


class TestDepartmentMetadataPersistence(unittest.TestCase):
    def setUp(self):
        self.app = app
        self.app.config["TESTING"] = True

    def test_01_startup_seeding_is_non_destructive_across_restarts(self):
        """Repeated _ensure_workspaces() runs must never overwrite customized fields on ENG, OM, HR, or custom depts."""
        store = InMemoryWorkspaceStore()
        with patch.object(db, "exe", side_effect=store.exe):
            # Initial boot seed
            db._ensure_workspaces()
            self.assertIn("ENG", store.rows)
            self.assertIn("OM", store.rows)
            self.assertIn("HR", store.rows)

            # Admin edits ENG, OM, HR, and creates custom QA
            db.update_workspace(
                "ENG",
                code="PENG",
                name="Projects & Engineering",
                name_ar="المشاريع والهندسة",
                icon="📁",
                sort_order=4,
                is_active=True,
                description="Custom Engineering & Projects description",
            )
            db.update_workspace(
                "OM",
                code="FM-OM",
                name="Facilities & O&M",
                name_ar="المرافق والتشغيل",
                icon="🔧",
                sort_order=1,
                is_active=True,
                description="Custom O&M description",
            )
            db.update_workspace(
                "HR",
                code="PEOPLE",
                name="People & Culture",
                name_ar="الأفراد والثقافة",
                icon="📁",
                sort_order=2,
                is_active=False,
                description="",
            )
            db.create_workspace(
                "QA",
                "QA",
                "Quality Assurance",
                "توكيد الجودة",
                icon="🔬",
                ws_type="general",
                sort_order=9,
                description="QA & ISO Compliance",
            )

            # Simulate 3 consecutive Railway deployments / container restarts
            for _ in range(3):
                db._ensure_workspaces()

            eng = store.rows["ENG"]
            self.assertEqual(eng["code"], "PENG")
            self.assertEqual(eng["name"], "Projects & Engineering")
            self.assertEqual(eng["name_ar"], "المشاريع والهندسة")
            self.assertEqual(eng["icon"], "📁")
            self.assertEqual(eng["sort_order"], 4)
            self.assertEqual(eng["description"], "Custom Engineering & Projects description")

            om = store.rows["OM"]
            self.assertEqual(om["code"], "FM-OM")
            self.assertEqual(om["name"], "Facilities & O&M")
            self.assertEqual(om["name_ar"], "المرافق والتشغيل")
            self.assertEqual(om["sort_order"], 1)
            self.assertEqual(om["description"], "Custom O&M description")

            hr = store.rows["HR"]
            self.assertEqual(hr["code"], "PEOPLE")
            self.assertEqual(hr["name"], "People & Culture")
            self.assertEqual(hr["name_ar"], "الأفراد والثقافة")
            self.assertEqual(hr["icon"], "📁")
            self.assertEqual(hr["sort_order"], 2)
            self.assertFalse(hr["is_active"])
            self.assertEqual(hr["description"], "")

            qa = store.rows["QA"]
            self.assertEqual(qa["name"], "Quality Assurance")
            self.assertEqual(qa["name_ar"], "توكيد الجودة")
            self.assertEqual(qa["description"], "QA & ISO Compliance")

    def test_02_api_workspaces_lifecycle_and_permission_guards(self):
        """Superadmin can create, edit, toggle active, and reorder; non-superadmin is rejected with 403."""
        store = InMemoryWorkspaceStore()

        # Non-superadmin rejected
        for role in ("admin", "editor", "viewer"):
            with app.test_request_context("/api/workspaces", method="POST", json={"action": "update", "id": "ENG", "name": "Hacked"}):
                with patch("auth.current_user", return_value={"username": "u1", "role": role}), \
                     patch("blueprints.users.current_user", return_value={"username": "u1", "role": role}):
                    resp = users_mod.api_workspaces()
                    status = resp[1] if isinstance(resp, tuple) else resp.status_code
                    self.assertEqual(status, 403)

        # Superadmin full lifecycle + restart simulation
        with patch.object(db, "exe", side_effect=store.exe), \
             patch.object(db, "get_workspace", side_effect=store.get_one), \
             patch.object(db, "get_workspaces", side_effect=store.get_all), \
             patch.object(db, "get_projects", return_value=[]), \
             patch.object(db, "log_action"):
            db._ensure_workspaces()

            # 1. Create custom dept
            with app.test_request_context("/api/workspaces", method="POST", json={
                "action": "add",
                "id": "LEGAL",
                "code": "LGL",
                "name": "Legal & Contracts",
                "name_ar": "الشئون القانونية",
                "description": "Contracts & claims",
                "icon": "📋",
                "sort_order": 10,
            }):
                with patch("auth.current_user", return_value={"username": "admin", "role": "superadmin"}), \
                     patch("blueprints.users.current_user", return_value={"username": "admin", "role": "superadmin"}):
                    resp = users_mod.api_workspaces()
                    data = json.loads((resp[0] if isinstance(resp, tuple) else resp).get_data(as_text=True))
                    self.assertTrue(data.get("ok"))

            # 2. Rename ENG & toggle HR inactive
            with app.test_request_context("/api/workspaces", method="POST", json={
                "action": "update",
                "id": "ENG",
                "code": "ENG",
                "name": "Projects & Engineering",
                "name_ar": "المشاريع والهندسة",
                "description": "Updated EPC & Design",
                "icon": "📁",
            }):
                with patch("auth.current_user", return_value={"username": "admin", "role": "superadmin"}), \
                     patch("blueprints.users.current_user", return_value={"username": "admin", "role": "superadmin"}):
                    resp = users_mod.api_workspaces()
                    data = json.loads((resp[0] if isinstance(resp, tuple) else resp).get_data(as_text=True))
                    self.assertTrue(data.get("ok"))

            with app.test_request_context("/api/workspaces", method="POST", json={
                "action": "update",
                "id": "HR",
                "is_active": False,
            }):
                with patch("auth.current_user", return_value={"username": "admin", "role": "superadmin"}), \
                     patch("blueprints.users.current_user", return_value={"username": "admin", "role": "superadmin"}):
                    resp = users_mod.api_workspaces()
                    data = json.loads((resp[0] if isinstance(resp, tuple) else resp).get_data(as_text=True))
                    self.assertTrue(data.get("ok"))

            # 3. Simulated restart
            db._ensure_workspaces()
            self.assertEqual(store.rows["ENG"]["name"], "Projects & Engineering")
            self.assertEqual(store.rows["ENG"]["name_ar"], "المشاريع والهندسة")
            self.assertEqual(store.rows["ENG"]["icon"], "📁")
            self.assertFalse(store.rows["HR"]["is_active"])
            self.assertEqual(store.rows["LEGAL"]["name"], "Legal & Contracts")

    def test_03_launchpad_and_switcher_render_persisted_en_and_ar(self):
        """Launchpad and workspace switcher render customized EN/AR names, descriptions, and 📁 icon."""
        custom_ws = [
            {
                "id": "ENG",
                "code": "PENG",
                "name": "Projects & Engineering",
                "name_ar": "المشاريع والهندسة",
                "icon": "📁",
                "type": "engineering",
                "sort_order": 1,
                "is_active": True,
                "description": "Custom Engineering Submittals",
            },
            {
                "id": "OM",
                "code": "O&M",
                "name": "Facilities Operations",
                "name_ar": "إدارة المرافق",
                "icon": "⚙️",
                "type": "om",
                "sort_order": 2,
                "is_active": True,
                "description": "Custom O&M Contracts",
            },
            {
                "id": "QA",
                "code": "QA",
                "name": "Quality Assurance",
                "name_ar": "توكيد الجودة",
                "icon": "📁",
                "type": "general",
                "sort_order": 3,
                "is_active": True,
                "description": "ISO & QA Audits",
            },
        ]
        user = {"username": "admin", "role": "superadmin", "primary_workspace": "ENG"}

        with patch.object(db, "get_workspaces", return_value=custom_ws), \
             patch.object(db, "get_user_workspaces", return_value=custom_ws), \
             patch.object(db, "get_projects_for_user", return_value=[]):
            html_en = html_render.render_launchpad(user, lang="en")
            self.assertIn('dir="ltr"', html_en)
            self.assertIn("Projects &amp; Engineering", html_en)
            self.assertIn("Custom Engineering Submittals", html_en)
            self.assertIn("Facilities Operations", html_en)
            self.assertIn("Quality Assurance", html_en)
            self.assertIn('<div class="hc-icon">📁</div>', html_en)

            html_ar = html_render.render_launchpad(user, lang="ar")
            self.assertIn('dir="rtl"', html_ar)
            self.assertIn("المشاريع والهندسة", html_ar)
            self.assertIn("إدارة المرافق", html_ar)
            self.assertIn("توكيد الجودة", html_ar)

            sw_en = html_render._workspace_switcher_html(user, active_ws_id="ENG", lang="en")
            self.assertIn("Projects & Engineering", sw_en)
            self.assertIn("Facilities Operations", sw_en)
            self.assertIn("Quality Assurance", sw_en)

            sw_ar = html_render._workspace_switcher_html(user, active_ws_id="ENG", lang="ar")
            self.assertIn("المشاريع والهندسة", sw_ar)
            self.assertIn("إدارة المرافق", sw_ar)
            self.assertIn("توكيد الجودة", sw_ar)

    def test_04_get_user_workspaces_selects_description(self):
        """Non-superadmin get_user_workspaces query includes w.description."""
        captured = {}

        def fake_q(sql, params=None, one=False):
            captured["sql"] = sql
            return []

        with patch.object(db, "get_user", return_value={"username": "eng1", "role": "editor"}), \
             patch.object(db, "q", side_effect=fake_q):
            db.get_user_workspaces("eng1")
        self.assertIn("description", captured.get("sql", ""))

    def test_05_admin_ui_does_not_force_suffixes_or_hardcode_csv_dept(self):
        """Admin JS respects persisted workspace names without appending (O&M)/(HSE) or hardcoding CSV deptName."""
        js = html_render.SHARED_JS
        self.assertNotIn("if (id === 'HSE' && !name.includes('(HSE)'))", js)
        self.assertNotIn("if (id === 'OM' && !name.includes('(O&M)'))", js)
        self.assertNotIn("=== 'OM' ? 'Operation & Maintenance' : 'Engineering & Projects'", js)
        self.assertIn("toggleDepartmentActive", js)

    def test_06_m1_seed_dedupe_prevents_duplicate_legacy_code_or_name(self):
        """M1: _ensure_workspaces() does not duplicate defaults when legacy id has matching code or name."""
        store = InMemoryWorkspaceStore()
        # Legacy row for HR under a different ID, and custom name matching Procurement
        store.rows["LEGACY_HR"] = {
            "id": "LEGACY_HR",
            "code": "HR",
            "name": "Legacy People Ops",
            "name_ar": "شئون الأفراد",
            "icon": "📁",
            "type": "hr",
            "sort_order": 3,
            "is_active": True,
            "description": "Custom legacy HR desc",
        }
        store.rows["LEGACY_PROC"] = {
            "id": "LEGACY_PROC",
            "code": "PR-OLD",
            "name": "Procurement",
            "name_ar": "المشتريات القديمة",
            "icon": "📦",
            "type": "procurement",
            "sort_order": 5,
            "is_active": True,
            "description": "Custom legacy Proc desc",
        }
        with patch.object(db, "exe", side_effect=store.exe):
            db._ensure_workspaces()
            db._ensure_workspaces()

        self.assertNotIn("HR", store.rows)
        self.assertNotIn("PROC", store.rows)
        self.assertEqual(store.rows["LEGACY_HR"]["name"], "Legacy People Ops")
        self.assertEqual(store.rows["LEGACY_HR"]["description"], "Custom legacy HR desc")
        self.assertEqual(store.rows["LEGACY_PROC"]["code"], "PR-OLD")
        self.assertEqual(store.rows["LEGACY_PROC"]["description"], "Custom legacy Proc desc")

    def test_07_m2_cannot_deactivate_eng_or_last_active_workspace(self):
        """M2: /api/workspaces rejects deactivating ENG or the last remaining active workspace with 400."""
        store = InMemoryWorkspaceStore()
        store.rows["ENG"] = {
            "id": "ENG", "code": "ENG", "name": "Engineering", "name_ar": "الهندسة",
            "icon": "🏗️", "type": "engineering", "sort_order": 1, "is_active": True, "description": ""
        }
        store.rows["OM"] = {
            "id": "OM", "code": "O&M", "name": "O&M", "name_ar": "الصيانة",
            "icon": "⚙️", "type": "om", "sort_order": 2, "is_active": True, "description": ""
        }

        with patch.object(db, "exe", side_effect=store.exe), \
             patch.object(db, "get_workspace", side_effect=store.get_one), \
             patch.object(db, "get_workspaces", side_effect=store.get_all), \
             patch.object(db, "log_action"):
            # Reject deactivating ENG
            with app.test_request_context("/api/workspaces", method="POST", json={
                "action": "update", "id": "ENG", "is_active": False
            }):
                with patch("auth.current_user", return_value={"username": "admin", "role": "superadmin"}), \
                     patch("blueprints.users.current_user", return_value={"username": "admin", "role": "superadmin"}):
                    resp = users_mod.api_workspaces()
                    status = resp[1] if isinstance(resp, tuple) else resp.status_code
                    self.assertEqual(status, 400)
                    self.assertTrue(store.rows["ENG"]["is_active"])

            # Reject deactivating OM if ENG is already inactive (OM is last active)
            store.rows["ENG"]["is_active"] = False
            with app.test_request_context("/api/workspaces", method="POST", json={
                "action": "update", "id": "OM", "is_active": False
            }):
                with patch("auth.current_user", return_value={"username": "admin", "role": "superadmin"}), \
                     patch("blueprints.users.current_user", return_value={"username": "admin", "role": "superadmin"}):
                    resp = users_mod.api_workspaces()
                    status = resp[1] if isinstance(resp, tuple) else resp.status_code
                    self.assertEqual(status, 400)
                    self.assertTrue(store.rows["OM"]["is_active"])

    def test_08_l3_rejects_non_boolean_is_active(self):
        """L3: /api/workspaces rejects non-boolean is_active values (e.g. 'false', 1) with HTTP 400."""
        store = InMemoryWorkspaceStore()
        store.rows["OM"] = {
            "id": "OM", "code": "O&M", "name": "O&M", "name_ar": "الصيانة",
            "icon": "⚙️", "type": "om", "sort_order": 2, "is_active": True, "description": ""
        }
        with patch.object(db, "exe", side_effect=store.exe), \
             patch.object(db, "get_workspace", side_effect=store.get_one), \
             patch.object(db, "log_action"):
            for bad_val in ("false", "true", 0, 1, "yes"):
                with app.test_request_context("/api/workspaces", method="POST", json={
                    "action": "update", "id": "OM", "is_active": bad_val
                }):
                    with patch("auth.current_user", return_value={"username": "admin", "role": "superadmin"}), \
                         patch("blueprints.users.current_user", return_value={"username": "admin", "role": "superadmin"}):
                        resp = users_mod.api_workspaces()
                        status = resp[1] if isinstance(resp, tuple) else resp.status_code
                        self.assertEqual(status, 400)
                        self.assertTrue(store.rows["OM"]["is_active"])

    def test_09_m3_l1_m2_frontend_csv_quotes_and_toggle_guards(self):
        """M3/L1/M2: CSV export escapes quotes in deptName; ENG toggle omitted; confirm + null guard present."""
        js = html_render.SHARED_JS
        self.assertIn('String(deptName || \'\').replace(/"/g, \'""\')', js)
        self.assertIn("const toggleBtnHtml = isEng", js)
        self.assertIn("if (!confirm(msg)) return;", js)
        self.assertIn("if (!res) return;", js)


if __name__ == "__main__":
    unittest.main()

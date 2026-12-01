import os
import re
import subprocess
import tempfile
import unittest

import html_render
import i18n


def _extract_scripts(html_str):
    return re.findall(r"<script(?:\s[^>]*)?>(.*?)</script>", html_str, flags=re.S | re.I)


class TestAdminPanelUX(unittest.TestCase):
    def test_three_admin_tabs_present_en_and_ar(self):
        for lang in ("en", "ar"):
            shared = html_render._shared_js_html(lang)
            self.assertIn('id="admin-tab-btn-users"', shared)
            self.assertIn('id="admin-tab-btn-depts"', shared)
            self.assertIn('id="admin-tab-btn-tools"', shared)
            self.assertIn("switchAdminTab('users')", shared)
            self.assertIn("switchAdminTab('depts')", shared)
            self.assertIn("switchAdminTab('tools')", shared)
            self.assertIn("toolsView.id = 'admin-view-tools'", shared)
            self.assertIn("usersView.id = 'admin-view-users'", shared)
            self.assertIn("deptsView.id = 'admin-view-depts'", shared)

    def test_master_drive_and_gap_audit_only_in_drive_and_tools_tab(self):
        js = html_render.SHARED_JS
        # Single instance of Master Drive Root card & Gap Audit card
        self.assertEqual(js.count("masterDriveCard.id = 'admin-master-drive-card'"), 1)
        self.assertEqual(js.count("auditCard.id = 'admin-audit-card'"), 1)
        # Both appended to toolsView, NOT body or usersView or deptsView
        self.assertIn("toolsView.appendChild(masterDriveCard);", js)
        self.assertIn("toolsView.appendChild(auditCard);", js)
        self.assertNotIn("body.appendChild(masterDriveCard);", js)
        self.assertNotIn("usersView.appendChild(auditCard);", js)
        # Preserved element IDs and handlers
        for expected in (
            'id="admin-master-drive-root-id"',
            'id="btn-save-master-drive-root"',
            'id="btn-init-all-drive"',
            'id="admin-master-drive-status"',
            'id="admin-master-drive-source"',
            'onclick="saveMasterDriveRoot(this)"',
            'onclick="initAllDriveFolders(this)"',
            'id="audit-proj"',
            'id="audit-dt"',
            'id="audit-result"',
            'onclick="runSequenceAudit()"',
        ):
            self.assertIn(expected, js)

    def test_users_toolbar_consolidated_and_no_inline_gap_audit_button(self):
        js = html_render.SHARED_JS
        m = re.search(r"toolbar\.innerHTML\s*=\s*`(.*?)`;", js, flags=re.S)
        self.assertIsNotNone(m, "Admin users toolbar HTML not found")
        tb = m.group(1)
        self.assertIn('id="admin-user-search"', tb)
        self.assertIn('id="admin-dept-filter"', tb)
        self.assertIn('id="admin-role-filter"', tb)
        self.assertIn('onclick="toggleAddUserCard()"', tb)
        self.assertIn('onclick="exportUsersCSV()"', tb)
        self.assertNotIn("toggleAuditCard()", tb)

    def test_sticky_thead_and_consistent_header_counter(self):
        js = html_render.SHARED_JS
        self.assertIn("tblWrap.className = 'user-tbl-wrap user-tbl-scroll';", js)
        self.assertIn("function updateAdminHeaderCount(filteredCount)", js)
        self.assertIn("updateAdminHeaderCount(filteredUsers.length);", js)
        self.assertIn("updateAdminHeaderCount();", js)
        # Sticky thead CSS in html_render.py
        with open("html_render.py", encoding="utf-8") as f:
            src = f.read()
        self.assertGreaterEqual(src.count(".user-tbl thead th"), 2)
        self.assertGreaterEqual(src.count("position: sticky;"), 2)
        self.assertGreaterEqual(src.count(".user-tbl-wrap.user-tbl-scroll"), 2)

    def test_departments_table_border_fix_and_compact_layout(self):
        js = html_render.SHARED_JS
        # Must NOT put display:flex directly on <td> (breaks bottom border alignment)
        self.assertNotIn('<td style="font-weight:700;display:flex;align-items:center;gap:10px;">', js)
        self.assertIn('class="dept-name-cell"', js)
        self.assertIn('class="user-tbl dept-tbl"', js)
        self.assertIn('class="dept-desc-cell"', js)
        self.assertIn('class="uact-btn dept-act-btn"', js)

    def test_user_row_role_and_compact_actions(self):
        js = html_render.SHARED_JS
        # Role column must NOT show "1 Dept" / "2 Depts"
        self.assertNotIn("admin.dept_count_one", js)
        self.assertNotIn("admin.dept_count_many", js)
        # Compact uniform action pills & icon buttons
        self.assertIn("adm-act-pill adm-act-pill-drive", js)
        self.assertIn("adm-act-pill adm-act-pill-dl", js)
        self.assertIn("adm-act-pill adm-act-pill-perm", js)
        self.assertIn("adm-act-icon", js)
        self.assertIn("adm-role-badge", js)

    def test_permissions_modal_header_superadmin_and_dept_filter(self):
        js = html_render.SHARED_JS
        self.assertIn('id="perm-dept-filter"', js)
        self.assertIn("function setPermDeptFilter(wsId)", js)
        self.assertIn('class="perm-header-meta"', js)
        self.assertIn('class="perm-header-note"', js)
        self.assertIn("const isTargetSuperAdmin = (u.role === 'superadmin' || isProtected);", js)
        self.assertIn('data-ws="${escHtml(pWsId)}"', js)

    def test_no_hardcoded_mixed_bilingual_strings_in_en(self):
        en_shared = html_render._shared_js_html("en")
        forbidden_mixed = [
            "Done (إتمام)",
            "إتمام (Done)",
            "(كود القسم)",
            "(اسم القسم بالإنجليزي)",
            "(اسم القسم بالعربي)",
            "(التعريف البسيط",
            "(أيقونة القسم)",
            "اضغط على أي أيقونة جاهزة",
            "Cancel (إلغاء)",
            "Update Department (حفظ التعديلات)",
            "Save Department (حفظ القسم)",
            "Add New Department (إضافة قسم جديد)",
        ]
        for bad in forbidden_mixed:
            self.assertNotIn(bad, en_shared, f"Found mixed bilingual string in EN render: {bad}")

        en_dict = i18n.TRANSLATIONS["en"]
        ar_dict = i18n.TRANSLATIONS["ar"]
        for key in (
            "admin.tab_tools",
            "admin.pill_drive",
            "admin.pill_dl_full",
            "admin.pill_dl_on",
            "admin.pill_dl_off",
            "admin.role_mixed_short",
            "perm.filter_all",
            "dept.btn_done",
            "dept.btn_cancel",
            "dept.btn_save",
            "dept.btn_update",
            "dept.form_add_title",
            "dept.lbl_code",
            "dept.lbl_name_en",
            "dept.lbl_name_ar",
            "dept.lbl_desc",
            "dept.lbl_icon",
            "dept.icon_hint",
        ):
            self.assertIn(key, en_dict, f"Missing EN key: {key}")
            self.assertIn(key, ar_dict, f"Missing AR key: {key}")
            self.assertIsNone(
                re.search(r"[\u0600-\u06FF]", en_dict[key]),
                f"Arabic characters leaked into EN key {key}: {en_dict[key]!r}",
            )

    def test_inline_js_passes_node_check_en_and_ar(self):
        for lang in ("en", "ar"):
            shared = html_render._shared_js_html(lang)
            scripts = _extract_scripts(shared)
            self.assertGreaterEqual(len(scripts), 1, f"Expected inline <script> in {lang}")
            combined = "\n;\n".join(scripts)
            with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tmp:
                tmp.write(combined)
                tmp_path = tmp.name
            try:
                res = subprocess.run(
                    ["node", "--check", tmp_path],
                    capture_output=True,
                    text=True,
                    timeout=15,
                )
                self.assertEqual(
                    res.returncode,
                    0,
                    f"node --check failed for lang={lang}:\n{res.stderr}",
                )
            finally:
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass


if __name__ == "__main__":
    unittest.main()

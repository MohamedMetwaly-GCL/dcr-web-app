import unittest
from unittest.mock import patch

import html_render
import i18n


class TestHubUXPolish(unittest.TestCase):
    def _mock_workspaces(self):
        return [
            {
                "id": "ENG",
                "code": "ENG",
                "name": "Projects & Engineering",
                "name_ar": "المشروعات الهندسية",
                "icon": "🏗️",
                "description": "EPC Submittals, Drawings, Material Approvals, IR, MIR, RFI & NOC Variation Orders.",
            },
            {
                "id": "OM",
                "code": "O&M",
                "name": "Operation & Maintenance (O&M)",
                "name_ar": "التشغيل والصيانة (O&M)",
                "icon": "⚙️",
                "description": "Facilities & Maintenance Contracts",
            },
            {
                "id": "HR",
                "code": "HR",
                "name": "Human Resources",
                "name_ar": "الموارد البشرية",
                "icon": "👥",
                "description": "Personnel archives, employee onboarding, credential files, attendance and corporate policies.",
            },
            {
                "id": "FIN",
                "code": "F&A",
                "name": "Finance & Accounting",
                "name_ar": "المالية والحسابات",
                "icon": "💰",
                "description": "Interim Payment Certificates (IPC), subcontractor invoices, project budgets and cost audits,",
            },
            {
                "id": "PROC",
                "code": "PROC.",
                "name": "Procurement",
                "name_ar": "المشتريات والتعاقدات",
                "icon": "🛒",
                "description": "Purchase Orders (PO), vendor quotations, material requisition packages and approved suppliers.",
            },
            {
                "id": "WH",
                "code": "WH",
                "name": "Warehousing",
                "name_ar": "المخازن والمستودعات",
                "icon": "🏬",
                "description": "Central store inventory, Material Receipt Notes (MRN), site dispatch and stock balances.",
            },
            {
                "id": "HSE",
                "code": "HSE",
                "name": "Health, Safety & Environment (HSE)",
                "name_ar": "السلامة والصحة المهنية والبيئة (HSE)",
                "icon": "🛡️",
                "description": "Occupational safety audits, site inspection checklists, incident registers and ISO certifications.",
            },
            {
                "id": "TND",
                "code": "TEND.",
                "name": "Tendering",
                "name_ar": "العطاءات والمناقصات",
                "icon": "📑",
                "description": "Tender submissions, BOQ bill of quantities, tender addendums, commercial bids and award tracking.",
            },
        ]

    def test_superadmin_en_copy_codes_summary_and_status_badges(self):
        user = {"username": "exec", "role": "superadmin", "primary_workspace": "ENG"}
        workspaces = self._mock_workspaces()

        def fake_projects(username, role, workspace_id=None):
            if workspace_id == "ENG":
                return [{"id": "P1"}]
            if workspace_id == "HSE":
                return [{"id": "P2"}]
            return []

        def fake_q(sql, params=None):
            if "GROUP BY project_id" in sql:
                return [{"project_id": "P1", "c": 8915}, {"project_id": "P2", "c": 230}]
            return []

        with patch("db.get_workspaces", return_value=workspaces), \
             patch("db.get_user_workspaces", return_value=workspaces), \
             patch("db.get_projects_for_user", side_effect=fake_projects), \
             patch("db.q", side_effect=fake_q):
            html = html_render.render_launchpad(user, lang="en")

        # 1. Standardized codes without trailing dots
        self.assertIn('<span class="hc-code bidi-ltr">PROC</span>', html)
        self.assertIn('<span class="hc-code bidi-ltr">TEND</span>', html)
        self.assertNotIn('>PROC.<', html)
        self.assertNotIn('>TEND.<', html)

        # 2. Duplicate (O&M) removed from title
        self.assertIn('<span class="hc-title">Operation &amp; Maintenance</span>', html)
        self.assertNotIn('Operation &amp; Maintenance (O&amp;M)', html)

        # 3. Standardized descriptions & punctuation
        self.assertIn("EPC Submittals, Drawings, Material Approvals, IR, MIR, RFI, NOC &amp; Variation Orders.", html)
        self.assertIn("Facilities &amp; Maintenance Contracts.", html)
        self.assertIn("Interim Payment Certificates (IPC), subcontractor invoices, project budgets and cost audits.", html)
        self.assertNotIn("cost audits,", html)
        self.assertIn("Tender submissions, Bill of Quantities (BOQ), tender addenda, commercial bids and award tracking.", html)

        # 4. Generalized subtitle & shortened headline
        self.assertIn("<h1>Company Workspaces</h1>", html)
        self.assertIn("Enterprise Document Control Hub", html)
        self.assertIn("Select your authorized workspace to access live departmental registers, documents, and workflows.", html)

        # 5. Executive summary pill (8 Workspaces, 9,145 Total Records)
        self.assertIn('id="hub-summary-pill"', html)
        self.assertIn('<strong class="bidi-ltr">8</strong> Workspaces', html)
        self.assertIn('<strong class="bidi-ltr">9,145</strong> Total Records', html)

        # 6. Primary badge tooltip
        self.assertIn('title="Default primary workspace"', html)
        self.assertIn('aria-label="Default primary workspace"', html)

        # 7. Active vs Ready badges (2 active: ENG, HSE; 6 ready: OM, HR, FIN, PROC, WH, TND)
        self.assertEqual(html.count('<span class="hc-status-pill active">● Active</span>'), 2)
        self.assertEqual(html.count('<span class="hc-status-pill ready">● Ready</span>'), 6)
        self.assertEqual(html.count('<span class="hc-status-pill locked">'), 0)

        # 8. CSS for ready pill and summary pill in light and dark modes
        self.assertIn(".hc-status-pill.ready", html)
        self.assertIn("body.dark .hc-status-pill.ready", html)
        self.assertIn(".hub-summary-pill", html)

        # 9. HUB-CARD-LAYOUT-02 & HUB-CORPORATE-POLISH-03: Unified Corporate Navy hover, neutral resting button, HSE single-line title, Dark Mode code contrast, flex alignment, KPI divider, HSE Records label
        self.assertIn("--btn-enter-bg: #f1f5f9;", html)
        self.assertIn("--btn-enter-bg: rgba(255, 255, 255, 0.05);", html)
        self.assertIn("--btn-enter-hover-bg: linear-gradient(135deg, #162a42 0%, #0f1d2e 100%);", html)
        self.assertIn("--btn-enter-hover-bg: linear-gradient(135deg, #1e3a5f 0%, #162a42 100%);", html)
        self.assertNotIn("--card-btn-hover-bg", html)
        self.assertIn('<span class="hc-title">Health, Safety &amp; Environment</span>', html)
        self.assertNotIn("Health, Safety &amp; Environment (HSE)", html)
        self.assertIn("body.dark .h-card.lit .hc-code", html)
        self.assertIn("--card-code-color-dark:#c4b5fd", html)
        self.assertIn("--card-code-color-dark:#a3e635", html)
        self.assertIn('<div class="hc-body">', html)
        self.assertIn('<div class="hc-footer">', html)
        self.assertIn("margin-top: auto;", html)
        self.assertIn("border-inline-start: 1px solid var(--kpi-pill-border);", html)
        # 10. HUB-FINAL-UX-04: Decoupled Legend, compact min-height, Dark Mode contrast, :focus-visible parity, and unified Records across all 8 cards
        self.assertIn('<span class="legend-lit">Authorized Workspace</span>', html)
        self.assertNotIn("Authorized Workspace (Active)", html)
        self.assertIn("min-height: 276px;", html)
        self.assertIn("body.dark .legend-dim", html)
        self.assertIn("--footer-text: #94a3b8;", html)
        self.assertIn(".h-card.lit:focus-visible .btn-enter-workspace", html)
        self.assertIn(".h-card.lit .btn-enter-workspace:focus-visible", html)
        self.assertIn('tabindex="0"', html)
        self.assertEqual(html.count('<div class="hc-kpi-lbl">Records</div>'), 8)
        self.assertEqual(html.count('<div class="hc-kpi-lbl">Documents</div>'), 0)

    def test_restricted_workspaces_preserved_and_ar_rtl_parity(self):
        user = {"username": "eng_user", "role": "editor", "primary_workspace": "ENG"}
        workspaces = self._mock_workspaces()
        user_ws = [workspaces[0], workspaces[4]]  # ENG (populated) and PROC (empty)

        def fake_projects(username, role, workspace_id=None):
            if workspace_id == "ENG":
                return [{"id": "P1"}]
            return []

        def fake_q(sql, params=None):
            if "FROM doc_types" in sql:
                return []
            if "FROM records" in sql:
                return [{"project_id": "P1", "dt_id": "DS", "c": 42}]
            return []

        with patch("db.get_workspaces", return_value=workspaces), \
             patch("db.get_user_workspaces", return_value=user_ws), \
             patch("db.get_projects_for_user", side_effect=fake_projects), \
             patch("db.q", side_effect=fake_q), \
             patch("html_render.get_user_doc_type_scope", return_value=None):
            html_ar = html_render.render_launchpad(user, lang="ar")

        self.assertIn('<html lang="ar" dir="rtl">', html_ar)
        self.assertIn("<h1>مساحات عمل الشركة</h1>", html_ar)
        self.assertIn(i18n.t("hub.headline_sub", "ar"), html_ar)
        self.assertIn('<span class="hc-title">التشغيل والصيانة</span>', html_ar)
        self.assertNotIn("التشغيل والصيانة (O&amp;M)", html_ar)

        # Arabic decoupled legend, summary pill, Primary tooltip, and unified Records
        self.assertIn('<span class="legend-lit">قسم مصرّح به</span>', html_ar)
        self.assertNotIn("قسم مصرّح به (نشط)", html_ar)
        self.assertIn('<strong class="bidi-ltr">8</strong> أقسام', html_ar)
        self.assertIn('<strong class="bidi-ltr">42</strong> إجمالي السجلات', html_ar)
        self.assertIn('title="مساحة العمل الرئيسية الافتراضية"', html_ar)
        self.assertEqual(html_ar.count('<div class="hc-kpi-lbl">السجلات</div>'), 14)
        self.assertEqual(html_ar.count('<div class="hc-kpi-lbl">الوثائق</div>'), 0)

        # 1 Active (ENG), 1 Ready (PROC), 6 Locked (unauthorized)
        self.assertEqual(html_ar.count('<span class="hc-status-pill active">● نشط</span>'), 1)
        self.assertEqual(html_ar.count('<span class="hc-status-pill ready">● جاهز</span>'), 1)
        self.assertEqual(html_ar.count('<span class="hc-status-pill locked">🔒 مغلق</span>'), 6)

        # Full-card clickability preserved for authorized & restricted toast for unauthorized
        self.assertIn("window.location.href='/?ws=ENG'", html_ar)
        self.assertIn("window.location.href='/?ws=PROC'", html_ar)
        self.assertIn('onclick="notifyRestrictedToast()"', html_ar)
        self.assertIn('<span class="btn-enter-arrow rtl-flip">➔</span>', html_ar)


if __name__ == "__main__":
    unittest.main()

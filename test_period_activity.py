"""Offline unit tests for FEAT-PERIOD-ACTIVITY-01."""
import os

os.environ["DATABASE_URL"] = ""
os.environ["SECRET_KEY"] = "synthetic-test-secret-key-123456789012345678901234"
os.environ["MAGIC_SECRET"] = "synthetic-test-magic-secret-only"
os.environ["GEMINI_API_KEY"] = "synthetic-test-gemini-key-only"

import datetime
import io
import re
import subprocess
import tempfile
import unittest
from unittest.mock import patch

import openpyxl

import db
import html_render
from app import app
from blueprints import ai, ai_tools


SAMPLE_PROJECTS = [
    {"id": "PEM-058", "code": "PEM-058", "name": "CFC District Cooling Plant Phase 2", "workspace_id": "ENG"},
    {"id": "24CP01", "code": "24CP01", "name": "EKH New Building Office", "workspace_id": "ENG"},
    {"id": "OM-01", "code": "OM01", "name": "CFC O&M Contract", "workspace_id": "OM"},
]

SAMPLE_DOC_TYPES = {
    "PEM-058": [
        {"id": "MS", "project_id": "PEM-058", "code": "MS", "name": "Material Submittal", "sort_order": 1, "data": {}},
        {"id": "NOC", "project_id": "PEM-058", "code": "NOC", "name": "Notice of Change", "sort_order": 2, "data": {}},
        {"id": "LTR", "project_id": "PEM-058", "code": "LTR", "name": "Letters", "sort_order": 3, "data": {}},
        {"id": "WKR", "project_id": "PEM-058", "code": "WKR", "name": "Worker Register", "sort_order": 4, "data": {}},
        {"id": "QS", "project_id": "PEM-058", "code": "QS", "name": "Quantity Survey", "sort_order": 5, "data": {}},
    ],
    "24CP01": [
        {"id": "IR", "project_id": "24CP01", "code": "IR", "name": "Inspection Request", "sort_order": 1, "data": {}},
    ],
}

SAMPLE_RECORDS = [
    # 1. Submitted only in Nov 2026
    {
        "id": "r1",
        "project_id": "PEM-058",
        "dt_id": "MS",
        "data": {
            "docNo": "MS-001",
            "title": "Chilled Water Pumps",
            "issuedDate": "2026-11-05",
            "status": "Under Review",
        },
    },
    # 2. Submitted in Oct 2026, Replied in Nov 2026 -> event_type="replied" in Nov
    {
        "id": "r2",
        "project_id": "PEM-058",
        "dt_id": "MS",
        "data": {
            "docNo": "MS-002",
            "title": "Butterfly Valves",
            "issuedDate": "2026-10-20",
            "actualReplyDate": "2026-11-12",
            "status": "A - Approved",
        },
    },
    # 3. Submitted AND Replied in Nov 2026 -> event_type="both" (no double-counting!)
    {
        "id": "r3",
        "project_id": "PEM-058",
        "dt_id": "MS",
        "data": {
            "docNo": "MS-003",
            "title": "Gate Valves",
            "issuedDate": "2026-11-03",
            "actualReplyDate": "2026-11-18",
            "status": "B - Approved As Noted",
        },
    },
    # 4. NOC Part C issue + Part D return using legacy DD/MM/YYYY
    {
        "id": "r4",
        "project_id": "PEM-058",
        "dt_id": "NOC",
        "data": {
            "docNo": "NOC-010",
            "nocDescription": "Chiller Pad Scope Change",
            "partAIssueDate": "02/10/2026",
            "partBReturnDate": "10/10/2026",
            "partCIssueDate": "15/11/2026",
            "partDReturnDate": "25/11/2026",
            "partDStatus": "Approved",
        },
    },
    # 5. LTR Sent (direction != Received) -> submitted in Nov
    {
        "id": "r5",
        "project_id": "PEM-058",
        "dt_id": "LTR",
        "data": {
            "docNo": "LTR-OUT-01",
            "subject": "Weekly Progress Letter",
            "direction": "Sent",
            "issuedDate": "2026-11-14",
            "status": "Issued",
        },
    },
    # 6. LTR Received -> replied/received in Nov via receivedDate (legacy DD/MM/YYYY)
    {
        "id": "r6",
        "project_id": "PEM-058",
        "dt_id": "LTR",
        "data": {
            "docNo": "LTR-IN-02",
            "subject": "Consultant Instruction",
            "direction": "Received",
            "issuedDate": "2026-11-01",
            "receivedDate": "20/11/2026",
            "status": "Replied",
        },
    },
    # 7. WKR hireDate in Nov
    {
        "id": "r7",
        "project_id": "PEM-058",
        "dt_id": "WKR",
        "data": {
            "docNo": "WKR-009",
            "title": "Site Safety Officer",
            "hireDate": "2026-11-09",
            "status": "Active",
        },
    },
    # 8. QS record (for testing doc_type restriction)
    {
        "id": "r8",
        "project_id": "PEM-058",
        "dt_id": "QS",
        "data": {
            "docNo": "QS-004",
            "title": "Interim Payment Certificate 04",
            "issuedDate": "2026-11-22",
            "status": "Under Review",
        },
    },
    # 9. Outside Nov 2026 (Oct only) -> must NOT appear in Nov
    {
        "id": "r9",
        "project_id": "PEM-058",
        "dt_id": "MS",
        "data": {
            "docNo": "MS-099",
            "title": "Old October Submittal",
            "issuedDate": "2026-10-05",
            "actualReplyDate": "2026-10-15",
            "status": "A - Approved",
        },
    },
    # 10. Another ENG project (24CP01)
    {
        "id": "r10",
        "project_id": "24CP01",
        "dt_id": "IR",
        "data": {
            "docNo": "IR-EKH-01",
            "title": "Duct Leakage Test",
            "issuedDate": "2026-11-19",
            "status": "Approved",
        },
    },
]


def _mock_db_q(sql, params=None, one=False):
    sql_low = (sql or "").lower()
    if "from records" in sql_low:
        pids = set()
        if params and len(params) >= 1:
            first = params[0]
            if isinstance(first, (list, tuple, set)):
                pids = set(first)
            else:
                pids = set(params)
        rows = [r for r in SAMPLE_RECORDS if not pids or r["project_id"] in pids]
        return rows[0] if one and rows else (None if one else rows)
    if "from doc_types" in sql_low:
        pids = set()
        if params and isinstance(params[0], (list, tuple, set)):
            pids = set(params[0])
        elif params:
            pids = set(params)
        out = []
        for pid, dts in SAMPLE_DOC_TYPES.items():
            if not pids or pid in pids:
                for d in dts:
                    out.append({
                        "id": d["id"],
                        "project_id": d["project_id"],
                        "code": d["code"],
                        "name": d["name"],
                        "sort_order": d["sort_order"],
                        "data": d.get("data") or {},
                    })
        return out
    if "from projects" in sql_low:
        return SAMPLE_PROJECTS
    return None if one else []


def _mock_get_projects(project_ids=None, workspace_id=None):
    rows = SAMPLE_PROJECTS
    if workspace_id:
        rows = [p for p in rows if p.get("workspace_id", "ENG") == workspace_id]
    if project_ids is not None:
        pset = set(project_ids)
        rows = [p for p in rows if p["id"] in pset]
    return rows


def _mock_get_doc_types(pid):
    return list(SAMPLE_DOC_TYPES.get(pid, []))


class TestPeriodActivityEngine(unittest.TestCase):
    """Verify db.get_project_period_activity cross-register classification and date parsing."""

    def test_single_project_november_no_double_count_and_legacy_dates(self):
        with patch("db.q", side_effect=_mock_db_q), patch("db.get_projects", side_effect=_mock_get_projects):
            res = db.get_project_period_activity(
                "PEM-058",
                {"PEM-058": ["MS", "NOC", "LTR", "WKR", "QS"]},
                "2026-11-01",
                "2026-11-30",
                activity_scope="all",
            )
        # r1..r8 match (8 unique), r9 is Oct only, r10 belongs to 24CP01
        self.assertEqual(res["summary"]["total_unique"], 8)
        # Submitted/both: r1 (MS-001), r3 (MS-003 both), r4 (NOC-010 both), r5 (LTR-OUT-01), r7 (WKR-009), r8 (QS-004) => 6
        self.assertEqual(res["summary"]["submitted_count"], 6)
        # Replied/both: r2 (MS-002), r3 (MS-003 both), r4 (NOC-010 both), r6 (LTR-IN-02) => 4
        self.assertEqual(res["summary"]["replied_count"], 4)
        # Both: r3 (MS-003), r4 (NOC-010) => 2
        self.assertEqual(res["summary"]["both_count"], 2)

        by_doc = {it["doc_no"]: it for it in res["items"]}
        self.assertNotIn("MS-099", by_doc)
        self.assertNotIn("IR-EKH-01", by_doc)

        # Month 10 submitted + Month 11 replied => replied in Nov
        self.assertEqual(by_doc["MS-002"]["event_type"], "replied")
        self.assertEqual(by_doc["MS-002"]["submitted_date"], "2026-10-20")
        self.assertEqual(by_doc["MS-002"]["replied_date"], "2026-11-12")

        # Legacy DD/MM/YYYY NOC Parts C/D => both
        self.assertEqual(by_doc["NOC-010"]["event_type"], "both")
        self.assertEqual(by_doc["NOC-010"]["submitted_date"], "2026-11-15")
        self.assertEqual(by_doc["NOC-010"]["replied_date"], "2026-11-25")

        # LTR Sent vs Received
        self.assertEqual(by_doc["LTR-OUT-01"]["event_type"], "submitted")
        self.assertEqual(by_doc["LTR-IN-02"]["event_type"], "replied")
        self.assertEqual(by_doc["LTR-IN-02"]["replied_date"], "2026-11-20")

        # WKR hireDate
        self.assertEqual(by_doc["WKR-009"]["event_type"], "submitted")
        self.assertEqual(by_doc["WKR-009"]["submitted_date"], "2026-11-09")

        # Sorting: newest event_date first (NOC-010 2026-11-25 first)
        self.assertEqual(res["items"][0]["doc_no"], "NOC-010")

    def test_activity_scope_and_all_projects_aggregation(self):
        with patch("db.q", side_effect=_mock_db_q), patch("db.get_projects", side_effect=_mock_get_projects):
            res_all = db.get_project_period_activity(
                ["PEM-058", "24CP01"],
                None,
                "2026-11-01",
                "2026-11-30",
                activity_scope="all",
            )
            res_rep = db.get_project_period_activity(
                ["PEM-058", "24CP01"],
                None,
                "2026-11-01",
                "2026-11-30",
                activity_scope="replied",
            )
        self.assertEqual(res_all["summary"]["total_unique"], 9)
        doc_nos_all = {it["doc_no"] for it in res_all["items"]}
        self.assertIn("IR-EKH-01", doc_nos_all)

        # Replied scope returns only replied + both (r2, r3, r4, r6)
        self.assertEqual(res_rep["summary"]["total_unique"], 4)
        self.assertTrue(all(it["event_type"] in ("replied", "both") for it in res_rep["items"]))


class TestPeriodActivityEndpointsAndExcel(unittest.TestCase):
    """Verify /api/period_activity and /api/export_period_activity RBAC and Excel output."""

    def setUp(self):
        self.client = app.test_client()

    def test_unauthenticated_returns_403(self):
        r1 = self.client.get("/api/period_activity?project_id=PEM-058&date_from=2026-11-01&date_to=2026-11-30")
        r2 = self.client.get("/api/export_period_activity?project_id=PEM-058&date_from=2026-11-01&date_to=2026-11-30")
        self.assertEqual(r1.status_code, 403)
        self.assertEqual(r2.status_code, 403)

    def test_rbac_blocks_unauthorized_project_and_restricted_doc_type(self):
        user = {"username": "eng_user", "role": "editor", "workspace_id": "ENG"}
        # User can access PEM-058 ONLY with MS and LTR (not QS, NOC, WKR), and cannot access 24CP01
        with (
            patch("app.current_user", return_value=user),
            patch("app.can_view_project", side_effect=lambda pid, u=None: pid == "PEM-058"),
            patch("blueprints.summary.current_user", return_value=user),
            patch("blueprints.summary.can_view_project", side_effect=lambda pid, user=None: pid == "PEM-058"),
            patch("blueprints.summary._resolve_project", side_effect=lambda pid: next((p for p in SAMPLE_PROJECTS if p["id"] == pid), None)),
            patch("blueprints.summary.get_allowed_project_ids", return_value=["PEM-058"]),
            patch("blueprints.summary.filter_allowed_doc_types", side_effect=lambda pid, dts, user=None: [d for d in dts if d["id"] in ("MS", "LTR")]),
            patch("db.get_doc_types", side_effect=_mock_get_doc_types),
            patch("db.q", side_effect=_mock_db_q),
            patch("db.get_projects", side_effect=_mock_get_projects),
        ):
            # Unauthorized project 24CP01 -> 403
            forbidden = self.client.get("/api/period_activity?project_id=24CP01&date_from=2026-11-01&date_to=2026-11-30")
            self.assertEqual(forbidden.status_code, 403)

            # Authorized all-projects -> strictly scoped to PEM-058 and MS/LTR only
            ok_all = self.client.get("/api/period_activity?workspace_id=ENG&project_id=all&date_from=2026-11-01&date_to=2026-11-30")
            self.assertEqual(ok_all.status_code, 200)
            payload = ok_all.get_json()
            self.assertTrue(payload["is_all_projects"])
            returned_dts = {it["dt_code"] for it in payload["items"]}
            self.assertEqual(returned_dts, {"MS", "LTR"})
            self.assertNotIn("QS", returned_dts)
            self.assertNotIn("IR", returned_dts)

    def test_excel_export_all_projects_vs_single_project(self):
        user = {"username": "super_u", "role": "superadmin", "workspace_id": "ENG"}
        with (
            patch("app.current_user", return_value=user),
            patch("app.can_view_project", return_value=True),
            patch("blueprints.exporting.current_user", return_value=user),
            patch("blueprints.summary.can_view_project", return_value=True),
            patch("blueprints.summary._resolve_project", side_effect=lambda pid: next((p for p in SAMPLE_PROJECTS if p["id"] == pid), None)),
            patch("blueprints.summary.get_allowed_project_ids", return_value=["PEM-058", "24CP01"]),
            patch("blueprints.summary.filter_allowed_doc_types", side_effect=lambda pid, dts, user=None: dts),
            patch("db.get_doc_types", side_effect=_mock_get_doc_types),
            patch("db.get_project", side_effect=lambda pid: next((p for p in SAMPLE_PROJECTS if p["id"] == pid), None)),
            patch("db.q", side_effect=_mock_db_q),
            patch("db.get_projects", side_effect=_mock_get_projects),
            patch("db.log_action"),
        ):
            # All projects export includes Project column
            resp_all = self.client.get("/api/export_period_activity?workspace_id=ENG&project_id=all&date_from=2026-11-01&date_to=2026-11-30")
            self.assertEqual(resp_all.status_code, 200)
            wb_all = openpyxl.load_workbook(io.BytesIO(resp_all.data))
            self.assertIn("Summary", wb_all.sheetnames)
            self.assertIn("Activity Details", wb_all.sheetnames)
            headers_all = [c.value for c in wb_all["Activity Details"][1]]
            self.assertIn("Project", headers_all)
            self.assertEqual(wb_all["Activity Details"].max_row, 1 + 9)

            # Single project export filtered by dt_id=MS omits Project column
            resp_one = self.client.get("/api/export_period_activity?workspace_id=ENG&project_id=PEM-058&date_from=2026-11-01&date_to=2026-11-30&dt_id=MS")
            self.assertEqual(resp_one.status_code, 200)
            wb_one = openpyxl.load_workbook(io.BytesIO(resp_one.data))
            headers_one = [c.value for c in wb_one["Activity Details"][1]]
            self.assertNotIn("Project", headers_one)
            self.assertEqual(wb_one["Activity Details"].max_row, 1 + 3)

    def test_dt_id_and_q_weekly_report_filtering_in_api_and_excel(self):
        extra_records = list(SAMPLE_RECORDS) + [
            {
                "id": "r11",
                "project_id": "PEM-058",
                "dt_id": "LTR",
                "data": {
                    "docNo": "LTR-WR-11",
                    "subject": "Progress Update #46",
                    "subtype": "Weekly Report",
                    "direction": "Sent",
                    "issuedDate": "2026-11-22",
                    "status": "Issued",
                },
            },
            {
                "id": "r12",
                "project_id": "PEM-058",
                "dt_id": "MS",
                "data": {
                    "docNo": "MS-WR-12",
                    "title": "Weekly Report - Concrete Pouring",
                    "issuedDate": "2026-11-23",
                    "status": "Submitted",
                },
            },
        ]

        def _custom_q(sql, params=None):
            if "FROM doc_types" in sql:
                return _mock_db_q(sql, params)
            pids = set((params or ([],))[0] or [])
            return [r for r in extra_records if r["project_id"] in pids]

        user = {"username": "super_u", "role": "superadmin", "workspace_id": "ENG"}
        with (
            patch("app.current_user", return_value=user),
            patch("app.can_view_project", return_value=True),
            patch("blueprints.summary.current_user", return_value=user),
            patch("blueprints.exporting.current_user", return_value=user),
            patch("blueprints.summary.can_view_project", return_value=True),
            patch("blueprints.summary._resolve_project", side_effect=lambda pid: next((p for p in SAMPLE_PROJECTS if p["id"] == pid), None)),
            patch("blueprints.summary.get_allowed_project_ids", return_value=["PEM-058", "24CP01"]),
            patch("blueprints.summary.filter_allowed_doc_types", side_effect=lambda pid, dts, user=None: dts),
            patch("db.get_doc_types", side_effect=_mock_get_doc_types),
            patch("db.get_project", side_effect=lambda pid: next((p for p in SAMPLE_PROJECTS if p["id"] == pid), None)),
            patch("db.q", side_effect=_custom_q),
            patch("db.get_projects", side_effect=_mock_get_projects),
            patch("db.log_action"),
        ):
            # q="weekly report" across all registers matches subtype (r11) and title (r12)
            r_q = self.client.get("/api/period_activity?project_id=PEM-058&date_from=2026-11-01&date_to=2026-11-30&q=weekly%20report")
            self.assertEqual(r_q.status_code, 200)
            p_q = r_q.get_json()
            self.assertEqual(p_q["summary"]["total_unique"], 2)
            doc_nos_q = {it["doc_no"] for it in p_q["items"]}
            self.assertEqual(doc_nos_q, {"LTR-WR-11", "MS-WR-12"})
            by_doc_q = {it["doc_no"]: it for it in p_q["items"]}
            self.assertEqual(by_doc_q["LTR-WR-11"]["subtype"], "Weekly Report")

            # dt_id=LTR + q="weekly report" narrows to LTR-WR-11 only
            r_dt_q = self.client.get("/api/period_activity?project_id=PEM-058&date_from=2026-11-01&date_to=2026-11-30&dt_id=LTR&q=weekly%20report")
            self.assertEqual(r_dt_q.status_code, 200)
            p_dt_q = r_dt_q.get_json()
            self.assertEqual(p_dt_q["summary"]["total_unique"], 1)
            self.assertEqual([it["doc_no"] for it in p_dt_q["items"]], ["LTR-WR-11"])

            # Excel export parity with dt_id=LTR + q="weekly report"
            resp_xl = self.client.get("/api/export_period_activity?project_id=PEM-058&date_from=2026-11-01&date_to=2026-11-30&dt_id=LTR&q=weekly%20report")
            self.assertEqual(resp_xl.status_code, 200)
            wb_xl = openpyxl.load_workbook(io.BytesIO(resp_xl.data))
            ws_det = wb_xl["Activity Details"]
            self.assertEqual(ws_det.max_row, 2)  # header + 1 matching row
            self.assertEqual(ws_det["C2"].value, "LTR-WR-11")
            ws_sum = wb_xl["Summary"]
            self.assertEqual(ws_sum["A8"].value, 1)  # Total Unique Records KPI


class TestAIAssistantPeriodSupport(unittest.TestCase):
    """Verify AI tool schemas, Arabic/English month parsing, RBAC, and deterministic fallback."""

    def test_tool_declarations_and_forced_rbac_injection(self):
        dcr_names = {d.name for d in ai.DCR_TOOL.function_declarations}
        hse_names = {d.name for d in ai.DCR_HSE_TOOL.function_declarations}
        self.assertIn("get_period_activity_report", dcr_names)
        self.assertIn("get_period_activity_report", hse_names)

        search_decl = next(d for d in ai.DCR_TOOL.function_declarations if d.name == "search_submittals")
        self.assertIn("date_from", search_decl.parameters.properties)
        self.assertIn("date_to", search_decl.parameters.properties)

        with (
            patch.object(ai_tools, "get_period_activity_report", return_value={"ok": True}) as mock_fn,
        ):
            ai.execute_tool_call(
                "get_period_activity_report",
                {"project_code": "CFC", "date_from": "2026-11-01", "date_to": "2026-11-30", "allowed_project_ids": ["HACK"]},
                allowed_project_ids=["PEM-058"],
                doc_type_scope={"PEM-058": ["MS"]},
            )
            mock_fn.assert_called_once()
            kwargs = mock_fn.call_args.kwargs
            self.assertEqual(kwargs["allowed_project_ids"], ["PEM-058"])
            self.assertEqual(kwargs["doc_type_scope"], {"PEM-058": ["MS"]})

    def test_extract_date_range_arabic_and_english(self):
        ref = datetime.date(2026, 12, 2)

        r_ar_num = ai._extract_date_range_from_text("اديني تقرير لكل المستندات في شهر 11 لمشروع CFC", today=ref)
        self.assertEqual(r_ar_num["date_from"], "2026-11-01")
        self.assertEqual(r_ar_num["date_to"], "2026-11-30")

        r_eastern = ai._extract_date_range_from_text("مستندات شهر ١١ لمشروع CFC", today=ref)
        self.assertEqual(r_eastern["date_from"], "2026-11-01")
        self.assertEqual(r_eastern["date_to"], "2026-11-30")

        r_ar_name = ai._extract_date_range_from_text("ملخص شهر نوفمبر في مشروع CFC", today=ref)
        self.assertEqual(r_ar_name["date_from"], "2026-11-01")
        self.assertEqual(r_ar_name["date_to"], "2026-11-30")

        r_en = ai._extract_date_range_from_text("Show all activity for November 2026 in CFC", today=ref)
        self.assertEqual(r_en["date_from"], "2026-11-01")
        self.assertEqual(r_en["date_to"], "2026-11-30")

        r_last = ai._extract_date_range_from_text("تقرير الشهر الماضي لمشروع CFC", today=ref)
        self.assertEqual(r_last["date_from"], "2026-11-01")
        self.assertEqual(r_last["date_to"], "2026-11-30")

        r_this = ai._extract_date_range_from_text("Activity for this month", today=ref)
        self.assertEqual(r_this["date_from"], "2026-12-01")
        self.assertEqual(r_this["date_to"], "2026-12-31")

        r_explicit = ai._extract_date_range_from_text("Documents from 2026-11-05 to 2026-11-20", today=ref)
        self.assertEqual(r_explicit["date_from"], "2026-11-05")
        self.assertEqual(r_explicit["date_to"], "2026-11-20")

        # Word boundary safety: "summary" must NOT match "mar" or "may"
        self.assertEqual(ai._extract_date_range_from_text("Give me overall project summary for CFC", today=ref), {})

        # M1: Document codes with embedded YYYY-MM / YYYY-MM-DD and modal verb "may" must NOT match
        self.assertEqual(ai._extract_date_range_from_text("SUB-2024-12-001 status", today=ref), {})
        self.assertEqual(ai._extract_date_range_from_text("DWG-2026-11-05", today=ref), {})
        self.assertEqual(ai._extract_date_range_from_text("what may be overdue", today=ref), {})

        # M1: Explicit temporal "may" phrases and Arabic numeric month still parse accurately
        r_in_may = ai._extract_date_range_from_text("in may 2026", today=ref)
        self.assertEqual(r_in_may["date_from"], "2026-05-01")
        self.assertEqual(r_in_may["date_to"], "2026-05-31")

        r_may_yr = ai._extract_date_range_from_text("2026 may", today=ref)
        self.assertEqual(r_may_yr["date_from"], "2026-05-01")

        r_during_may = ai._extract_date_range_from_text("activity during may", today=ref)
        self.assertEqual(r_during_may["date_from"], "2026-05-01")

        r_ar_11 = ai._extract_date_range_from_text("شهر 11", today=ref)
        self.assertEqual(r_ar_11["date_from"], "2026-11-01")
        self.assertEqual(r_ar_11["date_to"], "2026-11-30")

    def test_execute_tool_call_strips_model_doc_type_scope_and_limit(self):
        captured = {}

        def _fake_search(**kwargs):
            captured.update(kwargs)
            return {"count": 0, "records": []}

        with patch.object(ai_tools, "search_submittals", side_effect=_fake_search):
            ai.execute_tool_call(
                "search_submittals",
                {"project_code": "CFC", "doc_type_scope": {"PEM-058": ["ALL"]}, "limit": 99999},
                allowed_project_ids=["PEM-058"],
                doc_type_scope=None,
            )
        self.assertEqual(captured["allowed_project_ids"], ["PEM-058"])
        self.assertNotIn("doc_type_scope", captured)
        self.assertNotIn("limit", captured)

    def test_search_submittals_date_filter_ignores_300_row_cap(self):
        # Build 350 non-matching rows (Oct 2026) + 1 matching row (Nov 2026) at the end
        non_matching = [
            {
                "id": f"nm-{i}",
                "project_id": "PEM-058",
                "dt_id": "MS",
                "doc_type": "MS",
                "doc_no": f"MS-{i:03d}",
                "title": f"Old Item {i}",
                "status": "Approved",
                "doc_date": "2026-10-01",
                "brand": "",
                "discipline": "",
                "trade": "",
                "sub_trade": "",
                "description": "",
                "raw_pr_details": "",
                "_raw_data": {"docNo": f"MS-{i:03d}", "issuedDate": "2026-10-01", "status": "Approved"},
            }
            for i in range(350)
        ]
        matching = {
            "id": "m-351",
            "project_id": "PEM-058",
            "dt_id": "MS",
            "doc_type": "MS",
            "doc_no": "MS-351",
            "title": "Target Nov Item",
            "status": "Under Review",
            "doc_date": "2026-11-15",
            "brand": "",
            "discipline": "",
            "trade": "",
            "sub_trade": "",
            "description": "",
            "raw_pr_details": "",
            "_raw_data": {"docNo": "MS-351", "issuedDate": "2026-11-15", "status": "Under Review"},
        }
        all_rows = non_matching + [matching]
        seen_sql_limits = []

        def _fake_db_q(sql, params=None):
            if "FROM records r" in sql and params:
                seen_sql_limits.append(params[-1])
                return list(all_rows[: int(params[-1])])
            return []

        with (
            patch("blueprints.ai_tools.db.q", side_effect=_fake_db_q),
            patch("blueprints.ai_tools.db.get_projects", side_effect=_mock_get_projects),
            patch("blueprints.ai_tools.db.resolve_project_identifiers", side_effect=lambda ids: list(ids)),
            patch("blueprints.ai_tools._resolve_project_aliases", return_value=["PEM-058"]),
            patch("blueprints.ai_tools._resolve_target_projects", return_value=[SAMPLE_PROJECTS[0]]),
        ):
            res = ai_tools.search_submittals(
                allowed_project_ids=["PEM-058"],
                project_code="PEM-058",
                date_from="2026-11-01",
                date_to="2026-11-30",
                limit=10,
            )
        self.assertTrue(seen_sql_limits and seen_sql_limits[0] >= 10000)
        self.assertEqual(res["count"], 1)
        self.assertEqual(res["records"][0]["doc_no"], "MS-351")

    def test_excel_export_sanitizes_formula_injection(self):
        user = {"username": "eng_user", "role": "superadmin", "workspace_id": "ENG"}
        malicious_data = {
            "summary": {"total_unique": 4, "submitted_count": 4, "replied_count": 0, "both_count": 0},
            "by_register": [
                {"dt_id": "MS", "dt_code": "=CMD()", "dt_name": "+SUM(1,2)", "submitted_count": 4, "replied_count": 0, "both_count": 0, "total_unique": 4}
            ],
            "items": [
                {"project_id": "PEM-058", "project_code": "=1+1", "project_name": "Proj", "dt_id": "MS", "dt_code": "MS", "doc_no": "=1+1", "title": "+2+2", "event_type": "submitted", "submitted_date": "2026-11-05", "replied_date": "", "status": "-3+3"},
                {"project_id": "PEM-058", "project_code": "PEM-058", "project_name": "Proj", "dt_id": "MS", "dt_code": "MS", "doc_no": "@SUM(A1)", "title": "  =HYPERLINK(\"http://x\")", "event_type": "submitted", "submitted_date": "2026-11-06", "replied_date": "", "status": "\t=1"},
            ],
        }
        with (
            patch("app.current_user", return_value=user),
            patch("app.can_view_project", return_value=True),
            patch("blueprints.exporting.current_user", return_value=user),
            patch("blueprints.summary.current_user", return_value=user),
            patch("blueprints.summary.can_view_project", return_value=True),
            patch("blueprints.summary._resolve_project", return_value=SAMPLE_PROJECTS[0]),
            patch("blueprints.summary.get_allowed_project_ids", return_value=["PEM-058"]),
            patch("blueprints.summary.filter_allowed_doc_types", side_effect=lambda pid, dts, user=None: dts),
            patch("db.get_doc_types", side_effect=_mock_get_doc_types),
            patch("db.get_project", return_value={"id": "PEM-058", "code": "=EVIL", "name": "Test"}),
            patch("db.get_project_period_activity", return_value=malicious_data),
            patch("db.log_action"),
        ):
            resp = app.test_client().get("/api/export_period_activity?project_id=PEM-058&date_from=2026-11-01&date_to=2026-11-30")
        self.assertEqual(resp.status_code, 200)
        wb = openpyxl.load_workbook(io.BytesIO(resp.data))
        ws_sum = wb["Summary"]
        self.assertEqual(ws_sum["B2"].value, "'=EVIL - Test")
        self.assertEqual(ws_sum["A11"].value, "'=CMD()")
        self.assertEqual(ws_sum["B11"].value, "'+SUM(1,2)")
        self.assertEqual(ws_sum["C11"].value, 4)

        ws_det = wb["Activity Details"]
        self.assertEqual(ws_det["A2"].value, 1)
        self.assertEqual(ws_det["C2"].value, "'=1+1")
        self.assertEqual(ws_det["D2"].value, "'+2+2")
        self.assertEqual(ws_det["H2"].value, "'-3+3")
        self.assertEqual(ws_det["C3"].value, "'@SUM(A1)")
        self.assertEqual(ws_det["D3"].value, "'  =HYPERLINK(\"http://x\")")
        self.assertEqual(ws_det["H3"].value, "'\t=1")

    def test_deterministic_fallback_routes_cfc_month_11_to_period_report(self):
        with (
            patch("db.q", side_effect=_mock_db_q),
            patch("db.get_projects", side_effect=_mock_get_projects),
            patch("db.get_doc_types", side_effect=_mock_get_doc_types),
            patch("db.resolve_project_identifiers", side_effect=lambda ids: list(ids)),
            patch("db.resolve_project_alias", side_effect=lambda code: {"id": "PEM-058"} if "CFC" in str(code).upper() or "058" in str(code) else None),
        ):
            reply = ai._execute_deterministic_fallback(
                "اديني تقرير لكل المستندات في شهر 11 لمشروع CFC",
                allowed_project_ids=["PEM-058"],
                doc_type_scope={"PEM-058": ["MS", "NOC", "LTR"]},
            )
        self.assertIn("حركة الفترة الزمنية", reply)
        self.assertIn("MS-001", reply)
        self.assertIn("NOC-010", reply)
        self.assertNotIn("MS-099", reply)
        self.assertNotIn("QS-004", reply)


class TestPeriodActivityUIAndJS(unittest.TestCase):
    """Verify Period Activity UI across ENG, OM, HSE, and Register pages in EN/AR + node --check."""

    def _assert_js_valid(self, html_str, label):
        scripts = re.findall(r"<script(?:\s[^>]*)?>(.*?)</script>", html_str, flags=re.S | re.I)
        combined = "\n".join(s for s in scripts if s and s.strip())
        self.assertTrue(len(combined) > 100, f"No inline JS found for {label}")
        with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
            tf.write(combined)
            tmp_path = tf.name
        try:
            proc = subprocess.run(["node", "--check", tmp_path], capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, f"node --check failed for {label}:\n{proc.stderr}")
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)

    def test_dashboards_and_register_render_en_ar_and_pass_node_check(self):
        user = {"username": "admin1", "role": "superadmin", "primary_workspace": "ENG"}
        workspaces = [
            {"id": "ENG", "code": "ENG", "name": "Engineering", "icon": "🏗️", "description": "Engineering"},
            {"id": "OM", "code": "OM", "name": "O&M", "icon": "⚙️", "description": "O&M"},
            {"id": "HSE", "code": "HSE", "name": "HSE", "icon": "🛡️", "description": "HSE"},
        ]

        with (
            patch("db.get_user_workspaces", return_value=workspaces),
            patch("db.get_workspace", side_effect=lambda ws: next((w for w in workspaces if w["id"] == ws), workspaces[0])),
            patch("db.get_projects_for_user", return_value=[SAMPLE_PROJECTS[0]]),
            patch("db.get_doc_types", return_value=SAMPLE_DOC_TYPES["PEM-058"]),
            patch("db.get_logo", return_value=None),
            patch("db.q", return_value=[]),
            patch("db.get_overdue_records", return_value=[]),
            patch("html_render.can_edit", return_value=True),
            patch("html_render.is_project_admin", return_value=True),
        ):
            for ws in ("ENG", "OM", "HSE"):
                for lang in ("en", "ar"):
                    html_out = html_render.render_dashboard(user, active_ws_id=ws, lang=lang)
                    self.assertIn('id="tab-period-activity"', html_out)
                    self.assertIn('id="pa-proj-sel"', html_out)
                    self.assertIn('id="pa-from"', html_out)
                    self.assertIn('id="pa-to"', html_out)
                    self.assertIn('id="pa-scope"', html_out)
                    self.assertIn('id="pa-reg-sel"', html_out)
                    self.assertIn('id="pa-search"', html_out)
                    self.assertIn('class="pa-preset-btn active" data-pa-preset="last_30_days"', html_out)
                    self.assertIn('class="pa-preset-btn" data-pa-preset="this_month"', html_out)
                    self.assertIn('_paToggleTopbarFilters', html_out)
                    self.assertIn("period-activity", html_out)
                    self.assertIn("body.dark .pa-tbl-wrap", html_out)
                    self._assert_js_valid(html_out, f"dashboard_{ws}_{lang}")

            for lang in ("en", "ar"):
                reg_html = html_render.render_register(user, SAMPLE_PROJECTS[0], active_ws_id="ENG", lang=lang)
                self.assertIn('id="btn-period-activity"', reg_html)
                self.assertIn("openPeriodActivity()", reg_html)
                self._assert_js_valid(reg_html, f"register_{lang}")


if __name__ == "__main__":
    unittest.main()

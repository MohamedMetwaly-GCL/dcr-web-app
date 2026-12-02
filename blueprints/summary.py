"""blueprints/summary.py - DCR Summary/Misc API routes.

Handles summary and misc endpoints:
  GET /api/overdue_digest
  GET /api/records_range/<pid>/<dt_id>
  GET /api/executive_summary

Step 10 of the incremental refactor.
Logic is identical to the original app.py routes — only the decorator
changed from @app.route to @summary_bp.route.
"""
import calendar
import datetime

from flask import Blueprint, jsonify, request

import db
from auth import (
    current_user,
    get_allowed_project_ids,
    get_user_doc_type_scope,
    can_view_project,
    can_access_doc_type,
    filter_allowed_doc_types,
    _resolve_project,
)
from utils import parse_any_date

summary_bp = Blueprint("summary", __name__)


@summary_bp.route("/api/overdue_digest")
def api_overdue_digest():
    """Returns overdue summary for email/display."""
    u = current_user()
    if not u: return jsonify(error="LOGIN_REQUIRED"), 403
    allowed_ids = get_allowed_project_ids(u)
    dt_scope = get_user_doc_type_scope(u, allowed_ids)
    records = db.get_overdue_records(project_ids=allowed_ids, doc_type_scope=dt_scope)
    return jsonify({
        "total": len(records),
        "records": records[:50],
        "generated_at": datetime.datetime.now().isoformat()
    })


@summary_bp.route("/api/records_range/<pid>/<dt_id>")
def api_records_range(pid, dt_id):
    """Filter records by issued date range."""
    if not can_view_project(pid):
        return jsonify(error="Forbidden"), 403
    if not can_access_doc_type(pid, dt_id):
        return jsonify(error="Document type access denied"), 403
    from_date = request.args.get("from")
    to_date   = request.args.get("to")
    records = db.get_records(pid, dt_id)
    if from_date:
        records = [r for r in records if (r.get("issuedDate") or "") >= from_date]
    if to_date:
        records = [r for r in records if (r.get("issuedDate") or "") <= to_date]
    return jsonify(records)


@summary_bp.route("/api/executive_summary")
def api_executive_summary():
    """One-page executive summary data."""
    u = current_user()
    if not u: return jsonify(error="LOGIN_REQUIRED"), 403
    ws = request.args.get("workspace_id") or request.args.get("ws")
    allowed_ids = get_allowed_project_ids(u, workspace_id=ws)
    dt_scope = get_user_doc_type_scope(u, allowed_ids)
    stats  = db.get_dashboard_stats(project_ids=allowed_ids, doc_type_scope=dt_scope)
    aging  = db.get_aging_report(project_ids=allowed_ids, doc_type_scope=dt_scope)
    quality= db.get_quality_report(project_ids=allowed_ids, doc_type_scope=dt_scope)
    overdue= db.get_overdue_records(project_ids=allowed_ids, doc_type_scope=dt_scope)
    total_docs = sum(p["total"]    for p in stats)
    total_ap   = sum(p["approved"] for p in stats)
    total_pe   = sum(p["pending"]  for p in stats)
    total_rj   = sum(p["rejected"] for p in stats)
    total_ov   = sum(p["overdue"]  for p in stats)
    return jsonify({
        "summary": {
            "total": total_docs, "approved": total_ap,
            "pending": total_pe, "rejected": total_rj,
            "overdue": total_ov,
            "completion_pct": round(total_ap/total_docs*100) if total_docs else 0,
            "projects": len(stats),
        },
        "projects": [{"name":p["name"],"code":p["code"],"total":p["total"],
                      "approved":p["approved"],"pct":p["pct"],"overdue":p["overdue"]}
                     for p in stats],
        "aging":   aging,
        "quality": quality,
        "top_overdue": overdue[:10],
        "generated_at": datetime.datetime.now().strftime("%d-%m-%Y %H:%M"),
    })


@summary_bp.route("/api/data_quality_summary")
def api_data_quality_summary():
    pid = request.args.get("project_id") or None
    u = current_user()
    if not u: return jsonify(error="LOGIN_REQUIRED"), 403
    allowed_ids = get_allowed_project_ids(u)
    dt_scope = get_user_doc_type_scope(u, allowed_ids)
    return jsonify(db.get_data_quality_summary(pid, project_ids=allowed_ids, doc_type_scope=dt_scope))


@summary_bp.route("/api/action_required_summary")
def api_action_required_summary():
    pid = request.args.get("project_id") or None
    u = current_user()
    if not u: return jsonify(error="LOGIN_REQUIRED"), 403
    allowed_ids = get_allowed_project_ids(u)
    dt_scope = get_user_doc_type_scope(u, allowed_ids)
    return jsonify(db.get_action_required_summary(pid, project_ids=allowed_ids, doc_type_scope=dt_scope))


@summary_bp.route("/api/pr_analytics_summary")
def api_pr_analytics_summary():
    pid = request.args.get("project_id") or None
    u = current_user()
    if not u: return jsonify(error="LOGIN_REQUIRED"), 403
    allowed_ids = get_allowed_project_ids(u)
    dt_scope = get_user_doc_type_scope(u, allowed_ids)
    return jsonify(db.get_pr_analytics_summary(pid, project_ids=allowed_ids, doc_type_scope=dt_scope))


def resolve_period_activity_request(u, args):
    """Validate and resolve RBAC-scoped parameters for period activity endpoints.

    Returns (params_dict, None, None) on success, or (None, error_message, http_status) on failure.
    """
    if not u:
        return None, "LOGIN_REQUIRED", 403

    workspace_id = (args.get("workspace_id") or args.get("ws") or "").strip() or None
    project_id = (args.get("project_id") or "all").strip()
    dt_id = (args.get("dt_id") or "").strip()
    q = (args.get("q") or "").strip()

    raw_from = (args.get("date_from") or "").strip()
    raw_to = (args.get("date_to") or "").strip()
    if not raw_from and not raw_to:
        today = datetime.date.today()
        d_from = today.replace(day=1)
        d_to = today.replace(day=calendar.monthrange(today.year, today.month)[1])
    elif raw_from and raw_to:
        d_from = parse_any_date(raw_from)
        d_to = parse_any_date(raw_to)
    else:
        return None, "Both date_from and date_to are required", 400

    if not d_from or not d_to:
        return None, "Invalid date format; expected YYYY-MM-DD", 400
    if d_from > d_to:
        return None, "date_from cannot be after date_to", 400

    activity_scope = (args.get("activity_scope") or "all").strip().lower()
    if activity_scope not in ("all", "submitted", "replied"):
        return None, "Invalid activity_scope; expected all, submitted, or replied", 400

    if project_id.lower() in ("", "all"):
        target_pids = get_allowed_project_ids(u, workspace_id=workspace_id)
        is_all_projects = True
        resolved_pid = "all"
    else:
        if not can_view_project(project_id, user=u):
            return None, "Forbidden", 403
        resolved = _resolve_project(project_id)
        if not resolved:
            return None, "Forbidden", 403
        canon_pid = resolved["id"]
        if workspace_id:
            ws_allowed = set(get_allowed_project_ids(u, workspace_id=workspace_id) or [])
            if canon_pid not in ws_allowed:
                return None, "Forbidden", 403
        target_pids = [canon_pid]
        is_all_projects = False
        resolved_pid = canon_pid

    doc_type_ids_by_project = {}
    for p_id in target_pids:
        all_dts = db.get_doc_types(p_id)
        allowed_dts = filter_allowed_doc_types(p_id, all_dts, user=u)
        if dt_id:
            dt_upper = dt_id.upper()
            allowed_dts = [
                d for d in allowed_dts
                if str(d.get("id", "")).strip().upper() == dt_upper
                or str(d.get("code", "")).strip().upper() == dt_upper
            ]
        doc_type_ids_by_project[p_id] = [d["id"] for d in allowed_dts if d.get("id")]

    return {
        "workspace_id": workspace_id,
        "project_id": resolved_pid,
        "is_all_projects": is_all_projects,
        "target_pids": target_pids,
        "doc_type_ids_by_project": doc_type_ids_by_project,
        "date_from": d_from.isoformat(),
        "date_to": d_to.isoformat(),
        "activity_scope": activity_scope,
        "dt_id": dt_id,
        "q": q,
    }, None, None


@summary_bp.route("/api/period_activity", methods=["GET"])
def api_period_activity():
    """Return cross-register period activity for one project or all authorized workspace projects."""
    u = current_user()
    params, err, status = resolve_period_activity_request(u, request.args)
    if err:
        return jsonify(error=err), status

    data = db.get_project_period_activity(
        params["target_pids"],
        params["doc_type_ids_by_project"],
        params["date_from"],
        params["date_to"],
        activity_scope=params["activity_scope"],
        max_items=500,
        dt_id=params["dt_id"] or None,
        q=params["q"] or None,
    )
    return jsonify({
        "project_id": params["project_id"],
        "is_all_projects": params["is_all_projects"],
        "workspace_id": params["workspace_id"],
        "date_from": params["date_from"],
        "date_to": params["date_to"],
        "activity_scope": params["activity_scope"],
        "dt_id": params["dt_id"],
        "q": params["q"],
        "summary": data.get("summary", {}),
        "by_register": data.get("by_register", []),
        "items": data.get("items", []),
        "total_items": data.get("total_items", 0),
        "truncated": bool(data.get("truncated", False)),
    })

"""blueprints/exporting.py - DCR Export/Import API routes.

Handles export/import endpoints:
  GET  /api/export_all/<pid>
  GET  /api/export/<pid>/<dt_id>
  helper: _build_pdf_for_dt(pid, dt_id, proj, buf=None)
  GET  /api/export_pdf/<pid>/<dt_id>
  GET  /api/export_pdf_all/<pid>
  POST /api/import/<pid>/<dt_id>

Step 13 of the incremental refactor.
Logic is identical to the original app.py routes/helper — only the decorator
changed from @app.route to @exporting_bp.route.
"""
import base64
import datetime
import io
import logging
import re
import uuid

from flask import Blueprint, jsonify, request, send_file

import db
from auth import current_user, can_edit, can_view_project, can_access_doc_type, filter_allowed_doc_types
from utils import compute_expected_reply, compute_duration, is_overdue, format_date, extract_rev
from security import scan_and_validate_file

exporting_bp = Blueprint("exporting", __name__)
logger = logging.getLogger(__name__)


def _normalize_sheet_name(name):
    s = str(name or "").strip().lower()
    s = re.sub(r"^\s*\d+\s*[\.\-)\]]*\s*", "", s)
    s = re.sub(r"[(){}\[\],.:;_]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip(" -_/")
    return s


def _sheet_aliases(dt):
    vals = {
        str(dt.get("id", "")).strip().lower(),
        str(dt.get("code", "")).strip().lower(),
        str(dt.get("name", "")).strip().lower(),
        _normalize_sheet_name(dt.get("id", "")),
        _normalize_sheet_name(dt.get("code", "")),
        _normalize_sheet_name(dt.get("name", "")),
    }
    code = str(dt.get("code", "")).strip().lower()
    name = _normalize_sheet_name(dt.get("name", ""))
    if code == "ltr" or "letter" in name:
        vals.update({"letter", "letters"})
    if code == "pr" or "requisition" in name:
        vals.update({"purchase requisition", "purchase requisitions", "pr summary", "purchase requisition summary"})
    if code:
        vals.add(f"{code} summary")
    return {v for v in vals if v}


def _match_sheet_to_dt(sheet_name, dts):
    raw = str(sheet_name or "").strip()
    low = raw.lower()
    norm = _normalize_sheet_name(raw)
    no_paren = _normalize_sheet_name(re.sub(r"\([^)]*\)", " ", raw))
    no_prefix = _normalize_sheet_name(re.sub(r"^\s*\d+\s*[\.\-)\]]*\s*", "", raw))
    paren_code = ""
    m = re.search(r"\(([A-Za-z0-9_-]+)\)", raw)
    if m:
        paren_code = m.group(1).strip().lower()

    def exact_match(field):
        for dt in dts:
            if str(dt.get(field, "")).strip().lower() == low:
                return dt
        return None

    for field in ("id", "code", "name"):
        dt = exact_match(field)
        if dt:
            return dt

    for dt in dts:
        aliases = _sheet_aliases(dt)
        if norm in aliases or no_paren in aliases or no_prefix in aliases:
            return dt

    if paren_code:
        for field in ("id", "code"):
            for dt in dts:
                if str(dt.get(field, "")).strip().lower() == paren_code:
                    return dt

    return None


def _has_meaningful_values(row_data):
    for v in row_data.values():
        if v is None:
            continue
        if isinstance(v, str):
            if v.strip():
                return True
        elif str(v).strip():
            return True
    return False


def _normalize_match_value(value):
    return str(value or "").strip().lower()


def _save_import_row(pid, dt_id, row_data):
    doc_no = str(row_data.get("docNo", "") or "").strip()
    existing = db.get_record_by_doc_no(pid, dt_id, doc_no) if _normalize_match_value(doc_no) else None
    if existing:
        merged = db.merge_record_data(existing, row_data)
        db.save_record(pid, dt_id, existing["_id"], merged)
        return "updated"
    db.save_record(pid, dt_id, str(uuid.uuid4()), row_data)
    return "created"



def _import_pr_items_worksheet(pid, dt_id, ws):
    import datetime as _dt
    import re
    import uuid
    import db

    def _norm(s):
        return re.sub(r'[^a-z0-9]', '', str(s).lower()) if s else ""

    header = None
    imported = 0
    created = 0
    updated = 0
    skipped_blank = 0
    skipped_invalid = 0
    warnings = []
    
    active_parent_id = None
    current_items = []
    
    def save_current_items():
        if active_parent_id is not None:
            # Even if current_items is empty, we call save to clear existing items
            db.save_pr_items(active_parent_id, current_items)
            current_items.clear()
            
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        vals = []
        for v in row:
            if v is None: vals.append("")
            elif isinstance(v, (_dt.datetime, _dt.date)):
                vals.append((v.date() if isinstance(v, _dt.datetime) else v).strftime("%Y-%m-%d"))
            else: vals.append(str(v).strip())
            
        if not any(vals):
            skipped_blank += 1
            continue
            
        if header is None:
            normalized = [_norm(v) for v in vals]
            if "rowtype" in normalized and "description" in normalized:
                header = normalized
            else:
                skipped_invalid += 1
            continue

        row_data = {header[i]: vals[i] for i in range(len(header)) if i < len(vals) and header[i]}
        
        row_type = str(row_data.get("rowtype", "")).strip().lower()
        if not row_type and vals[0] and str(vals[0]).strip().lower() != "pr items raw":
            save_current_items()
            
            doc_no = str(vals[0]).strip()
            existing = db.get_record_by_doc_no(pid, dt_id, doc_no) if _norm(doc_no) else None
            if existing:
                active_parent_id = existing["_id"]
                updated += 1
            else:
                new_id = str(uuid.uuid4())
                db.save_record(pid, dt_id, new_id, {"docNo": doc_no})
                active_parent_id = new_id
                created += 1
            imported += 1
            continue
            
        if active_parent_id and (row_type == "item" or row_type == "header"):
            current_items.append({
                "row_type": row_type,
                "item_name": row_data.get("description", ""),
                "unit": row_data.get("unit", ""),
                "quantity": row_data.get("prqty", ""),
                "po_ref": row_data.get("poref", ""),
                "po_qty": row_data.get("poqty", ""),
                "delivered_qty": row_data.get("deliveredqty", ""),
                "remarks": row_data.get("remarks", ""),
            })
            
    save_current_items()
    
    return imported, created, updated, header is not None, skipped_blank, skipped_invalid, warnings

def _import_excel_worksheet(pid, dt_id, ws, cols):
    import datetime as _dt
    import re

    def _norm(s):
        return re.sub(r'[^a-z0-9]', '', str(s).lower()) if s else ""

    col_map = {}
    for c in cols:
        col_map[str(c.get("label", "")).strip()] = c["col_key"]
        col_map[_norm(c.get("label", ""))] = c["col_key"]
        col_map[_norm(c.get("col_key", ""))] = c["col_key"]
        
    # Hardcoded aliases for the PR Summary sheet headers
    col_map["prnumber"] = col_map.get("docno", "docNo")
    col_map["prdate"] = col_map.get("issueddate", col_map.get("date", "issuedDate"))
    col_map["disciplinetrade"] = col_map.get("discipline", "discipline")
    col_map["prtitle"] = col_map.get("title", "title")
    col_map["preparedby"] = col_map.get("preparedby", "preparedBy")

    header = None
    imported = 0
    created = 0
    updated = 0
    skipped_blank = 0
    skipped_invalid = 0
    warnings = []
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        vals = []
        for v in row:
            if v is None: vals.append("")
            elif isinstance(v, (_dt.datetime, _dt.date)):
                vals.append((v.date() if isinstance(v, _dt.datetime) else v).strftime("%Y-%m-%d"))
            else: vals.append(str(v).strip())
        if not any(vals):
            skipped_blank += 1
            continue
        if header is None:
            # Strict header detection to skip noisy/summary rows
            is_header = False
            matched_cols = 0
            for v in vals:
                if not v: continue
                n_v = _norm(v)
                if n_v in ("sr", "documentno", "docno", "nocno", "irno", "mirno", "ncrno"):
                    is_header = True
                if str(v).strip() in col_map or n_v in col_map:
                    matched_cols += 1
            
            if is_header or matched_cols >= 3:
                header = []
                for v in vals:
                    v_str = str(v).strip() if v else ""
                    n_v = _norm(v_str)
                    if v_str in col_map:
                        header.append(col_map[v_str])
                    elif n_v in col_map:
                        header.append(col_map[n_v])
                    else:
                        header.append(v_str)
            continue
        
        row_data = {header[i]: v for i, v in enumerate(vals)
                    if i < len(header) and header[i] and header[i] not in ("Sr.","sr","")}
        
        date_cols = {c["col_key"] for c in cols if c.get("col_type") in ("date","auto_date")}
        for c_key in list(row_data.keys()):
            if c_key in date_cols and row_data[c_key]:
                v_str = str(row_data[c_key]).replace('-', '/').strip()
                for fmt in ("%d/%b/%Y", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%d/%m/%y"):
                    try: 
                        v_str = _dt.datetime.strptime(v_str, fmt).strftime("%Y-%m-%d")
                        break
                    except ValueError: pass
                row_data[c_key] = v_str

            if _is_item_ref_field(c_key):
                v_str = str(row_data[c_key] or "").strip()
                if v_str:
                    lines = v_str.replace("\r\n", "\n").replace("\r", "\n").split("\n")
                    parsed_list = []
                    for line in lines:
                        line = line.strip()
                        if not line: continue
                        import re
                        m = re.match(r'^(.*?)(?:\s*\(([^)]+)\))?$', line)
                        if m:
                            parsed_list.append({
                                "item_ref": m.group(1).strip(),
                                "item_status": (m.group(2) or "").strip()
                            })
                        else:
                            parsed_list.append({"item_ref": line, "item_status": ""})
                    row_data[c_key] = parsed_list

        if not _has_meaningful_values(row_data):
            skipped_blank += 1
            continue
            
        try:
            action = _save_import_row(pid, dt_id, row_data)
            imported += 1
            if action == "updated":
                updated += 1
            else:
                created += 1
        except Exception as e:
            skipped_invalid += 1
            logger.warning("import_row_skipped pid=%s dt_id=%s row=%s error=%s",
                           pid, dt_id, row_idx, e)
            if len(warnings) < 20:
                warnings.append({"row": row_idx, "error": str(e)})
    return imported, created, updated, header is not None, skipped_blank, skipped_invalid, warnings


def _is_pr_dt(dt):
    if not dt: return False
    code = str(dt.get("code","")).strip().upper()
    name = str(dt.get("name","")).strip().lower()
    dt_id = str(dt.get("id","")).strip().upper()
    return dt_id == "PR" or code == "PR" or "requisition" in name or "purchase request" in name


def _pr_details_key(cols):
    def _norm(v):
        return re.sub(r"[^a-z0-9]+", "", str(v or "").strip().lower())
    for c in cols:
        key = str(c.get("col_key", ""))
        label = str(c.get("label", "")).strip()
        if label == "PR Details" or key in ("prDetails", "pr_details"):
            return c.get("col_key")
    for c in cols:
        nk = _norm(c.get("col_key", ""))
        nl = _norm(c.get("label", ""))
        if nk == "prdetails" or nl == "prdetails":
            return c.get("col_key")
    for c in cols:
        nk = _norm(c.get("col_key", ""))
        nl = _norm(c.get("label", ""))
        if "pr" in nk and "detail" in nk:
            return c.get("col_key")
        if "pr" in nl and "detail" in nl:
            return c.get("col_key")
    return None


def _pr_items_text(items):
    if not items: return ""
    
    def get_pr_variance_text(pr_qty, po_qty, del_qty):
        try: pr = float(pr_qty or 0)
        except: pr = 0.0
        try: po = float(po_qty or 0)
        except: po = 0.0
        try: delq = float(del_qty or 0)
        except: delq = 0.0

        if po == 0: return "Pending PO"
        if po > 0 and po < pr: return f"Short by {pr - po}"
        if po >= pr and delq < po: return f"Awaiting {po - delq}"
        if delq > po: return f"Over-delivered: +{delq - po}"
        if po > pr and delq >= po: return f"Over-ordered: +{po - pr}"
        if delq == po and po == pr: return "Completed"
        return "Unknown"

    lines = []
    for it in items:
        row_type = str(it.get("row_type", "item") or "item").strip().lower()
        name = str(it.get("item_name", "") or "").strip()
        if row_type == "header":
            if name:
                lines.append(name)
            continue
            
        unit = str(it.get("unit", "") or "").strip()
        qty = it.get("quantity")
        po_qty = it.get("po_qty")
        del_qty = it.get("delivered_qty")
        
        qty_str = str(qty) if qty not in (None, "") else "0"
        po_str = str(po_qty) if po_qty not in (None, "") else "0"
        del_str = str(del_qty) if del_qty not in (None, "") else "0"
        
        status = get_pr_variance_text(qty, po_qty, del_qty)
        
        line = f"• {name} | PR Qty: {qty_str} {unit} | PO Qty: {po_str} | Del: {del_str} | Status: {status}"
        
        remarks = str(it.get("remarks", "") or "").strip()
        if remarks:
            line += f" | Remarks: {remarks}"
            
        lines.append(line)
        
    return "\n".join(lines)


def _resolve_pr_details_value(row, pr_items_map, pr_details_key):
    manual = str(row.get(pr_details_key, "") or "").strip() if pr_details_key else ""
    if manual:
        return manual
    return _pr_items_text(pr_items_map.get(row.get("_id"), []))


def _safe_excel_name_part(val, fallback):
    text = re.sub(r'[\\/:*?"<>|]+', "_", str(val or "").strip())
    text = re.sub(r"\s+", "_", text).strip("._")
    return text or fallback


def _pick_first(row, keys):
    for key in keys:
        val = str(row.get(key, "") or "").strip()
        if val:
            return val
    return ""


def _is_floor_field(col_key, label=""):
    key = str(col_key or "").strip().lower()
    lbl = str(label or "").strip().lower()
    return key == "floor" or lbl in ("floor", "floors")


def _is_item_ref_field(col_key, label=""):
    key = str(col_key or "").strip().lower()
    lbl = re.sub(r"[_./-]+", " ", str(label or "").strip().lower())
    return key == "itemref" or ("item ref" in lbl and "dwg" in lbl)


def _format_multiline_display_value(col_key, label, value):
    import ast
    text = str(value or "")
    if not text:
        return ""
    if _is_floor_field(col_key, label):
        return "\n".join([p.strip() for p in text.split(",") if p.strip()])
    if _is_item_ref_field(col_key, label):
        if isinstance(value, str) and value.strip().startswith("["):
            try:
                parsed_val = ast.literal_eval(value)
                if isinstance(parsed_val, list):
                    value = parsed_val
            except Exception:
                pass
        if isinstance(value, list):
            lines = []
            for it in value:
                if not isinstance(it, dict): continue
                ref = str(it.get('item_ref', '')).strip()
                st = str(it.get('item_status', '')).strip()
                lines.append(f"{ref} ({st})" if st else ref)
            return "\n".join(lines)
        return text.replace("\r\n", "\n").replace("\r", "\n")
    return text


_REV_TOKEN_RE = re.compile(r"\bREV\s*[-_ ]?(\d+)\b", re.IGNORECASE)


def normalize_doc_base(doc_no):
    text = str(doc_no or "").strip()
    if not text:
        return ""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"(?i)(?:[\s/_-]+)?REV\s*[-_ ]?\d+\s*$", "", text).strip()
    text = re.sub(r"(?i)\s+REV\s*[-_ ]?\d+\b", " ", text).strip()
    return re.sub(r"\s+", " ", text) or str(doc_no or "").strip()


def extract_rev_no(doc_no):
    match = _REV_TOKEN_RE.search(str(doc_no or ""))
    if not match:
        return 0
    try:
        return int(match.group(1))
    except ValueError:
        return 0


def _natural_sort_key(value):
    parts = re.split(r"(\d+)", str(value or ""))
    return [int(part) if part.isdigit() else part.lower() for part in parts]


def _doc_revision_sort_key(row):
    doc_no = row.get("docNo", "") if isinstance(row, dict) else ""
    base = normalize_doc_base(doc_no)
    return (
        _natural_sort_key(base),
        extract_rev_no(doc_no),
        _natural_sort_key(doc_no),
        str(row.get("_id", "")) if isinstance(row, dict) else "",
    )


def _excel_column_width(col_key, label):
    key = str(col_key or "").strip()
    key_l = key.lower()
    label_l = re.sub(r"[_./-]+", " ", str(label or "").strip().lower())
    hay = f"{key_l} {label_l}"

    if key == "_sr":
        return 6
    if key_l in ("docno", "doc_no") or "document no" in hay or "letter ref" in hay:
        return 24
    if "title" in hay or "subject" in hay or "description" in hay:
        return 46
    if "pr detail" in hay or key_l in ("prdetails", "pr_details"):
        return 50
    if "remarks" in hay or "comment" in hay or "note" in hay:
        return 34
    if "ms ref" in hay or "dwg" in hay or "item ref" in hay or "reference" in hay:
        return 26
    if "file" in hay or "location" in hay or "link" in hay:
        return 22
    if "prepared" in hay or "company" in hay or "client" in hay or "consultant" in hay or "contractor" in hay:
        return 24
    if label_l in ("from", "to") or key_l in ("from", "to"):
        return 18
    if "discipline" in hay:
        return 16
    if "sub trade" in hay or "trade" in hay:
        return 18
    if "status" in hay:
        return 24
    if "date" in hay:
        return 14
    if "duration" in hay:
        return 10
    if "floor" in hay:
        return 18
    if "direction" in hay or "revision" in hay:
        return 12
    return 16


def _field_width_role(col):
    key = str(col.get("col_key", "") or "").strip()
    key_l = key.lower()
    label = str(col.get("label", "") or "").strip()
    label_l = re.sub(r"[_./-]+", " ", label.lower())
    hay = f"{key_l} {label_l}"

    if key == "_sr":
        return "serial"
    if key_l in ("docno", "doc_no") or "document no" in hay or "letter ref" in hay:
        return "document_no"
    if "pr detail" in hay or key_l in ("prdetails", "pr_details"):
        return "very_long"
    if "title" in hay or "subject" in hay:
        return "very_long"
    if "status" in hay:
        return "status"
    if "item description" in hay or "description" in hay or "scope" in hay:
        return "long"
    if "remarks" in hay or "comment" in hay or "note" in hay:
        return "long"
    if "file" in hay or "location" in hay or "link" in hay:
        return "file_link"
    if "ms ref" in hay or "dwg" in hay or "item ref" in hay or "parent letter" in hay or "reference" in hay:
        return "technical_ref"
    if "prepared" in hay or "engineer" in hay or "person" in hay:
        return "medium_wide"
    if label_l in ("from", "to") or key_l in ("from", "to"):
        return "medium"
    if "company" in hay or "client" in hay or "consultant" in hay or "contractor" in hay or "party" in hay:
        return "medium"
    if "discipline" in hay:
        return "medium"
    if "sub trade" in hay or "trade" in hay or "brand" in hay or "floor" in hay or "level" in hay:
        return "medium"
    if "duration" in hay:
        return "compact"
    if "date" in hay or "issued" in hay or "submitted" in hay or "received" in hay or "reply" in hay:
        return "date"
    if "direction" in hay or "revision" in hay or re.search(r"\brev\b", hay) or "code" in hay:
        return "compact"
    if "qty" in hay or "quantity" in hay or "unit" in hay:
        return "compact"
    return "default"


def _excel_width_from_role(role):
    return {
        "serial": 5.5,
        "document_no": 30,
        "very_long": 58,
        "long": 42,
        "technical_ref": 31,
        "status": 27,
        "file_link": 17,
        "medium_wide": 24,
        "medium": 18,
        "date": 14,
        "compact": 9.5,
        "default": 16,
    }.get(role, 16)


def _excel_width_from_web_px(px, role):
    try:
        px = float(px)
    except (TypeError, ValueError):
        return None
    if px <= 0:
        return None
    min_by_role = {
        "serial": 5,
        "document_no": 28,
        "very_long": 48,
        "long": 28,
        "technical_ref": 26,
        "status": 25,
        "file_link": 15,
        "medium_wide": 22,
        "medium": 15,
        "date": 13,
        "compact": 8.5,
        "default": 13,
    }
    max_by_role = {
        "serial": 8,
        "document_no": 36,
        "very_long": 72,
        "long": 54,
        "technical_ref": 40,
        "status": 32,
        "file_link": 22,
        "medium_wide": 34,
        "medium": 26,
        "date": 18,
        "compact": 14,
        "default": 24,
    }
    width = px / 7.2
    return max(min_by_role.get(role, 12), min(max_by_role.get(role, 28), width))


def _excel_sheet_column_widths(cols, dt_name=None, web_widths=None):
    """Build the Excel width profile from the actual ordered visible register columns."""
    web_widths = web_widths or {}
    all_cols = [{"col_key":"_sr","label":"Sr."}] + [
        {"col_key":c["col_key"],"label":c["label"]} for c in cols
    ]
    roles = [_field_width_role(c) for c in all_cols]
    widths = []
    for col, role in zip(all_cols, roles):
        live_width = _excel_width_from_web_px(web_widths.get(col["col_key"]), role)
        widths.append(live_width if live_width is not None else _excel_width_from_role(role))

    # Keep dense sheets readable without flattening every register into one generic profile.
    dt_hint = str(dt_name or "").lower()
    visible_keys = [str(c.get("col_key", "") or "").lower() for c in cols]
    visible_labels = [str(c.get("label", "") or "").lower() for c in cols]
    is_letters = (
        "letter" in dt_hint
        or any(k in {"from", "to", "fromparty", "toparty", "direction"} for k in visible_keys)
        and any("subject" in l or "letter" in l for l in visible_labels)
    )
    is_pr = (
        "purchase" in dt_hint
        or "requisition" in dt_hint
        or any("pr detail" in l or k in {"prdetails", "pr_details"} for k, l in zip(visible_keys, visible_labels))
    )

    if is_letters:
        for i, col in enumerate(all_cols):
            key = str(col.get("col_key", "") or "").lower()
            label = str(col.get("label", "") or "").lower()
            if "subject" in label:
                widths[i] = max(widths[i], 58)
            elif "letter ref" in label or key in {"letterref", "letter_ref", "docno"}:
                widths[i] = max(widths[i], 31)
            elif key in {"from", "to", "fromparty", "toparty"}:
                widths[i] = max(widths[i], 22)
            elif "parent letter" in label:
                widths[i] = max(widths[i], 30)
            elif "direction" in label or key == "direction":
                widths[i] = min(widths[i], 12)
    if is_pr:
        for i, col in enumerate(all_cols):
            label = str(col.get("label", "") or "").lower()
            key = str(col.get("col_key", "") or "").lower()
            if "pr detail" in label or key in {"prdetails", "pr_details"}:
                widths[i] = max(widths[i], 60)
            elif "ms ref" in label:
                widths[i] = max(widths[i], 28)

    # Add safety padding for Auto-fit
    for i in range(len(widths)):
        widths[i] += 10

    return widths


def _excel_col_hay(col_key, label):
    key = str(col_key or "").strip().lower()
    label_l = re.sub(r"[_./-]+", " ", str(label or "").strip().lower())
    return re.sub(r"\s+", " ", f"{key} {label_l}").strip()


def _is_excel_date_col(col_key, label):
    hay = _excel_col_hay(col_key, label)
    key = str(col_key or "").strip().lower()
    date_tokens = (
        "date", "issued", "submitted", "submission", "received", "reply",
        "expected", "actual", "rec from", "rec by", "received from", "received by", "sent"
    )
    if _is_excel_duration_col(col_key, label) or key == "_sr" or "prepared by" in hay or "reply status" in hay:
        return False
    return any(token in hay for token in date_tokens) or bool(re.search(r"\brec\b", hay))


def _is_excel_duration_col(col_key, label):
    key = str(col_key or "").strip().lower()
    hay = _excel_col_hay(col_key, label)
    return key == "duration" or "duration" in hay or re.search(r"\bdur\.?\b", hay) is not None


def _looks_like_excel_date_value(value):
    text = str(value or "").strip()
    if not text:
        return False
    text = text.replace("T", " ")
    text = re.sub(r"\s+\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?$", "", text)
    return bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}|\d{2}[-/.]\d{2}[-/.]\d{4}|[0-3]?\d[-/ ][A-Za-z]{3,9}[-/ ]\d{4}", text))


def _parse_excel_date_value(value):
    if value in (None, ""):
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    text = str(value or "").strip()
    if not text:
        return None
    text = text.replace("T", " ")
    text = re.sub(r"\s+\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?$", "", text)
    text = re.sub(r"\s+", " ", text)
    for fmt in (
        "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y",
        "%d/%b/%Y", "%d-%b-%Y", "%d %b %Y", "%d/%B/%Y", "%d-%B-%Y",
    ):
        try:
            return datetime.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def _is_status_col(col_key, label=""):
    key = str(col_key or "").lower()
    lbl = str(label or "").lower()
    hay = f"{key} {lbl}"
    if "status" not in hay:
        return False
    if "date" in hay or "time" in hay or "dt" in key:
        return False
    return True


def _is_financial_col(col_key, label=""):
    hay = f"{str(col_key or '')} {str(label or '')}".lower()
    return any(w in hay for w in ["cost", "value", "amount"])


def _parse_financial_value(val):
    if val is None or str(val).strip() == "":
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 2)
    s = str(val).strip().replace(",", "")
    try:
        return round(float(s), 2)
    except (ValueError, TypeError):
        return val


def _resolve_record_status(r):
    if not r:
        return ""
    st = r.get("status")
    if st and str(st).strip():
        return str(st).strip()
    return str(r.get("partDStatus") or r.get("partBStatus") or r.get("action") or "").strip()


def _get_status_xl_colors(st_val):
    if not st_val:
        return ("F3F4F6", "374151")
    first = str(st_val).split(",")[0].strip() if "," in str(st_val) else str(st_val).strip()
    
    STATUS_XL = {
        "A - Approved":              ("C6EFCE","064E3B"),
        "B - Approved As Noted":     ("C6EFCE","064E3B"),
        "B,C - Approved & Resubmit": ("FFEB9C","713F12"),
        "C - Revise & Resubmit":     ("FFC7CE","991B1B"),
        "D - Review not Required":   ("FFC7CE","991B1B"),
        "Under Review":              ("FFEB9C","713F12"),
        "Cancelled":                 ("FFC7CE","991B1B"),
        "Open":                      ("FFEB9C","713F12"),
        "Closed":                    ("C6EFCE","064E3B"),
        "Replied":                   ("C6EFCE","064E3B"),
        "Pending":                   ("FFEB9C","713F12"),
    }
    if first in STATUS_XL:
        return STATUS_XL[first]
    
    st = first.upper()
    if any(x in st for x in ["APPROV", "ACCEPT", "CLOSED", "REPLIED", "CODE A", "CODE B", "1- AF", "2- AC"]):
        return ("C6EFCE", "064E3B") # Green
    elif any(x in st for x in ["REJECT", "CANCEL", "REVISE", "CODE C", "ACTION REQUIRED", "RESUBMIT"]):
        return ("FFC7CE", "991B1B") # Red
    elif any(x in st for x in ["REVIEW", "PENDING", "OPEN", "NOTED", "WAITING"]):
        return ("FFEB9C", "713F12") # Amber
    elif any(x in st for x in ["INFO"]):
        return ("DDEBF7", "1E40AF") # Light Blue
    return ("F3F4F6", "374151")


def _is_record_approved(r):
    st = _resolve_record_status(r).strip()
    if not st:
        return False
    st_lower = st.lower()
    if st_lower in ("a - approved", "b - approved as noted", "closed", "replied", "approved", "accepted"):
        return True
    cat = _categorize_status(st)
    if cat == "Approved":
        return True
    if cat == "Info / Closed" and "cancel" not in st_lower:
        return True
    return False


def _excel_cell_value(col_key, label, value):
    if _is_excel_date_col(col_key, label) or _looks_like_excel_date_value(value):
        parsed = _parse_excel_date_value(value)
        if parsed:
            return parsed
    if _is_financial_col(col_key, label):
        parsed = _parse_financial_value(value)
        if isinstance(parsed, (int, float)):
            return parsed
    return value


def _excel_center_col(col_key, label):
    key = str(col_key or "").strip()
    label_l = str(label or "").strip().lower()
    return (
        key in {"_sr", "issuedDate", "expectedReplyDate", "actualReplyDate"}
        or _is_excel_duration_col(col_key, label)
        or "date" in key.lower()
        or "date" in label_l
        or _is_status_col(col_key, label)
        or "docno" in key.lower()
        or "document" in label_l
        or "rev" in key.lower()
        or "revision" in label_l
        or "delay" in label_l
    )


def _excel_row_height(values, cols=None, widths=None, base=19):
    max_lines = 1
    cols = cols or []
    widths = widths or []
    for idx, value in enumerate(values):
        text = str(value or "")
        if not text:
            continue
        col = cols[idx] if idx < len(cols) else {}
        width = widths[idx] if idx < len(widths) else 18
        hay = _excel_col_hay(col.get("col_key", ""), col.get("label", ""))
        explicit = text.count("\n") + 1
        chars_per_line = max(14, int(width * 1.25))
        wrapped = max(1, (max((len(part) for part in text.split("\n")), default=0) // chars_per_line) + 1)
        line_cap = 2 if ("status" in hay or "document no" in hay or "letter ref" in hay) else 3
        if "title" in hay or "subject" in hay or "remarks" in hay or "description" in hay or "pr detail" in hay:
            line_cap = 4
        max_lines = max(max_lines, min(line_cap, max(explicit, wrapped)))
    return max(base, min(34, 13 * max_lines + 4))


def _excel_wrap_cell(col_key, label):
    return not (str(col_key or "") == "_sr" or _is_excel_duration_col(col_key, label) or _is_excel_date_col(col_key, label))


def _write_register_excel_sheet(ws, proj, dt, cols, records, pr_items_map=None, pr_details_key=None, web_widths=None):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    pr_items_map = pr_items_map or {}
    PRIMARY = "1F4E78"; PL = "2563A8"; WHITE = "FFFFFF"
    BRAND_NAVY = "0F172A"; BRAND_TEAL = "0D9488"; BRAND_BLUE = "3B82F6"
    TH_BG = "1E293B"; TH_FG = "FFFFFF"; TD_FG = "1E293B"
    ALT = "F8FAFC"; OV = "FFF5F5"; MUTED = "374151"

    STATUS_XL = {
        "A - Approved":              ("C6EFCE","064E3B"),
        "B - Approved As Noted":     ("C6EFCE","064E3B"),
        "B,C - Approved & Resubmit": ("FFEB9C","713F12"),
        "C - Revise & Resubmit":     ("FFC7CE","991B1B"),
        "D - Review not Required":   ("FFC7CE","991B1B"),
        "Under Review":              ("FFEB9C","713F12"),
        "Cancelled":                 ("FFC7CE","991B1B"),
        "Open":                      ("FFEB9C","713F12"),
        "Closed":                    ("C6EFCE","064E3B"),
        "Replied":                   ("C6EFCE","064E3B"),
        "Pending":                   ("FFEB9C","713F12"),
    }

    def fill(c): return PatternFill("solid", fgColor=c)
    def thin(): s=Side(style="thin",color="B2B2B2"); return Border(left=s,right=s,top=s,bottom=s)

    ws.sheet_view.showGridLines = False
    all_cols = [{"col_key":"_sr","label":"Sr."}] + [{"col_key":c["col_key"],"label":c["label"]} for c in cols]
    nc = len(all_cols)

    def mcell(row, val, bg, fg="FFFFFF", bold=False, sz=11, halign="center"):
        c = ws.cell(row=row, column=1, value=val)
        ws.merge_cells(f"A{row}:{get_column_letter(nc)}{row}")
        c.font = Font(bold=bold, color=fg, size=sz, name="Arial")
        c.fill = fill(bg)
        c.alignment = Alignment(horizontal=halign, vertical="center")
        return c

    dt_name = (dt.get("name") if dt else "") or (dt.get("id") if dt else "") or "REGISTER"
    pid = (proj or {}).get("id")
    dt_id = (dt or {}).get("id")
    expected_reply_rule = db.get_expected_reply_rule(pid, dt_id) if pid and dt_id else None
    
    brand_text = f"Document Control Register - {proj.get('name', '')} ({proj.get('code', '')})"
    if not proj.get('name'): brand_text = "DCR SYSTEM"
    mcell(1, brand_text, PRIMARY, bold=True, sz=14)
    ws.row_dimensions[1].height = 30

    info = "   |   ".join(f"{k}: {v}" for k,v in [
        ("Client",proj.get("client","")),("Consultant",proj.get("mainConsultant","")),
        ("Exported",datetime.datetime.now().strftime("%d-%m-%Y %H:%M"))] if v)
    mcell(2, info, PL, sz=9)
    ws.row_dimensions[2].height = 16
    ws.row_dimensions[3].height = 3

    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.oddFooter.right.text = "Page &[Page] of &[Pages]"
    ws.oddFooter.left.text = "Generated from DCR System"

    col_widths = _excel_sheet_column_widths(cols, dt_name=dt_name, web_widths=web_widths)
    for ci, col in enumerate(all_cols, 1):
        ws.column_dimensions[get_column_letter(ci)].width = col_widths[ci - 1]
        c = ws.cell(row=4, column=ci, value=col["label"])
        c.font = Font(bold=True,color=WHITE,size=10,name="Arial")
        c.fill = fill(PRIMARY)
        c.alignment = Alignment(horizontal="center",vertical="center",wrap_text=True)
        c.border = thin()
    ws.row_dimensions[4].height = 22

    has_exp_col = any(c["col_key"]=="expectedReplyDate" for c in all_cols)
    sr = 1
    if not records:
        c = ws.cell(row=5, column=1, value="No records in this register")
        c.font = Font(italic=True, size=10, name="Arial", color=MUTED)
        ws.merge_cells(f"A5:{get_column_letter(nc)}5")
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[5].height = 24
        total_row = 6
    else:
        for ri, row in enumerate(records):
            rn   = 5 + ri
            is_rev = extract_rev(row.get("docNo","")) > 0
            status_val = row.get("status")
            action_val = row.get("action")
            ov     = is_overdue(row.get("issuedDate"), row.get("docNo"), row.get("actualReplyDate"), has_exp_col, expected_reply_rule, status=status_val, action=action_val, row=row)
            bg     = OV if ov else (ALT if sr%2==0 else WHITE)
            row_values = []

            for ci, col in enumerate(all_cols, 1):
                key = col["col_key"]
                if key=="_sr":                  val = "" if is_rev else str(sr)
                elif key=="expectedReplyDate":  val = format_date(compute_expected_reply(row.get("issuedDate"),row.get("docNo"), expected_reply_rule, status=status_val, action=action_val))
                elif _is_excel_duration_col(key, col["label"]):
                    dur_val = compute_duration(row.get("issuedDate"), row.get("actualReplyDate"), expected_reply_rule, status=status_val, action=action_val)
                    val = str(dur_val) if dur_val is not None else ""
                elif key=="issuedDate":         val = format_date(row.get(key,""))
                elif key=="actualReplyDate":    val = format_date(row.get(key,""))
                elif pr_details_key and key == pr_details_key:
                    val = _resolve_pr_details_value(row, pr_items_map, pr_details_key) or str(row.get(key,"") or "")
                else:                           val = str(row.get(key,"") or "")
                val = _format_multiline_display_value(key, col["label"], val)
                row_values.append(val)
                is_status = _is_status_col(key, col.get("label", ""))
                is_fin = _is_financial_col(key, col.get("label", ""))
                cell_value = _excel_cell_value(key, col["label"], val)

                if key == "fileLocation" and val and val.startswith("http"):
                    c = ws.cell(row=rn, column=ci)
                    c.value = "View"
                    c.hyperlink = val
                    c.font = Font(size=9,name="Arial",color="2563A8",underline="single")
                else:
                    c = ws.cell(row=rn, column=ci, value=cell_value)
                    if isinstance(cell_value, datetime.date):
                        c.number_format = "DD-MM-YYYY"
                    elif is_fin and isinstance(cell_value, (int, float)):
                        c.number_format = '#,##0.00'
                    if _is_excel_duration_col(key, col["label"]) and val == "0":
                        c.value = 0
                    if is_status and val:
                        first_status = val.split(",")[0].strip() if "," in val else val
                        if ", " in val:
                            val = val.replace(", ", "\n")
                            c.value = val # Update cell with newlines
                        bg2, fg2 = _get_status_xl_colors(first_status)
                        c.fill = fill(bg2); c.font = Font(bold=True,size=9,name="Arial",color=fg2)
                    elif key=="docNo":
                        c.fill = fill(bg)
                        c.font = Font(size=10,name="Consolas",bold=not is_rev,
                                      color=MUTED if is_rev else PRIMARY)
                    else:
                        c.fill = fill(bg)
                        c.font = Font(size=10,name="Arial",
                                      color=MUTED if is_rev else ("991B1B" if ov else "1E2A3A"))
                c.border    = thin()
                
                # Apply requested status and financial alignment
                if is_status:
                    c.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
                elif is_fin:
                    c.alignment = Alignment(vertical="center", horizontal="right")
                else:
                    c.alignment = Alignment(
                        vertical="center",
                        wrap_text=_excel_wrap_cell(key, col["label"]),
                        horizontal="center" if _excel_center_col(key, col["label"]) else "left",
                    )
            # Row height will be calculated dynamically at the end
            if not is_rev: sr += 1
        total_row = 5 + len(records)

    real = sum(1 for r in records if extract_rev(r.get("docNo",""))==0)
    mcell(total_row, f"TOTAL: {real} documents  |  {len(records)} submissions", PRIMARY, sz=10, halign="left")
    ws.row_dimensions[total_row].height = 22
    if total_row >= 4:
        ws.auto_filter.ref = f"A4:{get_column_letter(nc)}{max(4, total_row - 1)}"
        
    # TRUE AUTO-FIT (Safe & Accurate)
    for col_idx in range(1, nc + 1):
        col_letter = get_column_letter(col_idx)
        max_length = len(str(ws.cell(row=4, column=col_idx).value or ""))
        
        for row_idx_data in range(5, total_row):
            cell = ws.cell(row=row_idx_data, column=col_idx)
            val = str(cell.value or "")
            lines = val.split('\n')
            longest = max(len(l) for l in lines) if lines else 0
            max_length = max(max_length, longest)
            
        adjusted = min(65, max_length + 3)
        ws.column_dimensions[col_letter].width = max(10, adjusted)

    # TRUE ROW HEIGHT AUTO-FIT
    for row_idx_data in range(5, total_row):
        max_lines = 1
        for col_idx in range(1, nc + 1):
            cell = ws.cell(row=row_idx_data, column=col_idx)
            val = str(cell.value or "")
            if not val: continue
            
            explicit = val.count('\n') + 1
            col_letter = get_column_letter(col_idx)
            width = ws.column_dimensions[col_letter].width or 15
            chars_per_line = max(1, int(width * 1.1))
            
            wrapped = 0
            for line in val.split('\n'):
                wrapped += max(1, len(line) // chars_per_line + (1 if len(line) % chars_per_line > 0 else 0))
                
            cell_lines = max(explicit, wrapped)
            if cell_lines > max_lines:
                max_lines = cell_lines
                
        ws.row_dimensions[row_idx_data].height = max(20, min(100, max_lines * 15))



def _categorize_status(st):
    if not st:
        return "Pending"
    st = str(st).upper()
    
    if any(x in st for x in ["FOR INFORMATION", "INFO", "CLOSED", "REPLIED", "CANCELLED"]):
        return "Info / Closed"
        
    if any(x in st for x in ["A -", "B -", "1- AF", "1- RF", "2- AC", "2- RC", "APPROVED", "NOTED"]):
        return "Approved"
    
    if any(x in st for x in ["C -", "E -", "3- NA", "REJECTED", "REVISE"]):
        return "Rejected"
        
    if any(x in st for x in ["UNDER REVIEW", "UR", "D -"]) or st == "D":
        return "Under Review"
        
    return "Pending"

def _filter_records(records, pid, dt_id, cols, days=None, status_filter=None):
    if not records:
        return []

    # 1. Date filter
    if days and str(days).strip().lower() != 'all':
        from datetime import datetime, timedelta
        try:
            cutoff = (datetime.now() - timedelta(days=int(days))).strftime("%Y-%m-%d")
            records = [r for r in records if (r.get('issuedDate') or '') >= cutoff or (r.get('receivedDate') or '') >= cutoff]
        except Exception:
            pass

    # 2. Status filter
    if not status_filter or str(status_filter).strip().lower() in ('all', ''):
        return records

    sf = str(status_filter).strip().lower()

    if sf == 'overdue':
        from utils import is_overdue
        expected_reply_rule = db.get_expected_reply_rule(pid, dt_id)
        has_exp_col = any(c.get("col_key") == "expectedReplyDate" for c in cols)
        return [
            r for r in records
            if is_overdue(
                r.get("issuedDate"),
                r.get("docNo"),
                r.get("actualReplyDate"),
                has_exp_col,
                expected_reply_rule,
                status=r.get("status"),
                action=r.get("action"),
                row=r
            )
        ]
    elif sf in ('approved', 'accepted', 'approved_only'):
        out = []
        for r in records:
            res_st = _resolve_record_status(r)
            cat = _categorize_status(res_st)
            st_raw = res_st.upper()
            if cat in ("Approved", "Info / Closed") or any(k in st_raw for k in ["APPROV", "ACCEPT", "CODE A", "CODE B", "CLOSED", "REPLIED"]):
                out.append(r)
        return out
    elif sf in ('rejected', 'revise', 'rejected_only'):
        out = []
        for r in records:
            res_st = _resolve_record_status(r)
            cat = _categorize_status(res_st)
            st_raw = res_st.upper()
            if cat == "Rejected" or any(k in st_raw for k in ["REJECT", "REVISE", "CODE C", "RESUBMIT"]):
                out.append(r)
        return out
    else:
        return [r for r in records if _resolve_record_status(r).strip().lower() == sf or str(r.get("status", "")).strip().lower() == sf]

def _write_summary_dashboard(ws, proj, records_by_dt):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    import datetime

    PRIMARY = "1E293B" # Navy Blue
    TEAL = "0D9488"    # Teal/Cyan
    WHITE = "FFFFFF"
    LIGHT = "F8FAFC"
    GRAY = "F1F5F9"
    
    def fill(c): return PatternFill("solid", fgColor=c)
    def thin(): s=Side(style="thin",color="B2B2B2"); return Border(left=s,right=s,top=s,bottom=s)
    
    ws.sheet_view.showGridLines = False
    for col, width in {"A":4, "B":25, "C":15, "D":15, "E":15, "F":15, "G":15, "H":15}.items():
        ws.column_dimensions[col].width = width

    def mcell(row, val, bg, fg="FFFFFF", bold=False, sz=11, halign="center", col_span="G"):
        c = ws.cell(row=row, column=2, value=val)
        ws.merge_cells(f"B{row}:{col_span}{row}")
        c.font = Font(bold=bold, color=fg, size=sz, name="Arial")
        c.fill = fill(bg)
        c.alignment = Alignment(horizontal=halign, vertical="center")
        c.border = thin()
        return c

    mcell(2, f"EXECUTIVE SUMMARY DASHBOARD - {proj.get('name', 'PROJECT')}", PRIMARY, bold=True, sz=14, col_span="H")
    ws.row_dimensions[2].height = 30
    
    mcell(3, f"Project Code: {proj.get('code','')} | Date: {datetime.datetime.now().strftime('%d-%m-%Y')}", "0F172A", sz=10, col_span="H")
    ws.row_dimensions[3].height = 20

    row_idx = 5
    
    TRACKING_TABS = ["LTR", "NOC", "EI", "PR", "WN", "MOM", "QS", "ABD", "SI", "NCR", "LETTER", "NOTICE", "INSTRUCTION"]
    
    for dt_name, records in records_by_dt.items():
        if not records: continue
        
        is_tracking = False
        dt_upper = dt_name.upper()
        for t in TRACKING_TABS:
            if t in dt_upper.split() or t in dt_upper:
                is_tracking = True
                break
                
        col_span = "E" if is_tracking else "H"
        
        # Table Title
        mcell(row_idx, dt_name.upper(), PRIMARY, bold=True, sz=12, halign="left", col_span=col_span)
        ws.row_dimensions[row_idx].height = 25
        row_idx += 1
        
        if is_tracking:
            headers = ["Discipline", "Issued", "Open / Pending", "Closed / Info"]
        else:
            headers = ["Discipline", "Issued", "Approved", "Rejected", "Under Review", "Info / Closed", "Pending"]
            
        for i, h in enumerate(headers, start=2):
            c = ws.cell(row=row_idx, column=i, value=h)
            c.font = Font(bold=True, color=WHITE)
            c.fill = fill(PRIMARY)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = thin()
        ws.row_dimensions[row_idx].height = 22
        row_idx += 1
        
        disc_groups = {}
        for r in records:
            disc = str(r.get("discipline", "")).strip() or "Unspecified"
            disc_groups.setdefault(disc, {"Issued": 0, "Approved": 0, "Rejected": 0, "Under Review": 0, "Info / Closed": 0, "Pending": 0})
            disc_groups[disc]["Issued"] += 1
            cat = _categorize_status(_resolve_record_status(r))
            disc_groups[disc][cat] += 1
            
        tot_issued = 0; tot_app = 0; tot_rej = 0; tot_ur = 0; tot_info = 0; tot_pen = 0
        tot_open = 0; tot_closed = 0
        
        for disc in sorted(disc_groups.keys()):
            counts = disc_groups[disc]
            issued = counts["Issued"]
            app = counts["Approved"]
            rej = counts["Rejected"]
            ur = counts["Under Review"]
            info = counts["Info / Closed"]
            pen = counts["Pending"]
            
            open_count = pen + ur
            closed_count = info + app + rej
            
            tot_issued += issued
            
            if is_tracking:
                tot_open += open_count
                tot_closed += closed_count
                row_data = [disc, issued, open_count, closed_count]
            else:
                tot_app += app; tot_rej += rej; tot_ur += ur; tot_info += info; tot_pen += pen
                row_data = [disc, issued, app, rej, ur, info, pen]
                
            bg = LIGHT if row_idx % 2 == 0 else WHITE
            for i, val in enumerate(row_data, start=2):
                c = ws.cell(row=row_idx, column=i, value=val)
                c.font = Font(color="333333")
                c.fill = fill(bg)
                c.border = thin()
                c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
            ws.row_dimensions[row_idx].height = 20
            row_idx += 1
            
        # Total Row
        if is_tracking:
            row_data = ["TOTAL", tot_issued, tot_open, tot_closed]
        else:
            row_data = ["TOTAL", tot_issued, tot_app, tot_rej, tot_ur, tot_info, tot_pen]
            
        for i, val in enumerate(row_data, start=2):
            c = ws.cell(row=row_idx, column=i, value=val)
            c.font = Font(bold=True, color="333333")
            c.fill = fill(GRAY)
            c.border = thin()
            c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        ws.row_dimensions[row_idx].height = 22
        row_idx += 1
        
        # Percentage Row
        if is_tracking:
            row_data = ["PERCENTAGE", 
                1.0 if tot_issued > 0 else 0,
                tot_open / tot_issued if tot_issued > 0 else 0,
                tot_closed / tot_issued if tot_issued > 0 else 0
            ]
        else:
            row_data = ["PERCENTAGE", 
                1.0 if tot_issued > 0 else 0,
                tot_app / tot_issued if tot_issued > 0 else 0,
                tot_rej / tot_issued if tot_issued > 0 else 0,
                tot_ur / tot_issued if tot_issued > 0 else 0,
                tot_info / tot_issued if tot_issued > 0 else 0,
                tot_pen / tot_issued if tot_issued > 0 else 0
            ]
            
        for i, val in enumerate(row_data, start=2):
            c = ws.cell(row=row_idx, column=i, value=val)
            c.font = Font(bold=True, color=WHITE)
            c.fill = fill(TEAL)
            c.border = thin()
            c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
            if i > 2:
                c.number_format = '0.00%'
        ws.row_dimensions[row_idx].height = 22
        
        # 3 Blank rows between tables
        row_idx += 4
        
    # Auto-fit columns B to H
    for col_idx in range(2, 9):
        col_letter = get_column_letter(col_idx)
        max_len = 10
        for r in range(5, row_idx):
            v = ws.cell(row=r, column=col_idx).value
            if v and isinstance(v, str):
                max_len = max(max_len, len(v))
        ws.column_dimensions[col_letter].width = max_len + 4


def _add_pr_items_raw_sheet(raw_ws, records, pr_items_map):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    PRIMARY = "1F4E78"
    LIGHT = "F0F4F8"
    SECTION = "E8EEF6"
    LABEL = "E2E8F0"

    thin_side = Side(style="thin", color="B2B2B2")
    thin = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def fill(color): return PatternFill("solid", fgColor=color)
    def style_cell(cell, *, font=None, fill_color=None, border=None, align=None):
        if font: cell.font = font
        if fill_color: cell.fill = fill(fill_color)
        if border: cell.border = border
        if align: cell.alignment = align

    def get_pr_status_style(status_text):
        text = str(status_text or "").lower()
        if "pending po" in text: return PatternFill("solid", fgColor="FFC7CE"), Font(name="Arial", size=10, color="9C0006", bold=True)
        if "short by" in text: return PatternFill("solid", fgColor="FFEB9C"), Font(name="Arial", size=10, color="9C5700", bold=True)
        if "awaiting" in text: return PatternFill("solid", fgColor="FCE4D6"), Font(name="Arial", size=10, color="C65911", bold=True)
        if "over-delivered" in text: return PatternFill("solid", fgColor="E4DFEC"), Font(name="Arial", size=10, color="5F497A", bold=True)
        if "over-ordered" in text: return PatternFill("solid", fgColor="DDEBF7"), Font(name="Arial", size=10, color="1F4E78", bold=True)
        if "completed" in text: return PatternFill("solid", fgColor="C6EFCE"), Font(name="Arial", size=10, color="006100", bold=True)
        return PatternFill("solid", fgColor="F3F4F6"), Font(name="Arial", size=10, color="374151")

    def get_pr_variance_text(pr_qty, po_qty, del_qty):
        try: pr = float(pr_qty or 0)
        except: pr = 0.0
        try: po = float(po_qty or 0)
        except: po = 0.0
        try: delq = float(del_qty or 0)
        except: delq = 0.0
        if po == 0: return "Pending PO"
        if po > 0 and po < pr: return f"Short by {pr - po}"
        if po >= pr and delq < po: return f"Awaiting {po - delq}"
        if delq > po: return f"Over-delivered: +{delq - po}"
        if po > pr and delq >= po: return f"Over-ordered: +{po - pr}"
        if delq == po and po == pr: return "Completed"
        return "Unknown"

    def _pick_first(doc, keys):
        for k in keys:
            if doc.get(k): return doc.get(k)
        return None

    raw_ws.sheet_view.showGridLines = False

    raw_headers = ["sort_order", "row_type", "description", "unit", "PR Qty", "PO Ref", "PO Qty", "Delivered Qty", "Status", "remarks"]
    raw_ws.merge_cells("A1:J1")
    c = raw_ws["A1"]
    c.value = "PR ITEMS RAW"
    style_cell(
        c,
        font=Font(name="Arial", size=12, bold=True, color=PRIMARY),
        fill_color=LIGHT,
        border=thin,
        align=Alignment(horizontal="center", vertical="center"),
    )
    raw_ws.row_dimensions[1].height = 22
    for idx, label in enumerate(raw_headers, start=1):
        c = raw_ws.cell(row=2, column=idx, value=label)
        c.font = Font(name="Arial", size=10, bold=True)
        c.fill = fill(LABEL)
        c.border = thin
        c.alignment = Alignment(horizontal="center")
    for col, width in {1: 12, 2: 12, 3: 52, 4: 12, 5: 10, 6: 15, 7: 10, 8: 12, 9: 18, 10: 24}.items():
        raw_ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width
    raw_ws.freeze_panes = "A3"
    raw_row = 3
    for row in records:
        pr_number = _pick_first(row, ("docNo", "prNo", "prNumber")) or f"PR-{str(row.get('_id',''))[:8]}"
        items = pr_items_map.get(row.get("_id"), [])
        raw_ws.merge_cells(start_row=raw_row, start_column=1, end_row=raw_row, end_column=10)
        c = raw_ws.cell(row=raw_row, column=1, value=pr_number)
        c.border = thin
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.font = Font(name="Arial", size=10, bold=True, color=PRIMARY)
        c.fill = fill(LABEL)
        for col in range(2, 11):
            raw_ws.cell(row=raw_row, column=col).border = thin
            raw_ws.cell(row=raw_row, column=col).fill = fill(LABEL)
        raw_ws.row_dimensions[raw_row].height = 20
        raw_row += 1
        if not items:
            values = ["", "item", "No PR items", "", "", "", "", "", "", ""]
            for col, val in enumerate(values, start=1):
                c = raw_ws.cell(row=raw_row, column=col, value=val)
                c.border = thin
                c.alignment = Alignment(vertical="top", wrap_text=True)
            raw_row += 1
        else:
            item_sort = 1
            for it in items:
                row_type = str(it.get("row_type", "item") or "item").strip().lower()
                is_header = row_type == "header"
                values = [
                    "" if is_header else item_sort,
                    row_type,
                    str(it.get("item_name", "") or "").strip(),
                    "" if is_header else str(it.get("unit", "") or "").strip(),
                    "" if is_header else it.get("quantity", ""),
                    "" if is_header else str(it.get("po_ref", "") or "").strip(),
                    "" if is_header else it.get("po_qty", ""),
                    "" if is_header else it.get("delivered_qty", ""),
                    "" if is_header else get_pr_variance_text(it.get("quantity"), it.get("po_qty"), it.get("delivered_qty")),
                    "" if is_header else str(it.get("remarks", "") or "").strip(),
                ]
                for col, val in enumerate(values, start=1):
                    c = raw_ws.cell(row=raw_row, column=col, value=val)
                    c.border = thin
                    c.alignment = Alignment(vertical="top", wrap_text=True)
                    if is_header:
                        c.font = Font(name="Arial", size=10, bold=True, color=PRIMARY)
                        c.fill = fill(SECTION)
                    elif col == 9 and val:
                        fill_obj, font_obj = get_pr_status_style(val)
                        c.fill = fill_obj
                        c.font = font_obj
                        c.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
                if is_header:
                    raw_ws.row_dimensions[raw_row].height = 22
                else:
                    item_sort += 1
                raw_row += 1

    if raw_row > 3:
        raw_ws.auto_filter.ref = f"A2:J{raw_row-1}"

def _build_pr_register_excel(proj, dt, records, pr_items_map, pr_details_key):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PR Summary"
    raw_ws = wb.create_sheet("PR Items Raw")
    ws.sheet_view.showGridLines = False
    raw_ws.sheet_view.showGridLines = False

    PRIMARY = "1F4E78"
    ACCENT = "2563A8"
    LIGHT = "F0F4F8"
    SECTION = "E8EEF6"
    LABEL = "E2E8F0"
    SUBTLE = "F8FAFC"
    WHITE = "FFFFFF"
    MUTED = "64748B"
    TEXT = "1E2A3A"

    thin_side = Side(style="thin", color="B2B2B2")
    thin = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    top_rule = Border(top=thin_side)

    def fill(color):
        return PatternFill("solid", fgColor=color)

    def style_cell(cell, *, font=None, fill_color=None, border=None, align=None):
        if font: cell.font = font
        if fill_color: cell.fill = fill(fill_color)
        if border: cell.border = border
        if align: cell.alignment = align

    for col, width in {"A": 6, "B": 22, "C": 13, "D": 18, "E": 64, "F": 14}.items():
        ws.column_dimensions[col].width = width
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = False
    ws.oddFooter.right.text = "Page &[Page] of &[Pages]"
    ws.oddFooter.left.text = "Generated from DCR System"

    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "PURCHASE REQUISITION REGISTER"
    style_cell(
        c,
        font=Font(name="Arial", size=16, bold=True, color=PRIMARY),
        fill_color=LIGHT,
        border=thin,
        align=Alignment(horizontal="center", vertical="center"),
    )
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:F2")
    c = ws["A2"]
    c.value = "Document Control Register"
    style_cell(
        c,
        font=Font(name="Arial", size=10, italic=True, color=MUTED),
        fill_color=LIGHT,
        border=thin,
        align=Alignment(horizontal="center", vertical="center"),
    )
    ws.row_dimensions[2].height = 18
    ws.merge_cells("A3:F3")
    c = ws["A3"]
    c.value = ""
    c.fill = fill(WHITE)
    c.border = Border(bottom=thin_side)
    ws.row_dimensions[3].height = 6

    ws.merge_cells("A4:F4")
    c = ws["A4"]
    c.value = "PROJECT / PR INFORMATION"
    style_cell(
        c,
        font=Font(name="Arial", size=11, bold=True, color=WHITE),
        fill_color=ACCENT,
        border=thin,
        align=Alignment(horizontal="left", vertical="center"),
    )
    ws.row_dimensions[4].height = 20

    meta_fields = [
        ("Project Name", proj.get("name", "")),
        ("Project Code", proj.get("code", "")),
        ("Register", str(dt.get("name", "") or dt.get("id", "PR")).strip()),
        ("Exported", datetime.datetime.now().strftime("%d-%m-%Y %H:%M")),
        ("Total PRs", str(len(records))),
    ]
    meta_fields = [(k, v) for k, v in meta_fields if str(v or "").strip()]
    row_no = 5
    for i in range(0, len(meta_fields), 2):
        left = meta_fields[i]
        right = meta_fields[i + 1] if i + 1 < len(meta_fields) else None
        ws[f"A{row_no}"] = left[0]
        style_cell(
            ws[f"A{row_no}"],
            font=Font(name="Arial", size=10, bold=True, color=PRIMARY),
            fill_color=LABEL,
            border=thin,
            align=Alignment(vertical="center"),
        )
        ws.merge_cells(f"B{row_no}:C{row_no}")
        ws[f"B{row_no}"] = left[1]
        style_cell(
            ws[f"B{row_no}"],
            font=Font(name="Arial", size=10, color=TEXT),
            fill_color=WHITE,
            border=thin,
            align=Alignment(vertical="center", wrap_text=True),
        )
        for cell in (f"C{row_no}",):
            ws[cell].border = thin
        if right:
            ws[f"D{row_no}"] = right[0]
            style_cell(
                ws[f"D{row_no}"],
                font=Font(name="Arial", size=10, bold=True, color=PRIMARY),
                fill_color=LABEL,
                border=thin,
                align=Alignment(vertical="center"),
            )
            ws[f"E{row_no}"] = right[1]
            style_cell(
                ws[f"E{row_no}"],
                font=Font(name="Arial", size=10, color=TEXT),
                fill_color=WHITE,
                border=thin,
                align=Alignment(vertical="center", wrap_text=True),
            )
        else:
            ws[f"D{row_no}"].fill = fill(WHITE)
            ws[f"D{row_no}"].border = thin
            ws[f"E{row_no}"].fill = fill(WHITE)
            ws[f"E{row_no}"].border = thin
        ws.row_dimensions[row_no].height = 20
        row_no += 1

    ws.merge_cells(f"A{row_no}:F{row_no}")
    c = ws[f"A{row_no}"]
    c.value = "REQUISITION SUMMARY"
    style_cell(
        c,
        font=Font(name="Arial", size=11, bold=True, color=WHITE),
        fill_color=PRIMARY,
        border=thin,
        align=Alignment(horizontal="left", vertical="center"),
    )
    ws.row_dimensions[row_no].height = 20
    row_no += 1

    summary_text = (
        f"Total requisitions: {len(records)}\n"
        f"Project: {proj.get('name', '')} ({proj.get('code', '')})\n"
        f"Generated from DCR System on {datetime.datetime.now().strftime('%d-%m-%Y %H:%M')}"
    )
    detail_lines = max(3, min(8, len(str(summary_text).splitlines()) + 1))
    ws.merge_cells(f"A{row_no}:F{row_no}")
    c = ws[f"A{row_no}"]
    c.value = summary_text
    style_cell(
        c,
        font=Font(name="Arial", size=10, color=TEXT),
        fill_color=SUBTLE,
        border=thin,
        align=Alignment(vertical="top", wrap_text=True),
    )
    ws.row_dimensions[row_no].height = detail_lines * 16
    row_no += 2

    table_header_row = row_no
    headers = ["No.", "PR Number", "PR Date", "Discipline / Trade", "PR Title", "Prepared By"]
    for idx, label in enumerate(headers, start=1):
        c = ws.cell(row=table_header_row, column=idx, value=label)
        style_cell(
            c,
            font=Font(name="Arial", size=10, bold=True, color=WHITE),
            fill_color=PRIMARY,
            border=thin,
            align=Alignment(horizontal="center", vertical="center", wrap_text=True),
        )
    ws.row_dimensions[table_header_row].height = 22
    ws.freeze_panes = f"A{table_header_row + 1}"
    ws.print_title_rows = f"{table_header_row}:{table_header_row}"
    ws.sheet_view.zoomScale = 90

    item_no = 1
    data_row = table_header_row + 1
    if records:
        for row in records:
            pr_number = _pick_first(row, ("docNo", "prNo", "prNumber")) or f"PR-{str(row.get('_id',''))[:8]}"
            pr_date = format_date(_pick_first(row, ("issuedDate", "prDate", "date")))
            discipline = _pick_first(row, ("discipline",))
            trade = _pick_first(row, ("trade",))
            disc_trade = " / ".join([v for v in [discipline, trade] if v]) or "Unspecified"
            pr_title = _pick_first(row, ("title", "subject", "description", "docTitle")) or _resolve_pr_details_value(row, pr_items_map, pr_details_key)
            prepared_by = _pick_first(row, ("preparedBy", "prepared_by", "requestedBy", "requester", "requested_by"))
            values = [item_no, pr_number, pr_date, disc_trade, pr_title, prepared_by]
            row_fill = WHITE if item_no % 2 else SUBTLE
            for col, val in enumerate(values, start=1):
                cell = ws.cell(row=data_row, column=col, value=val)
                style_cell(
                    cell,
                    font=Font(name="Arial", size=10, color=TEXT),
                    fill_color=row_fill,
                    border=thin,
                    align=Alignment(
                        horizontal="center" if col in (1, 3) else "left",
                        vertical="top",
                        wrap_text=True,
                    ),
                )
            ws.row_dimensions[data_row].height = 34 if len(str(pr_title or "")) > 80 else 22
            item_no += 1
            data_row += 1
    else:
        ws.merge_cells(start_row=data_row, start_column=1, end_row=data_row, end_column=6)
        c = ws.cell(row=data_row, column=1, value="No requisitions in this register")
        c.font = Font(name="Arial", size=10, italic=True, color=MUTED)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin
        ws.row_dimensions[data_row].height = 20
        data_row += 1

    sig_row = data_row + 2
    signatures = [("Prepared By", "A", "B"), ("Reviewed By", "C", "D"), ("Approved By", "E", "F")]
    ws.merge_cells(f"A{sig_row-1}:F{sig_row-1}")
    c = ws[f"A{sig_row-1}"]
    c.value = "SIGNATURES"
    style_cell(
        c,
        font=Font(name="Arial", size=11, bold=True, color=WHITE),
        fill_color=ACCENT,
        border=thin,
        align=Alignment(horizontal="left", vertical="center"),
    )
    ws.row_dimensions[sig_row-1].height = 20
    for label, start_col, end_col in signatures:
        ws.merge_cells(f"{start_col}{sig_row}:{end_col}{sig_row}")
        top = ws[f"{start_col}{sig_row}"]
        top.value = ""
        top.border = top_rule
        top.fill = fill(WHITE)
        top.alignment = Alignment(horizontal="center")
        ws.merge_cells(f"{start_col}{sig_row+1}:{end_col}{sig_row+1}")
        lbl = ws[f"{start_col}{sig_row+1}"]
        lbl.value = label
        lbl.font = Font(name="Arial", size=9, bold=True, color=MUTED)
        lbl.alignment = Alignment(horizontal="center")
        lbl.fill = fill(SUBTLE)
    ws.row_dimensions[sig_row].height = 22
    ws.row_dimensions[sig_row + 1].height = 18

    footer_row = sig_row + 3
    ws.merge_cells(f"A{footer_row}:F{footer_row}")
    c = ws[f"A{footer_row}"]
    c.value = f"Generated from DCR System | Export date: {datetime.datetime.now().strftime('%d-%m-%Y %H:%M')}"
    c.font = Font(name="Arial", size=8, italic=True, color=MUTED)
    c.alignment = Alignment(horizontal="right")
    c.border = Border(top=thin_side)

    def get_pr_status_style(status_text):
        text = str(status_text or "").lower()
        if "pending po" in text:
            return PatternFill("solid", fgColor="FFC7CE"), Font(name="Arial", size=10, color="9C0006", bold=True)
        if "short by" in text:
            return PatternFill("solid", fgColor="FFEB9C"), Font(name="Arial", size=10, color="9C5700", bold=True)
        if "awaiting" in text:
            return PatternFill("solid", fgColor="FCE4D6"), Font(name="Arial", size=10, color="C65911", bold=True)
        if "over-delivered" in text:
            return PatternFill("solid", fgColor="E4DFEC"), Font(name="Arial", size=10, color="5F497A", bold=True)
        if "over-ordered" in text:
            return PatternFill("solid", fgColor="DDEBF7"), Font(name="Arial", size=10, color="1F4E78", bold=True)
        if "completed" in text:
            return PatternFill("solid", fgColor="C6EFCE"), Font(name="Arial", size=10, color="006100", bold=True)
        return PatternFill("solid", fgColor="F3F4F6"), Font(name="Arial", size=10, color="374151")

    def get_pr_variance_text(pr_qty, po_qty, del_qty):
        try: pr = float(pr_qty or 0)
        except: pr = 0.0
        try: po = float(po_qty or 0)
        except: po = 0.0
        try: delq = float(del_qty or 0)
        except: delq = 0.0
        if po == 0: return "Pending PO"
        if po > 0 and po < pr: return f"Short by {pr - po}"
        if po >= pr and delq < po: return f"Awaiting {po - delq}"
        if delq > po: return f"Over-delivered: +{delq - po}"
        if po > pr and delq >= po: return f"Over-ordered: +{po - pr}"
        if delq == po and po == pr: return "Completed"
        return "Unknown"

    raw_headers = ["sort_order", "row_type", "description", "unit", "PR Qty", "PO Ref", "PO Qty", "Delivered Qty", "Status", "remarks"]
    raw_ws.merge_cells("A1:J1")
    c = raw_ws["A1"]
    c.value = "PR ITEMS RAW"
    style_cell(
        c,
        font=Font(name="Arial", size=12, bold=True, color=PRIMARY),
        fill_color=LIGHT,
        border=thin,
        align=Alignment(horizontal="center", vertical="center"),
    )
    raw_ws.row_dimensions[1].height = 22
    for idx, label in enumerate(raw_headers, start=1):
        c = raw_ws.cell(row=2, column=idx, value=label)
        c.font = Font(name="Arial", size=10, bold=True)
        c.fill = fill(LABEL)
        c.border = thin
        c.alignment = Alignment(horizontal="center")
    for col, width in {1: 12, 2: 12, 3: 52, 4: 12, 5: 10, 6: 15, 7: 10, 8: 12, 9: 18, 10: 24}.items():
        raw_ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width
    raw_ws.freeze_panes = "A3"
    raw_row = 3
    for row in records:
        pr_number = _pick_first(row, ("docNo", "prNo", "prNumber")) or f"PR-{str(row.get('_id',''))[:8]}"
        items = pr_items_map.get(row.get("_id"), [])
        raw_ws.merge_cells(start_row=raw_row, start_column=1, end_row=raw_row, end_column=10)
        c = raw_ws.cell(row=raw_row, column=1, value=pr_number)
        c.border = thin
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.font = Font(name="Arial", size=10, bold=True, color=PRIMARY)
        c.fill = fill(LABEL)
        for col in range(2, 11):
            raw_ws.cell(row=raw_row, column=col).border = thin
            raw_ws.cell(row=raw_row, column=col).fill = fill(LABEL)
        raw_ws.row_dimensions[raw_row].height = 20
        raw_row += 1
        if not items:
            values = ["", "item", "No PR items", "", "", "", "", "", "", ""]
            for col, val in enumerate(values, start=1):
                c = raw_ws.cell(row=raw_row, column=col, value=val)
                c.border = thin
                c.alignment = Alignment(vertical="top", wrap_text=True)
            raw_row += 1
        else:
            item_sort = 1
            for it in items:
                row_type = str(it.get("row_type", "item") or "item").strip().lower()
                is_header = row_type == "header"
                values = [
                    "" if is_header else item_sort,
                    row_type,
                    str(it.get("item_name", "") or "").strip(),
                    "" if is_header else str(it.get("unit", "") or "").strip(),
                    "" if is_header else it.get("quantity", ""),
                    "" if is_header else str(it.get("po_ref", "") or "").strip(),
                    "" if is_header else it.get("po_qty", ""),
                    "" if is_header else it.get("delivered_qty", ""),
                    "" if is_header else get_pr_variance_text(it.get("quantity"), it.get("po_qty"), it.get("delivered_qty")),
                    "" if is_header else str(it.get("remarks", "") or "").strip(),
                ]
                for col, val in enumerate(values, start=1):
                    c = raw_ws.cell(row=raw_row, column=col, value=val)
                    c.border = thin
                    c.alignment = Alignment(vertical="top", wrap_text=True)
                    if is_header:
                        c.font = Font(name="Arial", size=10, bold=True, color=PRIMARY)
                        c.fill = fill(SECTION)
                    elif col == 9 and val:
                        fill_obj, font_obj = get_pr_status_style(val)
                        c.fill = fill_obj
                        c.font = font_obj
                        c.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
                if is_header:
                    raw_ws.row_dimensions[raw_row].height = 22
                else:
                    item_sort += 1
                raw_row += 1

    if raw_row > 3:
        raw_ws.auto_filter.ref = f"A2:J{raw_row-1}"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


@exporting_bp.route("/api/export_all/<pid>")
def api_export_all(pid):
    try:
        u = current_user()
        if not can_view_project(pid, u):
            return jsonify(error="Forbidden"), 403
        import openpyxl

        proj    = db.get_project(pid) or {}
        all_dts = db.get_doc_types(pid)
        dts     = filter_allowed_doc_types(pid, all_dts, u)
        if all_dts and not dts:
            return jsonify(error="Document type access denied"), 403
        if u:
            try:
                db.log_action(u["username"], "EXPORT_EXCEL", pid,
                              detail=f"Exported all tabs of project '{(proj.get('code') or pid)}' to Excel")
            except Exception:
                pass
        wb      = openpyxl.Workbook()
        wb.remove(wb.active)  # remove default sheet

        PRIMARY="1F4E78"; PL="2563A8"; WHITE="FFFFFF"; ALT="F8FAFC"; OV="FFF5F5"; MUTED="374151"
        STATUS_XL = {
            "A - Approved":              ("C6EFCE","064E3B"),
            "B - Approved As Noted":     ("C6EFCE","064E3B"),
            "B,C - Approved & Resubmit": ("FFEB9C","713F12"),
            "C - Revise & Resubmit":     ("FFC7CE","991B1B"),
            "D - Review not Required":   ("FFC7CE","991B1B"),
            "Under Review":              ("FFEB9C","713F12"),
            "Cancelled":                 ("FFC7CE","991B1B"),
            "Open":                      ("FFEB9C","713F12"),
            "Closed":                    ("C6EFCE","064E3B"),
            "Replied":                   ("C6EFCE","064E3B"),
            "Pending":                   ("FFEB9C","713F12"),
        }
        def fill(c): return PatternFill("solid", fgColor=c)
        def thin(): s=Side(style="thin",color="B2B2B2"); return Border(left=s,right=s,top=s,bottom=s)

        from flask import request
        days = request.args.get('days')
        status_filter = request.args.get('status')
        
        cutoff = None
        if days and days != 'all':
            from datetime import datetime, timedelta
            try: cutoff = (datetime.now() - timedelta(days=int(days))).strftime("%Y-%m-%d")
            except: pass

        records_by_dt = {}
        for dt in dts:
            cols    = [c for c in db.get_columns(pid, dt["id"]) if c["visible"]]
            records = sorted(db.get_records(pid, dt["id"]), key=_doc_revision_sort_key)
            
            # Apply Filters
            records = _filter_records(records, pid, dt["id"], cols, days, status_filter)
                
            records_by_dt[dt["name"] or dt["id"]] = records
            
            is_pr = _is_pr_dt(dt)
            pr_details_key = _pr_details_key(cols) if is_pr else None
            pr_items_map = db.get_pr_items_for_records([r.get("_id") for r in records]) if is_pr else {}
            web_widths = db.get_col_widths(pid, dt["id"])
            ws = wb.create_sheet(title=dt["id"][:31])
            _write_register_excel_sheet(ws, proj, dt, cols, records, pr_items_map, pr_details_key, web_widths)
            if is_pr:
                raw_ws = wb.create_sheet(title=f"{dt['id'][:20]} Items Raw")
                _add_pr_items_raw_sheet(raw_ws, records, pr_items_map)

        if not wb.sheetnames:
            ws = wb.create_sheet("Empty"); ws.cell(1,1,"No data")
            
        # Build Summary Dashboard
        summary_ws = wb.create_sheet(title="Dashboard", index=0)
        _write_summary_dashboard(summary_ws, proj, records_by_dt)

        buf = io.BytesIO(); wb.save(buf); buf.seek(0)
        fname = f"{proj.get('code','DCR')}_All_Registers.xlsx"
        return send_file(buf, as_attachment=True, download_name=fname,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e:
        import traceback
        return traceback.format_exc(), 500


@exporting_bp.route("/api/export/<pid>/<dt_id>")
def api_export(pid, dt_id):
    try:
        import openpyxl
        from flask import request
        u = current_user()
        if not can_view_project(pid, u):
            return jsonify(error="Forbidden"), 403
        if not can_access_doc_type(pid, dt_id, u):
            return jsonify(error="Document type access denied"), 403
        if u:
            try:
                db.log_action(u.get("username", ""), "EXPORT_EXCEL", project_id=pid, dt_id=dt_id,
                              detail=f"Exported tab '{dt_id}' to Excel")
            except Exception:
                pass

        proj    = db.get_project(pid) or {}
        cols    = [c for c in db.get_columns(pid, dt_id) if c["visible"]]
        records = sorted(db.get_records(pid, dt_id), key=_doc_revision_sort_key)
        
        # Apply Filters
        days = request.args.get('days')
        status_filter = request.args.get('status')
        records = _filter_records(records, pid, dt_id, cols, days, status_filter)
        dts     = db.get_doc_types(pid)
        dt      = next((d for d in dts if d["id"] == dt_id), None)
        is_pr = _is_pr_dt(dt)
        pr_details_key = _pr_details_key(cols) if is_pr else None
        pr_items_map = db.get_pr_items_for_records([r.get("_id") for r in records]) if is_pr else {}
        web_widths = db.get_col_widths(pid, dt_id)

        if is_pr:
            buf = _build_pr_register_excel(proj, dt or {"id": dt_id, "name": dt_id}, records, pr_items_map, pr_details_key)
            fname = f"{_safe_excel_name_part(proj.get('code','DCR'), 'DCR')}_{_safe_excel_name_part(dt_id, 'PR')}_Register.xlsx"
            return send_file(
                buf,
                as_attachment=True,
                download_name=fname,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = dt_id[:31]
        _write_register_excel_sheet(ws, proj, dt or {"id": dt_id, "name": dt_id}, cols, records, pr_items_map, pr_details_key, web_widths)
        buf = io.BytesIO(); wb.save(buf); buf.seek(0)
        fname = f"{proj.get('code','DCR')}_{dt_id}_Register.xlsx"
        return send_file(buf, as_attachment=True, download_name=fname,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e:
        import traceback
        return traceback.format_exc(), 500





def _build_executive_summary_pdf(pid, dt_id=None, user=None):
    from flask import render_template

    import datetime
    
    proj = db.get_project(pid) or {}
    dts = db.get_doc_types(pid)
    
    if dt_id and dt_id != "all":
        dts = [d for d in dts if d["id"] == dt_id]
    if user is not None:
        dts = filter_allowed_doc_types(pid, dts, user)
        
    registers_data = []
    total_docs = 0
    total_approved = 0
    total_pending = 0
    
    # Check date filters
    from flask import request
    days = request.args.get('days')
    status_filter = request.args.get('status')
    cutoff = None
    if days and days != 'all':
        try: cutoff = (datetime.datetime.now() - datetime.timedelta(days=int(days))).strftime("%Y-%m-%d")
        except: pass

    for dt in dts:
        records = db.get_records(pid, dt["id"])
        
        # Apply Filters
        cols = db.get_columns(pid, dt["id"])
        records = _filter_records(records, pid, dt["id"], cols, days, status_filter)

        count = len(records)
        if count == 0:
            registers_data.append({"name": dt.get("name") or dt.get("id"), "total": 0, "approved": 0, "pending": 0})
            continue
            
        approved = sum(1 for r in records if _is_record_approved(r))
        is_ltr = "LTR" in (dt.get("name") or "").upper() or "LETTER" in (dt.get("name") or "").upper()
        if is_ltr:
            pending = 0
            pending_display = "N/A"
        else:
            pending = max(0, count - approved)
            total_pending += pending
            pending_display = pending
        
        total_docs += count
        total_approved += approved
        
        registers_data.append({
            "name": dt.get("name") or dt.get("id"),
            "total": count,
            "approved": approved,
            "pending": pending,
            "pending_display": pending_display,
            "records": records,
            "cols": db.get_columns(pid, dt["id"]),
            "web_widths": db.get_col_widths(pid, dt["id"])
        })
        
    logo_l = db.get_logo(pid, "logo_left")
    logo_r = db.get_logo(pid, "logo_right")
    if logo_l and "," in logo_l: logo_l = logo_l.split(",", 1)[1]
    if logo_r and "," in logo_r: logo_r = logo_r.split(",", 1)[1]

    from reportlab.platypus import BaseDocTemplate, Table, TableStyle, Paragraph, Spacer, Image, PageTemplate, Frame, NextPageTemplate, PageBreak
    from reportlab.lib.pagesizes import A4, A3, landscape, portrait
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch, mm
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    import io
    import os
    from PIL import Image as PILImage
    import base64
    import arabic_reshaper
    from bidi.algorithm import get_display

    def fix_arabic(text):
        if not text: return text
        text_str = str(text)
        try:
            if any("\u0600" <= c <= "\u06FF" for c in text_str):
                # Configure reshaper to avoid ligature bugs in some PDF viewers
                reshaper = arabic_reshaper.ArabicReshaper(configuration={
                    'delete_harakat': True,
                    'support_ligatures': False,
                })
                lines = text_str.split('\n')
                bidi_lines = []
                for line in lines:
                    reshaped = reshaper.reshape(line)
                    bidi_lines.append(get_display(reshaped))
                return '\n'.join(bidi_lines)
        except:
            pass
        return text_str

    font_name = 'Helvetica'
    font_name_bold = 'Helvetica-Bold'
    try:
        font_path = os.path.join(os.path.dirname(__file__), '..', 'static', 'fonts', 'Amiri-Regular.ttf')
        font_bold_path = os.path.join(os.path.dirname(__file__), '..', 'static', 'fonts', 'Amiri-Bold.ttf')
        if os.path.exists(font_path):
            pdfmetrics.registerFont(TTFont('Amiri', font_path))
            font_name = 'Amiri'
            if os.path.exists(font_bold_path):
                pdfmetrics.registerFont(TTFont('Amiri-Bold', font_bold_path))
                font_name_bold = 'Amiri-Bold'
            else:
                font_name_bold = 'Amiri'
    except Exception:
        pass
    
    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=portrait(A4), rightMargin=5*mm, leftMargin=5*mm, topMargin=10*mm, bottomMargin=10*mm)
    
    frame_p = Frame(doc.leftMargin, doc.bottomMargin, portrait(A4)[0]-10*mm, portrait(A4)[1]-20*mm, id='portrait_frame')
    template_p = PageTemplate(id='Portrait', frames=frame_p, pagesize=portrait(A4))
    
    frame_l = Frame(5*mm, 5*mm, landscape(A3)[0]-10*mm, landscape(A3)[1]-10*mm, id='landscape_frame')
    template_l = PageTemplate(id='LandscapeA3', frames=frame_l, pagesize=landscape(A3))
    
    doc.addPageTemplates([template_p, template_l])
    elements = []
    styles = getSampleStyleSheet()
    
    # Custom styles
    title_style = ParagraphStyle(
        'TitleStyle',
        parent=styles['Heading1'],
        fontSize=20,
        fontName=font_name_bold,
        textColor=colors.HexColor("#0f172a"),
        spaceAfter=5,
        alignment=1 # Center
    )
    sub_style = ParagraphStyle(
        'SubStyle',
        parent=styles['Normal'],
        fontSize=12,
        fontName=font_name,
        textColor=colors.HexColor("#475569"),
        spaceAfter=20,
        alignment=1
    )
    
    # Title
    brand_title = fix_arabic(f"Document Control Register - {proj.get('name', 'Project')}")
    elements.append(Paragraph(brand_title, title_style))
    sub_title = " | ".join(f"{k}: {v}" for k,v in [
        ("Code", proj.get("code","")),
        ("Client", proj.get("client","")),
        ("Consultant", proj.get("mainConsultant",""))] if v)
    elements.append(Paragraph(fix_arabic(sub_title), sub_style))
    
    # Meta Box
    meta_data = [
        ["Generated On", "Total Documents", "Completion Status"],
        [
            datetime.datetime.now().strftime("%d-%m-%Y %H:%M"),
            str(total_docs),
            f"{total_approved / total_docs * 100:.1f}%" if total_docs > 0 else "0%"
        ]
    ]
    meta_table = Table(meta_data, colWidths=[60*mm, 60*mm, 60*mm])
    meta_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor("#f8fafc")),
        ('TEXTCOLOR', (0,0), (-1,0), colors.HexColor("#64748b")),
        ('TEXTCOLOR', (0,1), (-1,1), colors.HexColor("#0f172a")),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 9),
        ('FONTNAME', (0,1), (-1,1), 'Helvetica-Bold'),
        ('FONTSIZE', (0,1), (-1,1), 12),
        ('BOTTOMPADDING', (0,0), (-1,0), 2),
        ('TOPPADDING', (0,1), (-1,1), 2),
        ('BOX', (0,0), (-1,-1), 1, colors.HexColor("#cbd5e1")),
    ]))
    elements.append(meta_table)
    elements.append(Spacer(1, 20*mm))
    
    # Registers Table
    summary_title_style = ParagraphStyle('SummaryTitle', parent=styles['Heading2'], alignment=1)
    elements.append(Paragraph("Document Registers Summary", summary_title_style))
    table_data = [["Document Type", "Total Records", "Approved / Closed", "Pending / Overdue", "Status"]]
    
    for dt in registers_data:
        status_text = "Up to date" if dt["pending"] == 0 and dt["total"] > 0 else ("Action Required" if dt["pending"] > 0 else "Empty")
        if dt.get("pending_display") == "N/A":
            status_text = "N/A"
            
        table_data.append([
            dt["name"],
            str(dt["total"]),
            str(dt["approved"]),
            str(dt.get("pending_display", dt["pending"])),
            status_text
        ])
    
    # Grand Total
    table_data.append([
        "GRAND TOTAL",
        str(total_docs),
        str(total_approved),
        str(total_pending),
        ""
    ])
    
    reg_table = Table(table_data, colWidths=[55*mm, 30*mm, 35*mm, 35*mm, 25*mm])
    reg_style = [
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e40af")),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('ALIGN', (0,0), (0,-1), 'LEFT'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 10),
        ('BOTTOMPADDING', (0,0), (-1,0), 8),
        ('TOPPADDING', (0,0), (-1,0), 8),
        ('INNERGRID', (0,0), (-1,-2), 0.25, colors.HexColor("#e2e8f0")),
        ('BOX', (0,0), (-1,-2), 0.25, colors.HexColor("#e2e8f0")),
    ]
    
    # Zebra striping
    for i in range(1, len(table_data)-1):
        if i % 2 == 0:
            reg_style.append(('BACKGROUND', (0,i), (-1,i), colors.HexColor("#f8fafc")))
            
    # Highlight columns
    for i in range(1, len(table_data)):
        reg_style.append(('TEXTCOLOR', (2,i), (2,i), colors.HexColor("#166534"))) # Green approved
        reg_style.append(('TEXTCOLOR', (3,i), (3,i), colors.HexColor("#991b1b"))) # Red pending
        reg_style.append(('FONTNAME', (2,i), (3,i), 'Helvetica-Bold'))
        
    # Grand Total row styling
    reg_style.extend([
        ('BACKGROUND', (0,-1), (-1,-1), colors.HexColor("#eff6ff")),
        ('FONTNAME', (0,-1), (-1,-1), 'Helvetica-Bold'),
        ('LINEABOVE', (0,-1), (-1,-1), 1.5, colors.HexColor("#1e40af")),
    ])
    
    reg_table.setStyle(TableStyle(reg_style))
    elements.append(reg_table)
    
    # ---------------------------------------------------------
    # Generate the missing pages: A separate table for each DT
    # ---------------------------------------------------------
    
    # Switch to A3 Landscape for the wide tables
    elements.append(NextPageTemplate('LandscapeA3'))
    
    for dt_data in registers_data:
        records = dt_data.get("records", [])
        if not records: continue
        
        elements.append(PageBreak())
        elements.append(Paragraph(f"{dt_data['name']} - Document Register", styles['Heading2']))
        elements.append(Spacer(1, 10*mm))
        
        cols = [c for c in dt_data.get("cols", []) if c.get("visible")]
        if not cols: continue
        
        body_style_center = ParagraphStyle(
            'BodyStyleCenter', parent=styles['Normal'], fontSize=8, fontName=font_name,
            textColor=colors.HexColor("#1e293b"), leading=11, alignment=1
        )
        body_style_left = ParagraphStyle(
            'BodyStyleLeft', parent=styles['Normal'], fontSize=8, fontName=font_name,
            textColor=colors.HexColor("#1e293b"), leading=11, alignment=0
        )
        header_style = ParagraphStyle(
            'HeaderStyle', parent=styles['Normal'], fontSize=9, fontName=font_name_bold,
            textColor=colors.whitesmoke, alignment=1
        )
        
        def get_align(k):
            k = str(k).lower()
            if "title" in k or "desc" in k or "remark" in k or "floor" in k or "item" in k or "ref" in k or "dwg" in k or "subject" in k:
                return body_style_left
            return body_style_center
            
        import html
        header_row = [Paragraph(fix_arabic("No."), header_style)] + [Paragraph(html.escape(fix_arabic(c["label"])), header_style) for c in cols]
        dt_table_data = [header_row]
        
        USABLE_WIDTH = 1150
        web_widths = dt_data.get("web_widths", {})
        
        # Calculate robust column widths with sensible min-widths (min 45-60pt) and capped wide columns
        sr_w = 28.0
        avail = USABLE_WIDTH - sr_w
        min_widths = []
        weights = []
        max_caps = []
        
        for c in cols:
            k = str(c.get("col_key", "")).lower()
            lbl = str(c.get("label", "")).lower()
            hay = f"{k} {lbl}"
            
            if _is_status_col(k, lbl):
                mw = 55.0; base_w = 90.0; cap = 130.0
            elif "date" in hay or "time" in hay:
                mw = 55.0; base_w = 80.0; cap = 110.0
            elif any(w in hay for w in ["rev", "dur", "_sr", "code", "id", "no.", "no "]) or k == "no":
                mw = 45.0; base_w = 60.0; cap = 95.0
            elif any(w in hay for w in ["desc", "title", "subject", "remark", "detail"]):
                mw = 80.0; base_w = 260.0; cap = 260.0
            else:
                mw = 50.0; base_w = 110.0; cap = 160.0

            if web_widths and c.get("col_key") in web_widths:
                try:
                    user_w = float(web_widths[c["col_key"]])
                    if user_w > 0:
                        base_w = min(max(user_w, mw), cap)
                except (ValueError, TypeError):
                    pass
                    
            min_widths.append(mw)
            weights.append(base_w)
            max_caps.append(cap)

        sum_min = sum(min_widths)
        if sum_min >= avail:
            scale = avail / sum_min
            dt_col_widths = [sr_w] + [round(mw * scale, 1) for mw in min_widths]
        else:
            extra = avail - sum_min
            extra_weights = [max(0.0, w - mw) for w, mw in zip(weights, min_widths)]
            sum_ew = sum(extra_weights) or 1.0
            res = []
            for mw, ew, cap in zip(min_widths, extra_weights, max_caps):
                w = mw + (ew / sum_ew) * extra
                w = min(w, cap)
                res.append(w)
            tot_res = sum(res)
            if tot_res > 0:
                res = [round((w / tot_res) * avail, 1) for w in res]
            dt_col_widths = [sr_w] + res

        def is_arabic_text(text):
            text_str = str(text or "").strip()
            if not text_str: return False
            for c in text_str:
                if c.isalpha():
                    return "\u0600" <= c <= "\u06FF"
            return False

        dt_table_style = [
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor("#1e40af")),
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('BOTTOMPADDING', (0,0), (-1,-1), 5),
            ('TOPPADDING', (0,0), (-1,-1), 5),
            ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor("#d1d5db")),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor("#d1d5db")),
        ]

        for idx, r in enumerate(records, 1):
            row_data = [Paragraph(str(idx), body_style_center)]
            for col_idx, c in enumerate(cols):
                key = c["col_key"]
                val = str(r.get(key, "") or "")
                
                # Check for Arabic to adjust alignment
                is_ar = is_arabic_text(val)
                if is_ar:
                    # Dynamically append right alignment to the cell for this specific row and column
                    # The `idx` starts at 1, which matches the table row index (header is 0)
                    # col_idx + 1 because column 0 is the "Sr." (No.)
                    dt_table_style.append(('ALIGN', (col_idx + 1, idx), (col_idx + 1, idx), 'RIGHT'))
                
                cell_style = get_align(key)
                import re
                val = re.sub(r'\n+', '\n', val).strip()
                
                # Dynamic truncation based on actual column width
                col_w = dt_col_widths[col_idx + 1]
                chars_per_line = max(1, int(col_w / 4.5))
                max_chars = chars_per_line * 15 # Max 15 lines height per cell
                
                if len(val) > max_chars:
                    val = val[:max_chars-3] + "..."
                    
                if "http" in val.lower() and "://" in val.lower():
                    safe_text = f'<link href="{html.escape(val)}" color="blue">View File</link>'
                else:
                    safe_text = html.escape(fix_arabic(val))
                    safe_text = safe_text.replace('\n', '<br/>')
                    if _is_status_col(key, c.get("label", "")) and ", " in safe_text:
                        safe_text = safe_text.replace(", ", "<br/>")
                    
                row_data.append(Paragraph(safe_text, cell_style))
            dt_table_data.append(row_data)
        
        dt_table = Table(dt_table_data, colWidths=dt_col_widths, repeatRows=1)
        
        # Collect all status columns for styling (including Part B Status, Part D Status, etc.)
        status_table_indices = []
        for col_i, c in enumerate(cols):
            if _is_status_col(c.get("col_key"), c.get("label")):
                status_table_indices.append((col_i + 1, c["col_key"]))

        for i in range(1, len(dt_table_data)):
            if i % 2 == 0:
                dt_table_style.append(('BACKGROUND', (0,i), (-1,i), colors.HexColor("#f8fafc")))
            
            rec = records[i-1]
            for tbl_col_idx, col_k in status_table_indices:
                raw_stat = str(rec.get(col_k, "") or "").lower().strip()
                if not raw_stat:
                    continue
                if any(x in raw_stat for x in ["approved", "accepted", "closed", "replied", "code a", "1- af"]):
                    if "noted" not in raw_stat and "resubmit" not in raw_stat:
                        dt_table_style.append(('BACKGROUND', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#dcfce7")))
                        dt_table_style.append(('TEXTCOLOR', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#166534")))
                    else:
                        dt_table_style.append(('BACKGROUND', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#fef9c3")))
                        dt_table_style.append(('TEXTCOLOR', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#854d0e")))
                elif any(x in raw_stat for x in ["revise", "rejected", "cancelled", "cancel", "code c", "action required"]):
                    dt_table_style.append(('BACKGROUND', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#fee2e2")))
                    dt_table_style.append(('TEXTCOLOR', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#991b1b")))
                elif any(x in raw_stat for x in ["info"]):
                    dt_table_style.append(('BACKGROUND', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#e0f2fe")))
                    dt_table_style.append(('TEXTCOLOR', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#0369a1")))
                elif any(x in raw_stat for x in ["noted", "review", "open", "pending", "waiting"]):
                    dt_table_style.append(('BACKGROUND', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#fef9c3")))
                    dt_table_style.append(('TEXTCOLOR', (tbl_col_idx, i), (tbl_col_idx, i), colors.HexColor("#854d0e")))
                
        dt_table.setStyle(TableStyle(dt_table_style))
        elements.append(dt_table)
    
    # Build PDF
    doc.build(elements)
    buf.seek(0)
    return buf

@exporting_bp.route("/api/export_pdf/<pid>/<dt_id>")
def api_export_pdf(pid, dt_id):
    try:
        u = current_user()
        if not can_view_project(pid, u):
            return jsonify(error="Forbidden"), 403
        if not can_access_doc_type(pid, dt_id, u):
            return jsonify(error="Document type access denied"), 403
        if u:
            try:
                db.log_action(u.get("username", ""), "EXPORT_PDF", project_id=pid, dt_id=dt_id,
                              detail=f"Exported summary for '{dt_id}' to PDF")
            except Exception:
                pass

        buf = _build_executive_summary_pdf(pid, dt_id, user=u)
        fname = f"{(db.get_project(pid) or {}).get('code','DCR')}_{dt_id}_Executive_Summary.pdf"
        return send_file(buf, as_attachment=True, download_name=fname, mimetype="application/pdf")
    except Exception as e:
        import traceback
        return traceback.format_exc(), 500


@exporting_bp.route("/api/export_pdf_all/<pid>")
def api_export_pdf_all(pid):
    try:
        u = current_user()
        if not can_view_project(pid, u):
            return jsonify(error="Forbidden"), 403
        all_dts = db.get_doc_types(pid)
        if all_dts and not filter_allowed_doc_types(pid, all_dts, u):
            return jsonify(error="Document type access denied"), 403
        if u:
            try:
                db.log_action(u.get("username", ""), "EXPORT_PDF", project_id=pid,
                              detail=f"Exported executive summary of project '{pid}' to PDF")
            except Exception:
                pass

        buf = _build_executive_summary_pdf(pid, "all", user=u)
        fname = f"{(db.get_project(pid) or {}).get('code','DCR')}_Executive_Summary.pdf"
        return send_file(buf, as_attachment=True, download_name=fname, mimetype="application/pdf")
    except Exception as e:
        import traceback
        return traceback.format_exc(), 500


@exporting_bp.route("/api/import/<pid>/<dt_id>", methods=["POST"])
def api_import(pid, dt_id):
    if not can_edit(pid): return jsonify(error="LOGIN_REQUIRED"), 403
    u = current_user()
    if not can_access_doc_type(pid, dt_id, u):
        return jsonify(ok=False, error="Document type access denied"), 403
    data = request.get_json(silent=True) or {}
    b64  = data.get("file_b64","")
    ext  = data.get("ext","csv")
    if "," in b64: b64 = b64.split(",",1)[1]

    try:
        raw_bytes = base64.b64decode(b64)
    except Exception:
        return jsonify(ok=False, error="Invalid base64 encoded file payload"), 400

    is_safe, error_reason = scan_and_validate_file(raw_bytes, ext, allowed_exts=["xlsx", "xls", "csv"], max_size_mb=15)
    if not is_safe:
        u = current_user() or {}
        try:
            db.log_action(u.get("username", ""), "FILE_REJECTED", project_id=pid, dt_id=dt_id, detail=f"Blocked unsafe file: {error_reason}")
        except Exception:
            pass
        return jsonify(ok=False, error=f"File security check failed: {error_reason}"), 400

    cols    = db.get_columns(pid, dt_id)
    col_map = {c["label"]: c["col_key"] for c in cols}
    imported = 0
    created = 0
    updated = 0
    skipped_blank = 0
    skipped_invalid = 0
    warnings = []

    try:
        if ext in ("xlsx","xls"):
            import openpyxl
            import re
            wb  = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
            ws  = wb.active
            
            def _norm_detect(s): return re.sub(r'[^a-z0-9]', '', str(s).lower()) if s else ""
            is_pr_items_raw = False
            
            # Check all sheets for PR Items Raw template
            for sheet in wb.worksheets:
                for row in sheet.iter_rows(min_row=1, max_row=5, values_only=True):
                    norm_row = [_norm_detect(v) for v in row if v]
                    if "rowtype" in norm_row and "description" in norm_row:
                        is_pr_items_raw = True
                        ws = sheet
                        break
                if is_pr_items_raw:
                    break
                    
            if is_pr_items_raw:
                # Force the destination to the PR document type, regardless of what tab the user clicked Import on
                dts = db.get_doc_types(pid)
                for d in dts:
                    if _is_pr_dt(d):
                        dt_id = d["id"]
                        break
                if not can_access_doc_type(pid, dt_id, u):
                    return jsonify(ok=False, error="Document type access denied"), 403
                cols = db.get_columns(pid, dt_id)
                
                # Pre-process any other sheet (like PR Summary) to import parent metadata
                for sheet in wb.worksheets:
                    if sheet != ws:
                        # Try to import parent records. If it doesn't match headers, it safely does nothing.
                        _import_excel_worksheet(pid, dt_id, sheet, cols)
                        
                imported, created, updated, _, skipped_blank, skipped_invalid, warnings = _import_pr_items_worksheet(pid, dt_id, ws)
            else:
                imported, created, updated, _, skipped_blank, skipped_invalid, warnings = _import_excel_worksheet(pid, dt_id, ws, cols)
        else:
            import csv, datetime as _dt
            text   = raw_bytes.decode("utf-8","ignore")
            header = None
            date_cols = {c["col_key"] for c in cols if c.get("col_type") in ("date","auto_date")}
            for row_idx, line in enumerate(csv.reader(io.StringIO(text)), start=1):
                if not header:
                    if any(c in line for c in ["Document No.","Sr.","docNo"]):
                        header = [col_map.get(h.strip(),h.strip()) for h in line]
                    continue
                if not any(line):
                    skipped_blank += 1
                    continue
                row_data = {}
                for i,val in enumerate(line):
                    if i<len(header) and header[i] and header[i] not in ("sr","Sr.","Sr",""):
                        v = val.strip()
                        if header[i] in date_cols and v:
                            v = str(v).replace('-', '/').strip()
                            for fmt in ("%d/%b/%Y", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%d/%m/%y"):
                                try: v = _dt.datetime.strptime(v,fmt).strftime("%Y-%m-%d"); break
                                except: pass
                        row_data[header[i]] = v
                if not _has_meaningful_values(row_data):
                    skipped_blank += 1
                    continue
                try:
                    action = _save_import_row(pid, dt_id, row_data)
                    imported += 1
                    if action == "updated":
                        updated += 1
                    else:
                        created += 1
                except Exception as e:
                    skipped_invalid += 1
                    logger.warning("import_csv_row_skipped pid=%s dt_id=%s row=%s error=%s",
                                   pid, dt_id, row_idx, e)
                    if len(warnings) < 20:
                        warnings.append({"row": row_idx, "error": str(e)})
    except Exception as e:
        logger.error("import_failed pid=%s dt_id=%s ext=%s error=%s", pid, dt_id, ext, e)
        return jsonify(ok=False, error=str(e)), 500

    u = current_user()
    if u:
        try:
            db.log_action(u.get("username", ""), "IMPORT_EXCEL", project_id=pid, dt_id=dt_id,
                          detail=f"Imported {imported} records into {dt_id} (Created: {created}, Updated: {updated})")
        except Exception:
            pass

    return jsonify(
        ok=True,
        imported=imported,
        created=created,
        updated=updated,
        skipped_blank=skipped_blank,
        skipped_invalid=skipped_invalid,
        warnings=warnings,
    )


@exporting_bp.route("/api/import_project/<pid>", methods=["POST"])
def api_import_project(pid):
    if not can_edit(pid): return jsonify(error="LOGIN_REQUIRED"), 403
    data = request.get_json(silent=True) or {}
    b64  = data.get("file_b64","")
    ext  = data.get("ext","xlsx")
    if "," in b64: b64 = b64.split(",",1)[1]
    if ext not in ("xlsx","xls"):
        return jsonify(ok=False, error="Only Excel workbooks are supported"), 400

    try:
        raw_bytes = base64.b64decode(b64)
    except Exception:
        return jsonify(ok=False, error="Invalid base64 encoded file payload"), 400

    is_safe, error_reason = scan_and_validate_file(raw_bytes, ext, allowed_exts=["xlsx", "xls"], max_size_mb=25)
    if not is_safe:
        u = current_user() or {}
        try:
            db.log_action(u.get("username", ""), "FILE_REJECTED", project_id=pid, detail=f"Blocked unsafe workbook: {error_reason}")
        except Exception:
            pass
        return jsonify(ok=False, error=f"File security check failed: {error_reason}"), 400

    try:
        import openpyxl

        u = current_user()
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        dts = db.get_doc_types(pid)
        imported_total = 0
        created_total = 0
        updated_total = 0
        skipped_blank_total = 0
        skipped_invalid_total = 0
        matched_sheets = []
        skipped_sheets = []
        errors = []
        warnings = []

        def _norm_detect(s): return re.sub(r'[^a-z0-9]', '', str(s).lower()) if s else ""
        resolved_sheets = []
        for ws in wb.worksheets:
            is_pr_items_raw = False
            for row in ws.iter_rows(min_row=1, max_row=5, values_only=True):
                norm_row = [_norm_detect(v) for v in row if v]
                if "rowtype" in norm_row and "description" in norm_row:
                    is_pr_items_raw = True
                    break
            dt = next((d for d in dts if _is_pr_dt(d)), None) if is_pr_items_raw else _match_sheet_to_dt(ws.title, dts)
            if dt and not can_access_doc_type(pid, dt["id"], u):
                return jsonify(
                    ok=False,
                    error="Document type access denied",
                    sheet=ws.title,
                    dt_id=dt["id"],
                ), 403
            resolved_sheets.append((ws, is_pr_items_raw, dt))

        for ws, is_pr_items_raw, dt in resolved_sheets:
            try:
                if is_pr_items_raw:
                    if not dt:
                        skipped_sheets.append({"sheet": ws.title, "reason": "No PR document type configured"})
                        continue
                    imported, created, updated, _, skipped_blank, skipped_invalid, sheet_warnings = _import_pr_items_worksheet(pid, dt["id"], ws)
                    has_header = True
                else:
                    if not dt:
                        logger.warning("import_project_sheet_skipped pid=%s sheet=%s reason=no_matching_document_type",
                                       pid, ws.title)
                        skipped_sheets.append({"sheet": ws.title, "reason": "No matching document type"})
                        continue
                    cols = db.get_columns(pid, dt["id"])
                    imported, created, updated, has_header, skipped_blank, skipped_invalid, sheet_warnings = _import_excel_worksheet(pid, dt["id"], ws, cols)
                    if not has_header:
                        logger.warning("import_project_sheet_skipped pid=%s dt_id=%s sheet=%s reason=no_valid_header",
                                       pid, dt["id"], ws.title)
                        skipped_sheets.append({"sheet": ws.title, "reason": "No valid header row"})
                        continue
                imported_total += imported
                created_total += created
                updated_total += updated
                skipped_blank_total += skipped_blank
                skipped_invalid_total += skipped_invalid
                matched_sheets.append({
                    "sheet": ws.title,
                    "dt_id": dt["id"],
                    "dt_name": dt["name"],
                    "imported": imported,
                    "created": created,
                    "updated": updated,
                    "skipped_blank": skipped_blank,
                    "skipped_invalid": skipped_invalid,
                })
                if sheet_warnings and len(warnings) < 20:
                    for w in sheet_warnings:
                        warnings.append({"sheet": ws.title, **w})
                        if len(warnings) >= 20:
                            break
            except Exception as e:
                logger.error("import_project_sheet_failed pid=%s dt_id=%s sheet=%s error=%s",
                             pid, dt.get("id",""), ws.title, e)
                errors.append({"sheet": ws.title, "error": str(e)})

        u = current_user()
        if u:
            try:
                db.log_action(u.get("username", ""), "IMPORT_PROJECT", project_id=pid,
                              detail=f"Bulk imported project: {imported_total} records across {len(matched_sheets)} sheets")
            except Exception:
                pass

        return jsonify(
            ok=True,
            project_id=pid,
            imported_total=imported_total,
            created_total=created_total,
            updated_total=updated_total,
            skipped_blank_total=skipped_blank_total,
            skipped_invalid_total=skipped_invalid_total,
            matched_sheets=matched_sheets,
            skipped_sheets=skipped_sheets,
            errors=errors,
            warnings=warnings,
        )
    except Exception as e:
        logger.error("import_project_failed pid=%s ext=%s error=%s", pid, ext, e)
        return jsonify(ok=False, error=str(e)), 500


@exporting_bp.route("/api/export_count/<pid>")
def api_export_count(pid):
    try:
        from flask import request
        u = current_user()
        if not can_view_project(pid, u):
            return jsonify(ok=False, count=0, error="Forbidden"), 403
        scope = request.args.get("scope", "all")
        days = request.args.get("days", "all")
        status_filter = request.args.get("status", "all")

        dts = db.get_doc_types(pid)
        if scope and scope not in ("all", "current"):
            if not can_access_doc_type(pid, scope, u):
                return jsonify(ok=False, count=0, error="Document type access denied"), 403
            dts = [d for d in dts if d["id"] == scope]
        elif scope == "current":
            cur_tab = request.args.get("tab")
            if cur_tab:
                if not can_access_doc_type(pid, cur_tab, u):
                    return jsonify(ok=False, count=0, error="Document type access denied"), 403
                dts = [d for d in dts if d["id"] == cur_tab]
        dts = filter_allowed_doc_types(pid, dts, u)

        total = 0
        for dt in dts:
            cols = [c for c in db.get_columns(pid, dt["id"]) if c.get("visible", True)]
            records = db.get_records(pid, dt["id"])
            filtered = _filter_records(records, pid, dt["id"], cols, days, status_filter)
            total += len(filtered)
        return jsonify(ok=True, count=total)
    except Exception as e:
        return jsonify(ok=False, count=0, error=str(e)), 500


_EXCEL_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _sanitize_excel_cell(val):
    """Neutralize Excel formula injection on string cells starting with dangerous characters."""
    if not isinstance(val, str):
        return val
    stripped = val.lstrip(" \n\v\f")
    if stripped.startswith(_EXCEL_FORMULA_PREFIXES):
        return f"'{val}"
    return val


@exporting_bp.route("/api/export_period_activity", methods=["GET"])
def api_export_period_activity():
    """Export cross-register period activity to an Excel (.xlsx) workbook under strict RBAC."""
    u = current_user()
    from blueprints.summary import resolve_period_activity_request
    params, err, status = resolve_period_activity_request(u, request.args)
    if err:
        return jsonify(error=err), status

    data = db.get_project_period_activity(
        params["target_pids"],
        params["doc_type_ids_by_project"],
        params["date_from"],
        params["date_to"],
        activity_scope=params["activity_scope"],
        max_items=None,
        dt_id=params["dt_id"] or None,
        q=params["q"] or None,
    )

    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    is_all = params["is_all_projects"]
    proj_label = "All Authorized Projects"
    fname_scope = params["workspace_id"] or "AllProjects"
    if not is_all and params["target_pids"]:
        proj_obj = db.get_project(params["target_pids"][0]) or {}
        p_code = proj_obj.get("code") or params["target_pids"][0]
        p_name = proj_obj.get("name") or p_code
        proj_label = f"{p_code} - {p_name}" if p_name != p_code else str(p_code)
        fname_scope = re.sub(r"[^A-Za-z0-9_-]+", "_", str(p_code))[:32] or "Project"

    if u:
        try:
            db.log_action(
                u.get("username", ""),
                "EXPORT_EXCEL",
                project_id=None if is_all else params["project_id"],
                detail=(
                    f"Exported Period Activity ({params['date_from']} to {params['date_to']}, "
                    f"scope={params['activity_scope']}, project={params['project_id']}, "
                    f"dt_id={params['dt_id'] or 'all'}, q={params['q'] or ''})"
                ),
            )
        except Exception:
            pass

    wb = openpyxl.Workbook()
    PRIMARY = "1F4E78"
    ACCENT = "2563A8"
    WHITE = "FFFFFF"
    ALT = "F8FAFC"
    MUTED = "374151"
    thin_side = Side(style="thin", color="CBD5E1")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def fill(hex_color):
        return PatternFill("solid", fgColor=hex_color)

    # Sheet 1: Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.views.sheetView[0].showGridLines = True

    ws_sum.merge_cells("A1:F1")
    t_cell = ws_sum["A1"]
    t_cell.value = "Period Activity Report"
    t_cell.font = Font(name="Arial", size=14, bold=True, color=WHITE)
    t_cell.fill = fill(PRIMARY)
    t_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws_sum.row_dimensions[1].height = 28

    meta_rows = [
        ("Project / Scope", proj_label),
        ("Period", f"{params['date_from']} to {params['date_to']}"),
        ("Activity Scope", params["activity_scope"].capitalize()),
        ("Generated At", datetime.datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    for idx, (lbl, val) in enumerate(meta_rows, start=2):
        c1 = ws_sum.cell(row=idx, column=1, value=lbl)
        c1.font = Font(name="Arial", size=10, bold=True, color=MUTED)
        c1.fill = fill("EEF2F7")
        c1.border = thin_border
        ws_sum.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=6)
        c2 = ws_sum.cell(row=idx, column=2, value=_sanitize_excel_cell(val))
        c2.font = Font(name="Arial", size=10, color="0F172A")
        for col_i in range(2, 7):
            ws_sum.cell(row=idx, column=col_i).border = thin_border

    summary_obj = data.get("summary") or {}
    kpi_header_row = 7
    kpi_headers = ["Total Unique Records", "Submitted / Issued", "Replied / Received", "Both (Submitted & Replied)"]
    for ci, h in enumerate(kpi_headers, start=1):
        c = ws_sum.cell(row=kpi_header_row, column=ci, value=h)
        c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        c.fill = fill(ACCENT)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    kpi_vals = [
        int(summary_obj.get("total_unique", 0)),
        int(summary_obj.get("submitted_count", 0)),
        int(summary_obj.get("replied_count", 0)),
        int(summary_obj.get("both_count", 0)),
    ]
    for ci, v in enumerate(kpi_vals, start=1):
        c = ws_sum.cell(row=kpi_header_row + 1, column=ci, value=v)
        c.font = Font(name="Arial", size=12, bold=True, color=PRIMARY)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    reg_header_row = 10
    reg_headers = ["Register Code", "Register Name", "Submitted", "Replied", "Both", "Total Unique"]
    for ci, h in enumerate(reg_headers, start=1):
        c = ws_sum.cell(row=reg_header_row, column=ci, value=h)
        c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        c.fill = fill(PRIMARY)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    by_reg = data.get("by_register") or []
    for r_idx, reg in enumerate(by_reg, start=reg_header_row + 1):
        vals = [
            reg.get("dt_code", ""),
            reg.get("dt_name", ""),
            int(reg.get("submitted_count", 0)),
            int(reg.get("replied_count", 0)),
            int(reg.get("both_count", 0)),
            int(reg.get("total_unique", 0)),
        ]
        bg = ALT if (r_idx % 2 == 1) else WHITE
        for ci, val in enumerate(vals, start=1):
            c = ws_sum.cell(row=r_idx, column=ci, value=_sanitize_excel_cell(val))
            c.font = Font(name="Arial", size=10, bold=(ci in (1, 6)), color="0F172A")
            c.fill = fill(bg)
            c.border = thin_border
            c.alignment = Alignment(horizontal="left" if ci == 2 else "center", vertical="center")

    for ci, width in enumerate((22, 32, 16, 16, 16, 16), start=1):
        ws_sum.column_dimensions[get_column_letter(ci)].width = width

    # Sheet 2: Activity Details
    ws_det = wb.create_sheet(title="Activity Details")
    ws_det.freeze_panes = "A2"

    det_headers = ["#"]
    if is_all:
        det_headers.append("Project")
    det_headers.extend([
        "Register",
        "Doc No.",
        "Subject / Description",
        "Period Event",
        "Submitted Date",
        "Reply Date",
        "Current Status",
    ])

    for ci, h in enumerate(det_headers, start=1):
        c = ws_det.cell(row=1, column=ci, value=h)
        c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        c.fill = fill(PRIMARY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border
    ws_det.row_dimensions[1].height = 24

    ev_labels = {
        "submitted": ("Submitted", "DBEAFE", "1E40AF"),
        "replied": ("Replied", "DCFCE7", "166534"),
        "both": ("Submitted & Replied", "EDE9FE", "5B21B6"),
    }

    items = data.get("items") or []
    col_max_lens = [len(h) + 2 for h in det_headers]
    for idx, it in enumerate(items, start=1):
        row_num = idx + 1
        ev_key = str(it.get("event_type") or "").lower()
        ev_lbl, ev_bg, ev_fg = ev_labels.get(ev_key, (ev_key.capitalize(), WHITE, "0F172A"))
        row_vals = [idx]
        if is_all:
            p_disp = f"{it.get('project_code', '')} - {it.get('project_name', '')}".strip(" -")
            row_vals.append(p_disp)
        row_vals.extend([
            it.get("dt_code") or it.get("dt_id") or "",
            it.get("doc_no") or "",
            it.get("title") or "",
            ev_lbl,
            it.get("submitted_date") or "",
            it.get("replied_date") or "",
            it.get("status") or "",
        ])

        ev_col_idx = det_headers.index("Period Event") + 1
        subj_col_idx = det_headers.index("Subject / Description") + 1
        bg = ALT if (row_num % 2 == 1) else WHITE
        for ci, val in enumerate(row_vals, start=1):
            c = ws_det.cell(row=row_num, column=ci, value=_sanitize_excel_cell(val))
            c.border = thin_border
            if ci == ev_col_idx:
                c.fill = fill(ev_bg)
                c.font = Font(name="Arial", size=9, bold=True, color=ev_fg)
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.fill = fill(bg)
                c.font = Font(name="Arial", size=10, color="0F172A")
                c.alignment = Alignment(
                    horizontal="left" if ci == subj_col_idx or (is_all and ci == 2) else "center",
                    vertical="center",
                    wrap_text=(ci == subj_col_idx),
                )
            col_max_lens[ci - 1] = max(col_max_lens[ci - 1], min(len(str(val or "")) + 3, 52))

    for ci, w in enumerate(col_max_lens, start=1):
        ws_det.column_dimensions[get_column_letter(ci)].width = max(10, w)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"Period_Activity_{fname_scope}_{params['date_from']}_to_{params['date_to']}.xlsx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=fname,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )




"""Regression tests for Task UI-DS-TABLE-AND-DRIVE-BUTTONS-01:
1. Consistent multi-row Item Ref. / DWG No. table in Add & Edit modals (DS, SD, ABD, sub-tabs, legacy strings, JSON arrays, empty values, read-only permissions, save/re-open roundtrip).
2. Separate standalone Download button outside Subm / Reply View pills inside the Drive Link column (no extra column, EN/AR tooltips, LTR/RTL, Light/Dark, viewer download permissions).
"""

import json
import os
import re
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("DATABASE_URL", "")
os.environ.setdefault("SECRET_KEY", "synthetic-test-secret-key-123456789012345678901234")
os.environ.setdefault("MAGIC_SECRET", "synthetic-test-magic-secret-only")
os.environ.setdefault("GEMINI_API_KEY", "synthetic-test-gemini-key-only")

import html_render
import i18n
from app import app
from blueprints.records import _normalize_item_ref_payload


def _render_test_register(lang="en", editable=True, can_dl=True):
    user = {
        "username": "dc_tester",
        "role": "editor" if editable else "viewer",
        "can_download": can_dl,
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
        {"id": "SD", "project_id": "PEM-058", "code": "SD", "name": "Shop Drawing Submittal", "sort_order": 1, "has_reply_cycle": True},
        {"id": "ABD", "project_id": "PEM-058", "code": "ABD", "name": "As Built Drawing", "sort_order": 2, "has_reply_cycle": True},
        {"id": "IR", "project_id": "PEM-058", "code": "IR", "name": "Inspection Request", "sort_order": 3, "has_reply_cycle": True},
        {"id": "PR", "project_id": "PEM-058", "code": "PR", "name": "Requisition", "sort_order": 4, "has_reply_cycle": False},
        {"id": "NOC", "project_id": "PEM-058", "code": "NOC", "name": "Notice of Change", "sort_order": 5, "has_reply_cycle": True},
    ]
    with patch("html_render.can_edit", return_value=editable), \
         patch("html_render.is_project_admin", return_value=editable), \
         patch("html_render.get_allowed_doc_type_filter", return_value=None), \
         patch("html_render.db.can_user_download", return_value=can_dl), \
         patch("html_render.db.get_doc_types", return_value=dts), \
         patch("html_render.db.get_logo", return_value=None), \
         patch("html_render.db.get_workspaces", return_value=[{"id": "ENG", "name": "Engineering"}]), \
         patch("html_render.db.get_user_workspaces", return_value=[{"id": "ENG", "name": "Engineering", "role": user["role"]}]), \
         app.test_request_context(f"/app?p=PEM-058&lang={lang}"):
        return html_render.render_register(user, proj, active_ws_id="ENG", lang=lang)


class TestDsItemTableAndDriveButtons(unittest.TestCase):

    def test_01_i18n_keys_and_css_layout_parity(self):
        for key in (
            "form.sd_item_ref_hdr",
            "form.sd_status_hdr",
            "form.sd_add_item",
            "form.sd_remove_item",
            "form.sd_item_ref_ph",
            "drive.chip_view_title",
            "drive.chip_dl_title",
            "drive.chip_dl_zip_title",
        ):
            self.assertIn(key, i18n.TRANSLATIONS["en"])
            self.assertIn(key, i18n.TRANSLATIONS["ar"])
            self.assertTrue(i18n.TRANSLATIONS["en"][key].strip())
            self.assertTrue(i18n.TRANSLATIONS["ar"][key].strip())

        self.assertEqual(i18n.t("drive.chip_dl_title", "en", name="Contractor Submission"), "Download Contractor Submission")
        self.assertEqual(i18n.t("drive.chip_dl_title", "ar", name="تقديم المقاول"), "تحميل تقديم المقاول")

        html_en = _render_test_register(lang="en")
        html_ar = _render_test_register(lang="ar")
        html_viewer = _render_test_register(lang="en", editable=False, can_dl=False)
        self.assertIn("CAN_EDIT=false, CAN_DOWNLOAD=false;", html_viewer)
        self.assertIn('<html lang="en" dir="ltr">', html_en)
        self.assertIn('<html lang="ar" dir="rtl">', html_ar)

        for html in (html_en, html_ar):
            # Part A CSS: wider Item Ref column, fixed table layout, RTL & Dark Mode rules
            self.assertIn(".sd-table{width:100%;table-layout:fixed", html)
            self.assertIn(".sd-table col.sd-col-ref{width:auto}", html)
            self.assertIn(".sd-table col.sd-col-status{width:210px}", html)
            self.assertIn('html[dir="rtl"] .sd-table thead th{text-align:right}', html)
            self.assertIn("body.dark .sd-items-editor{", html)
            # Part B CSS: 7px (6px-8px) gap between View pill and standalone Download button + Dark Mode
            self.assertIn(".drv-slot-row{display:inline-flex;align-items:center;justify-content:space-between;gap:7px}", html)
            self.assertIn(".drv-view-pill{", html)
            self.assertIn(".drv-dl-btn{", html)
            self.assertIn("body.dark .drv-dl-btn{", html)

    def test_02_all_inline_scripts_pass_node_syntax_check(self):
        for lang in ("en", "ar"):
            html = _render_test_register(lang=lang)
            scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html, re.IGNORECASE)
            self.assertGreaterEqual(len(scripts), 2)
            for idx, script_body in enumerate(scripts):
                if not script_body.strip():
                    continue
                with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as sf:
                    sf.write(script_body)
                    js_path = sf.name
                try:
                    proc = subprocess.run(["node", "--check", js_path], capture_output=True, text=True, timeout=15)
                    self.assertEqual(
                        proc.returncode, 0,
                        f"JS syntax check failed for lang={lang} script #{idx}:\n{proc.stderr}",
                    )
                finally:
                    Path(js_path).unlink(missing_ok=True)

    def test_03_backend_save_roundtrip_preserves_ds_items_and_statuses(self):
        payload = {
            "docNo": "DS-CY002-001 REV00",
            "itemRef": json.dumps([
                {"item_ref": "CFC-GCL-CY002-FF-WSD-200204", "item_status": "A - Approved"},
                {"item_ref": "CFC-GCL-CY002-FF-WSD-200205", "item_status": "C - Revise & Resubmit"},
            ]),
        }
        _normalize_item_ref_payload(payload)
        self.assertEqual(payload["itemRef"], [
            {"item_ref": "CFC-GCL-CY002-FF-WSD-200204", "item_status": "A - Approved"},
            {"item_ref": "CFC-GCL-CY002-FF-WSD-200205", "item_status": "C - Revise & Resubmit"},
        ])

        empty_payload = {"docNo": "DS-CY002-002 REV00", "itemRef": []}
        _normalize_item_ref_payload(empty_payload)
        self.assertEqual(empty_payload["itemRef"], "")

    def test_04_frontend_ds_item_table_and_drive_buttons_behavior(self):
        html_en = _render_test_register(lang="en", editable=True, can_dl=True)
        scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html_en, re.IGNORECASE)
        main_scripts = [s for s in scripts if "function buildForm(" in s and "function renderRows(" in s]
        self.assertEqual(len(main_scripts), 1)
        main_js = main_scripts[0]

        node_test = r"""
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const mainJs = fs.readFileSync(process.argv[2], 'utf8');

const byId = {};
function mkEl(tag) {
  const listeners = {};
  const attrs = {};
  const children = [];
  const classSet = new Set();
  const el = {
    tagName: String(tag || 'DIV').toUpperCase(),
    id: '',
    type: '',
    value: '',
    href: '',
    title: '',
    placeholder: '',
    disabled: false,
    readOnly: false,
    textContent: '',
    style: { cssText: '', display: '', setProperty: function(k, v) { this[k] = v; } },
    dataset: {},
    children,
    parentElement: null,
    classList: {
      add: (...cs) => cs.forEach(c => c && classSet.add(c)),
      remove: (...cs) => cs.forEach(c => classSet.delete(c)),
      toggle: (c, force) => {
        if (force === undefined) { classSet.has(c) ? classSet.delete(c) : classSet.add(c); }
        else if (force) classSet.add(c);
        else classSet.delete(c);
      },
      contains: (c) => classSet.has(c),
    },
    set className(v) {
      classSet.clear();
      String(v || '').split(/\s+/).filter(Boolean).forEach(c => classSet.add(c));
    },
    get className() { return [...classSet].join(' '); },
    setAttribute: (k, v) => { attrs[k] = String(v); },
    getAttribute: (k) => Object.prototype.hasOwnProperty.call(attrs, k) ? attrs[k] : null,
    appendChild: (c) => {
      children.push(c);
      c.parentElement = el;
      if (c.id) byId[c.id] = c;
      walkEls(c).forEach(desc => { if (desc.id) byId[desc.id] = desc; });
      return c;
    },
    insertBefore: (c, ref) => {
      const idx = ref ? children.indexOf(ref) : -1;
      if (idx >= 0) children.splice(idx, 0, c);
      else children.push(c);
      c.parentElement = el;
      if (c.id) byId[c.id] = c;
      return c;
    },
    remove: () => {
      if (el.parentElement && Array.isArray(el.parentElement.children)) {
        const i = el.parentElement.children.indexOf(el);
        if (i >= 0) el.parentElement.children.splice(i, 1);
      }
      if (el.id && byId[el.id] === el) delete byId[el.id];
    },
    addEventListener: (ev, fn) => { (listeners[ev] = listeners[ev] || []).push(fn); },
    dispatchEvent: (ev) => { (listeners[ev.type] || []).forEach(fn => fn(ev)); },
    _trigger: (type, evObj = {}) => {
      const ev = Object.assign({
        type,
        preventDefault: () => { ev.defaultPrevented = true; },
        stopPropagation: () => { ev.propagationStopped = true; },
      }, evObj);
      if (typeof el['on' + type] === 'function') el['on' + type](ev);
      (listeners[type] || []).forEach(fn => fn(ev));
      return ev;
    },
    closest: (sel) => {
      const wantTag = String(sel || '').toUpperCase();
      let cur = el;
      while (cur) {
        if (cur.tagName === wantTag) return cur;
        cur = cur.parentElement;
      }
      return null;
    },
    querySelectorAll: (sel) => {
      const all = walkEls(el);
      if (sel === 'tr') return all.filter(n => n.tagName === 'TR');
      if (sel === '.form-section') return all.filter(n => n.classList.contains('form-section'));
      if (sel === '.form-section-grid > .fg') return el.children.flatMap(c => c.classList.contains('form-section-grid') ? c.children.filter(x => x.classList.contains('fg')) : []);
      if (sel.includes('input')) return all.filter(n => ['INPUT', 'SELECT', 'TEXTAREA'].includes(n.tagName));
      if (sel.includes('button')) return all.filter(n => n.tagName === 'BUTTON' || n.classList.contains('btn-sm'));
      return [];
    },
    querySelector: (sel) => {
      const all = walkEls(el);
      if (sel === '.sd-ref') return all.find(n => n.classList.contains('sd-ref')) || null;
      if (sel === '.sd-status') return all.find(n => n.classList.contains('sd-status')) || null;
      return String(sel || '').startsWith('#') ? null : mkEl('span');
    },
  };
  Object.defineProperty(el, 'innerHTML', {
    get() { return this._inner || ''; },
    set(v) {
      this._inner = String(v || '');
      if (!v) children.length = 0;
    },
  });
  return el;
}

function walkEls(root, out = []) {
  if (!root || !root.children) return out;
  for (const ch of root.children) {
    out.push(ch);
    walkEls(ch, out);
  }
  return out;
}

['tabsbar', 'ptw-subtabs', 'toolbar', 'btn-add-subtab', 'thead', 'tbody', 'srchbox',
 'rec-form', 'rec-title', 'rec-modal', 'rec-save-btn', 'rec-cancel-btn',
 's-clock', 's-total', 's-show', 's-ov', 'empty'].forEach(id => {
  const e = mkEl('div'); e.id = id; byId[id] = e;
});

let currentLang = 'en';
const i18nEn = {
  'form.sd_item_ref_hdr': 'Item Ref. / DWG No.',
  'form.sd_status_hdr': 'Status',
  'form.sd_add_item': '+ Add Item',
  'form.sd_remove_item': 'Remove item',
  'form.sd_item_ref_ph': 'CFC-GCL-... / DWG-0001',
  'form.slot_subm_title': 'Contractor Submission',
  'form.slot_reply_title': 'Consultant Reply',
  'form.slot_doc_title': 'Document',
  'drive.badge_file': 'File',
  'drive.chip_view_title': 'View {name}',
  'drive.chip_dl_title': 'Download {name}',
  'drive.chip_dl_zip_title': 'Download folder (ZIP) - {name}',
  'reg.no_file_attached': 'No File Attached',
  'noc.chip_part_a': 'Part A ({rev})',
  'noc.chip_part_b': 'Part B ({rev})',
};
const i18nAr = {
  'form.sd_item_ref_hdr': 'مرجع البند / رقم اللوحة',
  'form.sd_status_hdr': 'الحالة',
  'form.sd_add_item': '+ إضافة بند',
  'form.sd_remove_item': 'حذف البند',
  'form.sd_item_ref_ph': 'CFC-GCL-... / DWG-0001',
  'form.slot_subm_title': 'تقديم المقاول',
  'form.slot_reply_title': 'رد الاستشاري',
  'form.slot_doc_title': 'المستند',
  'drive.badge_file': 'ملف',
  'drive.chip_view_title': 'معاينة {name}',
  'drive.chip_dl_title': 'تحميل {name}',
  'drive.chip_dl_zip_title': 'تحميل المجلد (ZIP) - {name}',
  'reg.no_file_attached': 'لا يوجد ملف مرفق',
  'noc.chip_part_a': 'الجزء A ({rev})',
  'noc.chip_part_b': 'الجزء B ({rev})',
};

const dsCols = [
  { col_key: 'docNo', label: 'Document No.', col_type: 'docno', visible: true },
  { col_key: 'legacySubtype', label: 'Subtype', col_type: 'dropdown', list_name: 'ds_subtype', visible: true },
  { col_key: 'title', label: 'Title', col_type: 'text', visible: true },
  { col_key: 'itemRef', label: 'Item Ref./DWG No.', col_type: 'text', visible: true },
  { col_key: 'status', label: 'Status', col_type: 'dropdown', list_name: 'status', visible: true },
  { col_key: 'fileLocation', label: 'Drive Link', col_type: 'url', visible: true },
];
const irCols = [
  { col_key: 'docNo', label: 'Document No.', col_type: 'docno', visible: true },
  { col_key: 'itemRef', label: 'Item Ref./DWG No.', col_type: 'text', visible: true },
];

const savedPostPayloads = [];
const viewerCalls = [];

const documentStub = {
  documentElement: { dir: 'ltr', lang: 'en' },
  body: mkEl('body'),
  getElementById: (id) => {
    if (byId[id]) return byId[id];
    const found = walkEls(byId['rec-form']).find(e => e.id === id);
    if (found) return found;
    const autoEl = mkEl('div');
    autoEl.id = id;
    byId[id] = autoEl;
    return autoEl;
  },
  createElement: (tag) => mkEl(tag),
  querySelector: () => null,
  querySelectorAll: () => [],
  addEventListener: () => {},
};

const ctx = {
  console, Math, Date, RegExp, Map, Set, Array, Object, String, Number, Boolean, JSON, Promise, Error,
  encodeURIComponent, decodeURIComponent, parseInt, parseFloat, isNaN,
  setTimeout: (fn) => { fn(); return 0; },
  clearTimeout: () => {},
  setInterval: () => 0,
  requestAnimationFrame: () => 0,
  URLSearchParams: function() { return { get: () => null }; },
  location: { search: '' },
  document: documentStub,
  CustomEvent: function(type, init) { this.type = type; this.detail = init && init.detail; },
  Event: function(type) { this.type = type; },
  CSS: { escape: s => s },
  window: {
    t: (k, vars) => {
      const dict = currentLang === 'ar' ? i18nAr : i18nEn;
      let s = dict[k] || k;
      if (vars && typeof vars === 'object') {
        for (const [vk, vv] of Object.entries(vars)) s = s.replace('{' + vk + '}', String(vv));
      }
      return s;
    },
    tCol: (_k, l) => l,
    tDt: (_c, n) => n,
    tStatus: (s) => s,
    matchMedia: () => ({ matches: false }),
    addEventListener: () => {},
  },
  escHtml: (s) => String(s ?? ''),
  confirm: () => true,
  apiFetch: async (url, opts) => {
    const u = String(url);
    if (u.startsWith('/api/doc_types/')) return (typeof api !== 'undefined' && Array.isArray(api.state.dtList)) ? api.state.dtList : [];
    if (u.startsWith('/api/lists/')) return (typeof api !== 'undefined' && api.state.lists) ? api.state.lists : {};
    if (u.startsWith('/api/columns/')) {
      const dt = u.split('/').pop();
      return dt === 'IR' ? irCols : dsCols;
    }
    if (u.startsWith('/api/next_doc_no/')) return { next: 'DS-010 REV00' };
    if (u.startsWith('/api/records/') && opts && opts.method === 'POST') {
      const parsed = JSON.parse(opts.body || '{}');
      savedPostPayloads.push(parsed);
      return { ok: true, id: parsed._id || 'REC-NEW-1' };
    }
    if (u.startsWith('/api/records/')) return { records: [], columns: dsCols, count: 0 };
    if (u.startsWith('/api/counts/')) return {};
    return {};
  },
  fetch: async () => ({ ok: true, json: async () => ({}) }),
};
ctx.window.document = documentStub;
ctx.globalThis = ctx;

var api = vm.runInNewContext(
  'function bindDirectionalInput(){} function bindSmartTextarea(){} function openM(){} function closeM(){} function toast(){} function initRz(){}\n' +
  mainJs +
  '\nlet _overrideCanDl = null;\n' +
  'openDocViewer = function(rid, slot, opts){ viewerCalls.push({ rid, slot, opts }); };\n' +
  'const _origCanDl = canDownloadUI; canDownloadUI = function(){ return _overrideCanDl === null ? _origCanDl() : _overrideCanDl; };\n' +
  ';({ state, dtHasItemRefTable, tabHasItemRefTable, normalizeItemRefRowsForEditor, buildForm, addSdItemRow, removeSdItemRow, syncSdItems, saveRecord, renderRows, setCanDl: (v)=>{ _overrideCanDl = v; } });',
  Object.assign(ctx, { viewerCalls })
);

(async () => {
  api.state.dtList = [
    { id: 'DS', code: 'DS', name: 'Document Submittal', has_reply_cycle: true },
    { id: 'SD', code: 'SD', name: 'Shop Drawing Submittal', has_reply_cycle: true },
    { id: 'ABD', code: 'ABD', name: 'As Built Drawing', has_reply_cycle: true },
    { id: 'IR', code: 'IR', name: 'Inspection Request', has_reply_cycle: true },
    { id: 'PR', code: 'PR', name: 'Requisition', has_reply_cycle: false },
    { id: 'CUS_DWG', code: 'CUS_DWG', name: 'Custom Drawing Submittal', has_item_table: true },
    { id: 'CUS_PLAIN', code: 'CUS_PLAIN', name: 'Custom Plain Log', has_item_table: false },
  ];
  api.state.lists = {
    status: ['A - Approved', 'B - Approved As Noted', 'C - Revise & Resubmit', 'D - Rejected', 'Under Review'],
    ds_subtype: ['Design Drawings', 'Calculations'],
  };
  api.state.cols = dsCols;
  api.state.allTabCols = dsCols;

  // ── 1. Document Type Configuration Parity ──
  assert.strictEqual(api.tabHasItemRefTable('DS'), true);
  assert.strictEqual(api.tabHasItemRefTable('SD'), true);
  assert.strictEqual(api.tabHasItemRefTable('ABD'), true);
  assert.strictEqual(api.tabHasItemRefTable('CUS_DWG'), true);
  assert.strictEqual(api.tabHasItemRefTable('IR'), false);
  assert.strictEqual(api.tabHasItemRefTable('PR'), false);
  assert.strictEqual(api.tabHasItemRefTable('CUS_PLAIN'), false);

  const toPlain = (x) => JSON.parse(JSON.stringify(x));

  // ── 2. Legacy Plain-String & Structured Parsing Without Data Loss ──
  assert.deepStrictEqual(toPlain(api.normalizeItemRefRowsForEditor(null)), []);
  assert.deepStrictEqual(toPlain(api.normalizeItemRefRowsForEditor('   ')), []);
  assert.deepStrictEqual(
    toPlain(api.normalizeItemRefRowsForEditor('CFC-GCL-CY002-FF-WSD-200204')),
    [{ item_ref: 'CFC-GCL-CY002-FF-WSD-200204', item_status: '' }],
    'Undelimited drawing number must stay intact in Row 1 with empty Status'
  );
  assert.deepStrictEqual(
    toPlain(api.normalizeItemRefRowsForEditor('Pump Room Layout (Zone A)')),
    [{ item_ref: 'Pump Room Layout (Zone A)', item_status: '' }],
    'Parenthesized non-status text must never be stripped'
  );
  assert.deepStrictEqual(
    toPlain(api.normalizeItemRefRowsForEditor('CFC-GCL-CY002-FF-WSD-200204 (A - Approved)\nCFC-GCL-CY002-FF-WSD-200205 (C - Revise & Resubmit)')),
    [
      { item_ref: 'CFC-GCL-CY002-FF-WSD-200204', item_status: 'A - Approved' },
      { item_ref: 'CFC-GCL-CY002-FF-WSD-200205', item_status: 'C - Revise & Resubmit' },
    ],
    'Newline-delimited items with known statuses must parse cleanly'
  );
  assert.deepStrictEqual(
    toPlain(api.normalizeItemRefRowsForEditor('DWG-101; DWG-102; DWG-103')),
    [
      { item_ref: 'DWG-101', item_status: '' },
      { item_ref: 'DWG-102', item_status: '' },
      { item_ref: 'DWG-103', item_status: '' },
    ],
    'Semicolon-delimited items must split into rows'
  );
  assert.deepStrictEqual(
    toPlain(api.normalizeItemRefRowsForEditor('CFC-GCL-001, CFC-GCL-002')),
    [
      { item_ref: 'CFC-GCL-001', item_status: '' },
      { item_ref: 'CFC-GCL-002', item_status: '' },
    ],
    'Comma-delimited drawing refs must split into rows'
  );
  const proseStr = 'General thermal calculation report covering chillers, cooling towers and primary pumps';
  assert.deepStrictEqual(
    toPlain(api.normalizeItemRefRowsForEditor(proseStr)),
    [{ item_ref: proseStr, item_status: '' }],
    'Natural-language prose with comma must stay intact in Row 1'
  );

  // ── 3. DS Add Modal (including active Sub-Tab) ALWAYS renders multi-row table ──
  api.state.tab = 'DS';
  api.state.editId = null;
  api.state.ptwSubtypeFilter = 'Calculations';
  await api.buildForm(null, { defaultSubtype: 'Calculations' });
  const addWrap = byId['sd-items-editor-itemRef'];
  const addBody = byId['sd-items-body-itemRef'];
  const addHid = byId['f-itemRef'];
  assert.ok(addWrap, 'DS Add modal on Sub-Tab must render #sd-items-editor-itemRef');
  assert.strictEqual(addHid.type, 'hidden', '#f-itemRef must be hidden JSON field, never plain text input');
  assert.strictEqual(addBody.children.length, 1, 'DS Add modal must initialize with 1 empty row');
  assert.strictEqual(addBody.children[0]._sdRefInput.value, '');
  assert.strictEqual(addHid.value, '');

  // ── 4. DS Edit Modal with legacy plain-string value -> table rendered, saved & re-opened with zero loss ──
  api.state.editId = 'REC-DS-LEGACY';
  const legacyRow = {
    _id: 'REC-DS-LEGACY',
    docNo: 'DS-005 REV00',
    title: 'Fire Fighting Shop & Design Package',
    itemRef: 'CFC-GCL-CY002-FF-WSD-200204',
    status: 'Under Review',
  };
  await api.buildForm(legacyRow);
  const legBody = byId['sd-items-body-itemRef'];
  const legHid = byId['f-itemRef'];
  assert.strictEqual(legBody.children.length, 1);
  assert.strictEqual(legBody.children[0]._sdRefInput.value, 'CFC-GCL-CY002-FF-WSD-200204');
  assert.strictEqual(legBody.children[0]._sdStatusSelect.value, '');
  assert.deepStrictEqual(JSON.parse(legHid.value), [
    { item_ref: 'CFC-GCL-CY002-FF-WSD-200204', item_status: '' }
  ]);

  // Add a second row in Edit modal and set statuses, then saveRecord()
  api.addSdItemRow('itemRef', { item_ref: 'CFC-GCL-CY002-FF-WSD-200205', item_status: 'A - Approved' }, { bodyEl: legBody, hidEl: legHid });
  legBody.children[0]._sdStatusSelect.value = 'B - Approved As Noted';
  legBody.children[0]._sdStatusSelect._trigger('change');

  await api.saveRecord();
  assert.strictEqual(savedPostPayloads.length, 1);
  assert.deepStrictEqual(savedPostPayloads[0].itemRef, [
    { item_ref: 'CFC-GCL-CY002-FF-WSD-200204', item_status: 'B - Approved As Noted' },
    { item_ref: 'CFC-GCL-CY002-FF-WSD-200205', item_status: 'A - Approved' },
  ]);

  // Re-open Edit with saved structured array -> preserves all rows and statuses
  await api.buildForm({ ...legacyRow, itemRef: savedPostPayloads[0].itemRef });
  const reopenBody = byId['sd-items-body-itemRef'];
  assert.strictEqual(reopenBody.children.length, 2);
  assert.strictEqual(reopenBody.children[0]._sdRefInput.value, 'CFC-GCL-CY002-FF-WSD-200204');
  assert.strictEqual(reopenBody.children[0]._sdStatusSelect.value, 'B - Approved As Noted');
  assert.strictEqual(reopenBody.children[1]._sdRefInput.value, 'CFC-GCL-CY002-FF-WSD-200205');
  assert.strictEqual(reopenBody.children[1]._sdStatusSelect.value, 'A - Approved');

  // ── 5. DS Edit Modal with empty string "" -> still renders multi-row table with 1 empty row ──
  await api.buildForm({ _id: 'REC-DS-EMPTY', docNo: 'DS-006 REV00', itemRef: '' });
  assert.ok(byId['sd-items-editor-itemRef'], 'Empty DS record must still render multi-row table');
  assert.strictEqual(byId['sd-items-body-itemRef'].children.length, 1);

  // ── 6. Read-Only / Viewer mode disables inputs and hides Remove / + Add Item buttons ──
  await api.buildForm(legacyRow, { readonly: true });
  const roBody = byId['sd-items-body-itemRef'];
  assert.strictEqual(roBody.children[0]._sdRefInput.disabled, true);
  assert.strictEqual(roBody.children[0]._sdStatusSelect.disabled, true);
  const roBtns = walkEls(byId['sd-items-editor-itemRef']).filter(el => el.tagName === 'BUTTON');
  assert.ok(roBtns.length >= 2);
  roBtns.forEach(b => assert.strictEqual(b.style.display, 'none', 'Read-only mode must hide row remove and + Add Item buttons'));

  // ── 7. Part B: Drive Link Column — Separate View Pill & Standalone Download Button ──
  api.setCanDl(true);
  const driveRowBoth = {
    _id: 'REC-DRV-1',
    docNo: 'DS-100 REV00',
    status: 'A - Approved',
    attachments: {
      submission: { file_id: 'FID_SUB_100', url: 'https://drive.google.com/file/d/FID_SUB_100/view', source: 'drive_sync' },
      approval: { folder_id: 'FLD_REP_100', is_folder: true, url: 'https://drive.google.com/drive/folders/FLD_REP_100', source: 'drive_sync' },
    },
  };
  api.state.recs = [driveRowBoth];
  api.state.visibleRows = [driveRowBoth];
  api.state.ptwSubtypeFilter = '';
  api.renderRows();

  const tr = byId['tbody'].children[0];
  // Column count check: checkbox + sr + 6 dsCols + actions = 9 (no extra column added!)
  assert.strictEqual(tr.children.length, 2 + dsCols.length + 1, 'No extra table column may be added');

  const slotRows = walkEls(tr).filter(el => el.classList.contains('drv-slot-row'));
  assert.strictEqual(slotRows.length, 2, 'Must render 2 slot rows (Subm & Reply)');

  const [submSlotRow, replySlotRow] = slotRows;
  const submPill = submSlotRow.children[0];
  const submDlBtn = submSlotRow.children[1];
  assert.ok(submPill.classList.contains('drv-view-pill'), 'First child must be .drv-view-pill');
  assert.ok(submDlBtn && submDlBtn.classList.contains('drv-dl-btn'), 'Second sibling must be standalone .drv-dl-btn');
  assert.strictEqual(
    walkEls(submPill).some(el => el.classList.contains('dl-file-icon') || el.classList.contains('drv-dl-btn')),
    false,
    'Download button must NOT be nested inside the View pill'
  );
  assert.strictEqual(submPill.title, 'View Contractor Submission');
  assert.strictEqual(submDlBtn.title, 'Download Contractor Submission');
  assert.ok(submDlBtn.href.includes('/api/drive/stream/REC-DRV-1/submission/FID_SUB_100?dl=1'));

  const replyPill = replySlotRow.children[0];
  const replyDlBtn = replySlotRow.children[1];
  assert.ok(replyDlBtn.title.startsWith('Download folder (ZIP) - Consultant Reply'));
  assert.ok(replyDlBtn.href.includes('/api/drive/folder-zip/REC-DRV-1/approval'));

  // Clicking View pill (anywhere: pill, label, or eye icon) triggers openDocViewer ONCE and never downloads
  viewerCalls.length = 0;
  submPill._trigger('click');
  assert.strictEqual(viewerCalls.length, 1);
  assert.strictEqual(viewerCalls[0].slot, 'submission');

  const submEye = walkEls(submPill).find(el => el.classList.contains('view-file-icon'));
  submEye._trigger('click');
  assert.strictEqual(viewerCalls.length, 2);

  // Clicking standalone Download button stops propagation and does NOT open viewer
  const dlEv = submDlBtn._trigger('click');
  assert.strictEqual(dlEv.propagationStopped, true);
  assert.strictEqual(viewerCalls.length, 2, 'Clicking standalone Download button must NOT trigger openDocViewer');

  // ── 8. Part B: RTL Arabic Localization & Restricted Viewer (CAN_DOWNLOAD = false) ──
  currentLang = 'ar';
  documentStub.documentElement.dir = 'rtl';
  documentStub.body.classList.add('dark');
  api.renderRows();
  const trAr = byId['tbody'].children[0];
  const arSlotRow = walkEls(trAr).find(el => el.classList.contains('drv-slot-row'));
  assert.strictEqual(arSlotRow.children[0].title, 'معاينة تقديم المقاول');
  assert.strictEqual(arSlotRow.children[1].title, 'تحميل تقديم المقاول');

  // Restricted viewer (CAN_DOWNLOAD = false): standalone Download button hidden, View pill preserved
  api.setCanDl(false);
  api.renderRows();
  const trNoDl = byId['tbody'].children[0];
  assert.strictEqual(walkEls(trNoDl).filter(el => el.classList.contains('drv-view-pill')).length, 2);
  assert.strictEqual(walkEls(trNoDl).filter(el => el.classList.contains('drv-dl-btn')).length, 0);
})().catch(err => {
  console.error(err);
  process.exit(1);
});
"""
        with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as jf, \
             tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
            jf.write(main_js)
            main_js_path = jf.name
            tf.write(node_test)
            test_js_path = tf.name

        try:
            proc = subprocess.run(
                ["node", test_js_path, main_js_path],
                capture_output=True,
                text=True,
                timeout=30,
            )
            self.assertEqual(
                proc.returncode,
                0,
                f"Node frontend behavior test failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}",
            )
        finally:
            Path(main_js_path).unlink(missing_ok=True)
            Path(test_js_path).unlink(missing_ok=True)


if __name__ == "__main__":
    unittest.main()

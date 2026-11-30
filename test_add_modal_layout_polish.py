"""Regression tests for Task ADD-MODAL-LAYOUT-01:
1. SUBTYPE (subtype / legacySubtype / *_subtype) routes into Core Register Fields instead of Other Dynamic Fields, while preserving PTW single-select behavior.
2. Adaptive grid layout for generic sections: 2-field sections get .cols-2, 1-field text/ref sections expand to .full (while 1-field date stays compact in .cols-2), and orphan span-2 fields (e.g., TITLE) promote to .full.
3. Strict protection guard: NOC, LTR, and PR section grouping, field ordering, and grid classes remain 100% untouched.
4. CSS & inline <script> syntax parity across EN (LTR) and AR (RTL).
"""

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
from app import app


def _render_test_register(lang="en", editable=True, ws_id="ENG"):
    user = {
        "username": "dc_tester",
        "role": "editor" if editable else "viewer",
        "can_download": True,
    }
    proj = {
        "id": "PEM-058",
        "name": "PEM-058 Cairo Festival City",
        "code": "PEM058",
        "workspace_id": ws_id,
        "data": {"code": "PEM058", "name": "PEM-058 Cairo Festival City"},
    }
    dts = [
        {"id": "SD", "project_id": "PEM-058", "code": "SD", "name": "Shop Drawing Submittal", "sort_order": 0, "has_reply_cycle": True},
        {"id": "RFI", "project_id": "PEM-058", "code": "RFI", "name": "Request for Information", "sort_order": 1, "has_reply_cycle": True},
        {"id": "PTW", "project_id": "PEM-058", "code": "PTW", "name": "Permit to Work", "sort_order": 2, "has_reply_cycle": False},
        {"id": "PR", "project_id": "PEM-058", "code": "PR", "name": "Requisition", "sort_order": 3, "has_reply_cycle": False},
        {"id": "LTR", "project_id": "PEM-058", "code": "LTR", "name": "Letters", "sort_order": 4, "has_reply_cycle": False},
        {"id": "NOC", "project_id": "PEM-058", "code": "NOC", "name": "Notice of Change", "sort_order": 5, "has_reply_cycle": True},
    ]
    with patch("html_render.can_edit", return_value=editable), \
         patch("html_render.is_project_admin", return_value=editable), \
         patch("html_render.get_allowed_doc_type_filter", return_value=None), \
         patch("html_render.db.can_user_download", return_value=True), \
         patch("html_render.db.get_doc_types", return_value=dts), \
         patch("html_render.db.get_logo", return_value=None), \
         patch("html_render.db.get_workspaces", return_value=[{"id": ws_id, "name": ws_id}]), \
         patch("html_render.db.get_user_workspaces", return_value=[{"id": ws_id, "name": ws_id, "role": user["role"]}]), \
         app.test_request_context(f"/app?p=PEM-058&ws={ws_id}&lang={lang}"):
        return html_render.render_register(user, proj, active_ws_id=ws_id, lang=lang)


class TestAddModalLayoutPolish(unittest.TestCase):

    def test_01_css_rules_and_all_inline_scripts_pass_node_check(self):
        for lang in ("en", "ar"):
            html = _render_test_register(lang=lang)
            self.assertIn(".form-section-grid.cols-2{grid-template-columns:repeat(2,minmax(0,1fr))}", html)
            self.assertIn(".form-section-grid.cols-1{grid-template-columns:1fr}", html)
            self.assertIn(".form-section-grid,.form-section-grid.cols-2,.form-section-grid.cols-1{grid-template-columns:1fr;gap:8px 10px}", html)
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

    def test_02_subtype_routing_adaptive_grid_and_protected_tabs(self):
        html_en = _render_test_register(lang="en", editable=True, ws_id="ENG")
        html_hse = _render_test_register(lang="en", editable=True, ws_id="HSE")
        scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html_en, re.IGNORECASE)
        main_scripts = [s for s in scripts if "function buildForm(" in s and "function compactSingleFieldFormSections(" in s]
        self.assertEqual(len(main_scripts), 1)
        main_js = main_scripts[0]
        hse_scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html_hse, re.IGNORECASE)
        hse_main_scripts = [s for s in hse_scripts if "function buildForm(" in s and "function compactSingleFieldFormSections(" in s]
        self.assertEqual(len(hse_main_scripts), 1)
        hse_js = hse_main_scripts[0]

        node_test = r"""
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const mainJs = fs.readFileSync(process.argv[2], 'utf8');

class ClassList {
  constructor(el) { this.el = el; this._set = new Set(); }
  _syncFromStr(str) {
    this._set = new Set(String(str || '').split(/\s+/).filter(Boolean));
  }
  _syncToStr() { this.el._className = Array.from(this._set).join(' '); }
  add(...cls) { cls.forEach(c => String(c || '').split(/\s+/).filter(Boolean).forEach(x => this._set.add(x))); this._syncToStr(); }
  remove(...cls) { cls.forEach(c => this._set.delete(c)); this._syncToStr(); }
  toggle(c, force) {
    if (force === undefined) { if (this._set.has(c)) this._set.delete(c); else this._set.add(c); }
    else if (force) this._set.add(c); else this._set.delete(c);
    this._syncToStr();
    return this._set.has(c);
  }
  contains(c) { return this._set.has(c); }
}

class MockElement {
  constructor(tagName = 'div') {
    this.tagName = String(tagName).toUpperCase();
    this._className = '';
    this.classList = new ClassList(this);
    this.children = [];
    this.parentElement = null;
    this.dataset = {};
    this.style = {};
    this.attributes = {};
    this._listeners = {};
    this._id = '';
    this.value = '';
    this.type = '';
    this.textContent = '';
    this._innerHTML = '';
  }
  get id() { return this._id; }
  set id(v) { this._id = String(v || ''); }
  get className() { return this._className; }
  set className(v) { this._className = String(v || ''); this.classList._syncFromStr(this._className); }
  get innerHTML() { return this._innerHTML; }
  set innerHTML(v) {
    this._innerHTML = String(v || '');
    if (this._innerHTML === '') this.children = [];
  }
  appendChild(child) {
    if (!child) return child;
    child.parentElement = this;
    this.children.push(child);
    return child;
  }
  insertBefore(newNode, refNode) {
    if (!refNode) return this.appendChild(newNode);
    const idx = this.children.indexOf(refNode);
    if (idx < 0) return this.appendChild(newNode);
    newNode.parentElement = this;
    this.children.splice(idx, 0, newNode);
    return newNode;
  }
  setAttribute(k, v) { this.attributes[k] = String(v); if (k === 'id') this.id = v; }
  addEventListener(ev, fn) { (this._listeners[ev] = this._listeners[ev] || []).push(fn); }
  dispatchEvent(ev) {
    const list = this._listeners[ev.type] || [];
    list.forEach(fn => fn(ev));
  }
  querySelector(sel) { return this.querySelectorAll(sel)[0] || null; }
  querySelectorAll(sel) {
    const out = [];
    const match = (el) => {
      if (sel.startsWith('.')) return el.classList.contains(sel.slice(1));
      if (sel === 'input[type="date"]') return el.tagName === 'INPUT' && el.type === 'date';
      if (sel.includes(',')) return sel.split(',').some(s => matchOne(el, s.trim()));
      return matchOne(el, sel);
    };
    const matchOne = (el, s) => {
      if (s.startsWith('.')) return el.classList.contains(s.slice(1));
      return el.tagName === s.toUpperCase();
    };
    const walk = (node) => {
      for (const ch of node.children) {
        if (match(ch)) out.push(ch);
        walk(ch);
      }
    };
    walk(this);
    return out;
  }
}

const byId = {};
const doc = {
  createElement: (tag) => new MockElement(tag),
  getElementById: (id) => {
    if (byId[id]) return byId[id];
    const walk = (node) => {
      if (node.id === id) return node;
      for (const ch of node.children || []) {
        const hit = walk(ch);
        if (hit) return hit;
      }
      return null;
    };
    for (const root of Object.values(byId)) {
      const hit = walk(root);
      if (hit) return hit;
    }
    return null;
  },
  querySelector: () => null,
  querySelectorAll: () => [],
  addEventListener: () => {},
};
byId['rec-form'] = new MockElement('div');
byId['rec-form'].id = 'rec-form';
byId['rec-modal'] = new MockElement('div');
byId['rec-modal'].id = 'rec-modal';

const sandbox = {
  console,
  document: doc,
  window: {
    t: (k) => k,
    tCol: (_k, l) => l || _k,
    tStatus: (v) => v,
  },
  PID: 'PEM-058',
  WS_ID: 'ENG',
  CAN_EDIT: true,
  state: {
    tab: 'SD',
    editId: null,
    cols: [],
    allTabCols: [],
    dtList: [
      { id: 'SD', code: 'SD', name: 'Shop Drawing Submittal' },
      { id: 'RFI', code: 'RFI', name: 'Request for Information' },
      { id: 'MD', code: 'MD', name: 'Minutes / Memo' },
      { id: 'PTW', code: 'PTW', name: 'Permit to Work' },
      { id: 'PR', code: 'PR', name: 'Requisition' },
      { id: 'LTR', code: 'LTR', name: 'Letters' },
      { id: 'NOC', code: 'NOC', name: 'Notice of Change' },
    ],
    lists: {
      discipline: ['HVAC', 'Electrical'],
      status: ['A - Approved', 'B - Approved with Comments'],
      sd_subtype: ['Ductwork', 'Piping'],
      hse_ptw_subtype: ['Hot Work Permit', 'Cold Work Permit'],
      letter_direction: ['Sent', 'Received'],
      correspondence_parties: ['Client', 'Consultant', 'Contractor'],
      letter_status: ['Open', 'Closed'],
    },
    ptwSubtypeFilter: '',
    pendingDriveAttachments: {},
    prItemsCache: {},
  },
  DEFAULT_PTW_SUBTYPE_CODES: { 'Hot Work Permit': 'HWP', 'Cold Work Permit': 'CWP' },
  CustomEvent: class CustomEvent { constructor(t, o) { this.type = t; this.detail = o && o.detail; } },
  Event: class Event { constructor(t) { this.type = t; } },
  escHtml: (s) => String(s ?? ''),
  safeHtml: (s) => String(s ?? ''),
  bindDirectionalInput: () => {},
  bindSmartTextarea: () => {},
  requestAnimationFrame: (fn) => fn(),
  splitStatusValues: (v) => String(v || '').split(',').map(s => s.trim()).filter(Boolean),
  initPrItemsEditor: () => {},
  bindPrTableKeyboardNav: () => {},
  mountIncBodyMapSection: () => {},
  mountDriveAttachmentsBox: () => {},
  releaseRecordSave: () => {},
  apiFetch: async (url) => {
    if (url.includes('/api/next_doc_no/')) return { next: 'DOC-001' };
    if (url.includes('/api/letters/parent-options/')) return { options: [] };
    return mockCols;
  },
};
let mockCols = [];
vm.createContext(sandbox);
vm.runInContext(mainJs, sandbox);
sandbox._initLists = sandbox.state.lists;
sandbox._initDtList = sandbox.state.dtList;
vm.runInContext('state.lists = _initLists; state.dtList = _initDtList;', sandbox);

(async () => {
  // 1. Subtype classification checks (SD, custom *_subtype, PTW)
  assert.strictEqual(
    sandbox.getDynamicFormSection({ col_key: 'subtype', label: 'Subtype', col_type: 'dropdown', list_name: 'sd_subtype' }, {}),
    'Core Register Fields'
  );
  assert.strictEqual(
    sandbox.getDynamicFormSection({ col_key: 'legacySubtype', label: 'Sub-Type', col_type: 'dropdown', list_name: 'hse_ptw_subtype' }, {}),
    'Core Register Fields'
  );
  assert.strictEqual(
    sandbox.getDynamicFormSection({ col_key: 'custom_subtype', label: 'Work Category', col_type: 'dropdown', list_name: 'obs_subtype' }, {}),
    'Core Register Fields'
  );

  const setTab = (ctx, tab, cols) => {
    ctx._nextCols = cols;
    ctx._nextTab = tab;
    ctx._nextDtList = ctx._initDtList;
    vm.runInContext('state.tab = _nextTab; state.cols = _nextCols; state.dtList = _nextDtList;', ctx);
  };

  // 2. SD form: Subtype in Core Register Fields, 2-field Dates gets .cols-2, orphan TITLE promotes to .full
  mockCols = [
    { col_key: 'docNo', label: 'Doc No.', col_type: 'docno', visible: true },
    { col_key: 'discipline', label: 'Discipline', col_type: 'dropdown', list_name: 'discipline', visible: true },
    { col_key: 'legacySubtype', label: 'Subtype', col_type: 'dropdown', list_name: 'sd_subtype', visible: true },
    { col_key: 'title', label: 'Title', col_type: 'text', visible: true },
    { col_key: 'issuedDate', label: 'Issued Date', col_type: 'date', visible: true },
    { col_key: 'actualReplyDate', label: 'Reply Date', col_type: 'date', visible: true },
  ];
  setTab(sandbox, 'SD', mockCols);
  await sandbox.buildForm(null);
  const getSecTitle = (sec) => {
    const h = sec.children[0];
    const m = String(h?._innerHTML || '').match(/class="form-section-title"[^>]*>([^<]*)</);
    return m ? m[1] : '';
  };
  const sdSections = byId['rec-form'].children;
  const sdTitles = sdSections.map(getSecTitle);
  assert(!sdTitles.includes('form.sec_other'), 'Subtype must NOT land in Other Dynamic Fields');
  const sdCoreSec = sdSections.find(s => getSecTitle(s) === 'form.sec_core');
  assert(sdCoreSec, 'Core Register Fields section must exist');
  const sdCoreFields = sdCoreSec.querySelector('.form-section-grid').children;
  assert.strictEqual(sdCoreFields.length, 4, 'Core Register Fields should contain DocNo, Discipline, Subtype, Title');
  // 3 span-1 fields (DocNo, Discipline, Subtype) on row 1, then Title (originally span-2) alone on row 2 -> promoted to full
  assert(sdCoreFields[3].classList.contains('full'), 'Orphan span-2 Title on row 2 must promote to .full');
  assert(!sdCoreFields[3].classList.contains('span-2'), 'Promoted Title should not retain .span-2');

  const sdDatesSec = sdSections.find(s => getSecTitle(s) === 'form.sec_dates');
  assert(sdDatesSec, 'Dates / Timeline section must exist');
  assert(sdDatesSec.querySelector('.form-section-grid').classList.contains('cols-2'), '2-field Dates / Timeline must get .cols-2');

  // 3. RFI form: TITLE + single-field RFI DETAILS
  mockCols = [
    { col_key: 'docNo', label: 'Doc No.', col_type: 'docno', visible: true },
    { col_key: 'discipline', label: 'Discipline', col_type: 'dropdown', list_name: 'discipline', visible: true },
    { col_key: 'title', label: 'Title', col_type: 'text', visible: true },
    { col_key: 'techRef', label: 'RFI Details / Tech Ref', col_type: 'text', visible: true },
  ];
  setTab(sandbox, 'RFI', mockCols);
  await sandbox.buildForm(null);
  const rfiSections = byId['rec-form'].children;
  const rfiRefSec = rfiSections.find(s => getSecTitle(s) === 'form.sec_refs');
  assert(rfiRefSec, 'References section must exist');
  const rfiRefField = rfiRefSec.querySelector('.form-section-grid').children[0];
  assert(rfiRefField.classList.contains('full'), 'Single-field text/reference section must expand to .full');
  assert(rfiRefSec.classList.contains('compact-one'), 'Single-field section must keep .compact-one');

  // 4. MD form: single-field DATE stays compact in .cols-2 (not stretched full-width)
  mockCols = [
    { col_key: 'docNo', label: 'Doc No.', col_type: 'docno', visible: true },
    { col_key: 'date', label: 'Date', col_type: 'date', visible: true },
  ];
  setTab(sandbox, 'MD', mockCols);
  await sandbox.buildForm(null);
  const mdDatesSec = byId['rec-form'].children.find(s => getSecTitle(s) === 'form.sec_dates');
  assert(mdDatesSec, 'MD Dates section must exist');
  assert(mdDatesSec.querySelector('.form-section-grid').classList.contains('cols-2'), 'Single-field date input should use .cols-2');
  assert(!mdDatesSec.querySelector('.form-section-grid').children[0].classList.contains('full'), 'Single-field date input should not stretch .full');

  // 5. PTW form (in HSE workspace): legacySubtype is in Core Register Fields AND remains single-select <select id="f-legacySubtype">
  const hseJs = fs.readFileSync(process.argv[3], 'utf8');
  const hseSandbox = Object.assign({}, sandbox, { state: JSON.parse(JSON.stringify(sandbox.state)) });
  vm.createContext(hseSandbox);
  vm.runInContext(hseJs, hseSandbox);
  hseSandbox._initLists = sandbox._initLists;
  hseSandbox._initDtList = sandbox._initDtList;
  vm.runInContext('state.lists = _initLists; state.dtList = _initDtList;', hseSandbox);
  mockCols = [
    { col_key: 'docNo', label: 'Doc No.', col_type: 'docno', visible: true },
    { col_key: 'legacySubtype', label: 'Permit Type', col_type: 'dropdown', list_name: 'hse_ptw_subtype', visible: true },
    { col_key: 'title', label: 'Title', col_type: 'text', visible: true },
  ];
  setTab(hseSandbox, 'PTW', mockCols);
  vm.runInContext('state.lists.hse_ptw_subtype = ["Hot Work Permit", "Cold Work Permit"];', hseSandbox);
  await hseSandbox.buildForm(null, { defaultSubtype: 'Hot Work Permit' });
  const ptwSel = doc.getElementById('f-legacySubtype');
  assert(ptwSel && ptwSel.tagName === 'SELECT', 'PTW legacySubtype must remain a single-select <select>');
  const ptwCoreSec = byId['rec-form'].children.find(s => getSecTitle(s) === 'form.sec_core');
  assert(ptwCoreSec && ptwCoreSec.querySelector('.form-section-grid').children.length === 3, 'PTW legacySubtype must be in Core Register Fields');

  // 6. Protected tabs: LTR, PR, NOC must NEVER get .cols-2 or .cols-1 or modified spans
  mockCols = [
    { col_key: 'docNo', label: 'Letter Ref', col_type: 'docno', visible: true },
    { col_key: 'title', label: 'Subject', col_type: 'text', visible: true },
    { col_key: 'direction', label: 'Direction', col_type: 'dropdown', list_name: 'letter_direction', visible: true },
    { col_key: 'fromParty', label: 'From', col_type: 'dropdown', list_name: 'correspondence_parties', visible: true },
    { col_key: 'toParty', label: 'To', col_type: 'dropdown', list_name: 'correspondence_parties', visible: true },
    { col_key: 'issuedDate', label: 'Issue Date', col_type: 'date', visible: true },
    { col_key: 'receivedDate', label: 'Received Date', col_type: 'date', visible: true },
  ];
  setTab(sandbox, 'LTR', mockCols);
  await sandbox.buildForm(null);
  byId['rec-form'].children.filter(el => el.classList.contains('form-section')).forEach(sec => {
    const g = sec.querySelector('.form-section-grid');
    assert(!g.classList.contains('cols-2') && !g.classList.contains('cols-1'), 'LTR grids must remain untouched');
  });
  const ltrCore = byId['rec-form'].children.find(s => getSecTitle(s) === 'form.sec_core');
  assert(ltrCore.querySelector('.form-section-grid').children[1].classList.contains('span-2'), 'LTR Subject must remain span-2');

  mockCols = [
    { col_key: 'docNo', label: 'NOC No.', col_type: 'docno', visible: true },
    { col_key: 'title', label: 'NOC Subject', col_type: 'text', visible: true },
    { col_key: 'partAIssueDate', label: 'Part A Issue Date', col_type: 'date', visible: true },
    { col_key: 'partBReturnDate', label: 'Part B Return Date', col_type: 'date', visible: true },
  ];
  setTab(sandbox, 'NOC', mockCols);
  await sandbox.buildForm(null);
  byId['rec-form'].children.filter(el => el.classList.contains('form-section')).forEach(sec => {
    const g = sec.querySelector('.form-section-grid');
    assert(!g.classList.contains('cols-2') && !g.classList.contains('cols-1'), 'NOC grids must remain untouched');
  });

  mockCols = [
    { col_key: 'docNo', label: 'PR No.', col_type: 'docno', visible: true },
    { col_key: 'title', label: 'Title', col_type: 'text', visible: true },
    { col_key: 'issuedDate', label: 'Issued Date', col_type: 'date', visible: true },
    { col_key: 'requiredDate', label: 'Required Date', col_type: 'date', visible: true },
  ];
  setTab(sandbox, 'PR', mockCols);
  await sandbox.buildForm(null);
  byId['rec-form'].children.filter(el => el.classList.contains('form-section')).forEach(sec => {
    const g = sec.querySelector('.form-section-grid');
    assert(!g.classList.contains('cols-2') && !g.classList.contains('cols-1'), 'PR grids must remain untouched');
  });

  console.log('ALL_ADD_MODAL_LAYOUT_ASSERTIONS_PASSED');
  process.exit(0);
})().catch(err => { console.error(err); process.exit(1); });
"""

        with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as mf:
            mf.write(main_js)
            main_path = mf.name
        with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as hf:
            hf.write(hse_js)
            hse_path = hf.name
        with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
            tf.write(node_test)
            test_path = tf.name
        try:
            proc = subprocess.run(["node", test_path, main_path, hse_path], capture_output=True, text=True, timeout=20)
            self.assertEqual(proc.returncode, 0, f"Node VM test failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
            self.assertIn("ALL_ADD_MODAL_LAYOUT_ASSERTIONS_PASSED", proc.stdout)
        finally:
            Path(main_path).unlink(missing_ok=True)
            Path(hse_path).unlink(missing_ok=True)
            Path(test_path).unlink(missing_ok=True)


if __name__ == "__main__":
    unittest.main()

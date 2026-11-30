"""Regression tests for Task ADD-MODAL-PRODUCTIVITY-03:
1. Smart Paste in .sd-table: single-line paste leaves default behavior intact; multiline & tab-separated
   Excel/Word pastes populate rows, map valid EN/AR statuses to canonical English keys, leave unknown
   statuses empty, invoke syncSdItems once, and skip in readonly mode.
2. Save & Add Another: button markup/CSS/i18n parity, strict visibility (Add + CAN_EDIT only; hidden in
   Edit/View/Readonly/non-edit), lock parity with #rec-save-btn, sticky classification preservation
   (discipline, subTrade, floor, active subtype), clearing of doc-specific fields & pendingDriveAttachments,
   awaiting loadRecords() before computing next Doc No., and preserving inputs on validation/API error.
3. All inline <script> blocks in EN and AR register HTML pass `node --check`.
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
        {"id": "PTW", "project_id": "PEM-058", "code": "PTW", "name": "Permit to Work", "sort_order": 1, "has_reply_cycle": False},
        {"id": "PR", "project_id": "PEM-058", "code": "PR", "name": "Requisition", "sort_order": 2, "has_reply_cycle": False},
        {"id": "LTR", "project_id": "PEM-058", "code": "LTR", "name": "Letters", "sort_order": 3, "has_reply_cycle": False},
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


class TestAddModalProductivity(unittest.TestCase):

    def test_01_markup_css_i18n_and_node_check(self):
        expected_labels = {
            "en": "Save &amp; Add Another",
            "ar": "حفظ وإضافة آخر",
        }
        for lang in ("en", "ar"):
            html = _render_test_register(lang=lang)
            self.assertIn('id="rec-save-add-btn"', html)
            self.assertIn('onclick="saveRecord({addAnother:true})"', html)
            self.assertTrue(
                expected_labels[lang] in html or expected_labels[lang].replace("&amp;", "&") in html,
                f"Missing localized Save & Add Another label for lang={lang}",
            )
            self.assertIn(".btn-add-another{", html)
            self.assertIn("body.dark .btn-add-another{", html)
            self.assertIn("#rec-modal.rec-modal-readonly #rec-save-add-btn { display: none !important; }", html)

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

    def test_02_smart_paste_and_save_add_another_node_vm(self):
        html_en = _render_test_register(lang="en", editable=True, ws_id="ENG")
        html_ro = _render_test_register(lang="en", editable=False, ws_id="ENG")

        def extract_main_js(html):
            scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html, re.IGNORECASE)
            main_scripts = [s for s in scripts if "function addSdItemRow(" in s and "async function saveRecord(" in s]
            self.assertEqual(len(main_scripts), 1)
            return main_scripts[0]

        main_js = extract_main_js(html_en)
        ro_js = extract_main_js(html_ro)

        node_test = r"""
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const mainJs = fs.readFileSync(process.argv[2], 'utf8');
const roJs = fs.readFileSync(process.argv[3], 'utf8');

class ClassList {
  constructor(el) { this.el = el; this._set = new Set(); }
  _syncFromStr(str) { this._set = new Set(String(str || '').split(/\s+/).filter(Boolean)); }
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

class MockStyle {
  constructor() { this.display = ''; this.opacity = ''; this.cursor = ''; }
  setProperty(k, v) { this[k] = v; }
}

class MockElement {
  constructor(tagName = 'div') {
    this.tagName = String(tagName).toUpperCase();
    this._className = '';
    this.classList = new ClassList(this);
    this.children = [];
    this.parentElement = null;
    this.dataset = {};
    this.style = new MockStyle();
    this.attributes = {};
    this._listeners = {};
    this._id = '';
    this.value = '';
    this.type = '';
    this.disabled = false;
    this.readOnly = false;
    this.textContent = '';
    this._innerHTML = '';
    this.scrollTop = 0;
    this.focused = false;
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
  removeChild(child) {
    const idx = this.children.indexOf(child);
    if (idx >= 0) {
      this.children.splice(idx, 1);
      child.parentElement = null;
    }
    return child;
  }
  remove() { if (this.parentElement) this.parentElement.removeChild(this); }
  contains(node) { return node === this || this.children.some(ch => ch.contains(node)); }
  focus() { this.focused = true; }
  setAttribute(k, v) { this.attributes[k] = String(v); if (k === 'id') this.id = v; }
  addEventListener(ev, fn) { (this._listeners[ev] = this._listeners[ev] || []).push(fn); }
  dispatchEvent(ev) { (this._listeners[ev.type] || []).forEach(fn => fn(ev)); }
  querySelector(sel) { return this.querySelectorAll(sel)[0] || null; }
  querySelectorAll(sel) {
    const out = [];
    const matchOne = (el, s) => {
      if (s.startsWith('.')) return el.classList.contains(s.slice(1));
      if (s.startsWith('#')) return el.id === s.slice(1);
      return el.tagName === s.toUpperCase();
    };
    const match = (el) => sel.split(',').some(s => matchOne(el, s.trim()));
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

function createEnv(jsSource, arMode = false) {
  const byId = {};
  const modalEl = new MockElement('div'); modalEl.id = 'rec-modal';
  const mbody = new MockElement('div'); mbody.className = 'mbody'; mbody.scrollTop = 180;
  const rootForm = new MockElement('div'); rootForm.id = 'rec-form';
  const titleHdr = new MockElement('span'); titleHdr.id = 'rec-title';
  const saveBtn = new MockElement('button'); saveBtn.id = 'rec-save-btn';
  const saveAddBtn = new MockElement('button'); saveAddBtn.id = 'rec-save-add-btn';
  const cancelBtn = new MockElement('button'); cancelBtn.id = 'rec-cancel-btn';
  mbody.appendChild(rootForm);
  modalEl.appendChild(titleHdr);
  modalEl.appendChild(mbody);
  modalEl.appendChild(cancelBtn);
  modalEl.appendChild(saveAddBtn);
  modalEl.appendChild(saveBtn);
  byId['rec-modal'] = modalEl;
  byId['rec-form'] = rootForm;
  byId['rec-title'] = titleHdr;
  byId['rec-save-btn'] = saveBtn;
  byId['rec-save-add-btn'] = saveAddBtn;
  byId['rec-cancel-btn'] = cancelBtn;
  byId['tabbar'] = new MockElement('div');
  byId['s-clock'] = new MockElement('span');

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
      return walk(modalEl);
    },
    querySelector: (sel) => {
      if (sel === '#rec-modal .mbody') return mbody;
      return modalEl.querySelector(sel);
    },
    querySelectorAll: (sel) => modalEl.querySelectorAll(sel),
    addEventListener: () => {},
  };

  const arStatusMap = {
    'A - Approved': 'أ - معتمد',
    'B - Approved as Noted': 'ب - معتمد مع ملاحظات',
    'C - Revise & Resubmit': 'ج - تعديل وإعادة تقديم',
  };

  let mockCols = [];
  let savedPayloads = [];
  let callOrder = [];
  let nextDocCounter = 1;
  let forceApiError = false;
  let forceNextDocNoError = false;
  let forceLoadRecordsError = false;
  let closedCount = 0;
  let toasts = [];
  let lockSnapshots = [];

  const sandbox = {
    console,
    document: doc,
    window: {
      DCR_LANG: arMode ? 'ar' : 'en',
      addEventListener: () => {},
      t: (k, vars) => (vars && vars.err) ? (k + ':' + vars.err) : k,
      tCol: (_k, l) => l || _k,
      tStatus: (v) => (arMode && arStatusMap[v]) ? arStatusMap[v] : v,
    },
    Event: function(type, opts) { this.type = type; this.bubbles = Boolean(opts && opts.bubbles); },
    CustomEvent: function(type, opts) { this.type = type; this.detail = opts && opts.detail; },
    localStorage: { getItem: () => null, setItem: () => {}, removeItem: () => {} },
    sessionStorage: { getItem: () => null, setItem: () => {}, removeItem: () => {} },
    location: { search: '', href: 'http://localhost/app', pathname: '/app' },
    history: { replaceState: () => {}, pushState: () => {} },
    fetch: async () => ({ ok: true, json: async () => ({}) }),
    navigator: { clipboard: { writeText: async () => {} } },
    requestAnimationFrame: (fn) => fn(),
    URLSearchParams,
    escHtml: (s) => String(s || ''),
    bindDirectionalInput: () => {},
    bindSmartTextarea: () => {},
    setTimeout,
    clearTimeout,
    setInterval: () => 0,
    clearInterval: () => {},
  };
  sandbox.window.localStorage = sandbox.localStorage;
  sandbox.window.location = sandbox.location;
  sandbox.globalThis = sandbox;

  const initLists = {
    discipline: ['HVAC', 'Electrical'],
    sub_trade: ['Ductwork', 'Chilled Water'],
    floor: ['GF', 'L01'],
    sd_subtype: ['Shop Drawing', 'As-Built'],
    status: ['A - Approved', 'B - Approved as Noted', 'C - Revise & Resubmit'],
  };
  const initDtList = [
    { id: 'SD', code: 'SD', name: 'Shop Drawing Submittal' },
    { id: 'PTW', code: 'PTW', name: 'Permit to Work' },
  ];

  const customApiFetch = async (url, opts) => {
    if (url.startsWith('/api/columns/')) return mockCols;
    if (url.startsWith('/api/doc_types/')) return initDtList;
    if (url.startsWith('/api/next_doc_no/')) {
      callOrder.push('next_doc_no');
      if (forceNextDocNoError) throw new Error('Simulated next_doc_no network failure');
      nextDocCounter += 1;
      return { next: 'SD-00' + nextDocCounter + ' REV00' };
    }
    if (url.startsWith('/api/records/')) {
      lockSnapshots.push({ saveDisabled: saveBtn.disabled, addDisabled: saveAddBtn.disabled });
      if (forceApiError) return { ok: false };
      const body = JSON.parse(opts.body);
      savedPayloads.push(body);
      callOrder.push('save_record');
      return { ok: true, id: 'rec-' + savedPayloads.length };
    }
    return {};
  };

  sandbox.apiFetch = customApiFetch;
  vm.createContext(sandbox);
  vm.runInContext(jsSource, sandbox);
  sandbox._initLists = initLists;
  sandbox._initDtList = initDtList;
  sandbox._customApiFetch = customApiFetch;
  sandbox._customToast = (msg, lvl) => { toasts.push({ msg, lvl }); };
  sandbox._customCloseM = () => { closedCount++; };
  sandbox._customOpenM = () => {};
  sandbox._customLoadRecords = async () => {
    callOrder.push('loadRecords');
    if (forceLoadRecordsError) throw new Error('Simulated post-save loadRecords failure');
  };
  sandbox._customRefreshCounts = async () => { callOrder.push('refreshCounts'); };
  sandbox._customFinalizeDrive = async () => { callOrder.push('finalizeDrive'); };
  vm.runInContext(`
    state.lists = _initLists;
    state.dtList = _initDtList;
    apiFetch = _customApiFetch;
    toast = _customToast;
    closeM = _customCloseM;
    openM = _customOpenM;
    loadRecords = _customLoadRecords;
    refreshCounts = _customRefreshCounts;
    finalizePendingDriveAttachments = _customFinalizeDrive;
    validateDocNo = () => null;
    suggestNextDocNoFromVisibleRows = () => 'SD-FALLBACK-009';
    mountDriveAttachmentsBox = () => {};
    mountDriveAttachmentsReadonlyBox = () => {};
    buildRevisionDraftFromSelected = () => null;
    renderTabs = () => {};
    switchTab = () => {};
  `, sandbox);

  return {
    sandbox, doc, modalEl, mbody, saveBtn, saveAddBtn,
    setTab: (t) => { sandbox._t = t; vm.runInContext('state.tab = _t; state.dtList = _initDtList;', sandbox); },
    setMockCols: (c) => { mockCols = c; },
    setForceApiError: (v) => { forceApiError = v; },
    setForceNextDocNoError: (v) => { forceNextDocNoError = v; },
    setForceLoadRecordsError: (v) => { forceLoadRecordsError = v; },
    getSavedPayloads: () => savedPayloads,
    getCallOrder: () => callOrder,
    resetCallOrder: () => { callOrder.length = 0; },
    getClosedCount: () => closedCount,
    getToasts: () => toasts,
    clearToasts: () => { toasts.length = 0; },
    getLockSnapshots: () => lockSnapshots,
  };
}

(async () => {
  // === 1. Smart Paste in .sd-table (EN + AR statuses, single-line passthrough, single sync, readonly skip) ===
  const envAr = createEnv(mainJs, true);
  envAr.setTab('SD');
  const body = envAr.doc.createElement('tbody');
  const hid = envAr.doc.createElement('input');
  hid.type = 'hidden';

  let syncCalls = 0;
  const origSync = envAr.sandbox.syncSdItems;
  envAr.sandbox.syncSdItems = function(...args) {
    syncCalls++;
    return origSync.apply(this, args);
  };

  envAr.sandbox.initSdItemsEditor('itemRef', '', { bodyEl: body, hidEl: hid, readonly: false });
  assert.strictEqual(body.children.length, 1);
  const firstInp = body.children[0]._sdRefInput;

  // 1a. Single-line paste must NOT call preventDefault
  let prevented = false;
  firstInp.dispatchEvent({
    type: 'paste',
    clipboardData: { getData: () => 'DWG-SINGLE-001' },
    preventDefault: () => { prevented = true; },
  });
  assert.strictEqual(prevented, false, 'Single-line paste must NOT call preventDefault()');
  assert.strictEqual(body.children.length, 1);

  // 1b. Multiline + tab-separated Excel/Word paste (EN status, AR status, inline status, unknown status)
  syncCalls = 0;
  prevented = false;
  const excelPaste = [
    'DWG-001\tA - Approved',
    'DWG-002\tب - معتمد مع ملاحظات',
    'DWG-003 (ج - تعديل وإعادة تقديم)',
    'DWG-004\tNotARealStatus',
  ].join('\r\n');
  firstInp.dispatchEvent({
    type: 'paste',
    clipboardData: { getData: () => excelPaste },
    preventDefault: () => { prevented = true; },
  });
  assert.strictEqual(prevented, true, 'Multiline/tab paste must call preventDefault()');
  assert.strictEqual(syncCalls, 1, 'syncSdItems must be called exactly once after smart paste');
  assert.strictEqual(body.children.length, 4, '4 rows should exist (1st reused + 3 added)');
  const parsedJson = JSON.parse(hid.value);
  assert.deepStrictEqual(parsedJson, [
    { item_ref: 'DWG-001', item_status: 'A - Approved' },
    { item_ref: 'DWG-002', item_status: 'B - Approved as Noted' },
    { item_ref: 'DWG-003', item_status: 'C - Revise & Resubmit' },
    { item_ref: 'DWG-004', item_status: '' },
  ], 'Smart Paste must map valid EN/AR statuses to canonical English keys and leave unknown status empty');

  // 1c. Readonly mode skips smart paste
  const roBody = envAr.doc.createElement('tbody');
  const roHid = envAr.doc.createElement('input');
  envAr.sandbox.initSdItemsEditor('itemRef', '', { bodyEl: roBody, hidEl: roHid, readonly: true });
  let roPrevented = false;
  roBody.children[0]._sdRefInput.dispatchEvent({
    type: 'paste',
    clipboardData: { getData: () => 'DWG-X\tA - Approved\nDWG-Y\tA - Approved' },
    preventDefault: () => { roPrevented = true; },
  });
  assert.strictEqual(roPrevented, false, 'Readonly mode must skip Smart Paste');
  assert.strictEqual(roBody.children.length, 1);

  // === 2. Save & Add Another: visibility, lock parity, sticky fields, reset, order, error guard ===
  const env = createEnv(mainJs, false);
  env.setTab('SD');
  const sdCols = [
    { col_key: 'docNo', label: 'Doc No.', col_type: 'docno', visible: true },
    { col_key: 'discipline', label: 'Discipline', col_type: 'dropdown', list_name: 'discipline', visible: true },
    { col_key: 'subTrade', label: 'Sub-Trade', col_type: 'dropdown', list_name: 'sub_trade', visible: true },
    { col_key: 'floor', label: 'Floor', col_type: 'dropdown', list_name: 'floor', visible: true },
    { col_key: 'legacySubtype', label: 'Subtype', col_type: 'dropdown', list_name: 'sd_subtype', visible: true },
    { col_key: 'title', label: 'Title', col_type: 'text', visible: true },
    { col_key: 'itemRef', label: 'Item Ref.', col_type: 'text', visible: true },
    { col_key: 'remarks', label: 'Remarks', col_type: 'text', visible: true },
  ];
  env.setMockCols(sdCols);

  // 2a. Add mode shows #rec-save-add-btn
  env.sandbox.addRecord();
  await new Promise(r => setTimeout(r, 15));
  assert.strictEqual(env.saveAddBtn.classList.contains('hidden'), false, '#rec-save-add-btn must be visible in Add + CAN_EDIT mode');

  // 2b. Edit mode hides #rec-save-add-btn
  vm.runInContext('state.recs = [{ _id: "rec-99", docNo: "SD-099 REV00" }];', env.sandbox);
  await env.sandbox.editRec('rec-99');
  assert.strictEqual(env.saveAddBtn.classList.contains('hidden'), true, '#rec-save-add-btn must be hidden in Edit mode');

  // 2c. View/Readonly mode hides #rec-save-add-btn
  await env.sandbox.viewRec('rec-99');
  assert.strictEqual(env.saveAddBtn.classList.contains('hidden'), true, '#rec-save-add-btn must be hidden in View/Readonly mode');

  // 2d. Non-edit user (CAN_EDIT = false) hides #rec-save-add-btn even in Add mode
  const envNoEdit = createEnv(roJs, false);
  envNoEdit.setTab('SD');
  envNoEdit.setMockCols(sdCols);
  envNoEdit.sandbox.addRecord();
  assert.strictEqual(envNoEdit.saveAddBtn.classList.contains('hidden'), true, '#rec-save-add-btn must be hidden when CAN_EDIT is false');

  // 2e. Back to Add mode in editable env: fill fields & run saveRecord({ addAnother: true })
  env.sandbox.addRecord();
  await new Promise(r => setTimeout(r, 15));
  env.doc.getElementById('f-docNo').value = 'SD-001 REV00';
  env.doc.getElementById('f-discipline').dataset.value = 'HVAC';
  env.doc.getElementById('f-subTrade').dataset.value = 'Ductwork';
  env.doc.getElementById('f-floor').dataset.value = 'L01';
  env.doc.getElementById('f-legacySubtype').dataset.value = 'Shop Drawing';
  env.doc.getElementById('f-title').value = 'First Shop Drawing Title';
  env.doc.getElementById('f-remarks').value = 'Temp remark';
  vm.runInContext('state.pendingDriveAttachments = { main: { fileId: "tmp-1" } };', env.sandbox);
  env.resetCallOrder();

  await env.sandbox.saveRecord({ addAnother: true });

  // Lock parity during API call and clean release after
  const locks = env.getLockSnapshots();
  assert(locks.length === 1 && locks[0].saveDisabled === true && locks[0].addDisabled === true, 'Both Save buttons must lock during save');
  assert.strictEqual(env.saveBtn.disabled, false, '#rec-save-btn must re-enable after save');
  assert.strictEqual(env.saveAddBtn.disabled, false, '#rec-save-add-btn must re-enable after save');

  // Modal stayed open, toast shown, loadRecords() ran BEFORE next_doc_no
  assert.strictEqual(env.getClosedCount(), 0, 'Save & Add Another must keep modal open');
  assert(env.getToasts().some(t => t.msg === 'form.toast_saved_add_next' && t.lvl === 'ok'), 'Must show form.toast_saved_add_next toast, got: ' + JSON.stringify(env.getToasts()));
  const order = env.getCallOrder();
  assert(order.indexOf('loadRecords') >= 0 && order.indexOf('next_doc_no') > order.indexOf('loadRecords'), 'loadRecords() must complete before fetching next_doc_no');

  // Sticky fields preserved, doc-specific fields & pendingDriveAttachments cleared, scrollTop reset, title focused
  assert.strictEqual(env.doc.getElementById('f-discipline').dataset.value, 'HVAC', 'Discipline must be preserved');
  assert.strictEqual(env.doc.getElementById('f-subTrade').dataset.value, 'Ductwork', 'Sub-Trade must be preserved');
  assert.strictEqual(env.doc.getElementById('f-floor').dataset.value, 'L01', 'Floor must be preserved');
  assert.strictEqual(env.doc.getElementById('f-legacySubtype').dataset.value, 'Shop Drawing', 'Active Subtype must be preserved');
  assert.strictEqual(env.doc.getElementById('f-title').value, '', 'Title must be cleared');
  assert.strictEqual(env.doc.getElementById('f-remarks').value, '', 'Remarks must be cleared');
  assert.strictEqual(env.doc.getElementById('f-docNo').value.startsWith('SD-00'), true, 'Next Doc No. must be auto-populated');
  assert.strictEqual(vm.runInContext('Object.keys(state.pendingDriveAttachments || {}).length', env.sandbox), 0, 'pendingDriveAttachments must be cleared');
  assert.strictEqual(env.mbody.scrollTop, 0, 'Modal body must scroll to top');
  assert.strictEqual(env.doc.getElementById('f-title').focused, true, '#f-title must receive focus');

  // 2f. Error guard: validation error & API error keep modal open and preserve inputs
  env.doc.getElementById('f-title').value = 'Unsaved Draft Title';
  env.doc.getElementById('f-docNo').value = '';
  await env.sandbox.saveRecord({ addAnother: true });
  assert.strictEqual(env.doc.getElementById('f-title').value, 'Unsaved Draft Title', 'Validation error must preserve user inputs');
  assert.strictEqual(env.saveAddBtn.disabled, false);

  env.doc.getElementById('f-docNo').value = 'SD-005 REV00';
  env.setForceApiError(true);
  await env.sandbox.saveRecord({ addAnother: true });
  assert.strictEqual(env.doc.getElementById('f-title').value, 'Unsaved Draft Title', 'API error must preserve user inputs and keep modal open');
  assert.strictEqual(env.getClosedCount(), 0);
  assert.strictEqual(env.saveAddBtn.disabled, false);

  // 2g. M2: /api/next_doc_no failure after save falls back cleanly and rebuilds fresh form without err_save_detail
  env.setForceApiError(false);
  env.setForceNextDocNoError(true);
  env.clearToasts();
  await env.sandbox.saveRecord({ addAnother: true });
  env.setForceNextDocNoError(false);
  assert.strictEqual(env.getClosedCount(), 0, 'next_doc_no failure must keep modal open and rebuild form');
  assert.strictEqual(
    env.getToasts().some(t => String(t.msg).startsWith('form.err_save_detail')),
    false,
    'next_doc_no failure must NOT show form.err_save_detail'
  );
  assert(
    env.getToasts().some(t => t.msg === 'form.toast_saved_add_next' && t.lvl === 'ok'),
    'next_doc_no failure must still show saved toast'
  );
  assert.strictEqual(env.doc.getElementById('f-docNo').value, 'SD-FALLBACK-009', 'must fall back to suggestNextDocNoFromVisibleRows()');
  assert.strictEqual(env.doc.getElementById('f-title').value, '', 'fresh form must clear title');
  assert.strictEqual(env.saveAddBtn.disabled, false);

  // 2h. M2: unexpected post-save error (e.g. loadRecords() rejects) must NOT show err_save_detail, shows saved toast, and closes modal safely
  env.doc.getElementById('f-docNo').value = 'SD-010 REV00';
  env.doc.getElementById('f-title').value = 'Record Ten';
  env.setForceLoadRecordsError(true);
  env.clearToasts();
  await env.sandbox.saveRecord({ addAnother: true });
  env.setForceLoadRecordsError(false);
  assert.strictEqual(
    env.getToasts().some(t => String(t.msg).startsWith('form.err_save_detail')),
    false,
    'post-save reset failure must NOT show form.err_save_detail'
  );
  assert(
    env.getToasts().some(t => t.msg === 'form.added' && t.lvl === 'ok'),
    'post-save reset failure must show saved confirmation toast (form.added)'
  );
  assert.strictEqual(env.getClosedCount(), 1, 'post-save reset failure must safely close modal');
  assert.strictEqual(env.saveAddBtn.disabled, false, 'save lock must be released after post-save error');
  assert.strictEqual(vm.runInContext('state.savingRecord', env.sandbox), false, 'state.savingRecord must be cleared after post-save error');

  console.log('ALL_PRODUCTIVITY_NODE_TESTS_PASSED');
  process.exit(0);
})().catch(err => {
  console.error(err);
  process.exit(1);
});
"""

        with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as mf, \
             tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as rf, \
             tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
            mf.write(main_js)
            rf.write(ro_js)
            tf.write(node_test)
            main_path, ro_path, test_path = mf.name, rf.name, tf.name

        try:
            proc = subprocess.run(
                ["node", test_path, main_path, ro_path],
                capture_output=True,
                text=True,
                timeout=30,
            )
            self.assertEqual(
                proc.returncode, 0,
                f"Node VM productivity test failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}",
            )
            self.assertIn("ALL_PRODUCTIVITY_NODE_TESTS_PASSED", proc.stdout)
        finally:
            Path(main_path).unlink(missing_ok=True)
            Path(ro_path).unlink(missing_ok=True)
            Path(test_path).unlink(missing_ok=True)


if __name__ == "__main__":
    unittest.main()

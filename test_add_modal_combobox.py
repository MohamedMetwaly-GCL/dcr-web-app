"""Regression tests for Task ADD-MODAL-COMBOBOX-02:
1. #f-free-${key} is no longer rendered for .ms-con fields, while #f-${key} retains .ms-con and dataset.value.
2. Live filtering, clickable "+ Add '<value>'" row, Enter commit (deduped), Backspace last-tag removal,
   blur/outside-click commit + close, click propagation, _update external sync, and flush-on-save in saveRecord().
3. isStatus preserves raw English keys in dataset.value when Arabic display labels are used (init, filter, commit).
4. Readonly CSS hides .ms-inline-input, .ms-rm, and .ms-dd; LTR and PTW single-select fields are unaffected.
5. All inline <script> blocks in EN and AR register HTML pass `node --check`.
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
        {"id": "LTR", "project_id": "PEM-058", "code": "LTR", "name": "Letters", "sort_order": 2, "has_reply_cycle": False},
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


class TestAddModalCombobox(unittest.TestCase):

    def test_01_css_readonly_rtl_dark_mobile_and_node_check(self):
        for lang in ("en", "ar"):
            html = _render_test_register(lang=lang)
            # Desktop alignment, inline input, dark mode, RTL, mobile
            self.assertIn(".ms-con{display:flex;flex-wrap:wrap;align-items:center;gap:4px;", html)
            self.assertIn("min-height:41px;", html)
            self.assertIn(".fg .ms-con .ms-inline-input,.ms-con .ms-inline-input{", html)
            self.assertIn('html[dir="rtl"] .ms-con .ms-inline-input{text-align:right}', html)
            self.assertIn("body.dark .ms-con{background:#0f172a;", html)
            self.assertIn("body.dark .fg .ms-con .ms-inline-input", html)
            self.assertIn(".ms-opt-add{", html)
            # Readonly rules hide .ms-inline-input, .ms-rm, .ms-dd
            self.assertIn("#rec-modal.rec-modal-readonly .ms-con { pointer-events: none !important;", html)
            self.assertIn("#rec-modal.rec-modal-readonly .ms-inline-input { display: none !important; }", html)
            self.assertIn("#rec-modal.rec-modal-readonly .ms-rm { display: none !important; }", html)
            self.assertIn("#rec-modal.rec-modal-readonly .ms-dd { display: none !important; }", html)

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

    def test_02_inline_combobox_interactions_status_and_save_flush(self):
        html_en = _render_test_register(lang="en", editable=True, ws_id="ENG")
        html_hse = _render_test_register(lang="en", editable=True, ws_id="HSE")

        def extract_main_js(html):
            scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html, re.IGNORECASE)
            main_scripts = [s for s in scripts if "function buildMS(" in s and "async function saveRecord(" in s]
            self.assertEqual(len(main_scripts), 1)
            return main_scripts[0]

        main_js = extract_main_js(html_en)
        hse_js = extract_main_js(html_hse)

        node_test = r"""
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const mainJs = fs.readFileSync(process.argv[2], 'utf8');
const hseJs = fs.readFileSync(process.argv[3], 'utf8');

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
    this.placeholder = '';
    this.textContent = '';
    this._innerHTML = '';
    this.focused = false;
  }
  get id() { return this._id; }
  set id(v) { this._id = String(v || ''); }
  get className() { return this._className; }
  set className(v) { this._className = String(v || ''); this.classList._syncFromStr(this._className); }
  get innerHTML() { return this._innerHTML; }
  set innerHTML(v) {
    this._innerHTML = String(v || '');
    if (this._innerHTML === '') {
      this.children.forEach(ch => { ch.parentElement = null; });
      this.children = [];
    }
  }
  get isConnected() {
    let cur = this;
    while (cur) {
      if (cur._isRoot) return true;
      cur = cur.parentElement;
    }
    return false;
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
  remove() {
    if (this.parentElement) this.parentElement.removeChild(this);
  }
  contains(node) {
    if (!node) return false;
    if (node === this) return true;
    return this.children.some(ch => ch.contains(node));
  }
  focus() { this.focused = true; this.dispatchEvent({ type: 'focus', target: this }); }
  setAttribute(k, v) { this.attributes[k] = String(v); if (k === 'id') this.id = v; }
  addEventListener(ev, fn) { (this._listeners[ev] = this._listeners[ev] || []).push(fn); }
  dispatchEvent(ev) {
    const list = this._listeners[ev.type] || [];
    list.forEach(fn => fn(ev));
  }
  querySelector(sel) { return this.querySelectorAll(sel)[0] || null; }
  querySelectorAll(sel) {
    const out = [];
    const matchOne = (el, s) => {
      if (s.startsWith('.')) return el.classList.contains(s.slice(1));
      if (s === 'input[type="date"]') return el.tagName === 'INPUT' && el.type === 'date';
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

function createEnv(jsSource, wsId, arMode = false) {
  const docListeners = {};
  const byId = {};
  const rootForm = new MockElement('div');
  rootForm.id = 'rec-form';
  rootForm._isRoot = true;
  byId['rec-form'] = rootForm;
  const modalEl = new MockElement('div');
  modalEl.id = 'rec-modal';
  modalEl._isRoot = true;
  byId['rec-modal'] = modalEl;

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
    querySelector: (sel) => rootForm.querySelector(sel),
    querySelectorAll: (sel) => rootForm.querySelectorAll(sel),
    addEventListener: (ev, fn) => { (docListeners[ev] = docListeners[ev] || []).push(fn); },
    removeEventListener: (ev, fn) => {
      if (!docListeners[ev]) return;
      docListeners[ev] = docListeners[ev].filter(f => f !== fn);
    },
    _fireClick: (target) => {
      (docListeners['click'] || []).slice().forEach(fn => fn({ target }));
    },
    _getDocClickListenerCount: () => (docListeners['click'] || []).length,
  };

  const arStatusMap = {
    'A - Approved': 'أ - معتمد',
    'B - Approved as Noted': 'ب - معتمد مع ملاحظات',
    'C - Revise & Resubmit': 'ج - تعديل وإعادة تقديم',
  };

  let savedPayload = null;
  let mockCols = [];

  const sandbox = {
    console,
    document: doc,
    window: {
      DCR_LANG: arMode ? 'ar' : 'en',
      t: (k, vars) => {
        if (k === 'form.ms_placeholder') return arMode ? 'اختر أو اكتب...' : 'Select or type...';
        if (k === 'form.ms_add_custom') return (arMode ? "+ إضافة '{value}'" : "+ Add '{value}'").replace('{value}', (vars && vars.value) || '');
        if (vars && vars.err) return k + ':' + vars.err;
        return k;
      },
      tCol: (_k, l) => l || _k,
      tStatus: (v) => (arMode && arStatusMap[v]) ? arStatusMap[v] : v,
    },
    PID: 'PEM-058',
    WS_ID: wsId,
    CAN_EDIT: true,
    Event: function(type, opts) { this.type = type; this.bubbles = Boolean(opts && opts.bubbles); },
    CustomEvent: function(type, opts) { this.type = type; this.detail = opts && opts.detail; },
    state: {
      tab: 'SD',
      editId: null,
      savingRecord: false,
      activeDriveUploads: 0,
      cols: [],
      allTabCols: [],
      dtList: [
        { id: 'SD', code: 'SD', name: 'Shop Drawing Submittal' },
        { id: 'PTW', code: 'PTW', name: 'Permit to Work' },
        { id: 'LTR', code: 'LTR', name: 'Letters' },
      ],
      lists: {
        discipline: ['HVAC', 'Electrical', 'Plumbing'],
        status: ['A - Approved', 'B - Approved as Noted', 'C - Revise & Resubmit'],
        hse_ptw_subtype: ['Hot Work Permit', 'Cold Work Permit'],
        letter_direction: ['Sent', 'Received'],
        correspondence_parties: ['Client', 'Consultant', 'Contractor'],
        letter_status: ['Open', 'Closed'],
      },
    },
    SC: {
      'A - Approved': ['dcfce7', '166534'],
      'B - Approved as Noted': ['dbeafe', '1e40af'],
      'C - Revise & Resubmit': ['fee2e2', '991b1b'],
    },
    apiFetch: async (url, opts) => {
      if (url.startsWith('/api/columns/')) return mockCols;
      if (url.startsWith('/api/doc_types/')) return sandbox._initDtList || [];
      if (url.startsWith('/api/next_doc_no/')) return { next: 'SD-001 REV00' };
      if (url.startsWith('/api/letters/parent-options/')) return { options: [] };
      if (url.startsWith('/api/records/')) {
        savedPayload = JSON.parse(opts.body);
        return { ok: true, id: 'rec-1' };
      }
      return {};
    },
    setRecordSaveState: () => {},
    releaseRecordSave: () => { sandbox.state.savingRecord = false; },
    toast: (msg, lvl) => { if (lvl === 'er' || lvl === 'wa') console.error('TOAST:', lvl, msg); },
    closeModal: () => {},
    loadTab: async () => {},
    bindDirectionalInput: () => {},
    bindSmartTextarea: () => {},
    mountDriveAttachmentsBox: () => {},
    mountDriveAttachmentsReadonlyBox: () => {},
    initSdItemsEditor: () => {},
    initPrItemsEditor: () => {},
    formatItemRefPlainText: (v) => String(v || ''),
    escHtml: (s) => String(s || ''),
    requestAnimationFrame: (fn) => fn(),
    localStorage: { getItem: () => null, setItem: () => {}, removeItem: () => {} },
    sessionStorage: { getItem: () => null, setItem: () => {}, removeItem: () => {} },
    location: { search: '', href: 'http://localhost/app', pathname: '/app' },
    history: { replaceState: () => {}, pushState: () => {} },
    fetch: async () => ({ ok: true, json: async () => ({}) }),
    navigator: { clipboard: { writeText: async () => {} } },
    setTimeout,
    clearTimeout,
  };
  sandbox.window.addEventListener = () => {};
  sandbox.window.localStorage = sandbox.localStorage;
  sandbox.window.location = sandbox.location;
  sandbox.globalThis = sandbox;
  const initLists = sandbox.state.lists;
  const initDtList = sandbox.state.dtList;
  const customApiFetch = sandbox.apiFetch;
  const customLoadTab = sandbox.loadTab;
  const customCloseModal = sandbox.closeModal;
  const customToast = sandbox.toast;
  vm.createContext(sandbox);
  vm.runInContext(jsSource, sandbox);
  sandbox._initLists = initLists;
  sandbox._initDtList = initDtList;
  sandbox._customApiFetch = customApiFetch;
  sandbox._customLoadTab = customLoadTab;
  sandbox._customCloseModal = customCloseModal;
  sandbox._customToast = customToast;
  vm.runInContext(
    'state.lists = _initLists; state.dtList = _initDtList; apiFetch = _customApiFetch; loadTab = _customLoadTab; closeM = _customCloseModal; toast = _customToast; loadRecords = async () => {}; refreshCounts = async () => {}; finalizePendingDriveAttachments = async () => {}; validateDocNo = () => null;',
    sandbox
  );
  return {
    sandbox,
    doc,
    rootForm,
    setTab: (tab) => { sandbox._nextTab = tab; vm.runInContext('state.tab = _nextTab; state.dtList = _initDtList;', sandbox); },
    setMockCols: (c) => { mockCols = c; },
    getSavedPayload: () => savedPayload,
  };
}

(async () => {
  // === 1. Standard EN SD form: no #f-free-*, inline input inside .ms-con, live filter, Enter, Backspace, Blur, Save flush ===
  const env = createEnv(mainJs, 'ENG', false);
  const sdCols = [
    { col_key: 'docNo', label: 'DOC NO', col_type: 'docno' },
    { col_key: 'discipline', label: 'DISCIPLINE', col_type: 'dropdown', list_name: 'discipline' },
    { col_key: 'status', label: 'STATUS', col_type: 'dropdown', list_name: 'status' },
  ];
  env.setTab('SD');
  env.setMockCols(sdCols);
  await env.sandbox.buildForm(null, { suggestedDocNo: 'SD-001 REV00' });

  // Verify #f-free-* is GONE
  assert.strictEqual(env.doc.getElementById('f-free-discipline'), null, '#f-free-discipline must not be rendered');
  assert.strictEqual(env.doc.getElementById('f-free-status'), null, '#f-free-status must not be rendered');

  const discEl = env.doc.getElementById('f-discipline');
  assert(discEl && discEl.classList.contains('ms-con'), '#f-discipline must remain .ms-con');
  const discInp = discEl.querySelector('.ms-inline-input');
  assert(discInp, '.ms-inline-input must exist inside .ms-con');
  assert.strictEqual(discInp.placeholder, 'Select or type...');

  // Click propagation: clicking .ms-con opens .ms-dd, and firing document click on discInp does NOT close .ms-dd
  discEl.onclick({ target: discEl });
  let dd = discEl.querySelector('.ms-dd');
  assert(dd, 'clicking .ms-con should open .ms-dd');
  assert.strictEqual(dd.querySelectorAll('.ms-opt').length, 3, 'all 3 options visible when filter empty');
  env.doc._fireClick(discInp);
  assert(discEl.querySelector('.ms-dd'), 'document click inside .ms-inline-input must NOT close .ms-dd');

  // Live filtering: type "ele" -> matches only Electrical + shows "+ Add 'ele'"
  discInp.value = 'ele';
  discInp.dispatchEvent({ type: 'input', target: discInp });
  dd = discEl.querySelector('.ms-dd');
  const optsAfterFilter = dd.querySelectorAll('.ms-opt');
  assert.strictEqual(optsAfterFilter.length, 2, 'should show 1 matching option (Electrical) + 1 add row');
  assert(optsAfterFilter[0].children[1].textContent === 'Electrical');
  assert(optsAfterFilter[1].classList.contains('ms-opt-add'));
  assert.strictEqual(optsAfterFilter[1].textContent, "+ Add 'ele'");

  // Clicking matching option selects it and clears inline input
  optsAfterFilter[0].onclick({ stopPropagation() {} });
  assert.strictEqual(discEl.dataset.value, 'Electrical');
  assert.strictEqual(discInp.value, '');
  assert.strictEqual(discInp.placeholder, '', 'placeholder should clear when tags exist');

  // Enter commits custom value & prevents case-insensitive duplicate
  discInp.value = 'Fire Fighting';
  discInp.dispatchEvent({ type: 'keydown', key: 'Enter', preventDefault() {}, stopPropagation() {} });
  assert.strictEqual(discEl.dataset.value, 'Electrical, Fire Fighting');
  assert.strictEqual(discInp.value, '');

  // Case-insensitive duplicate via Enter should not add duplicate
  discInp.value = 'fire fighting';
  discInp.dispatchEvent({ type: 'keydown', key: 'Enter', preventDefault() {}, stopPropagation() {} });
  assert.strictEqual(discEl.dataset.value, 'Electrical, Fire Fighting');

  // Backspace when inline input is empty removes last tag
  discInp.dispatchEvent({ type: 'keydown', key: 'Backspace', preventDefault() {} });
  assert.strictEqual(discEl.dataset.value, 'Electrical');

  // Blur with unmatched partial text ("Appr") must discard input and NOT add a custom tag
  discEl.onclick({ target: discEl });
  discInp.value = 'Appr';
  discInp.dispatchEvent({ type: 'blur' });
  assert.strictEqual(discEl.dataset.value, 'Electrical', 'blur must NOT commit unmatched partial text');
  assert.strictEqual(discInp.value, '', 'blur must clear unmatched inline input text');
  assert.strictEqual(discEl.querySelector('.ms-dd'), null, 'blur must close .ms-dd');

  // Blur with exact option match (case-insensitive) commits canonical option and closes .ms-dd
  discEl.onclick({ target: discEl });
  discInp.value = 'plumbing';
  discInp.dispatchEvent({ type: 'blur' });
  assert.strictEqual(discEl.dataset.value, 'Electrical, Plumbing', 'blur must commit exact option match canonically');
  assert.strictEqual(discEl.querySelector('.ms-dd'), null, 'blur must close .ms-dd');

  // Outside-click with unmatched partial text discards input & closes .ms-dd
  discEl.onclick({ target: discEl });
  discInp.value = 'Elec';
  env.doc._fireClick({ id: 'outside' });
  assert.strictEqual(discEl.dataset.value, 'Electrical, Plumbing', 'outside-click must NOT commit unmatched partial text');
  assert.strictEqual(discInp.value, '', 'outside-click must clear unmatched inline input text');
  assert.strictEqual(discEl.querySelector('.ms-dd'), null, 'outside-click must close .ms-dd');

  // Outside-click with exact option match commits canonical option & closes .ms-dd
  discEl.onclick({ target: discEl });
  discInp.value = 'hvac';
  env.doc._fireClick({ id: 'outside' });
  assert.strictEqual(discEl.dataset.value, 'Electrical, Plumbing, HVAC', 'outside-click must commit exact option match');
  assert.strictEqual(discEl.querySelector('.ms-dd'), null, 'outside-click must close .ms-dd');

  // Clicking "+ Add '<value>'" row (.ms-opt-add) still creates a custom tag
  discEl.onclick({ target: discEl });
  discInp.value = 'BMS';
  discInp.dispatchEvent({ type: 'input', target: discInp });
  const addRowOpt = discEl.querySelector('.ms-dd').querySelectorAll('.ms-opt').find(o => o.classList.contains('ms-opt-add'));
  assert(addRowOpt, '+ Add row must appear for unmatched text');
  addRowOpt.onclick({ stopPropagation() {} });
  assert.strictEqual(discEl.dataset.value, 'Electrical, Plumbing, HVAC, BMS');

  // External _update event (used by body-map sync) still updates tags & dataset.value
  discEl.dataset.value = 'HVAC';
  discEl.dispatchEvent(new env.sandbox.Event('_update'));
  assert.strictEqual(discEl.dataset.value, 'HVAC');
  assert.strictEqual(discEl.querySelectorAll('.ms-tag').length, 1);

  // Defensive flush on saveRecord(): unmatched partial text is cleared, exact match is committed
  discInp.value = 'Civ';
  await env.sandbox.saveRecord();
  let payload = env.getSavedPayload();
  assert(payload, 'saveRecord should submit payload');
  assert.strictEqual(payload.discipline, 'HVAC', 'unmatched partial text must NOT be resurrected on save');
  assert.strictEqual(discInp.value, '', 'unmatched inline text must be cleared on save flush');

  discInp.value = 'electrical';
  await env.sandbox.saveRecord();
  payload = env.getSavedPayload();
  assert.strictEqual(payload.discipline, 'HVAC, Electrical', 'exact match in inline input must be flushed on save');

  // L1: Detached-node guard removes stale document click listeners after form rebuild
  const listenerCountBeforeRebuild = env.doc._getDocClickListenerCount();
  assert(listenerCountBeforeRebuild >= 2, 'expected click listeners for mounted .ms-con fields');
  await env.sandbox.buildForm(null, { suggestedDocNo: 'SD-003 REV00' });
  env.doc._fireClick({ id: 'outside' });
  assert.strictEqual(
    env.doc._getDocClickListenerCount(),
    listenerCountBeforeRebuild,
    'detached .ms-con document click listeners must self-remove on next click'
  );

  // === 2. Arabic isStatus mapping: displays Arabic labels, filters by Arabic, stores raw English keys ===
  const envAr = createEnv(mainJs, 'ENG', true);
  envAr.setTab('SD');
  envAr.setMockCols(sdCols);
  await envAr.sandbox.buildForm({ docNo: 'SD-002 REV00', status: 'A - Approved' }, {});
  const stEl = envAr.doc.getElementById('f-status');
  assert(stEl && stEl.classList.contains('ms-con'));
  assert.strictEqual(stEl.dataset.value, 'A - Approved', 'dataset.value must store raw English key');
  const stTags = stEl.querySelectorAll('.ms-tag');
  assert.strictEqual(stTags.length, 1);
  assert.strictEqual(stTags[0].children[0].textContent, 'أ - معتمد', 'tag must render Arabic display label');

  const stInp = stEl.querySelector('.ms-inline-input');
  // Filter by Arabic substring "ملاحظات" -> matches "B - Approved as Noted"
  stInp.value = 'ملاحظات';
  stInp.dispatchEvent({ type: 'input', target: stInp });
  const stDd = stEl.querySelector('.ms-dd');
  const stOpts = stDd.querySelectorAll('.ms-opt');
  assert(stOpts.some(o => !o.classList.contains('ms-opt-add') && o.children[1].textContent === 'ب - معتمد مع ملاحظات'), 'live filter should match Arabic display label');

  // Commit Arabic translated status label via Enter -> must map back to raw English key!
  stInp.value = 'ب - معتمد مع ملاحظات';
  stInp.dispatchEvent({ type: 'keydown', key: 'Enter', preventDefault() {}, stopPropagation() {} });
  assert.strictEqual(stEl.dataset.value, 'A - Approved, B - Approved as Noted', 'Arabic status commit must store raw English key');

  // Blur with unmatched partial Arabic text must discard input and NOT add tag
  stInp.value = 'تعد';
  stInp.dispatchEvent({ type: 'blur' });
  assert.strictEqual(stEl.dataset.value, 'A - Approved, B - Approved as Noted', 'blur must not commit partial Arabic filter text');
  assert.strictEqual(stInp.value, '');

  // Blur with exact Arabic status label must map to canonical English key
  stInp.value = 'ج - تعديل وإعادة تقديم';
  stInp.dispatchEvent({ type: 'blur' });
  assert.strictEqual(stEl.dataset.value, 'A - Approved, B - Approved as Noted, C - Revise & Resubmit', 'blur with exact Arabic status must store canonical English key');

  // === 3. LTR and PTW single-select fields remain untouched ===
  env.setTab('LTR');
  const ltrCols = [
    { col_key: 'docNo', label: 'Letter Ref', col_type: 'docno', visible: true },
    { col_key: 'direction', label: 'Direction', col_type: 'dropdown', list_name: 'letter_direction', visible: true },
    { col_key: 'fromParty', label: 'From', col_type: 'dropdown', list_name: 'correspondence_parties', visible: true },
    { col_key: 'toParty', label: 'To', col_type: 'dropdown', list_name: 'correspondence_parties', visible: true },
  ];
  env.setMockCols(ltrCols);
  await env.sandbox.buildForm(null, { suggestedDocNo: 'LTR-001' });
  const ltrDirEl = env.doc.getElementById('f-direction');
  const ltrFromEl = env.doc.getElementById('f-fromParty');
  const ltrToEl = env.doc.getElementById('f-toParty');
  assert(ltrDirEl && ltrDirEl.tagName === 'SELECT', 'LTR direction must remain <select>');
  assert(ltrFromEl && ltrFromEl.tagName === 'SELECT', 'LTR fromParty must remain <select>');
  assert(ltrToEl && ltrToEl.tagName === 'SELECT', 'LTR toParty must remain <select>');

  const envPtw = createEnv(hseJs, 'HSE', false);
  envPtw.sandbox._initDtList = [{ id: 'PTW', code: 'PTW', name: 'Permit to Work' }];
  envPtw.setTab('PTW');
  const ptwCols = [
    { col_key: 'docNo', label: 'Doc No.', col_type: 'docno', visible: true },
    { col_key: 'legacySubtype', label: 'Permit Type', col_type: 'dropdown', list_name: 'hse_ptw_subtype', visible: true },
  ];
  envPtw.setMockCols(ptwCols);
  await envPtw.sandbox.buildForm(null, { suggestedDocNo: 'PEM058-HWP-001' });
  const ptwSel = envPtw.doc.getElementById('f-legacySubtype');
  assert(ptwSel && ptwSel.tagName === 'SELECT', 'PTW legacySubtype must remain single-select <select>');

  console.log('ALL_COMBOBOX_NODE_TESTS_PASSED');
  process.exit(0);
})().catch(err => {
  console.error(err);
  process.exit(1);
});
"""

        with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as mf, \
             tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as hf, \
             tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tf:
            mf.write(main_js)
            hf.write(hse_js)
            tf.write(node_test)
            main_path, hse_path, test_path = mf.name, hf.name, tf.name

        try:
            proc = subprocess.run(
                ["node", test_path, main_path, hse_path],
                capture_output=True,
                text=True,
                timeout=30,
            )
            self.assertEqual(
                proc.returncode, 0,
                f"Node VM combobox test failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}",
            )
            self.assertIn("ALL_COMBOBOX_NODE_TESTS_PASSED", proc.stdout)
        finally:
            Path(main_path).unlink(missing_ok=True)
            Path(hse_path).unlink(missing_ok=True)
            Path(test_path).unlink(missing_ok=True)


if __name__ == "__main__":
    unittest.main()

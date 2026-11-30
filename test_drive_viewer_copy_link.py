"""Focused verification suite for FEAT-DRIVE-LINK-PERM-COPY-01:
1. Default & override permission resolution (db.resolve_can_view_drive_links + Admin API strict boolean validation).
2. Backend enforcement in /api/drive/view-info/<record_id>/<slot> (strip raw Drive URLs for unauthorized users while keeping proxy preview/download/ZIP intact).
3. UI gating (Document Viewer + Main Register Table Drive Link column) and folder vs. file copy accuracy.
4. Bilingual i18n keys (EN/AR) and `node --check` syntax validation on all rendered inline <script> blocks.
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

import app as app_mod
import db
import html_render
import i18n
from app import app


def _render_test_register(lang="en", editable=True, can_dl=True, can_drive=False, role="editor"):
    user = {
        "username": "dc_tester",
        "role": role,
        "can_download": can_dl,
        "can_view_drive_links": can_drive,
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
    ]
    with patch("html_render.can_edit", return_value=editable), \
         patch("html_render.is_project_admin", return_value=(role in ("admin", "superadmin"))), \
         patch("html_render.get_allowed_doc_type_filter", return_value=None), \
         patch("html_render.db.can_user_download", return_value=can_dl), \
         patch("html_render.db.can_user_view_drive_links", return_value=can_drive), \
         patch("html_render.db.get_doc_types", return_value=dts), \
         patch("html_render.db.get_logo", return_value=None), \
         patch("html_render.db.get_workspaces", return_value=[{"id": "ENG", "name": "Engineering"}]), \
         patch("html_render.db.get_user_workspaces", return_value=[{"id": "ENG", "name": "Engineering", "role": role}]), \
         app.test_request_context(f"/app?p=PEM-058&lang={lang}"):
        return html_render.render_register(user, proj, active_ws_id="ENG", lang=lang)


class TestDriveViewerPermissionAndCopy(unittest.TestCase):

    def test_01_permission_resolution_defaults_and_overrides(self):
        # Superadmin is always True regardless of raw DB value
        self.assertTrue(db.resolve_can_view_drive_links("superadmin", None))
        self.assertTrue(db.resolve_can_view_drive_links("superadmin", False))
        self.assertTrue(db.resolve_can_view_drive_links("superadmin", True))

        # Admin defaults to True when NULL, respects explicit False/True
        self.assertTrue(db.resolve_can_view_drive_links("admin", None))
        self.assertFalse(db.resolve_can_view_drive_links("admin", False))
        self.assertTrue(db.resolve_can_view_drive_links("admin", True))

        # Editor and Viewer default to False when NULL, respect explicit True
        self.assertFalse(db.resolve_can_view_drive_links("editor", None))
        self.assertTrue(db.resolve_can_view_drive_links("editor", True))
        self.assertFalse(db.resolve_can_view_drive_links("viewer", None))
        self.assertTrue(db.resolve_can_view_drive_links("viewer", True))

        # Strict boolean validation in db helpers
        with self.assertRaises(ValueError):
            db.set_user_can_view_drive_links("dc_user", "true")
        with self.assertRaises(ValueError):
            db.set_user_can_view_drive_links("dc_user", 1)
        with self.assertRaises(ValueError):
            db.add_user("dc_user", "secret123", role="editor", can_view_drive_links="yes")

    def test_02_users_api_create_update_and_strict_boolean_validation(self):
        client = app.test_client()
        super_u = {"username": "admin", "role": "superadmin"}
        dc_u = {"username": "dc_eng", "role": "editor", "primary_workspace": "ENG", "can_view_drive_links": None}

        # GET /api/users resolves NULL role defaults
        sample_users = [
            {"username": "admin", "role": "superadmin", "can_view_drive_links": None},
            {"username": "eng_admin", "role": "admin", "can_view_drive_links": None},
            {"username": "dc_default", "role": "editor", "can_view_drive_links": None},
            {"username": "dc_allowed", "role": "editor", "can_view_drive_links": True},
            {"username": "viewer_default", "role": "viewer", "can_view_drive_links": None},
        ]
        with patch.object(app_mod, "current_user", return_value=super_u), \
             patch("auth.current_user", return_value=super_u), \
             patch("blueprints.users.current_user", return_value=super_u), \
             patch("blueprints.users.db.get_users_for_admin", return_value=sample_users), \
             patch("blueprints.users.db.get_all_user_projects", return_value={}):
            resp = client.get("/api/users")
            self.assertEqual(resp.status_code, 200)
            by_name = {u["username"]: u["can_view_drive_links"] for u in resp.get_json()}
            self.assertTrue(by_name["admin"])
            self.assertTrue(by_name["eng_admin"])
            self.assertFalse(by_name["dc_default"])
            self.assertTrue(by_name["dc_allowed"])
            self.assertFalse(by_name["viewer_default"])

        # POST /api/users (action=add) rejects non-boolean can_view_drive_links with HTTP 400
        with patch.object(app_mod, "current_user", return_value=super_u), \
             patch("auth.current_user", return_value=super_u), \
             patch("blueprints.users.current_user", return_value=super_u), \
             patch("blueprints.users.db.get_user", return_value=None):
            for bad_val in ("true", "false", 1, 0, ["true"]):
                resp = client.post("/api/users", json={
                    "action": "add",
                    "username": "new_dc",
                    "password": "password123",
                    "role": "editor",
                    "can_view_drive_links": bad_val,
                })
                self.assertEqual(resp.status_code, 400, f"Expected 400 for bad_val={bad_val!r}")

        # POST /api/users (action=add) passes explicit True for editor and default False when omitted
        with patch.object(app_mod, "current_user", return_value=super_u), \
             patch("auth.current_user", return_value=super_u), \
             patch("blueprints.users.current_user", return_value=super_u), \
             patch("blueprints.users.db.get_user", return_value=None), \
             patch("blueprints.users.db.add_user") as mock_add, \
             patch("blueprints.users.db.log_action"):
            r1 = client.post("/api/users", json={
                "action": "add",
                "username": "dc_yes",
                "password": "password123",
                "role": "editor",
                "can_view_drive_links": True,
            })
            self.assertEqual(r1.status_code, 200)
            self.assertTrue(r1.get_json()["can_view_drive_links"])
            self.assertIs(mock_add.call_args.kwargs["can_view_drive_links"], True)

            r2 = client.post("/api/users", json={
                "action": "add",
                "username": "dc_default_new",
                "password": "password123",
                "role": "editor",
            })
            self.assertEqual(r2.status_code, 200)
            self.assertFalse(r2.get_json()["can_view_drive_links"])
            self.assertIs(mock_add.call_args.kwargs["can_view_drive_links"], False)

        # POST toggle_drive_links_permission & PATCH/PUT /api/users/<username>
        with patch.object(app_mod, "current_user", return_value=super_u), \
             patch("auth.current_user", return_value=super_u), \
             patch("blueprints.users.current_user", return_value=super_u), \
             patch("blueprints.users.db.get_user", return_value=dc_u), \
             patch("blueprints.users.db.set_user_can_view_drive_links") as mock_set, \
             patch("blueprints.users.db.log_action"):
            # Reject non-boolean
            bad_toggle = client.post("/api/users", json={
                "action": "toggle_drive_links_permission",
                "username": "dc_eng",
                "can_view_drive_links": "true",
            })
            self.assertEqual(bad_toggle.status_code, 400)

            bad_patch = client.patch("/api/users/dc_eng", json={"can_view_drive_links": 1})
            self.assertEqual(bad_patch.status_code, 400)

            # Accept strict boolean
            ok_toggle = client.post("/api/users", json={
                "action": "toggle_drive_links_permission",
                "username": "dc_eng",
                "can_view_drive_links": True,
            })
            self.assertEqual(ok_toggle.status_code, 200)
            self.assertTrue(ok_toggle.get_json()["can_view_drive_links"])
            mock_set.assert_called_with("dc_eng", True)

            ok_put = client.put("/api/users/dc_eng", json={"can_view_drive_links": False})
            self.assertEqual(ok_put.status_code, 200)
            self.assertFalse(ok_put.get_json()["can_view_drive_links"])
            mock_set.assert_called_with("dc_eng", False)

    def test_03_backend_viewer_api_enforcement(self):
        client = app.test_client()
        folder_rec = {
            "_id": "rec_folder_1",
            "_project_id": "PEM-058",
            "_dt_id": "DS",
            "docNo": "DS-001",
            "attachments": {
                "submission": {
                    "is_folder": True,
                    "folder_id": "FOLDER_ABC123",
                    "folder_name": "DS-001 Submission",
                    "url": "https://drive.google.com/drive/folders/FOLDER_ABC123",
                }
            },
        }
        fake_files = [
            {"id": "FILE_CHILD_1", "name": "DS-001.pdf", "size": "1024", "mimeType": "application/pdf"},
            {"id": "FILE_CHILD_2", "name": "Schedule.xlsx", "size": "2048", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"},
        ]

        # Case A: Authorized DC editor (can_view_drive_links=True)
        dc_authorized = {"username": "dc_allowed", "role": "editor", "can_view_drive_links": True}
        with patch.object(app_mod, "current_user", return_value=dc_authorized), \
             patch("blueprints.drive_viewer.current_user", return_value=dc_authorized), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer._is_workspace_admin", return_value=False), \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=folder_rec), \
             patch("blueprints.drive_viewer.db.log_action"), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", object())), \
             patch("blueprints.drive_viewer._list_folder", return_value=fake_files):
            resp = client.get("/api/drive/view-info/rec_folder_1/submission")
            self.assertEqual(resp.status_code, 200)
            body = resp.get_json()
            self.assertTrue(body["ok"])
            self.assertTrue(body["can_open_drive"])
            self.assertEqual(body["drive_url"], "https://drive.google.com/drive/folders/FOLDER_ABC123")
            self.assertTrue(body["zip_url"].startswith("/api/drive/folder-zip/"))
            self.assertTrue(body["files"][0]["drive_embed_url"].startswith("https://drive.google.com/file/d/"))

        # Case B: Non-authorized editor (can_view_drive_links=False)
        dc_restricted = {"username": "dc_restricted", "role": "editor", "can_view_drive_links": False}
        with patch.object(app_mod, "current_user", return_value=dc_restricted), \
             patch("blueprints.drive_viewer.current_user", return_value=dc_restricted), \
             patch("blueprints.drive_viewer.can_view_project", return_value=True), \
             patch("blueprints.drive_viewer.can_access_doc_type", return_value=True), \
             patch("blueprints.drive_viewer.can_edit", return_value=True), \
             patch("blueprints.drive_viewer._is_workspace_admin", return_value=False), \
             patch("blueprints.drive_viewer.db.get_record_by_id", return_value=folder_rec), \
             patch("blueprints.drive_viewer.db.log_action"), \
             patch("blueprints.drive_viewer._hooks", return_value=("tok", object())), \
             patch("blueprints.drive_viewer._list_folder", return_value=fake_files):
            resp = client.get("/api/drive/view-info/rec_folder_1/submission")
            self.assertEqual(resp.status_code, 200)
            body = resp.get_json()
            raw_json = json.dumps(body)
            self.assertTrue(body["ok"])
            self.assertFalse(body["can_open_drive"])
            self.assertEqual(body["drive_url"], "")
            self.assertNotIn("drive.google.com", raw_json)
            # Proxy preview, single-file download, and ZIP download remain 100% intact
            self.assertTrue(body["zip_url"].startswith("/api/drive/folder-zip/"))
            self.assertTrue(body["files"][0]["stream_url"].startswith("/api/drive/stream/"))
            self.assertTrue(body["files"][0]["download_url"].startswith("/api/drive/stream/"))
            self.assertTrue(body["files"][1]["office_url"].startswith("/api/drive/office-preview/"))

    def test_04_i18n_keys_css_and_node_syntax_check(self):
        required_keys = [
            "drive.copy_folder_link",
            "drive.copy_drive_link",
            "drive.copy_link_toast",
            "drive.copied_btn",
            "drive.dv_open_pdf",
            "admin.lbl_drive_links",
            "admin.drive_links_on",
            "admin.drive_links_off",
            "admin.drive_links_always",
            "admin.toast_drive_links_enabled",
            "admin.toast_drive_links_disabled",
            "admin.err_drive_links_update",
        ]
        for k in required_keys:
            self.assertIn(k, i18n.TRANSLATIONS["en"], f"Missing EN key: {k}")
            self.assertIn(k, i18n.TRANSLATIONS["ar"], f"Missing AR key: {k}")
            self.assertTrue(i18n.TRANSLATIONS["en"][k].strip())
            self.assertTrue(i18n.TRANSLATIONS["ar"][k].strip())
            self.assertNotIn("undefined", i18n.TRANSLATIONS["en"][k].lower())
            self.assertNotIn("undefined", i18n.TRANSLATIONS["ar"][k].lower())

        self.assertEqual(i18n.t("drive.dv_open_pdf", "en"), "🔗 Open File")
        self.assertEqual(i18n.t("drive.dv_open_pdf", "ar"), "🔗 فتح الملف")
        self.assertEqual(i18n.t("drive.copy_folder_link", "en"), "Copy Folder Link")
        self.assertEqual(i18n.t("drive.copy_folder_link", "ar"), "نسخ رابط الفولدر")
        self.assertEqual(i18n.t("drive.copy_drive_link", "en"), "Copy Drive Link")
        self.assertEqual(i18n.t("drive.copy_drive_link", "ar"), "نسخ رابط درايف")
        self.assertEqual(i18n.t("drive.copy_link_toast", "en"), "Drive link copied to clipboard")
        self.assertEqual(i18n.t("drive.copy_link_toast", "ar"), "تم نسخ رابط جوجل درايف")

        for lang in ("en", "ar"):
            html_on = _render_test_register(lang=lang, can_drive=True)
            html_off = _render_test_register(lang=lang, can_drive=False)
            self.assertIn("const CAN_VIEW_DRIVE_LINKS=true;", html_on)
            self.assertIn("const CAN_VIEW_DRIVE_LINKS=false;", html_off)
            self.assertIn("max-height:92dvh", html_on)
            self.assertIn(".drv-copy-btn{", html_on)
            self.assertIn("body.dark .drv-copy-btn{", html_on)

            scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html_on, re.IGNORECASE)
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

    def test_05_frontend_viewer_and_table_gating_and_folder_vs_file_copy(self):
        html_on = _render_test_register(lang="en", editable=True, can_dl=True, can_drive=True)
        html_off = _render_test_register(lang="en", editable=True, can_dl=True, can_drive=False)

        def _extract_main_script(html):
            scripts = re.findall(r"<script(?:\s+[^>]*)?>([\s\S]*?)</script>", html, re.IGNORECASE)
            return max(scripts, key=len)

        main_js_on = _extract_main_script(html_on)
        main_js_off = _extract_main_script(html_off)

        harness = r"""
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const enDict = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
const jsOn = fs.readFileSync(process.argv[3], 'utf8');
const jsOff = fs.readFileSync(process.argv[4], 'utf8');

function makeEl(tag) {
  const el = {
    tagName: String(tag || 'div').toUpperCase(),
    id: '',
    className: '',
    style: { cssText: '' },
    dataset: {},
    attrs: {},
    children: [],
    listeners: {},
    _text: '',
    _html: '',
    classList: {
      _set: new Set(),
      add(c) { this._set.add(c); },
      remove(c) { this._set.delete(c); },
      contains(c) { return this._set.has(c); }
    },
    setAttribute(k, v) { this.attrs[k] = String(v); },
    getAttribute(k) { return this.attrs[k]; },
    appendChild(ch) { this.children.push(ch); return ch; },
    removeChild(ch) { const i = this.children.indexOf(ch); if (i >= 0) this.children.splice(i, 1); },
    addEventListener(ev, fn) { (this.listeners[ev] = this.listeners[ev] || []).push(fn); },
    focus() {},
    select() {},
    get textContent() { return this._text; },
    set textContent(v) { this._text = String(v || ''); },
    get innerHTML() { return this._html; },
    set innerHTML(v) { this._html = String(v || ''); if (v === '') this.children = []; },
    click(ev) {
      const e = ev || { preventDefault() {}, stopPropagation() { this._stopped = true; } };
      if (typeof this.onclick === 'function') this.onclick(e);
      (this.listeners.click || []).forEach(fn => fn(e));
      return e;
    }
  };
  return el;
}

function runScenario(scriptSrc, canDrive) {
  const byId = {};
  ['dv-foot-left', 'dv-pane', 'dv-side', 'dv-list', 'dv-list-count', 'doc-viewer-modal'].forEach(id => {
    const e = makeEl('div');
    e.id = id;
    byId[id] = e;
  });
  const copied = [];
  const toasts = [];
  const bodyEl = makeEl('body');
  const ctx = {
    console,
    setTimeout: () => 0,
    clearTimeout: () => {},
    setInterval: () => 0,
    clearInterval: () => {},
    encodeURIComponent,
    decodeURIComponent,
    URLSearchParams,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Promise,
    Set,
    Map,
    navigator: {
      userAgent: 'Desktop',
      clipboard: {
        writeText: (txt) => { copied.push(txt); return Promise.resolve(); }
      }
    },
    document: {
      documentElement: { dir: 'ltr' },
      body: bodyEl,
      createElement: (t) => makeEl(t),
      getElementById: (id) => {
        if (!byId[id]) {
          const e = makeEl('div');
          e.id = id;
          byId[id] = e;
        }
        return byId[id];
      },
      querySelector: () => null,
      querySelectorAll: () => [],
      addEventListener: () => {},
      execCommand: () => false,
    },
    window: {
      innerWidth: 1366,
      t: (k, params) => {
        let s = enDict[k] || k;
        if (params) {
          for (const [pk, pv] of Object.entries(params)) {
            s = s.replace('{' + pk + '}', String(pv));
          }
        }
        return s;
      },
      addEventListener: () => {},
    },
    localStorage: { getItem: () => null, setItem: () => {} },
    sessionStorage: { getItem: () => null, setItem: () => {} },
    fetch: () => Promise.resolve({ ok: true, json: () => Promise.resolve({}) }),
    toast: (msg, type) => toasts.push({ msg, type }),
    escHtml: (s) => String(s || ''),
    updBulk: () => {},
    apiFetch: () => Promise.resolve(null),
  };
  ctx.window.document = ctx.document;
  ctx.globalThis = ctx;

  // Evaluate script up to _getReplyStatusTheme + _normalizeRowAttachments so viewer & table helpers are loaded
  const marker = 'function _getReplyStatusTheme(';
  const cutIdx = scriptSrc.indexOf(marker);
  assert(cutIdx > 0, 'Marker not found in script');
  const slice = scriptSrc.slice(0, cutIdx)
    + '\nfunction _getReplyStatusTheme(){return {color:"#166534",bg:"#dcfce7",bd:"#86efac",mixed:false};}'
    + '\nfunction _normalizeRowAttachments(row){const a=(row&&row.attachments)||{};return {submission:a.submission||null,approval:a.approval||null};}';
  const vmCtx = vm.createContext(ctx);
  vm.runInContext(slice, vmCtx);

  assert.strictEqual(vm.runInContext('CAN_VIEW_DRIVE_LINKS', vmCtx), canDrive);
  assert.strictEqual(vm.runInContext('canViewDriveLinksUI()', vmCtx), canDrive);
  const { DV, state } = vm.runInContext('({ DV, state })', vmCtx);

  // 1) Multi-file FOLDER view: verify folder URL is copied (NOT child file URL)
  DV.info = {
    ok: true,
    kind: 'folder',
    slot: 'submission',
    name: 'DS-001 Folder',
    can_download: true,
    can_open_drive: canDrive,
    drive_url: canDrive ? 'https://drive.google.com/drive/folders/FOLDER_XYZ' : '',
    zip_url: '/api/drive/folder-zip/rec1/submission',
    files: [
      { id: 'CHILD_FILE_1', name: 'Drawing1.pdf', size: 1024, preview: 'pdf', stream_url: '/api/drive/stream/rec1/submission/CHILD_FILE_1/Drawing1.pdf', download_url: '/api/drive/stream/rec1/submission/CHILD_FILE_1/Drawing1.pdf?dl=1', drive_embed_url: canDrive ? 'https://drive.google.com/file/d/CHILD_FILE_1/preview' : '' },
      { id: 'CHILD_FILE_2', name: 'Drawing2.pdf', size: 2048, preview: 'pdf', stream_url: '/api/drive/stream/rec1/submission/CHILD_FILE_2/Drawing2.pdf', download_url: '/api/drive/stream/rec1/submission/CHILD_FILE_2/Drawing2.pdf?dl=1', drive_embed_url: canDrive ? 'https://drive.google.com/file/d/CHILD_FILE_2/preview' : '' }
    ]
  };
  vmCtx.dvSelect(1); // Select second child file inside folder

  const footChildren = byId['dv-foot-left'].children;
  const openDriveBtn = footChildren.find(c => c.id === 'dv-open-drive-btn');
  const copyDriveBtn = footChildren.find(c => c.id === 'dv-copy-drive-btn');
  const paneHtml = byId['dv-pane'].innerHTML;

  if (canDrive) {
    assert(openDriveBtn, 'Expected Open in Google Drive button for authorized user');
    assert.strictEqual(openDriveBtn.href, 'https://drive.google.com/drive/folders/FOLDER_XYZ');
    assert(copyDriveBtn, 'Expected Copy Folder Link button for authorized user');
    assert(copyDriveBtn.textContent.includes('Copy Folder Link'), 'Expected Copy Folder Link label, got: ' + copyDriveBtn.textContent);
    assert(paneHtml.includes('id="dv-open-file-btn"'), 'Expected Open File button in preview pane');
    assert(paneHtml.includes('Open File'), 'Expected Open File label');
    copyDriveBtn.click();
    assert.strictEqual(copied[copied.length - 1], 'https://drive.google.com/drive/folders/FOLDER_XYZ');
  } else {
    assert(!openDriveBtn, 'Open in Google Drive must be hidden for unauthorized user');
    assert(!copyDriveBtn, 'Copy Folder Link must be hidden for unauthorized user');
    assert(!paneHtml.includes('id="dv-open-file-btn"'), 'Open File must be hidden for unauthorized user');
    // Download All (ZIP) and Download This File must still be present
    assert(footChildren.some(c => c.href === '/api/drive/folder-zip/rec1/submission'), 'ZIP download must remain');
    assert(footChildren.some(c => c.href && c.href.includes('?dl=1')), 'Single file download must remain');
  }

  // 2) Single FILE view: verify file URL and Copy Drive Link label
  DV.info = {
    ok: true,
    kind: 'file',
    slot: 'submission',
    name: 'Single.pdf',
    can_download: true,
    can_open_drive: canDrive,
    drive_url: canDrive ? 'https://drive.google.com/file/d/SINGLE_999/view' : '',
    zip_url: '',
    files: [
      { id: 'SINGLE_999', name: 'Single.pdf', size: 512, preview: 'pdf', stream_url: '/api/drive/stream/rec2/submission/SINGLE_999/Single.pdf', download_url: '/api/drive/stream/rec2/submission/SINGLE_999/Single.pdf?dl=1', drive_embed_url: '' }
    ]
  };
  vmCtx.dvSelect(0);
  const copyFileBtn = byId['dv-foot-left'].children.find(c => c.id === 'dv-copy-drive-btn');
  if (canDrive) {
    assert(copyFileBtn, 'Expected Copy Drive Link button for single file');
    assert(copyFileBtn.textContent.includes('Copy Drive Link'), 'Expected Copy Drive Link label');
    copyFileBtn.click();
    assert.strictEqual(copied[copied.length - 1], 'https://drive.google.com/file/d/SINGLE_999/view');
  } else {
    assert(!copyFileBtn, 'Copy Drive Link must be hidden for unauthorized user');
  }

  // 3) resolveEntryDriveUrl accuracy for folder vs file
  assert.strictEqual(
    vmCtx.resolveEntryDriveUrl({ is_folder: true, folder_id: 'FLD_1', url: 'https://drive.google.com/drive/folders/FLD_1' }),
    'https://drive.google.com/drive/folders/FLD_1'
  );
  assert.strictEqual(
    vmCtx.resolveEntryDriveUrl({ is_folder: true, folder_id: 'FLD_2' }),
    'https://drive.google.com/drive/folders/FLD_2'
  );
  assert.strictEqual(
    vmCtx.resolveEntryDriveUrl({ file_id: 'FIL_9' }),
    'https://drive.google.com/file/d/FIL_9/view'
  );

  // 4) Main table Drive Link column: verify .drv-copy-btn gating and stopPropagation
  const tbody = makeEl('tbody');
  tbody.id = 'tbody';
  byId['tbody'] = tbody;
  ['pager', 'rec-count', 's-tot', 's-op', 's-cl', 's-ov', 's-ap', 's-rj', 's-ur'].forEach(id => {
    const e = makeEl('div');
    e.id = id;
    byId[id] = e;
  });
  state.tab = 'DS';
  state.dtList = [{ id: 'DS', code: 'DS', name: 'Document Submittal', has_reply_cycle: true }];
  state.cols = [
    { col_key: 'docNo', label: 'Doc No', col_type: 'docno' },
    { col_key: 'fileLocation', label: 'Drive Link', col_type: 'url' }
  ];
  state.allTabCols = state.cols;
  state.filters = {};
  state.recs = [{
    _id: 'rec_tbl_1',
    docNo: 'DS-001',
    status: 'A - Approved',
    attachments: {
      submission: { is_folder: true, folder_id: 'TBL_FLD_1', url: 'https://drive.google.com/drive/folders/TBL_FLD_1' },
      approval: { is_folder: false, file_id: 'TBL_REP_1', url: 'https://drive.google.com/file/d/TBL_REP_1/view' }
    }
  }];
  let viewerOpened = false;
  vmCtx.openDocViewer = () => { viewerOpened = true; };
  vmCtx.renderRows();
  function collectByClass(node, cls, out = []) {
    if (String(node.className || '').split(/\s+/).includes(cls)) out.push(node);
    (node.children || []).forEach(c => collectByClass(c, cls, out));
    return out;
  }
  const viewPills = collectByClass(tbody, 'drv-view-pill');
  const dlBtns = collectByClass(tbody, 'drv-dl-btn');
  const copyBtns = collectByClass(tbody, 'drv-copy-btn');
  assert.strictEqual(viewPills.length, 2, 'Expected 2 View pills (Subm + Reply); s-total=' + byId['s-total'].textContent);
  assert.strictEqual(dlBtns.length, 2, 'Expected 2 Download buttons (Subm + Reply)');
  if (canDrive) {
    assert.strictEqual(copyBtns.length, 2, 'Expected 2 quick-copy buttons for authorized user');
    assert.strictEqual(copyBtns[0].title, 'Copy Folder Link');
    assert.strictEqual(copyBtns[1].title, 'Copy Drive Link');
    const ev = copyBtns[0].click();
    assert.strictEqual(ev._stopped, true, 'Quick-copy click must stopPropagation');
    assert.strictEqual(viewerOpened, false, 'Quick-copy click must NOT open Document Viewer');
    assert.strictEqual(copied[copied.length - 1], 'https://drive.google.com/drive/folders/TBL_FLD_1');
  } else {
    assert.strictEqual(copyBtns.length, 0, 'Quick-copy buttons must be hidden for unauthorized user');
  }
}

runScenario(jsOn, true);
runScenario(jsOff, false);
console.log('ALL_JS_SCENARIOS_OK');
"""
        with tempfile.TemporaryDirectory() as td:
            en_path = Path(td) / "en.json"
            on_path = Path(td) / "on.js"
            off_path = Path(td) / "off.js"
            harness_path = Path(td) / "harness.js"
            en_path.write_text(json.dumps(i18n.TRANSLATIONS["en"]), encoding="utf-8")
            on_path.write_text(main_js_on, encoding="utf-8")
            off_path.write_text(main_js_off, encoding="utf-8")
            harness_path.write_text(harness, encoding="utf-8")
            proc = subprocess.run(
                ["node", str(harness_path), str(en_path), str(on_path), str(off_path)],
                capture_output=True, text=True, timeout=20,
            )
            self.assertEqual(proc.returncode, 0, f"Node harness failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
            self.assertIn("ALL_JS_SCENARIOS_OK", proc.stdout)


if __name__ == "__main__":
    unittest.main()

# DCR Current Project Knowledge

**Repository:** `D:\DCR-dev` (`main` ahead of `D:\DCR` and `origin/main` pending explicit production push authorization)  
**Active Local Branch:** `main`  
**Latest Merged Milestone:** `UX-PERIOD-ACTIVITY-02` (`polish/period-activity-ux-filter` → local `main`, following `FEAT-PERIOD-ACTIVITY-01` & `FIX-PERIOD-ACTIVITY-01`)  
**Release / Deployment Status:** Local `main` in `D:\DCR-dev` is ahead of `origin/main` (awaiting explicit user authorization before pushing to `origin/main`, syncing to `D:\DCR`, and deploying to Railway).

---

## Recent Fix: Drive Folder Routing — Sibling Document Subfolder Disambiguation (`drive_routing.py`)
- **Root Cause & Fix (`drive_routing.py`, `test_drive_routing.py`):** Added `_is_doc_subfolder_name()` and updated `resolve_hierarchical_subfolder()` to exclude document-level serial/revision subfolders from company/party and direction matching, remove `doc_no` tokens from company/party scoring, and support one-level drill-down (`LTR > Sent > <Company>`) while preserving legitimate company/party folder routing across all projects.
- **Verification:** Verified via `python test_drive_routing.py`, `python -m unittest test_drive_auto_provisioning.py`, and `py_compile`.

---

## Completed Milestone: Cross-Workspace Period Activity Report (`حركة الفترة الزمنية`) (`FEAT-PERIOD-ACTIVITY-01`, `FIX-PERIOD-ACTIVITY-01`, `UX-PERIOD-ACTIVITY-02` → `main`)
- **Backend Period Activity Engine & Endpoints (`db.py`, `blueprints/summary.py`, `blueprints/exporting.py`):**
  - Added `db.get_project_period_activity()` to compute unique document activity within a date range across all authorized projects and registers, distinguishing `submitted`, `replied`, and `both` events without double-counting and supporting legacy `DD/MM/YYYY` dates.
  - Added `subtype` extraction and optional `dt_id` (single register) + `q` (case-insensitive substring match across `doc_no`, `title`, `subtype`, `dt_id`, `dt_code`, and `status`) filtering with filtered `summary` and `by_register` counts.
  - Added RBAC-scoped `GET /api/period_activity` and `GET /api/export_period_activity` (`.xlsx` workbook with Summary + Activity Details sheets, `_sanitize_excel_cell()` formula-injection neutralization, and full `dt_id` + `q` export parity).
- **Cross-Workspace UI & Register Shortcut (`html_render.py`, `i18n.py`):**
  - Added `#tab-period-activity` across all workspace dashboards (`ENG`, `OM`, `HSE`, and generic workspaces) with `Last 30 Days` (`pa.last_30_days`) as the default active preset alongside `This Month`, `Last Month`, and `Custom Range`.
  - Suppressed duplicate `.psel-bar` topbar project/discipline/search filters via `_paToggleTopbarFilters()` when `period-activity` is active, and added `#pa-reg-sel` (Register dropdown synced with register pills, refetching with `dt_id`), `#pa-search` (debounced keyword/sub-tab search), and compact `.pa-subtype-badge` labels next to subjects, plus `#btn-period-activity` / `openPeriodActivity()` in project registers.
- **AI Assistant Month & Date-Range Support (`blueprints/ai.py`, `blueprints/ai_tools.py`):**
  - Added Arabic/English month and explicit date-range extraction (`_extract_date_range_from_text()`) with document-code exclusion (`SUB-2024-12-001`, `DWG-2026-11-05`) and modal `"may"` false-positive protection, plus deterministic fallback routing and `get_project_period_activity` / `search_submittals` date filtering (with `10000`-row ceiling when date filters are active and `execute_tool_call()` RBAC argument stripping).
- **Verification:** Verified on local `main` via `test_period_activity.py` (13 tests, including `node --check` in EN/AR) and `test_i18n.py` (38 tests).

---

## Completed Milestone: Enterprise Workspaces Hub UX & Corporate Layout Overhaul (`feat/hub-workspaces-ux-polish`, `369b081`..`6674ab6` → `main`)
- **Copy, Codes & Headline Standardization (`html_render.py`, `i18n.py`):**
  - Shortened Launchpad headline to `Company Workspaces` (EN) / `مساحات عمل الشركة` (AR), keeping `Enterprise Document Control Hub` in the top navigation bar; generalized subtitle (`hub.headline_sub`) and standardized EN/AR card descriptions and trailing punctuation (`ENG`, `OM`, `FIN`, `TND`).
  - Normalized department codes (`PROC.` → `PROC`, `TEND.` → `TEND`), stripped duplicate `(O&M)` and `(HSE)` suffixes from Launchpad card titles for uniform single-line alignment, and unified secondary KPI labels across all 8 cards to `Records` (`السجلات`).
- **Operational Status, Executive Summary & Accessibility (`html_render.py`, `i18n.py`):**
  - Decoupled Legend authorization (`Authorized Workspace` / `قسم مصرّح به`) from operational status (`● Active` / `● نشط` for populated workspaces vs. muted `● Ready` / `● جاهز` for `0`-record authorized workspaces), while preserving `Restricted` / `🔒 Locked` states.
  - Added dynamic `#hub-summary-pill` (`8 Workspaces • N Total Records` with `.bidi-ltr` numbers) and `Primary` badge tooltip (`Default primary workspace` / `مساحة العمل الرئيسية الافتراضية`).
- **Corporate Navy Hover, Card Alignment & Dark Mode Contrast (`html_render.py`):**
  - Unified `Enter Workspace` `:hover` and `:focus-visible` states to Corporate Navy across all 8 authorized cards over a neutral resting surface (`#f1f5f9` Light / `rgba(255, 255, 255, 0.05)` Dark), added `tabindex="0"` + `Enter`/`Space` card activation, anchored `.hc-footer` (`margin-top: auto`) with `min-height: 276px` desktop cards and `1px` `border-inline-start` KPI dividers, and boosted Dark Mode contrast for `.hc-code`, `.legend-dim`, and `--footer-text`.
- **Verification:** Verified on `main` via `test_hub_ux_polish.py`, `test_i18n.py`, and `test_dept_metadata_persistence.py`.

---

## Completed Milestone: DCR-IP-02 — Attribution & System Information Standardization (`chore/ip-attribution-standardization`, `5b9d830` & `5cf8d56` → `d57708d`, pending Railway release)
- **Dynamic Version Rendering (`app.py`, `html_render.py`, `i18n.py`):**
  - Kept `APP_VERSION = "2.4.9"` (`BUILD_ID = "20261111-security-hardening"`) in `app.py` as the single source of truth and exposed it via `set_app_version()` / `get_app_version()` without circular imports.
  - Replaced hardcoded `v2` on Login Page and `v1.0.0` in `about.release_badge` with dynamic `v2.4.9` (`v2.4.9 — Enterprise Release` EN / `v2.4.9 — الإصدار المؤسسي` AR).
- **Standardized Attribution & Footers (`html_render.py`, `i18n.py`):**
  - Standardized EN/AR footer attribution (`Designed & Developed by Mohamed Metwaly` / `تصميم وتطوير: محمد متولي`) across Login Page, Main Hub right footer (preserving left corporate footer), `_global_footer_html` (including ENG, HSE, and Generic Workspace dashboards), and Register status bar `#sbar-center`.
- **About System Modal & Spacing Polish (`html_render.py`, `i18n.py`, `print_transcript.py`):**
  - Updated `about.purpose_body` (8-department enterprise scope) and `about.tech_frontend_val` (`Vanilla JavaScript, CSS & Chart.js`), and split credits into **Original Concept & Development** (`Mohamed Metwaly`) and **Corporate Adoption & Operations** (`Gas Chill — A Valmore Holding Company`).
  - Tightened `#about-modal` spacing (`max-width: 620px`) for zero desktop vertical scrollbars while preserving responsive mobile scrolling and LTR/RTL parity; replaced hardcoded local path in `print_transcript.py` with CLI/env fallback.

---

## Completed Milestone: Admin Panel 3-Tab UX Overhaul (`feat/admin-panel-ux-overhaul`, `3c9051f` & `4e3dec8` → `5e52fb9`, pending Railway release)
- **3-Tab Architecture (`html_render.py`, `i18n.py`):**
  - Reorganized the Admin Modal into 3 clean tabs: **Users & Access Control** (`#admin-view-users`), **Departments & Workspaces** (`#admin-view-depts`), and **Drive & Tools** (`#admin-view-tools`).
  - Consolidated the Users toolbar into a single compact row, added a sticky `thead` (`.user-tbl-scroll`) and stable `#admin-user-count` header counter (`updateAdminHeaderCount()`), and converted the `+ Add New User` form (`#admin-add-card`) into a responsive 2-column grid (`.add-user-grid`).
  - Moved the single Master Google Drive Root Folder card and Global Sequence Gap Audit tool into **Drive & Tools** while preserving all existing IDs and handlers.
- **Compact User Rows, Departments Table & Sub-Modals (`html_render.py`, `i18n.py`):**
  - Clarified `Department` and `Role` columns, compacted row actions into uniform single-row pills/icon toggles, fixed `.dept-tbl` first-column bottom border alignment and horizontal overflow, and unified Departments tab accent colors (`var(--pr)` / `.btn-pr` / `.dept-icon-pill.active`).
  - Polished the Permissions modal header, added quick department filter pills (`#perm-dept-filter`) and full `Super Admin` department scope, and eliminated all hardcoded mixed EN/AR strings in `i18n.py` and sub-modals.
- **Verification:** Verified on `main` via `py_compile`, `test_admin_panel_ux.py` (9 tests, including `node --check` in EN/AR), `test_i18n.py` (38 tests), `test_audit_log_search_rbac.py` (16 tests), and `test_drive_master_root.py` (11 tests).

---

## Completed Milestone: Drive Exact Filenames & Hardened RBAC Bulk-ZIP Download (deployed at `2b99789`)
- **Drive Filename Preservation:** Preserved real Google Drive folder/file names with RFC-5987 UTF-8 `Content-Disposition` encoding and automatic `.pdf` export for Google Workspace native files.
- **Hardened RBAC `POST /api/drive/bulk-zip`:** Enforced workspace/project/doc-type RBAC checks and added Submit / Reply / NOC scope selector support.

---

## Completed Milestone: Audit Log UI Polish & Terminal Anti-Hang Rule (deployed at `2b99789`)
- **Audit Log UI Polish:** Implemented full-width filter bar, sticky `TIME` table header, and bottom AI FAB clearance across audit views.
- **`AGENTS.md` Terminal Anti-Hang Rule:** Added workspace rule requiring standalone foreground test execution (no `;`-chained test suites) and active background-task polling.

---

## Completed Milestone: Audit Log Search, RBAC Hardening & Coverage (`feat/audit-log-search-and-coverage`, `292a3cf` → `bdafdd1`)
- **RBAC Scoping, Server-Side Search & Pagination (`db.py`, `app.py`, `html_render.py`, `i18n.py`):**
  - Enforced fail-closed workspace-admin RBAC scoping in `GET /api/audit` (`OR`-rule across department projects and department user events).
  - Added server-side `q` search (with shared `_AUDIT_SEARCH_EXPR`, `ESCAPE '\'` LIKE wildcard escaping, and `pg_trgm` `idx_audit_search_trgm_v2`), `date_from`/`date_to` inclusive bounds, `total`/`has_more` range pagination, and EN/AR UI parity across `#tab-audit`, `#tab-om-audit`, and `#tab-hse-audit`.
- **High-Frequency Action Coverage & Anti-Flood Dedup (`db.py`, `app.py`, `blueprints/drive_viewer.py`, `blueprints/projects.py`, `blueprints/records.py`, `html_render.py`):**
  - Added audit coverage for `FILE_VIEW`, `FILE_DOWNLOAD`, `DRIVE_LINK_COPY`, `DRIVE_OPEN_EXTERNAL`, `PROJECT_CREATE`/`PROJECT_EDIT`/`PROJECT_DELETE`, `PR_ITEMS_SAVE`, `PR_DOCX_IMPORT`, and `DRIVE_SYNC`.
  - Added 6s thread-safe bounded TTL deduplication in `db.py`, inline mid-file `Range` chunk suppression in `drive_viewer.py` (`api_stream()`), and `_emitAuditBeacon` (`navigator.sendBeacon` + `fetch keepalive`).
- **Verification:** Verified by `test_audit_log_search_rbac.py`, `test_audit_log_coverage.py`, `test_drive_viewer_copy_link.py`, `test_drive_submit_reply_isolation.py`, `test_i18n.py`, and `py_compile`.

---

## Completed Milestone: Direct Drive Links Permission & Copy (`feat/drive-link-permission-and-copy`, `1d7129e` → `0222b76`)
- **Per-User Permission & Admin UI (`db.py`, `blueprints/users.py`, `app.py`, `html_render.py`, `i18n.py`):**
  - Added non-destructive `users.can_view_drive_links BOOLEAN` column and `resolve_can_view_drive_links()` (`superadmin` always `True`, `admin` defaults `True`, `editor`/`viewer` default `False` with Admin/Superadmin per-user override in Add/Edit User & Users table).
- **Backend URL Stripping (`blueprints/drive_viewer.py`):**
  - Stripped raw Google Drive URLs (`drive_url`, `drive_embed_url`, `fallback_url`) for non-authorized users while preserving in-app preview (`stream_url`/`office_url`), `Download`, and `Download All (ZIP)`.
- **Viewer Layout & Quick-Copy UX (`html_render.py`, `i18n.py`):**
  - Implemented viewport-safe `#doc-viewer-modal` flex layout (`max-height: 92vh/92dvh`), one-click `Copy Folder Link` / `Copy Drive Link` and `Open File` in Document Viewer, and compact `.drv-copy-btn` quick-copy button in the main register table `Drive Link` column (all gated to `CAN_VIEW_DRIVE_LINKS`).
- **Verification:** Verified by `test_drive_viewer_copy_link.py`, `test_ds_item_table_and_drive_buttons.py`, `test_drive_submit_reply_isolation.py`, `test_i18n.py`, and `py_compile`.

---

## Completed Milestone: Add / Edit Document Modal UX Upgrade (`feat/add-modal-layout-polish`, `af6d165` → `fc0f3c5`)
- **Phase 1 — Layout & Adaptive Grid (`html_render.py`):**
  - Routed `subtype` / `legacySubtype` into `Core Register Fields` and introduced adaptive `.form-section-grid` rules (`.cols-2`, single-field full-width expansion, and orphan `span-2` promotion) while preserving `PR`, `LTR`, `NOC`, and `PTW` layouts.
- **Phase 2 — Inline Tag Combobox (`html_render.py`, `i18n.py`):**
  - Replaced `#f-free-*` inputs with a compact inline tag combobox inside `.ms-con` featuring live EN/AR filtering, explicit `Enter`/`+ Add` custom creation, exact-match-only blur/outside-click commit, canonical English status keys, self-cleaning document listeners, and readonly/RTL/Dark/mobile parity.
- **Phase 3 — Smart Paste & Save & Add Another (`html_render.py`, `i18n.py`):**
  - Added Smart Paste for Excel/Word multiline and tab-separated rows in `.sd-table`, and Add-mode-only `Save & Add Another` (`#rec-save-add-btn`) with sticky classification context, isolated post-save error handling, and automatic next `Doc No.` generation.
- **Verification & Review:** Hardened with review fixes `M1`/`M2`/`L1`; verified by `test_add_modal_layout_polish.py`, `test_add_modal_combobox.py`, `test_add_modal_productivity.py`, `test_ds_item_table_and_drive_buttons.py`, `test_ptw_subtypes_structure.py`, `test_i18n.py`, and `py_compile`.

---

## Completed Milestone: Department Metadata Persistence Across Deployments (`fix/persist-all-departments-on-deploy`, `f7ed0fa`)
- **Non-Destructive Startup Seeding (`db.py`):**
  - Replaced destructive `ON CONFLICT (id) DO UPDATE` and post-seed `UPDATE` statements in `_ensure_workspaces()` with `INSERT INTO workspaces (...) SELECT ... WHERE NOT EXISTS (SELECT 1 FROM workspaces WHERE UPPER(id) = UPPER(%s) OR UPPER(code) = UPPER(%s) OR LOWER(name) = LOWER(%s)) ON CONFLICT (id) DO NOTHING` across all 8 default departments (`ENG`, `OM`, `HR`, `FIN`, `PROC`, `WH`, `HSE`, `TND`), preserving all admin-edited metadata (`code`, `name`, `name_ar`, `description`, `icon`, `sort_order`, `is_active`) across restarts/deployments without duplicating legacy rows.
  - Added `COALESCE(w.description, '') as description` to `get_user_workspaces()` so non-superadmin users receive persisted department descriptions in the workspace switcher.
- **UI Rendering, Escaping & Active/Inactive Guards (`html_render.py`, `blueprints/users.py`, `i18n.py`):**
  - Preserved `'📁'` icons and added `_html_escape()` on Launchpad department fields (`render_launchpad()`), removed `(HSE)`/`(O&M)` suffix mutations in `getWsMeta()`, and resolved/escaped `deptName` in Admin CSV export (`String(deptName || '').replace(/"/g, '""')`).
  - Added superadmin active/inactive department toggle (`toggleDepartmentActive` with localized EN/AR confirmation and clean error/null handling) and strict boolean `is_active` validation (`blueprints/users.py`), with backend (`400`) and UI guards protecting `ENG` and the last remaining active workspace.
- **Verification:** Verified by `test_dept_metadata_persistence.py` (9 tests), `test_i18n.py` (38 tests), `py_compile`, and `node --check`.

---

## Completed Milestone: DS/SD/ABD Item Ref Multi-Row Table & Drive Download Button Separation (`fix/ds-item-table-and-drive-buttons`, `18c817e`)
- **Unified Multi-Row `Item Ref. / DWG No.` Table (`html_render.py`, `i18n.py`):**
  - Standardized the multi-row `Item Ref. / DWG No.` + `Status` editor table across `DS`, `SD`, and `ABD` (and custom drawing/submittal tabs) in both `Add` and `Edit` modals, including sub-tab contexts and read-only (`CAN_EDIT=false`) gating.
  - Added backward-compatible legacy string parsing (`normalizeItemRefRowsForEditor`) supporting plain strings, newline/semicolon/comma-delimited lists, parenthesized trailing statuses, and JSON arrays/objects without data loss.
- **Separated Drive `Download` Button (`html_render.py`, `i18n.py`):**
  - Split the inline download icon out of the `Subm`/`Reply` `View` pill into a standalone `.drv-dl-btn` sibling next to `.drv-view-pill` in the `Drive Link` column, preserving `CAN_DOWNLOAD` gating, folder-ZIP vs. file stream URLs, dark/light theme styling, and EN/AR tooltips.
- **Verification & Review:** `REV-UI-DS-TABLE-AND-DRIVE-BUTTONS-01` (`PASS`), verified by `test_ds_item_table_and_drive_buttons.py`.

---

## Completed Milestone: Zero-Touch Google Drive Overhaul (`fix/drive-submit-reply-isolation`, `a5dc4a4`)
- **Phases & Commits:**
  - `DRIVE-FIX-01` (`c542841`): Isolated `Submit` and `Replied` attachment slots and scoped sync updates by project.
  - `DRIVE-UX-02` (`a9db0e8`): Added real byte-level upload progress, transfer stages, and folder byte counters.
  - `DRIVE-AUTO-03` (`4f2fe83`): Standardized `Submit`/`Replied` routing and auto-provisioned workspace/tab/subtab Drive folders.
  - `DRIVE-ARCHIVE-04` (`f9522ea`): Added `_DCR_Deleted` archive folder and 3-mode attachment removal flow.
  - `DRIVE-MASTER-ROOT-05` (`44a87d1`): Added global Master Drive Root (`GET/POST /api/admin/drive-master-root`, `POST /api/admin/init-all-drive-folders`) with zero-touch department and project folder provisioning, preserving legacy manual `drive_folder_id` projects.
- **Independent Reviews:** `DRIVE-REV-01`, `DRIVE-REV-02`, and `DRIVE-REV-03` (all `PASS`).

---

## Completed Branding Fix: Restore Original GCL Swirl Logo (`fix/restore-gcl-swirl-logo`)
- Restored `static/favicon.ico` (`316,265` bytes, multi-size transparent RGBA `GCL_Logo_2019_Transparent_Swirl_icoconvert.ico` from `4ff6449`).
- Regenerated transparent RGBA PNG icons (`static/apple-touch-icon.png` `180x180`, `static/icon-192.png` `192x192`, `static/icon-512.png` `512x512`) from the `256x256` ICO frame with ~6% transparent padding.
- Added `?v=gcl2019` cache-busting query parameters across `html_render.py` (`_head_icon_tags()`, `printHseQrLabel()`), `templates/executive_summary.html`, and `static/manifest.json`.

---

## Completed Milestone: HSE Sub-Tabs & PTW Modularization (`feat/ptw-subtypes-structure`)

### 1. PTW Permit Subtypes (`HWP`–`RGP`) & Legacy Preservation
- Standardized the 8 active `PTW` (`hse_ptw_subtype`) permit types and default `Doc No.` codes in `hse_defaults.py` / `db.py`:
  - `Hot Work Permit` (`HWP`)
  - `Cold Work Permit` (`CWP`)
  - `Work at Height Permit` (`WAH`)
  - `Confined Space Permit` (`CSP`)
  - `Excavation Permit` (`EXP`)
  - `Electrical / Isolation Permit` (`EIP`)
  - `Lifting Operations Permit` (`LOP`)
  - `Radiography Permit` (`RGP`)
- Single-select `<select id="f-legacySubtype">` enforcement in the record modal (replacing legacy multi-select checkboxes), plus fix for the `remarks` (`ملاحظات`) `undefined` placeholder.
- Existing `Doc No.` values and Google Drive file links on legacy `PTW` records are preserved untouched.

### 2. Independent Per-Subtype `Doc No.` Auto-Numbering
- Added per-subtype `Doc No.` sequence generation in `hse_defaults.py` and `GET /api/next_doc_no/<pid>/<dt_id>?subtype=...` in `app.py` (e.g., `PEM058-HWP-001`, `PEM058-CWP-001`), using configurable per-subtype codes stored in `dropdown_lists.meta`.

### 3. Google Drive Subfolder Routing (`PTW/<Subtype>/`)
- Updated `drive_routing.py` (`resolve_upload_destination`) and `blueprints/drive_uploads.py` (`api_create_upload_session`) so `PTW` uploads route into `<Project HSE Root>/PTW/<Full Subtype Name>/` (or `<Project HSE Root>/PTW/` when no subtype is selected), auto-creating/reusing subtype subfolders without `Submit`/`Replied` wrappers.

### 4. Generalized Sub-Tab Strip, Inline Creation & Auto-Wiring
- Generalized `#ptw-subtabs` in `html_render.py` across all document types that have subtype lists (`PTW`, `OBS`, `INC`, `SVP`, `FEI`, and custom `*_subtype` lists).
- Added inline circular `+` sub-tab creation button (`#ptw-subtab-add-btn`) and localized `#add-subtype-modal` (with `Doc No.` code input for `PTW`).
- Added toolbar `+ Sub-Tab` / `+ تابة فرعية` button (`#btn-add-subtab`) for document types with zero subtypes configured; `POST /api/lists/<pid>` auto-wires the `legacySubtype` column in `columns_config` via `db.ensure_doc_type_subtype_column`.

### 5. Sub-Tab Right-Click Context Menu
- Added `#subtab-ctx-menu` in `html_render.py` on subtype pills (excluding `All` and `+`) for editors (`CAN_EDIT`), matching main document-type tabs (`#tabctx`) with EN/AR localization in `i18n.py`:
  - **Edit Sub-Tab Settings** (`PATCH /api/lists/<pid>`, preserving active filter on rename)
  - **Move Left / Move Right** (RTL/LTR-aware visual ordering, persisted via `POST /api/lists/<pid>/reorder`)
  - **Delete Sub-Tab** (`DELETE /api/lists/<pid>`, removing only from `dropdown_lists` without deleting or altering `records`)

### 6. Security & Validation Hardening (`M1–M3`, `L1`)
- **M1 (`db.py`):** Guarded legacy `"Maintenance Work"` removal in `_sync_all_hse_ptw_subtypes()` with persistent `app_settings` marker `ptw_maintenance_work_cleanup_v1` so it runs once and never deletes admin-readded items on subsequent restarts.
- **M2 (`blueprints/lists.py`):** Before auto-wiring `legacySubtype` on `POST /api/lists/<pid>`, verified `dt_id` exists (`404`), `can_access_doc_type` is authorized (`403`), and `list_name` matches the document type's expected subtype list pattern (`400`).
- **M3 (`db.py`, `blueprints/lists.py`):** Enforced server-side subtype name validation (non-empty, `<= 80` chars, case-insensitive uniqueness on add/rename) and `PTW` code validation (`[A-Z0-9]{2,8}`, `400` on explicit duplicate code, auto-disambiguation for colliding fallback codes).
- **L1 (`drive_routing.py`, `blueprints/drive_uploads.py`):** Added `sanitize_drive_folder_segment()` to strip NUL/control characters, `..` traversal sequences, and slashes (`/`, `\`) and cap Drive subfolder names at `80` characters.

# Google Sheets Live-Sync Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Enable opening a Google Sheets link directly in Đối chiếu Excel · PDF, viewing/comparing it alongside PDF (including floating PageOverlay), and editing cell contents with two-way real-time sync while keeping local Excel mode intact.

**Architecture:** All Google OAuth 2.0 loopback authentication, token persistence, and Google Sheets API v4 HTTP calls live in the Rust Tauri backend (`src-tauri/src/gsheet_model.rs`, `google_auth.rs`, `google_sheets.rs`) so the WebView CSP remains tight and tokens never touch `localStorage`. On the frontend, `GoogleSheetClient` (`src/lib/gsheet-client.js`) implements the same workbook contract as `WorkbookClient`, pushing only edited cells immediately via `values.batchUpdate` and polling remote changes every 4 seconds without overwriting in-flight or actively edited cells.

**Tech Stack:** Rust (Tauri 2, `reqwest` + `rustls-tls`, `serde_json`, `sha2`, `base64`, `url`), Svelte 5, Vite 7, Node built-in test runner (`node --test`).

**Spec:** [docs/superpowers/specs/2026-12-09-google-sheets-live-sync-design.md](../specs/2026-12-09-google-sheets-live-sync-design.md)

## Global Constraints

- Windows 10/11 x64 desktop app (Tauri 2 + Rust + Svelte 5); no intermediary web server.
- Local `.xlsx`/`.xlsm` mode, security guards (`workbook_io::save`, `verify_package`), and tight WebView CSP (`connect-src 'self' ipc: ...`) must remain intact.
- Grid bounds remain `MAX_ROWS = 100_000`, `MAX_COLS = 512`, `LIMIT = 50_000` cells per edit operation.
- Google Sheets mode locks formatting, row insert/delete, column/row resize, and sheet tab structure mutations; only cell value edits (grid + PageOverlay), sheet switching, search/replace, and marks are enabled.
- `node scripts/check-source.mjs` must pass (all relative imports in `src/`, `tests/`, `scripts/` must resolve to exact filenames).
- Pure Rust unit tests must run under `cargo test --manifest-path src-tauri/Cargo.toml --no-default-features --lib` without requiring the `desktop` feature.

## Review Focus

1. **Sheet titles containing single quotes, spaces, or Vietnamese diacritics** (e.g., `Hồ sơ '2026' A&B`) — A1 range construction must escape `'` as `''` and wrap in single quotes (`'Hồ sơ ''2026'' A&B'!B2`) so Google Sheets API does not reject edits or reads.
2. **Concurrent edit on the cell the user is actively typing in or just submitted** — 4-second inbound polling must skip both `editingAt` and any `inFlight` cell addresses so typed text is never clobbered mid-edit.
3. **Permission denied (`403`) vs transient network error during live write** — a `403` (view-only sheet or protected range) must immediately revert the optimistic local cell and explain why; a network/5xx error must keep the edit queued and expose a Retry action (`retryFailed()`).
4. **Google Cloud OAuth JSON paste formats & expired/revoked tokens** — config parser must accept the raw downloaded Desktop client JSON (`{ "installed": { "client_id", "client_secret" } }`) as well as direct fields; `invalid_grant` on refresh must clear the stale token cleanly and prompt re-login.
5. **Overlay literal text starting with `=` or `'` on Google Sheets** — `ExcelPane.editOverlayCell` escapes leading `=` or `'` with a leading `'`; sending via `USER_ENTERED` preserves literal text cleanly, and undo/redo must round-trip raw formulas vs literal strings accurately.

---

## File Structure Map

- **Create:** `src-tauri/src/gsheet_model.rs` — Pure Rust URL parser, A1 range formatter, Google Sheets API JSON-to-grid mappers, and unit tests.
- **Create:** `src-tauri/src/google_auth.rs` — OAuth 2.0 Desktop PKCE loopback login, config/token atomic persistence in `app_data_dir()`, token auto-refresh, and unit tests.
- **Create:** `src-tauri/src/google_sheets.rs` — `reqwest` Google Sheets API v4 client (`open`, `read_sheet`, `poll_sheet`, `update_cells`) with 401 refresh-retry and Vietnamese error mapping.
- **Modify:** `src-tauri/Cargo.toml`, `src-tauri/src/lib.rs`, `src-tauri/src/desktop.rs` — Register dependencies, modules, managed `GoogleAuthManager` + `GoogleSheetsApi` state, and Tauri IPC commands.
- **Create:** `src/lib/gsheet-url.js` — Pure JS Google Sheet URL parser and recent-links storage helper (max 5).
- **Create:** `src/lib/gsheet-api.js` — Thin Tauri IPC wrappers for Google auth and Sheets commands.
- **Create:** `src/lib/gsheet-client.js` — `GoogleSheetClient` implementing the `WorkbookClient` interface with optimistic edits, sequential write queue, conflict-safe 4s polling, retry, and session undo/redo.
- **Create:** `src/lib/GoogleSheetDialog.svelte` — Modal dialog for Google sign-in, one-time OAuth JSON config, URL paste, and 5 recent links.
- **Modify:** `src/lib/ExcelPane.svelte` — Support `loadGoogleSheet(...)`, `info.liveSync` UI locks, live polling cell patching without resetting scroll/selection, and `getEditingCell` hook.
- **Modify:** `src/App.svelte` — Add **Mở Google Sheet…** button, live sync status indicator + Retry button, `Ctrl+S` sync/retry, `F5` reload, and close/leave guard for pending live writes.
- **Create:** `tests/gsheet-client.test.mjs`, `tests/gsheet-ui.test.mjs` — Comprehensive unit and UI-contract tests.
- **Modify:** `tests/desktop-package.test.mjs` — Retain native Excel security & CSP checks while permitting the new Rust-side Google Sheets integration.
- **Create:** `HUONG_DAN_GOOGLE_SHEET.txt` and **Modify:** `README.md` — Step-by-step Vietnamese setup guide.

---

### Task 1: Pure Rust Google Sheets URL Parser, A1 Formatter & Grid Mapper

**Files:**
- Create: `src-tauri/src/gsheet_model.rs`
- Modify: `src-tauri/src/lib.rs`

**Interfaces:**
- Consumes: `serde`, `serde_json` (already in `Cargo.toml`).
- Produces (exported from `crate::gsheet_model`):
  - `pub struct ParsedSheetLink { pub spreadsheet_id: String, pub gid: Option<i64> }`
  - `pub struct SheetTabInfo { pub id: String, pub name: String, pub color: String }`
  - `pub struct GSheetInfo { pub spreadsheet_id: String, pub name: String, pub active: String, pub read_only: bool, pub struct_locked: bool, pub live_sync: bool, pub sheets: Vec<SheetTabInfo> }`
  - `pub struct GSheetCell { pub raw: String, pub text: String, pub style: GSheetCellStyle }`
  - `pub struct GSheetData { pub id: String, pub name: String, pub max_row: u32, pub max_col: u32, pub cells: HashMap<String, GSheetCell>, pub widths: HashMap<u32, u32>, pub heights: HashMap<u32, u32>, pub merges: Vec<String>, pub protected: bool, pub color: String, pub truncated: bool }`
  - `pub struct PollCell { pub raw: String, pub text: String }`
  - `pub struct CellUpdate { pub r: u32, pub c: u32, pub value: String }`
  - `pub fn parse_sheet_url(input: &str) -> Result<ParsedSheetLink, String>`
  - `pub fn col_to_letters(col: u32) -> String`
  - `pub fn a1_cell(r: u32, c: u32) -> String`
  - `pub fn a1_sheet_cell(sheet_title: &str, r: u32, c: u32) -> String`
  - `pub fn quote_sheet_title(sheet_title: &str) -> String`
  - `pub fn map_spreadsheet_info(json: &serde_json::Value, requested_gid: Option<i64>) -> Result<GSheetInfo, String>`
  - `pub fn map_grid_sheet(json: &serde_json::Value, sheet_id: &str) -> Result<GSheetData, String>`
  - `pub fn map_poll_values(formulas: &[Vec<serde_json::Value>], formatted: &[Vec<serde_json::Value>]) -> HashMap<String, PollCell>`

- [ ] **Step 1: Create `src-tauri/src/gsheet_model.rs` with unit tests first**

Write unit tests in `#[cfg(test)] mod tests` asserting:
1. `parse_sheet_url`:
   - `https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit#gid=98765` → `spreadsheet_id = "1AbC_dEf-1234567890"`, `gid = Some(98765)`
   - `https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit?usp=sharing&gid=42#gid=42` → `gid = Some(42)`
   - `1AbC_dEf-1234567890` (raw ID, >= 15 valid chars) → `gid = None`
   - `https://example.com/sheet` and `""` → `Err(...)`
2. `a1_sheet_cell`:
   - `("Sheet1", 1, 1)` → `"'Sheet1'!A1"`
   - `("Hồ sơ '2026' A&B", 12, 28)` → `"'Hồ sơ ''2026'' A&B'!AB12"`
3. `map_spreadsheet_info`:
   - Filters out `properties.hidden == true`, selects sheet matching `requested_gid` (or falls back to first visible), converts `tabColorStyle.rgbColor` to `#RRGGBB`, sets `live_sync = true`, `struct_locked = true`.
4. `map_grid_sheet`:
   - Maps `userEnteredValue` (stringValue, numberValue, boolValue, formulaValue) to `raw` and `formattedValue` to `text`.
   - Maps `effectiveFormat` (bold, italic, underline, fontFamily, fontSize, horizontalAlignment, verticalAlignment, wrapStrategy, textFormat.foregroundColorStyle, backgroundColorStyle) to `GSheetCellStyle`.
   - Maps `merges` (`startRowIndex`/`endRowIndex`/`startColumnIndex`/`endColumnIndex` 0-based exclusive) to A1 range strings like `"A1:C2"`.
   - Maps `columnMetadata.pixelSize` / `rowMetadata.pixelSize` to 1-based `widths` / `heights`.
   - Clamps dimensions to `MAX_ROWS = 100_000`, `MAX_COLS = 512` and sets `truncated = true` if exceeded.
5. `map_poll_values`:
   - Pairs `FORMULA` and `FORMATTED_VALUE` 2D arrays into 1-based A1 map, omitting completely empty cells.

- [ ] **Step 2: Register `mod gsheet_model;` in `src-tauri/src/lib.rs` and implement the functions in `src-tauri/src/gsheet_model.rs`**

Implement all exported structs (with `#[derive(Serialize, Deserialize)]` and `#[serde(rename_all = "camelCase")]` matching `ExcelPane.svelte`'s expected JS property names) and functions cleanly.

- [ ] **Step 3: Verify Rust unit tests (if `cargo` is installed on PATH)**

Run: `cargo test --manifest-path src-tauri/Cargo.toml --no-default-features --lib gsheet_model`
Expected: All `gsheet_model::tests` PASS (if `cargo` is unavailable in this environment, record that and verify syntax carefully).

- [ ] **Step 4: Commit**

```powershell
git add src-tauri/src/gsheet_model.rs src-tauri/src/lib.rs
git commit -m "feat(rust): add pure Google Sheets URL parser, A1 formatter, and grid mapper"
```

---

### Task 2: Google OAuth 2.0 Loopback Auth & Token Persistence (Rust)

**Files:**
- Modify: `src-tauri/Cargo.toml`
- Create: `src-tauri/src/google_auth.rs`
- Modify: `src-tauri/src/lib.rs`

**Interfaces:**
- Consumes: `sha2`, `serde`, `serde_json`, `tempfile`, `uuid` (existing); adds `reqwest` (`default-features = false, features = ["json", "rustls-tls"]`, optional under `desktop`), `url`, `base64` (under `desktop` or non-optional if tested in lib).
- Produces (exported from `crate::google_auth`):
  - `pub struct OAuthConfig { pub client_id: String, pub client_secret: String }`
  - `pub struct AuthStatus { pub configured: bool, pub signed_in: bool, pub email: Option<String> }`
  - `pub fn parse_oauth_config_input(raw_json_or_id: &str, secret_opt: Option<&str>) -> Result<OAuthConfig, String>`
  - `pub fn pkce_challenge(verifier: &str) -> String`
  - `#[cfg(feature = "desktop")] pub struct GoogleAuthManager` with:
    - `pub fn new(app_data_dir: PathBuf) -> Self`
    - `pub fn status(&self) -> Result<AuthStatus, String>`
    - `pub fn save_config(&self, raw_json_or_id: &str, secret_opt: Option<&str>) -> Result<AuthStatus, String>`
    - `pub async fn sign_in(&self) -> Result<AuthStatus, String>`
    - `pub async fn valid_access_token(&self, force_refresh: bool) -> Result<String, String>`
    - `pub fn sign_out(&self) -> Result<AuthStatus, String>`

- [ ] **Step 1: Add crates to `src-tauri/Cargo.toml`**

Add `base64 = "0.22"` and `url = "2"` to `[dependencies]`, and `reqwest = { version = "0.12", default-features = false, features = ["json", "rustls-tls"], optional = true }` plus add `"dep:reqwest"` to the `desktop` feature.

- [ ] **Step 2: Write `src-tauri/src/google_auth.rs` with unit tests for config parsing, PKCE S256, and loopback query extraction**

Unit tests (compiled without `desktop` feature) assert:
1. `parse_oauth_config_input` accepts Google Cloud Console Desktop JSON (`{"installed":{"client_id":"cid","client_secret":"csec"}}`), direct JSON (`{"client_id":"cid","client_secret":"csec"}`), and explicit `(client_id, Some(client_secret))`; rejects empty/malformed inputs.
2. `pkce_challenge("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk")` matches RFC 7636 Appendix B test vector `"E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM"`.
3. `parse_oauth_callback_request("GET /callback?code=abc&state=xyz HTTP/1.1\r\n...")` extracts `(Some("abc"), Some("xyz"), None)` and handles `error=access_denied`.

- [ ] **Step 3: Implement `GoogleAuthManager` (`#[cfg(feature = "desktop")]`)**

- Atomic file persistence (`NamedTempFile` + `persist`) for `google-oauth-config.json` and `google-token.json` in `app_data_dir`.
- `sign_in()`: binds `std::net::TcpListener::bind("127.0.0.1:0")`, builds Google OAuth URL (`https://accounts.google.com/o/oauth2/v2/auth`) with `response_type=code`, `scope=https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/userinfo.email`, `access_type=offline`, `prompt=consent`, `code_challenge`, `code_challenge_method=S256`, `state`. Opens default browser on Windows via `rundll32 url.dll,FileProtocolHandler <url>`. Waits up to 180s for callback, verifies `state`, exchanges code at `https://oauth2.googleapis.com/token`, fetches email from `https://www.googleapis.com/oauth2/v2/userinfo`, persists token.
- `valid_access_token(force_refresh)`: returns cached `access_token` if not forced and `now + 60 < expires_at`; otherwise refreshes using `refresh_token`. On `invalid_grant`, deletes `google-token.json` and returns a clear Vietnamese re-login error.

- [ ] **Step 4: Register `mod google_auth;` in `src-tauri/src/lib.rs` and commit**

```powershell
git add src-tauri/Cargo.toml src-tauri/src/google_auth.rs src-tauri/src/lib.rs
git commit -m "feat(rust): add Google OAuth 2.0 PKCE loopback auth and token manager"
```

---

### Task 3: Google Sheets API v4 Client & Tauri IPC Commands (Rust)

**Files:**
- Create: `src-tauri/src/google_sheets.rs`
- Modify: `src-tauri/src/lib.rs`
- Modify: `src-tauri/src/desktop.rs`

**Interfaces:**
- Consumes: `crate::gsheet_model::*`, `crate::google_auth::{AuthStatus, GoogleAuthManager}`.
- Produces (Tauri commands registered in `desktop::run()`):
  - `google_auth_status() -> Res<AuthStatus>`
  - `google_save_oauth_config(raw_input: String, client_secret: Option<String>) -> Res<AuthStatus>`
  - `google_sign_in() -> Res<AuthStatus>`
  - `google_sign_out() -> Res<AuthStatus>`
  - `gsheet_open(url: String) -> Res<GSheetInfo>`
  - `gsheet_read_sheet(spreadsheet_id: String, sheet_id: String, sheet_title: String) -> Res<GSheetData>`
  - `gsheet_poll_sheet(spreadsheet_id: String, sheet_title: String) -> Res<HashMap<String, PollCell>>`
  - `gsheet_update_cells(spreadsheet_id: String, sheet_title: String, changes: Vec<CellUpdate>) -> Res<HashMap<String, PollCell>>`

- [ ] **Step 1: Implement `src-tauri/src/google_sheets.rs` (`#[cfg(feature = "desktop")]`)**

- Shared `reqwest::Client` with 20-second timeout.
- Helper `send_authed(...)` that attaches `Authorization: Bearer <token>`, retries once on HTTP 401 with `force_refresh = true`, and maps HTTP status codes to clear Vietnamese messages (`401` → hết phiên đăng nhập, `403` → tài khoản không có quyền xem/sửa file hoặc ô đang bị khóa, `404` → không tìm thấy Google Sheet, `429` → vượt giới hạn tốc độ tạm thời của Google).
- `open(url)`: calls `parse_sheet_url`, fetches `GET /v4/spreadsheets/{id}?fields=spreadsheetId,properties.title,sheets(properties(sheetId,title,index,hidden,tabColorStyle,tabColor,gridProperties))`, calls `map_spreadsheet_info`.
- `read_sheet(spreadsheet_id, sheet_id, sheet_title)`: fetches `GET /v4/spreadsheets/{id}` with `ranges=<quoted sheet_title>`, `includeGridData=true`, and targeted `fields` for merges, protectedRanges, columnMetadata, rowMetadata, and cell values/styles; calls `map_grid_sheet`.
- `poll_sheet(spreadsheet_id, sheet_title)`: calls `GET /v4/spreadsheets/{id}/values/{quoted_sheet_title}` with `valueRenderOption=FORMULA` and `valueRenderOption=FORMATTED_VALUE` in parallel via `tokio::try_join!` (or `values:batchGet`), passes both to `map_poll_values`.
- `update_cells(spreadsheet_id, sheet_title, changes)`: builds `data` array of `{ range: a1_sheet_cell(sheet_title, ch.r, ch.c), values: [[ch.value]] }`, posts to `/v4/spreadsheets/{id}/values:batchUpdate` with `valueInputOption: "USER_ENTERED"`, `includeValuesInResponse: true`, `responseValueRenderOption: "FORMATTED_VALUE"`, returns map of A1 address → `{ raw, text }`.

- [ ] **Step 2: Wire managed state and IPC commands in `src-tauri/src/desktop.rs` and `src-tauri/src/lib.rs`**

In `desktop.rs::setup`: initialize `Arc::new(GoogleAuthManager::new(app_data_dir))` and `Arc::new(GoogleSheetsApi::new(auth.clone()))` via `app.manage(...)`, and register all 8 commands in `tauri::generate_handler![...]`.

- [ ] **Step 3: Commit**

```powershell
git add src-tauri/src/google_sheets.rs src-tauri/src/desktop.rs src-tauri/src/lib.rs
git commit -m "feat(rust): add Google Sheets API v4 client and Tauri IPC commands"
```

---

### Task 4: Frontend `GoogleSheetClient`, URL/Recent Helpers & Live-Sync Unit Tests

**Files:**
- Create: `src/lib/gsheet-url.js`
- Create: `src/lib/gsheet-api.js`
- Create: `src/lib/gsheet-client.js`
- Test: `tests/gsheet-client.test.mjs`

**Interfaces:**
- Consumes: `src/lib/grid-model.js` (`addr`).
- Produces:
  - `src/lib/gsheet-url.js`:
    - `parseGoogleSheetUrl(input)` → `{ spreadsheetId, gid }` or throws Vietnamese Error
    - `loadRecentSheets(storage)` → `Array<{ url, name, spreadsheetId, updatedAt }>` (max 5)
    - `rememberRecentSheet(storage, entry)` → updated array (deduped by `spreadsheetId`, max 5)
  - `src/lib/gsheet-api.js`:
    - `googleAuthStatus()`, `googleSaveOAuthConfig(rawInput, clientSecret)`, `googleSignIn()`, `googleSignOut()`, `gsheetOpen(url)`, `gsheetReadSheet(spreadsheetId, sheetId, sheetTitle)`, `gsheetPollSheet(spreadsheetId, sheetTitle)`, `gsheetUpdateCells(spreadsheetId, sheetTitle, changes)`
  - `src/lib/gsheet-client.js`:
    - `export class GoogleSheetClient` constructor `(api, options = {})` where `options` supports `{ pollMs = 4000, onSyncState, onRemoteUpdate, getEditingCell, isDocumentHidden }`
    - Methods matching `WorkbookClient`: `open(url)`, `info()`, `sheet(id)`, `edit(id, changes)`, `editMany(batches)`, `rows()`, `layout()`, `sheetAction()`, `undo()`, `redo()`, `markSaved()`, `exportBytes()`, `close()`
    - Live-sync extras: `pollNow()`, `retryFailed()`, `reload()`, `getSyncState()` → `{ status: 'synced'|'syncing'|'error', pending: number, error: string, lastSyncedAt: number }`

- [ ] **Step 1: Write failing tests in `tests/gsheet-client.test.mjs`**

Tests to write:
1. `parseGoogleSheetUrl` parses standard URL with `#gid=`, URL with `?gid=`, raw ID, and rejects invalid URLs.
2. `rememberRecentSheet` deduplicates by `spreadsheetId`, puts newest first, and caps at 5 entries.
3. Optimistic edit pushes only edited cells via `updateCells`, updates `text` from API response, sets `syncState.status === 'synced'`, `pending === 0`.
4. Polling merge updates cells changed remotely, deletes cells cleared remotely, **skips** cells in `inFlight`, and **skips** the cell currently returned by `getEditingCell()`.
5. Transient network error transitions `syncState.status === 'error'` with `pending > 0`, and `retryFailed()` re-pushes queued changes cleanly to `'synced'`.
6. Permission error (`403` / `isPermissionError`) immediately reverts the local cell to its previous value and rejects the edit promise.
7. Session `undo()` and `redo()` push reversed values back to Google Sheets and keep `canUndo`/`canRedo` accurate.
8. Unsupported mutations (`format`-only edit, `rows`, `layout`, `sheetAction`) reject with a clear Vietnamese message without calling the API.
9. Leading `'` overlay literal edits round-trip properly through `edit` and `undo`.

- [ ] **Step 2: Run test to verify it fails**

Run: `node --test tests/gsheet-client.test.mjs`
Expected: FAIL (modules do not exist yet).

- [ ] **Step 3: Implement `src/lib/gsheet-url.js`, `src/lib/gsheet-api.js`, and `src/lib/gsheet-client.js`**

- In `GoogleSheetClient`:
  - Cache loaded sheets in `Map<sheetId, sheetModel>`.
  - Maintain `inFlight = Map<sheetId, Set<address>>`, `failedQueue = Array<{ sheetId, changes }>`, `undos = []`, `redos = []`.
  - `edit(id, changes)` validates no formatting-only changes, rejects if `changes` contain `format`, records `before` values, updates local sheet model optimistically, marks addresses in `inFlight`, sends `gsheetUpdateCells(spreadsheetId, sheet.name, payload)`, applies returned formatted `text`, clears `inFlight`, pushes undo entry.
  - Polling timer (`setInterval` at `pollMs`) skips when `closed`, `polling`, `isDocumentHidden()`, or no active sheet; fetches `gsheetPollSheet`, merges diff skipping `inFlight` and `getEditingCell()`, calls `onRemoteUpdate(sheetId, patch)` when at least one cell changed.

- [ ] **Step 4: Run test to verify it passes**

Run: `node --test tests/gsheet-client.test.mjs`
Expected: All tests PASS.

- [ ] **Step 5: Commit**

```powershell
git add src/lib/gsheet-url.js src/lib/gsheet-api.js src/lib/gsheet-client.js tests/gsheet-client.test.mjs
git commit -m "feat(frontend): add GoogleSheetClient with optimistic live sync and conflict-safe polling"
```

---

### Task 5: `GoogleSheetDialog.svelte`, `ExcelPane.svelte` Live Mode & `App.svelte` Integration

**Files:**
- Create: `src/lib/GoogleSheetDialog.svelte`
- Modify: `src/lib/ExcelPane.svelte`
- Modify: `src/App.svelte`
- Test: `tests/gsheet-ui.test.mjs`

**Interfaces:**
- `GoogleSheetDialog.svelte` exports `open(initialUrl = '')` and accepts props `onopen(url)` and `onstatus(msg)`.
- `ExcelPane.svelte` adds:
  - `export async function loadGoogleSheet(url, { onSyncState } = {})` → returns `{ spreadsheetId, name, url, liveSync: true }`
  - `export async function retryGoogleSync()`
  - `export async function reloadGoogleSheet()`
  - `onstate` payload adds `liveSync: !!info.liveSync`, `syncState`
- `App.svelte`:
  - `excelFile` supports `{ kind: 'local', id, name, size }` (existing shape) OR `{ kind: 'gsheet', url, spreadsheetId, name, liveSync: true }`.
  - Toolbar adds **Mở Google Sheet…** button next to **Mở/Đổi Excel…**.
  - When `excelFile?.liveSync`: replaces **Lưu** / **Lưu bản sao…** buttons with a live sync status pill (`Đã đồng bộ` / `Đang đồng bộ…` / `Lỗi đồng bộ · Thử lại`), `Ctrl+S` calls `excel.retryGoogleSync()` (or confirms synced), `F5` calls `excel.reloadGoogleSheet()`, `unsaved` is true only if `syncState.pending > 0 || syncState.status === 'error' || !!overlayEditTarget`.
  - `saveOverlayEdit` omits `(Ctrl+S để lưu Excel)` when in live sync mode and shows `(đã đồng bộ Google Sheet)`.

- [ ] **Step 1: Write failing UI-contract tests in `tests/gsheet-ui.test.mjs`**

Assert:
1. `GoogleSheetDialog.svelte` exists and wires `googleAuthStatus`, `googleSaveOAuthConfig`, `googleSignIn`, `googleSignOut`, and recent sheets.
2. `ExcelPane.svelte` exports `loadGoogleSheet`, `retryGoogleSync`, `reloadGoogleSheet`, locks formatting/row/layout/tab mutations when `info.liveSync`, and applies remote polling updates without resetting scroll.
3. `App.svelte` mounts `GoogleSheetDialog`, renders **Mở Google Sheet…**, shows live sync status indicator when `excelFile?.liveSync`, and preserves `overlayTarget` and local `saveExcel`.

- [ ] **Step 2: Run test to verify it fails**

Run: `node --test tests/gsheet-ui.test.mjs`
Expected: FAIL.

- [ ] **Step 3: Create `src/lib/GoogleSheetDialog.svelte`**

Clean native `<dialog>` matching `App.svelte`'s styling:
- Section 1: Google account status badge + **Đăng nhập Google** / **Đăng xuất** button.
- Section 2 (collapsible when already configured): Paste Google Cloud OAuth Desktop JSON (or Client ID + Client Secret) + **Lưu cấu hình** button + note referencing `HUONG_DAN_GOOGLE_SHEET.txt`.
- Section 3: URL input (`https://docs.google.com/spreadsheets/d/...`) + **Mở Google Sheet** button + clickable list of up to 5 recent Google Sheet links.

- [ ] **Step 4: Update `src/lib/ExcelPane.svelte`**

- Add `loadGoogleSheet(url, { onSyncState })` instantiating `GoogleSheetClient` with `getEditingCell: () => editMode && editingAt ? { sheetId, address: addr(editingAt.r, editingAt.c) } : null` and `onRemoteUpdate` applying changed/deleted cells directly onto `model.cells` and triggering `model = model` (preserving scroll, selection, and updating `overlaySnapshot` reactively).
- When `info.liveSync`:
  - Disable format buttons & `Ctrl+B/I/U`, row insert/delete, column/row resize drag, and tab right-click/reorder mutations (`tabReason` and `rowReason` explain "Chế độ Google Sheet chỉ hỗ trợ sửa nội dung ô.").
  - Keep sheet switching, `Ctrl+G`, `Ctrl+F`, `Ctrl+H`, copy/paste values, `Delete`, `Ctrl+D`, `Ctrl+Z`/`Ctrl+Y`, and `editOverlayCell` fully functional.

- [ ] **Step 5: Update `src/App.svelte`**

- Mount `<GoogleSheetDialog bind:this={gsheetDialog} onopen={openGoogleSheet} onstatus={tell}/>`.
- Add **Mở Google Sheet…** button in `.global` nav.
- Implement `openGoogleSheet(url)` (with `guard(...)` if leaving unsaved local Excel or pending live edits, closes previous local Excel handle if any, reveals Excel pane, saves to recent Google Sheets list).
- Show live sync status pill (`sync-pill`) when `excelFile?.liveSync`, with click-to-retry when `syncState.status === 'error'`.
- Route `Mod+S` and `F5` appropriately when `excelFile?.liveSync`.

- [ ] **Step 6: Run `tests/gsheet-ui.test.mjs` and `scripts/check-source.mjs`**

Run: `node scripts/check-source.mjs; node --test tests/gsheet-ui.test.mjs`
Expected: PASS.

- [ ] **Step 7: Commit**

```powershell
git add src/lib/GoogleSheetDialog.svelte src/lib/ExcelPane.svelte src/App.svelte tests/gsheet-ui.test.mjs
git commit -m "feat(ui): integrate Google Sheets dialog, live-sync ExcelPane mode, and toolbar status"
```

---

### Task 6: Update Security/Package Tests, Add User Guide & Full Verification

**Files:**
- Modify: `tests/desktop-package.test.mjs`
- Create: `HUONG_DAN_GOOGLE_SHEET.txt`
- Modify: `README.md`

- [ ] **Step 1: Update `tests/desktop-package.test.mjs`**

Update the test `'no account UI or OAuth commands remain; native file security is retained'` → `'native file security and tight WebView CSP are retained alongside Rust Google Sheets backend'`:
- Keep all assertions for `select_excel`, `select_pdf`, `read_excel`, `read_pdf_range`, `save_excel`, `close_document`, `reopen_document`, `workbook_io::save`, `verify_package`, `overlayTarget`, and `connect-src 'self' ipc:`.
- Verify Google Sheets commands live in Rust (`google_sheets`, `google_auth`) and frontend does not call `fetch('https://sheets.googleapis.com` directly (keeps CSP tight).

- [ ] **Step 2: Write `HUONG_DAN_GOOGLE_SHEET.txt` and update `README.md`**

Write clear Vietnamese step-by-step instructions in `HUONG_DAN_GOOGLE_SHEET.txt`:
1. Tạo project miễn phí trên Google Cloud Console & bật **Google Sheets API**.
2. Cấu hình OAuth Consent Screen (External, thêm email của bạn và đồng nghiệp vào mục **Test users**).
3. Tạo **OAuth client ID** loại **Desktop app** và tải file JSON.
4. Dán nội dung file JSON vào mục **Cấu hình Google Cloud** trong hộp thoại **Mở Google Sheet…** của ứng dụng, sau đó bấm **Đăng nhập Google**.
5. Dán link Google Sheet và bắt đầu đối chiếu & sửa realtime; giải thích trạng thái đồng bộ và xử lý khi lỗi mạng / thiếu quyền.

Update `README.md` briefly to note Google Sheets live-sync support and point to `HUONG_DAN_GOOGLE_SHEET.txt`.

- [ ] **Step 3: Install npm dependencies if needed and run full verification suite**

Run:
1. `if (!(Test-Path node_modules)) { npm ci }`
2. `npm run check:source`
3. `npm test`
4. `npm run build`
5. (If `cargo` is available) `cargo test --manifest-path src-tauri/Cargo.toml --no-default-features --lib`

Expected: All JS tests pass, `check:source` passes, `vite build` succeeds cleanly.

- [ ] **Step 4: Commit**

```powershell
git add tests/desktop-package.test.mjs HUONG_DAN_GOOGLE_SHEET.txt README.md
git commit -m "docs & test: add Google Sheets setup guide and align desktop security tests"
```

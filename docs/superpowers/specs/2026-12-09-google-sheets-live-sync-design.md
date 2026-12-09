# Thiết kế tính năng: Mở và sửa trực tiếp Google Sheets (Realtime)

**Ngày:** 2026-12-09  
**Trạng thái:** Bản nháp thiết kế (chờ rà soát và phê duyệt)

---

## 1. Mục đích & Bối cảnh (Intent & Why)

Ứng dụng **Đối chiếu Excel · PDF** (Tauri 2 + Rust + Svelte + PDF.js) hiện chỉ hỗ trợ mở file `.xlsx`/`.xlsm` cục bộ trên máy và lưu thủ công bằng `Ctrl+S`. Trong thực tế làm việc, bảng tính thường nằm trên Google Sheets và có nhiều người cùng mở, cùng chỉnh sửa. Quy trình tải Excel về máy → đối chiếu/sửa → tải ngược lên Google Drive gây mất thời gian và dễ ghi đè nhầm dữ liệu của đồng nghiệp.

Tính năng này cho phép người dùng **dán trực tiếp đường link Google Sheet vào ứng dụng**, mở bảng tính song song với PDF (bao gồm cả tính năng **Chữ nổi**), và **sửa nội dung ô trực tiếp với đồng bộ tự động realtime** hai chiều mà không cần tải file về hay bấm nút Lưu.

---

## 2. Mục tiêu, Phi mục tiêu & Điều cần tránh

### Mục tiêu (Goals)
1. **Chạy song song với chế độ Excel cục bộ:** Giữ nguyên toàn bộ luồng mở/sửa/lưu file `.xlsx`/`.xlsm` hiện có; không phá vỡ các bài kiểm thử và cơ chế an toàn sẵn có.
2. **Đăng nhập Google một lần trên app:** Người dùng đăng nhập tài khoản Google qua trình duyệt hệ thống (OAuth 2.0 loopback), phiên đăng nhập được lưu an toàn trên máy để lần sau chỉ cần dán link là mở.
3. **Mở bảng tính từ link Google Sheet:** Hỗ trợ dán URL Google Sheets chuẩn (bao gồm `#gid=...` để mở đúng tab sheet tương ứng).
4. **Đối chiếu & sửa nội dung ô đầy đủ:**
   - Xem bảng, chuyển tab sheet, tìm kiếm (`Ctrl+F`), thay thế (`Ctrl+H`), ghim mốc đối chiếu với PDF.
   - Dùng **Chữ nổi** (PageOverlay) trên PDF và nhấp đúp sửa ô chữ nổi như Excel cục bộ.
   - Sửa ô đơn, dán vùng ô (paste TSV), xóa nội dung ô (`Delete`/`Backspace`), điền xuống (`Ctrl+D`), hoàn tác/làm lại (`Ctrl+Z`/`Ctrl+Y`) trong phiên.
5. **Đồng bộ tự động realtime an toàn cho nhiều người cùng sửa:**
   - **Chiều đẩy lên (Outbound):** Ngay khi người dùng sửa xong ô (hoặc dán vùng ô, sửa chữ nổi), app đẩy ngay **chỉ đúng các ô vừa sửa** lên Google Sheets — tuyệt đối không ghi đè toàn bộ sheet.
   - **Chiều cập nhật về (Inbound):** Tự động kiểm tra và cập nhật thay đổi từ đồng nghiệp mỗi **3–5 giây**, không làm mất nội dung ô người dùng đang gõ dở hoặc các ô đang chờ đẩy lên.
   - **Hiển thị trạng thái đồng bộ rõ ràng:** Báo rõ đang đồng bộ, đã đồng bộ, hoặc lỗi mạng/mất quyền kèm khả năng thử lại.

### Phi mục tiêu (Non-goals — tạm khóa ở chế độ Google Sheet)
- Không chỉnh sửa định dạng ô (đậm, nghiêng, gạch chân, cỡ chữ, phông chữ, màu nền, căn lề).
- Không chèn/xóa hàng hoặc cột, không đổi độ rộng cột / chiều cao hàng lên Google Sheets.
- Không thêm, đổi tên, nhân bản, xóa, đổi màu hay kéo sắp xếp lại các tab sheet.
- Không lưu file Google Sheet thành `.xlsx` cục bộ bằng `Ctrl+S` / `Ctrl+Shift+S`.

### Điều cần tránh (Anti-goals — thất bại dù chạy được về mặt kỹ thuật)
- **Ghi đè dữ liệu đồng nghiệp:** Tuyệt đối không gửi lại toàn bộ bảng khi chỉ sửa vài ô.
- **Mất chữ đang gõ:** Chu kỳ polling 3–5 giây không bao giờ được reset ô đang ở trạng thái nhập liệu (`editMode`) hoặc đè lên ô đang có tác vụ ghi chưa hoàn tất.
- **Lộ token hoặc nới lỏng CSP không cần thiết:** Mọi gọi HTTP tới Google API và lưu refresh token đều thực hiện ở backend Rust, giữ nguyên CSP chặt của WebView frontend.
- **Treo giao diện khi mạng chậm/mất mạng:** Đồng bộ chạy bất đồng bộ; nếu mất mạng, dữ liệu đã sửa vẫn giữ trong hàng đợi (hoặc báo rõ lỗi và cho phép thử lại), không làm sập app.

---

## 3. Ràng buộc kỹ thuật & Hệ thống hiện có

- **Nền tảng:** Windows 10/11 x64, Tauri 2 + Rust (backend), Svelte 5 + Vite (frontend).
- **Không có máy chủ trung gian:** Ứng dụng chạy trực tiếp trên máy người dùng. Do đó cần một Google Cloud OAuth 2.0 Client (loại *Desktop app*, miễn phí) được cấu hình một lần.
- **Kiểm tra mã nguồn & build:**
  - `scripts/check-source.mjs` kiểm tra các file bắt buộc và mọi import tương đối trong `src/`, `tests/`, `scripts/`. Mọi file mới phải có đường dẫn import chính xác.
  - `SHA256SUMS.txt` cần được cập nhật (hoặc ghi chú khi đóng gói bản mới).
  - `npm test` và `cargo test --locked --manifest-path src-tauri/Cargo.toml --no-default-features --lib` phải tiếp tục vượt qua. Lưu ý: phần test Rust dùng `--no-default-features --lib` (không kích hoạt feature `desktop`), nên các unit test logic Google Sheets thuần (parse URL, ánh xạ tọa độ A1, trộn dữ liệu polling) phải chạy được không phụ thuộc `tauri`.
- **Giới hạn Google Sheets API v4:**
  - Hạn mức đọc mặc định: 60 lượt đọc/phút/người dùng (300 lượt/phút/project). Với chu kỳ polling 4 giây (15 lượt/phút) và tạm dừng khi cửa sổ bị ẩn/minimize hoặc đang có yêu cầu khác đang chạy, app nằm gọn trong hạn mức miễn phí.
  - Không có WebSocket push cho thay đổi nội dung ô; polling định kỳ là cơ chế chuẩn duy nhất.

---

## 4. Quyết định thiết kế

### Các phần đã thống nhất với người dùng
1. **Cách kết nối:** Đăng nhập tài khoản Google một lần ngay trên app; người dùng chấp nhận tạo mã kết nối miễn phí trên Google Cloud một lần (kèm hướng dẫn từng bước).
2. **Cách lưu:** Tự động đồng bộ realtime khi sửa xong, không cần bấm nút Lưu thủ công.
3. **Cộng tác đồng thời:** Hỗ trợ an toàn khi có đồng nghiệp khác cùng mở và sửa file Google Sheet.
4. **Phạm vi thao tác:** Chỉ xem bảng, chuyển sheet, đối chiếu PDF, dùng Chữ nổi và sửa nội dung ô; tạm khóa định dạng, chèn/xóa hàng và thao tác cấu trúc tab.
5. **Chế độ Excel cục bộ:** Giữ nguyên song song.

### Các lựa chọn kiến trúc (Đề xuất của nhóm thiết kế — Builder có thể tinh chỉnh chi tiết)

#### A. Xác thực Google OAuth 2.0 (Rust backend — `src-tauri/src/google_auth.rs`)
- **Luồng OAuth 2.0 Desktop + PKCE (S256):**
  - Scope tối thiểu: `https://www.googleapis.com/auth/spreadsheets` và `https://www.googleapis.com/auth/userinfo.email` (để hiển thị tài khoản đang đăng nhập).
  - Mở `TcpListener` tạm trên `127.0.0.1:0` (cổng ngẫu nhiên rảnh), tạo `redirect_uri = http://127.0.0.1:<port>/callback`, tạo `state` ngẫu nhiên và `code_verifier`/`code_challenge` (PKCE).
  - Mở URL xác thực Google bằng trình duyệt mặc định của Windows (`rundll32 url.dll,FileProtocolHandler <url>` hoặc `cmd /C start`).
  - Nhận callback (có timeout 3 phút), xác minh `state`, trả về trang HTML gọn báo "Đăng nhập thành công — bạn có thể đóng tab này và quay lại ứng dụng".
  - Đổi `code` lấy `access_token` và `refresh_token` qua `https://oauth2.googleapis.com/token`.
- **Lưu trữ cấu hình & token:**
  - Lưu trong thư mục `app_data_dir()` của Tauri (`google-oauth-config.json` cho `client_id` / `client_secret` và `google-token.json` cho `refresh_token` + `email`).
  - Hỗ trợ nhập trực tiếp `client_id` + `client_secret` (hoặc dán nguyên file JSON tải từ Google Cloud Console) trong hộp thoại **Kết nối Google** của ứng dụng.
  - Tự động làm mới `access_token` khi còn < 60 giây trước hạn. Nếu refresh token bị thu hồi (`invalid_grant`), xóa token và báo người dùng đăng nhập lại.
- **HTTP Client:** Dùng `reqwest` (với `rustls-tls` và `json`) để không phụ thuộc OpenSSL trên Windows.

#### B. Kết nối Google Sheets API v4 (Rust backend — `src-tauri/src/google_sheets.rs`)
Các lệnh Tauri IPC mới:
1. `google_auth_status()` → `{ configured: bool, signedIn: bool, email: Option<String> }`
2. `google_save_oauth_config(client_id, client_secret)` (hoặc nhận nguyên nội dung JSON `installed` từ Google Cloud Console để người dùng khỏi copy từng dòng).
3. `google_sign_in()` → chạy luồng OAuth loopback, trả về `{ email }`.
4. `google_sign_out()` → xóa token đã lưu.
5. `gsheet_open(url_or_id)` →
   - Trích xuất `spreadsheetId` và `gid` (nếu có) từ URL (hỗ trợ `docs.google.com/spreadsheets/d/<ID>/...` và ID thuần).
   - Gọi `GET /v4/spreadsheets/{id}?fields=spreadsheetId,properties.title,sheets(properties(sheetId,title,index,hidden,tabColorStyle,tabColor,gridProperties))`.
   - Trả về metadata workbook (`spreadsheetId`, `name`, `active` khớp `gid` nếu có, danh sách `sheets` chỉ gồm các sheet không bị ẩn).
6. `gsheet_read_sheet(spreadsheet_id, sheet_title)` →
   - Lần tải đầu của một sheet: gọi `GET /v4/spreadsheets/{id}?ranges=<sheet_title>&includeGridData=true&fields=...` (giới hạn trường cần thiết: `merges`, `protectedRanges`, `columnMetadata.pixelSize`, `rowMetadata.pixelSize`, `rowData.values(userEnteredValue,formattedValue,effectiveFormat)`).
   - Chuẩn hóa thành đúng cấu trúc `model` mà `ExcelPane.svelte` đang dùng (`cells`, `widths`, `heights`, `merges`, `maxRow`, `maxCol`, `protected`).
   - Với sheet quá lớn (vượt giới hạn an toàn như 100.000 hàng hoặc 512 cột), cắt theo đúng hằng số `MAX_ROWS`/`MAX_COLS` hiện có của app và báo nhẹ trên thanh trạng thái.
7. `gsheet_poll_sheet(spreadsheet_id, sheet_title)` →
   - Gọi nhẹ `GET /v4/spreadsheets/{id}/values:batchGet` với `ranges=<sheet_title>` cho hai chế độ: `valueRenderOption=FORMULA` (để lấy `raw`) và `valueRenderOption=FORMATTED_VALUE` (để lấy `text` hiển thị).
   - Nhanh và nhẹ hơn nhiều so với `includeGridData=true`, giữ nguyên style/merges/widths đã tải ban đầu.
8. `gsheet_update_cells(spreadsheet_id, sheet_title, changes)` →
   - Nhận danh sách thay đổi `[{ address: "B5", value: "..." }]` (hoặc theo tọa độ `r, c` chuyển sang ký hiệu A1 với tên sheet được escape đúng chuẩn `'Tên Sheet'!A1`).
   - Gọi `POST /v4/spreadsheets/{id}/values:batchUpdate` với `valueInputOption: "USER_ENTERED"` và `includeValuesInResponse: true`, `responseValueRenderOption: "FORMATTED_VALUE"`.
   - Trả về giá trị đã định dạng thực tế từ Google Sheets (bao gồm kết quả tính toán nếu người dùng nhập công thức) để cập nhật lại UI ngay lập tức.

#### C. Adapter Frontend (`src/lib/gsheet-client.js`) & Tích hợp `ExcelPane.svelte`
- `GoogleSheetClient` triển khai **cùng giao diện phương thức** với `WorkbookClient` (`info`, `sheet`, `edit`, `editMany`, `undo`, `redo`, `close`), thêm cờ `isLive: true` và cơ chế sự kiện trạng thái đồng bộ (`syncState`: `'synced' | 'syncing' | 'error'`, `lastSyncedAt`, `pendingCount`).
- **Xử lý sửa & đẩy realtime (Optimistic UI + Hàng đợi tuần tự):**
  - Khi người dùng sửa ô (trong bảng, dán vùng, xóa, `Ctrl+D`, hoặc sửa Chữ nổi), cập nhật ngay vào cache cục bộ của `GoogleSheetClient` để giao diện phản hồi tức thì, đánh dấu các địa chỉ ô đó là `inFlight` (đang đẩy).
  - Đẩy tuần tự qua `gsheet_update_cells`. Nếu thành công, cập nhật lại `text` (formattedValue) từ phản hồi Google Sheets, xóa cờ `inFlight`, cập nhật `syncState = 'synced'`.
  - Nếu lỗi (mất mạng, hết quyền, ô thuộc vùng khóa): giữ lại bản ghi lỗi hoặc hoàn nguyên ô về giá trị trước đó (Builder chọn phương án rõ ràng nhất, ưu tiên báo lỗi rõ trên thanh trạng thái + nút **Thử lại** nếu lỗi mạng, hoàn nguyên ngay nếu lỗi quyền 403/400).
  - Undo/Redo trong phiên: lưu stack `{ sheetId, before, after }` trên client; bấm `Ctrl+Z` / `Ctrl+Y` sẽ đẩy ngược giá trị cũ/mới lên Google Sheet như một lệnh sửa ô bình thường.
- **Polling 2 chiều an toàn (Inbound):**
  - Chu kỳ mặc định: **4 giây** (`4000ms`), chạy khi tab/cửa sổ đang hiện (`!document.hidden`) và không có lệnh đọc/ghi nào đang chạy chồng.
  - Khi nhận dữ liệu mới từ `gsheet_poll_sheet`: so sánh với cache hiện tại và **chỉ cập nhật các ô thay đổi**, **bỏ qua** mọi ô đang nằm trong `inFlight` hoặc đúng ô người dùng đang mở khung nhập (`editingAt`).
  - Bảo toàn vị trí cuộn, vùng đang chọn và trạng thái Chữ nổi (cập nhật lại `overlaySnapshot` để Chữ nổi phản ánh dữ liệu mới nhất).
- **Khóa các thao tác ngoài phạm vi khi `info.liveSync === true`:**
  - Trong `ExcelPane.svelte`: vô hiệu hóa các nút định dạng (đậm/nghiêng/gạch chân/cỡ chữ/phông/màu), chèn/xóa hàng, kéo đổi kích thước cột/hàng, và menu chuột phải tab sheet (thêm/đổi tên/xóa/nhân bản/đổi màu/kéo thả tab). Giữ nguyên chuyển tab sheet và tìm sheet (`Ctrl+G`).

#### D. Giao diện người dùng (`src/App.svelte` & hộp thoại mới)
- **Thanh công cụ chính:**
  - Bên cạnh nút **Mở / Đổi Excel…**, thêm nút **Mở Google Sheet…** (gọn trên thanh công cụ).
  - Khi đang mở Google Sheet:
    - Nút **Lưu** và **Lưu bản sao…** được ẩn hoặc chuyển thành chỉ báo trạng thái đồng bộ trực tiếp (ví dụ: chấm xanh `Đã đồng bộ` / chấm vàng `Đang đồng bộ…` / chấm đỏ `Lỗi đồng bộ · Thử lại`), đồng thời `Ctrl+S` ép đồng bộ ngay thay vì mở hộp thoại lưu file.
    - Nút **Tải lại (`F5`)** tải lại toàn bộ metadata + dữ liệu sheet từ Google Sheets.
    - Đóng app hoặc chuyển file: nếu không còn ô nào đang chờ đẩy (`pendingCount === 0`), không hỏi "Lưu các ô đã sửa?"; nếu đang có ô chờ đẩy hoặc lỗi chưa đẩy được, cảnh báo trước khi rời.
- **Hộp thoại Mở Google Sheet:**
  - Hiển thị trạng thái tài khoản Google (Chưa cấu hình / Chưa đăng nhập / Đang đăng nhập với `email@...` + nút **Đăng xuất**).
  - Phần thiết lập mã kết nối Google Cloud (một lần): cho phép dán nội dung file JSON OAuth Desktop tải từ Google Cloud Console (hoặc nhập Client ID & Client Secret), có link/hướng dẫn ngắn gọn ngay trong hộp thoại và file hướng dẫn chi tiết `HUONG_DAN_GOOGLE_SHEET.txt`.
  - Ô dán đường link Google Sheet + danh sách 5 link Google Sheet mở gần đây (lưu cục bộ) để mở lại nhanh chỉ bằng 1 click.
- **Khôi phục phiên làm việc:**
  - Khi mở lại app, nếu lần trước đang mở file Excel cục bộ thì giữ nguyên hành vi cũ. Nếu lần trước đang mở Google Sheet và đã đăng nhập Google, có thể tự mở lại link đó (nếu mất mạng thì hiện thông báo nhẹ giống `restoreNotice` hiện tại).

---

## 5. Phạm vi kiểm thử & Tài liệu bàn giao

1. **Unit tests JS (`tests/`):**
   - Kiểm thử parse URL Google Sheets (link thường, link có `#gid=`, link chia sẻ có query params, ID thuần, link không hợp lệ).
   - Kiểm thử `GoogleSheetClient`: optimistic edit, hàng đợi tuần tự, undo/redo, merge dữ liệu polling bỏ qua ô đang `inFlight` và ô đang gõ dở (`editingAt`), xử lý lỗi mạng & thử lại.
2. **Unit tests Rust (`src-tauri/src/`):**
   - Kiểm thử parse URL/ID, chuyển đổi địa chỉ A1 & escape tên sheet có dấu nháy đơn/khoảng trắng, chuyển đổi JSON phản hồi Google Sheets sang cấu trúc bảng tính, chạy qua `cargo test --no-default-features --lib`.
3. **Kiểm tra nguồn (`npm run check:source`):** Đảm bảo mọi import hợp lệ.
4. **Tài liệu hướng dẫn (`HUONG_DAN_GOOGLE_SHEET.txt`):** Hướng dẫn từng bước (bằng tiếng Việt dễ hiểu) cách tạo OAuth Desktop Client miễn phí trên Google Cloud Console, thêm tài khoản test user cho đồng nghiệp, và dán vào ứng dụng.

---

## 6. Những phần để lại cho Builder quyết định

- Chi tiết bố cục CSS của hộp thoại Mở Google Sheet và chỉ báo trạng thái đồng bộ (miễn đồng bộ phong cách gọn nhẹ hiện có của app).
- Cấu trúc chi tiết các crate phụ trợ trong `Cargo.toml` (ví dụ `reqwest`, `url`, `base64`, `rand` — ưu tiên gọn, biên dịch nhanh, không cần OpenSSL).
- Chiến lược xử lý chi tiết cho trường hợp lỗi mạng tạm thời (retry backoff tự động nhẹ + nút thử lại thủ công).
- Có hay không gộp nhiều thay đổi ô liên tiếp trong vòng ~150ms thành một lần `batchUpdate` để giảm số lượng request khi người dùng thao tác nhanh.

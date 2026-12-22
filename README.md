# Đối chiếu Excel PDF — R5.5 (5.4.10)

Ứng dụng Windows 10/11 x64, Tauri 2 + Rust + Svelte + PDF.js. Excel và PDF cục bộ được xử lý trên máy; chế độ Google Sheets kết nối trực tiếp qua Google Sheets API bằng service account.

## Đóng gói trên Windows

Cài một lần: Node.js >= 22.13 (https://nodejs.org/), Rust stable MSVC (https://rustup.rs/), Visual Studio Build Tools với Desktop development with C++, MSVC x64/x86 và Windows SDK (https://visualstudio.microsoft.com/visual-cpp-build-tools/), Microsoft Edge WebView2 Runtime. Lần build đầu cần mạng để tải thư viện và công cụ. Không cần Git.

Giải nén mã nguồn vào thư mục mới và chạy `DONG_GOI_APP.bat`:

```powershell
.\DONG_GOI_APP.bat                    # Portable và NSIS offline
.\DONG_GOI_APP.bat -PortableOnly      # EXE chạy trực tiếp
.\DONG_GOI_APP.bat -OnlineInstaller   # Portable và NSIS nhỏ, tải WebView2 nếu cần
```

Script kiểm tra mã nguồn, cài npm từ lockfile, chạy test JS và Rust, build Svelte và Tauri release. Nếu lỗi, xem `build-logs/`; không phát hành gói chưa hoàn chỉnh. Sau khi thành công, mở `RELEASE/R5_5_x64_<thời điểm>/`:

- `Portable/DoiChieuExcelPDF.exe`: chạy trực tiếp nếu máy có WebView2.
- `DoiChieuExcelPDF_Portable_x64.zip`: bản portable có giấy phép và hướng dẫn.
- `*-setup.exe`: bộ cài NSIS (nếu chọn đóng gói bộ cài).
- `SHA256SUMS.txt`: kiểm tra tính toàn vẹn bản phát hành.

Máy người dùng không cần Node.js, Rust hay Visual Studio; kết nối Google Sheets cần Internet. EXE chưa ký chứng thư thương mại có thể gặp cảnh báo SmartScreen; kiểm tra nguồn file, không tắt bảo vệ Windows toàn hệ thống.

## Đóng gói trên macOS

Trên máy Mac, cài Node.js >= 22.13, Rust stable và Xcode Command Line Tools (`xcode-select --install`), rồi chạy `bash DONG_GOI_MACOS.sh` tại thư mục mã nguồn. Thêm `arm64` hoặc `x86_64` vào cuối lệnh để đóng gói cho kiến trúc khác với máy đang chạy. Bộ cài `.dmg` nằm trong `RELEASE/macOS_<kien-truc>_<thoi-diem>/`; log ở `build-logs/macos_*.txt`.

Trên GitHub, workflow **Build macOS desktop** tạo cả hai bản. Workflow tự chạy khi push thay đổi `macos.yml`, `DONG_GOI_MACOS.sh` hoặc `tauri.macos.conf.json`. Khi workflow đã có trên nhánh mặc định, có thể chạy tay tại **Actions → Build macOS desktop → Run workflow** và chọn nhánh. Tải artifact `Doi-Chieu-Excel-PDF-macOS-arm64` cho Apple Silicon hoặc `Doi-Chieu-Excel-PDF-macOS-x86_64` cho Intel.

Bản mặc định dùng chữ ký ad hoc để thử nghiệm, nên Gatekeeper có thể cảnh báo. Khi phát hành cần ký bằng Developer ID và công chứng với Apple.

## Sử dụng

Xem `HUONG_DAN_SU_DUNG.txt` để biết thao tác và phím tắt. Ứng dụng hỗ trợ mở song song file Excel cục bộ (`.xlsx`/`.xlsm`) và **mở trực tiếp link Google Sheet (đồng bộ realtime hai chiều)** qua nút **Mở Google Sheet…**. Để kết nối, dán JSON service account vào phần cấu hình trong ứng dụng và chia sẻ từng bảng tính cho email service account với quyền chỉnh sửa. Ứng dụng tự lưu cấu hình trong `google-sheet.json`; xem `HUONG_DAN_GOOGLE_SHEET.txt` để biết chi tiết. Không đưa khóa JSON vào Git hoặc bộ cài. Có thể ẩn riêng khung Excel hoặc PDF; tài liệu, lựa chọn sheet và dữ liệu đang sửa vẫn được giữ trong bộ nhớ. Khung còn lại tự mở rộng. Nút Hiện khôi phục tài liệu đang mở; nếu chưa có tệp, nút Mở hiển thị khung và hộp chọn tệp. Không ẩn cả hai khung cùng lúc. Bố cục được ghi nhớ trên máy; không tự mở lại tài liệu khi khởi động.

Chữ nổi bám trang hoặc cố định màn hình; có thể chỉnh màu, độ trắng nền, cỡ chữ, kéo từng ô/cả hàng và khóa vị trí. Tọa độ tương đối theo cột được lưu dùng chung, không chỉnh PDF. Khi ẩn Excel, vẫn có thể chuyển sheet, sửa chữ nổi và lưu. Ctrl+S lưu Excel gốc qua Rust, kiểm tra dữ liệu nguồn, tạo bản sao lưu; Ctrl+Shift+S lưu bản sao, không đổi nguồn đang mở. Không có tự lưu phiên chưa lưu khi ứng dụng bị tắt đột ngột.

## Phát triển

`CHAY_DEV.bat` chạy Tauri dev. `npm test` chạy toàn bộ bài kiểm thử JS; `cargo test --locked --manifest-path src-tauri/Cargo.toml --no-default-features --lib` kiểm tra phần lưu trữ Rust. `node scripts/check-source.mjs --verify` kiểm tra mã nguồn và SHA256 của gói nguyên bản. Mẫu Excel và PDF trong `MAU_THU/` phục vụ test và thử ứng dụng.

- `src/`: giao diện và engine Excel/PDF; IPC desktop trong `src/lib/files.js`.
- `src-tauri/`: backend Rust, cấu hình quyền, bundle và lưu file.
- `scripts/`: build, kiểm tra nguồn, tài nguyên PDF.
- `tests/`: kiểm thử hồi quy cho chức năng đang sử dụng.

Giữ các file giấy phép, lockfile, guard an toàn, kiểm thử định dạng Excel, macro và ghi chú. Các thư mục sinh ra khi build không thuộc gói mã nguồn.

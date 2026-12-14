# Đối chiếu Excel PDF — R5.5 (5.4.10)

Ứng dụng desktop cho Windows 10/11 x64, Linux Mint/Ubuntu và macOS, dùng Tauri 2 + Rust + Svelte + PDF.js. Excel và PDF cục bộ được xử lý trên máy. Chế độ Google Sheets kết nối trực tiếp qua Google Sheets API bằng service account.

## Linux Mint / Ubuntu (ưu tiên Mint 22.x, x86_64)

Bản Linux dùng WebKitGTK 4.1, không dùng WebView2. Không cần Python. Node.js >= 22.13 (khuyên dùng 24 LTS) và Rust stable chỉ cần trên máy phát triển. Giữ nguyên Node/Cargo lockfile; lần đầu cần Internet.

Nếu chưa có Node.js, cài NVM theo https://github.com/nvm-sh/nvm, mở lại Terminal, chạy `nvm install 24` và `nvm alias default 24`.

Trong thư mục chứa mã nguồn, chạy từng lệnh:

```bash
bash CAI_DAT_LINUX.sh
bash CHAY_DEV.sh
```

Lệnh cài đặt dùng sudo cho apt; Rust (nếu thiếu) được cài cho tài khoản hiện tại. Không chạy ứng dụng hoặc build bằng sudo. Dev script dùng lại npm dependencies nếu lockfile và phiên bản Node/npm không đổi. Không dùng máy chủ Vite trực tiếp để thao tác tệp vì app cần backend Rust.

Đóng gói bản dùng hằng ngày (khuyến nghị DEB):

```bash
bash DONG_GOI_APP.sh
```

Tùy chọn `bash DONG_GOI_APP.sh --appimage` hoặc `bash DONG_GOI_APP.sh --all` để tạo AppImage hoặc cả hai. Script chạy test JS, Rust trước khi build, lưu log vào `build-logs/`, giữ cache build và chỉ xuất bản vào `RELEASE/Linux_<arch>_<timestamp>/` khi thành công. Gói có SHA256SUMS.txt. Cài DEB bằng mở file với GDebi/Software Manager hoặc `sudo apt install ./ten-goi.deb` trong thư mục chứa gói. Sau đó mở Doi Chieu Excel PDF từ Menu. AppImage có thể cần FUSE hoặc dùng `--appimage-extract-and-run` nếu hỗ trợ; không phải mọi distro đều tương thích cùng một AppImage.

Nếu hộp thoại chọn file không mở: kiểm tra `xdg-desktop-portal` và `xdg-desktop-portal-gtk`, đăng xuất rồi đăng nhập lại. Nếu cửa sổ trắng/nhấp nháy do driver đồ họa, thử `WEBKIT_DISABLE_DMABUF_RENDERER=1 bash CHAY_DEV.sh` (không đặt mặc định vì có thể giảm hiệu năng). Nếu Alt+phím bị Cinnamon giữ lại, đổi phím trong app sang F7/F8 hoặc điều chỉnh phím tắt hệ thống. Đóng Excel/LibreOffice trước khi lưu; app nhận diện cả hai loại file khóa và giữ cơ chế sao lưu cũ. Test trước trên bản sao trong MAU_THU.

Xem kết quả kiểm thử trong `TEST_REPORT.txt`. Workflow GitHub Actions Linux kiểm thử build trên Ubuntu 24.04.

## PDF Rolling Cache

- Mặc định ngân sách ảnh 96 MiB, tối đa mục tiêu 12 canvas, 2 tác vụ render, 6 trang tải trước/2 trang phía sau theo hướng đọc. Nếu WebView báo RAM <=4 GiB: 48 MiB, 7 canvas, 1 tác vụ, 3 trước/1 sau.
- Loại ảnh ngoài vùng đọc ngay, hủy render lỗi thời, giữ trang hiển thị/đang sửa; giải phóng backing store của canvas. Không render toàn bộ PDF. Tắt tự tải trước dữ liệu với PDF lớn hơn 8 MiB, đọc theo khối tối đa 4 MiB mỗi IPC.
- Khi ẩn PDF hoặc chuyển tab sang file khác, xóa cache ảnh cũ. Backend chỉ mở file PDF được chọn, không mở tất cả các file trong thư mục.
- Giữ giới hạn chất lượng raster cũ; tránh tính lại bố cục với các trang cùng kích thước. Không sửa/xóa PDF gốc.
- Ngân sách cache chỉ tính canvas đã render, có thể vượt tạm thời do trang được giữ, tác vụ đang chạy, PDF.js/WebKitGTK và bộ nhớ Excel. Không phải giới hạn RSS toàn ứng dụng.

## Cài bản Windows

Giải nén bản phát hành Windows x64 rồi nhấp đúp vào `CAI_DAT_WIN.bat` hoặc chạy tệp `*-setup.exe` trực tiếp. Giữ thư mục `scripts` đi kèm khi dùng tệp BAT. Tệp BAT kiểm tra SHA-256 của bộ cài nếu có `SHA256SUMS.txt` trong cùng thư mục. Nếu chạy BAT từ thư mục mã nguồn mà không truyền đường dẫn, script tìm bản phát hành mới nhất có bộ cài trong `RELEASE`.

```powershell
.\CAI_DAT_WIN.bat
.\CAI_DAT_WIN.bat "D:\Duong dan\Thu muc release"
.\CAI_DAT_WIN.bat "D:\Duong dan\TenUngDung-setup.exe"
```

Có thể dùng `bash CAI_DAT_WIN.sh` trong Git Bash với cùng cách chọn bộ cài.

## Đóng gói trên Windows

Cài một lần: Node.js >= 22.13 (https://nodejs.org/), Rust stable MSVC (https://rustup.rs/), Visual Studio Build Tools với Desktop development with C++, MSVC x64/x86 và Windows SDK (https://visualstudio.microsoft.com/visual-cpp-build-tools/), Microsoft Edge WebView2 Runtime. Lần build đầu cần mạng để tải thư viện và công cụ. Không cần Git.

Giải nén mã nguồn vào thư mục mới và chạy `DONG_GOI_APP.bat`:

```powershell
.\DONG_GOI_APP.bat                    # Portable và NSIS offline
.\DONG_GOI_APP.bat -PortableOnly      # EXE chạy trực tiếp
.\DONG_GOI_APP.bat -OnlineInstaller   # Portable và NSIS nhỏ, tải WebView2 nếu cần
```

Tại thư mục mã nguồn, có thể dùng `.\CAI_DAT_WIN.bat --build` trong PowerShell hoặc `bash CAI_DAT_WIN.sh --build` trong Git Bash. Thêm `--portable-only` hoặc `--online-installer` ngay sau `--build` để chọn kiểu đóng gói.

Script kiểm tra mã nguồn, cài npm từ lockfile, chạy test JS và Rust, build Svelte và Tauri release. Nếu lỗi, xem `build-logs/`; không phát hành gói chưa hoàn chỉnh. Sau khi thành công, mở `RELEASE/R5_5_x64_<thời điểm>/`:

- `Portable/DoiChieuExcelPDF.exe`: chạy trực tiếp nếu máy có WebView2.
- `DoiChieuExcelPDF_Portable_x64.zip`: bản portable có giấy phép và hướng dẫn.
- `*-setup.exe`: bộ cài NSIS (nếu chọn đóng gói bộ cài).
- `SHA256SUMS.txt`: kiểm tra tính toàn vẹn bản phát hành.

Máy người dùng không cần Node.js, Rust hay Visual Studio; kết nối Google Sheets cần Internet. EXE chưa ký chứng thư thương mại có thể gặp cảnh báo SmartScreen; kiểm tra nguồn file, không tắt bảo vệ Windows toàn hệ thống.

## Đóng gói trên macOS

Cài Node.js >= 22.13 (khuyên dùng 24 LTS) và Rust stable trên máy build. Nếu máy chưa có Xcode Command Line Tools, chạy `xcode-select --install` và chờ cài xong. Sau đó, tại thư mục mã nguồn, chạy:

```bash
bash DONG_GOI_MACOS.sh
```

Script dùng kiến trúc của Rust đang cài (`arm64` cho Apple Silicon hoặc `x86_64` cho Intel), chạy kiểm thử JavaScript và Rust, rồi tạo bộ cài `.dmg`. Bộ cài, hướng dẫn và `SHA256SUMS.txt` nằm trong `RELEASE/macOS_<kien-truc>_<thoi-diem>/`. Xem log ở `build-logs/macos_*.txt` nếu build lỗi.

Trên GitHub, workflow **Build macOS desktop** tạo cả hai bản. Workflow chạy khi push thay đổi workflow, script hoặc cấu hình đóng gói macOS. Khi workflow đã có trên nhánh mặc định, mở **Actions → Build macOS desktop → Run workflow** và chọn nhánh cần build. Tải artifact `Doi-Chieu-Excel-PDF-macOS-arm64` cho Apple Silicon hoặc `Doi-Chieu-Excel-PDF-macOS-x86_64` cho Intel.

Trên Windows, cài GitHub CLI, đăng nhập một lần bằng `gh auth login`, rồi nhấp đúp `DONG_GOI_MACOS.bat` trong thư mục repo Git. BAT tìm lượt build của commit mới nhất trên GitHub cho nhánh đang mở. Nếu chưa có lượt build, BAT có thể yêu cầu tạo lượt mới khi workflow đã có trên nhánh mặc định. Sau khi build thành công, BAT tải hai bộ cài đã xác minh SHA-256 vào `RELEASE/macOS_CI_<run-id>/`. [Tải GitHub CLI](https://cli.github.com/)

Sau khi giải nén artifact, có thể chạy `shasum -a 256 -c SHA256SUMS.txt` trong thư mục chứa `.dmg` để xác minh. Mở `.dmg` rồi kéo ứng dụng vào **Applications**. Bản mặc định dùng chữ ký ad hoc để thử nghiệm. Khi phát hành cho người dùng khác, cần ký bằng Developer ID và công chứng với Apple để Gatekeeper chấp nhận. [Hướng dẫn ký ứng dụng macOS của Tauri](https://v2.tauri.app/distribute/sign/macos/)

## Sử dụng

Xem `HUONG_DAN_SU_DUNG.txt` để biết thao tác và phím tắt. Ứng dụng hỗ trợ mở song song file Excel cục bộ (`.xlsx`/`.xlsm`) và **mở trực tiếp link Google Sheet (đồng bộ realtime hai chiều)** qua nút **Mở Google Sheet…**. Để kết nối, dán JSON service account vào phần cấu hình trong ứng dụng và chia sẻ từng bảng tính cho email service account với quyền chỉnh sửa. Ứng dụng tự lưu cấu hình trong `google-sheet.json`; xem `HUONG_DAN_GOOGLE_SHEET.txt` để biết chi tiết. Không đưa khóa JSON vào Git hoặc bộ cài.

Có thể ẩn riêng khung Excel hoặc PDF; tài liệu, lựa chọn sheet và dữ liệu đang sửa vẫn được giữ trong bộ nhớ. Khung còn lại tự mở rộng. Nút Hiện khôi phục tài liệu đang mở; nếu chưa có tệp, nút Mở hiển thị khung và hộp chọn tệp. Không ẩn cả hai khung cùng lúc. Bố cục được ghi nhớ trên máy; tài liệu được mở thành công gần nhất được thử mở lại khi khởi động (không khôi phục các sửa đổi chưa lưu).

Chữ nổi bám trang hoặc cố định màn hình; có thể chỉnh màu, độ trắng nền, cỡ chữ, kéo từng ô/cả hàng và khóa vị trí. Tọa độ tương đối theo cột được lưu dùng chung, không chỉnh PDF. Khi ẩn Excel, vẫn có thể chuyển sheet, sửa chữ nổi và lưu. Ctrl+S lưu Excel gốc qua Rust, kiểm tra dữ liệu nguồn, tạo bản sao lưu; Ctrl+Shift+S lưu bản sao, không đổi nguồn đang mở. Không có tự lưu phiên chưa lưu khi ứng dụng bị tắt đột ngột.

## Phát triển

`CHAY_DEV.bat` chạy Tauri dev. `npm test` chạy toàn bộ bài kiểm thử JS; `cargo test --locked --manifest-path src-tauri/Cargo.toml --no-default-features --lib` kiểm tra phần lưu trữ Rust. `node scripts/check-source.mjs --verify` kiểm tra mã nguồn và SHA256 của gói nguyên bản. Mẫu Excel và PDF trong `MAU_THU/` phục vụ test và thử ứng dụng.

- `src/`: giao diện và engine Excel/PDF; IPC desktop trong `src/lib/files.js`.
- `src-tauri/`: backend Rust, cấu hình quyền, bundle và lưu file.
- `scripts/`: build, kiểm tra nguồn, tài nguyên PDF.
- `tests/`: kiểm thử hồi quy cho chức năng đang sử dụng.

Giữ các file giấy phép, lockfile, guard an toàn, kiểm thử định dạng Excel, macro và ghi chú. Các thư mục sinh ra khi build không thuộc gói mã nguồn.

# Đối chiếu Excel PDF — R5.5 (5.4.10)

Ứng dụng Windows 10/11 x64 và Linux Mint/Ubuntu, Tauri 2 + Rust + Svelte + PDF.js. Tài liệu được xử lý trên máy, không tài khoản, không API key, không máy chủ web khi chạy bản phát hành.

## Linux Mint / Ubuntu

Bản này được tích hợp trên nhánh `hoang`, commit gốc `390e827` (adding feature open folder pdf). Giữ giao diện và các chức năng của nhánh này, gồm mở thư mục PDF, tìm/chuyển tab PDF và chữ nổi nhiều cột. Không cần Python.

Cần Node.js >=22.13 (khuyên dùng Node 24 qua NVM), Rust stable và WebKitGTK 4.1. Chạy bằng tài khoản thông thường, không dùng sudo cho cả script:

```bash
bash CAI_DAT_LINUX.sh
bash CHAY_DEV.sh
```

Nếu đã cài môi trường từ Chinhly Linux, có thể chạy `bash CHAY_DEV.sh` trước. Script dùng lại thư viện/build cache nếu phù hợp; npm ci chỉ chạy khi thiếu dependency hoặc dấu kiểm tra môi trường thay đổi. Cài đặt/build lần đầu cần Internet. Nếu thiếu Node, dùng `nvm install 24` và `nvm alias default 24` trước khi cài đặt.

Đóng gói: `bash DONG_GOI_APP.sh` (DEB mặc định), `bash DONG_GOI_APP.sh --appimage` hoặc `bash DONG_GOI_APP.sh --all`. Gói sinh ra trong `RELEASE/Linux_*`. Cài DEB bằng `sudo apt install ./<ten-goi>.deb` (thay đường dẫn bằng tên file thực tế). Nếu WebKitGTK bị trắng cửa sổ/nhấp nháy, thử `WEBKIT_DISABLE_DMABUF_RENDERER=1 bash CHAY_DEV.sh`; không tắt tăng tốc đồ họa mặc định.

## PDF Rolling Cache

- Mặc định ngân sách ảnh 96 MiB, tối đa mục tiêu 12 canvas, 2 tác vụ render, 6 trang tải trước/2 trang phía sau theo hướng đọc. Nếu WebView báo RAM <=4 GiB: 48 MiB, 7 canvas, 1 tác vụ, 3 trước/1 sau.
- Loại ảnh ngoài vùng đọc ngay, hủy render lỗi thời, giữ trang hiển thị/đang sửa; giải phóng backing store của canvas. Không render toàn bộ PDF. Tắt tự tải trước dữ liệu với PDF lớn hơn 8 MiB, đọc theo khối tối đa 4 MiB mỗi IPC.
- Khi ẩn PDF hoặc chuyển tab sang file khác, xóa cache ảnh cũ. Backend chỉ mở file PDF được chọn, không mở tất cả các file trong thư mục.
- Giữ giới hạn chất lượng raster cũ; tránh tính lại bố cục với các trang cùng kích thước. Không sửa/xóa PDF gốc.
- Ngân sách cache chỉ tính canvas đã render, có thể vượt tạm thời do trang được giữ, tác vụ đang chạy, PDF.js/WebKitGTK và bộ nhớ Excel. Không phải giới hạn RSS toàn ứng dụng.

## Cài bản Windows

Giải nén bản phát hành Windows x64 rồi chạy tệp `*-setup.exe`. Trong Git Bash, có thể dùng `bash CAI_DAT_WIN.sh` ngay tại thư mục release hoặc truyền đường dẫn thư mục release. Script kiểm tra SHA-256 của bộ cài theo `SHA256SUMS.txt` khi tệp này có trong thư mục.

```bash
bash CAI_DAT_WIN.sh
bash CAI_DAT_WIN.sh "RELEASE/R5_5_x64_<thoi-diem>"
```

## Đóng gói trên Windows

Cài một lần: Node.js >= 22.13 (https://nodejs.org/), Rust stable MSVC (https://rustup.rs/), Visual Studio Build Tools với Desktop development with C++, MSVC x64/x86 và Windows SDK (https://visualstudio.microsoft.com/visual-cpp-build-tools/), Microsoft Edge WebView2 Runtime. Lần build đầu cần mạng để tải thư viện và công cụ. Không cần Git.

Giải nén mã nguồn vào thư mục mới và chạy `DONG_GOI_APP.bat`:

```powershell
.\DONG_GOI_APP.bat                    # Portable và NSIS offline
.\DONG_GOI_APP.bat -PortableOnly      # EXE chạy trực tiếp
.\DONG_GOI_APP.bat -OnlineInstaller   # Portable và NSIS nhỏ, tải WebView2 nếu cần
```

Trong Git Bash tại thư mục mã nguồn, dùng `bash CAI_DAT_WIN.sh --build` hoặc thêm `--portable-only` hay `--online-installer`.

Script kiểm tra mã nguồn, cài npm từ lockfile, chạy test JS và Rust, build Svelte và Tauri release. Nếu lỗi, xem `build-logs/`; không phát hành gói chưa hoàn chỉnh. Sau khi thành công, mở `RELEASE/R5_5_x64_<thời điểm>/`:

- `Portable/DoiChieuExcelPDF.exe`: chạy trực tiếp nếu máy có WebView2.
- `DoiChieuExcelPDF_Portable_x64.zip`: bản portable có giấy phép và hướng dẫn.
- `*-setup.exe`: bộ cài NSIS (nếu chọn đóng gói bộ cài).
- `SHA256SUMS.txt`: kiểm tra tính toàn vẹn bản phát hành.

Máy người dùng không cần Node.js, Rust, Visual Studio hay Internet. EXE chưa ký chứng thư thương mại có thể gặp cảnh báo SmartScreen; kiểm tra nguồn file, không tắt bảo vệ Windows toàn hệ thống.

## Sử dụng

Xem `HUONG_DAN_SU_DUNG.txt` để biết thao tác và phím tắt. Có thể ẩn riêng khung Excel hoặc PDF; tài liệu, lựa chọn sheet và dữ liệu đang sửa vẫn được giữ trong bộ nhớ. Khung còn lại tự mở rộng. Nút Hiện khôi phục tài liệu đang mở; nếu chưa có tệp, nút Mở hiển thị khung và hộp chọn tệp. Không ẩn cả hai khung cùng lúc. Bố cục được ghi nhớ trên máy; tài liệu mở thành công gần nhất được ghi nhớ để khôi phục khi khởi động.

Chữ nổi bám trang hoặc cố định màn hình; có thể chỉnh màu, độ trắng nền, cỡ chữ, kéo từng ô/cả hàng và khóa vị trí. Tọa độ tương đối theo cột được lưu dùng chung, không chỉnh PDF. Khi ẩn Excel, vẫn có thể chuyển sheet, sửa chữ nổi và lưu. Ctrl+S lưu Excel gốc qua Rust, kiểm tra dữ liệu nguồn, tạo bản sao lưu; Ctrl+Shift+S lưu bản sao, không đổi nguồn đang mở. Không có tự lưu phiên chưa lưu khi ứng dụng bị tắt đột ngột.

## Phát triển

`CHAY_DEV.bat` chạy Tauri dev. `npm test` chạy toàn bộ bài kiểm thử JS; `cargo test --locked --manifest-path src-tauri/Cargo.toml --no-default-features --lib` kiểm tra phần lưu trữ Rust. `node scripts/check-source.mjs --verify` kiểm tra mã nguồn và SHA256 của gói nguyên bản. Mẫu Excel và PDF trong `MAU_THU/` phục vụ test và thử ứng dụng.

- `src/`: giao diện và engine Excel/PDF; IPC desktop trong `src/lib/files.js`.
- `src-tauri/`: backend Rust, cấu hình quyền, bundle và lưu file.
- `scripts/`: build, kiểm tra nguồn, tài nguyên PDF.
- `tests/`: kiểm thử hồi quy cho chức năng đang sử dụng.

Giữ các file giấy phép, lockfile, guard an toàn, kiểm thử định dạng Excel, macro và ghi chú. Các thư mục sinh ra khi build không thuộc gói mã nguồn.

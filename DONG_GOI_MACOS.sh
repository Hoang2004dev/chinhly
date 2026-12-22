#!/usr/bin/env bash
set -euo pipefail

fail() { printf '\nLỗi: %s\n' "$*" >&2; exit 1; }
[[ $(uname -s) == Darwin ]] || fail 'Script này cần chạy trên macOS.'
[[ $# -le 1 ]] || fail 'Cách dùng: bash DONG_GOI_MACOS.sh [arm64|x86_64]'
wanted=${1:-}

cd "$(dirname "${BASH_SOURCE[0]}")"
root=$(pwd -P)
mkdir -p build-logs RELEASE
stamp="$(date +%Y%m%d_%H%M%S)_$$"
log="$root/build-logs/macos_$stamp.txt"
exec > >(tee "$log") 2>&1

lock="$root/build-logs/.macos-build.lock"
mkdir "$lock" || fail 'Đang có lượt đóng gói macOS trong thư mục này.'
stage=''
cleanup() {
  local result=$?
  if [[ -n $stage ]]; then rm -rf -- "$stage"; fi
  rmdir "$lock"
  if ((result != 0)); then printf '\nBuild thất bại. Xem log tại %s\n' "$log" >&2; fi
}
trap cleanup EXIT
trap 'exit 130' INT
trap 'exit 143' TERM

for cmd in node npm cargo rustc; do
  command -v "$cmd" >/dev/null || fail "Thiếu $cmd. Xem phần đóng gói macOS trong README.md."
done
xcrun --sdk macosx --show-sdk-path >/dev/null || fail 'Cài Xcode Command Line Tools bằng xcode-select --install.'
node -e 'const [major, minor] = process.versions.node.split(".").map(Number); if (major < 22 || (major === 22 && minor < 13)) process.exit(1)' \
  || fail 'Cần Node.js >= 22.13.'

host=$(rustc -vV | sed -n 's/^host: //p')
# Không chỉ định thì đóng gói cho chính máy đang chạy.
case "$wanted" in
  '') target=$host ;;
  arm64) target=aarch64-apple-darwin ;;
  x86_64) target=x86_64-apple-darwin ;;
  *) fail "Kiến trúc không hỗ trợ: $wanted (chọn arm64 hoặc x86_64)." ;;
esac
case "$target" in
  aarch64-apple-darwin) arch=arm64 ;;
  x86_64-apple-darwin) arch=x86_64 ;;
  *) fail "Rust host không hỗ trợ đóng gói macOS: $target" ;;
esac

if [[ $target != "$host" ]]; then
  command -v rustup >/dev/null || fail 'Cần rustup để đóng gói cho kiến trúc khác.'
  rustup target add "$target"
fi

export CARGO_TARGET_DIR="$root/src-tauri/target"
node scripts/check-source.mjs
npm ci --include=dev --no-audit --no-fund
npm test
cargo test --locked --manifest-path src-tauri/Cargo.toml --no-default-features --lib --target "$host"

release="$CARGO_TARGET_DIR/$target/release"
bundle="$release/bundle/dmg"
npm run tauri -- build --target "$target" --bundles dmg -- --locked

set -- "$bundle/"*.dmg
[[ $# -eq 1 && -f $1 ]] || fail 'Không tìm thấy đúng một gói DMG mới.'
dmg=$1
xcrun lipo "$release/doi-chieu-excel-pdf" -verify_arch "$arch"
hdiutil verify "$dmg"

stage=$(mktemp -d "$root/RELEASE/.building-macos-XXXXXXXX")
cp "$dmg" GIAY_PHEP_FRONTEND.txt HUONG_DAN_SU_DUNG.txt "$stage/"
(cd "$stage" && shasum -a 256 "${dmg##*/}" GIAY_PHEP_FRONTEND.txt HUONG_DAN_SU_DUNG.txt > SHA256SUMS.txt)
dest="$root/RELEASE/macOS_${arch}_$stamp"
mv "$stage" "$dest"
stage=''
printf '\nBuild thành công. Mở thư mục %s\n' "$dest"

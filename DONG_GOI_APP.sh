#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/scripts/linux-common.sh"
mode=${1:---deb}
case "$mode" in
  --deb) bundles=deb;;
  --appimage) bundles=appimage;;
  --all) bundles=deb,appimage;;
  *) fail 'Cách dùng: bash DONG_GOI_APP.sh [--deb|--appimage|--all]';;
esac
[[ $# -le 1 ]] || fail 'Chỉ chọn một chế độ đóng gói.'
mkdir -p build-logs RELEASE
stamp="$(date +%Y%m%d_%H%M%S)_$$"
log="$ROOT/build-logs/linux_$stamp.txt"
exec > >(tee "$log") 2>&1
stage=''
trap 'rc=$?; if [[ -n "$stage" && -d "$stage" ]]; then rm -rf -- "$stage"; fi; if (( rc != 0 )); then echo "Build thất bại. Log: $log" >&2; fi' EXIT
check_linux
install_node_deps
npm test
export CARGO_TARGET_DIR="$ROOT/src-tauri/target"
target=$(rustc -vV | sed -n 's/^host: //p')
[[ "$target" == *-linux-* ]] || fail "Rust host không phải Linux: $target"
cargo test --locked --manifest-path src-tauri/Cargo.toml --no-default-features --lib --target "$target"
# Keep compiled Rust dependencies; discard only generated bundle files.
bundle="$CARGO_TARGET_DIR/$target/release/bundle"
rm -rf -- "$bundle/deb" "$bundle/appimage"
npm run tauri -- build --target "$target" --bundles "$bundles" -- --locked
stage=$(mktemp -d "$ROOT/RELEASE/.building-linux-XXXXXXXX")
shopt -s nullglob
if [[ $mode != --appimage ]]; then
  files=("$bundle/deb/"*.deb)
  ((${#files[@]} == 1)) || fail 'Không tìm thấy đúng một gói DEB mới.'
  cp -- "${files[0]}" "$stage/"
fi
if [[ $mode != --deb ]]; then
  files=("$bundle/appimage/"*.AppImage)
  ((${#files[@]} == 1)) || fail 'Không tìm thấy đúng một AppImage mới.'
  cp -- "${files[0]}" "$stage/"
  chmod +x "$stage/"*.AppImage
fi
cp -- GIAY_PHEP_FRONTEND.txt HUONG_DAN_SU_DUNG.txt "$stage/"
(cd "$stage" && sha256sum -- * > SHA256SUMS.txt)
dest="$ROOT/RELEASE/Linux_$(uname -m)_$stamp"
mv -- "$stage" "$dest"
stage=''
printf '\nBuild thành công: %s\n' "$dest"

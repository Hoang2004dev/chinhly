#!/usr/bin/env bash
set -euo pipefail
cd -- "$(dirname -- "${BASH_SOURCE[0]}")"
[[ $(uname -s) == Linux && $EUID != 0 ]] || { echo 'Chạy bằng tài khoản Linux thường, không dùng sudo cho cả script.' >&2; exit 1; }
command -v apt-get >/dev/null || { echo 'Script cài đặt hỗ trợ Mint/Ubuntu/Debian.' >&2; exit 1; }
sudo apt-get update
sudo apt-get install -y build-essential curl wget file git pkg-config libssl-dev libwebkit2gtk-4.1-dev libgtk-3-dev libayatana-appindicator3-dev librsvg2-dev libxdo-dev xdg-desktop-portal xdg-desktop-portal-gtk
# Rust is installed per user only if not already available.
export PATH="$HOME/.cargo/bin:$HOME/.local/bin:$PATH"
if ! command -v cargo >/dev/null || ! command -v rustc >/dev/null; then
  curl --proto '=https' --tlsv1.2 -sSf https://sh.rustup.rs | sh -s -- -y --profile minimal
fi
source scripts/linux-common.sh
if ! command -v node >/dev/null || ! node -e 'const [a,b]=process.versions.node.split(".").map(Number);if(a<22||(a===22&&b<13))process.exit(1)'; then
  if ! command -v nvm >/dev/null; then
    echo 'Cần Node.js >=22.13. Hãy cài NVM từ https://github.com/nvm-sh/nvm rồi chạy nvm install 24 và nvm alias default 24.' >&2
    exit 1
  fi
  set +u
  nvm install 24
  nvm alias default 24
  set -u
fi
check_linux
install_node_deps
printf '\nHoàn tất. Chạy: bash CHAY_DEV.sh\n'

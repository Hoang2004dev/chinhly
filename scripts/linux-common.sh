#!/usr/bin/env bash
# Shared by the Linux launch/build entry points. Source only in Bash.
ROOT="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"
export PATH="$HOME/.cargo/bin:$HOME/.local/bin:$PATH"
if [[ -s "${NVM_DIR:-$HOME/.nvm}/nvm.sh" ]]; then
  # NVM is not guaranteed to be safe under nounset.
  set +u
  source "${NVM_DIR:-$HOME/.nvm}/nvm.sh"
  set -u
fi
fail() { printf '\nLỗi: %s\n' "$*" >&2; exit 1; }
check_linux() {
  [[ $(uname -s) == Linux ]] || fail 'Script này dành cho Linux.'
  [[ $EUID != 0 ]] || fail 'Không chạy app/build bằng sudo. Chỉ apt cần sudo.'
  for cmd in node npm cargo rustc pkg-config; do
    command -v "$cmd" >/dev/null || fail "Thiếu $cmd. Chạy bash CAI_DAT_LINUX.sh."
  done
  node -e 'const [a,b]=process.versions.node.split(".").map(Number); if(a<22||(a===22&&b<13))process.exit(1)' || fail 'Cần Node.js >=22.13 (khuyên dùng Node 24 LTS).'
  for lib in webkit2gtk-4.1 gtk+-3.0 openssl; do
    pkg-config --exists "$lib" || fail "Thiếu $lib. Chạy bash CAI_DAT_LINUX.sh."
  done
  node scripts/check-source.mjs
}
install_node_deps() {
  # Invalidate on lockfile, Node ABI or platform changes; retain warm cache otherwise.
  local stamp current
  stamp=node_modules/.chinhly-linux-deps
  current="$(sha256sum package.json package-lock.json; node -p 'process.platform+"/"+process.arch+"/"+process.versions.modules+"/"+process.version'; npm --version)"
  if [[ ! -x node_modules/.bin/tauri || ! -x node_modules/.bin/vite || ! -f "$stamp" || $(cat "$stamp") != "$current" ]]; then
    npm ci --no-audit --no-fund
    printf '%s\n' "$current" > "$stamp"
  fi
}

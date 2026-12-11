#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/scripts/linux-common.sh"
check_linux
install_node_deps
# Do not disable hardware acceleration by default. For a blank/flickering window,
# opt in with WEBKIT_DISABLE_DMABUF_RENDERER=1 bash CHAY_DEV.sh.
exec npm run desktop:dev

#!/usr/bin/env bash
set -euo pipefail

usage() {
    printf '%s\n' \
        'Git Bash trên Windows 10/11 x64' \
        '  bash CAI_DAT_WIN.sh [thư-mục-release|tệp-setup.exe]' \
        '  bash CAI_DAT_WIN.sh --build [--portable-only|--online-installer]'
}

fail() {
    printf '%s\n' "$*" >&2
    exit 1
}

case "${1:-}" in
    -h|--help) usage; exit 0 ;;
esac
case "$(uname -s)" in
    MINGW*|MSYS*|CYGWIN*) ;;
    *) fail 'Mở script bằng Git Bash trên Windows.' ;;
esac

script_dir=$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd -P)
if [[ ${1:-} == --build ]]; then
    shift
    (( $# <= 1 )) || { usage >&2; exit 2; }
    build_args=()
    case "${1:-}" in
        '') ;;
        --portable-only) build_args+=(-PortableOnly) ;;
        --online-installer) build_args+=(-OnlineInstaller) ;;
        *) usage >&2; exit 2 ;;
    esac
    [[ -f "$script_dir/DONG_GOI_APP.bat" ]] || fail 'Chạy --build từ thư mục mã nguồn chinhly-hoang.'
    cd -- "$script_dir"
    MSYS2_ARG_CONV_EXCL='*' exec cmd.exe /d /c DONG_GOI_APP.bat "${build_args[@]}"
fi

(( $# <= 1 )) || { usage >&2; exit 2; }
shopt -s nullglob
selection=${1:-$script_dir}
case "$selection" in
    [A-Za-z]:*|'\\'*) selection=$(cygpath -u -- "$selection") || fail 'Không đọc được đường dẫn Windows.' ;;
esac
if (( $# == 0 )); then
    beside_script=("$script_dir"/*-setup.exe)
    if (( ${#beside_script[@]} == 0 )); then
        releases=("$script_dir"/RELEASE/R5_5_x64_*/)
        (( ${#releases[@]} > 0 )) || fail 'Chưa có release Windows. Giải nén bản Windows hoặc dùng --build từ mã nguồn.'
        selection=${releases[${#releases[@]}-1]}
    fi
fi

if [[ -d "$selection" ]]; then
    installers=("$selection"/*-setup.exe)
    (( ${#installers[@]} == 1 )) || fail 'Thư mục cần đúng một tệp *-setup.exe. Có thể chỉ định đường dẫn tệp cài cụ thể.'
    selection=${installers[0]}
fi
[[ -f "$selection" && "$selection" == *-setup.exe ]] || fail 'Không tìm thấy tệp *-setup.exe đã chọn.'

installer_dir=$(cd -- "$(dirname -- "$selection")" && pwd -P)
installer_name=$(basename -- "$selection")
if [[ -f "$installer_dir/SHA256SUMS.txt" ]]; then
    expected=''
    while IFS= read -r line || [[ -n "$line" ]]; do
        line=${line%$'\r'}
        if [[ $line =~ ^([[:xdigit:]]{64})\ \ (.+)$ && ${BASH_REMATCH[2]} == "$installer_name" ]]; then
            expected=${BASH_REMATCH[1],,}
            break
        fi
    done < "$installer_dir/SHA256SUMS.txt"
    [[ -n "$expected" ]] || fail 'SHA256SUMS.txt thiếu dòng của bộ cài.'
    (cd -- "$installer_dir" && printf '%s  %s\n' "$expected" "$installer_name" | sha256sum -c -) || fail 'SHA-256 của bộ cài sai.'
fi

exec "$installer_dir/$installer_name"

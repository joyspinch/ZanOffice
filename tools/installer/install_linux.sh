#!/usr/bin/env bash
set -euo pipefail

# Zan Office Linux Per-User Installer / Uninstaller (XDG, no root required)

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"

SOURCE_DIR=""
INSTALL_DIR="${XDG_DATA_HOME:-$HOME/.local/share}/ZanOffice"
APPS_DIR="${XDG_DATA_HOME:-$HOME/.local/share}/applications"
BIN_DIR="$HOME/.local/bin"
SKIP_ASSOC=0
UNINSTALL=0
REMOVE_USER_DATA=0

while [ $# -gt 0 ]; do
    case "$1" in
        --source-dir) SOURCE_DIR="$2"; shift 2 ;;
        --install-dir) INSTALL_DIR="$2"; shift 2 ;;
        --skip-assoc) SKIP_ASSOC=1; shift ;;
        --uninstall) UNINSTALL=1; shift ;;
        --remove-user-data) REMOVE_USER_DATA=1; shift ;;
        *) echo "Unknown option: $1" >&2; exit 1 ;;
    esac
done

DESKTOP_FILE="$APPS_DIR/zan-office.desktop"
BIN_LINK="$BIN_DIR/zan-office"

if [ "$UNINSTALL" -eq 1 ]; then
    rm -f "$DESKTOP_FILE" "$BIN_LINK"
    rm -rf "$INSTALL_DIR"
    if command -v update-desktop-database >/dev/null 2>&1 && [ -d "$APPS_DIR" ]; then
        update-desktop-database "$APPS_DIR" >/dev/null 2>&1 || true
    fi
    if [ "$REMOVE_USER_DATA" -eq 1 ]; then
        rm -rf "$HOME/.zan-office"
    fi
    echo "Zan Office uninstalled from: $INSTALL_DIR"
    exit 0
fi

if [ -z "$SOURCE_DIR" ]; then
    if [ -x "$SCRIPT_DIR/ZanOffice" ]; then
        SOURCE_DIR="$SCRIPT_DIR"
    elif [ -x "$REPO_ROOT/build/ZanOffice" ]; then
        SOURCE_DIR="$REPO_ROOT/build"
    else
        echo "ZanOffice binary not found. Pass --source-dir explicitly." >&2
        exit 1
    fi
fi

EXE_SRC="$SOURCE_DIR/ZanOffice"
if [ ! -x "$EXE_SRC" ]; then
    echo "ZanOffice binary not found or not executable: $EXE_SRC" >&2
    exit 1
fi

mkdir -p "$INSTALL_DIR" "$BIN_DIR"
cp -f "$EXE_SRC" "$INSTALL_DIR/ZanOffice"
chmod +x "$INSTALL_DIR/ZanOffice"

for f in "$SOURCE_DIR"/*.so "$SOURCE_DIR"/*.so.*; do
    [ -e "$f" ] && cp -f "$f" "$INSTALL_DIR/"
done
for opt in manifest.json trusted_signer.pub; do
    [ -f "$SOURCE_DIR/$opt" ] && cp -f "$SOURCE_DIR/$opt" "$INSTALL_DIR/$opt"
done

ln -sf "$INSTALL_DIR/ZanOffice" "$BIN_LINK"

if [ "$SKIP_ASSOC" -eq 0 ]; then
    mkdir -p "$APPS_DIR"
    cat > "$DESKTOP_FILE" <<EOF
[Desktop Entry]
Type=Application
Name=Zan Office
Comment=Zan Office Suite
Exec="$INSTALL_DIR/ZanOffice" %F
Terminal=false
Categories=Office;Spreadsheet;WordProcessor;Presentation;
MimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;application/vnd.openxmlformats-officedocument.wordprocessingml.document;application/vnd.openxmlformats-officedocument.presentationml.presentation;application/x-zan-bitable;
EOF
    if command -v xdg-mime >/dev/null 2>&1; then
        for mime in \
            application/vnd.openxmlformats-officedocument.spreadsheetml.sheet \
            application/vnd.openxmlformats-officedocument.wordprocessingml.document \
            application/vnd.openxmlformats-officedocument.presentationml.presentation \
            application/x-zan-bitable; do
            xdg-mime default zan-office.desktop "$mime" >/dev/null 2>&1 || true
        done
    fi
    if command -v update-desktop-database >/dev/null 2>&1; then
        update-desktop-database "$APPS_DIR" >/dev/null 2>&1 || true
    fi
fi

echo "Zan Office installed: $INSTALL_DIR/ZanOffice"

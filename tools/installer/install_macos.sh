#!/usr/bin/env bash
set -euo pipefail

# Zan Office macOS .app Bundle Installer / Uninstaller (~/Applications, no admin required)

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"

SOURCE_DIR=""
APP_DIR="$HOME/Applications/Zan Office.app"
SKIP_ASSOC=0
VERIFY_SIGNATURE=0
UNINSTALL=0
REMOVE_USER_DATA=0

while [ $# -gt 0 ]; do
    case "$1" in
        --source-dir) SOURCE_DIR="$2"; shift 2 ;;
        --app-dir) APP_DIR="$2"; shift 2 ;;
        --skip-assoc) SKIP_ASSOC=1; shift ;;
        --verify-signature) VERIFY_SIGNATURE=1; shift ;;
        --uninstall) UNINSTALL=1; shift ;;
        --remove-user-data) REMOVE_USER_DATA=1; shift ;;
        *) echo "Unknown option: $1" >&2; exit 1 ;;
    esac
done

LSREGISTER="/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister"

if [ "$UNINSTALL" -eq 1 ]; then
    if [ -x "$LSREGISTER" ] && [ -d "$APP_DIR" ]; then
        "$LSREGISTER" -u "$APP_DIR" >/dev/null 2>&1 || true
    fi
    rm -rf "$APP_DIR"
    if [ "$REMOVE_USER_DATA" -eq 1 ]; then
        rm -rf "$HOME/.zan-office"
    fi
    echo "Zan Office uninstalled from: $APP_DIR"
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

if [ "$VERIFY_SIGNATURE" -eq 1 ]; then
    codesign --verify --strict "$EXE_SRC" || { echo "Code signature verification failed: $EXE_SRC" >&2; exit 1; }
fi

if [ -f "$SOURCE_DIR/manifest.json" ] && command -v python3 >/dev/null 2>&1; then
    python3 - "$SOURCE_DIR/manifest.json" "$EXE_SRC" <<'PYEOF'
import hashlib, json, sys
manifest_path, exe_path = sys.argv[1], sys.argv[2]
m = json.load(open(manifest_path, encoding="utf-8"))
for entry in m.get("files", []):
    if entry.get("path") in ("ZanOffice", "Contents/MacOS/ZanOffice"):
        expected = entry.get("sha256", "").lower()
        actual = hashlib.sha256(open(exe_path, "rb").read()).hexdigest().lower()
        if expected and actual != expected:
            sys.stderr.write(f"SHA-256 mismatch for ZanOffice: expected {expected}, got {actual}\n")
            sys.exit(1)
PYEOF
fi

CONTENTS_DIR="$APP_DIR/Contents"
MACOS_DIR="$CONTENTS_DIR/MacOS"
FRAMEWORKS_DIR="$CONTENTS_DIR/Frameworks"
RESOURCES_DIR="$CONTENTS_DIR/Resources"

mkdir -p "$MACOS_DIR" "$FRAMEWORKS_DIR" "$RESOURCES_DIR"
cp -f "$EXE_SRC" "$MACOS_DIR/ZanOffice"
chmod +x "$MACOS_DIR/ZanOffice"

for f in "$SOURCE_DIR"/*.dylib; do
    [ -e "$f" ] && cp -f "$f" "$MACOS_DIR/"
done
for opt in manifest.json trusted_signer.pub; do
    [ -f "$SOURCE_DIR/$opt" ] && cp -f "$SOURCE_DIR/$opt" "$MACOS_DIR/$opt"
done

cat > "$CONTENTS_DIR/Info.plist" <<'EOF'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleName</key>
    <string>Zan Office</string>
    <key>CFBundleDisplayName</key>
    <string>Zan Office</string>
    <key>CFBundleIdentifier</key>
    <string>com.zan.office</string>
    <key>CFBundleVersion</key>
    <string>1.0.0</string>
    <key>CFBundleShortVersionString</key>
    <string>1.0.0</string>
    <key>CFBundlePackageType</key>
    <string>APPL</string>
    <key>CFBundleExecutable</key>
    <string>ZanOffice</string>
    <key>NSHighResolutionCapable</key>
    <true/>
    <key>CFBundleDocumentTypes</key>
    <array>
        <dict>
            <key>CFBundleTypeName</key>
            <string>Zan Office Spreadsheet</string>
            <key>CFBundleTypeExtensions</key>
            <array><string>xlsx</string></array>
            <key>CFBundleTypeRole</key>
            <string>Editor</string>
        </dict>
        <dict>
            <key>CFBundleTypeName</key>
            <string>Zan Office Document</string>
            <key>CFBundleTypeExtensions</key>
            <array><string>docx</string></array>
            <key>CFBundleTypeRole</key>
            <string>Editor</string>
        </dict>
        <dict>
            <key>CFBundleTypeName</key>
            <string>Zan Office Presentation</string>
            <key>CFBundleTypeExtensions</key>
            <array><string>pptx</string></array>
            <key>CFBundleTypeRole</key>
            <string>Editor</string>
        </dict>
        <dict>
            <key>CFBundleTypeName</key>
            <string>Zan Office Bitable</string>
            <key>CFBundleTypeExtensions</key>
            <array><string>zbit</string></array>
            <key>CFBundleTypeRole</key>
            <string>Editor</string>
        </dict>
        <dict>
            <key>CFBundleTypeName</key>
            <string>Zan Office Workflow</string>
            <key>CFBundleTypeExtensions</key>
            <array><string>zanflow</string></array>
            <key>CFBundleTypeRole</key>
            <string>Editor</string>
        </dict>
    </array>
</dict>
</plist>
EOF

if [ "$SKIP_ASSOC" -eq 0 ] && [ -x "$LSREGISTER" ]; then
    "$LSREGISTER" -f "$APP_DIR" >/dev/null 2>&1 || true
fi

echo "Zan Office bundle installed: $APP_DIR"

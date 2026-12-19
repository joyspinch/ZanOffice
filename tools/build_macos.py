"""Cross-compile and package Zan Office for macOS (.app bundle + .tar.gz)."""

import argparse
import io
import shutil
import struct
import subprocess
import tarfile
import tempfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
APP_NAME = "Zan Office"
EXEC_NAME = "ZanOffice"
BUNDLE_ID = "com.zan.office"
APP_VERSION = "1.0.0"


def sources(root):
    if not root.is_dir():
        raise SystemExit(f"Missing source directory: {root}")
    files = sorted(root.rglob("*.zan"))
    if not files:
        raise SystemExit(f"No Zan sources in: {root}")
    return files


def build_icns(png_path: Path, icns_path: Path):
    """Build a standard Apple ICNS container from a square RGBA PNG (requires Pillow)."""
    from PIL import Image

    img = Image.open(png_path).convert("RGBA")
    # Standard PNG-encoded ICNS chunk types supported since macOS 10.7+
    specs = [
        (b"icp4", 16),
        (b"icp5", 32),
        (b"icp6", 64),
        (b"ic07", 128),
        (b"ic08", 256),
        (b"ic09", 512),
    ]
    chunks = bytearray()
    for tag, dim in specs:
        resized = img if img.size == (dim, dim) else img.resize((dim, dim), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        resized.save(buf, format="PNG")
        payload = buf.getvalue()
        chunks.extend(tag)
        chunks.extend(struct.pack(">I", 8 + len(payload)))
        chunks.extend(payload)
    header = b"icns" + struct.pack(">I", 8 + len(chunks))
    icns_path.write_bytes(header + bytes(chunks))


def write_info_plist(plist_path: Path):
    plist = f"""<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleDevelopmentRegion</key>
    <string>zh_CN</string>
    <key>CFBundleExecutable</key>
    <string>{EXEC_NAME}</string>
    <key>CFBundleIdentifier</key>
    <string>{BUNDLE_ID}</string>
    <key>CFBundleInfoDictionaryVersion</key>
    <string>6.0</string>
    <key>CFBundleName</key>
    <string>{APP_NAME}</string>
    <key>CFBundleDisplayName</key>
    <string>{APP_NAME}</string>
    <key>CFBundlePackageType</key>
    <string>APPL</string>
    <key>CFBundleShortVersionString</key>
    <string>{APP_VERSION}</string>
    <key>CFBundleVersion</key>
    <string>{APP_VERSION}</string>
    <key>CFBundleIconFile</key>
    <string>{EXEC_NAME}.icns</string>
    <key>LSMinimumSystemVersion</key>
    <string>11.0</string>
    <key>NSHighResolutionCapable</key>
    <true/>
    <key>NSSupportsAutomaticGraphicsSwitching</key>
    <true/>
    <key>CFBundleDocumentTypes</key>
    <array>
        <dict>
            <key>CFBundleTypeName</key>
            <string>Zan Office Document</string>
            <key>CFBundleTypeRole</key>
            <string>Editor</string>
            <key>CFBundleTypeExtensions</key>
            <array>
                <string>xlsx</string>
                <string>docx</string>
                <string>pptx</string>
                <string>zbit</string>
                <string>zanflow</string>
            </array>
        </dict>
    </array>
</dict>
</plist>
"""
    plist_path.write_text(plist, encoding="utf-8")


def package_app(binary: Path, app_dir: Path, icon_png: Path, tar_out: Path):
    if app_dir.exists():
        shutil.rmtree(app_dir)
    macos_dir = app_dir / "Contents/MacOS"
    res_dir = app_dir / "Contents/Resources"
    macos_dir.mkdir(parents=True, exist_ok=True)
    res_dir.mkdir(parents=True, exist_ok=True)

    dst_bin = macos_dir / EXEC_NAME
    shutil.copyfile(binary, dst_bin)
    write_info_plist(app_dir / "Contents/Info.plist")
    if icon_png.is_file():
        build_icns(icon_png, res_dir / f"{EXEC_NAME}.icns")

    if tar_out is not None:
        tar_out.parent.mkdir(parents=True, exist_ok=True)
        with tarfile.open(tar_out, "w:gz") as tf:
            for item in sorted(app_dir.rglob("*")):
                rel = Path(f"{APP_NAME}.app") / item.relative_to(app_dir)
                ti = tf.gettarinfo(str(item), arcname=rel.as_posix())
                ti.uid = 0
                ti.gid = 0
                ti.uname = "root"
                ti.gname = "wheel"
                if item.is_dir():
                    ti.mode = 0o755
                    tf.addfile(ti)
                else:
                    ti.mode = 0o755 if item == dst_bin else 0o644
                    with item.open("rb") as f:
                        tf.addfile(ti, f)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--arch", choices=["x64", "arm64"], default="x64")
    parser.add_argument("--sdk", type=Path, default=ROOT.parent / "zan-lang")
    parser.add_argument("--output-dir", type=Path, default=ROOT / "build")
    parser.add_argument("--oz", action="store_true", help="use -Oz aggressive size optimization")
    parser.add_argument("--skip-compile", action="store_true", help="only repackage an existing Mach-O binary")
    parser.add_argument("--timings", action="store_true")
    args = parser.parse_args()

    sdk = args.sdk.resolve()
    compiler = sdk / "build/zanc.exe"
    if not compiler.is_file():
        fallback = sdk / "build/zanc2.exe"
        if fallback.is_file():
            compiler = fallback
        else:
            raise SystemExit(f"Missing SDK compiler: {compiler}")

    packages = sdk / "packages"
    skins = packages / "Zan.Gui/skins"
    icons = packages / "Zan.Gui/src/Zan/Gui/icons"
    out_dir = args.output_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    raw_bin = out_dir / f"{EXEC_NAME}-macos-{args.arch}"
    app_dir = out_dir / f"{EXEC_NAME}-macos-{args.arch}.app"
    tar_out = out_dir / f"{EXEC_NAME}-macos-{args.arch}.tar.gz"

    if not args.skip_compile:
        with tempfile.TemporaryDirectory(prefix="zan-office-macos-") as td:
            files = sources(ROOT / "packages") + sources(ROOT / "app/ZanOffice")
            rsp = Path(td) / "office.rsp"
            rsp.write_text("\n".join(f'"{p.as_posix()}"' for p in sorted(files)), encoding="utf-8")
            build_flags = ["--publish", "-Oz"] if args.oz else ["--publish"]
            cmd = [
                str(compiler),
                "@" + str(rsp),
                "--target", f"macos-{args.arch}",
                "--auto-stdlib",
                "--pkg-dir", str(packages),
                "--embed", str(skins) + "=skins",
                "--embed", str(icons) + "=icons",
                *build_flags,
            ]
            if args.timings:
                cmd.append("--timings")
            cmd.extend(["-o", str(raw_bin)])
            res = subprocess.run(cmd, cwd=ROOT)
            if res.returncode != 0:
                return res.returncode

    if not raw_bin.is_file():
        raise SystemExit(f"Missing Mach-O binary: {raw_bin}")

    icon_png = ROOT / "packages/Zan.Office.UI/assets/ui/icons/icon_app.png"
    package_app(raw_bin, app_dir, icon_png, tar_out)
    print(f"Packaged app bundle : {app_dir}")
    print(f"Packaged tarball    : {tar_out} ({tar_out.stat().st_size / 1024 / 1024:.2f} MiB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Build or cross-compile, sign, notarize, and package Zan Office for macOS (.app / .tar.gz / .dmg)."""

import argparse
import hashlib
import io
import platform
import runpy
import shutil
import struct
import subprocess
import sys
import tarfile
import tempfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
_bw = runpy.run_path(str(ROOT / "tools/build_windows.py"))
compiler_environment = _bw["compiler_environment"]
resolve_sdk_package = _bw["resolve_sdk_package"]
sdk_search_roots = _bw["sdk_search_roots"]
APP_NAME = "Zan Office"
EXEC_NAME = "ZanOffice"
BUNDLE_ID = "com.zan.office"
APP_VERSION = "1.0.0"


def default_arch():
    if sys.platform == "darwin" and platform.machine().lower() in ("arm64", "aarch64"):
        return "arm64"
    return "x64"


def resolve_compiler(sdk: Path, explicit: Path | None) -> Path:
    if explicit is not None:
        compiler = explicit.resolve()
        if not compiler.is_file():
            raise SystemExit(f"Missing SDK compiler: {compiler}")
        return compiler
    candidates = ["zanc.exe", "zanc2.exe"] if sys.platform == "win32" else ["zanc", "zanc2", "zanc.exe", "zanc2.exe"]
    for name in candidates:
        candidate = sdk / "build" / name
        if candidate.is_file():
            return candidate
    raise SystemExit(f"Missing SDK compiler under: {sdk / 'build'}")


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


def write_info_plist(plist_path: Path, version: str = APP_VERSION):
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
    <string>{version}</string>
    <key>CFBundleVersion</key>
    <string>{version}</string>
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


def write_sha256_sidecar(artifact: Path) -> Path:
    digest = hashlib.sha256(artifact.read_bytes()).hexdigest()
    sidecar = artifact.with_name(artifact.name + ".sha256")
    sidecar.write_text(f"{digest}  {artifact.name}\n", encoding="utf-8")
    return sidecar


def sign_and_verify_bundle(app_dir: Path, identity: str, entitlements: Path | None = None):
    cmd = ["codesign", "--force", "--deep", "--options", "runtime", "--timestamp", "--sign", identity]
    if entitlements is not None:
        if not entitlements.is_file():
            raise SystemExit(f"Missing entitlements file: {entitlements}")
        cmd.extend(["--entitlements", str(entitlements)])
    cmd.append(str(app_dir))
    subprocess.run(cmd, check=True)
    subprocess.run(["codesign", "--verify", "--deep", "--strict", str(app_dir)], check=True)


def notarize_artifact(artifact: Path, keychain_profile: str, staple_target: Path | None = None):
    subprocess.run([
        "xcrun", "notarytool", "submit", str(artifact),
        "--keychain-profile", keychain_profile, "--wait",
    ], check=True)
    target = staple_target if staple_target is not None else artifact
    subprocess.run(["xcrun", "stapler", "staple", str(target)], check=True)


def create_dmg(app_dir: Path, dmg_out: Path):
    if dmg_out.exists():
        dmg_out.unlink()
    with tempfile.TemporaryDirectory(prefix="zan-office-dmg-") as td:
        stage = Path(td) / f"{APP_NAME}.app"
        shutil.copytree(app_dir, stage, symlinks=True)
        subprocess.run([
            "hdiutil", "create", "-volname", APP_NAME,
            "-srcfolder", td, "-ov", "-format", "UDZO", str(dmg_out),
        ], check=True)


def package_app(
    binary: Path,
    app_dir: Path,
    icon_png: Path,
    tar_out: Path,
    version: str = APP_VERSION,
    manifest_path: Path | None = None,
    trusted_signer_path: Path | None = None,
    sign_identity: str | None = None,
    entitlements: Path | None = None,
    dmg_out: Path | None = None,
    notarize_profile: str | None = None,
):
    if app_dir.exists():
        shutil.rmtree(app_dir)
    macos_dir = app_dir / "Contents/MacOS"
    res_dir = app_dir / "Contents/Resources"
    macos_dir.mkdir(parents=True, exist_ok=True)
    res_dir.mkdir(parents=True, exist_ok=True)

    dst_bin = macos_dir / EXEC_NAME
    shutil.copyfile(binary, dst_bin)
    dst_bin.chmod(0o755)
    if manifest_path is not None and manifest_path.is_file():
        shutil.copyfile(manifest_path, macos_dir / "manifest.json")
    if trusted_signer_path is not None and trusted_signer_path.is_file():
        shutil.copyfile(trusted_signer_path, macos_dir / "trusted_signer.pub")
    write_info_plist(app_dir / "Contents/Info.plist", version=version)
    if icon_png.is_file():
        build_icns(icon_png, res_dir / f"{EXEC_NAME}.icns")

    if sign_identity:
        sign_and_verify_bundle(app_dir, sign_identity, entitlements=entitlements)

    if dmg_out is not None:
        dmg_out.parent.mkdir(parents=True, exist_ok=True)
        create_dmg(app_dir, dmg_out)
        if notarize_profile:
            notarize_artifact(dmg_out, notarize_profile, staple_target=dmg_out)
        write_sha256_sidecar(dmg_out)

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
        if notarize_profile and dmg_out is None:
            notarize_artifact(tar_out, notarize_profile, staple_target=app_dir)
        write_sha256_sidecar(tar_out)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--arch", choices=["x64", "arm64"], default=default_arch())
    parser.add_argument("--sdk", type=Path, default=ROOT.parent / "zan-lang")
    parser.add_argument("--compiler", type=Path, help="explicit path to zanc / zanc2")
    parser.add_argument("--output-dir", type=Path, default=ROOT / "build")
    parser.add_argument("--version", default=APP_VERSION, help="bundle CFBundleShortVersionString / CFBundleVersion")
    parser.add_argument("--sign-identity", help="macOS codesign Developer ID Application identity")
    parser.add_argument("--entitlements", type=Path, default=ROOT / "tools/installer/entitlements_macos.plist", help="hardened runtime entitlements plist")
    parser.add_argument("--notarize-profile", help="notarytool keychain profile name for Apple notarization")
    parser.add_argument("--dmg", action="store_true", help="also package a compressed .dmg disk image")
    parser.add_argument("--manifest", type=Path, help="optional signed manifest.json to bundle in Contents/MacOS")
    parser.add_argument("--trusted-signer", type=Path, help="optional trusted_signer.pub to bundle in Contents/MacOS")
    parser.add_argument("--dev", action="store_true", help="fast unoptimized -O0 build for local iteration")
    parser.add_argument("--oz", action="store_true", help="use -Oz aggressive size optimization")
    parser.add_argument("--strict-null", action="store_true", help="enforce --strict-null (E3108) during --publish builds")
    parser.add_argument("--check-only", action="store_true", help="type-check all sources without codegen/link")
    parser.add_argument("--skip-compile", action="store_true", help="only repackage an existing Mach-O binary")
    parser.add_argument("--timings", action="store_true")
    args = parser.parse_args()
    if args.notarize_profile and not args.sign_identity:
        parser.error("--notarize-profile requires --sign-identity")

    sdk = args.sdk.resolve()
    compiler = resolve_compiler(sdk, args.compiler)

    gui_pkg = resolve_sdk_package(sdk, "Zan.Gui")
    charts_pkg = resolve_sdk_package(sdk, "Zan.Gui.Charts")
    skins = gui_pkg / "skins"
    icons = gui_pkg / "src/Zan/Gui/icons"
    chart_themes = charts_pkg / "src/Zan/Gui/Charts/themes"
    earthrise = ROOT / "app/ZanOffice/earthrise"
    for required in (skins / "base.css", icons / "tabler.json", earthrise / "cover.jpg"):
        if not required.is_file():
            raise SystemExit(f"Missing required embed resource: {required}")

    out_dir = args.output_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    raw_bin = out_dir / f"{EXEC_NAME}-macos-{args.arch}"
    app_dir = out_dir / f"{EXEC_NAME}-macos-{args.arch}.app"
    tar_out = out_dir / f"{EXEC_NAME}-macos-{args.arch}.tar.gz"

    if not args.skip_compile:
        with tempfile.TemporaryDirectory(prefix="zan-office-macos-") as td:
            files = sources(ROOT / "packages") + sources(ROOT / "app/ZanOffice") + _bw["pdf_metrics_sources"](sdk)
            rsp = Path(td) / "office.rsp"
            rsp.write_text("\n".join(f'"{p.as_posix()}"' for p in sorted(files)), encoding="utf-8")
            if args.dev and not args.oz:
                build_flags = ["-O0"]
            elif args.oz:
                build_flags = ["--publish", "-Oz"] + ([] if args.strict_null else ["--no-strict-null"])
            else:
                build_flags = ["--publish"] + ([] if args.strict_null else ["--no-strict-null"])
            native_host = sys.platform == "darwin" and args.arch == default_arch()
            cmd = [
                str(compiler),
                "@" + str(rsp),
                "--auto-stdlib",
                "--no-packages",
            ]
            for root in sdk_search_roots(sdk):
                cmd.extend(["--search-root", str(root)])
            if not native_host:
                cmd.extend(["--target", f"macos-{args.arch}"])
            if args.check_only:
                cmd.append("--check-only")
            else:
                cmd.extend([
                    "--embed", str(skins) + "=skins",
                    "--embed", str(icons) + "=icons",
                    "--embed", str(chart_themes) + "=chartthemes",
                    "--embed", str(earthrise) + "=earthrise",
                    *build_flags,
                ])
                if args.timings:
                    cmd.append("--timings")
                cmd.extend(["-o", str(raw_bin)])
            env = compiler_environment(sdk, strict=False)
            res = subprocess.run(cmd, cwd=ROOT, env=env)
            if res.returncode != 0:
                return res.returncode
            if args.check_only:
                return 0

    if not raw_bin.is_file():
        raise SystemExit(f"Missing Mach-O binary: {raw_bin}")

    icon_png = ROOT / "packages/Zan.Office.UI/assets/ui/icons/icon_app.png"
    dmg_out = (out_dir / f"{EXEC_NAME}-macos-{args.arch}.dmg") if args.dmg else None
    entitlements = args.entitlements if (args.sign_identity and args.entitlements and args.entitlements.is_file()) else None
    package_app(
        raw_bin,
        app_dir,
        icon_png,
        tar_out,
        version=args.version,
        manifest_path=args.manifest,
        trusted_signer_path=args.trusted_signer,
        sign_identity=args.sign_identity,
        entitlements=entitlements,
        dmg_out=dmg_out,
        notarize_profile=args.notarize_profile,
    )
    print(f"Packaged app bundle : {app_dir}")
    print(f"Packaged tarball    : {tar_out} ({tar_out.stat().st_size / 1024 / 1024:.2f} MiB)")
    if dmg_out is not None and dmg_out.is_file():
        print(f"Packaged disk image : {dmg_out} ({dmg_out.stat().st_size / 1024 / 1024:.2f} MiB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

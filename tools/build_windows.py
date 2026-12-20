"""Build the Windows desktop application from the Zan SDK source tree."""

import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import subprocess
import sys
from functools import lru_cache
import tempfile
import time
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
LOCK = Path(__file__).with_name("windows-sdk.lock.json")
SDK_PACKAGES = (
    "Account Account.UI Ai AppUpdate Barcode Bitable.Core Collab Data DataFrame Desktop Diagnostics Docx Drawing Formats Globalization "
    "Gui Gui.Charts Gui.DataTable Gui.Markup Gui.Testing Gui.Workflow Gui.Workplace IO Json Linq Net "
    "Office.Collab Office.Collab.Net Office.Core Office.Format Office.Pdf Office.Workflow "
    "Pdf Pptx Security Text TextLayout Workflow Xml Xlsx"
).split()


@lru_cache(maxsize=None)
def compiler_options(compiler):
    help_text = subprocess.check_output([str(compiler), "--help"], stderr=subprocess.STDOUT,
                                        text=True, encoding="utf-8", errors="replace")
    return frozenset(re.findall(r"--[a-z][a-z0-9-]*", help_text))


def publish_flags(compiler, strict_null, gui_gate=False):
    options = compiler_options(compiler)
    checks = ["--strict-bounds", "--strict-arithmetic", "--strict-parse", "--strict-string-throws",
              "--strict-throws", "--strict-tasks", "--strict-sendable"]
    # The locked Windows compiler predates separate release checks. Keep its
    # full --publish mode instead of passing unknown switches or dropping checks.
    if gui_gate and all(flag in options for flag in checks):
        return checks + (["--strict-null"] if strict_null else [])
    flags = ["--publish"]
    if strict_null:
        flags.append("--strict-null")
    elif "--no-strict-null" in options:
        flags.append("--no-strict-null")
    return flags


def resolve_sdk_package(sdk: Path, pkg_name: str) -> Path:
    """Resolve Zan.<Name> from sdk/packages first, then sibling zan-packages-split/<kebab>."""
    full_name = pkg_name if pkg_name.startswith("Zan.") else f"Zan.{pkg_name}"
    direct = sdk / "packages" / full_name
    if direct.is_dir():
        return direct
    kebab = full_name.lower().replace(".", "-")
    split = sdk.parent / "zan-packages-split" / kebab
    if split.is_dir():
        return split
    return direct


def sdk_package_src(sdk: Path, pkg_name: str) -> Path:
    return resolve_sdk_package(sdk, pkg_name) / "src"


def pdf_metrics_sources(sdk):
    # Unmodified MIT source from joyspinch/zan-office-pdf at
    # 3d0c78f6a6ab223773cef27aaa2088c856fb3ee0. Remove when the toolchain
    # package lock includes that revision. Never edit the exported SDK.
    filename = "PdfCanonicalMetrics.zan"
    if (sdk_package_src(sdk, "Zan.Office.Pdf") / "Zan/Office/Pdf" / filename).is_file():
        return []
    return [ROOT / "tools/compat/zan-office-pdf" / filename]


def sdk_search_roots(sdk: Path) -> list[Path]:
    roots = []
    for name in SDK_PACKAGES:
        src = sdk_package_src(sdk, name)
        if src.is_dir():
            roots.append(src)
    return roots


def sources(root):
    if not root.is_dir():
        raise SystemExit(f"Missing source directory: {root}")
    files = sorted(root.rglob("*.zan"))
    if not files:
        raise SystemExit(f"No Zan sources in: {root}")
    return files


def digest_tree(root, files):
    digest = hashlib.sha256()
    for path in sorted(files, key=lambda p: p.relative_to(root).as_posix()):
        data = path.read_bytes()
        if path.suffix.lower() in {".zan", ".pkg", ".css", ".json", ".bundle", ".libs"}:
            data = data.replace(b"\r\n", b"\n")
        digest.update(path.relative_to(root).as_posix().encode() + b"\0")
        digest.update(hashlib.sha256(data).digest())
    return digest.hexdigest()


def compiler_environment(sdk, strict=True):
    # zanc otherwise also searches for runtime sources next to the compiler executable.
    runtime = sdk / "src/runtime"
    accel = sdk / "src/accel"
    for required in (runtime / "Core/CoreAbi.zan", runtime / "timer/rt_timer_abi.zan",
                     accel / "HwCpu.zan", accel / "HwAes.zan"):
        if not required.is_file():
            raise SystemExit(f"Missing SDK runtime input: {required}")
    env = dict(os.environ, ZAN_STDLIB_DIR=str(sdk / "stdlib"), ZAN_RUNTIME_SRC=str(runtime),
               ZAN_ACCEL_SRC=str(accel))
    if sys.platform == "darwin":
        llvm_candidates = [
            Path.home() / ".homebrew/opt/llvm/lib",
            Path("/opt/homebrew/opt/llvm/lib"),
            Path("/usr/local/opt/llvm/lib"),
        ]
        cache = sdk / "build/CMakeCache.txt"
        if cache.is_file():
            for line in cache.read_text(encoding="utf-8", errors="ignore").splitlines():
                if line.startswith("LLVM_DIR:") and "=" in line:
                    llvm_dir = Path(line.split("=", 1)[1].strip())
                    # .../opt/llvm/lib/cmake/llvm -> .../opt/llvm/lib
                    if len(llvm_dir.parents) >= 2:
                        llvm_candidates.insert(0, llvm_dir.parents[1])
                    break
        existing = [p for p in env.get("DYLD_LIBRARY_PATH", "").split(":") if p]
        path_parts = [p for p in env.get("PATH", "").split(":") if p]
        for cand in llvm_candidates:
            if (cand / "libLLVM.dylib").is_file():
                if str(cand) not in existing:
                    existing.insert(0, str(cand))
                bin_dir = cand.parent / "bin"
                if bin_dir.is_dir() and str(bin_dir) not in path_parts:
                    path_parts.insert(0, str(bin_dir))
                break
        if existing:
            env["DYLD_LIBRARY_PATH"] = ":".join(existing)
        if path_parts:
            env["PATH"] = ":".join(path_parts)
    if strict:
        # These linker overrides can replace or extend the runtime outside the verified SDK.
        env.pop("ZAN_RUNTIME_OBJ", None)
        env.pop("ZAN_RUNTIME_EXTRA_OBJS", None)
    return env


def windows_linker_inputs(compiler):
    # RuntimeLocator.FindBundledMinGwLld checks rt_cache first, then the executable directory.
    for base in (compiler.parent / "rt_cache", compiler.parent):
        linker = base / "ld.lld.exe"
        libs = base / "mingw/lib"
        if linker.is_file() and (libs / "crt2.o").is_file() and (libs / "libmingw32.a").is_file():
            return {"sdk/build/ld.lld.exe": hashlib.sha256(linker.read_bytes()).hexdigest(),
                    "sdk/build/mingw/lib": digest_tree(libs, (p for p in libs.iterdir()
                                                             if p.is_file() and p.suffix.lower() in {".a", ".o"}))}
    raise SystemExit(f"Missing Windows linker or MinGW libraries alongside {compiler}. "
                     "Use --compiler with the original SDK build/zanc.exe path.")


def sdk_inputs(sdk, compiler):
    packages = sdk / "packages"
    inputs = {"sdk/build/zanc.exe": hashlib.sha256(compiler.read_bytes()).hexdigest(),
              "sdk/stdlib": digest_tree(sdk / "stdlib", sources(sdk / "stdlib"))}
    inputs.update(windows_linker_inputs(compiler))
    for folder in ("src/runtime", "src/accel"):
        inputs[f"sdk/{folder}"] = digest_tree(sdk / folder, sources(sdk / folder))
    for name in SDK_PACKAGES:
        package = packages / f"Zan.{name}"
        manifest = package / "zan.pkg"
        if not manifest.is_file():
            raise SystemExit(f"Missing SDK manifest: {manifest}")
        files = sources(package / "src") + [manifest]
        if name == "Gui.Charts":
            files.extend(p for p in (package / "src/Zan/Gui/Charts/themes").rglob("*") if p.is_file())
        files.extend(p for p in package.glob("src/**/drivers/win-x64/**/*") if p.is_file())
        inputs[f"sdk/Zan.{name}"] = digest_tree(package, files)
    for folder in (packages / "Zan.Gui/skins", packages / "Zan.Gui/src/Zan/Gui/icons"):
        inputs[f"sdk/Zan.Gui/{folder.name}"] = digest_tree(folder, (p for p in folder.rglob("*") if p.is_file()))
    return inputs


def read_lock(path=None):
    source = path if path is not None else LOCK
    lock = json.loads(source.read_text(encoding="utf-8"))
    if lock.get("version") != 2 or not re.fullmatch("[0-9a-f]{40}", lock.get("revision", "")):
        raise SystemExit(f"Invalid SDK lock format or revision: {source}")
    return lock


def changed_inputs(left, right):
    return sorted(key for key in left.keys() | right.keys() if left.get(key) != right.get(key))


def verify_sdk(sdk, compiler, lock):
    actual = sdk_inputs(sdk, compiler)
    locked = lock["inputs"]
    changed = changed_inputs(actual, locked)
    if changed:
        raise SystemExit(f"SDK inputs differ from {lock['revision']}:\n  " + "\n  ".join(changed))
    print(f"Verified {len(actual)} SDK inputs at {lock['revision']}", flush=True)


def resolve_revision(repo, ref):
    return subprocess.check_output(["git", "-C", str(repo), "rev-parse", "--verify", "--end-of-options",
                                    ref + "^{commit}"], text=True).strip()


def package_digest(folder):
    """zan-pm ContentStore v1, exact bytes including files outside the Office build."""
    h = hashlib.sha256(b"zan-pkg-tree-v1\n")
    pending = [folder]
    files = []
    while pending:
        path = pending.pop()
        info = path.lstat()
        if stat.S_ISLNK(info.st_mode) or getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT:
            raise ValueError(f"Linked package path: {path}")
        if stat.S_ISDIR(info.st_mode):
            pending.extend(path.iterdir())
        elif stat.S_ISREG(info.st_mode):
            files.append(path.relative_to(folder).as_posix())
        else:
            raise ValueError(f"Invalid package file: {path}")
    for rel in sorted(files):
        data = (folder / rel).read_bytes()
        h.update(b"F " + rel.encode() + b"\0" + str(len(data)).encode() + b"\0")
        h.update(data)
        h.update(b"\n")
    return "sha256:" + h.hexdigest()


def snapshot_packages(repo, staged, tmp):
    lock = json.loads((staged / "tools/sdk_packages/zan.lock").read_text(encoding="utf-8-sig"))
    if lock.get("lockfileVersion") != 1 or lock.get("name") != "Zan.Toolchain.Packages":
        raise SystemExit("Unsupported SDK package lock")
    items = {p["name"]: p for p in lock["packages"]}
    if len(items) != len(lock["packages"]):
        raise SystemExit("Duplicate SDK package")
    pins = []
    invalid = []
    for suffix in SDK_PACKAGES:
        name = "Zan." + suffix
        item = items.get(name, {})
        commit, digest = item.get("gitCommit", ""), item.get("integrity", "")
        match = re.fullmatch(r"github:[A-Za-z0-9-]+/([A-Za-z0-9][A-Za-z0-9_-]*)#main", item.get("source", ""))
        if not match or not re.fullmatch("[0-9a-f]{40}", commit) or not re.fullmatch("sha256:[0-9a-f]{64}", digest):
            invalid.append(name)
        else:
            pins.append((name, commit, digest, match[1]))
    if invalid:
        raise SystemExit("Missing or invalid SDK package pins in tools/sdk_packages/zan.lock: " + ", ".join(invalid))
    for name, commit, digest, repository in pins:
        dest = staged / "packages" / name
        installed = repo / "packages" / name
        if installed.is_dir() and package_digest(installed) == digest:
            shutil.copytree(installed, dest, symlinks=True)
        else:
            # Never check out a developer branch or execute scripts from the audited revision.
            source = repo.parent / "zan-packages-split" / repository
            archive = Path(tmp).resolve() / "package.zip"
            if not (source / ".git").exists() or subprocess.run(
                    ["git", "-c", "core.autocrlf=false", "-C", str(source), "archive", "--format=zip", "-0", "-o", str(archive), commit]
            ).returncode:
                raise SystemExit(f"Restore {name} at {commit} using scripts/restore_sdk_packages.py "
                                 f"or fetch the pinned commit in {source}")
            with zipfile.ZipFile(archive) as bundle:
                bundle.extractall(dest)
        if package_digest(dest) != digest:
            raise SystemExit(f"SDK package integrity mismatch: {name} at {commit}")


def snapshot(repo, revision, tmp):
    # Only use resolved commit IDs, independent of the index and local edits.
    archive = Path(tmp).resolve() / "sdk.zip"
    staged = Path(tmp) / "sdk"
    split = subprocess.run(["git", "-C", str(repo), "cat-file", "-e", revision + ":tools/sdk_packages/zan.lock"],
                           stderr=subprocess.DEVNULL).returncode == 0
    paths = ["tools/sdk_packages/zan.lock"] if split else [f"packages/Zan.{p}" for p in SDK_PACKAGES]
    subprocess.run(["git", "-C", str(repo), "archive", "--format=zip", "-0", "-o", str(archive), revision,
                    "--", "stdlib", "src/runtime", "src/accel", *paths], check=True)
    with zipfile.ZipFile(archive) as bundle:
        bundle.extractall(staged)
    if split:
        snapshot_packages(repo, staged, tmp)
    return staged


def revision_inputs(repo, compiler, revision):
    with tempfile.TemporaryDirectory() as tmp:
        return sdk_inputs(snapshot(repo, revision, tmp), compiler)


def audit_sdk(repo, compiler, ref, lock):
    target = resolve_revision(repo, ref)
    head = resolve_revision(repo, "HEAD")
    locked = lock["revision"]
    # Count each side separately so an older upstream cannot silently supersede a newer lock.
    available = subprocess.run(["git", "-C", str(repo), "cat-file", "-e", locked + "^{commit}"],
                               stderr=subprocess.DEVNULL).returncode == 0
    lock_only = upstream_only = None
    if available:
        counts = subprocess.check_output(["git", "-C", str(repo), "rev-list", "--left-right", "--count",
                                          f"{locked}...{target}"], text=True)
        lock_only, upstream_only = map(int, counts.split())
    upstream = revision_inputs(repo, compiler, target)
    committed = upstream if head == target else revision_inputs(repo, compiler, head)
    local = sdk_inputs(repo, compiler)
    # Local compiler and linker inputs never come from git archive.
    changes = changed_inputs(lock["inputs"], upstream)
    binary = "sdk/build/zanc.exe"
    return {"locked": locked, "upstream": target, "head": head,
            "locked_only_commits": lock_only, "upstream_only_commits": upstream_only,
            "locked_commit_available": available,
            "upstream_contains_locked_commit": lock_only == 0 if available else None,
            "aligned": lock_only == 0 and not changes,
            "compiler_matches_lock": lock["inputs"].get(binary) == local[binary],
            "local_toolchain_changes": [k for k in changes if k.startswith("sdk/build/")],
            "lock_to_upstream": [k for k in changes if not k.startswith("sdk/build/")],
            "upstream_to_head": changed_inputs(upstream, committed),
            "head_to_worktree": changed_inputs(committed, local)}


def export_sdk(repo, compiler, destination, candidate):
    if candidate:
        revision = resolve_revision(repo, candidate)
    else:
        lock = read_lock()
        revision = lock["revision"]
    if destination.exists():
        raise SystemExit(f"SDK export needs a new directory: {destination}")
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=destination.parent) as tmp:
        staged = snapshot(repo, revision, tmp)
        if candidate:
            record = {"version": 2, "revision": revision, "inputs": sdk_inputs(staged, compiler)}
            (staged / LOCK.name).write_text(json.dumps(record, indent=2, sort_keys=True) + "\n", encoding="utf-8")
        else:
            verify_sdk(staged, compiler, lock)
        # Windows indexers can briefly hold newly extracted files open. Keep the export atomic.
        for attempt in range(6):
            try:
                staged.rename(destination)
                break
            except PermissionError as exc:
                if getattr(exc, "winerror", None) not in (5, 32) or destination.exists() or attempt == 5:
                    raise
                time.sleep(0.1 * (2 ** attempt))
        if candidate:
            print(f"Candidate {revision} written to {destination / LOCK.name}. Run gates before adoption.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sdk", type=Path, default=ROOT.parent / "zan-lang")
    parser.add_argument("--compiler", type=Path, help="use an existing compiler with an exported SDK source tree")
    parser.add_argument("--export-sdk", type=Path, metavar="DIR", help="export verified sources from the locked Git commit and exit")
    parser.add_argument("--audit-upstream", metavar="REV", help="report SDK lock, upstream, HEAD and worktree differences as JSON and exit")
    parser.add_argument("--require-aligned", action="store_true",
                        help="fail the upstream audit if the locked commit is missing or SDK inputs differ")
    parser.add_argument("--candidate", metavar="REV", help="export a proposed SDK and lock to a new directory for acceptance")
    parser.add_argument("--output", type=Path, default=ROOT / "build/ZanOffice.exe")
    parser.add_argument("--verify-sdk", action="store_true", help="require the recorded SDK baseline")
    parser.add_argument("--sdk-lock", type=Path, help="verify a candidate lock without replacing the accepted baseline (requires --verify-sdk)")
    parser.add_argument("--publish", action="store_true", help="size-optimized release build (default)")
    parser.add_argument("--oz", action="store_true", help="use -Oz aggressive size optimization with --publish")
    parser.add_argument("--strict-null", action="store_true", help="enforce --strict-null (E3108) during --publish builds")
    parser.add_argument("--dev", action="store_true", help="fast unoptimized -O0 build for local iteration")
    parser.add_argument("--console", action="store_true", help="use Windows CUI console subsystem instead of GUI windows")
    parser.add_argument("--icon", type=Path, default=ROOT / "app/ZanOffice/ZanOffice.ico", help="Windows executable .ico path")
    parser.add_argument("--timings", action="store_true", help="print compiler phase timings and output size")
    parser.add_argument("--check-only", action="store_true", help="type-check all sources without codegen/link")
    parser.add_argument("--sign-pfx", type=Path, help="optional Authenticode .pfx certificate path for signtool.exe")
    parser.add_argument("--sign-sha1", help="optional Authenticode certificate SHA-1 thumbprint in Windows store")
    parser.add_argument("--timestamp-url", default="", help="optional RFC 3161 Authenticode timestamp server URL")
    args = parser.parse_args()
    if args.require_aligned and args.audit_upstream is None:
        parser.error("--require-aligned requires --audit-upstream")
    if args.sdk_lock and (not args.verify_sdk or args.export_sdk):
        parser.error("--sdk-lock requires --verify-sdk on a build or type check")

    sdk = args.sdk.resolve()
    compiler = args.compiler.resolve() if args.compiler else sdk / "build/zanc.exe"
    if not args.compiler and not compiler.is_file():
        compiler = sdk / "build/zanc2.exe"
    if not compiler.is_file():
        raise SystemExit(f"Missing SDK compiler: {compiler}")
    if args.audit_upstream is not None:
        if args.candidate or args.export_sdk or args.verify_sdk or args.check_only:
            parser.error("--audit-upstream cannot be combined with export, verification or type checking")
        report = audit_sdk(sdk, compiler, args.audit_upstream, read_lock())
        print(json.dumps(report, indent=2))
        return 1 if args.require_aligned and not report["aligned"] else 0
    if args.candidate and (not args.export_sdk or args.verify_sdk):
        parser.error("--candidate requires --export-sdk and cannot be combined with --verify-sdk")
    if args.export_sdk:
        export_sdk(sdk, compiler, args.export_sdk.resolve(), args.candidate)
        return 0

    packages = sdk / "packages"
    skins = packages / "Zan.Gui/skins"
    icons = packages / "Zan.Gui/src/Zan/Gui/icons"
    for path in (skins / "base.css", icons / "tabler.json"):
        if not path.is_file():
            raise SystemExit(f"Missing GUI resource: {path}")

    if args.verify_sdk:
        if args.sdk_lock:
            print(f"Verifying candidate lock: {args.sdk_lock.resolve()}", flush=True)
        verify_sdk(sdk, compiler, read_lock(args.sdk_lock))

    output = args.output.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="zan-office-") as directory:
        temp = Path(directory)
        files = sources(ROOT / "packages") + sources(ROOT / "app/ZanOffice") + pdf_metrics_sources(sdk)
        response = temp / "office.rsp"
        response.write_text("\n".join(f'"{path.as_posix()}"' for path in sorted(files)), encoding="utf-8")

        if args.check_only:
            build_flags = []
        elif args.dev and not args.publish and not args.oz:
            build_flags = ["-O0", "--strip"]
        else:
            build_flags = publish_flags(compiler, args.strict_null) + (["-Oz"] if args.oz else [])

        subsystem = "console" if args.console else "windows"
        icon_flags = ["--icon", str(args.icon.resolve())] if args.icon and args.icon.is_file() else ["--default-icon"]
        cmd = [str(compiler), "@" + str(response), "--auto-stdlib"]
        if args.verify_sdk:
            # Do not satisfy missing imports from unrelated packages alongside zanc.exe.
            cmd.append("--no-packages")
            for name in SDK_PACKAGES:
                cmd.extend(["--search-root", str(packages / f"Zan.{name}/src")])
        else:
            cmd.extend(["--pkg-dir", str(packages)])
        if args.check_only:
            cmd.append("--check-only")
        else:
            cmd.extend([
                "--embed", str(skins) + "=skins",
                "--embed", str(icons) + "=icons",
                "--embed", str(packages / "Zan.Gui.Charts/src/Zan/Gui/Charts/themes") + "=chartthemes",
                "--embed", str(ROOT / "app/ZanOffice/earthrise") + "=earthrise",
                "--subsystem", subsystem,
                *icon_flags,
                *build_flags,
            ])
            if args.timings:
                cmd.append("--timings")
            cmd.extend(["-o", str(output)])

        # --stdlib-path adds a search root but still auto-discovers the compiler checkout.
        env = compiler_environment(sdk, strict=args.verify_sdk)
        result = subprocess.run(cmd, cwd=ROOT, env=env)
        if result.returncode != 0 or args.check_only:
            return result.returncode
        if args.sign_pfx or args.sign_sha1:
            signtool = shutil.which("signtool.exe") or shutil.which("signtool")
            if not signtool:
                raise SystemExit("Authenticode signing requested, but signtool.exe was not found in PATH")
            sign_cmd = [signtool, "sign", "/fd", "SHA256"]
            if args.timestamp_url:
                sign_cmd.extend(["/tr", args.timestamp_url, "/td", "SHA256"])
            if args.sign_pfx:
                if not args.sign_pfx.is_file():
                    raise SystemExit(f"Missing Authenticode PFX file: {args.sign_pfx}")
                sign_cmd.extend(["/f", str(args.sign_pfx.resolve())])
                pfx_pw = os.environ.get("ZAN_SIGN_PFX_PASSWORD", "")
                if pfx_pw:
                    sign_cmd.extend(["/p", pfx_pw])
            elif args.sign_sha1:
                sign_cmd.extend(["/sha1", args.sign_sha1])
            sign_cmd.append(str(output))
            subprocess.run(sign_cmd, check=True)
            subprocess.run([signtool, "verify", "/pa", "/v", str(output)], check=True)
        return 0


if __name__ == "__main__":
    raise SystemExit(main())

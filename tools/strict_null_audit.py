"""Audit ZanOffice --publish strict safety checks and --strict-null ratchet ceiling."""

import argparse
import re
import runpy
import subprocess
import sys
from collections import Counter
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
_bw = runpy.run_path(str(ROOT / "tools/build_windows.py"))
compiler_environment = _bw["compiler_environment"]
sdk_search_roots = _bw["sdk_search_roots"]

# Core infrastructure modules required to stay 100% --strict-null clean (0 E3108 errors).
STRICT_NULL_CLEAN_MODULES = (
    "app/ZanOffice/Services/OfficeAi.zan",
    "app/ZanOffice/Services/OfficeCrashTelemetry.zan",
    "app/ZanOffice/Services/OfficeLicense.zan",
    "app/ZanOffice/Services/OfficeLogger.zan",
    "app/ZanOffice/Services/OfficeI18n.zan",
    "app/ZanOffice/Shell/OfficeWinShell.zan",
    "packages/Zan.Office.UI/src/Office.UI/Platform/UiI18n.zan",
    "packages/Zan.Office.UI/src/Office.UI/Word/ChineseWordSegmenter.zan",
    "packages/Zan.Office.UI/src/Office.UI/Foundation/OfficeCrossFormatConverter.zan",
    "packages/Zan.Office.UI/src/Office.UI/Foundation/OfficePerfBaseline.zan",
    "packages/Zan.Office.UI/src/Office.UI/Foundation/OfficeDocumentSecurity.zan",
    "packages/Zan.Office.UI/src/Office.UI/Foundation/OfficeCollabSyncEngine.zan",
    "packages/Zan.Office.UI/src/Office.UI/Foundation/OfficeFaultTolerance.zan",
)

# Non-regressing ceiling for legacy E3108 count inside ZanOffice/** until upstream packages finish migrating.
DEFAULT_ZANOFFICE_E3108_CEILING = 930


def resolve_compiler(sdk: Path, explicit: Path | None) -> Path:
    if explicit is not None:
        return explicit.resolve()
    candidates = ["zanc.exe", "zanc2.exe"] if sys.platform == "win32" else ["zanc", "zanc2", "zanc.exe", "zanc2.exe"]
    for name in candidates:
        p = sdk / "build" / name
        if p.is_file():
            return p
    raise SystemExit(f"Compiler not found under: {sdk / 'build'}")


def run_check(compiler: Path, sdk: Path, extra_flags: list[str]) -> tuple[int, str]:
    files = sorted((ROOT / "packages").rglob("*.zan")) + sorted((ROOT / "app/ZanOffice").rglob("*.zan"))
    cmd = [
        str(compiler),
        *[str(f.resolve()) for f in files],
        "--auto-stdlib",
        "--no-packages",
        "--publish",
        *extra_flags,
        "--check-only",
        "-ferror-limit=0",
    ]
    for r in sdk_search_roots(sdk):
        cmd.extend(["--search-root", str(r)])
    res = subprocess.run(
        cmd,
        cwd=ROOT,
        env=compiler_environment(sdk, strict=False),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    return res.returncode, (res.stdout or "") + "\n" + (res.stderr or "")


def parse_errors(output: str):
    zo_errors = []
    upstream_counts = Counter()
    for line in output.splitlines():
        m = re.match(r"^([^:]+):(\d+):\d+:\s+error:\s+\[([A-Z]\d+)\]\s+(.*)$", line)
        if not m:
            continue
        raw_path, lno, code, msg = m.group(1), int(m.group(2)), m.group(3), m.group(4)
        norm = raw_path.replace("\\", "/")
        if "/ZanOffice/" in norm:
            rel = norm.split("/ZanOffice/", 1)[1]
            zo_errors.append((rel, lno, code, msg))
        elif "/zan-packages-split/" in norm:
            pkg = norm.split("/zan-packages-split/", 1)[1].split("/", 1)[0]
            upstream_counts[(pkg, code)] += 1
        else:
            upstream_counts[(Path(norm).name, code)] += 1
    return zo_errors, upstream_counts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sdk", type=Path, default=ROOT.parent / "zan-lang")
    parser.add_argument("--compiler", type=Path, default=None)
    parser.add_argument("--ceiling", type=int, default=DEFAULT_ZANOFFICE_E3108_CEILING)
    args = parser.parse_args()

    sdk = args.sdk.resolve()
    compiler = resolve_compiler(sdk, args.compiler)

    # 1. Verify ALL 7 non-null --publish strict checks (bounds, arithmetic, parse, throws, string-throws, tasks, sendable)
    pub_rc, pub_out = run_check(compiler, sdk, ["--no-strict-null"])
    zo_pub_errs, up_pub_counts = parse_errors(pub_out)
    print(f"[publish-strict] ZanOffice errors (bounds/arith/parse/throws/tasks/sendable): {len(zo_pub_errs)}")
    if zo_pub_errs:
        for rel, lno, code, msg in zo_pub_errs[:20]:
            print(f"  {rel}:{lno} [{code}] {msg}")
        return 1
    if up_pub_counts:
        print(f"[publish-strict] upstream non-ZanOffice errors: {sum(up_pub_counts.values())} ({dict(up_pub_counts)})")
    if pub_rc != 0 and not zo_pub_errs and not up_pub_counts:
        print(f"FAIL: [publish-strict] compiler exited {pub_rc} without file diagnostics:")
        print("\n".join(pub_out.strip().splitlines()[-20:]))
        return 1

    # 2. Verify --strict-null clean modules & non-regressing ratchet ceiling in ZanOffice
    null_rc, null_out = run_check(compiler, sdk, [])
    zo_null_errs, up_null_counts = parse_errors(null_out)
    if null_rc != 0 and not zo_null_errs and not up_null_counts:
        print(f"FAIL: [strict-null] compiler exited {null_rc} without file diagnostics:")
        print("\n".join(null_out.strip().splitlines()[-20:]))
        return 1
    non_e3108 = [e for e in zo_null_errs if e[2] != "E3108"]
    e3108 = [e for e in zo_null_errs if e[2] == "E3108"]
    pass1_e3108 = [
        e for e in e3108
        if "dereference of possibly null" in e[3] or "possible null reference assignment" in e[3]
    ]
    clean_violations = [e for e in e3108 if e[0] in STRICT_NULL_CLEAN_MODULES]

    print(f"[strict-null] ZanOffice E3108 count: {len(e3108)} (ceiling: {args.ceiling})")
    print(f"[strict-null] Strict-null clean core modules ({len(STRICT_NULL_CLEAN_MODULES)}): {len(clean_violations)} violations")
    print(f"[strict-null] Upstream zan-packages-split E3108 count: {sum(v for (_, c), v in up_null_counts.items() if c == 'E3108')}")

    if non_e3108:
        print("FAIL: non-E3108 errors in ZanOffice:")
        for rel, lno, code, msg in non_e3108[:20]:
            print(f"  {rel}:{lno} [{code}] {msg}")
        return 1
    if pass1_e3108:
        print("FAIL: Pass-1 E3108 errors aborted Pass-2 MIR strict-null audit:")
        for rel, lno, code, msg in pass1_e3108[:20]:
            print(f"  {rel}:{lno} [{code}] {msg}")
        return 1
    if clean_violations:
        print("FAIL: strict-null violations in hardened core modules:")
        for rel, lno, code, msg in clean_violations[:20]:
            print(f"  {rel}:{lno} [{code}] {msg}")
        return 1
    if len(e3108) > args.ceiling:
        print(f"FAIL: ZanOffice E3108 count {len(e3108)} exceeded ceiling {args.ceiling}")
        return 1

    print("strict_null_audit: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Compile and run all Zan Office regression gates."""

import argparse
import runpy
import subprocess
import sys
import tempfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
_bw = runpy.run_path(str(ROOT / "tools/build_windows.py"))
compiler_environment = _bw["compiler_environment"]
sdk_package_src = _bw["sdk_package_src"]
sdk_search_roots = _bw["sdk_search_roots"]
publish_flags = _bw["publish_flags"]


def gather_zan(paths):
    files = []
    for p in paths:
        if p.is_file():
            files.append(p)
        elif p.is_dir():
            files.extend(sorted(p.rglob("*.zan")))
        else:
            raise SystemExit(f"Missing path: {p}")
    return files


def compile_gate(compiler, sdk, paths, out_exe, check_leaks=False, publish=True, strict_null=False, use_sdk_roots=False):
    out_exe.parent.mkdir(parents=True, exist_ok=True)
    is_zanc2 = compiler.stem.lower().startswith("zanc2")
    with tempfile.TemporaryDirectory(prefix="zan-gate-") as td:
        if is_zanc2:
            cmd = [str(compiler), *[str(p) for p in paths], "--auto-stdlib", "-O0"]
        else:
            sources = gather_zan(paths)
            rsp = Path(td) / "gate.rsp"
            rsp.write_text("\n".join(f'"{p.as_posix()}"' for p in sorted(set(sources))), encoding="utf-8")
            cmd = [str(compiler), "@" + str(rsp), "--auto-stdlib", "-O0"]
        cmd.append("--no-packages")
        if use_sdk_roots:
            # Resolve transitive imports only from the selected SDK (including split package repos).
            for source in sdk_search_roots(sdk):
                cmd.extend(["--search-root", str(source)])
            # Allow CPU fallback in headless/CI/sandboxed gate runs when Metal/D3D12 is unavailable.
            cmd.extend(["-D", "ZAN_GUI_WITH_CPU"])
        if publish:
            cmd.extend(publish_flags(compiler, strict_null, gui_gate=use_sdk_roots))
        if check_leaks:
            cmd.append("--check-leaks")
        cmd.extend(["-o", str(out_exe)])
        env = compiler_environment(sdk)
        res = subprocess.run(cmd, cwd=ROOT, env=env, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if res.returncode != 0:
            print(res.stdout)
            print(res.stderr, file=sys.stderr)
            return False
    return True


def run_cmd(cmd):
    res = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (res.stdout or "") + (res.stderr or "")
    leak = "memory leak detected" in out.lower()
    if res.returncode != 0 or leak:
        print(f"  FAILED (exit={res.returncode}, leak={leak}): {' '.join(cmd)}")
        print(out)
        return False
    return True


def main():
    # Keep multilingual diagnostics printable on Windows legacy consoles and pipes.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="backslashreplace")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sdk", type=Path, default=ROOT.parent / "zan-lang")
    parser.add_argument("--compiler", type=Path, default=None)
    parser.add_argument("--check-leaks", action="store_true")
    parser.add_argument("--no-publish", action="store_true", help="compile gates without --publish release checks")
    parser.add_argument("--strict-null", action="store_true", help="enforce --strict-null (E3108) with --publish")
    parser.add_argument("--only", metavar="GATE", help="run one gate from tests/gates/README.md")
    args = parser.parse_args()

    sdk = args.sdk.resolve()
    is_win = sys.platform == "win32"
    exe_ext = ".exe" if is_win else ""
    if args.compiler is not None:
        compiler = args.compiler.resolve()
    else:
        candidates = ["zanc.exe", "zanc2.exe"] if is_win else ["zanc", "zanc2", "zanc.exe", "zanc2.exe"]
        compiler = next((sdk / "build" / c for c in candidates if (sdk / "build" / c).is_file()), None)
        if compiler is None:
            raise SystemExit(f"Compiler not found under: {sdk / 'build'}")

    def pkg_src(pkg_name):
        sdk_p = sdk_package_src(sdk, pkg_name)
        if sdk_p.is_dir():
            return sdk_p
        return ROOT / f"packages/{pkg_name}/src"

    out_dir = ROOT / "build/gates"
    out_dir.mkdir(parents=True, exist_ok=True)

    def gate_bin(name):
        return str(out_dir / f"{name}_gate{exe_ext}")

    sdk_base = [sdk_package_src(sdk, f"Zan.{p}") for p in ("IO", "Xml", "Security", "Json", "Text")]
    sdk_net = sdk_base + [sdk_package_src(sdk, "Zan.Net"), sdk_package_src(sdk, "Zan.Diagnostics")]
    sdk_comm = sdk_net + [sdk_package_src(sdk, f"Zan.{p}") for p in ("Desktop", "Keychain", "Commercial", "Account", "Drawing", "Globalization", "AppUpdate", "Pdf")]
    sdk_wf = sdk_comm + [sdk_package_src(sdk, "Zan.Workflow")]
    engine_all = [
        pkg_src("Zan.Office.Core"),
        pkg_src("Zan.Office.Format"),
        pkg_src("Zan.Xlsx"),
        pkg_src("Zan.Docx"),
        pkg_src("Zan.Pptx"),
        pkg_src("Zan.Bitable.Core"),
    ]

    ui = ROOT / "packages/Zan.Office.UI/src/Office.UI"
    gates = [
        (
            "ai",
            [ui / "Foundation/OfficeFrameFit.zan", ui / "Slide/ChartLabelLayout.zan", ui / "Foundation/OfficeChartData.zan", ui / "Slide/PresChartExport.zan", ui / "WordUi/DocChartEdit.zan",
             ROOT / "app/ZanOffice/Reporting/ReportStyles.zan",
             ROOT / "app/ZanOffice/Reporting/ReportSection.zan", ROOT / "app/ZanOffice/Reporting/ReportTemplate.zan",
             ROOT / "app/ZanOffice/Services/OfficeCrashTelemetry.zan", ROOT / "app/ZanOffice/Services/OfficeI18n.zan",
             ROOT / "app/ZanOffice/Services/OfficeLicense.zan", ROOT / "app/ZanOffice/Services/OfficeLogger.zan",
             ROOT / "app/ZanOffice/Services/OfficeRecovery.zan", ROOT / "app/ZanOffice/Shell/OfficeSettings.zan",
             ROOT / "app/ZanOffice/Shell/OfficeTabModel.zan", ROOT / "app/ZanOffice/Services/OfficeUpdater.zan", ROOT / "app/ZanOffice/Shell/OfficeWinShell.zan",
             ROOT / "app/ZanOffice/Services/OfficeAi.zan", ROOT / "app/ZanOffice/Reporting/OfficeBriefing.zan",
             ROOT / "packages/Zan.Workflow.UI/src/Office.Workflow.UI/WorkflowAiRunner.zan",
             ROOT / "packages/Zan.Workflow.UI/src/Office.Workflow.UI/WorkflowRunHistory.zan", ROOT / "tests/gates/ai_gate.zan"],
            [[gate_bin("ai")]],
        ),
        (
            "report_layout",
            [ROOT / "packages", *[path for path in sorted((ROOT / "app/ZanOffice").rglob("*.zan"))
                                  if path.name != "ZanOffice.zan"], ROOT / "tests/gates/report_layout_gate.zan"],
            [[gate_bin("report_layout")]],
        ),
        (
            "doc_layout",
            [ui, ROOT / "tests/gates/doc_layout_gate.zan"],
            [[gate_bin("doc_layout")]],
        ),
        (
            "grid",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Office.Format"), pkg_src("Zan.Xlsx"), pkg_src("Zan.Docx"), pkg_src("Zan.Pptx"),
             ui / "Foundation/OfficeCollabSyncEngine.zan", ui / "Foundation/OfficeDocumentSecurity.zan", ui / "Foundation/OfficeFaultTolerance.zan",
             ui / "Sheet/EditorDoc.zan", ui / "Sheet/EditorDocCommands.zan", ui / "Sheet/GridMetrics.zan", ui / "Sheet/FindReplace.zan",
             ui / "Shell/ClipboardOps.zan", ui / "Sheet/HtmlClipCell.zan", ROOT / "tests/gates/grid_gate.zan"] + sdk_base,
            [[gate_bin("grid")]],
        ),
        (
            "xlsx",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Office.Format"),
             pkg_src("Zan.Xlsx"), ROOT / "tools/baseline_fp/FactsBuilder.zan",
             ROOT / "tests/gates/xlsx_gate.zan"] + sdk_base,
            [[gate_bin("xlsx"), "tests/baseline/xlsx"]],
        ),
        (
            "docx",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Docx"),
             ROOT / "tests/gates/docx_gate.zan"] + sdk_base,
            [
                [gate_bin("docx"), "passthrough", "tests/baseline/docx/com_synth_v1/src.docx", str(out_dir / "rt_docx.docx")],
                [gate_bin("docx"), "passthrough", "tests/fixtures/docx/t5_asymmetric_margins.docx", str(out_dir / "rt_margins.docx")],
                [gate_bin("docx"), "roundtrip", *[str(p.relative_to(ROOT)) for p in sorted((ROOT / "tests/fixtures/docx").glob("t*.docx"))]],
            ],
        ),
        (
            "pptx",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Pptx"),
             ROOT / "tests/gates/pptx_gate.zan"] + sdk_base,
            [
                [gate_bin("pptx"), "passthrough", "tests/baseline/pptx/ppt_synth_v1/src.pptx", str(out_dir / "rt_pptx.pptx")],
                [gate_bin("pptx"), "roundtrip", "tests/baseline/pptx/ppt_synth_v1/src.pptx", *[str(p.relative_to(ROOT)) for p in sorted((ROOT / "tests/fixtures/pptx").glob("t*.pptx"))]],
                [gate_bin("pptx"), "edit", "tests/baseline/pptx/ppt_synth_v1/src.pptx", str(out_dir / "rt_pptx_edit.pptx")],
            ],
        ),
        (
            "bitable",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Office.Format"),
             pkg_src("Zan.Xlsx"), pkg_src("Zan.Bitable.Core"),
             ROOT / "tests/gates/bitable_gate.zan"] + sdk_net,
            [[gate_bin("bitable")]],
        ),
        (
            "collab",
            engine_all + [pkg_src("Zan.Office.Collab"),
                          ROOT / "tests/gates/collab_gate.zan"] + sdk_net,
            [[gate_bin("collab")]],
        ),
        (
            "collab_ws",
            engine_all + [pkg_src("Zan.Office.Collab"),
                          pkg_src("Zan.Office.Collab.Net"),
                          ROOT / "tests/gates/collab_ws_gate.zan"] + sdk_net,
            [[gate_bin("collab_ws")]],
        ),
        (
            "commercial",
            engine_all + [pkg_src("Zan.TextLayout"),
                          pkg_src("Zan.Office.Pdf"),
                          ROOT / "app/ZanOffice/Services/OfficeCrashTelemetry.zan",
                          ROOT / "app/ZanOffice/Services/OfficeI18n.zan",
                          ROOT / "app/ZanOffice/Services/OfficeLicense.zan",
                          ROOT / "app/ZanOffice/Services/OfficeLogger.zan",
                          ROOT / "app/ZanOffice/Services/OfficeRecovery.zan",
                          ROOT / "app/ZanOffice/Shell/OfficeSettings.zan",
                          ROOT / "app/ZanOffice/Shell/OfficeSingleInstance.zan",
                          ROOT / "app/ZanOffice/Shell/OfficeTabModel.zan",
                          ROOT / "app/ZanOffice/Services/OfficeUpdater.zan",
                          ROOT / "app/ZanOffice/Shell/OfficeWinShell.zan",
                          ROOT / "tests/gates/commercial_gate.zan"] + sdk_comm,
            [[gate_bin("commercial")]],
        ),
        (
            "workflow",
            engine_all + [pkg_src("Zan.TextLayout"),
                          pkg_src("Zan.Office.Pdf"),
                          pkg_src("Zan.Office.Workflow"),
                          ROOT / "packages/Zan.Bitable.UI/src/Office.Bitable.UI/BitableAutomationPreview.zan",
                          ROOT / "tests/gates/workflow_gate.zan"] + sdk_wf,
            [[gate_bin("workflow")]],
        ),
    ]

    names = [name for name, _, _ in gates]
    if args.only is not None and args.only not in names:
        parser.error(f"unknown gate {args.only!r}, choose from {', '.join(names)}")
    passed = 0
    failed = 0
    for name, paths, runs in gates:
        if args.only and args.only != name:
            continue
        exe = out_dir / f"{name}_gate{exe_ext}"
        print(f"[gate] building {name} ...")
        if not compile_gate(compiler, sdk, paths, exe, check_leaks=args.check_leaks,
                            publish=not args.no_publish,
                            strict_null=args.strict_null,
                            use_sdk_roots=name in ("ai", "doc_layout", "report_layout", "commercial")):
            print(f"[gate] {name}: BUILD FAILED")
            failed += 1
            continue
        ok = True
        for cmd in runs:
            if not run_cmd(cmd):
                ok = False
                break
        if ok:
            print(f"[gate] {name}: PASS")
            passed += 1
        else:
            print(f"[gate] {name}: RUN FAILED")
            failed += 1

    print(f"Gates summary: {passed} passed, {failed} failed")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())

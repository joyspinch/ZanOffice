"""Compile and run all Zan Office regression gates."""

import argparse
import runpy
import subprocess
import sys
import tempfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
compiler_environment = runpy.run_path(str(ROOT / "tools/build_windows.py"))["compiler_environment"]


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


def compile_gate(compiler, sdk, paths, out_exe, check_leaks=False, publish=True, package_root=None):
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
        if package_root is not None:
            # Resolve transitive imports only from the selected SDK.
            for source in sorted(package_root.glob("Zan.*/src")):
                cmd.extend(["--search-root", str(source)])
        if publish:
            cmd.append("--publish")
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
    parser.add_argument("--only", metavar="GATE", help="run one gate from tests/gates/README.md")
    args = parser.parse_args()

    sdk = args.sdk.resolve()
    if args.compiler is not None:
        compiler = args.compiler.resolve()
    elif (sdk / "build/zanc.exe").is_file():
        compiler = sdk / "build/zanc.exe"
    elif (sdk / "build/zanc2.exe").is_file():
        compiler = sdk / "build/zanc2.exe"
    else:
        raise SystemExit(f"Compiler not found under: {sdk / 'build'}")

    def pkg_src(pkg_name):
        sdk_p = sdk / f"packages/{pkg_name}/src"
        if sdk_p.is_dir():
            return sdk_p
        return ROOT / f"packages/{pkg_name}/src"

    sdk_base = [sdk / f"packages/Zan.{p}/src" for p in ("IO", "Xml", "Security", "Json", "Text")]
    sdk_net = sdk_base + [sdk / "packages/Zan.Net/src", sdk / "packages/Zan.Diagnostics/src"]
    sdk_comm = sdk_net + [sdk / "packages/Zan.Drawing/src", sdk / "packages/Zan.Globalization/src", sdk / "packages/Zan.AppUpdate/src", sdk / "packages/Zan.Pdf/src"]
    sdk_wf = sdk_comm + [sdk / "packages/Zan.Workflow/src"]
    engine_all = [
        pkg_src("Zan.Office.Core"),
        pkg_src("Zan.Office.Format"),
        pkg_src("Zan.Xlsx"),
        pkg_src("Zan.Docx"),
        pkg_src("Zan.Pptx"),
        pkg_src("Zan.Bitable.Core"),
    ]
    out_dir = ROOT / "build/gates"
    out_dir.mkdir(parents=True, exist_ok=True)

    ui = ROOT / "packages/Zan.Office.UI/src/Office.UI"
    gates = [
        (
            "ai",
            [ui / "OfficeFrameFit.zan", ui / "ChartLabelLayout.zan", ui / "OfficeChartData.zan", ui / "PresChartExport.zan", ui / "DocChartEdit.zan",
             ROOT / "app/ZanOffice/ReportStyles.zan",
             ROOT / "app/ZanOffice/ReportSection.zan", ROOT / "app/ZanOffice/ReportTemplate.zan", ROOT / "app/ZanOffice/OfficeAi.zan", ROOT / "app/ZanOffice/OfficeBriefing.zan",
             ROOT / "packages/Zan.Workflow.UI/src/Office.Workflow.UI/WorkflowAiRunner.zan",
             ROOT / "packages/Zan.Workflow.UI/src/Office.Workflow.UI/WorkflowRunHistory.zan", ROOT / "tests/gates/ai_gate.zan"],
            [[str(out_dir / "ai_gate.exe")]],
        ),
        (
            "report_layout",
            [ROOT / "packages", *[path for path in (ROOT / "app/ZanOffice").glob("*.zan")
                                  if path.name != "ZanOffice.zan"], ROOT / "tests/gates/report_layout_gate.zan"],
            [[str(out_dir / "report_layout_gate.exe")]],
        ),
        (
            "doc_layout",
            [ui, ROOT / "tests/gates/doc_layout_gate.zan"],
            [[str(out_dir / "doc_layout_gate.exe")]],
        ),
        (
            "grid",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Office.Format"), pkg_src("Zan.Xlsx"),
             ui / "EditorDoc.zan", ui / "GridMetrics.zan", ui / "FindReplace.zan",
             ui / "ClipboardOps.zan", ui / "HtmlClipCell.zan", ROOT / "tests/gates/grid_gate.zan"] + sdk_base,
            [[str(out_dir / "grid_gate.exe")]],
        ),
        (
            "xlsx",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Office.Format"),
             pkg_src("Zan.Xlsx"), ROOT / "tools/baseline_fp/FactsBuilder.zan",
             ROOT / "tests/gates/xlsx_gate.zan"] + sdk_base,
            [[str(out_dir / "xlsx_gate.exe"), "tests/baseline/xlsx"]],
        ),
        (
            "docx",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Docx"),
             ROOT / "tests/gates/docx_gate.zan"] + sdk_base,
            [
                [str(out_dir / "docx_gate.exe"), "passthrough", "tests/baseline/docx/com_synth_v1/src.docx", str(out_dir / "rt_docx.docx")],
                [str(out_dir / "docx_gate.exe"), "passthrough", "tests/fixtures/docx/t5_asymmetric_margins.docx", str(out_dir / "rt_margins.docx")],
                [str(out_dir / "docx_gate.exe"), "roundtrip", *[str(p.relative_to(ROOT)) for p in sorted((ROOT / "tests/fixtures/docx").glob("t*.docx"))]],
            ],
        ),
        (
            "pptx",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Pptx"),
             ROOT / "tests/gates/pptx_gate.zan"] + sdk_base,
            [
                [str(out_dir / "pptx_gate.exe"), "passthrough", "tests/baseline/pptx/ppt_synth_v1/src.pptx", str(out_dir / "rt_pptx.pptx")],
                [str(out_dir / "pptx_gate.exe"), "roundtrip", "tests/baseline/pptx/ppt_synth_v1/src.pptx", *[str(p.relative_to(ROOT)) for p in sorted((ROOT / "tests/fixtures/pptx").glob("t*.pptx"))]],
                [str(out_dir / "pptx_gate.exe"), "edit", "tests/baseline/pptx/ppt_synth_v1/src.pptx", str(out_dir / "rt_pptx_edit.pptx")],
            ],
        ),
        (
            "bitable",
            [pkg_src("Zan.Office.Core"), pkg_src("Zan.Office.Format"),
             pkg_src("Zan.Xlsx"), pkg_src("Zan.Bitable.Core"),
             ROOT / "tests/gates/bitable_gate.zan"] + sdk_net,
            [[str(out_dir / "bitable_gate.exe")]],
        ),
        (
            "collab",
            engine_all + [pkg_src("Zan.Office.Collab"),
                          ROOT / "tests/gates/collab_gate.zan"] + sdk_net,
            [[str(out_dir / "collab_gate.exe")]],
        ),
        (
            "collab_ws",
            engine_all + [pkg_src("Zan.Office.Collab"),
                          pkg_src("Zan.Office.Collab.Net"),
                          ROOT / "tests/gates/collab_ws_gate.zan"] + sdk_net,
            [[str(out_dir / "collab_ws_gate.exe")]],
        ),
        (
            "commercial",
            engine_all + [pkg_src("Zan.TextLayout"),
                          pkg_src("Zan.Office.Pdf"),
                          ROOT / "app/ZanOffice/OfficeI18n.zan",
                          ROOT / "app/ZanOffice/OfficeLogger.zan",
                          ROOT / "app/ZanOffice/OfficeRecovery.zan",
                          ROOT / "app/ZanOffice/OfficeSettings.zan",
                          ROOT / "app/ZanOffice/OfficeTabModel.zan",
                          ROOT / "app/ZanOffice/OfficeUpdater.zan",
                          ROOT / "app/ZanOffice/OfficeWinShell.zan",
                          ROOT / "tests/gates/commercial_gate.zan"] + sdk_comm,
            [[str(out_dir / "commercial_gate.exe")]],
        ),
        (
            "workflow",
            engine_all + [pkg_src("Zan.TextLayout"),
                          pkg_src("Zan.Office.Pdf"),
                          pkg_src("Zan.Office.Workflow"),
                          ROOT / "packages/Zan.Bitable.UI/src/Office.Bitable.UI/BitableAutomationPreview.zan",
                          ROOT / "tests/gates/workflow_gate.zan"] + sdk_wf,
            [[str(out_dir / "workflow_gate.exe")]],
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
        exe = out_dir / f"{name}_gate.exe"
        print(f"[gate] building {name} ...")
        if not compile_gate(compiler, sdk, paths, exe, check_leaks=args.check_leaks,
                            package_root=sdk / "packages" if name in ("ai", "doc_layout", "report_layout") else None):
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

"""Regression tests for tools/build_windows.py. Run with python -I tests/test_windows_sdk.py."""

import contextlib
import io
import os
import runpy
import subprocess
import json
import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path


build = runpy.run_path(str(Path(__file__).resolve().parents[1] / "tools/build_windows.py"))


class WindowsSdkTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.sdk = Path(temp.name)
        self.compiler = self.write("build/zanc.exe", b"exe\r\n")
        self.write("build/ld.lld.exe", b"linker")
        self.write("build/mingw/lib/crt2.o", b"crt")
        self.write("build/mingw/lib/libmingw32.a", b"library")
        self.write("stdlib/System.zan")
        self.write("src/runtime/Core/CoreAbi.zan")
        self.write("src/runtime/timer/rt_timer_abi.zan")
        self.write("src/accel/HwCpu.zan")
        self.write("src/accel/HwAes.zan")
        for name in build["SDK_PACKAGES"]:
            self.write(f"packages/Zan.{name}/src/Example.zan")
            self.write(f"packages/Zan.{name}/zan.pkg")
        self.write("packages/Zan.Gui/skins/base.css")
        self.write("packages/Zan.Gui/src/Zan/Gui/icons/tabler.json")
        self.driver = self.write("packages/Zan.Data/src/drivers/win-x64/static/test.a", b"binary\r\n")
        self.inputs = build["sdk_inputs"](self.sdk, self.compiler)

    def write(self, path, data=b"text\n"):
        target = self.sdk / path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
        return target

    def verify(self):
        with contextlib.redirect_stdout(io.StringIO()):
            build["verify_sdk"](self.sdk, self.compiler, {"revision": "a" * 40, "inputs": self.inputs})

    def test_publish_flags_follow_selected_compiler(self):
        flags = build["publish_flags"]
        old = "--publish --strict-null --strict-bounds --strict-sendable"
        new = old + " --strict-arithmetic --strict-parse --strict-string-throws --strict-throws --strict-tasks --no-strict-null"
        current = self.sdk / "build/zanc2.exe"
        with patch("subprocess.check_output", side_effect=[old, new]) as probe:
            self.assertEqual(flags(self.compiler, False), ["--publish"])
            self.assertEqual(flags(self.compiler, False, gui_gate=True), ["--publish"])
            self.assertEqual(flags(self.compiler, True), ["--publish", "--strict-null"])
            self.assertEqual(flags(current, False), ["--publish", "--no-strict-null"])
            checks = flags(current, True, gui_gate=True)
            self.assertEqual(set(checks), set(new.split()) - {"--publish", "--no-strict-null"})
            self.assertEqual(probe.call_count, 2)

    def test_release_preflight_preserves_requested_diagnostics_without_linking(self):
        for extra, expected in [([], []), (["--publish"], ["--publish"]), (["--oz"], ["--publish"]),
                                (["--publish", "--strict-null"], ["--publish", "--strict-null"])]:
            args = ["build_windows.py", "--sdk", str(self.sdk), "--check-only", *extra]
            with self.subTest(args=extra), patch("sys.argv", args), patch("subprocess.run") as compiler, \
                    patch("subprocess.check_output", return_value="--publish --strict-null"):
                compiler.return_value.returncode = 0
                self.assertEqual(build["main"](), 0)
                cmd = compiler.call_args.args[0]
                self.assertEqual(cmd[cmd.index("--check-only")+1:], expected)
                self.assertNotIn("-o", cmd)
                self.assertNotIn("--embed", cmd)

    def test_explicit_candidate_does_not_change_baseline(self):
        candidate = self.sdk / "proposed.json"
        accepted = build["read_lock"]()
        candidate.write_text(json.dumps({"version": 2, "revision": "b" * 40, "inputs": self.inputs}), encoding="utf-8")
        with contextlib.redirect_stdout(io.StringIO()):
            build["verify_sdk"](self.sdk, self.compiler, build["read_lock"](candidate))
        self.assertEqual(build["read_lock"](), accepted)
        with patch("sys.argv", ["build_windows.py", "--sdk-lock", str(candidate)]), contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit) as failure:
                build["main"]()
        self.assertEqual(failure.exception.code, 2)
        candidate.write_text('{"version": 2, "revision": "bad"}', encoding="utf-8")
        with self.assertRaisesRegex(SystemExit, "proposed.json"):
            build["read_lock"](candidate)

    def test_candidate_cli_checks_before_invoking_compiler(self):
        candidate = self.sdk / "proposed.json"
        candidate.write_text(json.dumps({"version": 2, "revision": "b" * 40, "inputs": self.inputs}), encoding="utf-8")
        args = ["build_windows.py", "--sdk", str(self.sdk), "--verify-sdk", "--sdk-lock", str(candidate), "--check-only"]
        with patch("sys.argv", args), patch("subprocess.run") as compiler, contextlib.redirect_stdout(io.StringIO()):
            compiler.return_value.returncode = 0
            self.assertEqual(build["main"](), 0)
            compiler.assert_called_once()
            self.assertIn("--no-packages", compiler.call_args.args[0])
            self.assertIn("--check-only", compiler.call_args.args[0])
            self.write("packages/Zan.Bitable.Core/src/Example.zan", b"unexpected")
            with self.assertRaisesRegex(SystemExit, "Zan.Bitable.Core"):
                build["main"]()
            compiler.assert_called_once()

    def git(self, *args):
        return subprocess.check_output(["git", "-C", str(self.sdk), "-c", "user.name=SDK test",
                                        "-c", "user.email=test@example.invalid", "-c", "commit.gpgsign=false",
                                        "-c", "core.autocrlf=false", "-c", "core.hooksPath=NUL", *args], text=True).strip()

    def test_missing_history_preserves_input_diff_and_fails_closed(self):
        self.git("init", "-q")
        self.git("add", "-f", "stdlib", "packages", "src")
        self.git("commit", "-qm", "new root")
        lock = {"version": 2, "revision": "f" * 40, "inputs": self.inputs.copy()}
        for changed in (False, True):
            if changed:
                lock["inputs"]["sdk/Zan.Gui"] = "0" * 64
            audit = build["audit_sdk"](self.sdk, self.compiler, "HEAD", lock)
            self.assertFalse(audit["aligned"])
            self.assertFalse(audit["locked_commit_available"])
            self.assertIsNone(audit["upstream_contains_locked_commit"])
            self.assertIsNone(audit["locked_only_commits"])
            self.assertIsNone(audit["upstream_only_commits"])
            self.assertEqual(audit["lock_to_upstream"], ["sdk/Zan.Gui"] if changed else [])

    def test_split_sdk_uses_committed_pins_and_exact_package_bytes(self):
        items = [{"name": "Zan." + name, "gitCommit": "f" * 40, "source": "github:test/zan-test#main",
                  "integrity": build["package_digest"](self.sdk / "packages" / ("Zan." + name))}
                 for name in build["SDK_PACKAGES"]]
        pins = self.write("tools/sdk_packages/zan.lock", json.dumps({
            "name": "Zan.Toolchain.Packages", "lockfileVersion": 1, "packages": items}).encode())
        self.git("init", "-q")
        self.git("add", "-f", "stdlib", "src", "tools")
        self.git("commit", "-qm", "split")
        rev = self.git("rev-parse", "HEAD")
        pins.write_text("{}", encoding="utf8")
        self.assertEqual(build["revision_inputs"](self.sdk, self.compiler, rev), self.inputs)
        self.write("packages/Zan.Ai/extra.md", b"unverified")
        with self.assertRaisesRegex(SystemExit, "Restore Zan.Ai"):
            build["revision_inputs"](self.sdk, self.compiler, rev)
        self.git("commit", "-qam", "invalid lock")
        with self.assertRaisesRegex(SystemExit, "Unsupported SDK package lock"):
            build["revision_inputs"](self.sdk, self.compiler, self.git("rev-parse", "HEAD"))

    def test_split_preflight_lists_all_missing_and_invalid_pins_before_copy(self):
        staged = self.sdk / "snapshot"
        snapshot = build["snapshot_packages"]
        self.write("snapshot/tools/sdk_packages/zan.lock", json.dumps({
            "name": "Zan.Toolchain.Packages", "lockfileVersion": 1,
            "packages": [{"name": "Zan.Ai", "gitCommit": "f" * 40, "source": "github:test/zan-ai#main",
                          "integrity": build["package_digest"](self.sdk / "packages/Zan.Ai")},
                         {"name": "Zan.Account.UI", "gitCommit": "invalid"}]}).encode())
        with patch.dict(snapshot.__globals__, SDK_PACKAGES=["Ai", "Account", "Account.UI", "Collab"]):
            with self.assertRaisesRegex(SystemExit, r"Zan\.Account, Zan\.Account\.UI, Zan\.Collab$"):
                snapshot(self.sdk, staged, self.sdk)
        self.assertFalse((staged / "packages").exists())

    def test_desktop_collaboration_uses_office_packages_without_server(self):
        self.assertIn("sdk/Zan.Office.Collab", self.inputs)
        self.assertIn("sdk/Zan.Office.Collab.Net", self.inputs)
        self.assertNotIn("sdk/Zan.Collab", self.inputs)
        self.assertIn("sdk/Zan.Account", self.inputs)
        self.assertIn("sdk/Zan.Account.UI", self.inputs)

    def test_split_fallback_uses_pinned_commit_not_developer_head(self):
        repo = self.sdk / "lang"
        staged = self.sdk / "snapshot"
        package = self.sdk / "zan-packages-split/test-package"
        package.mkdir(parents=True)
        (package / "zan.pkg").write_bytes(b"locked\n")
        digest = build["package_digest"](package)
        self.git("-C", str(package), "init", "-q")
        self.git("-C", str(package), "add", "zan.pkg")
        self.git("-C", str(package), "commit", "-qm", "locked")
        pinned = self.git("-C", str(package), "rev-parse", "HEAD")
        (package / "zan.pkg").write_bytes(b"new head\n")
        self.git("-C", str(package), "commit", "-qam", "newer")
        (package / "zan.pkg").write_bytes(b"worktree\n")
        item = {"name": "Zan.Ai", "source": "github:test/test-package#main", "gitCommit": pinned,
                "integrity": digest}
        lock = {"name": "Zan.Toolchain.Packages", "lockfileVersion": 1, "packages": [item]}
        snapshot = build["snapshot_packages"]
        with patch.dict(snapshot.__globals__, SDK_PACKAGES=["Ai"]):
            self.write("snapshot/tools/sdk_packages/zan.lock", json.dumps(lock).encode())
            snapshot(repo, staged, self.sdk)
            self.assertEqual((staged / "packages/Zan.Ai/zan.pkg").read_bytes(), b"locked\n")
            item["integrity"] = "sha256:" + "0" * 64
            self.write("invalid/tools/sdk_packages/zan.lock", json.dumps(lock).encode())
            with self.assertRaisesRegex(SystemExit, "integrity mismatch"):
                snapshot(repo, self.sdk / "invalid", self.sdk)
            self.assertEqual((package / "zan.pkg").read_bytes(), b"worktree\n")

    def test_audit_separates_commit_worktree_and_compiler(self):
        git = self.git
        git("init", "-q")
        git("add", "-f", "stdlib", "packages", "src")
        git("commit", "-qm", "baseline")
        lock = {"version": 2, "revision": git("rev-parse", "HEAD"), "inputs": self.inputs}
        self.write("packages/Zan.Xlsx/src/Example.zan", b"upstream")
        git("commit", "-qam", "upstream")
        upstream = git("rev-parse", "HEAD")
        self.write("packages/Zan.Json/src/Example.zan", b"local commit")
        git("commit", "-qam", "local")
        self.write("packages/Zan.Ai/src/Example.zan", b"uncommitted")
        self.compiler.write_bytes(b"new compiler")
        audit = build["audit_sdk"](self.sdk, self.compiler, upstream, lock)
        self.assertTrue(audit["upstream_contains_locked_commit"])
        self.assertFalse(audit["aligned"])
        self.assertEqual((audit["locked_only_commits"], audit["upstream_only_commits"]), (0, 1))
        self.assertFalse(audit["compiler_matches_lock"])
        self.assertEqual(audit["local_toolchain_changes"], ["sdk/build/zanc.exe"])
        self.assertEqual(audit["lock_to_upstream"], ["sdk/Zan.Xlsx"])
        self.assertEqual(audit["upstream_to_head"], ["sdk/Zan.Json"])
        self.assertEqual(audit["head_to_worktree"], ["sdk/Zan.Ai"])
        target = self.sdk / "candidate"
        with contextlib.redirect_stdout(io.StringIO()):
            build["export_sdk"](self.sdk, self.compiler, target, upstream)
        record = json.loads((target / "windows-sdk.lock.json").read_text(encoding="utf-8"))
        self.assertEqual(record["revision"], upstream)
        self.assertEqual(record["inputs"]["sdk/Zan.Ai"], self.inputs["sdk/Zan.Ai"])
        self.assertEqual(record["inputs"]["sdk/Zan.Json"], self.inputs["sdk/Zan.Json"])
        self.assertNotEqual(record["inputs"]["sdk/Zan.Xlsx"], self.inputs["sdk/Zan.Xlsx"])

        env = build["compiler_environment"](target)
        self.assertEqual(Path(env["ZAN_RUNTIME_SRC"]), target / "src/runtime")
        self.assertEqual(Path(env["ZAN_ACCEL_SRC"]), target / "src/accel")

    def test_export_retries_transient_windows_lock_only(self):
        export = build["export_sdk"]
        destination = self.sdk / "new-export"
        staged = self.sdk / "staging"
        staged.mkdir()
        error = PermissionError("transient directory lock")
        error.winerror = 5
        rename = Path.rename
        attempts = []

        def retry_once(path, target):
            attempts.append(target)
            if len(attempts) == 1:
                raise error
            return rename(path, target)

        with patch.dict(export.__globals__, resolve_revision=lambda *a: "a" * 40,
                        snapshot=lambda *a: staged, sdk_inputs=lambda *a: self.inputs), \
                patch.object(Path, "rename", retry_once), patch("time.sleep") as sleep, \
                contextlib.redirect_stdout(io.StringIO()):
            export(self.sdk, self.compiler, destination, "main")
            sleep.assert_called_once()
            self.assertEqual(attempts, [destination, destination])
            self.assertTrue((destination / "windows-sdk.lock.json").is_file())
            with self.assertRaisesRegex(SystemExit, "new directory"):
                export(self.sdk, self.compiler, destination, "main")

    def test_bundled_linker_and_import_libraries(self):
        self.write("build/ld.lld.exe", b"new linker")
        self.write("build/mingw/lib/libgcc.a", b"new library")
        with self.assertRaisesRegex(SystemExit, r"(?s)ld\.lld.*mingw/lib"):
            self.verify()
        (self.sdk / "build/ld.lld.exe").unlink()
        with self.assertRaisesRegex(SystemExit, "Missing Windows linker"):
            self.verify()

    def test_runtime_object_overrides_are_isolated(self):
        overrides = {"ZAN_RUNTIME_OBJ": "custom.obj", "ZAN_RUNTIME_EXTRA_OBJS": "extra.obj"}
        # Replacing the mapping avoids clearing empty Git environment variables on Windows.
        with patch.object(os, "environ", dict(os.environ, **overrides)):
            env = build["compiler_environment"](self.sdk)
            dev = build["compiler_environment"](self.sdk, strict=False)
            for key, value in overrides.items():
                self.assertNotIn(key, env)
                self.assertEqual(dev[key], value)
                self.assertEqual(os.environ[key], value)

    def test_upstream_alignment_requires_history_even_if_inputs_match(self):
        git = self.git
        git("init", "-q")
        git("add", "-f", "stdlib", "packages", "src")
        git("commit", "-qm", "common")
        common = git("rev-parse", "HEAD")
        git("commit", "--allow-empty", "-qm", "accepted")
        lock = {"version": 2, "revision": git("rev-parse", "HEAD"), "inputs": self.inputs}

        def audit(ref):
            return build["audit_sdk"](self.sdk, self.compiler, ref, lock)

        older = audit(common)
        self.assertFalse(older["aligned"])
        self.assertEqual((older["locked_only_commits"], older["upstream_only_commits"]), (1, 0))
        git("commit", "--allow-empty", "-qm", "unrelated change")
        self.write("packages/Zan.Ai/src/Example.zan", b"local edit")
        current = audit("HEAD")
        self.assertTrue(current["aligned"])
        self.assertEqual(current["head_to_worktree"], ["sdk/Zan.Ai"])
        self.write("build/ld.lld.exe", b"new linker")
        self.assertFalse(audit("HEAD")["aligned"])
        self.write("build/ld.lld.exe", b"linker")
        other = git("commit-tree", "HEAD^{tree}", "-p", common, "-m", "parallel change")
        diverged = audit(other)
        self.assertFalse(diverged["aligned"])
        self.assertEqual((diverged["locked_only_commits"], diverged["upstream_only_commits"]), (1, 1))
        git("commit", "-qam", "update one input")
        updated = audit("HEAD")
        self.assertFalse(updated["aligned"])
        self.assertEqual(updated["lock_to_upstream"], ["sdk/Zan.Ai"])

    def test_require_aligned_cli_preserves_report_and_default_exit_code(self):
        args = ["build_windows.py", "--sdk", str(self.sdk), "--audit-upstream", "origin/main"]
        for strict, aligned, code in ((False, False, 0), (True, False, 1), (True, True, 0)):
            output = io.StringIO()
            with patch("sys.argv", args + (["--require-aligned"] if strict else [])), \
                    patch.dict(build["main"].__globals__, {"audit_sdk": lambda *a: {"aligned": aligned}}), \
                    contextlib.redirect_stdout(output):
                self.assertEqual(build["main"](), code)
            self.assertEqual(json.loads(output.getvalue()), {"aligned": aligned})
        with patch("sys.argv", ["build_windows.py", "--require-aligned"]), contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit) as failure:
                build["main"]()
        self.assertEqual(failure.exception.code, 2)

    def test_runtime_sources_and_accel_are_locked(self):
        self.write("src/runtime/Core/CoreAbi.zan", b"changed")
        self.write("src/accel/New.zan")
        with self.assertRaisesRegex(SystemExit, r"(?s)src/accel.*src/runtime"):
            self.verify()
        (self.sdk / "src/accel/HwAes.zan").unlink()
        with self.assertRaisesRegex(SystemExit, "HwAes.zan"):
            build["compiler_environment"](self.sdk)

    def test_checkout_line_endings_only_normalized_for_text(self):
        self.write("packages/Zan.Xml/src/Example.zan", b"text\r\n")
        self.write("packages/Zan.Gui/skins/base.css", b"text\r\n")
        self.verify()
        self.driver.write_bytes(b"binary\n")
        self.compiler.write_bytes(b"exe\n")
        with self.assertRaisesRegex(SystemExit, r"(?s)Zan\.Data.*zanc\.exe"):
            self.verify()

    def test_changed_manifest_new_file_and_missing_resource(self):
        self.write("packages/Zan.Xml/zan.pkg", b"different")
        self.write("stdlib/Extra.zan")
        (self.sdk / "packages/Zan.Gui/src/Zan/Gui/icons/tabler.json").unlink()
        with self.assertRaisesRegex(SystemExit, r"(?s)Gui/icons.*Zan\.Xml.*stdlib"):
            self.verify()

    def test_missing_or_unexpected_lock_groups_fail(self):
        del self.inputs["sdk/Zan.Xlsx"]
        self.inputs["sdk/obsolete"] = "0" * 64
        with self.assertRaisesRegex(SystemExit, r"(?s)Zan\.Xlsx.*obsolete"):
            self.verify()

    def test_chart_resources_and_transitive_dependency_are_verified(self):
        self.assertIn("sdk/Zan.DataFrame", self.inputs)
        self.assertIn("sdk/Zan.Gui.Charts", self.inputs)
        theme = self.write("packages/Zan.Gui.Charts/src/Zan/Gui/Charts/themes/light.css", b"theme\n")
        self.inputs = build["sdk_inputs"](self.sdk, self.compiler)
        theme.write_bytes(b"theme\r\n")
        self.verify()
        theme.write_bytes(b"changed\n")
        with self.assertRaisesRegex(SystemExit, r"Zan\.Gui\.Charts"):
            self.verify()
        theme.write_bytes(b"theme\n")
        self.write("packages/Zan.DataFrame/src/Example.zan", b"changed")
        with self.assertRaisesRegex(SystemExit, r"Zan\.DataFrame"):
            self.verify()


class ReleasePackagingAndInstallerTests(unittest.TestCase):
    def test_macos_bundle_id_and_document_types_consistent(self):
        root = Path(__file__).resolve().parents[1]
        mac_build = runpy.run_path(str(root / "tools/build_macos.py"))
        install_sh = (root / "tools/installer/install_macos.sh").read_text(encoding="utf-8")
        install_ps1 = (root / "tools/installer/install.ps1").read_text(encoding="utf-8")
        entitlements = root / "tools/installer/entitlements_macos.plist"

        self.assertEqual(mac_build["BUNDLE_ID"], "com.zan.office")
        self.assertIn("<string>com.zan.office</string>", install_sh)
        self.assertNotIn("org.zan.office", install_sh)
        self.assertIn("zanflow", install_sh)
        self.assertIn("--verify-signature", install_sh)
        self.assertIn(".zanflow", install_ps1)
        self.assertIn("VerifyManifest", install_ps1)
        self.assertTrue(entitlements.is_file())
        import plistlib
        ent_data = plistlib.loads(entitlements.read_bytes())
        self.assertTrue(ent_data.get("com.apple.security.network.client"))
        self.assertFalse(ent_data.get("com.apple.security.cs.disable-library-validation"))

    def test_macos_package_app_bundles_manifest_sha256_and_signs(self):
        root = Path(__file__).resolve().parents[1]
        mac_build = runpy.run_path(str(root / "tools/build_macos.py"))
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            fake_bin = base / "ZanOffice-macos-arm64"
            fake_bin.write_bytes(b"\xcf\xfa\xed\xfe" + b"payload")
            manifest = base / "manifest.json"
            manifest.write_text('{"version":"1.2.0","files":[]}', encoding="utf-8")
            signer = base / "trusted_signer.pub"
            signer.write_text("deadbeef:010001\n", encoding="utf-8")
            app_dir = base / "ZanOffice.app"
            tar_out = base / "ZanOffice.tar.gz"
            ent = root / "tools/installer/entitlements_macos.plist"

            with patch("subprocess.run") as run_mock:
                run_mock.return_value.returncode = 0
                mac_build["package_app"](
                    fake_bin,
                    app_dir,
                    base / "missing_icon.png",
                    tar_out,
                    version="1.2.0",
                    manifest_path=manifest,
                    trusted_signer_path=signer,
                    sign_identity="Developer ID Application: Test",
                    entitlements=ent,
                )
                self.assertEqual(run_mock.call_count, 2)
                sign_cmd = run_mock.call_args_list[0].args[0]
                verify_cmd = run_mock.call_args_list[1].args[0]
                self.assertIn("--options", sign_cmd)
                self.assertIn("runtime", sign_cmd)
                self.assertIn("--entitlements", sign_cmd)
                self.assertEqual(verify_cmd[:4], ["codesign", "--verify", "--deep", "--strict"])

            self.assertTrue((app_dir / "Contents/MacOS/manifest.json").is_file())
            self.assertTrue((app_dir / "Contents/MacOS/trusted_signer.pub").is_file())
            plist_txt = (app_dir / "Contents/Info.plist").read_text(encoding="utf-8")
            self.assertIn("<string>1.2.0</string>", plist_txt)
            self.assertIn("<string>com.zan.office</string>", plist_txt)
            sha_file = base / "ZanOffice.tar.gz.sha256"
            self.assertTrue(sha_file.is_file())
            self.assertIn("ZanOffice.tar.gz", sha_file.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()

"""Tests for Budie's consent-based dependency checker and auto-installer."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from src import bootstrap


class TestBootstrap(unittest.TestCase):
    def test_find_missing_dependencies_separates_required_and_optional(self) -> None:
        deps = (
            bootstrap.Dependency("json", "json", "stdlib present", True),
            bootstrap.Dependency("__budie_missing_req__", "fake-req>=1.0", "fake req", True),
            bootstrap.Dependency("__budie_missing_opt__", "fake-opt>=1.0", "fake opt", False),
        )
        with tempfile.TemporaryDirectory() as tmp:
            req, opt = bootstrap.find_missing_dependencies(deps=deps, root_dir=Path(tmp))
            self.assertEqual([d.package_name for d in req], ["fake-req"])
            self.assertEqual([d.package_name for d in opt], ["fake-opt"])

            # Persisted ignored optional dependency is excluded unless requested
            bootstrap._save_ignored_optional({"fake-opt"}, Path(tmp))
            req2, opt2 = bootstrap.find_missing_dependencies(deps=deps, root_dir=Path(tmp))
            self.assertEqual([d.package_name for d in req2], ["fake-req"])
            self.assertEqual(opt2, [])
            _, opt_all = bootstrap.find_missing_dependencies(
                deps=deps, root_dir=Path(tmp), include_ignored_optional=True
            )
            self.assertEqual([d.package_name for d in opt_all], ["fake-opt"])

    def test_ensure_dependencies_never_installs_without_consent(self) -> None:
        fake_req = [bootstrap.Dependency("__missing__", "fake-req>=1.0", "desc", True)]
        env_clean = {k: v for k, v in os.environ.items() if k not in ("BUDIE_DEPS_CHECKED", "BUDIE_SKIP_DEP_CHECK")}
        with (
            mock.patch.dict(os.environ, env_clean, clear=True),
            mock.patch.object(bootstrap, "find_missing_dependencies", return_value=(fake_req, [])),
            mock.patch.object(bootstrap, "_prompt_and_install_gui", return_value=False),
            mock.patch.object(bootstrap, "install_packages") as mock_install,
        ):
            self.assertFalse(bootstrap.ensure_dependencies(prompt_mode="gui"))
            mock_install.assert_not_called()

    def test_noninteractive_mode_does_not_install_silently(self) -> None:
        fake_req = [bootstrap.Dependency("__missing__", "fake-req>=1.0", "desc", True)]
        env_clean = {k: v for k, v in os.environ.items() if k not in ("BUDIE_DEPS_CHECKED", "BUDIE_SKIP_DEP_CHECK")}
        with (
            mock.patch.dict(os.environ, env_clean, clear=True),
            mock.patch.object(bootstrap, "find_missing_dependencies", return_value=(fake_req, [])),
            mock.patch.object(bootstrap, "install_packages") as mock_install,
        ):
            self.assertFalse(bootstrap.ensure_dependencies(prompt_mode="none"))
            mock_install.assert_not_called()

        # When only optional deps are missing in non-interactive mode, allow launch without installing
        fake_opt = [bootstrap.Dependency("__missing_opt__", "fake-opt>=1.0", "desc", False)]
        with (
            mock.patch.dict(os.environ, env_clean, clear=True),
            mock.patch.object(bootstrap, "find_missing_dependencies", return_value=([], fake_opt)),
            mock.patch.object(bootstrap, "install_packages") as mock_install,
        ):
            self.assertTrue(bootstrap.ensure_dependencies(prompt_mode="none"))
            mock_install.assert_not_called()

    def test_cli_prompt_respects_decline_and_approval(self) -> None:
        fake_req = [bootstrap.Dependency("__missing__", "fake-req>=1.0", "desc", True)]
        fake_opt = [bootstrap.Dependency("__missing_opt__", "fake-opt>=1.0", "desc", False)]
        with tempfile.TemporaryDirectory() as tmp:
            # Decline -> no install
            with (
                mock.patch("builtins.input", return_value="n"),
                mock.patch.object(bootstrap, "install_packages") as mock_install,
            ):
                self.assertFalse(bootstrap._prompt_and_install_cli(fake_req, fake_opt, Path(tmp)))
                mock_install.assert_not_called()

            # Required only ('r') -> installs only required package
            with (
                mock.patch("builtins.input", return_value="r"),
                mock.patch.object(bootstrap, "install_packages", return_value=(True, "")) as mock_install,
            ):
                self.assertTrue(bootstrap._prompt_and_install_cli(fake_req, fake_opt, Path(tmp)))
                mock_install.assert_called_once()
                self.assertEqual(mock_install.call_args[0][0], ["fake-req>=1.0"])

            # Approve all ('y') -> installs required + optional
            with (
                mock.patch("builtins.input", return_value="y"),
                mock.patch.object(bootstrap, "install_packages", return_value=(True, "")) as mock_install,
            ):
                self.assertTrue(bootstrap._prompt_and_install_cli(fake_req, fake_opt, Path(tmp)))
                mock_install.assert_called_once()
                self.assertEqual(mock_install.call_args[0][0], ["fake-req>=1.0", "fake-opt>=1.0"])

    def test_cli_json_and_check_flags(self) -> None:
        res = subprocess.run(
            [sys.executable, str(ROOT_DIR / "src" / "bootstrap.py"), "--json"],
            cwd=str(ROOT_DIR),
            capture_output=True,
            text=True,
            timeout=10,
        )
        data = json.loads(res.stdout)
        self.assertIn("missing_required", data)
        self.assertIn("missing_optional", data)
        self.assertEqual(data["python"], sys.executable)

    def test_install_packages_uses_active_python(self) -> None:
        fake_proc = mock.MagicMock()
        fake_proc.stdout = iter(["Successfully installed demo\n"])
        fake_proc.wait.return_value = 0
        with (
            mock.patch.object(bootstrap, "_is_module_available", return_value=True),
            mock.patch.object(bootstrap.subprocess, "Popen", return_value=fake_proc) as mock_popen,
        ):
            ok, err = bootstrap.install_packages(["demo>=1.0"], python_exe="/custom/python", log_cb=lambda _: None)
            self.assertTrue(ok)
            self.assertEqual(err, "")
            cmd = mock_popen.call_args[0][0]
            self.assertEqual(cmd, ["/custom/python", "-m", "pip", "install", "demo>=1.0"])


    def test_gui_controls_stay_visible_at_small_window_size(self) -> None:
        try:
            import tkinter as tk
        except Exception as exc:
            self.skipTest(f"Tkinter unavailable: {exc}")

        missing_req = [d for d in bootstrap.DEPENDENCIES if d.required]
        missing_opt = [d for d in bootstrap.DEPENDENCIES if not d.required]

        captured: dict = {}
        orig_mainloop = tk.Tk.mainloop

        def _inspect_and_close(win: tk.Tk) -> None:
            win.geometry("540x440")
            win.update_idletasks()
            win.update()
            win_h = win.winfo_height()
            win_w = win.winfo_width()
            buttons = {}

            def _walk(w) -> None:
                if isinstance(w, tk.Button):
                    txt = str(w.cget("text"))
                    buttons[txt] = (
                        w.winfo_rootx() - win.winfo_rootx(),
                        w.winfo_rooty() - win.winfo_rooty(),
                        w.winfo_width(),
                        w.winfo_height(),
                    )
                for child in w.winfo_children():
                    _walk(child)

            _walk(win)
            captured["size"] = (win_w, win_h)
            captured["buttons"] = buttons
            win.destroy()

        try:
            with mock.patch.object(tk.Tk, "mainloop", _inspect_and_close):
                bootstrap._prompt_and_install_gui(missing_req, missing_opt, ROOT_DIR)
        except Exception as exc:
            if "display" in str(exc).lower() or "tcl" in str(exc).lower():
                self.skipTest(f"Tkinter display unavailable: {exc}")
            raise

        win_w, win_h = captured["size"]
        buttons = captured["buttons"]
        self.assertIn("Install Selected", buttons)
        self.assertIn("Cancel", buttons)
        for name in ("Install Selected", "Cancel"):
            x, y, w, h = buttons[name]
            self.assertGreater(w, 0, f"{name} button has zero width")
            self.assertGreater(h, 0, f"{name} button has zero height")
            self.assertGreaterEqual(x, 0, f"{name} button clipped left")
            self.assertGreaterEqual(y, 0, f"{name} button clipped top")
            self.assertLessEqual(x + w, win_w, f"{name} button clipped right ({x + w} > {win_w})")
            self.assertLessEqual(y + h, win_h, f"{name} button clipped bottom ({y + h} > {win_h})")


if __name__ == "__main__":
    unittest.main()

"""Consent-based runtime dependency checker & auto-installer for Budie.

Stdlib-only module so it can run BEFORE PyQt6, soundcard, numpy, dotenv, etc.
are installed on a new machine. Detects missing required and optional packages
in the active Python environment (``sys.executable``) and asks for explicit
user consent before installing anything via ``pip``.

Usage:
    python src/bootstrap.py          # Prompt user if anything is missing & install after consent
    python src/bootstrap.py --check  # Print missing dependency report (no prompts, no installs)
    python src/bootstrap.py --json   # Emit machine-readable JSON dependency report
"""

from __future__ import annotations

import argparse
import importlib
import importlib.util
import json
import os
import queue
import subprocess
import sys
import threading
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Callable, List, Optional, Tuple


ROOT_DIR = Path(__file__).resolve().parent.parent


@dataclass(frozen=True)
class Dependency:
    """Single runtime dependency specification."""

    import_name: str
    pip_spec: str
    purpose: str
    required: bool = True

    @property
    def package_name(self) -> str:
        for sep in (">=", "==", "<=", "~=", ">", "<"):
            if sep in self.pip_spec:
                return self.pip_spec.split(sep, 1)[0].strip()
        return self.pip_spec.strip()


DEPENDENCIES: Tuple[Dependency, ...] = (
    # Required core runtime packages
    Dependency("PyQt6", "PyQt6>=6.6.0", "Stealth HUD overlay, Settings & History dialogs", True),
    Dependency("soundcard", "soundcard>=0.4.3", "System speaker loopback audio capture", True),
    Dependency("numpy", "numpy>=1.26.0", "Audio DSP, RMS VAD & waveform normalization", True),
    Dependency("httpx", "httpx>=0.27.0", "Streaming HTTP client for AI providers", True),
    Dependency("pydantic", "pydantic>=2.5.0", "Validated config & failover schemas", True),
    Dependency("dotenv", "python-dotenv>=1.0.0", "Local .env API key management", True),
    Dependency("mss", "mss>=9.0.1", "High-speed screen & target window capture", True),
    Dependency("PIL", "Pillow>=10.0.0", "Image scaling, contrast & base64 encoding", True),
    Dependency("pynput", "pynput>=1.7.6", "Global hotkeys & mouse coordination", True),
    # Optional feature packages
    Dependency("faster_whisper", "faster-whisper>=1.0.0", "Offline CUDA/CPU speech recognition", False),
    Dependency("pytesseract", "pytesseract>=0.3.10", "Python bridge to Tesseract-OCR", False),
    Dependency("rapidocr_onnxruntime", "rapidocr-onnxruntime>=1.3.0", "Pure-Python ONNX OCR fallback", False),
    Dependency("pypdf", "pypdf>=4.0.0", "PDF resume, JD & knowledge doc parsing", False),
    Dependency("docx", "python-docx>=1.0.0", "DOCX resume, JD & knowledge doc parsing", False),
    Dependency("groq", "groq>=0.11.0", "Groq ultra-fast inference client", False),
    Dependency("deepgram", "deepgram-sdk>=3.0.0", "Deepgram Nova-2 streaming STT client", False),
    Dependency("openai", "openai>=1.0.0", "OpenAI-compatible client fallback", False),
)


def _prefs_path(root_dir: Path = ROOT_DIR) -> Path:
    return root_dir / "data" / "bootstrap_prefs.json"


def _load_ignored_optional(root_dir: Path = ROOT_DIR) -> set[str]:
    path = _prefs_path(root_dir)
    if not path.is_file():
        return set()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        items = data.get("ignored_optional", []) if isinstance(data, dict) else []
        return {str(item) for item in items}
    except Exception:
        return set()


def _save_ignored_optional(names: set[str], root_dir: Path = ROOT_DIR) -> None:
    path = _prefs_path(root_dir)
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        existing = _load_ignored_optional(root_dir)
        merged = sorted(existing | names)
        path.write_text(json.dumps({"ignored_optional": merged}, indent=2), encoding="utf-8")
    except Exception:
        pass


def _is_module_available(import_name: str) -> bool:
    try:
        return importlib.util.find_spec(import_name) is not None
    except Exception:
        return False


def find_missing_dependencies(
    deps: Tuple[Dependency, ...] = DEPENDENCIES,
    root_dir: Path = ROOT_DIR,
    include_ignored_optional: bool = False,
) -> Tuple[List[Dependency], List[Dependency]]:
    """Return ``(missing_required, missing_optional)`` for the active Python interpreter."""
    ignored = set() if include_ignored_optional else _load_ignored_optional(root_dir)
    missing_req: List[Dependency] = []
    missing_opt: List[Dependency] = []
    for dep in deps:
        if _is_module_available(dep.import_name):
            continue
        if dep.required:
            missing_req.append(dep)
        elif dep.package_name not in ignored:
            missing_opt.append(dep)
    return missing_req, missing_opt


def _hidden_window_kwargs() -> dict:
    if os.name == "nt":
        return {"creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)}
    return {}


def install_packages(
    pip_specs: List[str],
    python_exe: Optional[str] = None,
    log_cb: Optional[Callable[[str], None]] = None,
    root_dir: Path = ROOT_DIR,
) -> Tuple[bool, str]:
    """Install ``pip_specs`` into ``python_exe``'s environment after consent.

    Never called without explicit user confirmation.
    """
    if not pip_specs:
        return True, ""

    py = python_exe or sys.executable
    log = log_cb or (lambda msg: print(msg, flush=True))

    # Ensure pip exists in this interpreter before attempting package installation.
    if not _is_module_available("pip"):
        log(f"[Budie] pip not found in {py} — bootstrapping via ensurepip...")
        res = subprocess.run(
            [py, "-m", "ensurepip", "--upgrade"],
            cwd=str(root_dir),
            capture_output=True,
            text=True,
            check=False,
            **_hidden_window_kwargs(),
        )
        if res.returncode != 0:
            err = (res.stderr or res.stdout or "ensurepip failed").strip()
            log(f"[ERROR] {err}")
            return False, err

    cmd = [py, "-m", "pip", "install", *pip_specs]
    log(f"$ {' '.join(cmd)}")
    try:
        proc = subprocess.Popen(
            cmd,
            cwd=str(root_dir),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            **_hidden_window_kwargs(),
        )
    except Exception as exc:
        msg = f"Failed to start pip: {exc}"
        log(f"[ERROR] {msg}")
        return False, msg

    tail: List[str] = []
    assert proc.stdout is not None
    for line in proc.stdout:
        clean = line.rstrip()
        if clean:
            log(clean)
            tail.append(clean)
            if len(tail) > 25:
                tail.pop(0)
    rc = proc.wait()
    importlib.invalidate_caches()
    if rc == 0:
        log("[Budie] Package installation completed successfully.")
        return True, ""
    summary = tail[-1] if tail else f"pip exited with code {rc}"
    log(f"[ERROR] Installation failed (exit code {rc}): {summary}")
    return False, summary


def _python_wheel_warning() -> str:
    if sys.version_info >= (3, 14):
        ver = f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}"
        return (
            f"Note: Python {ver} detected. Prebuilt wheels for PyQt6/ONNX/Whisper "
            "may be unavailable; Python 3.11 or 3.12 is recommended if install fails."
        )
    return ""


def _prompt_and_install_gui(
    missing_req: List[Dependency],
    missing_opt: List[Dependency],
    root_dir: Path,
) -> Optional[bool]:
    """Show a responsive, scrollable dark-themed Tkinter consent dialog.

    Action buttons are pinned to the bottom before any expanding widgets so
    they stay visible at every screen size and DPI scaling level.

    Returns ``True`` if safe to launch, ``False`` if user cancelled or required
    packages failed to install, or ``None`` if Tkinter GUI is unavailable.
    """
    try:
        import tkinter as tk
        from tkinter import scrolledtext, ttk
    except Exception:
        return None

    try:
        root = tk.Tk()
    except Exception:
        return None

    bg = "#0D0F16"
    surface = "#151926"
    border = "#252C40"
    fg = "#F1F5F9"
    muted = "#94A3B8"
    accent = "#4F46E5"
    warn_fg = "#FBBF24"
    err_fg = "#F87171"
    ok_fg = "#34D399"

    root.title("Budie — Missing Dependencies")
    root.configure(bg=bg)

    # Size and center relative to the active display so nothing opens off-screen.
    sw = max(640, int(root.winfo_screenwidth() or 1280))
    sh = max(480, int(root.winfo_screenheight() or 720))
    win_w = min(760, max(520, int(sw * 0.58)))
    win_h = min(660, max(440, int(sh * 0.78)))
    pos_x = max(0, (sw - win_w) // 2)
    pos_y = max(0, (sh - win_h) // 2 - 20)
    root.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
    root.minsize(min(480, sw - 40), min(400, sh - 80))
    try:
        root.attributes("-topmost", True)
    except Exception:
        pass

    result: dict = {"proceed": False, "installing": False}
    log_queue: "queue.Queue[Tuple[str, str]]" = queue.Queue()
    opt_vars: List[Tuple[Dependency, tk.BooleanVar]] = []
    ignore_unchecked_var = tk.BooleanVar(value=False)
    wrap_labels: List[tk.Label] = []

    def _on_cancel() -> None:
        if result["installing"]:
            return
        result["proceed"] = False
        root.destroy()

    def _on_skip() -> None:
        if result["installing"]:
            return
        if ignore_unchecked_var.get() and missing_opt:
            _save_ignored_optional({d.package_name for d in missing_opt}, root_dir)
        result["proceed"] = True
        root.destroy()

    # --- 1) BOTTOM PINNED: Action buttons (packed FIRST so never clipped) ---
    btn_frame = tk.Frame(root, bg=bg, padx=16, pady=10)
    btn_frame.pack(side="bottom", fill="x")

    tk.Frame(root, bg=border, height=1).pack(side="bottom", fill="x")

    # --- 2) BOTTOM PINNED: Compact live pip log ---
    log_outer = tk.Frame(root, bg=bg, padx=16)
    log_outer.pack(side="bottom", fill="x", pady=(0, 8))
    log_box = scrolledtext.ScrolledText(
        log_outer,
        height=6,
        bg="#090B11",
        fg="#CBD5E1",
        insertbackground=fg,
        font=("Consolas", 8),
        relief="flat",
        highlightthickness=1,
        highlightbackground=border,
    )
    log_box.pack(fill="x")
    log_box.insert("end", "Waiting for your confirmation before running pip...\n")
    log_box.configure(state="disabled")

    # --- 3) BOTTOM PINNED: Status line ---
    status_var = tk.StringVar(
        value="Click 'Install Selected' to give consent and install via pip into the environment above."
    )
    status_lbl = tk.Label(
        root,
        textvariable=status_var,
        font=("Segoe UI", 9),
        bg=bg,
        fg=muted,
        anchor="w",
        justify="left",
        wraplength=win_w - 40,
    )
    status_lbl.pack(side="bottom", fill="x", padx=16, pady=(4, 4))
    wrap_labels.append(status_lbl)

    # --- 4) TOP PINNED: Header ---
    header = tk.Frame(root, bg=bg, padx=16)
    header.pack(side="top", fill="x", pady=(12, 8))
    title_text = (
        "Required Python Dependencies Missing"
        if missing_req
        else "Optional Budie Features Missing"
    )
    tk.Label(
        header,
        text=title_text,
        font=("Segoe UI", 12, "bold"),
        bg=bg,
        fg=fg,
        anchor="w",
    ).pack(fill="x")
    env_lbl = tk.Label(
        header,
        text=f"Target environment: {sys.executable} (Python {sys.version.split()[0]})",
        font=("Segoe UI", 9),
        bg=bg,
        fg=muted,
        anchor="w",
        justify="left",
        wraplength=win_w - 40,
    )
    env_lbl.pack(fill="x", pady=(3, 0))
    wrap_labels.append(env_lbl)
    py_warn = _python_wheel_warning()
    if py_warn:
        warn_lbl = tk.Label(
            header,
            text=py_warn,
            font=("Segoe UI", 9),
            bg=bg,
            fg=warn_fg,
            anchor="w",
            justify="left",
            wraplength=win_w - 40,
        )
        warn_lbl.pack(fill="x", pady=(3, 0))
        wrap_labels.append(warn_lbl)

    # --- 5) MIDDLE FLEXIBLE: Scrollable dependency checklist ---
    list_outer = tk.Frame(
        root,
        bg=surface,
        highlightthickness=1,
        highlightbackground=border,
    )
    list_outer.pack(side="top", fill="both", expand=True, padx=16, pady=(0, 6))

    canvas = tk.Canvas(list_outer, bg=surface, highlightthickness=0, bd=0)
    scrollbar = ttk.Scrollbar(list_outer, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    list_frame = tk.Frame(canvas, bg=surface, padx=10, pady=8)
    canvas_window = canvas.create_window((0, 0), window=list_frame, anchor="nw")

    def _sync_scrollregion(_event=None) -> None:
        canvas.configure(scrollregion=canvas.bbox("all"))

    def _sync_inner_width(event) -> None:
        canvas.itemconfigure(canvas_window, width=max(100, event.width))

    def _on_mousewheel(event) -> None:
        if getattr(event, "num", None) == 4:
            canvas.yview_scroll(-2, "units")
        elif getattr(event, "num", None) == 5:
            canvas.yview_scroll(2, "units")
        elif getattr(event, "delta", 0):
            canvas.yview_scroll(int(-1 * (event.delta / 120)) or (-1 if event.delta > 0 else 1), "units")

    list_frame.bind("<Configure>", _sync_scrollregion)
    canvas.bind("<Configure>", _sync_inner_width)
    for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
        canvas.bind(seq, _on_mousewheel)
        list_frame.bind(seq, _on_mousewheel)

    def _bind_scroll(widget) -> None:
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            widget.bind(seq, _on_mousewheel)

    if missing_req:
        lbl_req_hdr = tk.Label(
            list_frame,
            text=f"Required ({len(missing_req)}) — needed to launch Budie:",
            font=("Segoe UI", 9, "bold"),
            bg=surface,
            fg=err_fg,
            anchor="w",
        )
        lbl_req_hdr.pack(fill="x", pady=(0, 3))
        _bind_scroll(lbl_req_hdr)
        for dep in missing_req:
            row = tk.Frame(list_frame, bg=surface)
            row.pack(fill="x", pady=1)
            pkg_lbl = tk.Label(
                row,
                text=f"[✓] {dep.pip_spec}",
                font=("Consolas", 9, "bold"),
                bg=surface,
                fg=fg,
                anchor="w",
                width=26,
            )
            pkg_lbl.pack(side="left")
            desc_lbl = tk.Label(
                row,
                text=dep.purpose,
                font=("Segoe UI", 9),
                bg=surface,
                fg=muted,
                anchor="w",
                justify="left",
            )
            desc_lbl.pack(side="left", fill="x", expand=True, padx=(6, 0))
            _bind_scroll(row)
            _bind_scroll(pkg_lbl)
            _bind_scroll(desc_lbl)

    if missing_opt:
        opt_hdr = tk.Frame(list_frame, bg=surface)
        opt_hdr.pack(fill="x", pady=(8 if missing_req else 0, 3))
        lbl_opt_hdr = tk.Label(
            opt_hdr,
            text=f"Optional ({len(missing_opt)}) — uncheck any you don't want now:",
            font=("Segoe UI", 9, "bold"),
            bg=surface,
            fg=warn_fg,
            anchor="w",
        )
        lbl_opt_hdr.pack(side="left", fill="x", expand=True)
        _bind_scroll(opt_hdr)
        _bind_scroll(lbl_opt_hdr)

        def _set_all_opt(val: bool) -> None:
            for _, v in opt_vars:
                v.set(val)

        for label, val in (("None", False), ("All", True)):
            mini_btn = tk.Button(
                opt_hdr,
                text=label,
                command=lambda v=val: _set_all_opt(v),
                bg="#1E2436",
                fg=fg,
                activebackground="#2B344D",
                activeforeground=fg,
                relief="flat",
                padx=8,
                pady=1,
                font=("Segoe UI", 8),
                cursor="hand2",
            )
            mini_btn.pack(side="right", padx=(4, 0))

        for dep in missing_opt:
            var = tk.BooleanVar(value=True)
            opt_vars.append((dep, var))
            row = tk.Frame(list_frame, bg=surface)
            row.pack(fill="x", pady=1)
            cb = tk.Checkbutton(
                row,
                text=dep.pip_spec,
                variable=var,
                font=("Consolas", 9),
                bg=surface,
                fg=fg,
                selectcolor=bg,
                activebackground=surface,
                activeforeground=fg,
                anchor="w",
                width=24,
            )
            cb.pack(side="left")
            desc_lbl = tk.Label(
                row,
                text=dep.purpose,
                font=("Segoe UI", 9),
                bg=surface,
                fg=muted,
                anchor="w",
                justify="left",
            )
            desc_lbl.pack(side="left", fill="x", expand=True, padx=(4, 0))
            _bind_scroll(row)
            _bind_scroll(cb)
            _bind_scroll(desc_lbl)

        cb_ignore = tk.Checkbutton(
            list_frame,
            text="Don't ask again for unchecked optional packages",
            variable=ignore_unchecked_var,
            font=("Segoe UI", 9),
            bg=surface,
            fg=muted,
            selectcolor=bg,
            activebackground=surface,
            activeforeground=fg,
            anchor="w",
        )
        cb_ignore.pack(fill="x", pady=(6, 2))
        _bind_scroll(cb_ignore)

    # Dynamic text re-wrapping when user resizes the dialog.
    def _on_root_resize(event) -> None:
        if event.widget is not root:
            return
        avail = max(260, event.width - 40)
        for lbl in wrap_labels:
            try:
                lbl.configure(wraplength=avail)
            except Exception:
                pass

    root.bind("<Configure>", _on_root_resize)

    def _append_log(msg: str) -> None:
        log_box.configure(state="normal")
        log_box.insert("end", msg + "\n")
        log_box.see("end")
        log_box.configure(state="disabled")

    def _on_install() -> None:
        if result["installing"]:
            return
        selected_opt = [dep for dep, var in opt_vars if var.get()]
        unchecked_opt = [dep for dep, var in opt_vars if not var.get()]
        if ignore_unchecked_var.get() and unchecked_opt:
            _save_ignored_optional({d.package_name for d in unchecked_opt}, root_dir)
        to_install = [d.pip_spec for d in missing_req] + [d.pip_spec for d in selected_opt]
        if not to_install:
            if not missing_req:
                result["proceed"] = True
                root.destroy()
            return

        result["installing"] = True
        btn_install.configure(state="disabled", text="Installing...")
        btn_cancel.configure(state="disabled")
        if btn_skip is not None:
            btn_skip.configure(state="disabled")
        status_var.set(f"Installing {len(to_install)} package(s) into {sys.executable}...")
        status_lbl.configure(fg=fg)
        _append_log(f"Approved: installing {', '.join(to_install)}")

        def _worker() -> None:
            ok, err = install_packages(
                to_install,
                python_exe=sys.executable,
                log_cb=lambda m: log_queue.put(("log", m)),
                root_dir=root_dir,
            )
            log_queue.put(("done", "OK" if ok else (err or "Installation failed.")))

        threading.Thread(target=_worker, daemon=True).start()

    def _poll() -> None:
        try:
            while True:
                kind, payload = log_queue.get_nowait()
                if kind == "log":
                    _append_log(payload)
                elif kind == "done":
                    result["installing"] = False
                    if payload == "OK":
                        still_missing_req, _ = find_missing_dependencies(root_dir=root_dir)
                        if not still_missing_req:
                            status_var.set("All required dependencies installed! Launching Budie...")
                            status_lbl.configure(fg=ok_fg)
                            result["proceed"] = True
                            root.after(700, root.destroy)
                            return
                        status_var.set(
                            f"Install finished, but still missing: {', '.join(d.package_name for d in still_missing_req)}"
                        )
                        status_lbl.configure(fg=err_fg)
                    else:
                        status_var.set(
                            f"Install failed: {payload}. You can also run: python setup_budie.py --install"
                        )
                        status_lbl.configure(fg=err_fg)
                    btn_install.configure(state="normal", text="Retry Install")
                    btn_cancel.configure(state="normal")
                    if btn_skip is not None and not missing_req:
                        btn_skip.configure(state="normal")
        except queue.Empty:
            pass
        if root.winfo_exists():
            root.after(100, _poll)

    # Populate pinned bottom buttons.
    btn_install = tk.Button(
        btn_frame,
        text="Install Selected",
        command=_on_install,
        bg=accent,
        fg="#FFFFFF",
        activebackground="#4338CA",
        activeforeground="#FFFFFF",
        relief="flat",
        padx=16,
        pady=7,
        font=("Segoe UI", 9, "bold"),
        cursor="hand2",
    )
    btn_install.pack(side="right", padx=(8, 0))

    btn_skip: Optional[tk.Button] = None
    if not missing_req:
        btn_skip = tk.Button(
            btn_frame,
            text="Skip & Launch",
            command=_on_skip,
            bg=surface,
            fg=fg,
            activebackground="#252C40",
            activeforeground=fg,
            relief="flat",
            padx=12,
            pady=7,
            font=("Segoe UI", 9),
            cursor="hand2",
        )
        btn_skip.pack(side="right", padx=(8, 0))

    btn_cancel = tk.Button(
        btn_frame,
        text="Cancel",
        command=_on_cancel,
        bg=surface,
        fg=muted,
        activebackground="#252C40",
        activeforeground=fg,
        relief="flat",
        padx=12,
        pady=7,
        font=("Segoe UI", 9),
        cursor="hand2",
    )
    btn_cancel.pack(side="right")

    root.protocol("WM_DELETE_WINDOW", _on_cancel)
    root.bind("<Escape>", lambda _e: _on_cancel())
    root.after(100, _poll)
    root.mainloop()
    return bool(result["proceed"])


def _prompt_and_install_cli(
    missing_req: List[Dependency],
    missing_opt: List[Dependency],
    root_dir: Path,
) -> bool:
    """Interactive terminal consent prompt when GUI is unavailable."""
    print("\n[Budie] Missing Python dependencies detected:")
    print(f"  Target environment: {sys.executable} (Python {sys.version.split()[0]})")
    py_warn = _python_wheel_warning()
    if py_warn:
        print(f"  {py_warn}")
    if missing_req:
        print(f"  Required ({len(missing_req)}): {', '.join(d.pip_spec for d in missing_req)}")
    if missing_opt:
        print(f"  Optional ({len(missing_opt)}): {', '.join(d.pip_spec for d in missing_opt)}")

    try:
        if missing_req and missing_opt:
            ans = input("Install missing packages now? [y] all / [r] required only / [N] cancel: ").strip().lower()
        elif missing_req:
            ans = input("Install missing required packages now? [y/N]: ").strip().lower()
        else:
            ans = input("Install optional packages now? [y] install / [s] skip & launch / [n] don't ask again: ").strip().lower()
    except (EOFError, KeyboardInterrupt):
        print("\n[Budie] Cancelled without installing packages.")
        return False

    if missing_req:
        if ans == "y":
            specs = [d.pip_spec for d in missing_req + missing_opt]
        elif ans == "r" and missing_opt:
            specs = [d.pip_spec for d in missing_req]
        else:
            print("[Budie] Cancelled. No packages were installed.")
            return False
        ok, _ = install_packages(specs, python_exe=sys.executable, root_dir=root_dir)
        return ok

    # Only optional packages missing
    if ans == "y":
        specs = [d.pip_spec for d in missing_opt]
        install_packages(specs, python_exe=sys.executable, root_dir=root_dir)
        return True
    if ans == "n":
        _save_ignored_optional({d.package_name for d in missing_opt}, root_dir)
    return True


def ensure_dependencies(
    root_dir: Optional[Path] = None,
    prompt_mode: str = "auto",
) -> bool:
    """Check runtime dependencies and install missing ones ONLY after user consent.

    Args:
        root_dir: Project root holding ``data/bootstrap_prefs.json``.
        prompt_mode: ``"auto"`` (GUI then TTY CLI), ``"gui"``, ``"cli"``, or ``"none"``.

    Returns:
        ``True`` if all required dependencies are available and Budie may launch;
        ``False`` if user cancelled or a required dependency could not be installed.
    """
    if getattr(sys, "frozen", False):
        return True
    if os.environ.get("BUDIE_SKIP_DEP_CHECK") == "1":
        return True
    if os.environ.get("BUDIE_DEPS_CHECKED") == "1":
        return True

    base = root_dir or ROOT_DIR
    missing_req, missing_opt = find_missing_dependencies(root_dir=base)
    if not missing_req and not missing_opt:
        os.environ["BUDIE_DEPS_CHECKED"] = "1"
        return True

    if prompt_mode in ("auto", "gui"):
        gui_res = _prompt_and_install_gui(missing_req, missing_opt, base)
        if gui_res is not None:
            if gui_res:
                os.environ["BUDIE_DEPS_CHECKED"] = "1"
            return gui_res

    if prompt_mode in ("auto", "cli") and sys.stdin is not None and sys.stdin.isatty():
        cli_res = _prompt_and_install_cli(missing_req, missing_opt, base)
        if cli_res:
            os.environ["BUDIE_DEPS_CHECKED"] = "1"
        return cli_res

    # Non-interactive environment: never install silently without consent.
    all_missing = [d.pip_spec for d in missing_req + missing_opt]
    print(
        "[Budie] Missing dependencies detected (no interactive prompt available; skipping auto-install):\n"
        f"  Required: {', '.join(d.package_name for d in missing_req) or 'none'}\n"
        f"  Optional: {', '.join(d.package_name for d in missing_opt) or 'none'}\n"
        f'  Install manually: "{sys.executable}" -m pip install {" ".join(all_missing)}',
        file=sys.stderr,
    )
    if not missing_req:
        os.environ["BUDIE_DEPS_CHECKED"] = "1"
        return True
    return False


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Budie consent-based dependency checker")
    parser.add_argument("--check", action="store_true", help="Print missing dependencies and exit")
    parser.add_argument("--json", action="store_true", help="Emit JSON dependency status and exit")
    parser.add_argument(
        "--prompt",
        choices=("auto", "gui", "cli", "none"),
        default="auto",
        help="Consent prompt mode",
    )
    args = parser.parse_args(argv)

    missing_req, missing_opt = find_missing_dependencies(include_ignored_optional=True)
    if args.json:
        print(
            json.dumps(
                {
                    "python": sys.executable,
                    "python_version": sys.version.split()[0],
                    "missing_required": [asdict(d) for d in missing_req],
                    "missing_optional": [asdict(d) for d in missing_opt],
                },
                indent=2,
            )
        )
        return 0 if not missing_req else 1

    if args.check:
        print(f"Python: {sys.executable} ({sys.version.split()[0]})")
        print(f"Missing required ({len(missing_req)}): {', '.join(d.package_name for d in missing_req) or 'none'}")
        print(f"Missing optional ({len(missing_opt)}): {', '.join(d.package_name for d in missing_opt) or 'none'}")
        return 0 if not missing_req else 1

    return 0 if ensure_dependencies(prompt_mode=args.prompt) else 1


if __name__ == "__main__":
    raise SystemExit(main())

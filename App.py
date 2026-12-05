import sys
import subprocess
import importlib
import importlib.util
import io
import os
import site
import json
from pathlib import Path
import time
import urllib.request
import hashlib
import threading
import re
import math
import datetime
import zipfile
import posixpath
import xml.etree.ElementTree as ET


# --- Console output: a coloured banner, then one quiet line per step (same look as Pulse) ---

# Application version for comparison with GitHub Releases (semantic version without leading 'v')
APP_VERSION = "3.3.0"

# Default raw URL for HTTP updater (can be overridden by APP_UPDATE_URL env)
GITHUB_RAW_APP_URL = os.environ.get(
    "APP_UPDATE_URL",
    "https://raw.githubusercontent.com/sieffreezingman46/Certificate-Generator/main/App.py"
).strip()

# Default exe URL for frozen self-updater (can be overridden by APP_UPDATE_EXE_URL env)
APP_UPDATE_EXE_URL = os.environ.get(
    "APP_UPDATE_EXE_URL",
    "https://github.com/sieffreezingman46/Certificate-Generator/releases/latest/download/CertificateGenerator.exe"
).strip()


# GitHub Releases API for version discovery
GITHUB_RELEASES_API = os.environ.get(
    "APP_RELEASES_API",
    "https://api.github.com/repos/sieffreezingman46/Certificate-Generator/releases/latest"
).strip()

PENDING_UPDATE = None        # found before the window opens; the app asks about it once the window is up
_RESTART_AFTER_QUIT = False  # set when the user chose "Update and restart"

PURPLE, DIM, RESET = "\033[38;2;142;68;173m", "\033[2m", "\033[0m"  # the app's purple, #8E44AD
_COLOUR_CODE = re.compile(r"(\033\[[0-9;]*m)")
_console_colours = None  # (handle, normal colours) for old Windows consoles that don't read colour codes
_PRINT_LOCK = threading.Lock()


def _colour_wanted():
    """Colour in real consoles and editors' run panels; not in IDLE or when output goes to a file."""
    if sys.stdout is None or "idlelib" in sys.modules:
        return False
    try:
        if sys.stdout.isatty():
            return True
    except Exception:
        pass
    return bool(os.environ.get("PYCHARM_HOSTED") or os.environ.get("TERM_PROGRAM") == "vscode"
                or os.environ.get("FORCE_COLOR") or os.environ.get("CLICOLOR_FORCE"))


def setup_console():
    """UTF-8 output for the banner, and the purple this console can show."""
    global PURPLE, DIM, RESET, _console_colours
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    if not _colour_wanted():
        PURPLE = DIM = RESET = ""
        return
    if sys.platform == "win32":
        # Windows 10/11 consoles show the exact purple once colour codes are switched on.
        # Old-style consoles can't read them, so those get coloured through the console itself.
        try:
            import ctypes
            import ctypes.wintypes as wt
            kernel32 = ctypes.windll.kernel32
            kernel32.GetStdHandle.restype = wt.HANDLE
            handle, mode = kernel32.GetStdHandle(-11), wt.DWORD()
            if kernel32.GetConsoleMode(handle, ctypes.byref(mode)) and not kernel32.SetConsoleMode(handle, mode.value | 0x0004):
                class ScreenInfo(ctypes.Structure):
                    _fields_ = [("size", wt._COORD), ("cursor", wt._COORD), ("attributes", wt.WORD),
                                ("window", wt.SMALL_RECT), ("max_size", wt._COORD)]
                info = ScreenInfo()
                kernel32.GetConsoleScreenBufferInfo(handle, ctypes.byref(info))
                _console_colours = (handle, info.attributes)
        except Exception:
            PURPLE = DIM = RESET = ""
        return
    # macOS and Linux: the exact purple only where the terminal says it can show it
    if os.environ.get("COLORTERM", "").lower() in ("truecolor", "24bit"):
        return
    PURPLE = "\033[38;5;133m" if "256" in os.environ.get("TERM", "") else "\033[35m"


def _print_with_console_colours(text, end="\n"):
    """Old Windows consoles: switch the console's text colour at each colour code instead of printing it."""
    import ctypes
    handle, normal = _console_colours
    background = normal & 0xF0
    colours = {PURPLE: background | 0x05, DIM: background | 0x08, RESET: normal}  # purple, grey, normal
    for part in _COLOUR_CODE.split(text):
        if part in colours:
            sys.stdout.flush()
            ctypes.windll.kernel32.SetConsoleTextAttribute(handle, colours[part])
        elif part:
            sys.stdout.write(part)
    sys.stdout.write(end)
    sys.stdout.flush()


def safe_print(*args, **kwargs):
    """print() that never crashes: no console at all (packaged app) or one that can't show a character."""
    try:
        with _PRINT_LOCK:
            if sys.stdout is None:
                return
            text = kwargs.pop("sep", " ").join(str(a) for a in args)
            if _console_colours and kwargs.get("file", sys.stdout) is sys.stdout:
                _print_with_console_colours(text, kwargs.get("end", "\n"))
                return
            try:
                print(text, flush=True, **kwargs)
            except UnicodeEncodeError:
                encoding = sys.stdout.encoding or "ascii"
                print(text.encode(encoding, "replace").decode(encoding), flush=True, **kwargs)
    except Exception:
        pass


def print_start_banner():
    safe_print(f"""{PURPLE}
 ██████╗███████╗██████╗ ████████╗██╗███████╗██╗ ██████╗ █████╗ ████████╗███████╗
██╔════╝██╔════╝██╔══██╗╚══██╔══╝██║██╔════╝██║██╔════╝██╔══██╗╚══██╔══╝██╔════╝
██║     █████╗  ██████╔╝   ██║   ██║█████╗  ██║██║     ███████║   ██║   █████╗
██║     ██╔══╝  ██╔══██╗   ██║   ██║██╔══╝  ██║██║     ██╔══██║   ██║   ██╔══╝
╚██████╗███████╗██║  ██║   ██║   ██║██║     ██║╚██████╗██║  ██║   ██║   ███████╗
 ╚═════╝╚══════╝╚═╝  ╚═╝   ╚═╝   ╚═╝╚═╝     ╚═╝ ╚═════╝╚═╝  ╚═╝   ╚═╝   ╚══════╝

 ██████╗ ███████╗███╗   ██╗███████╗██████╗  █████╗ ████████╗ ██████╗ ██████╗
██╔════╝ ██╔════╝████╗  ██║██╔════╝██╔══██╗██╔══██╗╚══██╔══╝██╔═══██╗██╔══██╗
██║  ███╗█████╗  ██╔██╗ ██║█████╗  ██████╔╝███████║   ██║   ██║   ██║██████╔╝
██║   ██║██╔══╝  ██║╚██╗██║██╔══╝  ██╔══██╗██╔══██║   ██║   ██║   ██║██╔══██╗
╚██████╔╝███████╗██║ ╚████║███████╗██║  ██║██║  ██║   ██║   ╚██████╔╝██║  ██║
 ╚═════╝ ╚══════╝╚═╝  ╚═══╝╚══════╝╚═╝  ╚═╝╚═╝  ╚═╝   ╚═╝    ╚═════╝ ╚═╝  ╚═╝{RESET}

Automated Certificate Generator v{APP_VERSION}
{DIM}Smart PDF name placement with customizable UI{RESET}
""")


def status(text):
    safe_print(f"{DIM}›{RESET} {text}")


def step(label, text):
    status(f"{label:<11} {text}")


def _print_exit_and_wait():
    """Printed as the app quits. It used to also wait two seconds, which on macOS kept the
    Python process (and its terminal) busy after the window was gone."""
    try:
        if not _RESTART_AFTER_QUIT:
            status("Exiting....")
    except Exception:
        pass


def _git(repo_dir, *args, timeout=20):
    """Run git without ever waiting on a prompt: no terminal input, no password or SSH host-key
    questions, and a time limit. A failure comes back as a non-zero result, never an exception."""
    env = dict(os.environ)
    env["GIT_TERMINAL_PROMPT"] = "0"
    env.setdefault("GIT_SSH_COMMAND", "ssh -o BatchMode=yes")
    env["GIT_MERGE_AUTOEDIT"] = "no"
    try:
        return subprocess.run(["git", *args], cwd=str(repo_dir), stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace",
                              env=env, timeout=timeout)
    except (OSError, subprocess.SubprocessError) as exc:
        return subprocess.CompletedProcess(["git", *args], 1, "", str(exc))


def _urlopen(url, timeout):
    """urllib with a certificate bundle that works on python.org builds for macOS too."""
    try:
        import ssl
        import certifi
        return urllib.request.urlopen(url, timeout=timeout, context=ssl.create_default_context(cafile=certifi.where()))
    except ImportError:
        return urllib.request.urlopen(url, timeout=timeout)


def _published_app_py(timeout=10):
    try:
        with _urlopen(GITHUB_RAW_APP_URL, timeout) as resp:
            return resp.read() or None
    except Exception:
        return None


def _same_text(a, b):
    return a.replace(b"\r\n", b"\n") == b.replace(b"\r\n", b"\n")


def get_session_file_path():
    """Get the path to the session memory file."""
    try:
        # Store in user's home directory for persistence
        home_dir = Path.home()
        session_dir = home_dir / ".certificate_generator"
        session_dir.mkdir(exist_ok=True)
        return session_dir / "session.json"
    except Exception:
        # Fallback to current directory if home directory access fails
        return Path("session.json")


def save_session_data(data):
    """Save session data to file with error handling."""
    try:
        session_file = get_session_file_path()
        with open(session_file, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
    except Exception:
        # Fail silently - session memory is optional
        pass


def load_session_data():
    """Load session data from file with error handling."""
    try:
        session_file = get_session_file_path()
        if not session_file.exists():
            return {}
        with open(session_file, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        # Return empty dict if loading fails
        return {}

def pre_start_update_check():
    """Before the package checks: is a newer version out? From a git checkout this compares with
    the remote; App.py on its own is compared with the published App.py. Nothing is changed here:
    once the window is open the app asks whether to update and restart."""
    global PENDING_UPDATE
    try:
        step("update", "initializing...")
        if getattr(sys, "frozen", False):
            step("update", f"packaged app {DIM}(checked after UI loads){RESET}")
            return
        repo_dir = Path(__file__).resolve().parent
        if not (repo_dir / ".git").exists():
            step("update", "not a git repository, checking the published App.py...")
            remote = _published_app_py()
            if remote is None:
                step("update", f"couldn't reach GitHub {DIM}(skipped){RESET}")
                return
            if _same_text(Path(__file__).resolve().read_bytes(), remote):
                step("update", "up to date ✓")
                return
            PENDING_UPDATE = {"kind": "file", "data": remote, "notes": []}
            step("update", "a newer App.py is available")
            step("update", "will ask after UI loads")
            return

        step("update", "fetching remote refs...")
        fetched = _git(repo_dir, "fetch", "--all", "--prune", "--quiet", timeout=20)
        step("update", "fetched" if fetched.returncode == 0 else f"fetch failed {DIM}(comparing with what's known){RESET}")

        res_branch = _git(repo_dir, "rev-parse", "--abbrev-ref", "HEAD", timeout=10)
        branch = (res_branch.stdout or "").strip()
        if res_branch.returncode != 0 or branch == "HEAD":
            step("update", f"branch detached or unknown {DIM}(skipped){RESET}")
            return

        res_upstream = _git(repo_dir, "rev-parse", "--abbrev-ref", "--symbolic-full-name", "@{u}", timeout=10)
        upstream_ref = res_upstream.stdout.strip() if res_upstream.returncode == 0 else f"origin/{branch}"
        step("update", f"upstream {DIM}{upstream_ref}{RESET}")

        res_local = _git(repo_dir, "rev-parse", "HEAD", timeout=10)
        res_remote = _git(repo_dir, "rev-parse", upstream_ref, timeout=10)
        if res_local.returncode != 0 or res_remote.returncode != 0:
            step("update", f"compare failed {DIM}(skipped){RESET}")
            return

        local_sha = (res_local.stdout or "").strip()
        remote_sha = (res_remote.stdout or "").strip()
        if not local_sha or not remote_sha or local_sha == remote_sha:
            step("update", "up to date ✓")
            return
        incoming = _git(repo_dir, "rev-list", "--count", f"HEAD..{upstream_ref}", timeout=10)
        if incoming.returncode == 0 and incoming.stdout.strip() == "0":
            step("update", f"ahead of {upstream_ref} {DIM}(nothing to update){RESET}")
            return
        notes = _git(repo_dir, "log", "--format=%s", f"HEAD..{upstream_ref}", timeout=10).stdout.splitlines()
        PENDING_UPDATE = {"kind": "git", "repo": repo_dir, "upstream": upstream_ref,
                          "notes": [n.strip() for n in notes if n.strip()]}
        step("update", f"behind {DIM}{local_sha[:7]} → {remote_sha[:7]}{RESET}")
        step("update", "will ask after UI loads")
    except Exception:
        step("update", f"error {DIM}(pre-flight check skipped){RESET}")


# Map import names to pip package names where they differ
REQUIRED_PACKAGES = [
    ("pandas", "pandas"),
    ("PyPDF2", "PyPDF2"),
    ("reportlab", "reportlab"),
    ("openpyxl", "openpyxl"),
    ("PIL", "Pillow"),
    ("fitz", "pymupdf"),
    ("PySide6", "PySide6"),
]


def _get_package_version(module):
    return getattr(module, "__version__", getattr(module, "Version", "?"))


def ensure_package(package_import_name, pip_name=None):
    package_to_install = pip_name or package_import_name
    try:
        module = importlib.import_module(package_import_name)
        step(package_to_install, f"OK  {DIM}v{_get_package_version(module)}{RESET}")
        return
    except ImportError:
        step(package_to_install, "missing")

    step(package_to_install, "installing...")
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--disable-pip-version-check", package_to_install])
        importlib.invalidate_caches()
        user_site = site.getusersitepackages()  # pip may have used the per-user folder
        if os.path.isdir(user_site) and user_site not in sys.path:
            site.addsitedir(user_site)
        module = importlib.import_module(package_import_name)
        step(package_to_install, f"installed  {DIM}v{_get_package_version(module)}{RESET}")
    except Exception as e:
        step(package_to_install, f"failed to install: {e}")
        sys.exit(1)


setup_console()
print_start_banner()
# Run update check before dependency checks (synchronous to keep output clean)
pre_start_update_check()
safe_print()
if getattr(sys, "frozen", False):
    status("Running in packaged mode - skipping dependency checks.")
else:
    status("Checking required packages...")
    for import_name, pip_name in REQUIRED_PACKAGES:
        ensure_package(import_name, pip_name)
    status("All required packages are present.")
safe_print()

# Safe to import third-party libraries now
import pandas as pd
from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.utils import ImageReader
from PIL import Image, ImageOps
import fitz  # PyMuPDF

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QLabel, QLineEdit, QPushButton, QProgressBar,
    QFileDialog, QMessageBox, QSpinBox, QFrame, QDialog, QSizePolicy,
    QScrollArea, QSlider, QColorDialog, QToolButton, QMenu, QWidgetAction,
    QButtonGroup, QAbstractButton, QAbstractSpinBox, QStackedWidget
)
from PySide6.QtCore import (
    Qt, QThread, QObject, Signal, QTimer, QSize, QRect, QRectF, QPoint, QPointF, QEvent,
    QByteArray, QPropertyAnimation, QEasingCurve
)
from PySide6.QtGui import (
    QPixmap, QPainter, QPen, QFont, QIcon, QFontDatabase, QBrush, QColor,
    QImage, QPainterPath, QTransform, QFontMetricsF, QConicalGradient,
    QPalette, QDoubleValidator, QShortcut, QKeySequence
)
from PySide6.QtSvg import QSvgRenderer
def _parse_version_tag(tag: str) -> str:
    try:
        if not tag:
            return ""
        t = tag.strip()
        if t.lower().startswith("v"):
            t = t[1:]
        return t
    except Exception:
        return ""


def _compare_versions(a: str, b: str) -> int:
    """Return -1 if a<b, 0 if a==b, 1 if a>b using simple semver compare."""
    try:
        def parts(v):
            return [int(x) for x in (v or "0").split(".")]
        pa = parts(a)
        pb = parts(b)
        # normalize lengths
        L = max(len(pa), len(pb))
        pa += [0] * (L - len(pa))
        pb += [0] * (L - len(pb))
        for i in range(L):
            if pa[i] < pb[i]:
                return -1
            if pa[i] > pb[i]:
                return 1
        return 0
    except Exception:
        return 0


def _sha256_of_bytes(data: bytes) -> str:
    try:
        h = hashlib.sha256()
        h.update(data or b"")
        return h.hexdigest()
    except Exception:
        return ""


def _sha256_of_file(path: Path) -> str:
    try:
        h = hashlib.sha256()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b""):
                h.update(chunk)
        return h.hexdigest()
    except Exception:
        return ""


def frozen_self_update_exe_if_needed(parent_window=None) -> bool:
    """When running as a packaged exe, download the latest exe and swap in-place.
    Returns True if an update process was started (app should quit soon).
    """
    try:
        if not getattr(sys, "frozen", False):
            return False
        if not APP_UPDATE_EXE_URL:
            return False

        # Current exe
        current_exe = Path(sys.executable).resolve()

        # Download target directory (user-local, not next to the exe)
        local_root = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local")))
        updates_dir = local_root / ".certificate_generator" / "updates"
        updates_dir.mkdir(parents=True, exist_ok=True)
        downloaded_exe = updates_dir / "CertificateGenerator.new.exe"

        # Fetch remote exe bytes
        with urllib.request.urlopen(APP_UPDATE_EXE_URL, timeout=20) as resp:
            remote_bytes = resp.read()
        if not remote_bytes:
            return False

        # Compare hashes to skip same version
        remote_hash = _sha256_of_bytes(remote_bytes)
        local_hash = _sha256_of_file(current_exe)
        if remote_hash and local_hash and remote_hash == local_hash:
            return False

        # Write download to temp file
        with open(downloaded_exe, "wb") as f:
            f.write(remote_bytes)

        # Spawn background PowerShell to wait, replace, and relaunch
        pid = os.getpid()
        old_path = str(current_exe).replace("'", "''")
        new_path = str(downloaded_exe).replace("'", "''")
        ps_script = (
            f"$pidToWait={pid}; $old='{old_path}'; $new='{new_path}'; "
            f"Wait-Process -Id $pidToWait; Start-Sleep -Milliseconds 200; "
            f"Copy-Item -LiteralPath $new -Destination $old -Force; "
            f"Remove-Item -LiteralPath $new -Force -ErrorAction SilentlyContinue; "
            f"Start-Process -FilePath $old"
        )
        try:
            subprocess.Popen([
                "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                "-WindowStyle", "Hidden", "-Command", ps_script
            ])
        except Exception:
            # If PowerShell launch fails, leave the new file; user can replace manually
            return False

        # Optionally notify user (caller may show a message); signal that we should quit
        return True
    except Exception:
        return False



def _download_remote_exe_bytes(url: str, timeout: int = 20) -> bytes:
    try:
        if not url:
            return b""
        with urllib.request.urlopen(url, timeout=timeout) as resp:
            return resp.read() or b""
    except Exception:
        return b""


def _start_exe_swap_with_bytes(remote_bytes: bytes) -> bool:
    """Write remote exe bytes to a temp path and spawn PowerShell to replace current .exe on exit."""
    try:
        if not getattr(sys, "frozen", False):
            return False
        if not remote_bytes:
            return False
        current_exe = Path(sys.executable).resolve()
        local_root = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local")))
        updates_dir = local_root / ".certificate_generator" / "updates"
        updates_dir.mkdir(parents=True, exist_ok=True)
        downloaded_exe = updates_dir / "CertificateGenerator.new.exe"
        with open(downloaded_exe, "wb") as f:
            f.write(remote_bytes)

        pid = os.getpid()
        old_path = str(current_exe).replace("'", "''")
        new_path = str(downloaded_exe).replace("'", "''")
        ps_script = (
            f"$pidToWait={pid}; $old='{old_path}'; $new='{new_path}'; "
            f"Wait-Process -Id $pidToWait; Start-Sleep -Milliseconds 200; "
            f"Copy-Item -LiteralPath $new -Destination $old -Force; "
            f"Remove-Item -LiteralPath $new -Force -ErrorAction SilentlyContinue; "
            f"Start-Process -FilePath $old"
        )
        try:
            subprocess.Popen([
                "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                "-WindowStyle", "Hidden", "-Command", ps_script
            ])
        except Exception:
            return False
        return True
    except Exception:
        return False


class _MainThreadCall(QObject):
    """Lets background threads hand a callback to the GUI thread."""
    call = Signal(object)

    def __init__(self):
        super().__init__()
        self.call.connect(lambda fn: fn(), Qt.QueuedConnection)


_main_thread_call = None


def run_in_background(work, done):
    """Run work() on a daemon thread, then done(result) on the GUI thread. Daemon threads never
    keep the app from quitting, which QThreads still running at exit did (and on macOS that left
    Python behind after the window closed)."""
    global _main_thread_call
    if _main_thread_call is None:
        _main_thread_call = _MainThreadCall()  # created on the GUI thread

    def runner():
        try:
            result = work()
        except Exception:
            result = None
        try:
            _main_thread_call.call.emit(lambda: done(result))
        except Exception:
            pass  # the app is already gone

    threading.Thread(target=runner, daemon=True).start()


def _frozen_update_available():
    """Packaged app: is a newer release out? Compares the release tag, else the exe itself."""
    latest_tag = ""
    try:
        with _urlopen(GITHUB_RELEASES_API, 10) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="ignore") or "{}")
            latest_tag = _parse_version_tag(data.get("tag_name") or "")
    except Exception:
        latest_tag = ""
    if latest_tag and _compare_versions(APP_VERSION, latest_tag) < 0:
        return True
    remote_bytes = _download_remote_exe_bytes(APP_UPDATE_EXE_URL)
    if not remote_bytes:
        return False
    remote_hash = _sha256_of_bytes(remote_bytes)
    local_hash = _sha256_of_file(Path(sys.executable).resolve())
    return bool(remote_hash and local_hash and remote_hash != local_hash)


def _busy_dialog(parent_window, text):
    from PySide6.QtWidgets import QProgressDialog
    dlg = QProgressDialog(text, None, 0, 0, parent_window)
    dlg.setWindowTitle("Updating App")
    dlg.setCancelButton(None)
    dlg.setAutoClose(False)
    dlg.setAutoReset(False)
    dlg.setWindowModality(Qt.ApplicationModal)
    dlg.setMinimumDuration(0)
    dlg.show()
    return dlg


def _offer_exe_update(parent_window):
    """Packaged app: ask, then download the new exe and swap it in after the app closes."""
    install_btn, later_btn = QMessageBox.Yes, QMessageBox.No
    reply = QMessageBox.question(parent_window, "Update Available",
                                 "A new version is available. Install now or later?",
                                 install_btn | later_btn, install_btn)
    if reply != install_btn:
        return
    dlg = _busy_dialog(parent_window, "Updating App...")

    def finished(started):
        dlg.close()
        if started:
            QTimer.singleShot(50, lambda: QApplication.instance().quit())
        else:
            QMessageBox.warning(parent_window, "Update", "The update couldn't be downloaded. Try again later.")

    run_in_background(lambda: _start_exe_swap_with_bytes(_download_remote_exe_bytes(APP_UPDATE_EXE_URL)), finished)


def apply_source_update(pending):
    """Bring the source copy up to date. Returns (ok, message). A git copy is only fast-forwarded,
    and only when it has no changes of its own, so it can never be left half-updated."""
    if pending.get("kind") == "file":
        target = Path(__file__).resolve()
        temp = target.with_name(target.name + ".new")
        temp.write_bytes(pending["data"])
        os.replace(temp, target)
        return True, ""
    repo = pending["repo"]
    changes = _git(repo, "status", "--porcelain", "--untracked-files=no", timeout=15)
    if changes.returncode == 0 and changes.stdout.strip():
        return False, ("This copy of the app has changes of its own, so it wasn't updated automatically. "
                       "Update it with git pull when you're ready.")
    pull = _git(repo, "pull", "--ff-only", timeout=120)
    if pull.returncode != 0:
        detail = ((pull.stderr or pull.stdout or "").strip().splitlines() or ["git pull failed"])[-1]
        return False, f"The update couldn't be applied.\n\n{detail}"
    return True, ""


def request_restart():
    """Quit now; main() then starts the updated app in this one's place."""
    global _RESTART_AFTER_QUIT
    _RESTART_AFTER_QUIT = True
    QApplication.instance().quit()


def restart_app():
    """Start the updated App.py in place of this one (the same way Pulse does). macOS and Linux:
    the new version replaces this process, in the same terminal, so nothing is left behind.
    Windows: the terminal stays with the new version until it quits."""
    status("Restarting...")
    args = [sys.executable, str(Path(__file__).resolve()), *sys.argv[1:]]
    try:
        sys.stdout.flush()
    except Exception:
        pass
    if sys.platform == "win32":
        sys.exit(subprocess.call(args))
    os.execv(sys.executable, args)


def _offer_source_update(parent_window, pending):
    """Running from source: ask "Update and restart now?", listing what's new."""
    box = QMessageBox(parent_window)
    box.setWindowTitle("Update Available")
    box.setIcon(QMessageBox.Information)
    box.setText("A new version of Certificate Generator is available.\nUpdate and restart now?")
    notes = pending.get("notes") or []
    if notes:
        shown = "\n".join(f"• {note}" for note in notes[:6]) + ("\n• …" if len(notes) > 6 else "")
        box.setInformativeText(f"What's new:\n{shown}")
    update_btn = box.addButton("Update and restart", QMessageBox.AcceptRole)
    box.addButton("Later", QMessageBox.RejectRole)
    box.setDefaultButton(update_btn)
    box.exec()
    if box.clickedButton() is not update_btn:
        return
    dlg = _busy_dialog(parent_window, "Updating App...")

    def finished(result):
        dlg.close()
        ok, message = result or (False, "The update didn't finish.")
        if ok:
            request_restart()
        else:
            QMessageBox.warning(parent_window, "Update", message)

    run_in_background(lambda: apply_source_update(pending), finished)


def check_for_updates_on_startup(parent_window=None):
    """After the window opens: offer the update found before startup (running from source), or
    look for a newer release in the background (packaged app)."""
    try:
        if getattr(sys, "frozen", False):
            run_in_background(_frozen_update_available,
                              lambda found: _offer_exe_update(parent_window) if found else None)
        elif PENDING_UPDATE:
            _offer_source_update(parent_window, PENDING_UPDATE)
    except Exception:
        pass

def capitalize_each_word_preserving_rest(name):
    if not name:
        return name
    words = name.split()
    capitalized_words = []
    for word in words:
        if word and word[0].islower():
            capitalized_words.append(word[0].upper() + word[1:])
        else:
            capitalized_words.append(word)
    return " ".join(capitalized_words)


# ============================================================================
# Look and feel: a calm, light design language (shared with Pulse)
# ============================================================================

APP_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
           else Path(__file__).resolve().parent)
FONTS_DIR = APP_DIR / "Fonts"

C = {
    "bg": "#18181B",           # window and side panel
    "panel": "#1F1F23",        # popover, menus, floating bars
    "field": "#26262B",        # inputs and buttons
    "stage": "#111113",        # behind the page preview
    "text": "#EDEDEF",
    "text2": "#A1A1AA",
    "text3": "#71717A",
    "accent": "#8E44AD",       # the app's original purple
    "accent_hover": "#9B59B6",
    "accent_press": "#7D3C98",
    "accent_text": "#C9A3E0",  # purple for text and icons on dark
    "accent_line": "#B07CD8",  # selection frames on the preview
    "red": "#E5484D",
    "red_text": "#FF6B6F",
    "green": "#3DD68C",
    "amber": "#F5A524",
}

# Text colours offered in the style menu (a custom colour is always one click away)
SWATCHES = [
    ("Ink", "#111111"), ("White", "#FFFFFF"), ("Navy", "#1D3557"), ("Royal blue", "#2B59C3"),
    ("Emerald", "#0F6B4F"), ("Gold", "#B8860B"), ("Burgundy", "#7B1E2B"),
]

# Line icons, Lucide style (same set Pulse uses)
ICON_PATHS = {
    "award": '<path d="m15.477 12.89 1.515 8.526a.5.5 0 0 1-.81.47l-3.58-2.687a1 1 0 0 0-1.197 0l-3.586 2.686a.5.5 0 0 1-.81-.469l1.514-8.526"/><circle cx="12" cy="8" r="6"/>',
    "sheet": '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M8 13h2"/><path d="M14 13h2"/><path d="M8 17h2"/><path d="M14 17h2"/>',
    "file": '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M9 13h6"/><path d="M9 17h4"/>',
    "type": '<path d="M4 7V4h16v3"/><path d="M9 20h6"/><path d="M12 4v16"/>',
    "folder": '<path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/>',
    "folderOpen": '<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>',
    "plus": '<path d="M5 12h14"/><path d="M12 5v14"/>',
    "minus": '<path d="M5 12h14"/>',
    "x": '<path d="M18 6 6 18"/><path d="m6 6 12 12"/>',
    "chevronLeft": '<path d="m15 18-6-6 6-6"/>',
    "chevronRight": '<path d="m9 18 6-6-6-6"/>',
    "chevronDown": '<path d="m6 9 6 6 6-6"/>',
    "bold": '<path d="M6 12h9a4 4 0 0 1 0 8H7a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h7a4 4 0 0 1 0 8"/>',
    "italic": '<path d="M19 4h-9"/><path d="M14 20H5"/><path d="M15 4 9 20"/>',
    "underline": '<path d="M6 4v6a6 6 0 0 0 12 0V4"/><path d="M4 20h16"/>',
    "case": '<path d="m3 15 4-8 4 8"/><path d="M4 13h6"/><circle cx="18" cy="12" r="3"/><path d="M21 9v6"/>',
    "alignLeft": '<path d="M21 6H3"/><path d="M15 12H3"/><path d="M17 18H3"/>',
    "alignCenter": '<path d="M21 6H3"/><path d="M17 12H7"/><path d="M19 18H5"/>',
    "alignRight": '<path d="M21 6H3"/><path d="M21 12H9"/><path d="M21 18H7"/>',
    "center": '<path d="M12 2v20"/><path d="M8 10H4a2 2 0 0 1-2-2V6c0-1.1.9-2 2-2h4"/><path d="M16 10h4a2 2 0 0 0 2-2V6a2 2 0 0 0-2-2h-4"/><path d="M8 20H7a2 2 0 0 1-2-2v-2c0-1.1.9-2 2-2h1"/><path d="M16 14h1a2 2 0 0 1 2 2v2a2 2 0 0 1-2 2h-1"/>',
    "fit": '<path d="M8 3H5a2 2 0 0 0-2 2v3"/><path d="M21 8V5a2 2 0 0 0-2-2h-3"/><path d="M3 16v3a2 2 0 0 0 2 2h3"/><path d="M16 21h3a2 2 0 0 0 2-2v-3"/>',
    "user": '<circle cx="12" cy="8" r="5"/><path d="M20 21a8 8 0 0 0-16 0"/>',
    "shapeSquare": '<rect x="4" y="4" width="16" height="16" rx="1"/>',
    "shapeRounded": '<rect x="4" y="4" width="16" height="16" rx="5"/>',
    "shapeCircle": '<circle cx="12" cy="12" r="8"/>',
    "trash": '<path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/>',
}

QSS = """
QMainWindow, QWidget#root { background: @bg; }
QLabel { background: transparent; color: @text; }
QToolTip { color: @text; background: #2A2A30; border: 1px solid rgba(255,255,255,30); border-radius: 4px;
           padding: 4px 7px; font-size: 12px; }

QFrame#sidebar { background: @bg; border-right: 1px solid #0C0C0E; }
QLabel#logo { background: @accent; border-radius: 6px; }
QLabel#brandName { font-size: 13px; font-weight: 600; }
QLabel#brandSub { font-size: 11px; color: @text3; }
QFrame#footer { background: @bg; border-top: 1px solid rgba(255,255,255,16); }

QFrame#section { background: transparent; border: none; border-top: 1px solid rgba(255,255,255,14); }
QLabel#sectionTitle { font-size: 11px; font-weight: 600; color: @text3; }
QLabel#sectionCount { font-size: 11px; color: @text3; }
QLabel#muted { color: @text3; font-size: 12px; }
QLabel#fieldLabel { color: @text2; font-size: 12px; }
QLabel#detectText { font-size: 11px; color: @text3; }

QFrame#fileRow, QFrame#layerRow, QFrame#sigChip { background: transparent; border: 1px solid transparent; border-radius: 6px; }
QFrame#fileRow:hover, QFrame#layerRow:hover, QFrame#sigChip:hover { background: rgba(255,255,255,10); }
QFrame#fileRow[error="true"] { background: rgba(229,72,77,18); border-color: rgba(229,72,77,150); }
QFrame#layerRow[selected="true"], QFrame#sigChip[selected="true"] { background: rgba(142,68,173,40);
                                                                    border-color: rgba(176,124,216,150); }
QLabel#fileTitle { font-size: 13px; }
QLabel#fileTitle[empty="true"] { color: @text2; }
QLabel#fileMeta { font-size: 11px; color: @text3; }
QLabel#fileMeta[error="true"] { color: @red_text; }
QLabel#layerTitle { font-size: 12px; color: @text2; }
QLabel#sizeText { font-size: 11px; color: @text3; }
QLabel#letterBadge { background: rgba(255,255,255,14); border-radius: 4px; color: @text2; font-size: 10px; font-weight: 600; }
QLabel#letterBadge[detected="true"] { background: @accent; color: #FFFFFF; }
QLabel#kindTag { color: @text3; font-size: 10px; font-weight: 600; }
QLabel#kindTag[kind="name"] { color: @accent_text; }
QLabel#sigThumb { background: #FFFFFF; border-radius: 3px; }
QLabel#sigMeta { font-size: 11px; color: @text3; }

QFrame#menuItem { background: transparent; border-radius: 4px; }
QFrame#menuItem:hover { background: rgba(142,68,173,110); }
QFrame#menuItem[selected="true"] { background: rgba(142,68,173,55); }
QLabel#menuHeader { color: @text3; font-size: 11px; font-weight: 600; padding: 4px 8px 6px 8px; }
QLabel#menuTitle { font-size: 12px; }
QLabel#menuSample { font-size: 11px; color: @text3; }

QPushButton { background: @field; color: @text; border: 1px solid rgba(255,255,255,22); border-radius: 5px;
              padding: 5px 12px; font-size: 12px; }
QPushButton:hover { background: #2E2E34; border-color: rgba(255,255,255,40); }
QPushButton:pressed { background: #232328; }
QPushButton:disabled { color: @text3; background: transparent; border-color: rgba(255,255,255,12); }
QPushButton#primary { color: #F1E4FA; font-size: 13px; font-weight: 600; min-height: 34px; padding: 0 18px;
    border-radius: 18px;
    border: 1px solid qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 rgba(200,148,235,150), stop:1 rgba(150,124,244,150));
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 rgba(142,68,173,95), stop:1 rgba(110,70,201,95)); }
QPushButton#primary:hover { color: #FFFFFF;
    border: 1px solid qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 rgba(214,170,245,210), stop:1 rgba(170,148,252,210));
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 rgba(142,68,173,140), stop:1 rgba(110,70,201,140)); }
QPushButton#primary:pressed {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 rgba(142,68,173,70), stop:1 rgba(110,70,201,70)); }
QPushButton#primary:disabled { color: rgba(241,228,250,120);
    border: 1px solid rgba(190,140,230,60);
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 rgba(142,68,173,40), stop:1 rgba(110,70,201,40)); }
QPushButton#link { background: transparent; border: none; color: @text2; padding: 2px 6px; min-height: 20px; }
QPushButton#link:hover { color: @text; background: rgba(255,255,255,12); }
QPushButton#link:disabled { color: rgba(255,255,255,55); }
QPushButton#picker { text-align: left; padding: 0 26px 0 8px; min-height: 26px; max-height: 26px; }
QPushButton#danger { background: transparent; border: none; color: @red_text; padding: 0 6px; min-height: 26px; }
QPushButton#danger:hover { background: rgba(229,72,77,30); }
QPushButton#zoomLabel { background: transparent; border: none; padding: 0 2px; min-width: 40px; min-height: 24px;
                        font-size: 11px; color: @text2; }
QPushButton#zoomLabel:hover { color: @text; }

QToolButton { background: transparent; border: none; border-radius: 4px; color: @text2; }
QToolButton:hover { background: rgba(255,255,255,14); }
QToolButton:pressed { background: rgba(255,255,255,22); }
QToolButton:checked { background: rgba(142,68,173,120); }
QToolButton:disabled { background: transparent; }
QToolButton#square { background: @field; border: 1px solid rgba(255,255,255,22); border-radius: 18px; }
QToolButton#square:hover { background: #2E2E34; border-color: rgba(255,255,255,40); }
QFrame#segment { background: @field; border: 1px solid rgba(255,255,255,18); border-radius: 5px; }
QFrame#segment QToolButton { border-radius: 3px; color: @text2; font-size: 11px; padding: 0 8px; }
QFrame#segment QToolButton:checked { background: @accent; color: #FFFFFF; }

QLabel#navTitle { font-size: 12px; font-weight: 600; }
QLabel#navCount { font-size: 11px; color: @text3; }
QLabel#popTitle { font-size: 13px; font-weight: 600; }
QLabel#popSub { font-size: 11px; color: @text3; }
QLabel#popLabel { font-size: 11px; color: @text3; }
QFrame#popLine { background: rgba(255,255,255,16); max-height: 1px; min-height: 1px; border: none; }
QFrame#vline { background: rgba(255,255,255,24); max-width: 1px; min-width: 1px; border: none; }

QLineEdit#field, QSpinBox#field { background: @field; border: 1px solid rgba(255,255,255,22); border-radius: 5px;
    padding: 3px 6px; min-height: 18px; font-size: 12px; color: @text; selection-background-color: rgba(142,68,173,170); }
QLineEdit#field:focus, QSpinBox#field:focus { border-color: @accent_line; }

QSlider::groove:horizontal { height: 3px; background: rgba(255,255,255,30); border-radius: 1px; }
QSlider::sub-page:horizontal { background: @accent_line; border-radius: 1px; }
QSlider::handle:horizontal { background: #EDEDEF; border: none; width: 12px; height: 12px; margin: -5px 0; border-radius: 6px; }
QSlider::handle:horizontal:hover { background: #FFFFFF; }

QProgressBar { background: rgba(255,255,255,18); border: none; border-radius: 1px; max-height: 3px; min-height: 3px; }
QProgressBar::chunk { background: @accent_line; border-radius: 1px; }
QLabel#status { color: @text3; font-size: 11px; }
QLabel#status[state="error"] { color: @red_text; }
QLabel#status[state="ok"] { color: @green; }

QScrollArea { background: transparent; border: none; }
QAbstractScrollArea::corner { background: transparent; border: none; }
QScrollBar:vertical { background: transparent; width: 8px; margin: 2px 1px 2px 0; }
QScrollBar::handle:vertical { background: rgba(255,255,255,40); border-radius: 3px; min-height: 30px; }
QScrollBar::handle:vertical:hover { background: rgba(255,255,255,72); }
QScrollBar:horizontal { background: transparent; height: 8px; margin: 0 2px 1px 2px; }
QScrollBar::handle:horizontal { background: rgba(255,255,255,40); border-radius: 3px; min-width: 30px; }
QScrollBar::handle:horizontal:hover { background: rgba(255,255,255,72); }
QScrollBar::add-line, QScrollBar::sub-line { width: 0px; height: 0px; border: none; background: none; }
QScrollBar::add-page, QScrollBar::sub-page { background: none; }

QFrame#stageEmpty { background: @stage; }
QFrame#dropzone { background: transparent; border: 1px dashed rgba(255,255,255,40); border-radius: 8px; }
QFrame#dropzone:hover { border-color: @accent_line; background: rgba(142,68,173,18); }
QLabel#emptyTitle { font-size: 14px; font-weight: 600; }
QLabel#emptySub { font-size: 12px; color: @text3; }

QMenu { background: @panel; border: 1px solid rgba(255,255,255,26); border-radius: 6px; padding: 4px; }
QMenu::item { padding: 6px 14px 6px 10px; border-radius: 4px; color: @text; font-size: 12px; }
QMenu::item:selected { background: rgba(142,68,173,120); }
QMenu::item:disabled { color: @text3; }
QMenu::separator { height: 1px; background: rgba(255,255,255,18); margin: 4px; }
QMenu::indicator { width: 12px; height: 12px; padding-left: 4px; }

QDialog, QMessageBox { background: @panel; }
QMessageBox QLabel { font-size: 13px; }
"""


def build_stylesheet():
    css = QSS
    # Longest names first so "@accent_text" isn't eaten by "@accent"
    for key in sorted(C, key=len, reverse=True):
        css = css.replace("@" + key, C[key])
    return css


def theme_palette():
    """Dark palette, so dialogs and anything the style sheet doesn't reach match the app."""
    pal = QPalette()
    roles = {
        QPalette.Window: C["bg"], QPalette.WindowText: C["text"], QPalette.Base: C["field"],
        QPalette.AlternateBase: C["panel"], QPalette.Text: C["text"], QPalette.Button: C["field"],
        QPalette.ButtonText: C["text"], QPalette.Highlight: C["accent"], QPalette.HighlightedText: "#FFFFFF",
        QPalette.ToolTipBase: C["panel"], QPalette.ToolTipText: C["text"], QPalette.Link: C["accent_text"],
        QPalette.PlaceholderText: C["text3"], QPalette.BrightText: "#FFFFFF", QPalette.Light: "#3A3A40",
        QPalette.Midlight: "#2E2E34", QPalette.Mid: "#232328", QPalette.Dark: "#121214", QPalette.Shadow: "#000000",
    }
    for role, colour in roles.items():
        pal.setColor(role, QColor(colour))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        pal.setColor(QPalette.Disabled, role, QColor(C["text3"]))
    return pal


def ui_dpr():
    try:
        return max(1.0, float(QApplication.instance().devicePixelRatio()))
    except Exception:
        return 1.0


_ICON_CACHE = {}


def icon_pixmap(name, color=None, size=16, stroke=1.8):
    color = color or C["text2"]
    key = (name, color, size, stroke)
    cached = _ICON_CACHE.get(key)
    if cached is not None:
        return cached
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
           f'stroke="{color}" stroke-width="{stroke}" stroke-linecap="round" stroke-linejoin="round">'
           f'{ICON_PATHS.get(name, "")}</svg>')
    dpr = ui_dpr()
    pm = QPixmap(int(round(size * dpr)), int(round(size * dpr)))
    pm.fill(Qt.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.Antialiasing)
    QSvgRenderer(QByteArray(svg.encode("utf-8"))).render(painter)
    painter.end()
    pm.setDevicePixelRatio(dpr)
    _ICON_CACHE[key] = pm
    return pm


def make_icon(name, color=None, size=16, on_color=None, stroke=1.8):
    icon = QIcon()
    icon.addPixmap(icon_pixmap(name, color, size, stroke), QIcon.Normal, QIcon.Off)
    if on_color:
        icon.addPixmap(icon_pixmap(name, on_color, size, stroke), QIcon.Normal, QIcon.On)
    icon.addPixmap(icon_pixmap(name, "#4A4A52", size, stroke), QIcon.Disabled, QIcon.Off)
    return icon


def set_prop(widget, name, value):
    """Set a dynamic property and make the style sheet notice it."""
    if widget.property(name) == value:
        return
    widget.setProperty(name, value)
    widget.style().unpolish(widget)
    widget.style().polish(widget)
    widget.update()


def paint_soft_shadow(painter, rect, radius, layers=10, alpha=5, dy=6, rgb=(0, 0, 0)):
    """A cheap, crisp drop shadow: stacked translucent rounded rectangles."""
    painter.save()
    painter.setPen(Qt.NoPen)
    painter.setBrush(QColor(rgb[0], rgb[1], rgb[2], alpha))
    for i in range(layers, 0, -1):
        painter.drawRoundedRect(QRectF(rect).adjusted(-i, -i + dy, i, i + dy), radius + i, radius + i)
    painter.restore()


def style_menu(menu):
    """Rounded, borderless popup menus."""
    menu.setWindowFlags(menu.windowFlags() | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
    menu.setAttribute(Qt.WA_TranslucentBackground, True)
    return menu


def colour_luminance(hex_color):
    c = QColor(hex_color or "#000000")
    return 0.2126 * c.redF() + 0.7152 * c.greenF() + 0.0722 * c.blueF()


# ============================================================================
# Spreadsheets: reading, and Pulse-style column detection
# ============================================================================

SHEET_EXTS = (".xlsx", ".xlsm", ".xls", ".csv")
FONT_EXTS = (".ttf", ".otf")
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp")

KIND_LABELS = {"name": "Name", "email": "Email", "phone": "Phone", "date": "Date", "number": "Number", "text": "Text",
               "image": "Picture"}

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
_NUMBER_RE = re.compile(r"^[-+]?\d+(?:[.,]\d+)?%?$")
_PHONE_RE = re.compile(r"^\+?[\d\s\-().]{7,22}$")
_DATE_RE = re.compile(
    r"^(\d{1,2}\s+[^\W\d_]+,?\s+\d{4}|[^\W\d_]+\s+\d{1,2},?\s+\d{4}|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}"
    r"|\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4})(?:,?\s+\d{1,2}:\d{2}(?::\d{2})?)?$")
_PERSON_RE = re.compile(r"^[^\W\d_]+(?:[ .'’\-]+[^\W\d_]+)*\.?$")
_NAME_HEADER_STRONG = re.compile(
    r"^\s*(full[\s_]*name|name|names|student(?:[\s_]*name)?|participant(?:[\s_]*name)?|attendee(?:[\s_]*name)?"
    r"|recipient(?:[\s_]*name)?|trainee(?:[\s_]*name)?|candidate(?:[\s_]*name)?|graduate(?:[\s_]*name)?"
    r"|member(?:[\s_]*name)?|الاسم(?: الكامل)?|اسم(?: الطالب| المشارك| المتدرب)?)\s*$", re.I)
_NAME_HEADER_WEAK = re.compile(r"name|student|participant|attendee|recipient|trainee|candidate|graduate|اسم", re.I)
_NAME_HEADER_OTHER = re.compile(
    r"course|company|event|school|universit|organi[sz]ation|program|file|user|team|group|class|workshop|"
    r"instructor|trainer|teacher|father|mother|parent|manager|supervisor|first|last|middle|nick|sur|family|"
    r"title|certificate|department|city|country|address|role|position|job|major|subject|track|level|grade|"
    r"status|gender|nationality|location|branch|category|type|special", re.I)


def column_letter(index):
    letters, index = "", index + 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def format_cell(value):
    """What a spreadsheet cell should read as on a certificate."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, datetime.datetime):
        if value.hour or value.minute or value.second:
            return f"{value.day} {value.strftime('%B %Y, %H:%M')}"
        return f"{value.day} {value.strftime('%B %Y')}"
    if isinstance(value, datetime.date):
        return f"{value.day} {value.strftime('%B %Y')}"
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else f"{value:.10g}"
    return str(value).strip()


def _frame_to_table(df):
    """A pandas frame as (headers, rows), every cell already turned into display text."""
    headers, seen = [], set()
    for i, col in enumerate(df.columns):
        name = str(col).strip()
        if not name or name.lower().startswith("unnamed:"):
            name = f"Column {column_letter(i)}"
        if name in seen:
            name = f"{name} ({column_letter(i)})"
        seen.add(name)
        headers.append(name)
    rows = [[format_cell(v) for v in row] for row in df.itertuples(index=False, name=None)]
    return headers, rows


def _read_csv(path):
    df, error = None, None
    for encoding in ("utf-8-sig", "cp1256", "latin-1"):
        try:
            df = pd.read_csv(path, encoding=encoding, dtype=str, keep_default_na=False)
            break
        except UnicodeDecodeError as exc:
            error = exc
    if df is None:
        raise error or ValueError("Couldn't read this CSV file")
    return df


def is_excel(path):
    return os.path.splitext(path)[1].lower() in (".xlsx", ".xlsm", ".xls")


_X_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_X_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_X_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_X_RD = "{http://schemas.microsoft.com/office/spreadsheetml/2017/richdata}"
_X_WEBIMG = "{http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage}"
_CELL_REF = re.compile(r"([A-Z]+)(\d+)")


def _zip_rels(z, part):
    """A package part's relationships: {id: path of the target inside the zip}."""
    folder, name = posixpath.split(part)
    rels = posixpath.join(folder, "_rels", name + ".rels")
    if rels not in z.namelist():
        return {}
    out = {}
    for rel in ET.fromstring(z.read(rels)).findall(_X_PKG + "Relationship"):
        target = rel.get("Target", "")
        if rel.get("TargetMode") == "External":
            continue
        out[rel.get("Id")] = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
    return out


def read_cell_pictures(path):
    """Pictures inside cells, which pandas and openpyxl can't see: Excel's "Place in Cell" pictures,
    and pictures from the =IMAGE("https://...") formula (the copy Excel saves in the file is used,
    nothing is downloaded).
    Returns {sheet name: {(data row, column index): picture file inside the workbook}}, where data
    row 0 is the row under the header. Each cell points through Excel's rich-value tables:
    cell vm -> value metadata -> rich value -> image relationship -> xl/media/..."""
    if os.path.splitext(path)[1].lower() not in (".xlsx", ".xlsm"):
        return {}
    try:
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            parts = ("xl/workbook.xml", "xl/metadata.xml", "xl/richData/rdrichvalue.xml",
                     "xl/richData/rdrichvaluestructure.xml")
            if not all(part in names for part in parts):
                return {}
            # Rich value structures: where each keeps its picture number, and which kind it is
            image_key = []  # per structure: ("local" | "web", position of the number) or None
            for st in ET.fromstring(z.read("xl/richData/rdrichvaluestructure.xml")).findall(_X_RD + "s"):
                keys = [k.get("n") or "" for k in st.findall(_X_RD + "k")]
                found = None
                for pos, key in enumerate(keys):
                    if key == "_rvRel:LocalImageIdentifier":
                        found = ("local", pos)
                    elif key.endswith("WebImageIdentifier"):
                        found = ("web", pos)
                image_key.append(found)
            rel_part = "xl/richData/richValueRel.xml"  # absent when every picture comes from IMAGE()
            rel_ids = [rel.get(_X_REL + "id") for rel in ET.fromstring(z.read(rel_part))] if rel_part in names else []
            rel_paths = _zip_rels(z, rel_part) if rel_part in names else {}
            web_copies = []  # IMAGE() pictures: the saved copy of each, in order
            web_part = "xl/richData/rdRichValueWebImage.xml"
            if web_part in names:
                web_rels = _zip_rels(z, web_part)
                for srd in ET.fromstring(z.read(web_part)).findall(_X_WEBIMG + "webImageSrd"):
                    blip = srd.find(_X_WEBIMG + "blip")
                    web_copies.append(web_rels.get(blip.get(_X_REL + "id")) if blip is not None else None)
            rich = []  # rich value number -> picture file, or None for other kinds of rich value
            for rv in ET.fromstring(z.read("xl/richData/rdrichvalue.xml")).findall(_X_RD + "rv"):
                s_idx = int(rv.get("s", "0"))
                values = [v.text for v in rv.findall(_X_RD + "v")]
                kind_pos = image_key[s_idx] if s_idx < len(image_key) else None
                picture = None
                if kind_pos is not None and kind_pos[1] < len(values) and (values[kind_pos[1]] or "").isdigit():
                    n = int(values[kind_pos[1]])
                    if kind_pos[0] == "local":
                        picture = rel_paths.get(rel_ids[n]) if n < len(rel_ids) else None
                    else:
                        picture = web_copies[n] if n < len(web_copies) else None
                rich.append(picture if picture in names else None)
            # Cell value metadata (vm="1" is the first entry) -> rich value number
            meta = ET.fromstring(z.read("xl/metadata.xml"))
            types = [t.get("name") for t in meta.iter(_X_MAIN + "metadataType")]
            future = {}
            for fm in meta.findall(_X_MAIN + "futureMetadata"):
                future[fm.get("name")] = [(rvb.get("i") if rvb is not None else None)
                                          for rvb in (bk.find(".//" + _X_RD + "rvb") for bk in fm.findall(_X_MAIN + "bk"))]
            vm_rich = []
            for bk in meta.iter(_X_MAIN + "valueMetadata"):
                for entry in bk.findall(_X_MAIN + "bk"):
                    rc = entry.find(_X_MAIN + "rc")
                    found = None
                    if rc is not None:
                        t, v = int(rc.get("t", "0")), int(rc.get("v", "0"))
                        kind = types[t - 1] if 0 < t <= len(types) else None
                        refs = future.get(kind, [])
                        if kind == "XLRICHVALUE" and v < len(refs) and refs[v] is not None:
                            found = int(refs[v])
                    vm_rich.append(found)
            # Which cells use them, sheet by sheet
            wb_rels = _zip_rels(z, "xl/workbook.xml")
            result = {}
            for sheet in ET.fromstring(z.read("xl/workbook.xml")).iter(_X_MAIN + "sheet"):
                part = wb_rels.get(sheet.get(_X_REL + "id"))
                if not part or part not in names:
                    continue
                first_row, cells = None, {}
                for _event, el in ET.iterparse(io.BytesIO(z.read(part))):
                    if el.tag != _X_MAIN + "c":
                        continue
                    m = _CELL_REF.match(el.get("r") or "")
                    if m:
                        col = 0
                        for ch in m.group(1):
                            col = col * 26 + ord(ch) - 64
                        row = int(m.group(2))
                        first_row = row if first_row is None else min(first_row, row)
                        vm = el.get("vm")
                        if vm and vm.isdigit() and 0 < int(vm) <= len(vm_rich):
                            n = vm_rich[int(vm) - 1]
                            if n is not None and n < len(rich) and rich[n]:
                                cells[(row, col - 1)] = rich[n]
                    el.clear()
                if cells:
                    result[sheet.get("name")] = {(row - first_row - 1, col): pic
                                                 for (row, col), pic in cells.items() if row > first_row}
            return result
    except Exception:
        return {}


def read_picture(path, picture):
    with zipfile.ZipFile(path) as z:
        return z.read(picture)


def _blank_picture_cells(rows, pictures):
    for (r, c) in pictures:
        if r < len(rows) and c < len(rows[r]):
            rows[r][c] = ""


def read_sheet(path, sheet=None):
    """Read one sheet (the named one, else the first): (headers, rows as display text, pictures)."""
    if not is_excel(path):
        headers, rows = _frame_to_table(_read_csv(path))
        return headers, rows, {}
    with pd.ExcelFile(path) as book:
        if sheet not in book.sheet_names:  # gone or not given: the first sheet
            sheet = book.sheet_names[0]
        headers, rows = _frame_to_table(book.parse(sheet))
    pictures = read_cell_pictures(path).get(sheet, {})
    _blank_picture_cells(rows, pictures)
    return headers, rows, pictures


def read_workbook(path):
    """Every sheet, in workbook order: ({sheet name: (headers, rows)}, {sheet name: pictures}).
    A CSV is one sheet."""
    if not is_excel(path):
        return {"CSV": _frame_to_table(_read_csv(path))}, {}
    book = {str(name): _frame_to_table(df) for name, df in pd.read_excel(path, sheet_name=None).items()}
    pictures = read_cell_pictures(path)
    for name, pics in pictures.items():
        if name in book:
            _blank_picture_cells(book[name][1], pics)
    return book, pictures


def _looks_like_person(value):
    return 1 <= len(value.split()) <= 6 and 2 <= len(value) <= 60 and bool(_PERSON_RE.match(value))


def profile_columns(headers, rows, pictures=None):
    """Describe each column (kind, sample, how name-like it is), like Pulse does for phone numbers.
    Columns holding pictures placed in cells are of kind "image"."""
    columns = []
    picture_counts = {}
    for (_r, c) in (pictures or {}):
        picture_counts[c] = picture_counts.get(c, 0) + 1
    for i, header in enumerate(headers):
        values = [r[i] for r in rows if i < len(r) and r[i]]
        pics = picture_counts.get(i, 0)
        if pics and pics >= len(values):
            columns.append({"index": i, "letter": column_letter(i), "header": header, "kind": "image",
                            "filled": pics + len(values), "sample": f"{pics} picture{'s' if pics != 1 else ''}", "score": 0.0})
            continue
        if not values:
            continue
        sample = values[:500]
        n = float(len(sample))

        def share(test):
            return sum(1 for v in sample if test(v)) / n

        emails = share(lambda v: bool(_EMAIL_RE.match(v)))
        numbers = share(lambda v: bool(_NUMBER_RE.match(v)))
        phones = share(lambda v: bool(_PHONE_RE.match(v)) and 8 <= sum(ch.isdigit() for ch in v) <= 15)
        dates = share(lambda v: bool(_DATE_RE.match(v)))
        people = share(_looks_like_person)
        avg_words = sum(len(v.split()) for v in sample) / n

        if emails >= 0.6:
            kind = "email"
        elif dates >= 0.6:
            kind = "date"
        elif phones >= 0.6:
            kind = "phone"
        elif numbers >= 0.6:
            kind = "number"
        else:
            kind = "text"

        score = 0.0
        if kind == "text":
            strong = bool(_NAME_HEADER_STRONG.match(header))
            other = bool(_NAME_HEADER_OTHER.search(header))
            if strong:
                score += 3
            elif _NAME_HEADER_WEAK.search(header):
                score += 1 if other else 2
            score += 2 * people + (0.5 if 1.6 <= avg_words <= 4.5 else 0)
            if score >= 2.4 and (strong or (people >= 0.5 and not other)):
                kind = "name"
        columns.append({"index": i, "letter": column_letter(i), "header": header, "kind": kind,
                        "filled": len(values), "sample": values[0], "score": score})
    return columns


def detect_name_column(columns):
    """The likeliest name column, or None. Ties go to the leftmost column."""
    best = None
    for col in columns:
        if col["kind"] == "name" and (best is None or col["score"] > best["score"]):
            best = col
    return best


ROW_INDEX = ("row",)  # record key (not a string, so never a header) holding the spreadsheet row number


def build_records(headers, rows, key_column):
    """One dict per certificate. Like before, the list ends at the first blank cell of the key column."""
    index = {h: i for i, h in enumerate(headers)}
    key = index.get(key_column)
    records = []
    for row_number, row in enumerate(rows):
        record = {h: (row[i] if i < len(row) else "") for h, i in index.items()}
        if key is not None:
            if not record[key_column]:
                break
        elif not any(record.values()):
            continue
        record[ROW_INDEX] = row_number
        records.append(record)
    return records


def describe_page(width, height):
    sizes = {"A4": (595.3, 841.9), "Letter": (612.0, 792.0), "A3": (841.9, 1190.6),
             "Legal": (612.0, 1008.0), "A5": (419.5, 595.3)}
    short, long_ = sorted((width, height))
    orientation = "landscape" if width > height else "portrait"
    for name, (a, b) in sizes.items():
        if abs(short - a) < 3 and abs(long_ - b) < 3:
            return f"{name} {orientation}"
    return f"{width:.0f} × {height:.0f} pt · {orientation}"


def list_bundled_fonts():
    try:
        return sorted(str(p) for p in FONTS_DIR.iterdir() if p.suffix.lower() in FONT_EXTS)
    except Exception:
        return []


# ============================================================================
# Text fields ("layers"): one per spreadsheet column placed on the certificate
# ============================================================================

TEXT_ALIGNS = ("left", "center", "right")
LAYER_KEYS = ("kind", "column", "size", "color", "bold", "italic", "underline", "align", "font", "x", "y", "w", "h",
              "title_case", "shape", "fit", "border", "border_color", "rect_aspect")
PHOTO_SHAPES = ("square", "rounded", "circle")
PHOTO_FITS = ("cover", "contain")
PHOTO_BORDERS = {"none": 0.0, "thin": 1.5, "thick": 4.0}  # line width in points
# Each field is a text box: "x" is the box's centre (None = the page centre), "w" its width and "y" the
# baseline, all in PDF points. Alignment places the text inside the box.
DEFAULT_BOX_FRACTION = 0.7
# Fonts usually come as a single file, so bold, italic and underline are drawn the same way in the
# preview and in the PDF: an outline stroke for bold, a 12 degree slant for italic, a bar for underline.
BOLD_STROKE = 0.04
ITALIC_SLANT = math.tan(math.radians(12))
UNDERLINE_OFFSET = 0.12
UNDERLINE_THICKNESS = 0.05


def new_layer(column, kind="text", like=None):
    layer = {
        "column": column, "size": 30 if kind == "name" else 16, "color": "#000000",
        "bold": False, "italic": False, "underline": False, "align": "center", "font": "",
        "x": None, "y": 300.0, "w": None, "title_case": kind == "name",
    }
    if like:
        layer["color"] = like.get("color") or "#000000"
    return layer


def new_photo_layer(column):
    """A photo field: a box showing each row's picture. "x"/"y" are the box centre (x None = page
    centre), "w"/"h" its size, all in PDF points."""
    return {"kind": "photo", "column": column, "x": None, "y": None, "w": None, "h": None,
            "shape": "rounded", "fit": "cover", "border": "none", "border_color": "#FFFFFF"}


def is_photo(layer):
    return (layer or {}).get("kind") == "photo"


def ensure_photo_box(layer, page_width, page_height):
    if not page_width or not page_height:
        return False
    if not layer.get("w") or not layer.get("h"):
        layer["h"] = round(page_height * 0.24, 1)
        layer["w"] = round(layer["h"] * (1.0 if layer.get("shape") == "circle" else 0.8), 1)
    if layer.get("y") is None:
        layer["y"] = round(page_height * 0.5, 1)
    return True


def sanitize_layer(data):
    """A layer from saved session data, or None if it's unusable."""
    if not isinstance(data, dict) or not data.get("column"):
        return None
    if data.get("kind") == "photo":
        layer = new_photo_layer(str(data["column"]))
        if data.get("shape") in PHOTO_SHAPES:
            layer["shape"] = data["shape"]
        if data.get("fit") in PHOTO_FITS:
            layer["fit"] = data["fit"]
        if data.get("border") in PHOTO_BORDERS:
            layer["border"] = data["border"]
        colour = data.get("border_color")
        if isinstance(colour, str) and QColor(colour).isValid():
            layer["border_color"] = QColor(colour).name().upper()
        try:
            for key in ("x", "y", "w", "h", "rect_aspect"):
                if data.get(key) is not None:
                    layer[key] = float(data[key])
        except (TypeError, ValueError):
            pass
        return layer
    layer = new_layer(str(data["column"]))
    try:
        layer["size"] = int(max(4, min(400, round(float(data.get("size", 30))))))
    except (TypeError, ValueError):
        pass
    color = data.get("color")
    if isinstance(color, str) and QColor(color).isValid():
        layer["color"] = QColor(color).name().upper()
    for key in ("bold", "italic", "underline", "title_case"):
        if key in data:
            layer[key] = bool(data[key])
    if data.get("align") in TEXT_ALIGNS:
        layer["align"] = data["align"]
    font = data.get("font")
    if isinstance(font, str) and font and os.path.exists(font):
        layer["font"] = font
    try:
        layer["x"] = None if data.get("x") is None else float(data["x"])
        layer["y"] = float(data.get("y", 300))
        layer["w"] = None if not data.get("w") else max(10.0, float(data["w"]))
    except (TypeError, ValueError):
        pass
    return layer


def ensure_layer_box(layer, page_width):
    """Give a text field its box once the page width is known. Fields saved before boxes existed
    kept "x" as the point the text hung from; they get a box that leaves the text where it was."""
    if not page_width:
        return False
    if layer.get("w"):
        return True
    default = page_width * DEFAULT_BOX_FRACTION
    x = layer.get("x")
    if x is None:
        layer["w"] = round(default, 1)
        return True
    x = float(x)
    align = layer.get("align", "center")
    if align == "left":
        w = max(20.0, min(default, page_width - x))
        layer["x"] = round(x + w / 2.0, 1)
    elif align == "right":
        w = max(20.0, min(default, x))
        layer["x"] = round(x - w / 2.0, 1)
    else:
        w = max(20.0, min(default, 2.0 * min(x, page_width - x)))
    layer["w"] = round(w, 1)
    return True


TEXT_REF_PX = 200.0
# Scripts reportlab can't lay out itself (it neither joins letters nor runs right-to-left)
_COMPLEX_SCRIPT = re.compile("[֐-ࣿऀ-෿฀-໿က-႟ក-៿יִ-﷿ﹰ-﻿]")


def build_text_path(family, text):
    """Text laid out by Qt the way the preview shows it: letters joined, right-to-left where
    needed, missing letters taken from a fallback font. Returns (outline at TEXT_REF_PX pixels
    with y going down from the baseline, advance width, ascent, descent)."""
    font = QFont(family)
    font.setPixelSize(int(TEXT_REF_PX))
    font.setKerning(False)  # reportlab doesn't kern, so Latin text matches the PDF exactly
    font.setHintingPreference(QFont.PreferNoHinting)
    fm = QFontMetricsF(font)
    path = QPainterPath()
    path.addText(0, 0, font, text)
    path.setFillRule(Qt.WindingFill)
    return path, fm.horizontalAdvance(text), fm.ascent(), fm.descent()


def needs_outline(text, font_name):
    """True when reportlab can't draw this text with this font: joined or right-to-left scripts
    (Arabic, Hebrew, Indic, Thai...) or letters the font file doesn't have."""
    if _COMPLEX_SCRIPT.search(text):
        return True
    cmap = getattr(pdfmetrics.getFont(font_name).face, "charToGlyph", None)
    return bool(cmap) and any(ord(ch) not in cmap for ch in text if not ch.isspace())


def text_left_in_box(layer, text_width, page_width):
    """Where the text starts (PDF points from the left) inside the field's box."""
    centre = page_width / 2.0 if layer.get("x") is None else float(layer["x"])
    box_w = float(layer.get("w") or page_width * DEFAULT_BOX_FRACTION)
    align = layer.get("align", "center")
    if align == "left":
        return centre - box_w / 2.0
    if align == "right":
        return centre + box_w / 2.0 - text_width
    return centre - text_width / 2.0


def layer_value(layer, record):
    if not record or not layer:
        return ""
    value = record.get(layer.get("column"), "") or ""
    if value and layer.get("title_case"):
        value = capitalize_each_word_preserving_rest(value)
    return value


def hex_to_rgb01(hex_color):
    c = QColor(hex_color or "#000000")
    if not c.isValid():
        c = QColor("#000000")
    return c.redF(), c.greenF(), c.blueF()


def register_pdf_font(path):
    name = "CG_" + hashlib.md5(os.path.abspath(path).encode("utf-8")).hexdigest()[:12]
    if name not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont(name, path))
    return name


def draw_text_layer(can, layer, text, font_name, page_width, family=None):
    """Draw one text field on a reportlab canvas, matching the on-screen preview. Latin text is
    real PDF text; text reportlab can't lay out (Arabic and the like) is drawn as the outlines
    Qt shapes for the preview."""
    ensure_layer_box(layer, page_width)
    size = float(layer.get("size") or 30)
    outline = build_text_path(family, text) if family and needs_outline(text, font_name) else None
    width = outline[1] * size / TEXT_REF_PX if outline else pdfmetrics.stringWidth(text, font_name, size)
    left = text_left_in_box(layer, width, page_width)
    y = float(layer.get("y") or 0)
    r, g, b = hex_to_rgb01(layer.get("color"))
    can.saveState()
    can.setFillColorRGB(r, g, b)
    can.setStrokeColorRGB(r, g, b)
    if layer.get("bold"):
        can.setLineWidth(size * BOLD_STROKE)
        can.setLineJoin(1)
    if outline:
        k = size / TEXT_REF_PX
        slant = ITALIC_SLANT if layer.get("italic") else 0.0
        ref = outline[0]

        def point(e):
            return left + k * (e.x - slant * e.y), y - k * e.y

        path = can.beginPath()
        i, count = 0, ref.elementCount()
        while i < count:
            e = ref.elementAt(i)
            if e.type == QPainterPath.ElementType.MoveToElement:
                path.moveTo(*point(e))
                i += 1
            elif e.type == QPainterPath.ElementType.CurveToElement and i + 2 < count:
                path.curveTo(*point(e), *point(ref.elementAt(i + 1)), *point(ref.elementAt(i + 2)))
                i += 3
            else:
                path.lineTo(*point(e))
                i += 1
        can.drawPath(path, stroke=1 if layer.get("bold") else 0, fill=1, fillMode=1)  # non-zero, like fonts
    else:
        can.saveState()
        can.translate(left, y)
        if layer.get("italic"):
            can.transform(1, 0, ITALIC_SLANT, 1, 0, 0)
        text_obj = can.beginText(0, 0)
        text_obj.setFont(font_name, size)
        if layer.get("bold"):
            text_obj.setTextRenderMode(2)  # fill, then stroke the outline
        text_obj.textOut(text)
        can.drawText(text_obj)
        can.restoreState()
    if layer.get("underline"):
        thickness = max(0.5, size * UNDERLINE_THICKNESS)
        can.rect(left, y - size * UNDERLINE_OFFSET - thickness / 2.0, width, thickness, stroke=0, fill=1)
    can.restoreState()


def prepare_photo(data, box_w, box_h, fit, dpi=300):
    """A row's picture ready for its box: turned upright (phone photos), cropped to fill the box
    or scaled to fit inside it, and no bigger than `dpi` needs. Returns (encoded bytes, width, height)."""
    img = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
    has_alpha = img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info)
    img = img.convert("RGBA" if has_alpha else "RGB")
    target_w = max(1, round(box_w / 72.0 * dpi))
    target_h = max(1, round(box_h / 72.0 * dpi))
    if fit == "cover":
        aspect = target_w / float(target_h)
        if img.width / float(img.height) > aspect:   # too wide: trim the sides
            new_w = max(1, round(img.height * aspect))
            left = (img.width - new_w) // 2
            img = img.crop((left, 0, left + new_w, img.height))
        else:                                         # too tall: trim top and bottom
            new_h = max(1, round(img.width / aspect))
            top = (img.height - new_h) // 2
            img = img.crop((0, top, img.width, top + new_h))
        if img.width > target_w:
            img = img.resize((target_w, target_h), Image.LANCZOS)
    else:
        img.thumbnail((target_w, target_h), Image.LANCZOS)
    out = io.BytesIO()
    if has_alpha:
        img.save(out, format="PNG")
    else:
        img.save(out, format="JPEG", quality=90)
    return out.getvalue(), img.width, img.height


def photo_draw_rect(layer, img_w, img_h, left, bottom):
    """Where the prepared picture goes inside the box (PDF points): the whole box for "cover",
    centred and scaled to fit for "contain"."""
    w, h = float(layer["w"]), float(layer["h"])
    if layer.get("fit") == "cover" or not img_w or not img_h:
        return left, bottom, w, h
    scale = min(w / img_w, h / img_h)
    dw, dh = img_w * scale, img_h * scale
    return left + (w - dw) / 2.0, bottom + (h - dh) / 2.0, dw, dh


def draw_photo_layer(can, layer, data, page_width, page_height):
    """Draw a row's picture in its photo field, clipped to the field's shape."""
    ensure_photo_box(layer, page_width, page_height)
    w, h = float(layer["w"]), float(layer["h"])
    centre_x = page_width / 2.0 if layer.get("x") is None else float(layer["x"])
    left, bottom = centre_x - w / 2.0, float(layer["y"]) - h / 2.0
    encoded, img_w, img_h = prepare_photo(data, w, h, layer.get("fit", "cover"))
    x, y, dw, dh = photo_draw_rect(layer, img_w, img_h, left, bottom)
    can.saveState()
    clip = can.beginPath()
    shape = layer.get("shape", "rounded")
    if shape == "circle":
        clip.ellipse(left, bottom, w, h)
    elif shape == "rounded":
        clip.roundRect(left, bottom, w, h, min(w, h) * 0.12)
    else:
        clip.rect(left, bottom, w, h)
    can.clipPath(clip, stroke=0, fill=0)
    can.drawImage(ImageReader(io.BytesIO(encoded)), x, y, width=dw, height=dh, mask="auto")
    can.restoreState()
    width = PHOTO_BORDERS.get(layer.get("border"), 0.0)
    if width:
        inset = width / 2.0  # keep the line inside the photo's box
        r, g, b = hex_to_rgb01(layer.get("border_color") or "#FFFFFF")
        can.saveState()
        can.setStrokeColorRGB(r, g, b)
        can.setLineWidth(width)
        edge = can.beginPath()
        bw, bh = max(1.0, w - width), max(1.0, h - width)
        if shape == "circle":
            edge.ellipse(left + inset, bottom + inset, bw, bh)
        elif shape == "rounded":
            edge.roundRect(left + inset, bottom + inset, bw, bh, max(0.0, min(w, h) * 0.12 - inset))
        else:
            edge.rect(left + inset, bottom + inset, bw, bh)
        can.drawPath(edge, stroke=1, fill=0)
        can.restoreState()


_INVALID_FILENAME = re.compile(r'[\\/:*?"<>|\x00-\x1f]+')
_RESERVED_NAMES = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}


def safe_file_stem(text, fallback):
    stem = re.sub(r"\s+", " ", _INVALID_FILENAME.sub(" ", text or "")).strip().rstrip(". ")[:150]
    if stem.upper() in _RESERVED_NAMES:
        stem = "_" + stem
    return stem or fallback


def unique_pdf_path(folder, stem, used):
    candidate, n = stem, 2
    while candidate.lower() in used:
        candidate = f"{stem} ({n})"
        n += 1
    used.add(candidate.lower())
    return os.path.join(folder, candidate + ".pdf")


def load_signature_png(path):
    """PNG bytes for a signature image or the first page of a signature PDF (transparent background)."""
    if path.lower().endswith(".pdf"):
        doc = fitz.open(path)
        try:
            pix = doc.load_page(0).get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=True)
            return pix.tobytes("png")
        finally:
            doc.close()
    with open(path, "rb") as fh:
        return fh.read()


def load_signature_pixmap(path):
    pm = QPixmap()
    if path.lower().endswith(".pdf"):
        pm.loadFromData(load_signature_png(path))
    else:
        pm.load(path)
    return pm


class CertificateGeneratorThread(QThread):
    progress_updated = Signal(int)
    status_updated = Signal(str)
    completed = Signal(str, int, object)   # folder, how many, rows that had no picture
    error_occurred = Signal(str)

    def __init__(self, names_file_path, template_pdf_path, output_folder_path, layers,
                 file_name_column=None, signatures=None, sheet_name=None):
        super().__init__()
        self.sheet_name = sheet_name
        self.names_file_path = names_file_path
        self.template_pdf_path = template_pdf_path
        self.output_folder_path = output_folder_path
        self.layers = [dict(layer) for layer in (layers or [])]  # each with "font" set to a real path
        self.file_name_column = file_name_column
        self.signatures = [dict(sig) for sig in (signatures or [])]

    def run(self):
        try:
            if not self.names_file_path or not os.path.exists(self.names_file_path):
                raise FileNotFoundError("The spreadsheet wasn't found")
            if not self.template_pdf_path or not os.path.exists(self.template_pdf_path):
                raise FileNotFoundError("The template PDF wasn't found")
            if not self.output_folder_path or not os.path.isdir(self.output_folder_path):
                raise FileNotFoundError("The output folder wasn't found")
            if not self.layers:
                raise ValueError("Add at least one column to the certificate")

            headers, rows, pictures = read_sheet(self.names_file_path, self.sheet_name)
            for layer in self.layers:
                if layer["column"] not in headers:
                    raise KeyError(f"Column '{layer['column']}' isn't in the spreadsheet any more")
            text_layers = [layer for layer in self.layers if not is_photo(layer)]
            fallback_key = text_layers[0]["column"] if text_layers else None
            key = self.file_name_column if self.file_name_column in headers else fallback_key
            records = build_records(headers, rows, key)
            if not records:
                raise ValueError(f"No rows found in column '{key}'")

            fonts = {}
            for layer in text_layers:
                path = layer.get("font")
                if not path or not os.path.exists(path):
                    raise FileNotFoundError(f"There's no font file for '{layer['column']}'")
                if path not in fonts:
                    try:
                        fonts[path] = register_pdf_font(path)
                    except Exception as exc:
                        raise ValueError(f"Couldn't use the font {os.path.basename(path)}: {exc}")

            with open(self.template_pdf_path, "rb") as fh:
                template_bytes = fh.read()

            stamps = []
            for sig in self.signatures:
                path = sig.get("path")
                if not path or not os.path.exists(path) or sig.get("w_pts") is None:
                    continue
                try:
                    data = load_signature_png(path)
                except Exception:
                    continue
                stamps.append((data, float(sig["x_pts"]), float(sig["y_pts"]),
                               max(1.0, float(sig["w_pts"])), max(1.0, float(sig["h_pts"]))))

            key_layer = next((layer for layer in text_layers if layer["column"] == key), None)
            used, total = set(), len(records)
            no_picture = []
            picture_cache = {}
            for n, record in enumerate(records, 1):
                page = PdfReader(io.BytesIO(template_bytes)).pages[0]
                page_width = float(page.mediabox.width)
                page_height = float(page.mediabox.height)

                packet = io.BytesIO()
                can = canvas.Canvas(packet, pagesize=(page_width, page_height))
                for data, x, y_top, w, h in stamps:
                    # Stored as the top-left corner; PDF images are placed by their bottom-left corner
                    x = min(max(0.0, x), max(0.0, page_width - w))
                    y = min(max(0.0, y_top - h), max(0.0, page_height - h))
                    can.drawImage(ImageReader(io.BytesIO(data)), x, y, width=w, height=h, mask="auto")
                label = layer_value(key_layer, record) if key_layer else record.get(key, "")
                for layer in self.layers:
                    if is_photo(layer):
                        picture = pictures.get((record[ROW_INDEX], headers.index(layer["column"])))
                        if not picture:
                            no_picture.append(label or f"Row {record[ROW_INDEX] + 2}")
                            continue
                        if picture not in picture_cache:
                            picture_cache[picture] = read_picture(self.names_file_path, picture)
                        try:
                            draw_photo_layer(can, layer, picture_cache[picture], page_width, page_height)
                        except Exception:
                            no_picture.append(label or f"Row {record[ROW_INDEX] + 2}")
                        continue
                    text = layer_value(layer, record)
                    if text:
                        draw_text_layer(can, layer, text, fonts[layer["font"]], page_width, layer.get("qt_family"))
                can.save()
                packet.seek(0)

                page.merge_page(PdfReader(packet).pages[0])
                writer = PdfWriter()
                writer.add_page(page)
                out_path = unique_pdf_path(self.output_folder_path, safe_file_stem(label, f"Certificate {n}"), used)
                with open(out_path, "wb") as fh:
                    writer.write(fh)

                self.progress_updated.emit(int(n * 100 / total))
                self.status_updated.emit(f"Generated {n} of {total}: {label}")

            self.completed.emit(self.output_folder_path, total, no_picture)
        except Exception as exc:
            self.error_occurred.emit(str(exc))


# ============================================================================
# Small widgets
# ============================================================================

class ElidedLabel(QLabel):
    """A one-line label that ends in "…" instead of stretching its parent."""

    def __init__(self, text="", parent=None):
        super().__init__(parent)
        self._full = text or ""
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.setMinimumWidth(8)
        self.setAlignment(Qt.AlignLeft | Qt.AlignAbsolute | Qt.AlignVCenter)  # Arabic too
        self._refit()

    def setText(self, text):
        self._full = text or ""
        self._refit()

    def fullText(self):
        return self._full

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._refit()

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in (QEvent.FontChange, QEvent.StyleChange):
            self._refit()

    def _refit(self):
        shown = self.fontMetrics().elidedText(self._full, Qt.ElideRight, max(self.width(), 8))
        QLabel.setText(self, shown)
        self.setToolTip(self._full if shown != self._full else "")


class ClickableFrame(QFrame):
    clicked = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAttribute(Qt.WA_Hover, True)
        self.setCursor(Qt.PointingHandCursor)
        self._pressed = False

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._pressed = True
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        was_pressed, self._pressed = self._pressed, False
        if event.button() == Qt.LeftButton and was_pressed and self.rect().contains(event.position().toPoint()):
            event.accept()
            self.clicked.emit()
            return
        super().mouseReleaseEvent(event)


class Section(QFrame):
    """A titled block of the side panel, divided from the next one by a hairline."""

    def __init__(self, title, parent=None):
        super().__init__(parent)
        self.setObjectName("section")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(12, 12, 12, 12)
        outer.setSpacing(6)
        self.head = QHBoxLayout()
        self.head.setContentsMargins(4, 0, 0, 0)
        self.head.setSpacing(6)
        title_lbl = QLabel(title.upper())
        title_lbl.setObjectName("sectionTitle")
        self.head.addWidget(title_lbl)
        self.count = QLabel("")
        self.count.setObjectName("sectionCount")
        self.head.addWidget(self.count)
        self.head.addStretch(1)
        outer.addLayout(self.head)
        self.body = QVBoxLayout()
        self.body.setSpacing(2)
        outer.addLayout(self.body)

    def add_action(self, text, slot, tip=""):
        btn = QPushButton(text)
        btn.setObjectName("link")
        btn.setIcon(make_icon("plus", C["text2"], 13, stroke=2.2))
        btn.setCursor(Qt.PointingHandCursor)
        btn.setToolTip(tip)
        btn.clicked.connect(lambda: slot())
        self.head.addWidget(btn)
        return btn


class FileRow(ClickableFrame):
    """A file slot: icon, file name, details and a Choose/Change button."""

    def __init__(self, icon_name, placeholder, empty_meta, parent=None):
        super().__init__(parent)
        self.setObjectName("fileRow")
        self._placeholder = placeholder
        self._empty_meta = empty_meta
        self._meta = empty_meta
        lay = QHBoxLayout(self)
        lay.setContentsMargins(8, 6, 6, 6)
        lay.setSpacing(10)
        self.icon = QLabel()
        self.icon.setFixedSize(20, 20)
        self.icon.setAlignment(Qt.AlignCenter)
        self.icon.setPixmap(icon_pixmap(icon_name, C["text2"], 16))
        lay.addWidget(self.icon)
        col = QVBoxLayout()
        col.setSpacing(0)
        self.title = ElidedLabel()
        self.title.setObjectName("fileTitle")
        self.meta = ElidedLabel()
        self.meta.setObjectName("fileMeta")
        col.addWidget(self.title)
        col.addWidget(self.meta)
        lay.addLayout(col, 1)
        self.button = QPushButton("Choose")
        self.button.setObjectName("link")
        self.button.setCursor(Qt.PointingHandCursor)
        self.button.clicked.connect(lambda: self.clicked.emit())
        lay.addWidget(self.button)
        self.set_empty()

    def set_file(self, title, meta=""):
        set_prop(self.title, "empty", False)
        self.title.setText(title)
        self._meta = meta
        self.button.setText("Change")
        self.set_error(False)

    def set_empty(self):
        set_prop(self.title, "empty", True)
        self.title.setText(self._placeholder)
        self._meta = self._empty_meta
        self.button.setText("Choose")
        self.set_error(False)

    def set_error(self, on, message="Required"):
        set_prop(self, "error", bool(on))
        set_prop(self.meta, "error", bool(on))
        self.meta.setText(message if on else self._meta)


class LayerRow(ClickableFrame):
    """One text field in the side panel. The sample line is drawn in the field's own style."""
    hovered = Signal(bool)

    def __init__(self, layer, parent=None):
        super().__init__(parent)
        self.layer = layer
        self.setObjectName("layerRow")
        lay = QHBoxLayout(self)
        lay.setContentsMargins(8, 6, 6, 6)
        lay.setSpacing(10)
        self.badge = QLabel()
        self.badge.setObjectName("letterBadge")
        self.badge.setFixedSize(18, 18)
        self.badge.setAlignment(Qt.AlignCenter)
        lay.addWidget(self.badge, 0, Qt.AlignTop)
        col = QVBoxLayout()
        col.setSpacing(1)
        self.title = ElidedLabel()
        self.title.setObjectName("layerTitle")
        self.sample = ElidedLabel()
        col.addWidget(self.title)
        col.addWidget(self.sample)
        lay.addLayout(col, 1)
        self.thumb = QLabel()
        self.thumb.setFixedSize(28, 28)
        self.thumb.setAlignment(Qt.AlignCenter)
        self.thumb.setVisible(False)
        lay.addWidget(self.thumb, 0, Qt.AlignVCenter)
        self.dot = QLabel()
        self.dot.setFixedSize(10, 10)
        lay.addWidget(self.dot, 0, Qt.AlignVCenter)
        self.size_lbl = QLabel()
        self.size_lbl.setObjectName("sizeText")
        self.size_lbl.setMinimumWidth(34)
        self.size_lbl.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        lay.addWidget(self.size_lbl)
        chev = QLabel()
        chev.setPixmap(icon_pixmap("chevronRight", C["text3"], 12))
        lay.addWidget(chev)
        self.setToolTip("Click to style it · drag it on the preview to move it")

    def refresh(self, column_letter_text, sample, family, detected=False):
        layer = self.layer
        self.badge.setText(column_letter_text or "·")
        set_prop(self.badge, "detected", bool(detected))
        self.badge.setToolTip("Detected as the name column" if detected else "")
        self.title.setText(layer["column"])
        colour = layer.get("color") or "#000000"
        # Dark ink would vanish on the dark panel: the dot always shows the real colour
        shown = colour if sample and colour_luminance(colour) > 0.3 else C["text"] if sample else C["text3"]
        family_css = f'font-family: "{family}"; ' if family else ""
        self.sample.setStyleSheet(
            f"{family_css}font-size: 13px; color: {shown}; "
            f"font-weight: {'bold' if layer.get('bold') else 'normal'}; "
            f"font-style: {'italic' if layer.get('italic') else 'normal'}; "
            f"text-decoration: {'underline' if layer.get('underline') else 'none'};")
        self.sample.setText(sample or "Empty in this row")
        self.dot.setStyleSheet(f"background: {colour}; border-radius: 5px; border: 1px solid rgba(255,255,255,70);")
        self.size_lbl.setText(f"{int(layer.get('size') or 0)} pt")
        self.thumb.setVisible(False)
        self.dot.setVisible(True)

    def refresh_photo(self, column_letter_text, pixmap):
        """A photo field: the row's picture as a small thumbnail instead of styled text."""
        layer = self.layer
        self.badge.setText(column_letter_text or "·")
        set_prop(self.badge, "detected", False)
        self.badge.setToolTip("")
        self.title.setText(layer["column"])
        self.sample.setStyleSheet(f"font-size: 13px; color: {C['text'] if pixmap else C['text3']};")
        self.sample.setText("Photo" if pixmap else "No picture in this row")
        self.size_lbl.setText({"square": "Square", "rounded": "Rounded", "circle": "Circle"}.get(layer.get("shape"), ""))
        self.dot.setVisible(False)
        self.thumb.setVisible(True)
        dpr = ui_dpr()
        side = int(28 * dpr)
        canvas_pm = QPixmap(side, side)
        canvas_pm.fill(Qt.transparent)
        painter = QPainter(canvas_pm)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setRenderHint(QPainter.SmoothPixmapTransform)
        clip = QPainterPath()
        if layer.get("shape") == "circle":
            clip.addEllipse(QRectF(0, 0, side, side))
        else:
            radius = side * (0.12 if layer.get("shape") == "rounded" else 0.04)
            clip.addRoundedRect(QRectF(0, 0, side, side), radius, radius)
        painter.setClipPath(clip)
        if pixmap is not None and not pixmap.isNull():
            scaled = pixmap.scaled(side, side, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
            painter.drawPixmap((side - scaled.width()) // 2, (side - scaled.height()) // 2, scaled)
        else:
            painter.fillRect(QRectF(0, 0, side, side), QColor(255, 255, 255, 18))
            icon = icon_pixmap("user", C["text3"], 16, 1.8)
            painter.drawPixmap(QPointF((side - 16 * dpr) / 2.0, (side - 16 * dpr) / 2.0), icon)
        painter.end()
        canvas_pm.setDevicePixelRatio(dpr)
        self.thumb.setPixmap(canvas_pm)

    def enterEvent(self, event):
        self.hovered.emit(True)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self.hovered.emit(False)
        super().leaveEvent(event)


class SignatureChip(ClickableFrame):
    remove_clicked = Signal()

    def __init__(self, sig, parent=None):
        super().__init__(parent)
        self.sig = sig
        self.setObjectName("sigChip")
        lay = QHBoxLayout(self)
        lay.setContentsMargins(8, 6, 4, 6)
        lay.setSpacing(10)
        thumb = QLabel()
        thumb.setObjectName("sigThumb")
        thumb.setFixedSize(38, 26)
        thumb.setAlignment(Qt.AlignCenter)
        pm = sig.get("pixmap")
        if pm is not None and not pm.isNull():
            dpr = ui_dpr()
            scaled = pm.scaled(int(34 * dpr), int(22 * dpr), Qt.KeepAspectRatio, Qt.SmoothTransformation)
            scaled.setDevicePixelRatio(dpr)
            thumb.setPixmap(scaled)
        lay.addWidget(thumb)
        col = QVBoxLayout()
        col.setSpacing(0)
        name = ElidedLabel(os.path.basename(sig.get("path", "")))
        name.setObjectName("fileTitle")
        meta = QLabel("Drag to move · corners resize")
        meta.setObjectName("sigMeta")
        col.addWidget(name)
        col.addWidget(meta)
        lay.addLayout(col, 1)
        remove = QToolButton()
        remove.setIcon(make_icon("x", C["text3"], 13))
        remove.setFixedSize(24, 24)
        remove.setToolTip("Remove (select it and press Delete)")
        remove.setCursor(Qt.PointingHandCursor)
        remove.clicked.connect(lambda: self.remove_clicked.emit())
        lay.addWidget(remove)


class PickerButton(QPushButton):
    """A button that looks like a drop-down: text on the left, chevron on the right."""

    def __init__(self, text="", parent=None):
        super().__init__(parent)
        self.setObjectName("picker")
        self.setCursor(Qt.PointingHandCursor)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self._full = ""
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 7, 0)
        lay.addStretch(1)
        chev = QLabel()
        chev.setPixmap(icon_pixmap("chevronDown", C["text3"], 13))
        chev.setAttribute(Qt.WA_TransparentForMouseEvents)
        lay.addWidget(chev)
        self.setText(text)

    def setText(self, text):
        self._full = text or ""
        self.setToolTip(self._full)
        self._refit()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._refit()

    def _refit(self):
        width = max(24, self.width() - 40)
        QPushButton.setText(self, self.fontMetrics().elidedText(self._full, Qt.ElideRight, width))


class ColorSwatch(QAbstractButton):
    """A round colour dot. The custom one shows a colour wheel ring around the chosen colour."""

    def __init__(self, color=None, custom=False, parent=None):
        super().__init__(parent)
        self.color = QColor(color) if color else QColor()
        self.custom = custom
        self.setCheckable(True)
        self.setFixedSize(24, 24)
        self.setCursor(Qt.PointingHandCursor)
        self.setAttribute(Qt.WA_Hover, True)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        outer = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        dot = QRectF(self.rect()).adjusted(5, 5, -5, -5)
        if self.isChecked():
            p.setPen(QPen(QColor(C["accent_line"]), 2))
            p.setBrush(Qt.NoBrush)
            p.drawEllipse(outer)
        elif self.underMouse():
            p.setPen(QPen(QColor(255, 255, 255, 70), 1.5))
            p.setBrush(Qt.NoBrush)
            p.drawEllipse(outer)
        if self.custom:
            wheel = QConicalGradient(dot.center(), 90)
            for stop, colour in ((0.0, "#FF5E5E"), (0.17, "#FFC94D"), (0.33, "#7BE36B"), (0.5, "#4DD8FF"),
                                 (0.67, "#5E7BFF"), (0.83, "#D45EFF"), (1.0, "#FF5E5E")):
                wheel.setColorAt(stop, QColor(colour))
            p.setPen(Qt.NoPen)
            p.setBrush(QBrush(wheel))
            p.drawEllipse(dot)
            p.setBrush(self.color if self.color.isValid() else QColor(C["panel"]))
            p.drawEllipse(dot.adjusted(4, 4, -4, -4))
        else:
            p.setPen(QPen(QColor(255, 255, 255, 55), 1))
            p.setBrush(self.color)
            p.drawEllipse(dot)


class FloatPill(QFrame):
    """A small floating toolbar laid over the preview."""
    SH = 8

    def __init__(self, parent=None):
        super().__init__(parent)
        self.lay = QHBoxLayout(self)
        self.lay.setContentsMargins(self.SH + 4, self.SH + 2, self.SH + 4, self.SH + 4)
        self.lay.setSpacing(2)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        body = QRectF(self.rect()).adjusted(self.SH, self.SH - 1, -self.SH, -self.SH - 1)
        paint_soft_shadow(p, body, 6, layers=6, alpha=22, dy=2)
        p.setPen(QPen(QColor(255, 255, 255, 26), 1))
        p.setBrush(QColor(C["panel"]))
        p.drawRoundedRect(body, 6, 6)


class MenuRow(QFrame):
    """A rich menu row: a small badge, a title, a muted line under it and a tag on the right."""

    def __init__(self, badge, title, subtitle, tag, tag_kind, on_pick, selected=False, parent=None):
        super().__init__(parent)
        self.setObjectName("menuItem")
        self.setProperty("selected", bool(selected))
        self.setAttribute(Qt.WA_Hover, True)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedWidth(280)
        self._on_pick = on_pick
        lay = QHBoxLayout(self)
        lay.setContentsMargins(8, 5, 10, 5)
        lay.setSpacing(10)
        badge_lbl = QLabel(badge)
        badge_lbl.setObjectName("letterBadge")
        badge_lbl.setFixedSize(18, 18)
        badge_lbl.setAlignment(Qt.AlignCenter)
        lay.addWidget(badge_lbl)
        col = QVBoxLayout()
        col.setSpacing(0)
        title_lbl = ElidedLabel(title)
        title_lbl.setObjectName("menuTitle")
        sub_lbl = ElidedLabel(subtitle)
        sub_lbl.setObjectName("menuSample")
        col.addWidget(title_lbl)
        col.addWidget(sub_lbl)
        lay.addLayout(col, 1)
        tag_lbl = QLabel(tag)
        tag_lbl.setObjectName("kindTag")
        tag_lbl.setProperty("kind", tag_kind)
        lay.addWidget(tag_lbl)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._on_pick()


# ============================================================================
# The style popover: opens beside a text field in the side panel
# ============================================================================

class StylePopover(QWidget):
    SH = 16     # room around the card for its shadow
    NUB = 7     # the small arrow pointing at the field it styles
    BODY_W = 318

    def __init__(self, app, parent):
        super().__init__(parent)
        self.app = app
        self.layer = None
        self._loading = False
        self._nub_y = 40
        self.setFixedWidth(self.BODY_W + 2 * self.SH)
        self.hide()

        outer = QVBoxLayout(self)
        outer.setContentsMargins(self.SH + 14, self.SH - 4 + 12, self.SH + 14, self.SH + 4 + 10)
        outer.setSpacing(10)

        head = QHBoxLayout()
        head.setSpacing(8)
        self.badge = QLabel()
        self.badge.setObjectName("letterBadge")
        self.badge.setFixedSize(20, 20)
        self.badge.setAlignment(Qt.AlignCenter)
        head.addWidget(self.badge, 0, Qt.AlignTop)
        titles = QVBoxLayout()
        titles.setSpacing(0)
        self.title = ElidedLabel()
        self.title.setObjectName("popTitle")
        self.subtitle = ElidedLabel()
        self.subtitle.setObjectName("popSub")
        titles.addWidget(self.title)
        titles.addWidget(self.subtitle)
        head.addLayout(titles, 1)
        self.kind = QLabel()
        self.kind.setObjectName("kindTag")
        head.addWidget(self.kind, 0, Qt.AlignTop)
        close = QToolButton()
        close.setIcon(make_icon("x", C["text3"], 14))
        close.setFixedSize(22, 22)
        close.setToolTip("Close (Esc)")
        close.clicked.connect(self.app.close_popover)
        head.addWidget(close, 0, Qt.AlignTop)
        outer.addLayout(head)
        outer.addWidget(self._line())

        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(10)
        grid.setColumnMinimumWidth(0, 50)

        # Size
        self.size_slider = QSlider(Qt.Horizontal)
        self.size_slider.setRange(6, 160)
        self.size_slider.valueChanged.connect(self._on_slider)
        self.size_spin = QSpinBox()
        self.size_spin.setObjectName("field")
        self.size_spin.setRange(4, 400)
        self.size_spin.setSuffix(" pt")
        self.size_spin.setButtonSymbols(QAbstractSpinBox.NoButtons)
        self.size_spin.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.size_spin.setFixedWidth(58)
        self.size_spin.valueChanged.connect(self._on_spin)
        size_row = QHBoxLayout()
        size_row.setSpacing(10)
        size_row.addWidget(self.size_slider, 1)
        size_row.addWidget(self.size_spin)
        self._rows = []
        self._grid_row(grid, 0, "Size", size_row, "text")

        # Style toggles, then alignment inside the text box
        style_row = QHBoxLayout()
        style_row.setSpacing(2)
        self.bold_btn = self._toggle("bold", "Bold")
        self.italic_btn = self._toggle("italic", "Italic")
        self.underline_btn = self._toggle("underline", "Underline")
        self.case_btn = self._toggle("case", "Capitalize Each Word")
        for key, btn in (("bold", self.bold_btn), ("italic", self.italic_btn),
                         ("underline", self.underline_btn), ("title_case", self.case_btn)):
            btn.toggled.connect(lambda on, k=key: self._set(k, bool(on)))
            style_row.addWidget(btn)
        style_row.addStretch(1)
        segment = QFrame()
        segment.setObjectName("segment")
        seg_lay = QHBoxLayout(segment)
        seg_lay.setContentsMargins(2, 2, 2, 2)
        seg_lay.setSpacing(1)
        self.align_group = QButtonGroup(self)
        self.align_group.setExclusive(True)
        self.align_btns = {}
        for align, icon, tip in (("left", "alignLeft", "Align left in the box"),
                                 ("center", "alignCenter", "Center in the box"),
                                 ("right", "alignRight", "Align right in the box")):
            b = QToolButton()
            b.setCheckable(True)
            b.setIcon(make_icon(icon, C["text2"], 14, on_color="#FFFFFF", stroke=2))
            b.setFixedSize(26, 22)
            b.setToolTip(tip)
            b.clicked.connect(lambda _=False, a=align: self._on_align(a))
            self.align_group.addButton(b)
            seg_lay.addWidget(b)
            self.align_btns[align] = b
        style_row.addWidget(segment)
        self._grid_row(grid, 1, "Style", style_row, "text")

        # Colour
        colour_row = QHBoxLayout()
        colour_row.setSpacing(1)
        self.swatches = []
        for name, hex_color in SWATCHES:
            sw = ColorSwatch(hex_color)
            sw.setToolTip(f"{name} · {hex_color}")
            sw.clicked.connect(lambda _=False, h=hex_color: self._set_color(h))
            colour_row.addWidget(sw)
            self.swatches.append(sw)
        self.custom_swatch = ColorSwatch(custom=True)
        self.custom_swatch.setToolTip("Custom colour…")
        self.custom_swatch.clicked.connect(self._pick_custom_color)
        colour_row.addWidget(self.custom_swatch)
        colour_row.addStretch(1)
        self._grid_row(grid, 2, "Colour", colour_row, "text")

        # Font
        self.font_btn = PickerButton()
        self.font_btn.clicked.connect(lambda: self.app.show_font_menu(self.layer, self.font_btn))
        self._grid_row(grid, 3, "Font", self.font_btn, "text")

        # Photo fields: the shape of the picture, how it sits in its box, and the box size
        self.shape_btns = self._segment(
            (("square", "shapeSquare", "", "Square corners"), ("rounded", "shapeRounded", "", "Rounded corners"),
             ("circle", "shapeCircle", "", "Circle")), self._set_shape)
        self._grid_row(grid, 4, "Shape", self.shape_btns["_frame"], "photo")
        self.fit_btns = self._segment(
            (("cover", None, "Fill", "Fill the box (trims the edges)"), ("contain", None, "Fit", "Show the whole picture")),
            self._set_fit)
        self._grid_row(grid, 5, "Picture", self.fit_btns["_frame"], "photo")
        photo_size = QHBoxLayout()
        photo_size.setSpacing(4)
        self.pw_edit = self._number_field("", "Width of the photo (pt)")
        self.ph_edit = self._number_field("", "Height of the photo (pt)")
        for text, field in (("W", self.pw_edit), ("H", self.ph_edit)):
            field.editingFinished.connect(self._on_box_typed)
            lbl = QLabel(text)
            lbl.setObjectName("popLabel")
            photo_size.addWidget(lbl)
            photo_size.addWidget(field)
            photo_size.addSpacing(3)
        photo_size.addStretch(1)
        self._grid_row(grid, 6, "Size", photo_size, "photo")
        border_row = QHBoxLayout()
        border_row.setSpacing(8)
        self.border_btns = self._segment(
            (("none", None, "None", "No border"), ("thin", None, "Thin", "Thin border"), ("thick", None, "Thick", "Thick border")),
            self._set_border)
        border_row.addWidget(self.border_btns["_frame"])
        self.border_swatch = ColorSwatch(custom=True)
        self.border_swatch.setToolTip("Border colour…")
        self.border_swatch.clicked.connect(self._pick_border_color)
        border_row.addWidget(self.border_swatch)
        border_row.addStretch(1)
        self._grid_row(grid, 7, "Border", border_row, "photo")

        # The text box: centre X, baseline Y and width, for exact numbers (dragging works too)
        box_row = QHBoxLayout()
        box_row.setSpacing(4)
        self.x_edit = self._number_field("Mid", "Centre of the box from the left edge (pt). Empty = page centre")
        self.y_edit = self._number_field("", "Baseline from the bottom edge (pt)")
        self.w_edit = self._number_field("", "Width of the text box (pt)")
        for text, field in (("X", self.x_edit), ("Y", self.y_edit), ("W", self.w_edit)):
            field.editingFinished.connect(self._on_box_typed)
            lbl = QLabel(text)
            lbl.setObjectName("popLabel")
            box_row.addWidget(lbl)
            box_row.addWidget(field)
            box_row.addSpacing(3)
            if text == "W":
                self.w_label = lbl
        center = QToolButton()
        center.setIcon(make_icon("center", C["text2"], 14))
        center.setFixedSize(24, 24)
        center.setToolTip("Center the box on the page")
        center.clicked.connect(lambda: self.app.center_layer(self.layer))
        box_row.addWidget(center)
        box_row.addStretch(1)
        self._grid_row(grid, 8, "Box", box_row, "both")
        outer.addLayout(grid)

        outer.addWidget(self._line())
        foot = QHBoxLayout()
        remove = QPushButton("Remove from certificate")
        remove.setToolTip("Delete")
        remove.setObjectName("danger")
        remove.setIcon(make_icon("trash", C["red_text"], 13))
        remove.setCursor(Qt.PointingHandCursor)
        remove.clicked.connect(lambda: self.app.remove_layer(self.layer))
        foot.addWidget(remove)
        foot.addStretch(1)
        outer.addLayout(foot)

    # -- building blocks
    def _grid_row(self, grid, row, label, content, group):
        """A labelled row that can be hidden as a whole: text fields and photo fields show different rows."""
        lbl = self._label(label)
        holder = QWidget()
        if isinstance(content, QWidget):
            lay = QHBoxLayout(holder)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.addWidget(content)
            if isinstance(content, QFrame) and content.objectName() == "segment":
                lay.addStretch(1)
        else:
            content.setContentsMargins(0, 0, 0, 0)
            holder.setLayout(content)
        grid.addWidget(lbl, row, 0)
        grid.addWidget(holder, row, 1)
        self._rows.append((group, lbl, holder))

    def _segment(self, options, on_pick):
        """Segmented buttons: (value, icon or None, text, tooltip) each. Returns {value: button, "_frame": frame}."""
        frame = QFrame()
        frame.setObjectName("segment")
        lay = QHBoxLayout(frame)
        lay.setContentsMargins(2, 2, 2, 2)
        lay.setSpacing(1)
        group = QButtonGroup(self)
        group.setExclusive(True)
        buttons = {"_frame": frame}
        for value, icon, text, tip in options:
            b = QToolButton()
            b.setCheckable(True)
            if icon:
                b.setIcon(make_icon(icon, C["text2"], 14, on_color="#FFFFFF", stroke=2))
                b.setFixedSize(30, 22)
            else:
                b.setText(text)
                b.setFixedHeight(22)
                b.setMinimumWidth(44)
            b.setToolTip(tip)
            b.clicked.connect(lambda _=False, v=value: on_pick(v))
            group.addButton(b)
            lay.addWidget(b)
            buttons[value] = b
        return buttons

    def _label(self, text):
        lbl = QLabel(text)
        lbl.setObjectName("popLabel")
        return lbl

    def _line(self):
        line = QFrame()
        line.setObjectName("popLine")
        return line

    def _toggle(self, icon, tip):
        b = QToolButton()
        b.setCheckable(True)
        b.setIcon(make_icon(icon, C["text2"], 15, on_color="#FFFFFF", stroke=2.1))
        b.setFixedSize(26, 26)
        b.setToolTip(tip)
        return b

    def _number_field(self, placeholder, tip):
        field = QLineEdit()
        field.setObjectName("field")
        field.setFixedWidth(48)
        field.setPlaceholderText(placeholder)
        field.setToolTip(tip)
        field.setValidator(QDoubleValidator(0.0, 10000.0, 1))
        return field

    # -- showing a layer
    def load(self, layer):
        self.layer = layer
        photo = is_photo(layer)
        if photo:
            ensure_photo_box(layer, self.app.canvas.page_w, self.app.canvas.page_h)
        else:
            ensure_layer_box(layer, self.app.canvas.page_w)
        for group, lbl, holder in self._rows:
            visible = group == "both" or (group == "photo") == photo
            lbl.setVisible(visible)
            holder.setVisible(visible)
        self.w_label.setVisible(not photo)
        self.w_edit.setVisible(not photo)
        self._loading = True
        try:
            info = self.app.column_info(layer["column"]) or {}
            self.badge.setText(info.get("letter", "·"))
            self.title.setText(layer["column"])
            self.subtitle.setText(self.app.layer_summary(layer, self.app.current_record()))
            kind = info.get("kind", "text")
            self.kind.setText(KIND_LABELS.get(kind, "Text").upper())
            set_prop(self.kind, "kind", kind)
            size = int(layer.get("size") or 30)
            self.size_spin.setValue(size)
            self.size_slider.setValue(max(6, min(160, size)))
            self.bold_btn.setChecked(bool(layer.get("bold")))
            self.italic_btn.setChecked(bool(layer.get("italic")))
            self.underline_btn.setChecked(bool(layer.get("underline")))
            self.case_btn.setChecked(bool(layer.get("title_case")))
            self.align_btns.get(layer.get("align", "center"), self.align_btns["center"]).setChecked(True)
            self.shape_btns.get(layer.get("shape"), self.shape_btns["rounded"]).setChecked(True)
            self.fit_btns.get(layer.get("fit"), self.fit_btns["cover"]).setChecked(True)
            self.border_btns.get(layer.get("border"), self.border_btns["none"]).setChecked(True)
            self.border_swatch.color = QColor(layer.get("border_color") or "#FFFFFF")
            self.border_swatch.setChecked(False)
            self.border_swatch.update()
            self._sync_colour()
            self.sync_font()
            self.sync_position()
        finally:
            self._loading = False
        self.adjustSize()

    def _sync_colour(self):
        current = QColor(self.layer.get("color") or "#000000").name().upper()
        matched = False
        for sw in self.swatches:
            on = sw.color.name().upper() == current
            sw.setChecked(on)
            matched = matched or on
        self.custom_swatch.color = QColor() if matched else QColor(current)
        self.custom_swatch.setChecked(not matched)
        self.custom_swatch.update()

    def sync_font(self):
        if self.layer is not None:
            self.font_btn.setText(self.app.font_label_for(self.layer))

    def sync_position(self):
        if self.layer is None:
            return
        x, w, h = self.layer.get("x"), self.layer.get("w"), self.layer.get("h")
        fields = [(self.x_edit, "" if x is None else f"{float(x):g}"),
                  (self.y_edit, f"{float(self.layer.get('y') or 0):g}"),
                  (self.w_edit, "" if not w else f"{float(w):g}"),
                  (self.pw_edit, "" if not w else f"{float(w):g}"),
                  (self.ph_edit, "" if not h else f"{float(h):g}")]
        for field, text in fields:
            if not field.hasFocus():
                field.setText(text)

    # -- edits
    def _set(self, key, value):
        if self._loading or self.layer is None:
            return
        if self.layer.get(key) != value:
            self.app.checkpoint(("size", id(self.layer)) if key == "size" else None)
        self.layer[key] = value
        self.app.on_layer_style_changed(self.layer)

    def _on_slider(self, value):
        if self._loading:
            return
        self._loading = True
        self.size_spin.setValue(value)
        self._loading = False
        self._set("size", int(value))

    def _on_spin(self, value):
        if self._loading:
            return
        self._loading = True
        self.size_slider.setValue(max(6, min(160, value)))
        self._loading = False
        self._set("size", int(value))

    def _on_align(self, align):
        if self._loading or self.layer is None:
            return
        self.layer["align"] = align
        self.app.on_layer_style_changed(self.layer)

    def _set_color(self, hex_color):
        if self.layer is None:
            return
        if (self.layer.get("color") or "").upper() != QColor(hex_color).name().upper():
            self.app.checkpoint()
        self.layer["color"] = QColor(hex_color).name().upper()
        self._sync_colour()
        self.app.on_layer_style_changed(self.layer)

    def _pick_custom_color(self):
        layer = self.layer
        if layer is None:
            return
        original = layer.get("color") or "#000000"
        before = self.app._snapshot()
        dlg = QColorDialog(QColor(original), self.app)
        dlg.setWindowTitle("Text colour")
        dlg.setOption(QColorDialog.DontUseNativeDialog, True)

        def live(colour):
            if colour.isValid() and self.layer is layer:
                layer["color"] = colour.name().upper()
                self.app.on_layer_style_changed(layer)

        dlg.currentColorChanged.connect(live)
        if dlg.exec() == QDialog.Accepted and dlg.selectedColor().isValid():
            layer["color"] = dlg.selectedColor().name().upper()
        else:
            layer["color"] = original
        if layer["color"].upper() != original.upper():
            self.app.checkpoint(snapshot=before)
        self.app.on_layer_style_changed(layer)
        if self.layer is layer:
            self._sync_colour()

    def _on_box_typed(self):
        if self.layer is None:
            return

        def number(field):
            text = field.text().strip().replace(",", ".")
            try:
                return float(text) if text else None
            except ValueError:
                return "bad"

        photo = is_photo(self.layer)
        x, y = number(self.x_edit), number(self.y_edit)
        w = number(self.pw_edit if photo else self.w_edit)
        h = number(self.ph_edit) if photo else "bad"
        new = {"x": self.layer.get("x") if x == "bad" else x,
               "y": self.layer.get("y") if y in ("bad", None) else y,
               "w": self.layer.get("w") if w in ("bad", None) else max(10.0, w),
               "h": self.layer.get("h") if h in ("bad", None) else max(10.0, h)}
        changed = {k: v for k, v in new.items() if v != self.layer.get(k)}
        if changed:
            self.app.checkpoint()
            self.layer.update(changed)
        self.app.on_layer_style_changed(self.layer)

    def _set_shape(self, shape):
        layer = self.layer
        if self._loading or layer is None or layer.get("shape") == shape:
            return
        self.app.checkpoint()
        was_circle = layer.get("shape") == "circle"
        layer["shape"] = shape
        w, h = layer.get("w"), layer.get("h")
        if shape == "circle" and w and h:
            layer["rect_aspect"] = h / w  # remembered, so leaving the circle restores the box's shape
            layer["h"] = w                # a circle needs a square box
        elif was_circle and w:
            aspect = layer.pop("rect_aspect", None) or self.app.photo_aspect(layer) or 1.25
            layer["h"] = round(w * aspect, 1)
        self.app.on_layer_style_changed(layer)
        self.sync_position()

    def _set_border(self, border):
        layer = self.layer
        if self._loading or layer is None or layer.get("border", "none") == border:
            return
        self.app.checkpoint()
        layer["border"] = border
        self.app.on_layer_style_changed(layer)

    def _pick_border_color(self):
        layer = self.layer
        self.border_swatch.setChecked(False)
        if layer is None:
            return
        original = layer.get("border_color") or "#FFFFFF"
        before = self.app._snapshot()
        dlg = QColorDialog(QColor(original), self.app)
        dlg.setWindowTitle("Border colour")
        dlg.setOption(QColorDialog.DontUseNativeDialog, True)

        def live(colour):
            if colour.isValid() and self.layer is layer:
                layer["border_color"] = colour.name().upper()
                if layer.get("border", "none") == "none":
                    layer["border"] = "thin"  # picking a colour means you want to see it
                self.app.on_layer_style_changed(layer)

        dlg.currentColorChanged.connect(live)
        before_border = layer.get("border", "none")
        if dlg.exec() == QDialog.Accepted and dlg.selectedColor().isValid():
            layer["border_color"] = dlg.selectedColor().name().upper()
            if layer.get("border", "none") == "none":
                layer["border"] = "thin"
        else:
            layer["border_color"], layer["border"] = original, before_border
        if layer["border_color"].upper() != original.upper() or layer["border"] != before_border:
            self.app.checkpoint(snapshot=before)
        self.app.on_layer_style_changed(layer)
        if self.layer is layer:
            self.load(layer)

    def _set_fit(self, fit):
        layer = self.layer
        if self._loading or layer is None or layer.get("fit") == fit:
            return
        self.app.checkpoint()
        layer["fit"] = fit
        self.app.on_layer_style_changed(layer)

    # -- geometry and painting
    def body_rect(self):
        return QRectF(self.SH, self.SH - 4, self.width() - 2 * self.SH, self.height() - 2 * self.SH)

    def place(self, body_left, target_y, area_height):
        """Put the card's left edge at body_left with its arrow pointing at target_y."""
        self.adjustSize()
        body_h = self.height() - 2 * self.SH
        top = target_y - 40
        top = max(8, min(top, area_height - body_h - 8))
        self._nub_y = max(16, min(target_y - top, body_h - 16))
        self.move(int(body_left - self.SH), int(top - (self.SH - 4)))
        self.update()

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        body = self.body_rect()
        paint_soft_shadow(p, body, 8, layers=12, alpha=16, dy=6)
        path = QPainterPath()
        path.addRoundedRect(body, 8, 8)
        ny = body.top() + self._nub_y
        nub = QPainterPath()
        nub.moveTo(body.left() + 1, ny - 7)
        nub.lineTo(body.left() - self.NUB, ny)
        nub.lineTo(body.left() + 1, ny + 7)
        nub.closeSubpath()
        path = path.united(nub)
        p.fillPath(path, QColor(C["panel"]))
        p.setPen(QPen(QColor(255, 255, 255, 30), 1))
        p.drawPath(path)

    def mousePressEvent(self, event):
        # Clicks on the shadow around the card count as clicking outside it
        if not self.body_rect().adjusted(-self.NUB, 0, 0, 0).contains(event.position()):
            self.app.close_popover()
        event.accept()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.app.close_popover()
            return
        super().keyPressEvent(event)


# ============================================================================
# The preview: the template page, with text fields and signatures you can drag
# ============================================================================

class PreviewCanvas(QWidget):
    selectionChanged = Signal()
    objectEdited = Signal()
    styleRequested = Signal(object)

    MARGIN = 56
    SNAP_PX = 7
    HANDLE = 8

    def __init__(self, app):
        super().__init__()
        self.app = app
        self.page_pixmap = None
        self.page_w = 0.0
        self.page_h = 0.0
        self.zoom = 1.0
        self.selected = None        # ("text", layer) or ("sig", signature)
        self.hover = None
        self.external_hover = None  # set while the pointer is over a row in the side panel
        self._drag = None
        self._pan_from = None
        self._guide_v = False
        self._guide_h = False
        self._path_cache = {}
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.ClickFocus)
        self.setAttribute(Qt.WA_OpaquePaintEvent, True)
        self._dots = self._make_dot_brushes()

    DOT_STEP = 20
    DOT_SHADES = 16

    @classmethod
    def _make_dot_brushes(cls):
        """Dot-grid tiles in shades from faint lilac to faint violet, on the stage colour."""
        start, end = (176, 124, 216, 46), (118, 92, 214, 22)
        brushes = []
        for i in range(cls.DOT_SHADES):
            t = i / (cls.DOT_SHADES - 1)
            colour = QColor(*[round(start[k] + (end[k] - start[k]) * t) for k in range(4)])
            pm = QPixmap(cls.DOT_STEP, cls.DOT_STEP)
            pm.fill(QColor(C["stage"]))
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            p.setPen(Qt.NoPen)
            p.setBrush(colour)
            p.drawEllipse(QPointF(cls.DOT_STEP / 2.0, cls.DOT_STEP / 2.0), 0.9, 0.9)
            p.end()
            brushes.append(QBrush(pm))
        return brushes

    def _paint_dots(self, p, rect):
        """The dot grid, its dots shading from lilac at the top left of the view to violet at the
        bottom right. The dots move with the page; the shading stays with the view."""
        view = QRectF(self.visibleRegion().boundingRect())
        if view.isEmpty():
            view = QRectF(self.rect())
        cell = self.DOT_STEP * 5
        last = self.DOT_SHADES - 1
        y = (rect.top() // cell) * cell
        while y <= rect.bottom():
            x = (rect.left() // cell) * cell
            while x <= rect.right():
                t = ((x + cell / 2.0 - view.left()) / max(view.width(), 1.0)
                     + (y + cell / 2.0 - view.top()) / max(view.height(), 1.0)) / 2.0
                shade = self._dots[max(0, min(last, round(t * last)))]
                p.fillRect(QRect(x, y, cell, cell).intersected(rect), shade)
                x += cell
            y += cell

    # -- page and geometry
    def has_page(self):
        return self.page_pixmap is not None and self.page_w > 0 and self.page_h > 0

    def set_page(self, pixmap, width_pts, height_pts):
        self.page_pixmap = pixmap
        self.page_w, self.page_h = float(width_pts), float(height_pts)
        self._update_size()
        self.update()

    def set_zoom(self, zoom):
        self.zoom = zoom
        self._update_size()
        self.update()

    def content_size(self):
        return QSize(int(math.ceil(self.page_w * self.zoom + 2 * self.MARGIN)),
                     int(math.ceil(self.page_h * self.zoom + 2 * self.MARGIN)))

    def _update_size(self):
        self.setMinimumSize(self.content_size() if self.page_w else QSize(0, 0))

    def page_rect(self):
        pw, ph = self.page_w * self.zoom, self.page_h * self.zoom
        x = max(self.MARGIN, (self.width() - pw) / 2.0)
        y = max(self.MARGIN, (self.height() - ph) / 2.0)
        return QRectF(round(x), round(y), pw, ph)

    def to_canvas(self, x_pt, y_pt):
        r = self.page_rect()
        return QPointF(r.left() + x_pt * self.zoom, r.top() + (self.page_h - y_pt) * self.zoom)

    def to_pdf(self, point):
        r = self.page_rect()
        return (point.x() - r.left()) / self.zoom, self.page_h - (point.y() - r.top()) / self.zoom

    # -- text and signature geometry (shared by painting and hit-testing)
    def _ref_path(self, family, text):
        key = (family, text)
        hit = self._path_cache.get(key)
        if hit is None:
            if len(self._path_cache) > 500:
                self._path_cache.clear()
            hit = self._path_cache[key] = build_text_path(family, text)
        return hit

    def text_items(self):
        items = []
        if not self.has_page():
            return items
        record = self.app.current_record()
        r = self.page_rect()
        z = self.zoom
        for layer in self.app.layers:
            if is_photo(layer):
                continue
            ensure_layer_box(layer, self.page_w)
            text = self.app.layer_text(layer, record)
            placeholder = not text
            if placeholder:
                text = layer["column"]
            ref_path, ref_w, ref_asc, ref_desc = self._ref_path(self.app.qt_family_for(layer), text)
            size = float(layer.get("size") or 30)
            k = size * z / TEXT_REF_PX
            width = ref_w * k
            left_pt = text_left_in_box(layer, width / z, self.page_w)
            bx = r.left() + left_pt * z
            by = r.top() + (self.page_h - float(layer.get("y") or 0)) * z
            shear = -ITALIC_SLANT * k if layer.get("italic") else 0.0
            path = QTransform(k, 0, shear, k, bx, by).map(ref_path)
            asc, desc = ref_asc * k, ref_desc * k
            text_box = QRectF(bx, by - asc, width, asc + desc).united(path.boundingRect())
            underline = None
            if layer.get("underline"):
                th = max(0.5 * z, size * UNDERLINE_THICKNESS * z)
                underline = QRectF(bx, by + size * UNDERLINE_OFFSET * z - th / 2.0, width, th)
                text_box = text_box.united(underline)
            centre = self.page_w / 2.0 if layer.get("x") is None else float(layer["x"])
            box_w = float(layer["w"])
            frame = QRectF(r.left() + (centre - box_w / 2.0) * z, text_box.top() - 3, box_w * z, text_box.height() + 6)
            stroke = size * BOLD_STROKE * z if layer.get("bold") else 0.0
            items.append({"layer": layer, "path": path, "box": text_box, "frame": frame, "underline": underline,
                          "stroke": stroke, "placeholder": placeholder, "width": width, "left": bx, "baseline": by,
                          "overflow": width > box_w * z + 0.5})
        return items

    def photo_items(self):
        items = []
        if not self.has_page():
            return items
        record = self.app.current_record()
        z = self.zoom
        for layer in self.app.layers:
            if not is_photo(layer) or not ensure_photo_box(layer, self.page_w, self.page_h):
                continue
            w, h = float(layer["w"]), float(layer["h"])
            centre_x = self.page_w / 2.0 if layer.get("x") is None else float(layer["x"])
            top_left = self.to_canvas(centre_x - w / 2.0, float(layer["y"]) + h / 2.0)
            items.append({"layer": layer, "rect": QRectF(top_left.x(), top_left.y(), w * z, h * z),
                          "pixmap": self.app.photo_for(layer, record)})
        return items

    def _draw_photo(self, p, it):
        """A row's picture in its field: clipped to the field's shape, filling or fitting the box
        the same way the PDF does. A placeholder when the row has no picture."""
        layer, rect, pm = it["layer"], it["rect"], it["pixmap"]
        clip = QPainterPath()
        shape = layer.get("shape", "rounded")
        if shape == "circle":
            clip.addEllipse(rect)
        elif shape == "rounded":
            radius = min(rect.width(), rect.height()) * 0.12
            clip.addRoundedRect(rect, radius, radius)
        else:
            clip.addRect(rect)
        p.save()
        p.setClipPath(clip, Qt.IntersectClip)
        if pm is not None and not pm.isNull():
            src = QRectF(pm.rect())
            if layer.get("fit") == "cover":
                aspect = rect.width() / max(rect.height(), 1e-6)
                if src.width() / src.height() > aspect:
                    new_w = src.height() * aspect
                    src = QRectF(src.left() + (src.width() - new_w) / 2.0, src.top(), new_w, src.height())
                else:
                    new_h = src.width() / aspect
                    src = QRectF(src.left(), src.top() + (src.height() - new_h) / 2.0, src.width(), new_h)
                p.drawPixmap(rect, pm, src)
            else:
                scale = min(rect.width() / src.width(), rect.height() / src.height())
                dw, dh = src.width() * scale, src.height() * scale
                p.drawPixmap(QRectF(rect.center().x() - dw / 2.0, rect.center().y() - dh / 2.0, dw, dh), pm, src)
        else:
            p.fillRect(rect, QColor(0, 0, 0, 22))
            size = max(8, int(min(rect.width(), rect.height()) * 0.45))
            p.drawPixmap(QPointF(rect.center().x() - size / 2.0, rect.center().y() - size / 2.0),
                         icon_pixmap("user", "#8A8A93", size, 1.5))
        p.restore()
        width = PHOTO_BORDERS.get(layer.get("border"), 0.0) * self.zoom
        if width:
            inner = rect.adjusted(width / 2.0, width / 2.0, -width / 2.0, -width / 2.0)
            edge = QPainterPath()
            if shape == "circle":
                edge.addEllipse(inner)
            elif shape == "rounded":
                radius = max(0.0, min(rect.width(), rect.height()) * 0.12 - width / 2.0)
                edge.addRoundedRect(inner, radius, radius)
            else:
                edge.addRect(inner)
            p.setPen(QPen(QColor(layer.get("border_color") or "#FFFFFF"), width))
            p.setBrush(Qt.NoBrush)
            p.drawPath(edge)

    def sig_items(self):
        items = []
        if not self.has_page():
            return items
        z = self.zoom
        for sig in self.app.signatures:
            if not self.app.ensure_sig_geometry(sig):
                continue
            top_left = self.to_canvas(float(sig["x_pts"]), float(sig["y_pts"]))
            items.append({"sig": sig, "rect": QRectF(top_left.x(), top_left.y(),
                                                      float(sig["w_pts"]) * z, float(sig["h_pts"]) * z)})
        return items

    # -- painting
    def paintEvent(self, event):
        p = QPainter(self)
        self._paint_dots(p, event.rect())
        if not self.has_page():
            return
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        r = self.page_rect()
        paint_soft_shadow(p, r, 2, layers=16, alpha=12, dy=6)
        p.drawPixmap(r, self.page_pixmap, QRectF(self.page_pixmap.rect()))

        sigs = self.sig_items()
        photos = self.photo_items()
        texts = self.text_items()
        p.save()
        p.setClipRect(r)
        for it in sigs:
            pm = it["sig"].get("pixmap")
            if pm is not None and not pm.isNull():
                p.drawPixmap(it["rect"], pm, QRectF(pm.rect()))
        for it in photos:
            self._draw_photo(p, it)
        for it in texts:
            colour = QColor(it["layer"].get("color") or "#000000")
            if it["placeholder"]:
                colour.setAlpha(80)
            p.fillPath(it["path"], colour)
            if it["stroke"]:
                p.strokePath(it["path"], QPen(colour, it["stroke"], Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
            if it["underline"] is not None:
                p.fillRect(it["underline"], colour)
        p.restore()

        if self._guide_v or self._guide_h:
            p.setPen(QPen(QColor("#FF4FA3"), 1, Qt.DashLine))
            if self._guide_v:
                p.drawLine(QPointF(r.center().x(), r.top()), QPointF(r.center().x(), r.bottom()))
            if self._guide_h:
                p.drawLine(QPointF(r.left(), r.center().y()), QPointF(r.right(), r.center().y()))

        line = QColor(C["accent_line"])
        hover = self.hover or self.external_hover
        for it in sigs:
            sig = it["sig"]
            rect = it["rect"]
            if self.selected is not None and self.selected[1] is sig:
                p.setPen(QPen(line, 1.5))
                p.setBrush(Qt.NoBrush)
                p.drawRect(rect)
                self._draw_tag(p, rect, "Signature", r)
                for corner in (rect.topLeft(), rect.topRight(), rect.bottomLeft(), rect.bottomRight()):
                    self._draw_handle(p, QRectF(corner.x() - 4, corner.y() - 4, 8, 8))
            elif hover is not None and hover[1] is sig:
                self._draw_dashed(p, rect, line)
        for it in photos:
            layer, rect = it["layer"], it["rect"]
            if self.selected is not None and self.selected[1] is layer:
                p.setPen(QPen(line, 1.5))
                p.setBrush(Qt.NoBrush)
                p.drawRect(rect)
                self._draw_tag(p, rect, layer["column"], r)
                for corner in (rect.topLeft(), rect.topRight(), rect.bottomLeft(), rect.bottomRight()):
                    self._draw_handle(p, QRectF(corner.x() - 4, corner.y() - 4, 8, 8))
            elif hover is not None and hover[1] is layer:
                self._draw_dashed(p, rect, line)
        for it in texts:
            layer = it["layer"]
            frame = it["frame"]
            colour = QColor(C["amber"]) if it["overflow"] else line
            if self.selected is not None and self.selected[1] is layer:
                p.setPen(QPen(colour, 1.5))
                p.setBrush(Qt.NoBrush)
                p.drawRect(frame)
                tag = layer["column"] + ("  ·  text is wider than the box" if it["overflow"] else "")
                self._draw_tag(p, frame, tag, r, it["overflow"])
                for edge_x in (frame.left(), frame.right()):
                    self._draw_handle(p, QRectF(edge_x - 3, frame.center().y() - 7, 6, 14))
            elif hover is not None and hover[1] is layer:
                self._draw_dashed(p, frame, colour)
        p.end()

    @staticmethod
    def _draw_dashed(p, rect, colour):
        c = QColor(colour)
        c.setAlpha(170)
        p.setPen(QPen(c, 1, Qt.DashLine))
        p.setBrush(Qt.NoBrush)
        p.drawRect(rect)

    @staticmethod
    def _draw_handle(p, rect):
        p.setPen(QPen(QColor(C["accent_line"]), 1.2))
        p.setBrush(QColor("#FFFFFF"))
        p.drawRoundedRect(rect, 2, 2)

    def _draw_tag(self, p, rect, text, page, warn=False):
        font = QFont(self.font())
        font.setPixelSize(11)
        font.setWeight(QFont.DemiBold)
        fm = QFontMetricsF(font)
        w, h = fm.horizontalAdvance(text) + 12, 18.0
        y = rect.top() - h - 3
        if y < page.top() - h:
            y = rect.bottom() + 3
        tag = QRectF(rect.left(), y, w, h)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(C["amber"] if warn else C["accent"]))
        p.drawRoundedRect(tag, 3, 3)
        p.setPen(QColor("#1A1A1E" if warn else "#FFFFFF"))
        p.setFont(font)
        p.drawText(tag, Qt.AlignCenter, text)

    # -- hit testing
    def _hit(self, pos):
        sel = self.selected[1] if self.selected else None
        texts = self.text_items()
        for it in reversed(texts):  # the selected field can be grabbed anywhere in its box
            if it["layer"] is sel and it["frame"].contains(pos):
                return "text", it["layer"], it
        for it in reversed(texts):
            if it["box"].adjusted(-5, -3, 5, 3).contains(pos):
                return "text", it["layer"], it
        for it in reversed(self.photo_items()):
            if it["rect"].contains(pos):
                return "photo", it["layer"], it
        for it in reversed(self.sig_items()):
            if it["rect"].contains(pos):
                return "sig", it["sig"], it
        return None

    def _handle_at(self, pos):
        if not self.selected:
            return None
        kind, obj = self.selected
        if kind == "text":
            it = next((i for i in self.text_items() if i["layer"] is obj), None)
            if it is None:
                return None
            f = it["frame"]
            if f.top() - 4 <= pos.y() <= f.bottom() + 4:
                if abs(pos.x() - f.left()) <= self.HANDLE:
                    return "box-l", f
                if abs(pos.x() - f.right()) <= self.HANDLE:
                    return "box-r", f
            return None
        if kind == "photo":
            it = next((i for i in self.photo_items() if i["layer"] is obj), None)
        else:
            it = next((i for i in self.sig_items() if i["sig"] is obj), None)
        if it is None:
            return None
        r = it["rect"]
        for name, corner in (("tl", r.topLeft()), ("tr", r.topRight()), ("bl", r.bottomLeft()), ("br", r.bottomRight())):
            if abs(pos.x() - corner.x()) <= self.HANDLE and abs(pos.y() - corner.y()) <= self.HANDLE:
                return name, r
        return None

    # -- selection
    def select(self, selection):
        same = (selection is None and self.selected is None) or (
            selection is not None and self.selected is not None
            and selection[0] == self.selected[0] and selection[1] is self.selected[1])
        self.selected = selection
        self.update()
        if not same:
            self.selectionChanged.emit()

    def set_external_hover(self, hover):
        self.external_hover = hover
        self.update()

    # -- mouse
    def mousePressEvent(self, event):
        pos = event.position()
        if event.button() == Qt.MiddleButton:
            self._pan_from = event.globalPosition()
            self.setCursor(Qt.ClosedHandCursor)
            return
        if event.button() != Qt.LeftButton:
            return super().mousePressEvent(event)
        self.setFocus(Qt.MouseFocusReason)
        if not self.has_page():
            return
        handle = self._handle_at(pos)
        if handle:
            name, rect = handle
            obj = self.selected[1]
            if name.startswith("box"):
                self._drag = {"mode": "box", "layer": obj, "edge": name, "start": QRectF(rect), "moved": False}
            elif self.selected[0] == "photo":
                self._drag = {"mode": "photo-resize", "layer": obj, "corner": name, "start": QRectF(rect),
                              "aspect": rect.height() / max(rect.width(), 1.0), "moved": False}
            else:
                self._drag = {"mode": "resize", "sig": obj, "corner": name, "start": QRectF(rect),
                              "aspect": rect.height() / max(rect.width(), 1.0), "moved": False}
            return
        hit = self._hit(pos)
        if hit:
            kind, obj, it = hit
            self.select((kind, obj))
            if kind == "text":
                centre = self.to_canvas(self.page_w / 2.0 if obj.get("x") is None else float(obj["x"]), float(obj["y"]))
                self._drag = {"mode": "text", "layer": obj, "offset": centre - pos, "moved": False,
                              "mid": it["baseline"] - it["box"].center().y()}
            elif kind == "photo":
                self._drag = {"mode": "photo", "layer": obj, "offset": it["rect"].center() - pos, "moved": False}
            else:
                self._drag = {"mode": "sig", "sig": obj, "offset": it["rect"].topLeft() - pos, "moved": False}
            self.setCursor(Qt.SizeAllCursor)
        else:
            self.select(None)
            self.app.close_popover()
            self._pan_from = event.globalPosition()
            self.setCursor(Qt.ClosedHandCursor)

    def mouseMoveEvent(self, event):
        pos = event.position()
        if self._drag:
            d = self._drag
            if not d["moved"]:
                self.app.checkpoint()
            d["moved"] = True
            mods = event.modifiers()
            if d["mode"] == "text":
                self._move_text(d, pos, bool(mods & Qt.AltModifier))
            elif d["mode"] == "box":
                self._resize_box(d, pos, bool(mods & Qt.AltModifier))
            elif d["mode"] == "sig":
                self._move_sig(d, pos, bool(mods & Qt.AltModifier))
            elif d["mode"] == "photo":
                self._move_photo(d, pos, bool(mods & Qt.AltModifier))
            elif d["mode"] == "photo-resize":
                self._resize_photo(d, pos, bool(mods & Qt.ShiftModifier))
            else:
                self._resize_sig(d, pos, bool(mods & Qt.ShiftModifier))
            self.update()
            self.app.on_canvas_object_moved()
            return
        if self._pan_from is not None:
            now = event.globalPosition()
            self.app.pan_preview(now - self._pan_from)
            self._pan_from = now
            return
        new_hover, cursor = None, Qt.ArrowCursor
        if self.has_page():
            handle = self._handle_at(pos)
            if handle:
                name = handle[0]
                cursor = (Qt.SizeHorCursor if name.startswith("box")
                          else Qt.SizeFDiagCursor if name in ("tl", "br") else Qt.SizeBDiagCursor)
            else:
                hit = self._hit(pos)
                if hit:
                    new_hover, cursor = (hit[0], hit[1]), Qt.SizeAllCursor
        old = self.hover
        if (new_hover is None) != (old is None) or (new_hover and old and new_hover[1] is not old[1]):
            self.hover = new_hover
            self.update()
        self.setCursor(cursor)

    def mouseReleaseEvent(self, event):
        if self._drag:
            moved = self._drag.get("moved")
            self._drag = None
            self._guide_v = self._guide_h = False
            self.update()
            if moved:
                self.objectEdited.emit()
        self._pan_from = None
        self.setCursor(Qt.SizeAllCursor if self.hover else Qt.ArrowCursor)

    def mouseDoubleClickEvent(self, event):
        hit = self._hit(event.position()) if self.has_page() else None
        if hit and hit[0] in ("text", "photo"):
            self.styleRequested.emit(hit[1])

    def leaveEvent(self, event):
        if self.hover is not None:
            self.hover = None
            self.update()
        super().leaveEvent(event)

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.app.zoom_by(1.12 if event.angleDelta().y() > 0 else 1 / 1.12, event.position())
            event.accept()
        else:
            event.ignore()

    def keyPressEvent(self, event):
        key = event.key()
        arrows = (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down)
        if self.selected and key in arrows:
            step = 10.0 if event.modifiers() & Qt.ShiftModifier else 1.0
            dx = {Qt.Key_Left: -step, Qt.Key_Right: step}.get(key, 0.0)
            dy = {Qt.Key_Up: step, Qt.Key_Down: -step}.get(key, 0.0)
            kind, obj = self.selected
            self.app.checkpoint(("nudge", id(obj)))
            if kind in ("text", "photo"):
                if dx:
                    base = self.page_w / 2.0 if obj.get("x") is None else float(obj["x"])
                    obj["x"] = round(min(max(base + dx, 0.0), self.page_w), 1)
                obj["y"] = round(min(max(float(obj["y"]) + dy, 0.0), self.page_h), 1)
            else:
                obj["x_pts"] = min(max(float(obj["x_pts"]) + dx, 0.0), self.page_w - float(obj["w_pts"]))
                obj["y_pts"] = min(max(float(obj["y_pts"]) + dy, float(obj["h_pts"])), self.page_h)
            self.update()
            self.app.on_canvas_object_moved()
            self.objectEdited.emit()
            return
        if not self.selected and key in (Qt.Key_Left, Qt.Key_Right):
            (self.app.on_prev_preview if key == Qt.Key_Left else self.app.on_next_preview)()
            return
        if key == Qt.Key_PageUp:
            self.app.on_prev_preview()
            return
        if key == Qt.Key_PageDown:
            self.app.on_next_preview()
            return
        if key in (Qt.Key_Return, Qt.Key_Enter) and self.selected and self.selected[0] in ("text", "photo"):
            self.styleRequested.emit(self.selected[1])
            return
        super().keyPressEvent(event)

    # -- dragging
    def _move_text(self, d, pos, free):
        """Move the field's box. Its centre snaps to the page centre."""
        layer = d["layer"]
        r = self.page_rect()
        centre = pos + d["offset"]
        self._guide_v = not free and abs(centre.x() - r.center().x()) <= self.SNAP_PX
        self._guide_h = not free and abs(centre.y() - d["mid"] - r.center().y()) <= self.SNAP_PX
        if self._guide_h:
            centre.setY(r.center().y() + d["mid"])
        x_pt, y_pt = self.to_pdf(centre)
        layer["x"] = None if self._guide_v else round(min(max(x_pt, 0.0), self.page_w), 1)
        layer["y"] = round(min(max(y_pt, 0.0), self.page_h), 1)

    def _resize_box(self, d, pos, symmetric):
        """Drag a side of the text box. Alt resizes both sides around the centre."""
        layer, start = d["layer"], d["start"]
        z = self.zoom
        r = self.page_rect()
        left, right = start.left(), start.right()
        if d["edge"] == "box-l":
            left = min(pos.x(), right - 10 * z)
            if symmetric:
                right = start.center().x() + (start.center().x() - left)
        else:
            right = max(pos.x(), left + 10 * z)
            if symmetric:
                left = start.center().x() - (right - start.center().x())
        layer["w"] = round((right - left) / z, 1)
        centre_pt = ((left + right) / 2.0 - r.left()) / z
        keep_centred = symmetric and layer.get("x") is None
        layer["x"] = None if keep_centred else round(centre_pt, 1)

    def _move_sig(self, d, pos, free):
        sig = d["sig"]
        r = self.page_rect()
        top_left = pos + d["offset"]
        w_px = float(sig["w_pts"]) * self.zoom
        h_px = float(sig["h_pts"]) * self.zoom
        self._guide_v = not free and abs(top_left.x() + w_px / 2.0 - r.center().x()) <= self.SNAP_PX
        self._guide_h = not free and abs(top_left.y() + h_px / 2.0 - r.center().y()) <= self.SNAP_PX
        if self._guide_v:
            top_left.setX(r.center().x() - w_px / 2.0)
        if self._guide_h:
            top_left.setY(r.center().y() - h_px / 2.0)
        x_pt, y_pt = self.to_pdf(top_left)
        sig["x_pts"] = min(max(x_pt, 0.0), max(0.0, self.page_w - float(sig["w_pts"])))
        sig["y_pts"] = min(max(y_pt, float(sig["h_pts"])), self.page_h)

    def _corner_rect(self, d, pos, free_aspect):
        """The new rectangle while dragging a corner; the opposite corner stays put."""
        start, corner = d["start"], d["corner"]
        sx = 1 if corner in ("tr", "br") else -1
        sy = 1 if corner in ("bl", "br") else -1
        fixed = {"br": start.topLeft(), "bl": start.topRight(), "tr": start.bottomLeft(), "tl": start.bottomRight()}[corner]
        w = max(12.0, (pos.x() - fixed.x()) * sx)
        h = max(12.0, (pos.y() - fixed.y()) * sy)
        if not free_aspect:
            aspect = d["aspect"]
            if w * aspect > h:
                h = w * aspect
            else:
                w = h / aspect
        return QRectF(fixed.x() if sx > 0 else fixed.x() - w, fixed.y() if sy > 0 else fixed.y() - h, w, h)

    def _resize_sig(self, d, pos, free_aspect):
        sig = d["sig"]
        rect = self._corner_rect(d, pos, free_aspect)
        x_pt, y_pt = self.to_pdf(rect.topLeft())
        sig["x_pts"], sig["y_pts"] = x_pt, y_pt
        sig["w_pts"], sig["h_pts"] = rect.width() / self.zoom, rect.height() / self.zoom
        sig["scale"] = sig["w_pts"] / max(self.page_w, 1.0)

    def _move_photo(self, d, pos, free):
        layer = d["layer"]
        r = self.page_rect()
        centre = pos + d["offset"]
        self._guide_v = not free and abs(centre.x() - r.center().x()) <= self.SNAP_PX
        self._guide_h = not free and abs(centre.y() - r.center().y()) <= self.SNAP_PX
        if self._guide_h:
            centre.setY(r.center().y())
        x_pt, y_pt = self.to_pdf(centre)
        layer["x"] = None if self._guide_v else round(min(max(x_pt, 0.0), self.page_w), 1)
        layer["y"] = round(min(max(y_pt, 0.0), self.page_h), 1)

    def _resize_photo(self, d, pos, free_aspect):
        layer = d["layer"]
        rect = self._corner_rect(d, pos, free_aspect and layer.get("shape") != "circle")
        x_pt, y_pt = self.to_pdf(rect.center())
        layer["x"], layer["y"] = round(x_pt, 1), round(y_pt, 1)
        layer["w"], layer["h"] = round(rect.width() / self.zoom, 1), round(rect.height() / self.zoom, 1)


# ============================================================================
# Main window
# ============================================================================

GENERATE_LABEL = "Generate"


class CertificateGeneratorApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.names_file_path = ""
        self.template_pdf_path = ""
        self.output_folder_path = ""
        self.font_path = ""             # default font for every text field
        self.layers = []                # text fields placed on the certificate
        self.file_name_column = None    # column the PDF files are named after
        self.signatures = []            # dicts: path, pixmap, x_pts, y_pts (top edge), w_pts, h_pts, scale
        self.sheet_name = None          # chosen sheet of an Excel workbook
        self.sheet_names = []
        self._book_cache = None         # (path, modified time, every sheet, pictures) so switching sheets is instant
        self.sheet_pictures = {}        # {(row, column): picture inside the workbook} for the chosen sheet
        self._photo_cache = {}
        self.sheet_headers = []
        self.sheet_rows = []
        self.columns = []               # column profiles (kind, sample, …)
        self.records = []
        self.preview_index = 0
        self._detected = None
        self._family_cache = {}
        self._template_doc = None
        self._layer_rows = []
        self._sig_chips = []
        self._pop_anim = None
        self.generator_thread = None
        self._undo = []                 # snapshots of fields and signatures, newest last
        self._redo = []
        self._undo_key = None           # lets a drag or slider pull count as one step
        self._undo_time = 0.0

        self._save_timer = QTimer(self)
        self._save_timer.setSingleShot(True)
        self._save_timer.setInterval(350)
        self._save_timer.timeout.connect(self._save_session_data)
        self._render_timer = QTimer(self)
        self._render_timer.setSingleShot(True)
        self._render_timer.timeout.connect(self._render_page)
        self._fit_mode = True
        self._refit_timer = QTimer(self)
        self._refit_timer.setSingleShot(True)
        self._refit_timer.setInterval(60)
        self._refit_timer.timeout.connect(self.zoom_fit)

        self._load_session_data()
        self.setup_ui()
        self.apply_styles()
        self.setAcceptDrops(True)
        QApplication.instance().installEventFilter(self)
        QTimer.singleShot(100, self._restore_session_ui)

    # ------------------------------------------------------------------ layout
    def setup_ui(self):
        self.setWindowTitle("Certificate Generator")
        self.setMinimumSize(1060, 680)
        self.resize(1380, 880)
        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        lay = QHBoxLayout(root)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.sidebar = self._build_sidebar()
        lay.addWidget(self.sidebar)
        self.stage = self._build_stage()
        lay.addWidget(self.stage, 1)
        self.popover = StylePopover(self, root)

        for keys, slot in (("Ctrl+=", self.on_zoom_in), ("Ctrl++", self.on_zoom_in),
                           ("Ctrl+-", self.on_zoom_out), ("Ctrl+0", self.zoom_fit),
                           ("Esc", self._on_escape), ("Delete", self.delete_selected),
                           ("Backspace", self.delete_selected), ("Ctrl+Z", self.undo),
                           ("Ctrl+Shift+Z", self.redo), ("Ctrl+Y", self.redo)):
            shortcut = QShortcut(QKeySequence(keys), self)
            shortcut.activated.connect(slot)

    def _build_sidebar(self):
        side = QFrame()
        side.setObjectName("sidebar")
        side.setFixedWidth(348)
        v = QVBoxLayout(side)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)

        brand = QHBoxLayout()
        brand.setContentsMargins(16, 14, 16, 12)
        brand.setSpacing(10)
        logo = QLabel()
        logo.setObjectName("logo")
        logo.setFixedSize(24, 24)
        logo.setAlignment(Qt.AlignCenter)
        logo.setPixmap(icon_pixmap("award", "#FFFFFF", 14, 2.2))
        brand.addWidget(logo)
        brand_name = QLabel("Certificate Generator")
        brand_name.setObjectName("brandName")
        brand.addWidget(brand_name, 1)
        brand_sub = QLabel(f"v{APP_VERSION}")
        brand_sub.setObjectName("brandSub")
        brand.addWidget(brand_sub)
        v.addLayout(brand)

        self.side_scroll = QScrollArea()
        self.side_scroll.setWidgetResizable(True)
        self.side_scroll.setFrameShape(QFrame.NoFrame)
        self.side_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.side_scroll.viewport().setAutoFillBackground(False)
        content = QWidget()
        content.setAutoFillBackground(False)
        cv = QVBoxLayout(content)
        cv.setContentsMargins(0, 0, 0, 0)
        cv.setSpacing(0)
        cv.addWidget(self._build_files_card())
        cv.addWidget(self._build_text_card())
        cv.addWidget(self._build_signature_card())
        cv.addWidget(self._build_output_card())
        cv.addStretch(1)
        self.side_scroll.setWidget(content)
        self.side_scroll.verticalScrollBar().valueChanged.connect(lambda _v: self._position_popover())
        v.addWidget(self.side_scroll, 1)

        footer = QFrame()
        footer.setObjectName("footer")
        fv = QVBoxLayout(footer)
        fv.setContentsMargins(16, 12, 16, 12)
        fv.setSpacing(8)
        row = QHBoxLayout()
        row.setSpacing(6)
        self.generate_btn = QPushButton(GENERATE_LABEL)
        self.generate_btn.setObjectName("primary")
        self.generate_btn.setCursor(Qt.PointingHandCursor)
        self.generate_btn.setToolTip("Make a PDF for every row")
        self.generate_btn.clicked.connect(self.generate_certificates)
        row.addWidget(self.generate_btn, 1)
        self.open_folder_btn = QToolButton()
        self.open_folder_btn.setObjectName("square")
        self.open_folder_btn.setFixedSize(36, 36)
        self.open_folder_btn.setIcon(make_icon("folderOpen", C["text2"], 16))
        self.open_folder_btn.setIconSize(QSize(16, 16))
        self.open_folder_btn.setToolTip("Open the output folder")
        self.open_folder_btn.setCursor(Qt.PointingHandCursor)
        self.open_folder_btn.clicked.connect(self.open_output_folder)
        row.addWidget(self.open_folder_btn)
        fv.addLayout(row)
        self.progress_bar = QProgressBar()
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setVisible(False)
        fv.addWidget(self.progress_bar)
        self.status_label = QLabel("")
        self.status_label.setObjectName("status")
        self.status_label.setWordWrap(True)
        fv.addWidget(self.status_label)
        v.addWidget(footer)
        return side

    def _build_files_card(self):
        card = Section("Files")
        self.names_row = FileRow("sheet", "Choose a spreadsheet", "Excel or CSV")
        self.template_row = FileRow("file", "Choose a template", "PDF, first page")
        self.font_row = FileRow("type", "Choose a font", "Default font (.ttf)")
        self.names_row.clicked.connect(self.browse_names)
        self.template_row.clicked.connect(self.browse_template)
        self.font_row.clicked.connect(self.browse_font)
        card.body.addWidget(self.names_row)
        self.sheet_row = QWidget()
        sheet_lay = QHBoxLayout(self.sheet_row)
        sheet_lay.setContentsMargins(38, 0, 4, 4)
        sheet_lay.setSpacing(10)
        sheet_label = QLabel("Sheet")
        sheet_label.setObjectName("fieldLabel")
        sheet_lay.addWidget(sheet_label)
        self.sheet_btn = PickerButton()
        self.sheet_btn.clicked.connect(self._change_sheet)
        sheet_lay.addWidget(self.sheet_btn, 1)
        self.sheet_row.setVisible(False)
        card.body.addWidget(self.sheet_row)
        card.body.addWidget(self.template_row)
        card.body.addWidget(self.font_row)
        self.files_card = card
        return card

    def _build_text_card(self):
        card = Section("Fields")
        self.add_btn = card.add_action("Add", self._show_add_menu, "Place another column on the certificate")
        self.detect_text = QLabel()
        self.detect_text.setObjectName("detectText")
        self.detect_text.setWordWrap(True)
        self.detect_text.setTextFormat(Qt.RichText)
        self.detect_text.setContentsMargins(4, 0, 0, 2)
        self.detect_text.linkActivated.connect(lambda _link: self._add_detected())
        self.detect_text.setVisible(False)
        card.body.addWidget(self.detect_text)
        self.text_empty = QLabel()
        self.text_empty.setObjectName("muted")
        self.text_empty.setWordWrap(True)
        self.text_empty.setContentsMargins(4, 2, 0, 2)
        card.body.addWidget(self.text_empty)
        holder = QWidget()
        self.layer_list = QVBoxLayout(holder)
        self.layer_list.setContentsMargins(0, 0, 0, 0)
        self.layer_list.setSpacing(1)
        card.body.addWidget(holder)
        self.text_card = card
        return card

    def _build_signature_card(self):
        card = Section("Signatures")
        card.add_action("Add", self.attach_signature, "Add a signature or logo (image or PDF)")
        self.sig_empty = QLabel("Optional. Images or PDFs, placed on every certificate.")
        self.sig_empty.setObjectName("muted")
        self.sig_empty.setWordWrap(True)
        self.sig_empty.setContentsMargins(4, 2, 0, 2)
        card.body.addWidget(self.sig_empty)
        holder = QWidget()
        self.sig_list = QVBoxLayout(holder)
        self.sig_list.setContentsMargins(0, 0, 0, 0)
        self.sig_list.setSpacing(1)
        card.body.addWidget(holder)
        self.sig_card = card
        return card

    def _build_output_card(self):
        card = Section("Output")
        self.output_row = FileRow("folder", "Choose an output folder", "Where the PDFs go")
        self.output_row.clicked.connect(self.browse_output)
        card.body.addWidget(self.output_row)
        row = QHBoxLayout()
        row.setContentsMargins(8, 6, 4, 0)
        row.setSpacing(10)
        label = QLabel("Name files by")
        label.setObjectName("fieldLabel")
        row.addWidget(label)
        self.name_by_btn = PickerButton("—")
        self.name_by_btn.clicked.connect(self._show_name_by_menu)
        row.addWidget(self.name_by_btn, 1)
        card.body.addLayout(row)
        self.output_card = card
        return card

    def _build_stage(self):
        stage = QStackedWidget()

        empty = QFrame()
        empty.setObjectName("stageEmpty")
        ev = QVBoxLayout(empty)
        ev.addStretch(1)
        drop = ClickableFrame()
        drop.setObjectName("dropzone")
        drop.setFixedWidth(400)
        dv = QVBoxLayout(drop)
        dv.setContentsMargins(28, 32, 28, 28)
        dv.setSpacing(4)
        icon = QLabel()
        icon.setPixmap(icon_pixmap("file", C["text2"], 28, 1.5))
        icon.setAlignment(Qt.AlignCenter)
        dv.addWidget(icon, 0, Qt.AlignHCenter)
        dv.addSpacing(10)
        title = QLabel("Drop a PDF template here")
        title.setObjectName("emptyTitle")
        dv.addWidget(title, 0, Qt.AlignHCenter)
        sub = QLabel("Its first page becomes the certificate")
        sub.setObjectName("emptySub")
        dv.addWidget(sub, 0, Qt.AlignHCenter)
        dv.addSpacing(14)
        choose = QPushButton("Choose template…")
        choose.setCursor(Qt.PointingHandCursor)
        choose.clicked.connect(self.browse_template)
        dv.addWidget(choose, 0, Qt.AlignHCenter)
        drop.clicked.connect(self.browse_template)
        ev.addWidget(drop, 0, Qt.AlignHCenter)
        ev.addStretch(1)

        view = QWidget()
        grid = QGridLayout(view)
        grid.setContentsMargins(0, 0, 0, 0)
        self.preview_scroll = QScrollArea()
        self.preview_scroll.setWidgetResizable(True)
        self.preview_scroll.setFrameShape(QFrame.NoFrame)
        self.canvas = PreviewCanvas(self)
        self.canvas.selectionChanged.connect(self._on_canvas_selection)
        self.canvas.objectEdited.connect(self._queue_save)
        self.canvas.styleRequested.connect(self.open_popover)
        self.preview_scroll.setWidget(self.canvas)
        grid.addWidget(self.preview_scroll, 0, 0)

        def tool(icon, tip, slot):
            b = QToolButton()
            b.setIcon(make_icon(icon, C["text2"], 14, stroke=2))
            b.setFixedSize(24, 24)
            b.setToolTip(tip)
            b.clicked.connect(slot)
            return b

        self.nav_pill = FloatPill(view)
        self.nav_prev = tool("chevronLeft", "Previous row (Page Up)", self.on_prev_preview)
        self.nav_next = tool("chevronRight", "Next row (Page Down)", self.on_next_preview)
        self.nav_title = QLabel()
        self.nav_title.setObjectName("navTitle")
        self.nav_count = QLabel()
        self.nav_count.setObjectName("navCount")
        self.nav_pill.lay.addWidget(self.nav_prev)
        self.nav_pill.lay.addSpacing(6)
        self.nav_pill.lay.addWidget(self.nav_title)
        self.nav_pill.lay.addSpacing(4)
        self.nav_pill.lay.addWidget(self.nav_count)
        self.nav_pill.lay.addSpacing(6)
        self.nav_pill.lay.addWidget(self.nav_next)

        self.zoom_pill = FloatPill(view)
        self.zoom_label = QPushButton("100%")
        self.zoom_label.setObjectName("zoomLabel")
        self.zoom_label.setToolTip("Actual size")
        self.zoom_label.setCursor(Qt.PointingHandCursor)
        self.zoom_label.clicked.connect(lambda: self.set_zoom(1.0))
        divider = QFrame()
        divider.setObjectName("vline")
        divider.setFixedHeight(14)
        self.zoom_pill.lay.addWidget(tool("minus", "Zoom out (Ctrl -)", self.on_zoom_out))
        self.zoom_pill.lay.addWidget(self.zoom_label)
        self.zoom_pill.lay.addWidget(tool("plus", "Zoom in (Ctrl +)", self.on_zoom_in))
        self.zoom_pill.lay.addSpacing(2)
        self.zoom_pill.lay.addWidget(divider)
        self.zoom_pill.lay.addSpacing(2)
        self.zoom_pill.lay.addWidget(tool("fit", "Fit to window (Ctrl 0)", self.zoom_fit))

        view.installEventFilter(self)
        stage.addWidget(empty)
        stage.addWidget(view)
        self.stage_empty = empty
        self.stage_view = view
        return stage

    def apply_styles(self):
        QApplication.instance().setStyleSheet(build_stylesheet())

    # ------------------------------------------------------------- overlays
    def _position_overlays(self):
        view = self.stage_view
        w, h = view.width(), view.height()
        vbar = self.preview_scroll.verticalScrollBar()
        hbar = self.preview_scroll.horizontalScrollBar()
        right = vbar.width() if vbar.isVisible() else 0
        bottom = hbar.height() if hbar.isVisible() else 0
        for pill in (self.nav_pill, self.zoom_pill):
            pill.adjustSize()
            pill.raise_()
        self.nav_pill.move((w - right - self.nav_pill.width()) // 2, 4)
        self.zoom_pill.move(w - right - self.zoom_pill.width() - 4, h - bottom - self.zoom_pill.height() - 2)

    def _update_overlays(self):
        self.nav_pill.setVisible(bool(self.records))
        self._update_nav()
        QTimer.singleShot(0, self._position_overlays)

    def _update_nav(self):
        count = len(self.records)
        if not count:
            return
        record = self.current_record()
        key = self.key_column()
        key_layer = next((l for l in self.layers if l["column"] == key), None)
        label = (layer_value(key_layer, record) if key_layer else (record or {}).get(key or "", "")) or f"Row {self.preview_index + 1}"
        self.nav_title.setText(self.nav_title.fontMetrics().elidedText(label, Qt.ElideRight, 260))
        self.nav_count.setText(f"{self.preview_index + 1} / {count}")
        self.nav_prev.setEnabled(self.preview_index > 0)
        self.nav_next.setEnabled(self.preview_index < count - 1)
        self.nav_pill.adjustSize()
        QTimer.singleShot(0, self._position_overlays)

    def _update_zoom_label(self):
        self.zoom_label.setText(f"{round(self.canvas.zoom * 100)}%")

    # ---------------------------------------------------------------- files
    def _dialog_dir(self, current):
        try:
            return os.path.dirname(current) if current else ""
        except Exception:
            return ""

    def browse_names(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Choose a spreadsheet", self._dialog_dir(self.names_file_path),
            "Spreadsheets (*.xlsx *.xlsm *.xls *.csv);;All files (*)")
        if path:
            self.set_names_file(path)

    def browse_template(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Choose the certificate template", self._dialog_dir(self.template_pdf_path),
            "PDF files (*.pdf);;All files (*)")
        if path:
            self.set_template(path)

    def browse_font(self):
        start = self._dialog_dir(self.font_path) or (str(FONTS_DIR) if FONTS_DIR.is_dir() else "")
        path, _ = QFileDialog.getOpenFileName(self, "Choose a font", start, "Fonts (*.ttf *.otf);;All files (*)")
        if path:
            self.set_default_font(path)

    def browse_output(self):
        path = QFileDialog.getExistingDirectory(self, "Choose where to save the certificates", self.output_folder_path)
        if path:
            self.set_output_folder(path)

    def set_names_file(self, path):
        self.names_file_path = path
        self.sheet_name = None
        try:
            book = self._workbook(path)
        except Exception:
            book = {}
        if len(book) > 1:
            self.sheet_name = self._ask_sheet(book) or next(iter(book))
        self._load_sheet()
        self._queue_save()

    def _workbook(self, path):
        """Every sheet of the spreadsheet, read once per version of the file."""
        try:
            stamp = os.path.getmtime(path)
        except OSError:
            stamp = None
        if self._book_cache and self._book_cache[0] == path and self._book_cache[1] == stamp:
            return self._book_cache[2]
        book, pictures = read_workbook(path)
        self._book_cache = (path, stamp, book, pictures)
        return book

    def _ask_sheet(self, book, current=None, anchor=None):
        """Menu asking which sheet to use. Returns the sheet name, or None if dismissed."""
        menu = style_menu(QMenu(self))
        header = QLabel("Which sheet has the names?")
        header.setObjectName("menuHeader")
        header_action = QWidgetAction(menu)
        header_action.setDefaultWidget(header)
        menu.addAction(header_action)
        chosen = []
        for i, (name, (headers, rows)) in enumerate(book.items(), 1):
            found = detect_name_column(profile_columns(headers, rows)) if headers else None
            meta = f"{len(rows)} row{'s' if len(rows) != 1 else ''} · {len(headers)} columns" if headers else "Empty"

            def pick(sheet=name):
                chosen.append(sheet)
                menu.close()

            row = MenuRow(str(i), name, meta, f"NAMES · {found['letter']}" if found else "",
                          "name" if found else "", pick, selected=(name == current))
            action = QWidgetAction(menu)
            action.setDefaultWidget(row)
            menu.addAction(action)
        anchor = anchor or self.names_row
        menu.exec(anchor.mapToGlobal(QPoint(0, anchor.height() + 4)))
        return chosen[0] if chosen else None

    def _change_sheet(self):
        if not self.names_file_path:
            return
        try:
            book = self._workbook(self.names_file_path)
        except Exception:
            return
        choice = self._ask_sheet(book, self.sheet_name, self.sheet_btn)
        if choice and choice != self.sheet_name:
            self.sheet_name = choice
            self._load_sheet()
            self._queue_save()

    def set_template(self, path, initial=False):
        try:
            doc = fitz.open(path)
            page = doc.load_page(0)
            width, height = float(page.rect.width), float(page.rect.height)
        except Exception as exc:
            if not initial:
                QMessageBox.warning(self, "Template", f"Couldn't open this PDF.\n\n{exc}")
            self.template_row.set_file(os.path.basename(path))
            self.template_row.set_error(True, "Couldn't open this PDF")
            return
        if self._template_doc is not None:
            try:
                self._template_doc.close()
            except Exception:
                pass
        self._template_doc = doc
        self.template_pdf_path = path
        self.template_row.set_file(os.path.basename(path), describe_page(width, height))
        self.canvas.page_w, self.canvas.page_h = width, height
        for layer in self.layers:
            if is_photo(layer):
                ensure_photo_box(layer, width, height)
                continue
            if not 0 <= float(layer.get("y") or 0) <= height:
                layer["y"] = round(height * 0.5, 1)
            if layer.get("x") is not None and not 0 <= float(layer["x"]) <= width:
                layer["x"] = None
            ensure_layer_box(layer, width)
        for sig in self.signatures:
            self.ensure_sig_geometry(sig)
        self.stage.setCurrentWidget(self.stage_view)
        QTimer.singleShot(0, self.zoom_fit)
        self._after_change()
        self._queue_save()

    def set_default_font(self, path):
        self.font_path = path
        family = self.qt_family(path)
        self.font_row.set_file(family or os.path.basename(path), "Default font for all text")
        self.canvas.update()
        self._refresh_layer_rows()
        if self.popover.isVisible():
            self.popover.sync_font()
        self._after_change()
        self._queue_save()

    def set_output_folder(self, path):
        self.output_folder_path = path
        self.output_row.set_file(os.path.basename(path.rstrip("/\\")) or path, path)
        self._after_change()
        self._queue_save()

    # ------------------------------------------------------- spreadsheet
    def _load_sheet(self):
        self._clear_history()
        path = self.names_file_path
        self.sheet_headers, self.sheet_rows, self.columns = [], [], []
        self.sheet_names = []
        self.sheet_pictures = {}
        error = None
        if path:
            if not os.path.exists(path):
                error = "File not found"
            else:
                try:
                    book = self._workbook(path)
                    self.sheet_names = list(book)
                    if self.sheet_name not in book:
                        self.sheet_name = self.sheet_names[0] if self.sheet_names else None
                    self.sheet_headers, self.sheet_rows = book.get(self.sheet_name, ([], []))
                    self.sheet_pictures = self._book_cache[3].get(self.sheet_name, {}) if self._book_cache else {}
                    self.columns = profile_columns(self.sheet_headers, self.sheet_rows, self.sheet_pictures)
                except Exception as exc:
                    error = f"Couldn't read it: {exc}"
        if self.sheet_headers:
            self.layers = [l for l in self.layers if l["column"] in self.sheet_headers]
        self._detected = detect_name_column(self.columns)
        if self.sheet_headers and not self.layers and self._detected:
            self._add_layer(self._detected["header"], refresh=False)
        if self.sheet_headers and self.file_name_column not in self.sheet_headers:
            self.file_name_column = self._detected["header"] if self._detected else None

        if path and self.sheet_headers:
            rows, cols = len(self.sheet_rows), len(self.sheet_headers)
            self.names_row.set_file(os.path.basename(path),
                                    f"{rows} row{'s' if rows != 1 else ''} · {cols} column{'s' if cols != 1 else ''}")
        elif path:
            self.names_row.set_file(os.path.basename(path))
            self.names_row.set_error(True, error or "No columns found")
        else:
            self.names_row.set_empty()
        many = len(self.sheet_names) > 1
        self.sheet_row.setVisible(many)
        if many:
            self.sheet_btn.setText(self.sheet_name or "")
        self.preview_index = 0
        self.close_popover()
        self._rebuild_records()
        self._rebuild_layer_rows()
        self._update_detect_box()
        self._after_change()

    def column_info(self, header):
        return next((c for c in self.columns if c["header"] == header), None)

    def key_column(self):
        if self.file_name_column and (not self.sheet_headers or self.file_name_column in self.sheet_headers):
            return self.file_name_column
        text_layers = self.text_layers()
        return text_layers[0]["column"] if text_layers else None

    def text_layers(self):
        return [l for l in self.layers if not is_photo(l)]

    def photo_for(self, layer, record):
        """The row's picture for a photo field (upright, at most 900 px), or None."""
        if not record or layer["column"] not in self.sheet_headers:
            return None
        picture = self.sheet_pictures.get((record.get(ROW_INDEX), self.sheet_headers.index(layer["column"])))
        if not picture:
            return None
        key = (self.names_file_path, self._book_cache[1] if self._book_cache else None, picture)
        if key not in self._photo_cache:
            pm = QPixmap()
            try:
                img = ImageOps.exif_transpose(Image.open(io.BytesIO(read_picture(self.names_file_path, picture))))
                img = img.convert("RGBA")
                img.thumbnail((900, 900))
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                pm.loadFromData(buf.getvalue())
            except Exception:
                pm = QPixmap()
            if len(self._photo_cache) > 300:
                self._photo_cache.clear()
            self._photo_cache[key] = None if pm.isNull() else pm
        return self._photo_cache[key]

    def photo_aspect(self, layer):
        """Height / width of the photo field's picture in the current row, or None."""
        pm = self.photo_for(layer, self.current_record())
        return pm.height() / pm.width() if pm is not None and pm.width() else None

    def layer_summary(self, layer, record):
        """The muted line under a field's name: its value in this row, or whether a picture is there."""
        if is_photo(layer):
            return "Picture in this row" if self.photo_for(layer, record) else "No picture in this row"
        return self.layer_text(layer, record) or "Empty in this row"

    def _rebuild_records(self):
        self.records = build_records(self.sheet_headers, self.sheet_rows, self.key_column()) if self.sheet_headers else []
        if self.preview_index >= len(self.records):
            self.preview_index = max(0, len(self.records) - 1)
        self.name_by_btn.setText(self.key_column() or "—")
        self.name_by_btn.setEnabled(bool(self.sheet_headers))

    def current_record(self):
        if not self.records:
            return None
        return self.records[min(self.preview_index, len(self.records) - 1)]

    def layer_text(self, layer, record):
        return layer_value(layer, record)

    def _update_detect_box(self):
        det = self._detected
        self.detect_text.setVisible(bool(self.sheet_headers))
        if not self.sheet_headers:
            return
        if det is None:
            self.detect_text.setText("No name column detected.")
        elif any(l["column"] == det["header"] for l in self.layers):
            self.detect_text.setText(f"Names detected in column {det['letter']}.")
        else:
            self.detect_text.setText(
                f"Names detected in column {det['letter']} ({det['header']}). "
                f"<a href='add' style='color:{C['accent_text']}; text-decoration:none;'>Add it</a>")

    def _add_detected(self):
        if self._detected and not any(l["column"] == self._detected["header"] for l in self.layers):
            self._add_layer(self._detected["header"])

    # ------------------------------------------------------------- layers
    def _default_y(self, size):
        page_h = self.canvas.page_h or 612.0
        text_layers = self.text_layers()
        if not text_layers:
            return round(page_h * 0.48, 1)
        lowest = min(float(l.get("y") or 0) for l in text_layers)
        y = lowest - max(size * 1.9, 26.0)
        return round(y if y > size else page_h * 0.3, 1)

    def _add_layer(self, header, refresh=True, open_style=True):
        info = self.column_info(header) or {}
        if info.get("kind") == "image":
            layer = new_photo_layer(header)
            ensure_photo_box(layer, self.canvas.page_w, self.canvas.page_h)
        else:
            text_layers = self.text_layers()
            layer = new_layer(header, info.get("kind", "text"), like=text_layers[0] if text_layers else None)
            layer["y"] = self._default_y(layer["size"])
        if refresh:
            self.checkpoint()
        self.layers.append(layer)
        if refresh:
            self._rebuild_records()
            self._rebuild_layer_rows()
            self._update_detect_box()
            self._after_change()
            self._queue_save()
            if open_style:
                QTimer.singleShot(0, lambda: self.open_popover(layer))
        return layer

    def remove_layer(self, layer):
        if layer is None:
            return
        self.checkpoint()
        self.close_popover()
        if self.canvas.selected and self.canvas.selected[1] is layer:
            self.canvas.select(None)
        self.layers = [l for l in self.layers if l is not layer]
        self._rebuild_records()
        self._rebuild_layer_rows()
        self._update_detect_box()
        self._after_change()
        self._queue_save()

    def _rebuild_layer_rows(self):
        for row in self._layer_rows:
            row.setParent(None)
            row.deleteLater()
        self._layer_rows = []
        for layer in self.layers:
            row = LayerRow(layer)
            row.clicked.connect(lambda l=layer: self._on_row_clicked(l))
            row.hovered.connect(lambda on, l=layer: self.canvas.set_external_hover(("text", l) if on else None))
            self.layer_list.addWidget(row)
            row.show()  # now, not on Qt's queued show, so the popover can measure it straight away
            self._layer_rows.append(row)
        self._refresh_layer_rows()
        if not self.sheet_headers:
            self.text_empty.setText("Choose a spreadsheet to list its columns.")
        else:
            self.text_empty.setText("No fields yet. Use Add to place a column.")
        self.text_empty.setVisible(not self.layers)
        self.add_btn.setEnabled(bool(self.columns))
        count = len(self.layers)
        self.text_card.count.setText(str(count) if count else "")

    def _refresh_layer_rows(self):
        record = self.current_record()
        for row in self._layer_rows:
            info = self.column_info(row.layer["column"]) or {}
            detected = self._detected is not None and self._detected["header"] == row.layer["column"]
            if is_photo(row.layer):
                row.refresh_photo(info.get("letter", ""), self.photo_for(row.layer, record))
            else:
                row.refresh(info.get("letter", ""), self.layer_text(row.layer, record), self.qt_family_for(row.layer), detected)
        self._refresh_row_selection()

    def _refresh_row_selection(self):
        sel = self.canvas.selected
        for row in self._layer_rows:
            on = (self.popover.isVisible() and self.popover.layer is row.layer) or (
                sel is not None and sel[0] in ("text", "photo") and sel[1] is row.layer)
            set_prop(row, "selected", bool(on))
        for chip in self._sig_chips:
            set_prop(chip, "selected", bool(sel is not None and sel[0] == "sig" and sel[1] is chip.sig))

    def _row_for(self, layer):
        return next((row for row in self._layer_rows if row.layer is layer), None)

    def _on_row_clicked(self, layer):
        if self.popover.isVisible() and self.popover.layer is layer:
            self.close_popover()
        else:
            self.open_popover(layer)

    def _show_add_menu(self):
        placed = {l["column"] for l in self.layers}
        available = [c for c in self.columns if c["header"] not in placed]
        menu = style_menu(QMenu(self))
        if not available:
            action = menu.addAction("Every column is already on the certificate")
            action.setEnabled(False)
        for info in available:
            def pick(header=info["header"]):
                menu.close()
                QTimer.singleShot(0, lambda: self._add_layer(header))
            item = MenuRow(info["letter"], info["header"], info["sample"],
                           KIND_LABELS.get(info["kind"], "Text").upper(), info["kind"], pick)
            action = QWidgetAction(menu)
            action.setDefaultWidget(item)
            menu.addAction(action)
        menu.exec(self.add_btn.mapToGlobal(QPoint(0, self.add_btn.height() + 4)))

    def _show_name_by_menu(self):
        if not self.sheet_headers:
            return
        menu = style_menu(QMenu(self))
        current = self.key_column()
        for header in self.sheet_headers:
            if (self.column_info(header) or {}).get("kind") == "image":
                continue
            action = menu.addAction(header)
            action.setCheckable(True)
            action.setChecked(header == current)
            action.triggered.connect(lambda _=False, h=header: self._set_file_name_column(h))
        menu.exec(self.name_by_btn.mapToGlobal(QPoint(0, self.name_by_btn.height() + 4)))

    def _set_file_name_column(self, header):
        if header != self.file_name_column:
            self.checkpoint()
        self.file_name_column = header
        self.preview_index = 0
        self._rebuild_records()
        self._refresh_layer_rows()
        self._after_change()
        self._queue_save()

    # ---------------------------------------------------------- popover
    def open_popover(self, layer):
        if layer is None or layer not in self.layers:
            return
        row = self._row_for(layer)
        if row is None:
            return
        QApplication.sendPostedEvents(None, QEvent.LayoutRequest)
        self.side_scroll.ensureWidgetVisible(row, 0, 24)
        was_visible = self.popover.isVisible()
        self.popover.load(layer)
        self.canvas.select(("photo" if is_photo(layer) else "text", layer))
        self.popover.show()
        self._position_popover()
        self.popover.raise_()
        if not was_visible:
            end = self.popover.pos()
            anim = QPropertyAnimation(self.popover, b"pos", self)
            anim.setDuration(170)
            anim.setStartValue(end - QPoint(10, 0))
            anim.setEndValue(end)
            anim.setEasingCurve(QEasingCurve.OutCubic)
            anim.start()
            self._pop_anim = anim
        self._refresh_row_selection()

    def close_popover(self):
        if self.popover.isVisible():
            self.popover.hide()
            self.popover.layer = None
            self._refresh_row_selection()

    def _position_popover(self):
        if not self.popover.isVisible() or self.popover.layer is None:
            return
        row = self._row_for(self.popover.layer)
        if row is None:
            return
        root = self.centralWidget()
        target = row.mapTo(root, QPoint(0, row.height() // 2)).y()
        viewport = self.side_scroll.viewport()
        top = viewport.mapTo(root, QPoint(0, 0)).y()
        target = max(top + 14, min(target, top + viewport.height() - 14))
        self.popover.place(self.sidebar.width() + 12, target, root.height())

    def _on_escape(self):
        if self.popover.isVisible():
            self.close_popover()
        else:
            self.canvas.select(None)

    # -------------------------------------------------------- undo / redo
    def _snapshot(self):
        return {"layers": [dict(l) for l in self.layers],
                "signatures": [dict(s) for s in self.signatures],  # pixmaps are shared, never edited
                "file_name_column": self.file_name_column}

    def checkpoint(self, key=None, snapshot=None):
        """Remember the fields and signatures just before a change. Changes with the same key
        less than 1.5 s apart (a drag, a slider pull, arrow-key nudges) share one undo step."""
        now = time.monotonic()
        if key is not None and key == self._undo_key and now - self._undo_time < 1.5:
            self._undo_time = now
            return
        self._undo.append(snapshot or self._snapshot())
        del self._undo[:-200]
        self._redo.clear()
        self._undo_key, self._undo_time = key, now

    def _clear_history(self):
        self._undo.clear()
        self._redo.clear()
        self._undo_key = None

    def undo(self):
        if self._undo:
            self._redo.append(self._snapshot())
            self._apply_snapshot(self._undo.pop())

    def redo(self):
        if self._redo:
            self._undo.append(self._snapshot())
            self._apply_snapshot(self._redo.pop())

    def _apply_snapshot(self, snap):
        """Put a snapshot back, keeping the same field selected and its style menu open."""
        self._undo_key = None
        sel = self.canvas.selected
        if sel is None:
            sel_key = None
        elif sel[0] in ("text", "photo"):
            sel_key = (sel[0], sel[1]["column"])
        else:
            sel_key = ("sig", next((i for i, s in enumerate(self.signatures) if s is sel[1]), -1))
        popover_column = self.popover.layer["column"] if self.popover.isVisible() and self.popover.layer else None

        self.layers = [dict(l) for l in snap["layers"]]
        self.signatures = [dict(s) for s in snap["signatures"]]
        self.file_name_column = snap["file_name_column"]
        self.canvas.selected = self.canvas.hover = self.canvas.external_hover = None
        reopen = next((l for l in self.layers if l["column"] == popover_column), None)
        if reopen is None:
            self.close_popover()
        self._rebuild_records()
        self._rebuild_layer_rows()
        self._rebuild_sig_chips()
        self._update_detect_box()
        self._after_change()
        if reopen is not None:
            self.popover.load(reopen)
            self._position_popover()
        if sel_key and sel_key[0] in ("text", "photo"):
            match = next((l for l in self.layers if l["column"] == sel_key[1]), None)
            self.canvas.select((sel_key[0], match) if match else None)
        elif sel_key and 0 <= sel_key[1] < len(self.signatures):
            self.canvas.select(("sig", self.signatures[sel_key[1]]))
        self._refresh_row_selection()
        self._queue_save()

    def delete_selected(self):
        """Delete or Backspace: remove the selected text field or signature. Text boxes being
        typed in keep these keys for themselves."""
        selected = self.canvas.selected
        if selected is None and self.popover.isVisible() and self.popover.layer is not None:
            selected = ("text", self.popover.layer)
        if selected is None:
            return
        kind, obj = selected
        if kind in ("text", "photo"):
            self.remove_layer(obj)
        else:
            self.remove_signature(obj)

    def on_layer_style_changed(self, layer):
        self.canvas.update()
        self._refresh_layer_rows()
        if layer.get("column") == self.key_column():
            self._update_nav()
        if self.popover.isVisible() and self.popover.layer is layer:
            self.popover.sync_position()
        self._queue_save()

    def on_canvas_object_moved(self):
        if self.popover.isVisible():
            self.popover.sync_position()

    def set_layer_align(self, layer, align):
        if layer.get("align") != align:
            self.checkpoint()
        layer["align"] = align
        self.on_layer_style_changed(layer)

    def center_layer(self, layer):
        if layer is not None:
            if layer.get("x") is not None:
                self.checkpoint()
            layer["x"] = None
            self.on_layer_style_changed(layer)

    # ------------------------------------------------------------- fonts
    def qt_family(self, path):
        if not path:
            return None
        if path not in self._family_cache:
            family = None
            try:
                font_id = QFontDatabase.addApplicationFont(path)
                if font_id != -1:
                    families = QFontDatabase.applicationFontFamilies(font_id)
                    family = families[0] if families else None
            except Exception:
                family = None
            self._family_cache[path] = family
        return self._family_cache[path]

    def layer_font_path(self, layer):
        path = (layer or {}).get("font") or self.font_path
        return path if path and os.path.exists(path) else ""

    def qt_family_for(self, layer):
        return self.qt_family(self.layer_font_path(layer)) or "Arial"

    def font_label_for(self, layer):
        if layer.get("font"):
            return self.qt_family(layer["font"]) or os.path.basename(layer["font"])
        if self.font_path:
            return f"Default · {self.qt_family(self.font_path) or os.path.basename(self.font_path)}"
        return "Default font (choose one in Files)"

    def show_font_menu(self, layer, button):
        if layer is None:
            return
        menu = style_menu(QMenu(self))
        default_name = (self.qt_family(self.font_path) or os.path.basename(self.font_path)) if self.font_path else None
        action = menu.addAction(f"Default · {default_name}" if default_name else "Default font (not chosen yet)")
        action.setCheckable(True)
        action.setChecked(not layer.get("font"))
        action.triggered.connect(lambda: self._set_layer_font(layer, ""))
        choices = []
        for path in list_bundled_fonts() + [l.get("font") for l in self.layers]:
            if path and path not in choices and os.path.normcase(path) != os.path.normcase(self.font_path or ""):
                choices.append(path)
        if choices:
            menu.addSeparator()
        for path in choices:
            action = menu.addAction(self.qt_family(path) or os.path.basename(path))
            action.setCheckable(True)
            action.setChecked(os.path.normcase(layer.get("font") or "") == os.path.normcase(path))
            action.setToolTip(path)
            action.triggered.connect(lambda _=False, p=path: self._set_layer_font(layer, p))
        menu.addSeparator()
        menu.addAction("Choose a font file…").triggered.connect(lambda: self._browse_layer_font(layer))
        menu.exec(button.mapToGlobal(QPoint(0, button.height() + 4)))

    def _browse_layer_font(self, layer):
        start = os.path.dirname(layer.get("font") or self.font_path or "") or (str(FONTS_DIR) if FONTS_DIR.is_dir() else "")
        path, _ = QFileDialog.getOpenFileName(self, f"Font for {layer['column']}", start, "Fonts (*.ttf *.otf);;All files (*)")
        if path:
            self._set_layer_font(layer, path)

    def _set_layer_font(self, layer, path):
        if (layer.get("font") or "") != (path or ""):
            self.checkpoint()
        layer["font"] = path or ""
        if self.popover.layer is layer:
            self.popover.sync_font()
        self.on_layer_style_changed(layer)
        self._after_change()

    # -------------------------------------------------------- signatures
    def ensure_sig_geometry(self, sig):
        """Give a signature a size and place on the page (bottom right by default)."""
        page_w, page_h = self.canvas.page_w, self.canvas.page_h
        if not page_w or not page_h:
            return False
        pm = sig.get("pixmap")
        ratio = pm.height() / max(pm.width(), 1) if pm is not None and not pm.isNull() else 0.4
        if not sig.get("w_pts") or not sig.get("h_pts"):
            fraction = max(0.02, min(float(sig.get("scale") or 0.2), 1.0))
            sig["w_pts"] = page_w * fraction
            sig["h_pts"] = sig["w_pts"] * ratio
        if sig.get("x_pts") is None or sig.get("y_pts") is None:
            sig["x_pts"] = page_w * 0.65
            sig["y_pts"] = page_h * 0.25 + sig["h_pts"]
        return True

    def attach_signature(self, path=None):
        if not path:
            path, _ = QFileDialog.getOpenFileName(
                self, "Add a signature or logo", "",
                "Images or PDF (*.png *.jpg *.jpeg *.bmp *.gif *.webp *.pdf);;All files (*)")
        if not path:
            return
        try:
            pm = load_signature_pixmap(path)
        except Exception:
            pm = None
        if pm is None or pm.isNull():
            QMessageBox.warning(self, "Signature", "Couldn't open that file as an image.")
            return
        sig = {"path": path, "pixmap": pm, "x_pts": None, "y_pts": None, "scale": 0.2, "w_pts": None, "h_pts": None}
        self.checkpoint()
        self.signatures.append(sig)
        self.ensure_sig_geometry(sig)
        self._rebuild_sig_chips()
        if self.canvas.has_page():
            self.canvas.select(("sig", sig))
            self.canvas.setFocus()
        self._after_change()
        self._queue_save()

    def remove_signature(self, sig):
        self.checkpoint()
        if self.canvas.selected and self.canvas.selected[1] is sig:
            self.canvas.select(None)
        self.signatures = [s for s in self.signatures if s is not sig]
        self._rebuild_sig_chips()
        self.canvas.update()
        self._after_change()
        self._queue_save()

    def _rebuild_sig_chips(self):
        for chip in self._sig_chips:
            chip.setParent(None)
            chip.deleteLater()
        self._sig_chips = []
        for sig in self.signatures:
            chip = SignatureChip(sig)
            chip.clicked.connect(lambda s=sig: self._select_signature(s))
            chip.remove_clicked.connect(lambda s=sig: self.remove_signature(s))
            self.sig_list.addWidget(chip)
            chip.show()
            self._sig_chips.append(chip)
        self.sig_empty.setVisible(not self.signatures)
        self._refresh_row_selection()

    def _select_signature(self, sig):
        self.close_popover()
        if self.canvas.has_page():
            self.canvas.select(("sig", sig))
            self.canvas.setFocus()

    def _on_canvas_selection(self):
        sel = self.canvas.selected
        if sel and sel[0] in ("text", "photo") and self.popover.isVisible() and self.popover.layer is not sel[1]:
            self.open_popover(sel[1])
        elif sel and sel[0] == "sig":
            self.close_popover()
        self._refresh_row_selection()

    # ------------------------------------------------------------ preview
    def _render_page(self):
        doc = self._template_doc
        if doc is None:
            return
        try:
            page = doc.load_page(0)
            dpr = max(1.0, float(self.canvas.devicePixelRatioF()))
            longest = max(float(page.rect.width), float(page.rect.height), 1.0)
            scale = min(self.canvas.zoom * dpr, 9000.0 / longest)
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            image = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
            self.canvas.set_page(QPixmap.fromImage(image), float(page.rect.width), float(page.rect.height))
        except Exception as exc:
            self._set_status(f"Couldn't draw the template: {exc}", "error")

    def set_zoom(self, zoom, anchor=None):
        if not self.canvas.page_w:
            return
        zoom = max(0.15, min(4.0, zoom))
        self._fit_mode = False
        hbar = self.preview_scroll.horizontalScrollBar()
        vbar = self.preview_scroll.verticalScrollBar()
        viewport = self.preview_scroll.viewport()
        if anchor is None:
            anchor = QPointF(hbar.value() + viewport.width() / 2.0, vbar.value() + viewport.height() / 2.0)
        in_view = anchor - QPointF(hbar.value(), vbar.value())
        old_rect, old_zoom = self.canvas.page_rect(), self.canvas.zoom
        page_pt = ((anchor.x() - old_rect.left()) / old_zoom, (anchor.y() - old_rect.top()) / old_zoom)
        self.canvas.set_zoom(zoom)
        size = self.canvas.content_size()
        self.canvas.resize(max(viewport.width(), size.width()), max(viewport.height(), size.height()))
        new_rect = self.canvas.page_rect()
        hbar.setValue(int(round(new_rect.left() + page_pt[0] * zoom - in_view.x())))
        vbar.setValue(int(round(new_rect.top() + page_pt[1] * zoom - in_view.y())))
        self._update_zoom_label()
        self._render_timer.start(90)
        QTimer.singleShot(0, self._position_overlays)

    def zoom_by(self, factor, anchor=None):
        self.set_zoom(self.canvas.zoom * factor, anchor)

    def on_zoom_in(self):
        self.zoom_by(1.2)

    def on_zoom_out(self):
        self.zoom_by(1 / 1.2)

    def zoom_fit(self):
        if not self.canvas.page_w:
            return
        self._fit_mode = True
        viewport = self.preview_scroll.viewport()
        margin = self.canvas.MARGIN
        zoom = min((viewport.width() - 2 * margin) / self.canvas.page_w,
                   (viewport.height() - 2 * margin) / self.canvas.page_h)
        self.canvas.set_zoom(max(0.15, min(4.0, zoom)))
        self._render_page()
        self._update_zoom_label()
        QTimer.singleShot(0, self._position_overlays)

    def pan_preview(self, delta):
        hbar = self.preview_scroll.horizontalScrollBar()
        vbar = self.preview_scroll.verticalScrollBar()
        hbar.setValue(int(hbar.value() - delta.x()))
        vbar.setValue(int(vbar.value() - delta.y()))

    def on_prev_preview(self):
        if self.preview_index > 0:
            self.preview_index -= 1
            self._after_record_change()

    def on_next_preview(self):
        if self.preview_index < len(self.records) - 1:
            self.preview_index += 1
            self._after_record_change()

    def _after_record_change(self):
        self.canvas.update()
        self._refresh_layer_rows()
        self._update_nav()
        if self.popover.isVisible() and self.popover.layer is not None:
            self.popover.subtitle.setText(self.layer_summary(self.popover.layer, self.current_record()))

    # --------------------------------------------------------- generation
    def _validate(self):
        problems = []
        if not self.names_file_path or not os.path.exists(self.names_file_path):
            self.names_row.set_error(True)
            problems.append("Choose the spreadsheet with the names.")
        if not self.template_pdf_path or not os.path.exists(self.template_pdf_path):
            self.template_row.set_error(True)
            problems.append("Choose the certificate template (a PDF).")
        if not self.output_folder_path or not os.path.isdir(self.output_folder_path):
            self.output_row.set_error(True)
            problems.append("Choose where to save the certificates.")
        if not self.layers:
            problems.append("Add at least one column to the certificate.")
        elif any(not self.layer_font_path(l) for l in self.text_layers()):
            self.font_row.set_error(True, "Needed for the text")
            problems.append("Choose a font for the text.")
        if self.sheet_headers and self.layers and not self.records:
            problems.append(f"Column '{self.key_column()}' has no rows to print.")
        return problems

    def generate_certificates(self):
        if self.generator_thread is not None and self.generator_thread.isRunning():
            return
        self.close_popover()
        problems = self._validate()
        if problems:
            self._set_status(problems[0], "error")
            return
        layers = []
        for layer in self.layers:
            if is_photo(layer):
                ensure_photo_box(layer, self.canvas.page_w, self.canvas.page_h)
            else:
                ensure_layer_box(layer, self.canvas.page_w)
            spec = {key: layer.get(key) for key in LAYER_KEYS}
            spec["font"] = self.layer_font_path(layer)
            spec["qt_family"] = self.qt_family_for(layer)
            layers.append(spec)
        signatures = []
        for sig in self.signatures:
            if sig.get("path") and os.path.exists(sig["path"]) and self.ensure_sig_geometry(sig):
                signatures.append({k: sig.get(k) for k in ("path", "x_pts", "y_pts", "w_pts", "h_pts")})
        self.generator_thread = CertificateGeneratorThread(
            self.names_file_path, self.template_pdf_path, self.output_folder_path,
            layers, self.key_column(), signatures, self.sheet_name)
        self.generator_thread.progress_updated.connect(self.progress_bar.setValue)
        self.generator_thread.status_updated.connect(lambda text: self._set_status(text))
        self.generator_thread.completed.connect(self._on_generation_done)
        self.generator_thread.error_occurred.connect(self._on_generation_error)
        self.generate_btn.setEnabled(False)
        self.generate_btn.setText("Generating…")
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(True)
        self._set_status("Starting…")
        self.generator_thread.start()

    def _reset_generate_ui(self):
        self.generate_btn.setEnabled(True)
        self.generate_btn.setText(GENERATE_LABEL)
        self.progress_bar.setVisible(False)

    def _on_generation_done(self, folder, total, missing=None):
        self._reset_generate_ui()
        plural = "s" if total != 1 else ""
        where = os.path.basename(folder.rstrip("/\\")) or folder
        missing = list(dict.fromkeys(missing or []))
        note = f" {len(missing)} had no picture." if missing else ""
        self._set_status(f"Saved {total} certificate{plural} to {where}.{note}", "ok")
        box = QMessageBox(self)
        box.setWindowTitle("Done")
        box.setIcon(QMessageBox.Information)
        text = f"{total} certificate{plural} saved."
        if missing:
            shown = ", ".join(missing[:5]) + (f" and {len(missing) - 5} more" if len(missing) > 5 else "")
            text += f"\n\n{len(missing)} had no picture, so their photo space is empty: {shown}."
        box.setText(text)
        open_btn = box.addButton("Open folder", QMessageBox.AcceptRole)
        box.addButton("Close", QMessageBox.RejectRole)
        box.exec()
        if box.clickedButton() is open_btn:
            self.open_output_folder()

    def _on_generation_error(self, message):
        self._reset_generate_ui()
        self._set_status(f"Couldn't finish: {message}", "error")
        QMessageBox.critical(self, "Error", message)

    def open_output_folder(self):
        if not self.output_folder_path or not os.path.isdir(self.output_folder_path):
            QMessageBox.information(self, "Open folder", "Choose an output folder first.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.output_folder_path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", self.output_folder_path])
            else:
                subprocess.Popen(["xdg-open", self.output_folder_path])
        except Exception as exc:
            QMessageBox.critical(self, "Error", f"Couldn't open the folder: {exc}")

    # -------------------------------------------------------- status bits
    def _set_status(self, text, state=""):
        self.status_label.setText(text)
        set_prop(self.status_label, "state", state)

    def _after_change(self):
        """Refresh everything that depends on the files, fields and rows."""
        self.sig_card.count.setText(str(len(self.signatures)) if self.signatures else "")
        if self.font_path:
            self.font_row.set_error(False)
        self._update_overlays()
        self.canvas.update()
        if self.generator_thread is not None and self.generator_thread.isRunning():
            return
        if not self.names_file_path:
            self._set_status("Start by choosing a spreadsheet and a template.")
        elif not self.template_pdf_path:
            self._set_status("Now choose the certificate template.")
        elif not self.layers:
            self._set_status("Add a column to place it on the certificate.")
        elif not self.font_path and not all(l.get("font") for l in self.text_layers()):
            self._set_status("Choose a font for the text.")
        elif not self.output_folder_path:
            self._set_status("Choose where to save the certificates.")
        else:
            n = len(self.records)
            self._set_status(f"{n} certificate{'s' if n != 1 else ''} ready.")

    # ------------------------------------------------------------ session
    def _queue_save(self):
        self._save_timer.start()

    def _load_session_data(self):
        """Load saved paths and fields. Sessions from v3.1 (one name field) are upgraded."""
        try:
            data = load_session_data()
            if not isinstance(data, dict):
                return

            def existing(path):
                return path if isinstance(path, str) and path and os.path.exists(path) else ""

            self.names_file_path = existing(data.get("names_file_path"))
            self.template_pdf_path = existing(data.get("template_pdf_path"))
            out = data.get("output_folder_path")
            self.output_folder_path = out if isinstance(out, str) and out and os.path.isdir(out) else ""
            self.font_path = existing(data.get("font_path"))

            layers = [layer for layer in (sanitize_layer(d) for d in (data.get("layers") or [])) if layer]
            legacy_column = data.get("name_column")
            if not layers and "layers" not in data and isinstance(legacy_column, str) and legacy_column:
                legacy = new_layer(legacy_column, "name")
                try:
                    legacy["size"] = int(max(4, min(400, int(data.get("font_size", 30)))))
                    legacy["y"] = float(data.get("y_position", 300))
                    legacy["x"] = None if data.get("x_position") is None else float(data["x_position"])
                except (TypeError, ValueError):
                    pass
                colour = data.get("text_color")
                if isinstance(colour, str) and QColor(colour).isValid():
                    legacy["color"] = QColor(colour).name().upper()
                layers = [legacy]
                self.file_name_column = legacy_column
            self.layers = layers
            sheet = data.get("sheet_name")
            self.sheet_name = sheet if isinstance(sheet, str) and sheet else None
            name_by = data.get("file_name_column")
            if isinstance(name_by, str) and name_by:
                self.file_name_column = name_by

            for item in data.get("signatures") or []:
                path = existing((item or {}).get("path"))
                if not path:
                    continue
                try:
                    pm = load_signature_pixmap(path)
                except Exception:
                    continue
                if pm.isNull():
                    continue

                def number(key):
                    try:
                        return None if item.get(key) is None else float(item[key])
                    except (TypeError, ValueError):
                        return None

                self.signatures.append({"path": path, "pixmap": pm, "x_pts": number("x_pts"), "y_pts": number("y_pts"),
                                        "scale": number("scale") or 0.2, "w_pts": number("w_pts"), "h_pts": number("h_pts")})
        except Exception:
            pass

    def _save_session_data(self):
        try:
            save_session_data({
                "names_file_path": self.names_file_path,
                "template_pdf_path": self.template_pdf_path,
                "output_folder_path": self.output_folder_path,
                "font_path": self.font_path,
                "layers": [{key: layer.get(key) for key in LAYER_KEYS} for layer in self.layers],
                "file_name_column": self.file_name_column,
                "sheet_name": self.sheet_name,
                "signatures": [{key: sig.get(key) for key in ("path", "x_pts", "y_pts", "scale", "w_pts", "h_pts")}
                               for sig in self.signatures],
            })
        except Exception:
            pass

    def _restore_session_ui(self):
        try:
            if self.font_path:
                self.font_row.set_file(self.qt_family(self.font_path) or os.path.basename(self.font_path),
                                       "Default font for all text")
            if self.output_folder_path:
                self.output_row.set_file(os.path.basename(self.output_folder_path.rstrip("/\\")) or self.output_folder_path,
                                         self.output_folder_path)
            self._load_sheet()
            self._rebuild_sig_chips()
            if self.template_pdf_path:
                self.set_template(self.template_pdf_path, initial=True)
            self._after_change()
        except Exception as exc:
            self._set_status(f"Couldn't restore the last session: {exc}", "error")

    # ------------------------------------------------------------- events
    def _inside_popover_zone(self, widget):
        while widget is not None:
            if widget is self.popover or widget is self.canvas or isinstance(widget, (LayerRow, FloatPill)):
                return True
            widget = widget.parentWidget()
        return False

    def eventFilter(self, obj, event):
        etype = event.type()
        if etype == QEvent.MouseButtonPress:
            popover = getattr(self, "popover", None)
            if (popover is not None and popover.isVisible() and isinstance(obj, QWidget)
                    and obj.window() is self and not self._inside_popover_zone(obj)):
                self.close_popover()
        elif etype == QEvent.Resize and obj is getattr(self, "stage_view", None):
            QTimer.singleShot(0, self._position_overlays)
            if self._fit_mode and self.canvas.page_w:
                self._refit_timer.start()
        return False

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if getattr(self, "popover", None) is not None and self.popover.isVisible():
            QTimer.singleShot(0, self._position_popover)

    def closeEvent(self, event):
        if self._save_timer.isActive():
            self._save_timer.stop()
            self._save_session_data()
        super().closeEvent(event)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            exts = SHEET_EXTS + FONT_EXTS + IMAGE_EXTS + (".pdf",)
            if any(u.isLocalFile() and os.path.splitext(u.toLocalFile())[1].lower() in exts
                   for u in event.mimeData().urls()):
                event.acceptProposedAction()
                return
        event.ignore()

    def dropEvent(self, event):
        target = self.childAt(event.position().toPoint())
        onto_signatures = target is not None and (target is self.sig_card or self.sig_card.isAncestorOf(target))
        for url in event.mimeData().urls():
            if not url.isLocalFile():
                continue
            path = url.toLocalFile()
            ext = os.path.splitext(path)[1].lower()
            if ext in SHEET_EXTS:
                self.set_names_file(path)
            elif ext in FONT_EXTS:
                self.set_default_font(path)
            elif ext in IMAGE_EXTS or (ext == ".pdf" and onto_signatures):
                self.attach_signature(path)
            elif ext == ".pdf":
                self.set_template(path)
        event.acceptProposedAction()


def main():
    status("Opening Certificate Generator...")
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    try:
        app.styleHints().setColorScheme(Qt.ColorScheme.Dark)
    except Exception:
        pass
    app.setPalette(theme_palette())
    try:
        ui_font = QFont()
        ui_font.setFamilies(["Segoe UI Variable Text", "Segoe UI", "Inter", "Helvetica Neue", "Arial"])
        ui_font.setPixelSize(13)
        app.setFont(ui_font)
    except Exception:
        pass

    # Set application properties
    app.setApplicationName("Certificate Generator")
    try:
        app.setApplicationVersion(APP_VERSION)
    except Exception:
        app.setApplicationVersion("3.0")
    app.setOrganizationName("Certificate Tools")

    window = CertificateGeneratorApp()
    window.show()

    # Run only the interactive updater shortly after UI shows
    try:
        QTimer.singleShot(200, lambda: check_for_updates_on_startup(window))
    except Exception:
        pass

    # Print on exit
    try:
        app.aboutToQuit.connect(_print_exit_and_wait)
    except Exception:
        pass

    code = app.exec()
    if _RESTART_AFTER_QUIT:
        restart_app()
    sys.exit(code)


if __name__ == "__main__":
    main()

from __future__ import annotations

import hashlib
import os
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
VENV_DIR = APP_DIR / ".venv"
REQUIREMENTS = APP_DIR / "requirements.txt"
MARKER = VENV_DIR / ".pdf_figure_excel_requirements_hash"
HOST = "127.0.0.1"
PORT = 8765
APP_VERSION = "1.0.1"


def python_in_venv() -> Path:
    return VENV_DIR / ("Scripts/python.exe" if os.name == "nt" else "bin/python")


def run(command: list[str], label: str) -> None:
    print(label)
    result = subprocess.run(command, cwd=APP_DIR)
    if result.returncode:
        raise RuntimeError(f"{label} failed (exit code {result.returncode}).")


def prepare_environment() -> Path:
    if sys.version_info < (3, 10):
        raise RuntimeError("Python 3.10 or newer is required for this source launcher.")
    vpy = python_in_venv()
    if not vpy.exists():
        run([sys.executable, "-m", "venv", str(VENV_DIR)], "Creating private Python environment…")
    digest = hashlib.sha256(REQUIREMENTS.read_bytes()).hexdigest()
    old = MARKER.read_text(encoding="utf-8").strip() if MARKER.exists() else ""
    if old != digest:
        run([str(vpy), "-m", "pip", "install", "--upgrade", "pip"], "Preparing pip…")
        run([str(vpy), "-m", "pip", "install", "-r", str(REQUIREMENTS)], "Installing application libraries…")
        MARKER.write_text(digest, encoding="utf-8")
    else:
        print("Application libraries are already installed.")
    return vpy


def health_ok() -> bool:
    try:
        with urllib.request.urlopen(f"http://{HOST}:{PORT}/api/health", timeout=0.7) as response:
            import json
            data = json.loads(response.read().decode("utf-8"))
            return response.status == 200 and data.get("service") == "PDF Figure Tag to Excel" and data.get("version") == APP_VERSION
    except (OSError, ValueError, urllib.error.URLError):
        return False


def main() -> int:
    print("=" * 54)
    print("       PDF FIGURE TAG TO EXCEL")
    print("=" * 54)
    print("Starting local application…\n")
    server = None
    try:
        vpy = prepare_environment()
        if health_ok():
            print(f"Application is already running at http://{HOST}:{PORT}")
            webbrowser.open(f"http://{HOST}:{PORT}")
            return 0

        server = subprocess.Popen(
            [str(vpy), "-m", "uvicorn", "backend.main:app", "--host", HOST, "--port", str(PORT)],
            cwd=APP_DIR,
        )
        deadline = time.monotonic() + 60
        while time.monotonic() < deadline:
            if server.poll() is not None:
                raise RuntimeError("The web server stopped during startup. Check the messages above.")
            if health_ok():
                break
            time.sleep(0.4)
        else:
            raise RuntimeError("The web server did not become ready within 60 seconds.")

        url = f"http://{HOST}:{PORT}"
        print(f"Application ready: {url}")
        print("Keep this window open while using the application.")
        print("Press Ctrl+C to stop it.\n")
        webbrowser.open(url)
        server.wait()
        return int(server.returncode or 0)
    except KeyboardInterrupt:
        print("\nStopping application…")
        return 0
    except Exception as exc:
        print(f"\nERROR: {exc}")
        return 1
    finally:
        if server is not None and server.poll() is None:
            server.terminate()
            try:
                server.wait(timeout=8)
            except subprocess.TimeoutExpired:
                server.kill()


if __name__ == "__main__":
    raise SystemExit(main())

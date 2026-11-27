"""PyInstaller entry point for the Windows desktop build."""
from __future__ import annotations

import socket
import threading
import time
import urllib.error
import urllib.request
import webbrowser

import uvicorn
from backend.main import app

HOST = "127.0.0.1"
PORT_START = 8765
PORT_END = 8775
APP_VERSION = "1.0.1"


def app_running(port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://{HOST}:{port}/api/health", timeout=0.6) as response:
            import json
            data = json.loads(response.read().decode("utf-8"))
            return response.status == 200 and data.get("service") == "PDF Figure Tag to Excel" and data.get("version") == APP_VERSION
    except (OSError, ValueError, urllib.error.URLError):
        return False


def port_free(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        try:
            sock.bind((HOST, port))
            return True
        except OSError:
            return False


def main() -> None:
    port = None
    for candidate in range(PORT_START, PORT_END + 1):
        if app_running(candidate):
            webbrowser.open(f"http://{HOST}:{candidate}")
            return
        if port_free(candidate):
            port = candidate
            break
    if port is None:
        raise RuntimeError("No free local port is available between 8765 and 8775.")

    server = uvicorn.Server(uvicorn.Config(app, host=HOST, port=port, log_level="info", access_log=False))

    def open_when_ready() -> None:
        deadline = time.monotonic() + 60
        while time.monotonic() < deadline and not server.should_exit:
            if app_running(port):
                webbrowser.open(f"http://{HOST}:{port}")
                return
            time.sleep(0.4)
        if not server.should_exit:
            print("The local web application did not become ready.")

    threading.Thread(target=open_when_ready, daemon=True).start()
    print("PDF Figure Tag to Excel is running locally. Keep this window open; Ctrl+C stops it.")
    try:
        server.run()
    except KeyboardInterrupt:
        server.should_exit = True


if __name__ == "__main__":
    main()

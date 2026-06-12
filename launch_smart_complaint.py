"""Desktop launcher for the Smart Complaint Structuring System."""

from __future__ import annotations

import ctypes
import os
import socket
import threading
import time
from pathlib import Path
import sys
from urllib.error import URLError
from urllib.request import urlopen
import webbrowser

from streamlit.web import bootstrap

FIXED_PORT = 8501
STARTUP_TIMEOUT_SECONDS = 45
STARTUP_POLL_SECONDS = 0.5


def get_base_dir() -> Path:
    return Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent


def find_app_path() -> Path:
    base_dir = get_base_dir()
    candidate_paths = [
        base_dir / "app.py",
        base_dir / "_internal" / "app.py",
    ]
    for app_path in candidate_paths:
        if app_path.exists():
            return app_path
    raise FileNotFoundError(
        "Could not find app.py in the launcher folder or its _internal subfolder."
    )


def show_message(title: str, message: str, icon: int = 0x40) -> None:
    try:
        ctypes.windll.user32.MessageBoxW(None, message, title, icon)
    except Exception:
        pass


def is_port_available(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            sock.bind(("127.0.0.1", port))
        except OSError:
            return False
    return True


def is_streamlit_server(url: str) -> bool:
    health_url = f"{url}/_stcore/health"
    try:
        with urlopen(health_url, timeout=2) as response:
            body = response.read(256).decode("utf-8", errors="ignore").strip().lower()
            return body == "ok"
    except (URLError, TimeoutError, OSError, ValueError):
        return False


def open_browser(url: str) -> None:
    try:
        if os.name == "nt":
            os.startfile(url)  # type: ignore[attr-defined]
            return
    except Exception:
        pass
    try:
        webbrowser.open_new(url)
    except Exception:
        pass


def wait_for_streamlit(url: str, timeout_seconds: int = STARTUP_TIMEOUT_SECONDS) -> bool:
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        if is_streamlit_server(url):
            return True
        time.sleep(STARTUP_POLL_SECONDS)
    return False


def launch_when_ready(url: str) -> None:
    if wait_for_streamlit(url):
        open_browser(url)
        show_message(
            "Smart Complaint Structuring System",
            "The app is ready.\n\n"
            "If your browser opens the wrong page, use this exact address:\n"
            f"{url}",
        )
        return
    show_message(
        "Smart Complaint Structuring System",
        "The app took too long to start.\n\n"
        "Please try this address in your browser:\n"
        f"{url}",
        0x30,
    )


def main() -> None:
    app_path = find_app_path()
    port = FIXED_PORT
    url = f"http://127.0.0.1:{port}"

    if not is_port_available(port):
        if is_streamlit_server(url):
            open_browser(url)
            show_message(
                "Smart Complaint Structuring System",
                f"The app is already running.\n\nOpen this address if needed:\n{url}",
            )
            return
        show_message(
            "Smart Complaint Structuring System",
            f"Port {port} is already being used by another app.\n\n"
            f"Please close that app and launch again.\n\nExpected URL:\n{url}",
            0x10,
        )
        return

    threading.Thread(target=launch_when_ready, args=(url,), daemon=True).start()

    bootstrap.run(
        str(app_path),
        False,
        [],
        {
            "server.headless": True,
            "server.address": "127.0.0.1",
            "server.port": port,
            "server.runOnSave": False,
            "browser.gatherUsageStats": False,
            "global.developmentMode": False,
        },
    )


if __name__ == "__main__":
    main()

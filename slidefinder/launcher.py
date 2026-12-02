"""Desktop-shortcut entry point: make sure the local server is up, then open the app window."""
import os
import subprocess
import sys
import time
import urllib.request
import webbrowser

from . import config

if sys.stdout is None or sys.stderr is None:  # running under pythonw.exe (no console)
    sys.stdout = sys.stderr = open(os.devnull, "w")


def alive(port):
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/ping", timeout=1.5) as r:
            return r.read().decode() == "slidefinder"
    except Exception:
        return False


def start_server():
    exe = sys.executable
    if config.IS_WINDOWS and exe.lower().endswith("python.exe"):
        w = exe[:-10] + "pythonw.exe"
        if os.path.exists(w):
            exe = w
    kw = {"cwd": os.path.dirname(os.path.dirname(os.path.abspath(__file__)))}
    if config.IS_WINDOWS:
        kw["creationflags"] = 0x00000008 | 0x00000200 | 0x08000000  # detached, new group, no window
    subprocess.Popen([exe, "-m", "slidefinder.server"], **kw)


def open_window(url):
    if config.IS_WINDOWS:
        for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles"), os.environ.get("LOCALAPPDATA")):
            if not base:
                continue
            edge = os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe")
            if os.path.exists(edge):
                subprocess.Popen([edge, f"--app={url}", "--window-size=1400,900"])
                return
    webbrowser.open(url)


def main():
    port = config.load()["port"]
    if not alive(port):
        start_server()
        for _ in range(60):
            time.sleep(0.5)
            if alive(port):
                break
    open_window(f"http://127.0.0.1:{port}/")


if __name__ == "__main__":
    main()

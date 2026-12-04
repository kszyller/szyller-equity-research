"""Starts the Streamlit app, waits until it is really up, then opens the browser.
Everything the server prints is also saved to Szyller_App_Log.txt (main folder) for troubleshooting."""
import socket
import subprocess
import sys
import threading
import time
import urllib.request
import webbrowser
from pathlib import Path

APP = Path(__file__).resolve().parent
LOG = APP.parent / "Szyller_App_Log.txt"


def free_port(start=8501):
    for p in range(start, start + 20):
        with socket.socket() as s:
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    return start


def main():
    port = free_port()
    url = f"http://localhost:{port}"
    cmd = [sys.executable, "-m", "streamlit", "run", str(APP / "szyller_app.py"), "--server.port", str(port),
           "--server.address", "localhost", "--server.headless", "true", "--server.fileWatcherType", "none",
           "--browser.gatherUsageStats", "false", "--global.developmentMode", "false"]
    log = open(LOG, "w", encoding="utf-8", buffering=1)
    log.write(f"Python {sys.version}\nCommand: {' '.join(cmd)}\n\n")
    proc = subprocess.Popen(cmd, cwd=APP, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                            encoding="utf-8", errors="replace", bufsize=1)

    def tee():
        for line in proc.stdout:
            sys.stdout.write(line)
            log.write(line)
    threading.Thread(target=tee, daemon=True).start()

    for _ in range(120):  # wait up to 60 s for the server to answer
        if proc.poll() is not None:
            break
        try:
            if urllib.request.urlopen(url + "/_stcore/health", timeout=1).read().strip() == b"ok":
                print(f"\n  The app is running at {url}  (opening your browser)\n  Keep this window open while you use it.\n")
                webbrowser.open(url)
                break
        except Exception:
            time.sleep(0.5)
    code = proc.wait()
    time.sleep(0.5)
    log.write(f"\nServer stopped with exit code {code}\n")
    print(f"\nThe app stopped (exit code {code}). Details are in {LOG}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        pass

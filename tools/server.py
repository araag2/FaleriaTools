"""
Local server for the FaleriaTools editor (tools/editor/). Python standard library only.

It serves the repository to this computer only (127.0.0.1) and can write only the custom books, their pictures and
faleria-config.json. Every write needs the key made at launch, which other web pages can't read, and must name the version
of the file it started from (If-Match), so a file that changed in the meantime is never overwritten.
It stops by itself shortly after the last editor window closes.

    python tools/server.py [--tab sources] [--no-window] [--port N] [--books FOLDER]
"""
import argparse
import ctypes
import hashlib
import json
import os
import re
import secrets
import subprocess
import sys
import threading
import time
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlsplit

REPO = Path(__file__).resolve().parent.parent
APP = "faleria-editor"
PORT = 5051
MAX_BYTES = 32 * 1024 * 1024
START_GRACE, STOP_GRACE = 90, 6  # seconds without a window before stopping: at first, and after one closed

BOOK = re.compile(r"homebrew/[A-Za-z0-9][A-Za-z0-9_-]*\.json")
PICTURE = re.compile(r"homebrew/images/[A-Za-z0-9][A-Za-z0-9_.-]*\.(png|jpe?g|webp|gif|svg)")
CONFIG = "faleria-config.json"

# Python asks the Windows registry for these, which often has .js wrong
MIME = {".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8",
        ".json": "application/json; charset=utf-8", ".svg": "image/svg+xml", ".png": "image/png", ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg", ".webp": "image/webp", ".gif": "image/gif", ".ico": "image/x-icon", ".woff": "font/woff",
        ".woff2": "font/woff2", ".ttf": "font/ttf", ".otf": "font/otf", ".webmanifest": "application/manifest+json"}


def is_writable(path):
    return path == CONFIG or bool(BOOK.fullmatch(path) or PICTURE.fullmatch(path))


def version_of(data):
    return f'"{hashlib.sha256(data).hexdigest()[:32]}"'


class Server(ThreadingHTTPServer):
    daemon_threads = True
    request_queue_size = 128  # a page asks for dozens of files at once
    allow_reuse_address = os.name != "nt"  # on Windows it would let two programs use one port

    def __init__(self, port, books):
        super().__init__(("127.0.0.1", port), Handler)
        self.books = books
        self.key = secrets.token_urlsafe(24)
        self.write_lock = threading.Lock()
        self.windows = 0
        self.idle_until = time.monotonic() + START_GRACE

    def file_of(self, path):
        """The file behind a URL path. Books, pictures and the config come from the books folder, the rest from the repository."""
        root = self.books if path == CONFIG or path.startswith("homebrew/") else REPO
        file = (root / path).resolve()
        if file != root and root not in file.parents:
            return None
        hidden = any(part.startswith(".") for part in file.relative_to(root).parts)  # .git and the like
        return None if hidden else file

    def stop_when_idle(self):
        while self.windows > 0 or time.monotonic() < self.idle_until:
            time.sleep(0.5)
        self.shutdown()


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    disable_nagle_algorithm = True

    def log_message(self, *_):
        pass

    def reply(self, status, body=b"", mime="application/json; charset=utf-8", **headers):
        if isinstance(body, (dict, list)):
            body = json.dumps(body).encode()
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-cache")
        self.send_header("X-Content-Type-Options", "nosniff")
        for name, value in headers.items():
            self.send_header(name, value)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def refuse(self, status, message):
        self.close_connection = True  # the request's body may not have been read
        self.reply(status, {"error": message}, Connection="close")

    def path_or_refuse(self):
        """The URL's path, or None if the request didn't come from this computer's own page (a page using a name that points here)."""
        port = self.server.server_address[1]
        if self.headers.get("Host") not in (f"127.0.0.1:{port}", f"localhost:{port}"):
            self.refuse(403, "Wrong host.")
            return None
        return unquote(urlsplit(self.path).path).lstrip("/")

    # --- Reading ---

    def do_GET(self):
        path = self.path_or_refuse()
        if path is None:
            return
        if path == "api/session":
            self.reply(200, {"app": APP, "key": self.server.key, "repo": str(REPO), "books": str(self.server.books)})
        elif path == "api/alive":
            self.stay_open()
        else:
            self.send_file(path)

    do_HEAD = do_GET

    def send_file(self, path):
        file = self.server.file_of(path)
        if file and file.is_dir():
            file = file / "index.html"
        if not file or not file.is_file():
            return self.refuse(404, "Not found.")
        if is_writable(path):
            data = file.read_bytes()
            version = version_of(data)
        else:  # large official files: the date and size are enough to notice a change
            stat = file.stat()
            data, version = None, f'"{stat.st_mtime_ns:x}-{stat.st_size:x}"'
        if self.headers.get("If-None-Match") == version:
            return self.reply(304, ETag=version)
        self.reply(200, file.read_bytes() if data is None else data, MIME.get(file.suffix.lower(), "application/octet-stream"), ETag=version)

    def stay_open(self):
        """An open connection per window, so the server knows when the last one closes."""
        server = self.server
        with server.write_lock:
            server.windows += 1
        self.close_connection = True
        try:
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Connection", "close")
            self.end_headers()
            while True:
                self.wfile.write(b":\n\n")
                self.wfile.flush()
                time.sleep(1.5)
        except OSError:
            pass
        finally:
            with server.write_lock:
                server.windows -= 1
                server.idle_until = time.monotonic() + STOP_GRACE

    # --- Writing ---

    def may_write(self, path, allowed):
        if not secrets.compare_digest(self.headers.get("X-Key", "").encode(), self.server.key.encode()):
            self.refuse(403, "Wrong key.")
        elif not allowed or not self.server.file_of(path):
            self.refuse(403, "This file can't be changed from here.")
        else:
            return True
        return False

    def is_current(self, file):
        """True if the file is still the version the change started from (If-Match), or doesn't exist yet (If-None-Match: *)."""
        now = version_of(file.read_bytes()) if file.is_file() else None
        if self.headers.get("If-None-Match") == "*":
            return now is None
        return now is not None and self.headers.get("If-Match") == now

    def do_PUT(self):
        path = self.path_or_refuse()
        if path is None or not self.may_write(path, is_writable(path)):
            return
        length = self.headers.get("Content-Length", "")
        if not length.isdigit() or int(length) > MAX_BYTES:
            return self.refuse(413, "The file is too large.")
        data = self.rfile.read(int(length))
        if path.endswith(".json"):
            try:
                json.loads(data)
            except ValueError:
                return self.refuse(400, "Not valid JSON.")
        file = self.server.file_of(path)
        with self.server.write_lock:
            already = file.is_file() and file.read_bytes() == data
            if not already:
                if not self.is_current(file):
                    return self.refuse(412, "The file changed since it was read.")
                file.parent.mkdir(parents=True, exist_ok=True)
                temp = file.with_name(file.name + ".tmp")
                temp.write_bytes(data)
                os.replace(temp, file)
        self.reply(200, {}, ETag=version_of(data))

    def do_DELETE(self):
        path = self.path_or_refuse()
        if path is None or not self.may_write(path, bool(BOOK.fullmatch(path)) and path != "homebrew/index.json"):
            return
        file = self.server.file_of(path)
        with self.server.write_lock:
            if not self.is_current(file):
                return self.refuse(412, "The file changed since it was read.")
            file.unlink()
        self.reply(200, {})


def open_window(url):
    """Open the editor in a window of its own (Edge or Chrome), else in a tab of the default browser."""
    folders = [os.environ.get(v) for v in ("ProgramFiles(x86)", "ProgramFiles", "LocalAppData")]
    for exe in ("Microsoft/Edge/Application/msedge.exe", "Google/Chrome/Application/chrome.exe"):
        for folder in filter(None, folders):
            if (path := Path(folder) / exe).is_file():
                subprocess.Popen([str(path), f"--app={url}", "--window-size=1500,950"])
                return
    webbrowser.open(url)


def is_running(port, books):
    """True if this repository's editor already runs on that port."""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/session", timeout=1) as res:
            info = json.load(res)
        return (info.get("app"), info.get("repo"), info.get("books")) == (APP, str(REPO), str(books))
    except (OSError, ValueError, AttributeError):
        return False


def main():
    parser = argparse.ArgumentParser(description="FaleriaTools editor")
    parser.add_argument("--tab", default="", help="the tab to open: books, official or sources")
    parser.add_argument("--port", type=int, default=PORT, help=f"default {PORT}; 0 picks a free one")
    parser.add_argument("--no-window", action="store_true", help="only run the server")
    parser.add_argument("--books", type=Path, default=REPO, help="folder with homebrew/ and faleria-config.json (default: this repository)")
    args = parser.parse_args()
    books = args.books.resolve()

    def url(port):
        return f"http://127.0.0.1:{port}/tools/editor/" + (f"#{args.tab}" if args.tab else "")

    try:
        server = Server(args.port, books)
    except OSError:  # the port is in use: by this editor, or by another program
        if is_running(args.port, books):
            if not args.no_window:
                open_window(url(args.port))
            return
        server = Server(0, books)
    port = server.server_address[1]
    if sys.stdout:  # None when started without a console (pyw)
        print(url(port), flush=True)
    if not args.no_window:
        open_window(url(port))
        threading.Thread(target=server.stop_when_idle, daemon=True).start()
    server.serve_forever()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        if sys.stderr or os.name != "nt":
            raise
        # Started with a double click, so there is no other place to say it
        ctypes.windll.user32.MessageBoxW(None, f"The editor can't start: {e}", "Faleria Editor", 0x10)

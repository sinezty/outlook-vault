#!/usr/bin/env python3

from __future__ import annotations

import ctypes
import datetime as dt
import http.server
import io
import json
import os
import shutil
import socketserver
import sqlite3
import subprocess
import sys
import threading
import urllib.parse
import urllib.request
import webbrowser
import winreg
import zipfile
from pathlib import Path

import pythoncom
import pywintypes
import win32api
import win32com.client
import win32con
import win32gui

import fts_indexer

WM_TRAYICON = win32con.WM_USER + 20
ID_OPEN = 1001
ID_SYNC = 1002
ID_FOLDER = 1003
ID_EXIT = 1004
DEFAULT_PORT = 18742
RUN_REG_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"
RUN_REG_NAME = "OutlookVaultUI"
TRAY_MUTEX_NAME = "Local\\OutlookVaultUI_SingleInstance"
ERROR_ALREADY_EXISTS = 183


def acquire_named_mutex(name: str):
    handle = ctypes.windll.kernel32.CreateMutexW(None, False, name)
    if not handle:
        return None, False
    already = ctypes.windll.kernel32.GetLastError() == ERROR_ALREADY_EXISTS
    if already:
        ctypes.windll.kernel32.CloseHandle(handle)
        return None, True
    return handle, False


def get_autostart_command(base_dir: Path) -> str:
    if getattr(sys, "frozen", False):
        return f'"{Path(sys.executable).resolve()}" --background'
    exe_cand = base_dir / "OutlookVaultUI.exe"
    if exe_cand.exists():
        return f'"{exe_cand.resolve()}" --background'
    return f'pythonw.exe "{Path(__file__).resolve()}" --background'


def is_autostart_enabled() -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_REG_PATH, 0, winreg.KEY_READ) as key:
            val, _ = winreg.QueryValueEx(key, RUN_REG_NAME)
            return bool(val)
    except OSError:
        return False


def set_autostart(enabled: bool, base_dir: Path) -> bool:
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_REG_PATH, 0, winreg.KEY_SET_VALUE) as key:
        if enabled:
            winreg.SetValueEx(key, RUN_REG_NAME, 0, winreg.REG_SZ, get_autostart_command(base_dir))
            return True
        try:
            winreg.DeleteValue(key, RUN_REG_NAME)
        except FileNotFoundError:
            pass
        return False


def get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def find_archive_dir(base_dir: Path) -> Path:
    for cand in (
        base_dir,
        base_dir / "attachments",
        base_dir.parent / "attachments",
    ):
        if (cand / "index.html").exists() or (cand / "arsiv.html").exists():
            return cand
    cfg_path = base_dir / "config.json"
    if cfg_path.exists():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
            out = Path(cfg.get("output_dir", "attachments"))
            if not out.is_absolute():
                out = (base_dir / out).resolve()
            if out.exists():
                return out
        except Exception:
            pass
    return base_dir / "attachments"


def find_sync_exe(base_dir: Path, archive_dir: Path) -> Path | None:
    for cand in (
        base_dir / "OutlookVaultSync.exe",
        archive_dir.parent / "OutlookVaultSync.exe",
    ):
        if cand.exists():
            return cand
    return None


def find_icon_path(base_dir: Path) -> Path | None:
    candidates: list[Path] = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "app_icon.ico")
    candidates.extend([
        base_dir / "assets" / "app_icon.ico",
        base_dir.parent / "assets" / "app_icon.ico",
    ])
    for c in candidates:
        if c.exists():
            return c
    return None


def resolve_safe_path(base_dir: Path, rel_path: str) -> Path | None:
    if not rel_path:
        return None
    norm = rel_path.replace("\\", "/").lstrip("/")
    candidate = (base_dir / norm).resolve()
    try:
        candidate.relative_to(base_dir.resolve())
    except ValueError:
        return None
    if not candidate.exists():
        return None
    return candidate


def check_existing_server(url_file: Path) -> str | None:
    if not url_file.exists():
        return None
    try:
        base_url = url_file.read_text(encoding="utf-8").strip()
        if not base_url:
            return None
        with urllib.request.urlopen(f"{base_url}/api/ping", timeout=1.0) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            if data.get("ok"):
                return base_url
    except Exception:
        pass
    return None


class ThreadingHTTPServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def make_handler(archive_dir: Path, base_dir: Path):
    base_resolved = archive_dir.resolve()

    class ArchiveHandler(http.server.SimpleHTTPRequestHandler):
        extensions_map = {
            **http.server.SimpleHTTPRequestHandler.extensions_map,
            ".webmanifest": "application/manifest+json",
            ".js": "application/javascript; charset=utf-8",
            ".svg": "image/svg+xml",
        }

        def __init__(self, *args, **kwargs):
            super().__init__(*args, directory=str(base_resolved), **kwargs)

        def log_message(self, format: str, *args) -> None:
            pass

        def _send_json(self, code: int, payload: dict) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            fts_db = base_resolved / "_index" / "fts_index.db"
            if parsed.path == "/api/ping":
                self._send_json(200, {
                    "ok": True,
                    "mode": "tray_server",
                    "base_dir": str(base_resolved),
                    "fts": fts_db.exists(),
                    "autostart": is_autostart_enabled(),
                })
                return

            if parsed.path == "/api/autostart":
                self._send_json(200, {"ok": True, "enabled": is_autostart_enabled()})
                return

            if parsed.path == "/api/fts":
                qs = urllib.parse.parse_qs(parsed.query)
                q = (qs.get("q") or [""])[0]
                try:
                    lim = min(1000, max(10, int((qs.get("limit") or ["300"])[0])))
                except Exception:
                    lim = 300
                try:
                    res = fts_indexer.search_fts(fts_db, q, limit=lim)
                    self._send_json(200, res)
                except Exception as exc:
                    self._send_json(500, {"ok": False, "error": str(exc), "md5s": [], "snippets": {}, "total": 0})
                return

            if parsed.path in ("/api/open", "/api/reveal"):
                qs = urllib.parse.parse_qs(parsed.query)
                rel = (qs.get("path") or [""])[0]
                target = resolve_safe_path(base_resolved, rel)
                if target is None:
                    self._send_json(404, {"ok": False, "error": "Dosya bulunamadı"})
                    return
                try:
                    if parsed.path == "/api/open":
                        os.startfile(str(target))
                    else:
                        subprocess.Popen(["explorer", f"/select,{target}"])
                    self._send_json(200, {"ok": True})
                except Exception as exc:
                    self._send_json(500, {"ok": False, "error": str(exc)})
                return

            if parsed.path == "/api/open-mail":
                qs = urllib.parse.parse_qs(parsed.query)
                try:
                    rec_id = int((qs.get("id") or ["0"])[0])
                except Exception:
                    rec_id = 0
                main_db = base_resolved / "_index" / "attachments_index.db"
                if rec_id <= 0 or not main_db.exists():
                    self._send_json(404, {"ok": False, "error": "Kayıt bulunamadı"})
                    return
                conn = sqlite3.connect(str(main_db))
                try:
                    row = conn.execute(
                        "SELECT store_id, entry_id FROM attachments WHERE id = ? LIMIT 1",
                        (rec_id,),
                    ).fetchone()
                finally:
                    conn.close()
                if not row or not row[1]:
                    self._send_json(404, {"ok": False, "error": "Mail kimliği bulunamadı"})
                    return
                store_id, entry_id = row[0], row[1]
                pythoncom.CoInitialize()
                try:
                    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
                    item = ns.GetItemFromID(entry_id, store_id) if store_id else ns.GetItemFromID(entry_id)
                    item.Display()
                    self._send_json(200, {"ok": True})
                except Exception:
                    self._send_json(
                        404,
                        {"ok": False, "error": "Mail Outlook Classic'te açılamadı (Outlook kapalı veya mail taşınmış/silinmiş olabilir)."},
                    )
                finally:
                    try:
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass
                return

            if parsed.path == "/api/notes":
                main_db = base_resolved / "_index" / "attachments_index.db"
                notes: dict[str, str] = {}
                if main_db.exists():
                    conn = sqlite3.connect(str(main_db))
                    try:
                        conn.execute(
                            "CREATE TABLE IF NOT EXISTS user_notes (md5 TEXT PRIMARY KEY, note TEXT, updated_at TEXT)"
                        )
                        for md5_hex, note_txt in conn.execute("SELECT md5, note FROM user_notes").fetchall():
                            if md5_hex and note_txt:
                                notes[md5_hex] = note_txt
                    finally:
                        conn.close()
                self._send_json(200, {"ok": True, "notes": notes})
                return

            if parsed.path == "/api/download":
                qs = urllib.parse.parse_qs(parsed.query)
                rel = (qs.get("path") or [""])[0]
                orig_name = Path((qs.get("name") or [""])[0]).name
                target = resolve_safe_path(base_resolved, rel)
                if target is None:
                    self._send_json(404, {"ok": False, "error": "Dosya bulunamadı"})
                    return
                dl_name = orig_name or target.name
                encoded_name = urllib.parse.quote(dl_name)
                try:
                    fsize = target.stat().st_size
                    self.send_response(200)
                    self.send_header("Content-Type", "application/octet-stream")
                    self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{encoded_name}")
                    self.send_header("Content-Length", str(fsize))
                    self.send_header("Cache-Control", "no-store")
                    self.end_headers()
                    with open(target, "rb") as f:
                        shutil.copyfileobj(f, self.wfile, length=256 * 1024)
                except Exception as exc:
                    try:
                        self._send_json(500, {"ok": False, "error": str(exc)})
                    except Exception:
                        pass
                return

            if parsed.path in ("/", ""):
                self.path = "/index.html"
            super().do_GET()

        def do_POST(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            if parsed.path == "/api/autostart":
                try:
                    length = int(self.headers.get("Content-Length", "0"))
                    raw = self.rfile.read(min(length, 4096))
                    payload = json.loads(raw.decode("utf-8")) if raw else {}
                    enabled = bool(payload.get("enabled", False))
                    state = set_autostart(enabled, base_dir)
                    self._send_json(200, {"ok": True, "enabled": state})
                except Exception as exc:
                    self._send_json(500, {"ok": False, "error": str(exc)})
                return

            if parsed.path == "/api/note":
                try:
                    length = int(self.headers.get("Content-Length", "0"))
                    raw = self.rfile.read(min(length, 256 * 1024))
                    payload = json.loads(raw.decode("utf-8"))
                    md5_hex = str(payload.get("md5") or "").strip()
                    note_txt = str(payload.get("note") or "").strip()[:2000]
                    main_db = base_resolved / "_index" / "attachments_index.db"
                    if not md5_hex or not main_db.exists():
                        self._send_json(400, {"ok": False, "error": "Geçersiz kayıt"})
                        return
                    conn = sqlite3.connect(str(main_db))
                    try:
                        conn.execute(
                            "CREATE TABLE IF NOT EXISTS user_notes (md5 TEXT PRIMARY KEY, note TEXT, updated_at TEXT)"
                        )
                        if note_txt:
                            conn.execute(
                                "INSERT OR REPLACE INTO user_notes (md5, note, updated_at) VALUES (?, ?, ?)",
                                (md5_hex, note_txt, dt.datetime.now().isoformat(timespec="seconds")),
                            )
                        else:
                            conn.execute("DELETE FROM user_notes WHERE md5 = ?", (md5_hex,))
                        conn.commit()
                    finally:
                        conn.close()
                    self._send_json(200, {"ok": True})
                except Exception as exc:
                    self._send_json(500, {"ok": False, "error": str(exc)})
                return

            if parsed.path != "/api/zip":
                self._send_json(404, {"ok": False, "error": "Bilinmeyen endpoint"})
                return
            try:
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(min(length, 2 * 1024 * 1024))
                payload = json.loads(raw.decode("utf-8"))
                items = payload.get("items") or []
                if not items:
                    self._send_json(400, {"ok": False, "error": "Dosya seçilmedi"})
                    return

                buf = io.BytesIO()
                used_names: set[str] = set()
                added = 0
                with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                    for it in items[:200]:
                        rel = str(it.get("path") or "")
                        orig = Path(str(it.get("name") or "")).name
                        target = resolve_safe_path(base_resolved, rel)
                        if target is None:
                            continue
                        arc_name = orig or target.name
                        stem, suf = Path(arc_name).stem, Path(arc_name).suffix
                        cand = arc_name
                        n = 2
                        while cand.lower() in used_names:
                            cand = f"{stem}_{n}{suf}"
                            n += 1
                        used_names.add(cand.lower())
                        zf.write(str(target), arcname=cand)
                        added += 1

                if added == 0:
                    self._send_json(404, {"ok": False, "error": "Geçerli dosya bulunamadı"})
                    return

                data = buf.getvalue()
                fname = f"outlook_vault_{dt.datetime.now().strftime('%Y-%m-%d_%H%M')}.zip"
                self.send_response(200)
                self.send_header("Content-Type", "application/zip")
                self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
                self.send_header("Content-Length", str(len(data)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(data)
            except Exception as exc:
                self._send_json(500, {"ok": False, "error": str(exc)})

    return ArchiveHandler


class TrayApp:
    def __init__(self, base_dir: Path, archive_dir: Path, server_url: str, httpd: ThreadingHTTPServer) -> None:
        self.base_dir = base_dir
        self.archive_dir = archive_dir
        self.server_url = server_url
        self.httpd = httpd
        self.sync_exe = find_sync_exe(base_dir, archive_dir)
        self.hwnd = None
        self.nid = None

    def open_ui(self) -> None:
        webbrowser.open(f"{self.server_url}/index.html")

    def run_sync(self) -> None:
        if self.sync_exe and self.sync_exe.exists():
            flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            subprocess.Popen(
                [str(self.sync_exe), "--silent"],
                cwd=str(self.sync_exe.parent),
                creationflags=flags,
            )

    def open_folder(self) -> None:
        if self.archive_dir.exists():
            os.startfile(str(self.archive_dir))

    def _load_icon(self):
        ico_path = find_icon_path(self.base_dir)
        if ico_path and ico_path.exists():
            try:
                return win32gui.LoadImage(
                    0,
                    str(ico_path),
                    win32con.IMAGE_ICON,
                    0,
                    0,
                    win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE,
                )
            except Exception:
                pass
        return win32gui.LoadIcon(0, win32con.IDI_APPLICATION)

    def _show_menu(self) -> None:
        menu = win32gui.CreatePopupMenu()
        win32gui.AppendMenu(menu, win32con.MF_STRING, ID_OPEN, "Open Outlook Vault")
        win32gui.SetMenuDefaultItem(menu, ID_OPEN, 0)
        if self.sync_exe:
            win32gui.AppendMenu(menu, win32con.MF_STRING, ID_SYNC, "Sync Now")
        win32gui.AppendMenu(menu, win32con.MF_STRING, ID_FOLDER, "Open Archive Folder")
        win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(menu, win32con.MF_STRING, ID_EXIT, "Exit")

        pos = win32gui.GetCursorPos()
        win32gui.SetForegroundWindow(self.hwnd)
        win32gui.TrackPopupMenu(
            menu,
            win32con.TPM_LEFTALIGN | win32con.TPM_BOTTOMALIGN,
            pos[0],
            pos[1],
            0,
            self.hwnd,
            None,
        )
        win32gui.PostMessage(self.hwnd, win32con.WM_NULL, 0, 0)
        win32gui.DestroyMenu(menu)

    def _wnd_proc(self, hwnd, msg, wparam, lparam):
        if msg == WM_TRAYICON:
            if lparam in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
                self.open_ui()
            elif lparam == win32con.WM_RBUTTONUP:
                self._show_menu()
            return 0
        if msg == win32con.WM_COMMAND:
            cmd_id = win32api.LOWORD(wparam)
            if cmd_id == ID_OPEN:
                self.open_ui()
            elif cmd_id == ID_SYNC:
                self.run_sync()
            elif cmd_id == ID_FOLDER:
                self.open_folder()
            elif cmd_id == ID_EXIT:
                win32gui.DestroyWindow(hwnd)
            return 0
        if msg == win32con.WM_DESTROY:
            if self.nid:
                try:
                    win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, self.nid)
                except Exception:
                    pass
            if self.httpd:
                try:
                    self.httpd.shutdown()
                except Exception:
                    pass
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    def run(self) -> None:
        pythoncom.CoInitialize()
        try:
            hinst = win32api.GetModuleHandle(None)
            wc = win32gui.WNDCLASS()
            wc.hInstance = hinst
            wc.lpszClassName = "OutlookVaultTrayWindow"
            wc.lpfnWndProc = self._wnd_proc
            try:
                class_atom = win32gui.RegisterClass(wc)
            except Exception:
                class_atom = wc.lpszClassName

            self.hwnd = win32gui.CreateWindow(
                class_atom, "OutlookVaultTray", 0, 0, 0, 0, 0, 0, 0, hinst, None
            )
            hicon = self._load_icon()
            flags = win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP
            self.nid = (self.hwnd, 0, flags, WM_TRAYICON, hicon, "Outlook Vault")
            win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, self.nid)

            win32gui.PumpMessages()
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def start_server(archive_dir: Path, base_dir: Path) -> tuple[ThreadingHTTPServer, str]:
    handler = make_handler(archive_dir, base_dir)
    for port in (*range(DEFAULT_PORT, DEFAULT_PORT + 21), 0):
        try:
            httpd = ThreadingHTTPServer(("127.0.0.1", port), handler)
            actual_port = httpd.server_address[1]
            t = threading.Thread(target=httpd.serve_forever, daemon=True)
            t.start()
            return httpd, f"http://127.0.0.1:{actual_port}"
        except OSError:
            continue
    raise RuntimeError("Yerel HTTP portu açılamadı.")


def main() -> int:
    base_dir = get_base_dir()
    archive_dir = find_archive_dir(base_dir)
    index_dir = archive_dir / "_index"
    index_dir.mkdir(parents=True, exist_ok=True)
    url_file = index_dir / ".tray_url"

    mutex_handle, already_running = acquire_named_mutex(TRAY_MUTEX_NAME)
    if already_running:
        existing_url = check_existing_server(url_file)
        if existing_url and "--background" not in sys.argv and "--startup" not in sys.argv:
            webbrowser.open(f"{existing_url}/index.html")
        return 0

    existing_url = check_existing_server(url_file)
    if existing_url:
        if "--background" not in sys.argv and "--startup" not in sys.argv:
            webbrowser.open(f"{existing_url}/index.html")
        if mutex_handle:
            ctypes.windll.kernel32.CloseHandle(mutex_handle)
        return 0

    httpd, server_url = start_server(archive_dir, base_dir)
    try:
        url_file.write_text(server_url, encoding="utf-8")
    except Exception:
        pass

    app = TrayApp(base_dir, archive_dir, server_url, httpd)

    try:
        app.run()
    finally:
        try:
            url_file.unlink(missing_ok=True)
        except Exception:
            pass
        if mutex_handle:
            ctypes.windll.kernel32.CloseHandle(mutex_handle)
    return 0


if __name__ == "__main__":
    sys.exit(main())

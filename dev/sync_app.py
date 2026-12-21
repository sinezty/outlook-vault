#!/usr/bin/env python3

from __future__ import annotations

import argparse
import ctypes
import datetime as dt
import gzip
import io
import json
import multiprocessing
import os
import re
import shutil
import sqlite3
import subprocess
import sys
from pathlib import Path

import build_ui
import fts_indexer
import outlook_extractor

APP_VERSION = "2.3.0"
ANSI_RE = re.compile(r"\x1b\[[0-9;]*m")

DEFAULT_SYSTEM_EXCLUDED = [
    "deleted items",
    "silinmiş öğeler",
    "silinmis ogeler",
    "junk email",
    "junk e-mail",
    "gereksiz e-posta",
    "önemsiz e-posta",
    "onemsiz e-posta",
    "drafts",
    "taslaklar",
    "outbox",
    "giden kutusu",
    "sync issues",
    "eşitleme sorunları",
    "esitleme sorunlari",
    "rss feeds",
    "rss akışları",
    "conversation action settings",
    "quick step settings",
    "suggested contacts",
    "yammer root",
    "externalcontacts",
    "files",
]

DEFAULT_CATEGORIES = {
    "PDF": [".pdf"],
    "Word": [".doc", ".docx", ".docm", ".rtf", ".odt"],
    "Excel": [".xls", ".xlsx", ".xlsm", ".xlsb", ".csv", ".ods"],
    "PowerPoint": [".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".odp"],
    "Visio": [".vsd", ".vsdx", ".vsdm"],
    "Project": [".mpp", ".one"],
}

CATEGORY_PRESETS: list[tuple[str, str, dict[str, list[str]]]] = [
    ("1", "Office & PDF (.pdf, .docx, .xlsx, .pptx, .vsdx, .mpp — Önerilen)", DEFAULT_CATEGORIES),
    ("2", "Görseller & Fotoğraf (.jpg, .png, .gif, .bmp, .webp, .tif, .svg, .heic)", {
        "Gorsel": [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tif", ".tiff", ".svg", ".heic", ".ico", ".raw"]
    }),
    ("3", "CAD / BIM / 3D (.dwg, .dxf, .dgn, .step, .iges, .stl, .obj, .rvt, .ifc, .skp)", {
        "CAD": [".dwg", ".dxf", ".dgn", ".step", ".stp", ".iges", ".igs", ".stl", ".obj", ".fbx", ".3ds", ".rvt", ".ifc", ".skp", ".sldprt", ".sldasm"]
    }),
    ("4", "Tasarım / Grafik (.psd, .ai, .eps, .indd, .fig, .cdr, .xd, .sketch)", {
        "Tasarim": [".psd", ".ai", ".eps", ".indd", ".fig", ".cdr", ".xd", ".sketch", ".afdesign", ".afphoto"]
    }),
    ("5", "Ağ / Sistem / Güvenlik (.pcap, .cer, .crt, .pem, .pfx, .ovpn, .rdp, .mib, .har)", {
        "IT_Net": [".pcap", ".pcapng", ".cap", ".cer", ".crt", ".pem", ".pfx", ".p12", ".key", ".csr", ".ovpn", ".rdp", ".mib", ".yang", ".har", ".evtx"]
    }),
    ("6", "Finans / E-Fatura / Veri & BI (.xml, .ubl, .pbix, .twbx, .parquet, .sqlite, .accdb)", {
        "Finans_Veri": [".xml", ".ubl", ".xslt", ".pbix", ".twb", ".twbx", ".parquet", ".sqlite", ".db", ".accdb", ".mdb", ".qif", ".ofx"]
    }),
    ("7", "Arşiv / Paket (.zip, .rar, .7z, .tar, .gz, .tgz, .bz2, .xz, .iso)", {
        "Arsiv": [".zip", ".rar", ".7z", ".tar", ".gz", ".tgz", ".bz2", ".xz", ".iso"]
    }),
    ("8", "Metin / Config / Kod (.txt, .log, .json, .yaml, .ini, .cfg, .md, .sql, .py, .ps1)", {
        "Metin": [".txt", ".log", ".json", ".yaml", ".yml", ".toml", ".ini", ".cfg", ".conf", ".md", ".sql", ".py", ".js", ".ts", ".html", ".css", ".sh", ".bat", ".ps1", ".tf"]
    }),
    ("9", "E-Posta / Takvim / Kişiler (.msg, .eml, .ics, .vcf, .oft)", {
        "Posta": [".msg", ".eml", ".ics", ".vcf", ".oft"]
    }),
    ("10", "Ses / Video (.mp3, .wav, .m4a, .mp4, .mov, .mkv, .avi, .webm)", {
        "Medya": [".mp3", ".wav", ".m4a", ".ogg", ".flac", ".mp4", ".mov", ".mkv", ".avi", ".webm"]
    }),
    ("11", "E-Kitap / Yayın (.epub, .mobi, .azw3, .djvu, .xps)", {
        "Yayin": [".epub", ".mobi", ".azw3", ".djvu", ".xps"]
    }),
]

DEFAULT_PUBLIC_DOMAINS = [
    "gmail.com", "googlemail.com", "hotmail.com", "outlook.com", "live.com",
    "windowslive.com", "yahoo.com", "yahoo.com.tr", "icloud.com", "me.com",
    "yandex.com", "yandex.com.tr", "proton.me", "protonmail.com", "mynet.com",
]


class C:
    RESET = "\x1b[0m"
    BOLD = "\x1b[1m"
    DIM = "\x1b[2m"
    CYAN = "\x1b[96m"
    BLUE = "\x1b[94m"
    GREEN = "\x1b[92m"
    YELLOW = "\x1b[93m"
    RED = "\x1b[91m"
    MAGENTA = "\x1b[95m"
    WHITE = "\x1b[97m"


def enable_windows_ansi() -> None:
    if os.name != "nt":
        return
    try:
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-11)
        mode = ctypes.c_uint32()
        if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            kernel32.SetConsoleMode(handle, mode.value | 0x0004)
    except Exception:
        pass


def is_double_click_console() -> bool:
    if os.name != "nt":
        return False
    try:
        buf = (ctypes.c_uint32 * 16)()
        count = ctypes.windll.kernel32.GetConsoleProcessList(buf, 16)
        limit = 2 if getattr(sys, "frozen", False) else 1
        return 0 < count <= limit
    except Exception:
        return False


def get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resolve_output_dir(config_path: Path, config: dict, override: str | None) -> Path:
    raw = Path(override or config["output_dir"])
    if not raw.is_absolute():
        raw = (config_path.resolve().parent / raw).resolve()
    return raw


def is_pid_running(pid: int) -> bool:
    if pid <= 0:
        return False
    try:
        os.kill(pid, 0)
        return True
    except PermissionError:
        return True
    except OSError:
        return False


SYNC_MUTEX_NAME = "Local\\OutlookVaultSync_SingleInstance"
ERROR_ALREADY_EXISTS = 183


class SingleInstanceLock:
    def __init__(self, lock_path: Path, mutex_name: str = SYNC_MUTEX_NAME) -> None:
        self.lock_path = lock_path
        self.mutex_name = mutex_name
        self.mutex_handle = None
        self.acquired = False

    def acquire(self) -> bool:
        if os.name == "nt":
            handle = ctypes.windll.kernel32.CreateMutexW(None, False, self.mutex_name)
            if handle:
                if ctypes.windll.kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
                    ctypes.windll.kernel32.CloseHandle(handle)
                    return False
                self.mutex_handle = handle
                self.acquired = True
                return True
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)
        if self.lock_path.exists():
            try:
                old_pid = int(self.lock_path.read_text(encoding="utf-8").strip())
                if is_pid_running(old_pid):
                    return False
            except Exception:
                pass
        self.lock_path.write_text(str(os.getpid()), encoding="utf-8")
        self.acquired = True
        return True

    def release(self) -> None:
        if self.mutex_handle and os.name == "nt":
            try:
                ctypes.windll.kernel32.CloseHandle(self.mutex_handle)
            except Exception:
                pass
            self.mutex_handle = None
        if self.acquired and self.lock_path.exists():
            try:
                self.lock_path.unlink()
            except Exception:
                pass


class CleanTeeStream(io.TextIOBase):

    def __init__(self, console_stream, file_stream) -> None:
        self.console_stream = console_stream
        self.file_stream = file_stream

    def write(self, data: str) -> int:
        if self.console_stream is not None:
            try:
                self.console_stream.write(data)
                self.console_stream.flush()
            except Exception:
                pass
        if self.file_stream is not None:
            try:
                self.file_stream.write(ANSI_RE.sub("", data))
                self.file_stream.flush()
            except Exception:
                pass
        return len(data)

    def flush(self) -> None:
        for s in (self.console_stream, self.file_stream):
            if s is not None:
                try:
                    s.flush()
                except Exception:
                    pass


def rotate_logs(logs_dir: Path, keep: int = 30) -> None:
    log_files = sorted(
        logs_dir.glob("sync_*.log"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    for old in log_files[keep:]:
        try:
            old.unlink()
        except Exception:
            pass


def print_banner(subtitle: str, base_dir: Path) -> None:
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"{C.BLUE}{C.BOLD}╭──────────────────────────────────────────────────────────╮{C.RESET}")
    print(f"{C.BLUE}{C.BOLD}│{C.RESET}  {C.CYAN}{C.BOLD}Outlook Vault Sync{C.RESET} {C.DIM}v{APP_VERSION}{C.RESET}  ·  {C.WHITE}{subtitle}{C.RESET}")
    print(f"{C.BLUE}{C.BOLD}│{C.RESET}  {C.DIM}Zaman : {now}   |   Dizin : {base_dir}{C.RESET}")
    print(f"{C.BLUE}{C.BOLD}╰──────────────────────────────────────────────────────────╯{C.RESET}")


def send_windows_toast(title: str, message: str) -> None:
    if os.name != "nt":
        return
    t_esc = title.replace("'", "''")
    m_esc = message.replace("'", "''")
    ps_script = (
        "[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null; "
        "[Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime] | Out-Null; "
        f"$xml = '<toast><visual><binding template=\"ToastText02\"><text id=\"1\">{t_esc}</text><text id=\"2\">{m_esc}</text></binding></visual></toast>'; "
        "$doc = New-Object Windows.Data.Xml.Dom.XmlDocument; $doc.LoadXml($xml); "
        "$toast = New-Object Windows.UI.Notifications.ToastNotification $doc; "
        "$notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier('Outlook Vault'); "
        "$notifier.Show($toast)"
    )
    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_script],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=flags,
        )
    except Exception:
        pass


def make_extractor_args(
    cfg_path: Path,
    output: str | None = None,
    *,
    dry_run: bool = False,
    limit: int | None = None,
    list_folders: bool = False,
    verify_md5: bool = False,
) -> argparse.Namespace:
    return argparse.Namespace(
        config=str(cfg_path),
        output=output,
        mode=None,
        account=None,
        folder=None,
        since=None,
        limit=limit,
        dry_run=dry_run,
        list_accounts=False,
        list_folders=list_folders,
        verify_md5=verify_md5,
        no_dedup=False,
    )


def list_all_backups(backup_dir: Path) -> list[Path]:
    if not backup_dir.exists():
        return []
    return sorted(
        [p for p in backup_dir.glob("attachments_index_*.db*") if not p.name.startswith(".tmp_")],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )


def cmd_status(base_dir: Path, out_dir: Path) -> int:
    print_banner("Arşiv Sağlık Raporu", base_dir)
    db_path = out_dir / "_index" / "attachments_index.db"
    print(f"  {C.DIM}Hedef Dizin :{C.RESET} {out_dir}")
    if not db_path.exists():
        print(f"\n  {C.YELLOW}Veritabanı henüz oluşturulmamış. İlk çalıştırma için 'sync' kullanın.{C.RESET}")
        return 0

    db = outlook_extractor.StateDB(db_path)
    try:
        h = db.check_health(out_dir)
    finally:
        db.close()

    print(f"\n  {C.CYAN}•{C.RESET} İşlenmiş mail sayısı   : {C.BOLD}{h['processed_mails']}{C.RESET}")
    print(f"  {C.CYAN}•{C.RESET} Toplam katalog kaydı   : {C.BOLD}{h['total_records']}{C.RESET} ({h['unique_db_files']} tekil + {h['duplicate_records']} kopya)")
    print(f"  {C.CYAN}•{C.RESET} Diskte mevcut tekil ek : {C.GREEN}{C.BOLD}{h['present_on_disk']}{C.RESET} ({outlook_extractor.format_size(h['present_bytes'])})")
    miss_col = C.RED if h["missing_on_disk"] > 0 else C.GREEN
    print(f"  {C.CYAN}•{C.RESET} Diskte EKSİK dosya     : {miss_col}{C.BOLD}{h['missing_on_disk']}{C.RESET}")
    print(f"  {C.CYAN}•{C.RESET} DB yedek sayısı        : {h['backup_count']}")
    if h["latest_backup"]:
        b_sz = outlook_extractor.format_size(Path(h["latest_backup"]).stat().st_size)
        print(f"  {C.CYAN}•{C.RESET} Son DB yedeği          : {Path(h['latest_backup']).name} ({b_sz})")

    fts_db = out_dir / "_index" / "fts_index.db"
    if fts_db.exists():
        try:
            fc = sqlite3.connect(str(fts_db))
            fts_ok = fc.execute("SELECT COUNT(*) FROM indexed_files WHERE status='ok'").fetchone()[0]
            fc.close()
            fts_sz = outlook_extractor.format_size(fts_db.stat().st_size)
            print(f"  {C.CYAN}•{C.RESET} Belge içi FTS5 indeksi : {C.GREEN}{fts_ok} belge{C.RESET} ({fts_sz})")
        except Exception:
            pass

    if h["by_category"]:
        print(f"\n  {C.BOLD}Kategori Dağılımı (Tekil):{C.RESET}")
        for k, v in h["by_category"].items():
            print(f"    {C.BLUE}-{C.RESET} {k:<12}: {v}")

    if h["by_year"]:
        print(f"\n  {C.BOLD}Yıl Dağılımı (Tekil):{C.RESET}")
        print("    " + "  |  ".join(f"{C.CYAN}{y}{C.RESET}: {c}" for y, c in h["by_year"].items()))

    if h["missing_on_disk"] > 0:
        print(f"\n  {C.YELLOW}{C.BOLD}[UYARI] Diskte eksik dosyalar tespit edildi!{C.RESET}")
        for sample in h["missing_sample"]:
            print(f"    {C.RED}×{C.RESET} {sample}")
        print(f"\n  Kurtarmak için: {C.BOLD}OutlookVaultSync.exe repair --sync{C.RESET}")
    else:
        print(f"\n  {C.GREEN}{C.BOLD}✓ DURUM: SAĞLIKLI (DB ve disk %100 tutarlı, 0 eksik dosya){C.RESET}")
    return 0


def cmd_backup(out_dir: Path, keep: int = 10) -> int:
    db_path = out_dir / "_index" / "attachments_index.db"
    if not db_path.exists():
        print(f"{C.RED}Yedeklenecek veritabanı bulunamadı: {db_path}{C.RESET}")
        return 1
    db = outlook_extractor.StateDB(db_path)
    try:
        bpath = db.create_backup(keep=keep)
    finally:
        db.close()
    sz = outlook_extractor.format_size(bpath.stat().st_size)
    print(f"{C.GREEN}✓ Sıkıştırılmış DB yedeği alındı:{C.RESET} {bpath.name} ({sz})")
    return 0


def cmd_restore(out_dir: Path, file_arg: str | None, list_only: bool) -> int:
    index_dir = out_dir / "_index"
    backup_dir = index_dir / "backups"
    db_path = index_dir / "attachments_index.db"
    backups = list_all_backups(backup_dir)

    if list_only or (not backups and not file_arg):
        print(f"{C.BOLD}Mevcut DB Yedekleri:{C.RESET}")
        if not backups:
            print(f"  {C.DIM}(Henüz yedek yok){C.RESET}")
            return 0
        for i, bp in enumerate(backups, 1):
            ts = dt.datetime.fromtimestamp(bp.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
            sz = outlook_extractor.format_size(bp.stat().st_size)
            print(f"  {C.CYAN}{i}.{C.RESET} {bp.name}  {C.DIM}({sz}, {ts}){C.RESET}")
        return 0

    target = Path(file_arg) if file_arg else backups[0]
    if not target.is_absolute() and not target.exists():
        target = backup_dir / target
    if not target.exists():
        print(f"{C.RED}HATA: Yedek dosyası bulunamadı: {target}{C.RESET}")
        return 1

    if db_path.exists():
        backup_dir.mkdir(parents=True, exist_ok=True)
        safety = backup_dir / f"pre_restore_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.db.gz"
        with open(db_path, "rb") as fi, gzip.open(safety, "wb", compresslevel=6) as fo:
            shutil.copyfileobj(fi, fo, length=1024 * 1024)
        print(f"{C.DIM}Mevcut DB güvenlik kopyası alındı: {safety.name}{C.RESET}")

    for suffix in ("-wal", "-shm"):
        aux = Path(str(db_path) + suffix)
        if aux.exists():
            aux.unlink(missing_ok=True)

    if target.name.endswith(".gz"):
        with gzip.open(target, "rb") as fi, open(db_path, "wb") as fo:
            shutil.copyfileobj(fi, fo, length=1024 * 1024)
    else:
        shutil.copy2(target, db_path)

    conn = sqlite3.connect(str(db_path))
    try:
        res = conn.execute("PRAGMA integrity_check;").fetchone()[0]
    finally:
        conn.close()

    col = C.GREEN if res == "ok" else C.RED
    print(f"{col}✓ DB geri yüklendi:{C.RESET} {target.name} -> {db_path} (integrity_check={res})")
    return 0 if res == "ok" else 1


def cmd_repair(cfg_path: Path, config: dict, out_dir: Path, run_sync: bool, no_toast: bool) -> int:
    db_path = out_dir / "_index" / "attachments_index.db"
    if not db_path.exists():
        print(f"{C.YELLOW}Veritabanı bulunamadı; onarım gerekmiyor.{C.RESET}")
        return 0

    db = outlook_extractor.StateDB(db_path)
    try:
        h = db.check_health(out_dir)
        if h["missing_on_disk"] == 0:
            print(f"{C.GREEN}✓ Diskte eksik dosya yok; DB zaten %100 tutarlı.{C.RESET}")
            return 0

        bpath = db.create_backup(keep=10)
        print(f"{C.DIM}Onarım öncesi DB yedeği: {bpath.name}{C.RESET}")
        res = db.repair_missing_files(out_dir)
        print(
            f"{C.YELLOW}✓ Onarım tamamlandı:{C.RESET} {res['missing_files']} eksik dosya tespit edildi, "
            f"{res['mails_reset']} mail yeniden indirilmek üzere sıfırlandı."
        )
    finally:
        db.close()

    if run_sync:
        print(f"\n{C.CYAN}{C.BOLD}▶ Eksik dosyalar Outlook'tan geri indiriliyor...{C.RESET}")
        return cmd_sync(
            cfg_path, config, out_dir,
            auto_repair=False, verify_md5=False, force_ui=True,
            no_backup=True, dry_run=False, limit=None, no_toast=no_toast
        )
    print(f"Eksik dosyaları indirmek için: {C.BOLD}OutlookVaultSync.exe sync{C.RESET}")
    return 0


def cmd_sync(
    cfg_path: Path,
    config: dict,
    out_dir: Path,
    *,
    auto_repair: bool,
    verify_md5: bool,
    force_ui: bool,
    no_backup: bool,
    dry_run: bool,
    limit: int | None,
    no_toast: bool,
) -> int:
    db_path = out_dir / "_index" / "attachments_index.db"
    if db_path.exists() and not dry_run:
        db = outlook_extractor.StateDB(db_path)
        try:
            if not no_backup:
                bpath = db.create_backup(keep=10)
                bsz = outlook_extractor.format_size(bpath.stat().st_size)
                print(f"{C.GREEN}✓ Otomatik DB yedeği:{C.RESET} {bpath.name} ({bsz})")
            health = db.check_health(out_dir)
            if health["missing_on_disk"] > 0:
                print(
                    f"{C.YELLOW}[UYARI] DB'de kayıtlı {health['missing_on_disk']} / {health['unique_db_files']} "
                    f"dosya diskte bulunamadı!{C.RESET}"
                )
                if auto_repair:
                    res = db.repair_missing_files(out_dir)
                    print(
                        f"{C.CYAN}[AUTO-REPAIR]{C.RESET} {res['mails_reset']} mail sıfırlandı; "
                        f"eksik dosyalar Outlook'tan geri indirilecek."
                    )
                else:
                    print(f"  Kurtarmak için: {C.BOLD}OutlookVaultSync.exe repair --sync{C.RESET}")
        finally:
            db.close()

    ext_args = make_extractor_args(
        cfg_path, str(out_dir), dry_run=dry_run, limit=limit
    )
    extractor = outlook_extractor.OutlookExtractor(config, ext_args)
    extractor.run()

    if dry_run:
        return 0

    if verify_md5:
        print(f"\n{C.CYAN}{C.BOLD}▶ Bağımsız MD5 Doğrulaması{C.RESET}")
        extractor.verify_md5_on_disk()

    html_exists = (out_dir / "index.html").exists()
    saved_cnt = extractor.stats.attachments_saved
    dup_cnt = extractor.stats.attachments_duplicate
    has_new = (saved_cnt + dup_cnt) > 0

    if has_new or force_ui or not html_exists:
        print(f"\n{C.CYAN}{C.BOLD}▶ Offline Arayüz Güncelleniyor...{C.RESET}")
        meta = build_ui.build_offline_ui(out_dir)
        print(
            f"{C.GREEN}✓ Arayüz güncel:{C.RESET} {out_dir / 'index.html'} "
            f"({meta['total_records']} kayıt, {meta['unique_files']} tekil dosya)"
        )
    else:
        print(f"\n{C.GREEN}✓ Yeni ek bulunmadı; arşiv ve offline arayüz zaten güncel.{C.RESET}")

    fts_db = out_dir / "_index" / "fts_index.db"
    if fts_db.exists() and (saved_cnt > 0 or not dry_run):
        try:
            fts_res = fts_indexer.build_or_update_fts(out_dir, quiet=(saved_cnt == 0))
            if fts_res.get("ok", 0) > 0:
                print(f"{C.GREEN}✓ FTS5 güncellendi:{C.RESET} {fts_res['ok']} yeni belge metni indekslendi.")
        except Exception as fts_exc:
            print(f"{C.YELLOW}[UYARI] FTS5 güncellemesi atlandı: {fts_exc}{C.RESET}")

    if saved_cnt > 0 and not no_toast:
        sz_txt = outlook_extractor.format_size(extractor.stats.bytes_saved)
        send_windows_toast(
            "Outlook Vault",
            f"{saved_cnt} yeni belge arşivlendi ({sz_txt}). Arayüz güncellendi.",
        )

    return 0


def _discover_outlook_folders() -> list[tuple[str, str, int]]:
    found: list[tuple[str, str, int]] = []
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        sys_ex = {outlook_extractor.normalize_tr_lower(x) for x in DEFAULT_SYSTEM_EXCLUDED}
        for store in ns.Stores:
            try:
                acc = str(store.DisplayName or "Outlook")
                ex_type = int(getattr(store, "ExchangeStoreType", -1))
                norm_acc = outlook_extractor.normalize_tr_lower(acc)
                if ex_type == 2 or norm_acc.startswith("ortak klasörler") or norm_acc.startswith("public folders"):
                    continue
                root = store.GetRootFolder()
                for sub in root.Folders:
                    try:
                        if int(getattr(sub, "DefaultItemType", 0)) != 0:
                            continue
                        name = str(sub.Name or "").strip()
                        if outlook_extractor.normalize_tr_lower(name) in sys_ex:
                            continue
                        cnt = int(sub.Items.Count)
                        found.append((acc, name, cnt))
                    except Exception:
                        continue
            except Exception:
                continue
    except Exception:
        pass
    return found


def cmd_setup(base_dir: Path, cfg_path: Path) -> int:
    print_banner("İnteraktif Kurulum Sihirbazı", base_dir)
    print(f"  {C.DIM}Bu sihirbaz config.json yapılandırmasını oluşturur.{C.RESET}\n")

    existing: dict = {}
    if cfg_path.exists():
        try:
            existing = json.loads(cfg_path.read_text(encoding="utf-8"))
        except Exception:
            existing = {}

    cur_out = existing.get("output_dir", "attachments")
    out_ans = input(f"  1) Arşiv çıktı klasörü [{cur_out}]: ").strip()
    output_dir = out_ans or cur_out

    print("\n  2) Klasörleme düzeni:")
    modes = [
        ("year_sender", "Yıl / Gönderen (Önerilen)"),
        ("year_category_sender", "Yıl / Kategori / Gönderen"),
        ("outlook_folders", "Outlook klasör yapısını birebir koru"),
        ("sender_year", "Gönderen / Yıl"),
    ]
    for i, (_, desc) in enumerate(modes, 1):
        print(f"     {C.CYAN}{i}.{C.RESET} {desc}")
    m_ans = input("     Seçim [1]: ").strip()
    folder_mode = modes[int(m_ans) - 1][0] if m_ans in ("1", "2", "3", "4") else "year_sender"

    print("\n  3) İndirilecek dosya formatları (birden fazla seçmek için virgülle yazın, örn: 1,3,5):")
    for key, label, _ in CATEGORY_PRESETS:
        print(f"     {C.CYAN}{key:>2}.{C.RESET} {label}")
    print(f"     {C.CYAN}12.{C.RESET} Tümü (uzantı filtresi olmadan tüm ekleri indir)")
    f_ans = input("     Seçim [1]: ").strip() or "1"
    picks = {t.strip() for t in f_ans.split(",") if t.strip()}

    allowed_categories: dict[str, list[str]] = {}
    if "12" not in picks:
        preset_map = {k: cats for k, _, cats in CATEGORY_PRESETS}
        for pk in sorted(picks, key=lambda x: int(x) if x.isdigit() else 999):
            for cat_name, exts in preset_map.get(pk, {}).items():
                allowed_categories[cat_name] = list(exts)
        if not allowed_categories:
            allowed_categories = {k: list(v) for k, v in DEFAULT_CATEGORIES.items()}

        custom_ans = input("     Eklemek istediğiniz özel uzantılar (virgülle, örn: .pcap, .eml, .bak — boş=yok): ").strip()
        if custom_ans:
            custom_exts: list[str] = []
            for tok in custom_ans.split(","):
                ext = tok.strip().lower()
                if not ext:
                    continue
                if not ext.startswith("."):
                    ext = "." + ext
                if ext not in custom_exts:
                    custom_exts.append(ext)
            if custom_exts:
                allowed_categories["Ozel"] = custom_exts

    skip_inline_images = True
    if "2" in picks or "12" in picks:
        inl_ans = input("     E-posta imzalarındaki küçük gömülü logolar (<=150 KB) yine de atlansın mı? (E/h) [E]: ").strip().lower()
        skip_inline_images = inl_ans in ("", "e", "y", "evet", "yes")

    print("\n  4) Hariç tutulacak klasörler (Outlook taranıyor...):")
    discovered = _discover_outlook_folders()
    extra_excluded: list[str] = []
    if discovered:
        for idx, (acc, fname, cnt) in enumerate(discovered, 1):
            print(f"     {C.CYAN}{idx:>2}.{C.RESET} {fname:<28} {C.DIM}({cnt} öğe · {acc}){C.RESET}")
        ex_ans = input("\n     Hariç tutulacak klasör numaraları veya adları (virgülle, boş=yok): ").strip()
        if ex_ans:
            for tok in ex_ans.split(","):
                t = tok.strip()
                if not t:
                    continue
                if t.isdigit() and 1 <= int(t) <= len(discovered):
                    extra_excluded.append(discovered[int(t) - 1][1].lower())
                else:
                    extra_excluded.append(t.lower())
    else:
        ex_ans = input("     Outlook klasörleri okunamadı. Hariç tutulacak adlar (virgülle, boş=yok): ").strip()
        if ex_ans:
            extra_excluded = [t.strip().lower() for t in ex_ans.split(",") if t.strip()]

    merged_excluded = list(dict.fromkeys(extra_excluded + DEFAULT_SYSTEM_EXCLUDED))

    new_cfg = {
        "output_dir": output_dir,
        "folder_mode": folder_mode,
        "skip_public_folders": True,
        "deduplicate": True,
        "skip_inline_images": skip_inline_images,
        "inline_image_max_kb": 150,
        "max_subject_length": 45,
        "max_filename_length": 100,
        "allowed_categories": allowed_categories,
        "excluded_folders": merged_excluded,
        "public_email_domains": DEFAULT_PUBLIC_DOMAINS,
    }
    cfg_path.write_text(json.dumps(new_cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\n  {C.GREEN}✓ Yapılandırma kaydedildi:{C.RESET} {cfg_path}")

    if os.name == "nt":
        sch_ans = input("\n  5) Günlük arka plan zamanlayıcısı kurulsun mu? (E/h) [E]: ").strip().lower()
        if sch_ans in ("", "e", "y", "evet", "yes"):
            time_ans = input("     Günlük çalışma saati [13:00]: ").strip() or "13:00"
            vbs_path = base_dir / "run_silent.vbs"
            if vbs_path.exists():
                ps_cmd = (
                    f"$a = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument '\"{vbs_path}\"' -WorkingDirectory '{base_dir}'; "
                    f"$t = New-ScheduledTaskTrigger -Daily -At '{time_ans}'; "
                    f"$s = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2) -MultipleInstances IgnoreNew; "
                    f"Register-ScheduledTask -TaskName 'OutlookVaultDailySync' -Action $a -Trigger $t -Settings $s -Force | Out-Null"
                )
                res = subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], capture_output=True)
                if res.returncode == 0:
                    print(f"  {C.GREEN}✓ Günlük zamanlayıcı kuruldu (Her gün {time_ans}).{C.RESET}")
                else:
                    print(f"  {C.YELLOW}Zamanlayıcı kurulamadı; install_scheduler.bat dosyasını çalıştırabilirsiniz.{C.RESET}")

    print(f"\n  {C.CYAN}Kurulum tamamlandı! İlk senkronizasyonu başlatmak için:{C.RESET}")
    print(f"    {C.BOLD}OutlookVaultSync.exe{C.RESET}")
    return 0


def build_cli_parser(base_dir: Path) -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="OutlookVaultSync",
        description=f"Outlook Vault Sync v{APP_VERSION} — Local Outlook Classic Attachment Archiver, Backup & Full-Text Search",
    )
    p.add_argument("--config", default=str(base_dir / "config.json"), help="Path to config.json")
    p.add_argument("--output", help="Override output archive directory")
    p.add_argument("--setup", action="store_true", help="Launch interactive setup wizard")
    p.add_argument("--silent", action="store_true", help="Scheduler mode (exit without waiting)")
    p.add_argument("--no-pause", action="store_true", help="Exit without waiting for Enter")
    p.add_argument("--no-toast", action="store_true", help="Disable Windows toast notifications")

    sub = p.add_subparsers(dest="command", help="Subcommands (default: sync)")

    sub.add_parser("setup", help="Launch interactive setup wizard (same as --setup)")

    sp_sync = sub.add_parser("sync", help="Download new attachments, back up DB (.db.gz), and update WebUI")
    sp_sync.add_argument("--auto-repair", action="store_true", help="Automatically repair and re-download missing files")
    sp_sync.add_argument("--verify-md5", action="store_true", help="Run full MD5 verification on disk after sync")
    sp_sync.add_argument("--force-ui", action="store_true", help="Rebuild index.html even if no new attachments were found")
    sp_sync.add_argument("--no-backup", action="store_true", help="Skip automatic DB backup before sync")
    sp_sync.add_argument("--dry-run", action="store_true", help="Preview without writing files")
    sp_sync.add_argument("--limit", type=int, help="Process at most N attachments for testing")

    sub.add_parser("status", help="Show archive health report, DB vs disk consistency, and backup status")

    sp_rep = sub.add_parser("repair", help="Reset DB records for files missing on disk")
    sp_rep.add_argument("--sync", action="store_true", help="Immediately re-download missing files from Outlook")

    sub.add_parser("verify", help="Verify MD5 uniqueness and integrity of all archived files")

    sp_bak = sub.add_parser("backup", help="Create a compressed SQLite database backup (.db.gz)")
    sp_bak.add_argument("--keep", type=int, default=10, help="Number of recent backups to keep (default: 10)")

    sp_res = sub.add_parser("restore", help="List or restore SQLite database backups")
    sp_res.add_argument("--list", action="store_true", help="List available backups")
    sp_res.add_argument("--file", help="Backup filename/path to restore (default: latest)")

    sub.add_parser("ui", help="Rebuild offline WebUI (index.html + archive_data.js)")
    sp_idx = sub.add_parser("index", help="Build or update SQLite FTS5 full-text document search index")
    sp_idx.add_argument("--rebuild", action="store_true", help="Rebuild FTS5 index from scratch")
    sub.add_parser("folders", help="List Outlook Classic mail folders and include/exclude status")

    return p


def main() -> int:
    enable_windows_ansi()
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    base_dir = get_base_dir()
    parser = build_cli_parser(base_dir)
    args = parser.parse_args()
    cmd = "setup" if args.setup else (args.command or "sync")
    should_pause = (
        not args.silent
        and not args.no_pause
        and is_double_click_console()
    )

    cfg_path = Path(args.config)
    exit_code = 0
    app_lock = SingleInstanceLock(base_dir / "logs" / "sync.lock")
    if not app_lock.acquire():
        print(f"{C.YELLOW}OutlookVaultSync zaten çalışıyor; aynı anda ikinci örnek başlatılamaz.{C.RESET}")
        return 0

    try:
        if cmd == "setup":
            exit_code = cmd_setup(base_dir, cfg_path)
        else:
            if not cfg_path.exists():
                print(f"{C.YELLOW}Yapılandırma dosyası (config.json) bulunamadı. Kurulum sihirbazı başlatılıyor...{C.RESET}\n")
                exit_code = cmd_setup(base_dir, cfg_path)
            else:
                config = outlook_extractor.load_config(cfg_path)
                out_dir = resolve_output_dir(cfg_path, config, args.output)
                if cmd == "status":
                    exit_code = cmd_status(base_dir, out_dir)
                elif cmd == "backup":
                    exit_code = cmd_backup(out_dir, keep=args.keep)
                elif cmd == "restore":
                    exit_code = cmd_restore(out_dir, file_arg=args.file, list_only=args.list)
                elif cmd == "ui":
                    meta = build_ui.build_offline_ui(out_dir)
                    print(
                        f"{C.GREEN}✓ Offline arayüz güncellendi:{C.RESET} {out_dir / 'index.html'} "
                        f"({meta['total_records']} kayıt, {meta['unique_files']} tekil dosya)"
                    )
                elif cmd == "index":
                    print_banner("Belge İçi Metin İndeksleme (FTS5)", base_dir)
                    fts_indexer.build_or_update_fts(out_dir, rebuild=args.rebuild)
                elif cmd == "folders":
                    ext = outlook_extractor.OutlookExtractor(
                        config, make_extractor_args(cfg_path, str(out_dir), list_folders=True)
                    )
                    ext.run()
                elif cmd == "verify":
                    ext = outlook_extractor.OutlookExtractor(
                        config, make_extractor_args(cfg_path, str(out_dir), verify_md5=True)
                    )
                    ext.run()
                else:
                    logs_dir = base_dir / "logs"
                    logs_dir.mkdir(parents=True, exist_ok=True)

                    ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
                    log_file_path = logs_dir / f"sync_{ts}.log"
                    last_log_path = logs_dir / "last_run.log"
                    orig_stdout, orig_stderr = sys.stdout, sys.stderr

                    try:
                        with open(log_file_path, "w", encoding="utf-8") as lf:
                            sys.stdout = CleanTeeStream(orig_stdout, lf)
                            sys.stderr = CleanTeeStream(orig_stderr, lf)

                            print_banner(f"Komut: {cmd}", base_dir)
                            if cmd == "repair":
                                exit_code = cmd_repair(cfg_path, config, out_dir, run_sync=args.sync, no_toast=args.no_toast)
                            else:
                                exit_code = cmd_sync(
                                    cfg_path,
                                    config,
                                    out_dir,
                                    auto_repair=getattr(args, "auto_repair", False),
                                    verify_md5=getattr(args, "verify_md5", False),
                                    force_ui=getattr(args, "force_ui", False),
                                    no_backup=getattr(args, "no_backup", False),
                                    dry_run=getattr(args, "dry_run", False),
                                    limit=getattr(args, "limit", None),
                                    no_toast=args.no_toast,
                                )
                            print(f"\n{C.DIM}Bitiş: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}{C.RESET}")
                    except Exception as exc:
                        exit_code = 1
                        print(f"\n{C.RED}[HATA] İşlem başarısız: {exc}{C.RESET}")
                    finally:
                        sys.stdout, sys.stderr = orig_stdout, orig_stderr
                        try:
                            shutil.copy2(log_file_path, last_log_path)
                            rotate_logs(logs_dir, keep=30)
                        except Exception:
                            pass
    except Exception as exc:
        exit_code = 1
        print(f"\n{C.RED}[HATA] {exc}{C.RESET}")
    finally:
        app_lock.release()

    if should_pause:
        try:
            print(f"\n{C.CYAN}Çıkmak için Enter tuşuna basın...{C.RESET}", end="", flush=True)
            input()
        except EOFError:
            pass

    return exit_code


if __name__ == "__main__":
    multiprocessing.freeze_support()
    sys.exit(main())

#!/usr/bin/env python3

from __future__ import annotations

import argparse
import csv
import datetime as dt
import gzip
import hashlib
import json
import logging
import os
import re
import shutil
import sqlite3
import sys
import unicodedata
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

import pythoncom
import win32com.client

PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
PR_SENT_REPRESENTING_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"

OL_MAIL_ITEM_TYPE = 0
OL_MAIL_CLASS = 43
OL_BY_VALUE = 1
OL_EMBEDDED_ITEM = 5
OL_EXCHANGE_PUBLIC_FOLDER = 2

IMAGE_EXTENSIONS = {
    ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".ico", ".svg", ".tif", ".tiff"
}
INLINE_NAME_PATTERN = re.compile(r"^image\d{1,4}\.[a-z0-9]+$", re.IGNORECASE)
INVALID_WIN_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


@dataclass
class Stats:
    accounts_scanned: int = 0
    folders_scanned: int = 0
    mails_seen: int = 0
    mails_skipped_already_done: int = 0
    attachments_saved: int = 0
    attachments_duplicate: int = 0
    attachments_skipped_inline: int = 0
    attachments_skipped_extension: int = 0
    attachments_skipped_unsupported: int = 0
    bytes_saved: int = 0
    bytes_dedup_saved: int = 0
    errors: int = 0


def win_long_path(path: Path) -> str:
    resolved = str(path.resolve())
    if os.name == "nt" and not resolved.startswith("\\\\?\\") and len(resolved) >= 240:
        if resolved.startswith("\\\\"):
            return "\\\\?\\UNC\\" + resolved[2:]
        return "\\\\?\\" + resolved
    return resolved


def normalize_tr_lower(text: str) -> str:
    return (
        text.replace("İ", "i")
        .replace("I", "i")
        .replace("ı", "i")
        .lower()
        .strip()
    )


def sanitize_segment(name: str, max_len: int = 80, fallback: str = "unnamed") -> str:
    if not name:
        return fallback
    cleaned = INVALID_WIN_CHARS.sub("_", name)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if not cleaned:
        return fallback
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" .")
    if cleaned.upper() in WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"
    return cleaned or fallback


def sanitize_filename(filename: str, max_len: int = 100) -> str:
    if not filename:
        return "attachment.bin"
    p = Path(filename)
    stem = sanitize_segment(p.stem, max_len=max(20, max_len - len(p.suffix)), fallback="attachment")
    suffix = INVALID_WIN_CHARS.sub("", p.suffix).strip()
    if len(suffix) > 15:
        suffix = suffix[:15]
    return f"{stem}{suffix}"


def slugify_subject(subject: str, max_len: int = 45) -> str:
    if not subject:
        return "konusuz"
    s = re.sub(r"^(re|fw|fwd|ynt|ilt|cvp)\s*:\s*", "", subject.strip(), flags=re.IGNORECASE)
    s = sanitize_segment(s, max_len=max_len, fallback="konusuz")
    s = re.sub(r"\s+", "-", s)
    return s[:max_len].strip("-_.") or "konusuz"


def hash_file(path: Path) -> tuple[str, str]:
    h_md5 = hashlib.md5()
    h_sha256 = hashlib.sha256()
    with open(win_long_path(path), "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h_md5.update(chunk)
            h_sha256.update(chunk)
    return h_md5.hexdigest(), h_sha256.hexdigest()


def format_size(num_bytes: int) -> str:
    val = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if val < 1024.0 or unit == "TB":
            return f"{val:.2f} {unit}"
        val /= 1024.0
    return f"{num_bytes} B"


def safe_get_property(obj: Any, prop_tag: str, default: Any = None) -> Any:
    try:
        return obj.PropertyAccessor.GetProperty(prop_tag)
    except Exception:
        return default


def resolve_sender_info(mail: Any) -> tuple[str, str]:
    display_name = ""
    try:
        display_name = str(mail.SenderName or "").strip()
    except Exception:
        pass

    email = ""
    try:
        sender_type = str(getattr(mail, "SenderEmailType", "") or "").upper()
        if sender_type == "EX":
            try:
                sender = mail.Sender
                if sender is not None:
                    ex_user = sender.GetExchangeUser()
                    if ex_user is not None and ex_user.PrimarySmtpAddress:
                        email = str(ex_user.PrimarySmtpAddress).strip()
            except Exception:
                pass
            if not email:
                prop_smtp = safe_get_property(mail, PR_SENT_REPRESENTING_SMTP, "")
                if prop_smtp:
                    email = str(prop_smtp).strip()
        if not email:
            raw_addr = str(getattr(mail, "SenderEmailAddress", "") or "").strip()
            if "@" in raw_addr:
                email = raw_addr
    except Exception:
        pass

    return email.lower(), display_name


def sender_folder_name(email: str, display_name: str, public_domains: set[str]) -> str:
    if email and "@" in email:
        _, domain = email.rsplit("@", 1)
        domain = domain.lower().strip()
        if domain in public_domains:
            return sanitize_segment(email, max_len=70, fallback="unknown_sender")
        return sanitize_segment(domain, max_len=70, fallback="unknown_sender")
    if display_name:
        return sanitize_segment(display_name, max_len=70, fallback="unknown_sender")
    return "unknown_sender"


def parse_received_time(mail: Any) -> dt.datetime:
    for attr in ("ReceivedTime", "SentOn", "CreationTime"):
        try:
            val = getattr(mail, attr, None)
            if val is not None:
                return dt.datetime(
                    val.year, val.month, val.day,
                    val.hour, val.minute, val.second
                )
        except Exception:
            continue
    return dt.datetime(1970, 1, 1, 0, 0, 0)


def is_inline_signature_image(
    attachment: Any,
    filename: str,
    size_bytes: int,
    max_kb: int,
) -> bool:
    ext = Path(filename).suffix.lower()
    if ext not in IMAGE_EXTENSIONS:
        return False

    hidden = safe_get_property(attachment, PR_ATTACHMENT_HIDDEN, False)
    content_id = safe_get_property(attachment, PR_ATTACH_CONTENT_ID, "")
    has_cid = bool(content_id and str(content_id).strip())
    is_small = size_bytes <= max_kb * 1024

    if hidden:
        return True
    if has_cid and is_small:
        return True
    if INLINE_NAME_PATTERN.match(filename) and is_small:
        return True
    return False


class StateDB:

    def __init__(self, db_path: Path) -> None:
        self.db_path = db_path
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(db_path))
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self._init_schema()

    def _init_schema(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS processed_mails (
                store_id TEXT NOT NULL,
                entry_id TEXT NOT NULL,
                account_name TEXT,
                folder_path TEXT,
                subject TEXT,
                sender_email TEXT,
                sender_name TEXT,
                received_time TEXT,
                attachment_count INTEGER DEFAULT 0,
                processed_at TEXT NOT NULL,
                PRIMARY KEY (store_id, entry_id)
            );

            CREATE TABLE IF NOT EXISTS attachments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_id TEXT NOT NULL,
                entry_id TEXT NOT NULL,
                account_name TEXT,
                folder_path TEXT,
                received_time TEXT,
                sender_email TEXT,
                sender_name TEXT,
                recipients TEXT,
                subject TEXT,
                category TEXT,
                original_filename TEXT,
                saved_path TEXT,
                md5 TEXT,
                sha256 TEXT,
                size_bytes INTEGER,
                status TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_attachments_md5 ON attachments(md5);
            CREATE INDEX IF NOT EXISTS idx_attachments_sha256 ON attachments(sha256);
            CREATE INDEX IF NOT EXISTS idx_attachments_mail ON attachments(store_id, entry_id);
            """
        )
        cols = {
            row[1]
            for row in self.conn.execute("PRAGMA table_info(attachments)").fetchall()
        }
        if "recipients" not in cols:
            self.conn.execute("ALTER TABLE attachments ADD COLUMN recipients TEXT DEFAULT ''")
        if "rel_path" not in cols:
            self.conn.execute("ALTER TABLE attachments ADD COLUMN rel_path TEXT DEFAULT ''")
        self.conn.commit()

    def migrate_rel_paths(self, output_dir: Path) -> int:
        out_res = output_dir.resolve()
        cur = self.conn.execute(
            "SELECT id, saved_path FROM attachments WHERE (rel_path IS NULL OR rel_path = '') AND saved_path IS NOT NULL AND saved_path != ''"
        )
        updates: list[tuple[str, int]] = []
        for rid, sp in cur.fetchall():
            rel = ""
            try:
                rel = Path(sp).resolve().relative_to(out_res).as_posix()
            except Exception:
                norm_sp = str(sp).replace("\\", "/")
                marker = "/attachments/"
                if marker in norm_sp.lower():
                    idx = norm_sp.lower().rfind(marker)
                    rel = norm_sp[idx + len(marker):]
            if rel:
                updates.append((rel, rid))
        if updates:
            self.conn.executemany("UPDATE attachments SET rel_path = ? WHERE id = ?", updates)
            self.conn.commit()
        return len(updates)

    def resolve_disk_path(self, output_dir: Path, rel_path: str, saved_path: str) -> Optional[Path]:
        if rel_path:
            cand = output_dir / Path(rel_path)
            if os.path.exists(win_long_path(cand)):
                return cand
        if saved_path:
            cand2 = Path(saved_path)
            if os.path.exists(win_long_path(cand2)):
                return cand2
        return None

    def create_backup(self, keep: int = 10) -> Path:
        backup_dir = self.db_path.parent / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        tmp_db = backup_dir / f".tmp_{ts}.db"
        gz_path = backup_dir / f"attachments_index_{ts}.db.gz"
        dst = sqlite3.connect(str(tmp_db))
        try:
            self.conn.backup(dst)
        finally:
            dst.close()
        try:
            with open(tmp_db, "rb") as f_in, gzip.open(gz_path, "wb", compresslevel=6) as f_out:
                shutil.copyfileobj(f_in, f_out, length=1024 * 1024)
        finally:
            tmp_db.unlink(missing_ok=True)
        backups = sorted(
            [p for p in backup_dir.glob("attachments_index_*.db*") if not p.name.startswith(".tmp_")],
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for old in backups[keep:]:
            try:
                old.unlink()
            except Exception:
                pass
        return gz_path

    def check_health(self, output_dir: Path) -> dict[str, Any]:
        self.migrate_rel_paths(output_dir)
        processed_mails = self.conn.execute("SELECT COUNT(*) FROM processed_mails").fetchone()[0]
        total_records = self.conn.execute("SELECT COUNT(*) FROM attachments").fetchone()[0]
        saved_rows = self.conn.execute(
            "SELECT id, store_id, entry_id, rel_path, saved_path, size_bytes, category, received_time FROM attachments WHERE status = 'saved'"
        ).fetchall()
        dup_records = self.conn.execute(
            "SELECT COUNT(*) FROM attachments WHERE status = 'duplicate'"
        ).fetchone()[0]

        present_files = 0
        present_bytes = 0
        missing_rows: list[tuple[int, str, str, str]] = []
        by_cat: dict[str, int] = {}
        by_year: dict[str, int] = {}

        for rid, sid, eid, rpath, spath, sz, cat, rtime in saved_rows:
            disk_p = self.resolve_disk_path(output_dir, rpath or "", spath or "")
            if disk_p is not None:
                present_files += 1
                present_bytes += int(sz or 0)
            else:
                missing_rows.append((rid, sid, eid, rpath or spath or ""))
            c_key = cat or "Other"
            by_cat[c_key] = by_cat.get(c_key, 0) + 1
            y_key = (rtime or "")[:4] or "unknown"
            by_year[y_key] = by_year.get(y_key, 0) + 1

        backup_dir = self.db_path.parent / "backups"
        backups = sorted(
            [p for p in backup_dir.glob("attachments_index_*.db*") if not p.name.startswith(".tmp_")],
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        ) if backup_dir.exists() else []

        return {
            "processed_mails": processed_mails,
            "total_records": total_records,
            "unique_db_files": len(saved_rows),
            "duplicate_records": dup_records,
            "present_on_disk": present_files,
            "present_bytes": present_bytes,
            "missing_on_disk": len(missing_rows),
            "missing_sample": [m[3] for m in missing_rows[:10]],
            "missing_rows": missing_rows,
            "by_category": dict(sorted(by_cat.items())),
            "by_year": dict(sorted(by_year.items())),
            "backup_count": len(backups),
            "latest_backup": str(backups[0]) if backups else None,
        }

    def repair_missing_files(self, output_dir: Path) -> dict[str, int]:
        health = self.check_health(output_dir)
        missing_rows = health["missing_rows"]
        if not missing_rows:
            return {"missing_files": 0, "mails_reset": 0, "attachments_removed": 0}

        missing_ids = [r[0] for r in missing_rows]
        mail_keys: set[tuple[str, str]] = {(r[1], r[2]) for r in missing_rows}

        placeholders = ",".join("?" for _ in missing_ids)
        md5_rows = self.conn.execute(
            f"SELECT DISTINCT md5 FROM attachments WHERE id IN ({placeholders}) AND md5 IS NOT NULL AND md5 != ''",
            missing_ids,
        ).fetchall()
        missing_md5s = [row[0] for row in md5_rows]

        if missing_md5s:
            m_ph = ",".join("?" for _ in missing_md5s)
            extra_mails = self.conn.execute(
                f"SELECT DISTINCT store_id, entry_id FROM attachments WHERE md5 IN ({m_ph})",
                missing_md5s,
            ).fetchall()
            for sid, eid in extra_mails:
                mail_keys.add((sid, eid))

        removed_att = 0
        for sid, eid in mail_keys:
            cur = self.conn.execute(
                "DELETE FROM attachments WHERE store_id = ? AND entry_id = ?",
                (sid, eid),
            )
            removed_att += cur.rowcount
            self.conn.execute(
                "DELETE FROM processed_mails WHERE store_id = ? AND entry_id = ?",
                (sid, eid),
            )

        self.conn.commit()
        return {
            "missing_files": len(missing_rows),
            "mails_reset": len(mail_keys),
            "attachments_removed": removed_att,
        }

    def is_mail_processed(self, store_id: str, entry_id: str) -> bool:
        cur = self.conn.execute(
            "SELECT 1 FROM processed_mails WHERE store_id = ? AND entry_id = ? LIMIT 1",
            (store_id, entry_id),
        )
        return cur.fetchone() is not None

    def find_existing_by_hash(
        self, md5_hash: str, sha256_hash: str, output_dir: Optional[Path] = None
    ) -> Optional[tuple[str, str]]:
        cur = self.conn.execute(
            "SELECT saved_path, COALESCE(rel_path, '') FROM attachments WHERE md5 = ? AND sha256 = ? AND status = 'saved' LIMIT 1",
            (md5_hash, sha256_hash),
        )
        row = cur.fetchone()
        if row:
            sp, rp = row[0] or "", row[1] or ""
            if output_dir is not None:
                found = self.resolve_disk_path(output_dir, rp, sp)
                if found is not None:
                    try:
                        rel_out = found.resolve().relative_to(output_dir.resolve()).as_posix()
                    except Exception:
                        rel_out = rp
                    return str(found), rel_out
            elif sp and os.path.exists(win_long_path(Path(sp))):
                return sp, rp
        return None

    def record_attachment(
        self,
        *,
        store_id: str,
        entry_id: str,
        account_name: str,
        folder_path: str,
        received_time: str,
        sender_email: str,
        sender_name: str,
        recipients: str,
        subject: str,
        category: str,
        original_filename: str,
        saved_path: str,
        rel_path: str,
        md5: str,
        sha256: str,
        size_bytes: int,
        status: str,
    ) -> None:
        self.conn.execute(
            """
            INSERT INTO attachments (
                store_id, entry_id, account_name, folder_path, received_time,
                sender_email, sender_name, recipients, subject, category, original_filename,
                saved_path, rel_path, md5, sha256, size_bytes, status, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                store_id, entry_id, account_name, folder_path, received_time,
                sender_email, sender_name, recipients, subject, category, original_filename,
                saved_path, rel_path, md5, sha256, size_bytes, status,
                dt.datetime.now().isoformat(timespec="seconds"),
            ),
        )

    def mark_mail_processed(
        self,
        *,
        store_id: str,
        entry_id: str,
        account_name: str,
        folder_path: str,
        subject: str,
        sender_email: str,
        sender_name: str,
        received_time: str,
        attachment_count: int,
    ) -> None:
        self.conn.execute(
            """
            INSERT OR REPLACE INTO processed_mails (
                store_id, entry_id, account_name, folder_path, subject,
                sender_email, sender_name, received_time, attachment_count, processed_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                store_id, entry_id, account_name, folder_path, subject,
                sender_email, sender_name, received_time, attachment_count,
                dt.datetime.now().isoformat(timespec="seconds"),
            ),
        )
        self.conn.commit()

    def export_csv(self, csv_path: Path) -> int:
        csv_path.parent.mkdir(parents=True, exist_ok=True)
        cur = self.conn.execute(
            """
            SELECT
                received_time, account_name, folder_path,
                sender_name, sender_email, COALESCE(recipients, ''), subject, category,
                original_filename, size_bytes, status, saved_path, md5, sha256
            FROM attachments
            ORDER BY received_time DESC, id DESC
            """
        )
        headers = [
            "received_time", "account_name", "folder_path",
            "sender_name", "sender_email", "recipients", "subject", "category",
            "original_filename", "size_bytes", "status", "saved_path", "md5", "sha256"
        ]
        count = 0
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            for row in cur:
                writer.writerow(row)
                count += 1
        return count

    def close(self) -> None:
        self.conn.close()


class OutlookExtractor:
    def __init__(self, config: dict[str, Any], args: argparse.Namespace) -> None:
        self.config = config
        self.args = args

        raw_out = Path(args.output or config["output_dir"])
        if not raw_out.is_absolute():
            base_dir = (
                Path(sys.executable).resolve().parent
                if getattr(sys, "frozen", False)
                else Path(__file__).resolve().parent
            )
            raw_out = (base_dir / raw_out).resolve()
        self.output_dir = raw_out
        self.index_dir = self.output_dir / "_index"
        self.tmp_dir = self.index_dir / "_tmp"
        self.folder_mode = args.mode or config.get("folder_mode", "year_category_sender")
        self.skip_public_folders = bool(config.get("skip_public_folders", True))
        self.deduplicate = (not args.no_dedup) and bool(config.get("deduplicate", True))
        self.skip_inline = bool(config.get("skip_inline_images", True))
        self.inline_max_kb = int(config.get("inline_image_max_kb", 150))
        self.max_subject_len = int(config.get("max_subject_length", 45))
        self.max_filename_len = int(config.get("max_filename_length", 100))

        self.ext_to_category: dict[str, str] = {}
        allowed_cats = config.get("allowed_categories", {})
        if isinstance(allowed_cats, dict):
            for cat_name, exts in allowed_cats.items():
                for ext in exts:
                    self.ext_to_category[ext.lower().strip()] = cat_name

        self.excluded_folders = {
            normalize_tr_lower(x) for x in config.get("excluded_folders", [])
        }
        self.public_domains = {
            d.lower().strip() for d in config.get("public_email_domains", [])
        }

        self.since_dt: Optional[dt.datetime] = None
        if args.since:
            self.since_dt = dt.datetime.strptime(args.since, "%Y-%m-%d")

        self.stats = Stats()
        self.limit_reached = False
        self.db: Optional[StateDB] = None

        self._setup_logging()

    def _setup_logging(self) -> None:
        self.logger = logging.getLogger("outlook_extractor")
        self.logger.setLevel(logging.INFO)
        self.logger.handlers.clear()

        console = logging.StreamHandler(sys.stdout)
        console.setLevel(logging.INFO)
        console.setFormatter(logging.Formatter("%(message)s"))
        self.logger.addHandler(console)

        if not self.args.dry_run:
            self.index_dir.mkdir(parents=True, exist_ok=True)
            err_handler = logging.FileHandler(
                self.index_dir / "errors.log", encoding="utf-8"
            )
            err_handler.setLevel(logging.WARNING)
            err_handler.setFormatter(
                logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
            )
            self.logger.addHandler(err_handler)

    def connect_outlook(self) -> Any:
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            return outlook.GetNamespace("MAPI")
        except Exception as exc:
            raise RuntimeError(
                "Outlook Classic'e bağlanılamadı. Lütfen Outlook Classic'in kurulu "
                f"ve açık olduğundan emin olun. Detay: {exc}"
            ) from exc

    def list_accounts(self) -> None:
        ns = self.connect_outlook()
        self.logger.info("Outlook Classic'te bulunan hesaplar / veri dosyaları:")
        for idx, store in enumerate(ns.Stores, start=1):
            try:
                name = store.DisplayName
                fp = getattr(store, "FilePath", "") or "-"
                self.logger.info(f"  {idx}. {name}  ({fp})")
            except Exception as exc:
                self.logger.warning(f"  {idx}. <okunamadı: {exc}>")

    def _build_target_dir(
        self,
        account_name: str,
        outlook_rel_parts: list[str],
        received_dt: dt.datetime,
        sender_dir: str,
        category: str,
    ) -> Path:
        acc_seg = sanitize_segment(account_name, max_len=60, fallback="account")
        year_seg = str(received_dt.year) if received_dt.year > 1970 else "unknown_year"
        cat_seg = sanitize_segment(category, max_len=40, fallback="Other")

        if self.folder_mode == "outlook_folders":
            safe_parts = [sanitize_segment(p, max_len=60) for p in outlook_rel_parts]
            return self.output_dir.joinpath(acc_seg, *safe_parts)
        if self.folder_mode == "sender_year":
            return self.output_dir / acc_seg / sender_dir / year_seg
        if self.folder_mode == "year_sender":
            return self.output_dir / acc_seg / year_seg / sender_dir
        return self.output_dir / acc_seg / year_seg / cat_seg / sender_dir

    def _unique_target_path(self, target_dir: Path, filename: str) -> Path:
        candidate = target_dir / filename
        if not os.path.exists(win_long_path(candidate)):
            return candidate
        stem = candidate.stem
        suffix = candidate.suffix
        counter = 2
        while True:
            alt = target_dir / f"{stem}_{counter}{suffix}"
            if not os.path.exists(win_long_path(alt)):
                return alt
            counter += 1

    def _iter_mail_items(self, folder: Any) -> Any:
        items = folder.Items
        try:
            restricted = items.Restrict(
                '@SQL="urn:schemas:httpmail:hasattachment" = 1'
            )
            for item in restricted:
                yield item
            return
        except Exception:
            pass

        for item in items:
            yield item

    def _process_mail(
        self,
        mail: Any,
        store_id: str,
        account_name: str,
        outlook_rel_parts: list[str],
    ) -> None:
        try:
            if getattr(mail, "Class", None) != OL_MAIL_CLASS:
                return
        except Exception:
            return

        try:
            entry_id = str(mail.EntryID)
        except Exception:
            return

        self.stats.mails_seen += 1

        if self.db and self.db.is_mail_processed(store_id, entry_id):
            self.stats.mails_skipped_already_done += 1
            return

        received_dt = parse_received_time(mail)
        if self.since_dt and received_dt < self.since_dt:
            return

        try:
            att_count = int(mail.Attachments.Count)
        except Exception as exc:
            self.stats.errors += 1
            self.logger.warning(f"Ek sayısı okunamadı ({account_name}): {exc}")
            return

        if att_count <= 0:
            return

        subject = ""
        try:
            subject = str(mail.Subject or "").strip()
        except Exception:
            pass

        sender_email, sender_name = resolve_sender_info(mail)
        recipients_parts: list[str] = []
        try:
            to_str = str(getattr(mail, "To", "") or "").strip()
            if to_str:
                recipients_parts.append(to_str)
            cc_str = str(getattr(mail, "CC", "") or "").strip()
            if cc_str:
                recipients_parts.append(f"CC: {cc_str}")
        except Exception:
            pass
        recipients_str = " | ".join(recipients_parts)[:500]
        sender_dir = sender_folder_name(sender_email, sender_name, self.public_domains)
        folder_path_str = "/".join(outlook_rel_parts)
        received_iso = received_dt.strftime("%Y-%m-%d %H:%M:%S")
        date_prefix = received_dt.strftime("%Y-%m-%d")
        subj_slug = slugify_subject(subject, max_len=self.max_subject_len)

        saved_in_mail = 0
        completed_all_attachments = True

        for idx in range(1, att_count + 1):
            if self.args.limit and (
                self.stats.attachments_saved + self.stats.attachments_duplicate
            ) >= self.args.limit:
                self.limit_reached = True
                completed_all_attachments = False
                break

            try:
                att = mail.Attachments.Item(idx)
                att_type = int(getattr(att, "Type", 0))
                if att_type not in (OL_BY_VALUE, OL_EMBEDDED_ITEM):
                    self.stats.attachments_skipped_unsupported += 1
                    continue

                raw_name = str(getattr(att, "FileName", "") or getattr(att, "DisplayName", "") or f"ek_{idx}")
                if att_type == OL_EMBEDDED_ITEM and not raw_name.lower().endswith(".msg"):
                    raw_name = f"{raw_name}.msg"

                ext = Path(raw_name).suffix.lower()
                if self.ext_to_category:
                    category = self.ext_to_category.get(ext)
                    if not category:
                        self.stats.attachments_skipped_extension += 1
                        continue
                else:
                    category = ext.lstrip(".").upper() or "Other"

                try:
                    size_bytes = int(getattr(att, "Size", 0) or 0)
                except Exception:
                    size_bytes = 0

                if self.skip_inline and att_type == OL_BY_VALUE and is_inline_signature_image(
                    att, raw_name, size_bytes, self.inline_max_kb
                ):
                    self.stats.attachments_skipped_inline += 1
                    continue

                target_dir = self._build_target_dir(
                    account_name, outlook_rel_parts, received_dt, sender_dir, category
                )

                clean_orig = sanitize_filename(raw_name, max_len=self.max_filename_len)
                final_filename = sanitize_filename(
                    f"{date_prefix}__{subj_slug}__{clean_orig}",
                    max_len=self.max_filename_len + 60,
                )

                if self.args.dry_run:
                    self.stats.attachments_saved += 1
                    saved_in_mail += 1
                    self.logger.info(
                        f"  [DRY-RUN][{category}] {target_dir / final_filename}  ({size_bytes // 1024} KB)"
                    )
                    continue

                self.tmp_dir.mkdir(parents=True, exist_ok=True)
                tmp_file = self.tmp_dir / f"{uuid.uuid4().hex}.tmp"
                try:
                    att.SaveAsFile(str(tmp_file))
                except Exception as save_exc:
                    self.stats.errors += 1
                    self.logger.warning(
                        f"Ek kaydedilemedi [{account_name} | {folder_path_str} | {subject} | {raw_name}]: {save_exc}"
                    )
                    if tmp_file.exists():
                        tmp_file.unlink(missing_ok=True)
                    continue

                actual_size = tmp_file.stat().st_size
                file_md5, file_sha256 = hash_file(tmp_file)

                existing_info = (
                    self.db.find_existing_by_hash(file_md5, file_sha256, self.output_dir)
                    if (self.deduplicate and self.db)
                    else None
                )

                if existing_info:
                    existing_path, existing_rel = existing_info
                    tmp_file.unlink(missing_ok=True)
                    self.stats.attachments_duplicate += 1
                    self.stats.bytes_dedup_saved += actual_size
                    if self.db:
                        self.db.record_attachment(
                            store_id=store_id,
                            entry_id=entry_id,
                            account_name=account_name,
                            folder_path=folder_path_str,
                            received_time=received_iso,
                            sender_email=sender_email,
                            sender_name=sender_name,
                            recipients=recipients_str,
                            subject=subject,
                            category=category,
                            original_filename=raw_name,
                            saved_path=existing_path,
                            rel_path=existing_rel,
                            md5=file_md5,
                            sha256=file_sha256,
                            size_bytes=actual_size,
                            status="duplicate",
                        )
                    continue

                os.makedirs(win_long_path(target_dir), exist_ok=True)
                final_path = self._unique_target_path(target_dir, final_filename)
                shutil.move(str(tmp_file), win_long_path(final_path))
                try:
                    final_rel = final_path.resolve().relative_to(self.output_dir.resolve()).as_posix()
                except Exception:
                    final_rel = os.path.relpath(final_path, self.output_dir).replace("\\", "/")

                self.stats.attachments_saved += 1
                self.stats.bytes_saved += actual_size
                saved_in_mail += 1
                if self.db:
                    self.db.record_attachment(
                        store_id=store_id,
                        entry_id=entry_id,
                        account_name=account_name,
                        folder_path=folder_path_str,
                        received_time=received_iso,
                        sender_email=sender_email,
                        sender_name=sender_name,
                        recipients=recipients_str,
                        subject=subject,
                        category=category,
                        original_filename=raw_name,
                        saved_path=str(final_path),
                        rel_path=final_rel,
                        md5=file_md5,
                        sha256=file_sha256,
                        size_bytes=actual_size,
                        status="saved",
                    )

                if self.stats.attachments_saved % 50 == 0:
                    self.logger.info(
                        f"  ... {self.stats.attachments_saved} ek kaydedildi ({format_size(self.stats.bytes_saved)}), "
                        f"{self.stats.attachments_duplicate} kopya atlandı ({format_size(self.stats.bytes_dedup_saved)} tasarruf)"
                    )

            except Exception as exc:
                self.stats.errors += 1
                self.logger.warning(
                    f"Ek işlenirken hata [{account_name} | {folder_path_str} | {subject}]: {exc}"
                )

        if self.db and completed_all_attachments:
            self.db.mark_mail_processed(
                store_id=store_id,
                entry_id=entry_id,
                account_name=account_name,
                folder_path=folder_path_str,
                subject=subject,
                sender_email=sender_email,
                sender_name=sender_name,
                received_time=received_iso,
                attachment_count=saved_in_mail,
            )

    def _walk_folder(
        self,
        folder: Any,
        store_id: str,
        account_name: str,
        parent_parts: list[str],
    ) -> None:
        if self.limit_reached:
            return

        try:
            folder_name = str(folder.Name or "").strip()
        except Exception:
            return

        if parent_parts:
            if normalize_tr_lower(folder_name) in self.excluded_folders:
                return
            try:
                if int(getattr(folder, "DefaultItemType", OL_MAIL_ITEM_TYPE)) != OL_MAIL_ITEM_TYPE:
                    return
            except Exception:
                pass

        current_parts = parent_parts + ([folder_name] if parent_parts else [])
        rel_path = "/".join(current_parts) if current_parts else "(Root)"

        folder_filter = (self.args.folder or "").strip().lower()
        should_scan_items = bool(parent_parts) and (
            not folder_filter or folder_filter in rel_path.lower()
        )

        if should_scan_items:
            self.stats.folders_scanned += 1
            self.logger.info(f"[{account_name}] Klasör taranıyor: {rel_path}")
            try:
                for item in self._iter_mail_items(folder):
                    if self.limit_reached:
                        break
                    self._process_mail(item, store_id, account_name, current_parts)
            except Exception as exc:
                self.stats.errors += 1
                self.logger.warning(
                    f"Klasör okunamadı [{account_name} | {rel_path}]: {exc}"
                )

        try:
            subfolders = list(folder.Folders)
        except Exception:
            subfolders = []

        for sub in subfolders:
            if self.limit_reached:
                break
            next_parts = current_parts if parent_parts else [str(sub.Name or "")]
            if not parent_parts:
                sub_name = str(sub.Name or "").strip()
                if normalize_tr_lower(sub_name) in self.excluded_folders:
                    continue
                try:
                    if int(getattr(sub, "DefaultItemType", OL_MAIL_ITEM_TYPE)) != OL_MAIL_ITEM_TYPE:
                        continue
                except Exception:
                    pass
                self._walk_folder_node(sub, store_id, account_name, [sub_name])
            else:
                self._walk_folder_node(sub, store_id, account_name, current_parts + [str(sub.Name or "").strip()])

    def _walk_folder_node(
        self,
        folder: Any,
        store_id: str,
        account_name: str,
        rel_parts: list[str],
    ) -> None:
        if self.limit_reached:
            return

        folder_name = rel_parts[-1]
        if normalize_tr_lower(folder_name) in self.excluded_folders:
            return
        try:
            if int(getattr(folder, "DefaultItemType", OL_MAIL_ITEM_TYPE)) != OL_MAIL_ITEM_TYPE:
                return
        except Exception:
            pass

        rel_path = "/".join(rel_parts)
        folder_filter = (self.args.folder or "").strip().lower()
        if not folder_filter or folder_filter in rel_path.lower():
            self.stats.folders_scanned += 1
            self.logger.info(f"[{account_name}] Klasör: {rel_path}")
            try:
                for item in self._iter_mail_items(folder):
                    if self.limit_reached:
                        break
                    self._process_mail(item, store_id, account_name, rel_parts)
            except Exception as exc:
                self.stats.errors += 1
                self.logger.warning(
                    f"Klasör okunamadı [{account_name} | {rel_path}]: {exc}"
                )

        try:
            subfolders = list(folder.Folders)
        except Exception:
            subfolders = []

        for sub in subfolders:
            if self.limit_reached:
                break
            try:
                sub_name = str(sub.Name or "").strip()
            except Exception:
                continue
            self._walk_folder_node(sub, store_id, account_name, rel_parts + [sub_name])

    def verify_md5_on_disk(self) -> None:
        self.logger.info("=" * 60)
        self.logger.info(f"MD5 Bütünlük ve Tekillik Kontrolü: {self.output_dir}")
        self.logger.info("=" * 60)

        seen_md5: dict[str, Path] = {}
        duplicates: list[tuple[Path, Path]] = []
        cat_counts: dict[str, int] = {}
        cat_bytes: dict[str, int] = {}
        total_files = 0
        total_bytes = 0

        for root, dirs, files in os.walk(win_long_path(self.output_dir)):
            dirs[:] = [d for d in dirs if d != "_index"]
            for fname in files:
                fpath = Path(root) / fname
                total_files += 1
                try:
                    fsize = os.path.getsize(win_long_path(fpath))
                    md5_hex, _ = hash_file(fpath)
                except Exception as exc:
                    self.logger.warning(f"Okunamadı: {fpath} ({exc})")
                    continue

                total_bytes += fsize
                ext = fpath.suffix.lower()
                cat = self.ext_to_category.get(ext, ext.lstrip(".").upper() or "Other")
                cat_counts[cat] = cat_counts.get(cat, 0) + 1
                cat_bytes[cat] = cat_bytes.get(cat, 0) + fsize

                if md5_hex in seen_md5:
                    duplicates.append((fpath, seen_md5[md5_hex]))
                else:
                    seen_md5[md5_hex] = fpath

        self.logger.info(f"  Toplam dosya (diskte)    : {total_files}")
        self.logger.info(f"  Benzersiz MD5 sayısı     : {len(seen_md5)}")
        self.logger.info(f"  Diskte kopya dosya       : {len(duplicates)}")
        self.logger.info(f"  Toplam disk kullanımı    : {format_size(total_bytes)}")
        self.logger.info("  Kategori dağılımı:")
        for cat in sorted(cat_counts.keys()):
            self.logger.info(
                f"    - {cat:<12}: {cat_counts[cat]:>5} dosya ({format_size(cat_bytes[cat])})"
            )
        if duplicates:
            self.logger.warning("\n  Tespit edilen kopyalar:")
            for dup_p, orig_p in duplicates[:20]:
                self.logger.warning(f"    KOPYA: {dup_p} == {orig_p}")
        else:
            self.logger.info("\n  SONUÇ: Diskteki tüm dosyalar %100 benzersiz (0 kopya).")
        self.logger.info("=" * 60)

    def list_folders(self) -> None:
        ns = self.connect_outlook()
        self.logger.info("Outlook Classic Klasör Ağacı ve Mail Sayıları:")
        for store in ns.Stores:
            try:
                account_name = str(store.DisplayName or "Outlook")
            except Exception:
                continue
            if self.skip_public_folders:
                try:
                    ex_store_type = int(getattr(store, "ExchangeStoreType", -1))
                except Exception:
                    ex_store_type = -1
                norm_acc = normalize_tr_lower(account_name)
                if (
                    ex_store_type == OL_EXCHANGE_PUBLIC_FOLDER
                    or norm_acc.startswith("ortak klasörler")
                    or norm_acc.startswith("public folders")
                ):
                    self.logger.info(f"\n[ATLANDI - Ortak Klasör] {account_name}")
                    continue

            self.logger.info(f"\n=== Hesap: {account_name} ===")
            try:
                root = store.GetRootFolder()
                for sub in root.Folders:
                    self._print_folder_tree(sub, [], 0)
            except Exception as exc:
                self.logger.warning(f"  Kök klasör okunamadı: {exc}")

    def _print_folder_tree(
        self, folder: Any, parent_parts: list[str], depth: int, parent_excluded: bool = False
    ) -> None:
        try:
            name = str(folder.Name or "").strip()
        except Exception:
            return
        try:
            item_type = int(getattr(folder, "DefaultItemType", OL_MAIL_ITEM_TYPE))
        except Exception:
            item_type = OL_MAIL_ITEM_TYPE

        if item_type != OL_MAIL_ITEM_TYPE:
            return

        rel_parts = parent_parts + [name]
        rel_path = "/".join(rel_parts)
        is_excluded = parent_excluded or (normalize_tr_lower(name) in self.excluded_folders)
        try:
            count = int(folder.Items.Count)
        except Exception:
            count = -1

        indent = "  " * depth
        status = " [HARİÇ]" if is_excluded else ""
        self.logger.info(f"  {indent}- {name} ({count} öğe){status}   [{rel_path}]")

        try:
            for sub in folder.Folders:
                self._print_folder_tree(sub, rel_parts, depth + 1, is_excluded)
        except Exception:
            pass

    def run(self) -> None:
        if self.args.list_accounts:
            self.list_accounts()
            return
        if self.args.list_folders:
            self.list_folders()
            return
        if self.args.verify_md5:
            self.verify_md5_on_disk()
            return

        if not self.args.dry_run:
            self.db = StateDB(self.index_dir / "attachments_index.db")
            self.db.migrate_rel_paths(self.output_dir)

        self.logger.info("=" * 60)
        self.logger.info("Outlook Classic Ek İndirme Aracı")
        self.logger.info(f"  Hedef Dizin   : {self.output_dir}")
        self.logger.info(f"  Klasör Modu   : {self.folder_mode}")
        self.logger.info(f"  Dry-Run       : {'EVET (dosya yazılmaz)' if self.args.dry_run else 'HAYIR'}")
        self.logger.info(f"  Tekrar Engel  : {'AÇIK' if self.deduplicate else 'KAPALI'}")
        self.logger.info(f"  İmza Filtresi : {'AÇIK' if self.skip_inline else 'KAPALI'} (<= {self.inline_max_kb} KB)")
        if self.args.limit:
            self.logger.info(f"  Test Limiti   : {self.args.limit} ek")
        if self.args.since:
            self.logger.info(f"  Tarih Filtresi: {self.args.since} ve sonrası")
        self.logger.info("=" * 60)

        try:
            ns = self.connect_outlook()
            account_filter = (self.args.account or "").strip().lower()

            for store in ns.Stores:
                if self.limit_reached:
                    break
                try:
                    account_name = str(store.DisplayName or "Outlook")
                    store_id = str(store.StoreID)
                except Exception as exc:
                    self.stats.errors += 1
                    self.logger.warning(f"Hesap bilgisi okunamadı: {exc}")
                    continue

                if account_filter and account_filter not in account_name.lower():
                    continue

                if self.skip_public_folders:
                    try:
                        ex_store_type = int(getattr(store, "ExchangeStoreType", -1))
                    except Exception:
                        ex_store_type = -1
                    norm_acc = normalize_tr_lower(account_name)
                    if (
                        ex_store_type == OL_EXCHANGE_PUBLIC_FOLDER
                        or norm_acc.startswith("ortak klasörler")
                        or norm_acc.startswith("public folders")
                    ):
                        self.logger.info(f"\n>>> Ortak klasör atlandı: {account_name}")
                        continue

                self.stats.accounts_scanned += 1
                self.logger.info(f"\n>>> Hesap taranıyor: {account_name}")
                try:
                    root = store.GetRootFolder()
                    self._walk_folder(root, store_id, account_name, [])
                except Exception as exc:
                    self.stats.errors += 1
                    self.logger.warning(f"Hesap kök klasörü açılamadı ({account_name}): {exc}")

        except KeyboardInterrupt:
            self.logger.info("\nKullanıcı tarafından durduruldu. İşlenen veriler kaydediliyor...")
        finally:
            if self.tmp_dir.exists():
                shutil.rmtree(self.tmp_dir, ignore_errors=True)
            if self.db:
                csv_path = self.index_dir / "index.csv"
                row_count = self.db.export_csv(csv_path)
                self.db.close()
                self.logger.info(f"\nCSV katalog güncellendi: {csv_path} ({row_count} kayıt)")

            self._print_summary()

    def _print_summary(self) -> None:
        self.logger.info("\n" + "=" * 60)
        self.logger.info("ÖZET")
        self.logger.info(f"  Taranan hesap            : {self.stats.accounts_scanned}")
        self.logger.info(f"  Taranan klasör           : {self.stats.folders_scanned}")
        self.logger.info(f"  İncelenen ekli mail      : {self.stats.mails_seen}")
        self.logger.info(f"  Önceden işlenmiş (atla)  : {self.stats.mails_skipped_already_done}")
        self.logger.info(f"  Kaydedilen tekil ek      : {self.stats.attachments_saved} ({format_size(self.stats.bytes_saved)})")
        self.logger.info(f"  Kopya (diskte tekil)     : {self.stats.attachments_duplicate} ({format_size(self.stats.bytes_dedup_saved)} tasarruf)")
        self.logger.info(f"  Atlanan format (img vb.) : {self.stats.attachments_skipped_extension}")
        self.logger.info(f"  Atlanan imza görseli     : {self.stats.attachments_skipped_inline}")
        self.logger.info(f"  Desteklenmeyen OLE ek    : {self.stats.attachments_skipped_unsupported}")
        self.logger.info(f"  Hata sayısı              : {self.stats.errors}")
        self.logger.info("=" * 60)

        if not self.args.dry_run:
            try:
                base_dir = (
                    Path(sys.executable).resolve().parent
                    if getattr(sys, "frozen", False)
                    else Path(__file__).resolve().parent
                )
                logs_dir = base_dir / "logs"
                logs_dir.mkdir(parents=True, exist_ok=True)
                summary = {
                    "finished_at": dt.datetime.now().isoformat(timespec="seconds"),
                    "output_dir": str(self.output_dir),
                    "folder_mode": self.folder_mode,
                    "accounts_scanned": self.stats.accounts_scanned,
                    "folders_scanned": self.stats.folders_scanned,
                    "mails_seen": self.stats.mails_seen,
                    "mails_skipped_already_done": self.stats.mails_skipped_already_done,
                    "attachments_saved": self.stats.attachments_saved,
                    "bytes_saved": self.stats.bytes_saved,
                    "attachments_duplicate": self.stats.attachments_duplicate,
                    "bytes_dedup_saved": self.stats.bytes_dedup_saved,
                    "attachments_skipped_extension": self.stats.attachments_skipped_extension,
                    "attachments_skipped_inline": self.stats.attachments_skipped_inline,
                    "attachments_skipped_unsupported": self.stats.attachments_skipped_unsupported,
                    "errors": self.stats.errors,
                }
                (logs_dir / "last_run_summary.json").write_text(
                    json.dumps(summary, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
            except Exception:
                pass


def load_config(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"Yapılandırma dosyası bulunamadı: {path}")
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Windows Outlook Classic üzerinden tüm e-posta eklerini indirir ve klasörler."
    )
    p.add_argument(
        "--config",
        default=str(Path(__file__).with_name("config.json")),
        help="Yapılandırma JSON dosyası (varsayılan: config.json)",
    )
    p.add_argument("--output", help="Eklerin kaydedileceği klasör (config.json'ı ezer)")
    p.add_argument(
        "--mode",
        choices=["year_category_sender", "year_sender", "outlook_folders", "sender_year"],
        help="Klasörleme düzeni",
    )
    p.add_argument("--account", help="Sadece adı bu metni içeren hesabı tara")
    p.add_argument("--folder", help="Sadece yolu bu metni içeren klasörü tara (örn: Gelen Kutusu)")
    p.add_argument("--since", help="Sadece bu tarih ve sonrası mailler (YYYY-AA-GG)")
    p.add_argument("--limit", type=int, help="Test için en fazla bu kadar ek işle")
    p.add_argument("--dry-run", action="store_true", help="Dosya kaydetmeden sadece önizleme yap")
    p.add_argument("--list-accounts", action="store_true", help="Outlook hesaplarını listele ve çık")
    p.add_argument("--list-folders", action="store_true", help="Tüm Outlook klasör ağacını ve öğe sayılarını listele")
    p.add_argument("--verify-md5", action="store_true", help="Diskteki tüm dosyaların MD5 tekilliğini ve kategori dağılımını doğrula")
    p.add_argument("--no-dedup", action="store_true", help="Aynı dosyaları tekrar indirmeyi engelleme")
    return p


def main() -> None:
    parser = build_arg_parser()
    args = parser.parse_args()
    config = load_config(Path(args.config))
    extractor = OutlookExtractor(config, args)
    extractor.run()


if __name__ == "__main__":
    main()

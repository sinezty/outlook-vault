#!/usr/bin/env python3

from __future__ import annotations

import concurrent.futures
import datetime as dt
import html
import logging
import os
import re
import sqlite3
import time
import zipfile
from pathlib import Path
from typing import Any

logging.getLogger("pypdf").setLevel(logging.ERROR)

SUPPORTED_EXTS = {".docx", ".xlsx", ".xlsm", ".pptx", ".vsdx", ".csv", ".pdf", ".xls", ".doc"}
MAX_TEXT_CHARS = 350_000
MAX_PDF_PAGES = 120

XML_TAG_RE = re.compile(r"<[^>]+>")
WS_RE = re.compile(r"\s+")
PRINTABLE_RUN_RE = re.compile(r"[A-Za-z0-9çÇğĞıİöÖşŞüÜ._:/@#\-+()\[\],;=%& ]{4,}")
TR_FOLD_TABLE = str.maketrans({
    "ç": "c", "Ç": "c",
    "ğ": "g", "Ğ": "g",
    "ı": "i", "İ": "i", "I": "i",
    "ö": "o", "Ö": "o",
    "ş": "s", "Ş": "s",
    "ü": "u", "Ü": "u",
})


def fold_tr(text: str) -> str:
    return text.translate(TR_FOLD_TABLE).lower()


def win_long_path(path: Path) -> str:
    resolved = str(path.resolve())
    if os.name == "nt" and not resolved.startswith("\\\\?\\") and len(resolved) >= 240:
        if resolved.startswith("\\\\"):
            return "\\\\?\\UNC\\" + resolved[2:]
        return "\\\\?\\" + resolved
    return resolved


def _extract_xml_zip(path: Path, prefixes: tuple[str, ...]) -> str:
    chunks: list[str] = []
    total = 0
    with zipfile.ZipFile(win_long_path(path), "r") as z:
        for name in z.namelist():
            if not name.endswith(".xml"):
                continue
            if not any(name.startswith(pref) for pref in prefixes):
                continue
            raw = z.read(name).decode("utf-8", errors="ignore")
            cleaned = html.unescape(XML_TAG_RE.sub(" ", raw))
            cleaned = WS_RE.sub(" ", cleaned).strip()
            if cleaned:
                chunks.append(cleaned)
                total += len(cleaned)
                if total >= MAX_TEXT_CHARS:
                    break
    return " ".join(chunks)[:MAX_TEXT_CHARS]


def _extract_csv(path: Path) -> str:
    with open(win_long_path(path), "rb") as f:
        raw = f.read(MAX_TEXT_CHARS)
    for enc in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
        try:
            return WS_RE.sub(" ", raw.decode(enc)).strip()[:MAX_TEXT_CHARS]
        except Exception:
            continue
    return ""


def _extract_pdf(path: Path) -> str:
    from pypdf import PdfReader

    reader = PdfReader(win_long_path(path))
    chunks: list[str] = []
    total = 0
    for page in reader.pages[:MAX_PDF_PAGES]:
        try:
            txt = page.extract_text() or ""
        except Exception:
            continue
        txt = WS_RE.sub(" ", txt).strip()
        if txt:
            chunks.append(txt)
            total += len(txt)
            if total >= MAX_TEXT_CHARS:
                break
    return " ".join(chunks)[:MAX_TEXT_CHARS]


def _extract_xls(path: Path) -> str:
    import xlrd

    wb = xlrd.open_workbook(win_long_path(path), on_demand=True)
    chunks: list[str] = []
    total = 0
    try:
        for name in wb.sheet_names():
            sh = wb.sheet_by_name(name)
            for rx in range(sh.nrows):
                vals = []
                for cx in range(sh.ncols):
                    v = sh.cell_value(rx, cx)
                    if v not in ("", None):
                        vals.append(str(v).strip())
                if vals:
                    line = " ".join(vals)
                    chunks.append(line)
                    total += len(line)
                    if total >= MAX_TEXT_CHARS:
                        break
            wb.unload_sheet(name)
            if total >= MAX_TEXT_CHARS:
                break
    finally:
        wb.release_resources()
    return WS_RE.sub(" ", " ".join(chunks)).strip()[:MAX_TEXT_CHARS]


def _extract_doc(path: Path) -> str:
    import olefile

    lp = win_long_path(path)
    if zipfile.is_zipfile(lp):
        return _extract_xml_zip(path, ("word/document", "word/header", "word/footer"))

    raw_bytes = b""
    if olefile.isOleFile(lp):
        with olefile.OleFileIO(lp) as ole:
            if ole.exists("WordDocument"):
                raw_bytes = ole.openstream("WordDocument").read(2_500_000)
    else:
        with open(lp, "rb") as f:
            raw_bytes = f.read(1_500_000)

    if not raw_bytes:
        return ""

    parts: list[str] = []
    try:
        u16 = raw_bytes.decode("utf-16le", errors="ignore")
        parts.extend(PRINTABLE_RUN_RE.findall(u16))
    except Exception:
        pass
    try:
        cp = raw_bytes.decode("cp1254", errors="ignore")
        parts.extend(PRINTABLE_RUN_RE.findall(cp))
    except Exception:
        pass

    seen: set[str] = set()
    deduped: list[str] = []
    total = 0
    for seg in parts:
        s = WS_RE.sub(" ", seg).strip()
        if len(s) < 4 or s in seen:
            continue
        seen.add(s)
        deduped.append(s)
        total += len(s)
        if total >= MAX_TEXT_CHARS:
            break
    return " ".join(deduped)[:MAX_TEXT_CHARS]


def extract_document_text(task: tuple[str, str, str]) -> tuple[str, str, str, str, str]:
    md5_hex, rel_path, abs_path = task
    p = Path(abs_path)
    ext = p.suffix.lower()
    if ext not in SUPPORTED_EXTS:
        return (md5_hex, rel_path, ext, "unsupported", "")
    if not os.path.exists(win_long_path(p)):
        return (md5_hex, rel_path, ext, "missing", "")
    try:
        if ext == ".docx":
            txt = _extract_xml_zip(p, ("word/document", "word/header", "word/footer"))
        elif ext in (".xlsx", ".xlsm"):
            txt = _extract_xml_zip(p, ("xl/sharedStrings", "xl/worksheets/sheet"))
        elif ext == ".pptx":
            txt = _extract_xml_zip(p, ("ppt/slides/slide", "ppt/notesSlides/notesSlide"))
        elif ext == ".vsdx":
            txt = _extract_xml_zip(p, ("visio/pages/page",))
        elif ext == ".csv":
            txt = _extract_csv(p)
        elif ext == ".pdf":
            txt = _extract_pdf(p)
        elif ext == ".xls":
            txt = _extract_xls(p)
        elif ext == ".doc":
            txt = _extract_doc(p)
        else:
            return (md5_hex, rel_path, ext, "unsupported", "")

        status = "ok" if txt.strip() else "empty"
        return (md5_hex, rel_path, ext, status, txt)
    except Exception:
        return (md5_hex, rel_path, ext, "error", "")


def init_fts_db(fts_db_path: Path) -> sqlite3.Connection:
    fts_db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(fts_db_path))
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA synchronous=NORMAL;")
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS indexed_files (
            md5 TEXT PRIMARY KEY,
            rel_path TEXT,
            ext TEXT,
            char_count INTEGER DEFAULT 0,
            status TEXT NOT NULL,
            indexed_at TEXT NOT NULL
        );

        CREATE VIRTUAL TABLE IF NOT EXISTS docs_fts USING fts5(
            md5 UNINDEXED,
            content UNINDEXED,
            folded,
            tokenize='unicode61'
        );
        """
    )
    conn.commit()
    return conn


def build_or_update_fts(
    output_dir: Path,
    *,
    rebuild: bool = False,
    workers: int | None = None,
    quiet: bool = False,
) -> dict[str, Any]:
    index_dir = output_dir / "_index"
    main_db_path = index_dir / "attachments_index.db"
    fts_db_path = index_dir / "fts_index.db"

    if not main_db_path.exists():
        raise FileNotFoundError(f"Ana veritabanı bulunamadı: {main_db_path}")

    if rebuild and fts_db_path.exists():
        for suffix in ("", "-wal", "-shm"):
            p = Path(str(fts_db_path) + suffix)
            p.unlink(missing_ok=True)

    main_conn = sqlite3.connect(str(main_db_path))
    cols = {row[1] for row in main_conn.execute("PRAGMA table_info(attachments)").fetchall()}
    rel_expr = "COALESCE(rel_path, '')" if "rel_path" in cols else "''"
    saved_rows = main_conn.execute(
        f"SELECT DISTINCT md5, {rel_expr}, saved_path FROM attachments WHERE status='saved' AND md5 IS NOT NULL AND md5 != ''"
    ).fetchall()
    main_conn.close()

    fts_conn = init_fts_db(fts_db_path)
    already = {
        row[0]: row[1]
        for row in fts_conn.execute("SELECT md5, status FROM indexed_files").fetchall()
    }

    pending: list[tuple[str, str, str]] = []
    skipped_unsupported = 0
    for md5_hex, rel_path, saved_path in saved_rows:
        disk_p = (output_dir / Path(rel_path)) if rel_path else Path(saved_path or "")
        ext = disk_p.suffix.lower()
        prev_status = already.get(md5_hex)
        if prev_status is not None:
            if not (prev_status == "unsupported" and ext in SUPPORTED_EXTS):
                continue
        if ext not in SUPPORTED_EXTS:
            skipped_unsupported += 1
            fts_conn.execute(
                "INSERT OR REPLACE INTO indexed_files (md5, rel_path, ext, char_count, status, indexed_at) VALUES (?, ?, ?, 0, 'unsupported', ?)",
                (md5_hex, rel_path or "", ext, dt.datetime.now().isoformat(timespec="seconds")),
            )
            continue
        pending.append((md5_hex, rel_path or "", str(disk_p)))

    fts_conn.commit()

    if not pending:
        total_indexed = fts_conn.execute("SELECT COUNT(*) FROM indexed_files WHERE status='ok'").fetchone()[0]
        fts_conn.close()
        if not quiet:
            print(f"FTS5 indeksi zaten güncel ({total_indexed} belge metni indeksli).")
        return {"processed": 0, "ok": 0, "empty": 0, "error": 0, "total_ok": total_indexed}

    t0 = time.perf_counter()
    max_workers = workers or min(6, max(2, (os.cpu_count() or 4) - 1))
    use_processes = len(pending) >= 40

    if not quiet:
        print(
            f"FTS5 belge içi indeksleme başlıyor: {len(pending)} yeni belge "
            f"({max_workers} worker, {'multiprocess' if use_processes else 'thread'})..."
        )

    stats = {"processed": 0, "ok": 0, "empty": 0, "error": 0}
    batch_meta: list[tuple] = []
    batch_fts: list[tuple] = []
    now_iso = dt.datetime.now().isoformat(timespec="seconds")

    def flush_batch() -> None:
        if batch_meta:
            fts_conn.executemany(
                "INSERT OR REPLACE INTO indexed_files (md5, rel_path, ext, char_count, status, indexed_at) VALUES (?, ?, ?, ?, ?, ?)",
                batch_meta,
            )
            batch_meta.clear()
        if batch_fts:
            fts_conn.executemany(
                "INSERT INTO docs_fts (md5, content, folded) VALUES (?, ?, ?)",
                batch_fts,
            )
            batch_fts.clear()
        fts_conn.commit()

    pool_cls = (
        concurrent.futures.ProcessPoolExecutor
        if use_processes
        else concurrent.futures.ThreadPoolExecutor
    )

    try:
        with pool_cls(max_workers=max_workers) as ex:
            for md5_hex, rel_path, ext, status, txt in ex.map(
                extract_document_text, pending, chunksize=8 if use_processes else 1
            ):
                stats["processed"] += 1
                if status == "ok":
                    stats["ok"] += 1
                    batch_fts.append((md5_hex, txt, fold_tr(txt)))
                elif status == "empty":
                    stats["empty"] += 1
                else:
                    stats["error"] += 1

                batch_meta.append((md5_hex, rel_path, ext, len(txt), status, now_iso))

                if len(batch_meta) >= 200:
                    flush_batch()
                    if not quiet:
                        elapsed = time.perf_counter() - t0
                        rate = stats["processed"] / max(elapsed, 0.1)
                        print(
                            f"  ... {stats['processed']}/{len(pending)} "
                            f"(ok={stats['ok']}, empty={stats['empty']}, err={stats['error']}, {rate:.1f} dosya/sn)"
                        )
    except KeyboardInterrupt:
        flush_batch()
        raise
    finally:
        flush_batch()

    total_ok = fts_conn.execute("SELECT COUNT(*) FROM indexed_files WHERE status='ok'").fetchone()[0]
    fts_conn.close()
    elapsed = time.perf_counter() - t0
    db_mb = fts_db_path.stat().st_size / (1024 * 1024) if fts_db_path.exists() else 0.0

    if not quiet:
        print(
            f"FTS5 indeksleme tamamlandı ({elapsed:.1f}s): "
            f"{stats['ok']} yeni belge indekslendi, {stats['empty']} boş/taranmış, {stats['error']} hata. "
            f"Toplam: {total_ok} belge ({db_mb:.1f} MB)."
        )

    stats["total_ok"] = total_ok
    stats["elapsed"] = round(elapsed, 1)
    stats["db_mb"] = round(db_mb, 1)
    return stats


def make_highlighted_snippet(content: str, folded_terms: list[str], radius: int = 120) -> str:
    if not content:
        return ""
    folded = fold_tr(content)
    hit_pos = -1
    for t in folded_terms:
        idx = folded.find(t)
        if idx != -1 and (hit_pos == -1 or idx < hit_pos):
            hit_pos = idx
    if hit_pos == -1:
        hit_pos = 0

    start = max(0, hit_pos - radius)
    end = min(len(content), hit_pos + radius + 60)
    raw_slice = content[start:end]
    prefix = "…" if start > 0 else ""
    suffix = "…" if end < len(content) else ""

    f_slice = fold_tr(raw_slice)
    if len(f_slice) != len(raw_slice):
        return prefix + html.escape(raw_slice) + suffix

    ranges: list[list[int]] = []
    for t in folded_terms:
        if not t:
            continue
        pos = 0
        while (pos := f_slice.find(t, pos)) != -1:
            ranges.append([pos, pos + len(t)])
            pos += len(t)

    if not ranges:
        return prefix + html.escape(raw_slice) + suffix

    ranges.sort(key=lambda r: r[0])
    merged = [ranges[0]]
    for s, e in ranges[1:]:
        if s <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], e)
        else:
            merged.append([s, e])

    out = [prefix]
    cur = 0
    for s, e in merged:
        out.append(html.escape(raw_slice[cur:s]))
        out.append("<mark>")
        out.append(html.escape(raw_slice[s:e]))
        out.append("</mark>")
        cur = e
    out.append(html.escape(raw_slice[cur:]))
    out.append(suffix)
    return "".join(out)


def search_fts(fts_db_path: Path, query: str, limit: int = 300) -> dict[str, Any]:
    raw_terms = [t for t in re.split(r"[\s,;]+", fold_tr(query.strip())) if t]
    if not raw_terms or not fts_db_path.exists():
        return {"ok": True, "md5s": [], "snippets": {}, "total": 0}

    safe_tokens = []
    for t in raw_terms:
        cleaned = t.replace('"', "")
        if cleaned:
            safe_tokens.append(f'"{cleaned}"*')
    if not safe_tokens:
        return {"ok": True, "md5s": [], "snippets": {}, "total": 0}

    fts_expr = " AND ".join(safe_tokens)
    conn = sqlite3.connect(str(fts_db_path))
    try:
        rows = conn.execute(
            "SELECT md5, content FROM docs_fts WHERE folded MATCH ? ORDER BY bm25(docs_fts) LIMIT ?",
            (fts_expr, limit),
        ).fetchall()
    finally:
        conn.close()

    md5s: list[str] = []
    snippets: dict[str, str] = {}
    for md5_hex, content in rows:
        md5s.append(md5_hex)
        snippets[md5_hex] = make_highlighted_snippet(content or "", raw_terms)

    return {"ok": True, "md5s": md5s, "snippets": snippets, "total": len(md5s)}


if __name__ == "__main__":
    import argparse
    import json

    p = argparse.ArgumentParser(description="SQLite FTS5 Belge İçi Metin İndeksleyici")
    p.add_argument("--config", default=str(Path(__file__).resolve().parent.parent / "config.json"))
    p.add_argument("--rebuild", action="store_true", help="FTS5 indeksini sıfırdan yeniden oluştur")
    p.add_argument("--workers", type=int, help="Paralel işlem sayısı")
    args = p.parse_args()

    cfg_path = Path(args.config)
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    out = Path(cfg["output_dir"])
    if not out.is_absolute():
        out = (cfg_path.resolve().parent / out).resolve()
    build_or_update_fts(out, rebuild=args.rebuild, workers=args.workers)

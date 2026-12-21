#!/usr/bin/env python3
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import shutil
import sqlite3
import sys
from pathlib import Path
from typing import Any

MANIFEST_JSON = {
    "name": "Outlook Vault",
    "short_name": "Outlook Vault",
    "description": "Local offline Outlook Classic attachment archive and full-text search",
    "start_url": "/index.html",
    "scope": "/",
    "display": "standalone",
    "background_color": "#f8fafc",
    "theme_color": "#ffffff",
    "icons": [
        {"src": "/_index/icon-192.png", "sizes": "192x192", "type": "image/png"},
        {"src": "/_index/icon-512.png", "sizes": "512x512", "type": "image/png"},
    ],
}

SW_JS_CONTENT = r'''self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (ev) => ev.waitUntil(self.clients.claim()));
self.addEventListener("fetch", (ev) => {
  if (ev.request.method !== "GET") return;
  ev.respondWith(fetch(ev.request));
});
'''

HTML_TEMPLATE = r'''<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<meta name="theme-color" content="#ffffff" />
<title>Outlook Vault</title>
<link rel="icon" type="image/png" href="_index/icon-192.png" />
<link rel="manifest" href="manifest.webmanifest" />
<style>
  :root {
    color-scheme: light;
    --bg: #f8fafc;
    --surface: #ffffff;
    --surface-subtle: #f1f5f9;
    --border: #e2e8f0;
    --border-strong: #cbd5e1;
    --border-subtle: #f1f5f9;
    --text: #0f172a;
    --text-secondary: #475569;
    --text-muted: #64748b;
    --primary: #2563eb;
    --primary-hover: #1d4ed8;
    --primary-subtle: #eff6ff;
    --row-hover: #f8fafc;
    --row-selected: #eff6ff;
    --star-idle: #cbd5e1;
    --mark-bg: #fef08a;
    --mark-fg: #0f172a;
    --shadow-pop: 0 10px 28px rgba(15, 23, 42, 0.12);
    --radius: 6px;
  }

  * { box-sizing: border-box; scrollbar-width: thin; scrollbar-color: var(--border-strong) transparent; }
  ::-webkit-scrollbar { width: 8px; height: 8px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: var(--border-strong); border-radius: 4px; }
  ::-webkit-scrollbar-thumb:hover { background: var(--text-muted); }

  html, body {
    margin: 0; padding: 0; height: 100%;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Inter, Roboto, sans-serif;
    background: var(--bg); color: var(--text);
    font-size: 13px; line-height: 1.4;
    -webkit-font-smoothing: antialiased;
  }
  .app { display: flex; flex-direction: column; height: 100vh; overflow: hidden; }

  header {
    height: 46px; padding: 0 16px;
    background: var(--surface); border-bottom: 1px solid var(--border);
    display: flex; align-items: center; justify-content: space-between; gap: 16px;
    flex-shrink: 0;
  }
  .header-left { display: flex; align-items: baseline; gap: 14px; min-width: 0; }
  .header-left h1 { margin: 0; font-size: 14px; font-weight: 600; letter-spacing: -0.01em; color: var(--text); }
  .meta-line { font-size: 12px; color: var(--text-muted); font-variant-numeric: tabular-nums; white-space: nowrap; }
  .header-right { display: flex; align-items: center; gap: 8px; }

  .btn {
    height: 29px; padding: 0 9px;
    border: 1px solid var(--border); border-radius: var(--radius);
    background: var(--surface); color: var(--text-secondary);
    font-size: 12px; font-weight: 500; font-family: inherit;
    cursor: pointer; text-decoration: none; white-space: nowrap;
    display: inline-flex; align-items: center; justify-content: center; gap: 5px;
    transition: background-color 0.12s, border-color 0.12s, color 0.12s;
  }
  .btn:hover { background: var(--surface-subtle); color: var(--text); border-color: var(--border-strong); }
  .btn:disabled { opacity: 0.45; cursor: default; }
  .btn.primary { background: var(--primary); border-color: var(--primary); color: #ffffff; }
  .btn.primary:hover { background: var(--primary-hover); border-color: var(--primary-hover); color: #ffffff; }

  .toolbar {
    padding: 7px 14px;
    background: var(--surface); border-bottom: 1px solid var(--border);
    display: flex; flex-wrap: wrap; align-items: center; gap: 6px;
    flex-shrink: 0;
  }
  .search-wrap { flex: 1 1 200px; position: relative; min-width: 170px; }
  .search-wrap input {
    width: 100%; height: 29px; padding: 0 26px 0 9px;
    border: 1px solid var(--border); border-radius: var(--radius);
    background: var(--bg); color: var(--text);
    font-size: 12.5px; font-family: inherit; outline: none;
    transition: border-color 0.12s, background-color 0.12s;
  }
  .search-wrap input:focus { border-color: var(--primary); background: var(--surface); }
  .search-clear {
    position: absolute; right: 6px; top: 50%; transform: translateY(-50%);
    background: none; border: none; color: var(--text-muted);
    cursor: pointer; font-size: 15px; line-height: 1; padding: 2px 4px; display: none;
  }
  .search-clear:hover { color: var(--text); }

  select {
    height: 29px; padding: 0 7px;
    border: 1px solid var(--border); border-radius: var(--radius);
    background: var(--surface); color: var(--text-secondary);
    font-size: 12px; font-family: inherit; outline: none; cursor: pointer;
  }
  select:hover { border-color: var(--border-strong); color: var(--text); }
  select:focus { border-color: var(--primary); color: var(--text); }

  label.check {
    height: 29px; padding: 0 8px;
    border: 1px solid var(--border); border-radius: var(--radius);
    background: var(--surface); color: var(--text-secondary);
    display: inline-flex; align-items: center; gap: 5px;
    font-size: 12px; cursor: pointer; user-select: none; white-space: nowrap;
  }
  label.check:hover { border-color: var(--border-strong); color: var(--text); }
  label.check input { margin: 0; accent-color: var(--primary); }

  .workspace {
    display: grid; grid-template-columns: minmax(0, 1fr) 340px;
    flex: 1; min-height: 0; overflow: hidden;
  }
  .grid-pane {
    display: flex; flex-direction: column; min-height: 0;
    background: var(--surface); border-right: 1px solid var(--border);
  }
  .grid-scroll { flex: 1; overflow: auto; }

  table { width: 100%; border-collapse: collapse; table-layout: fixed; }
  thead th {
    position: sticky; top: 0; z-index: 2;
    height: 32px; padding: 0 10px;
    background: var(--bg); border-bottom: 1px solid var(--border);
    text-align: left; font-size: 11px; font-weight: 600;
    color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.03em;
    user-select: none;
  }
  thead th[data-sort] { cursor: pointer; }
  thead th[data-sort]:hover { color: var(--text); }
  thead th.sorted { color: var(--text); }
  thead th.drag-over { box-shadow: inset 2px 0 0 var(--primary); background: var(--primary-subtle); }
  thead th.dragging-col { opacity: 0.45; }
  .sort-ind { margin-left: 4px; font-size: 10px; color: var(--primary); }

  .col-resizer {
    position: absolute; top: 0; right: 0; width: 6px; height: 100%;
    cursor: col-resize; z-index: 3;
  }
  .col-resizer::after {
    content: ""; position: absolute; top: 6px; bottom: 6px; right: 2px;
    width: 1px; background: var(--border); transition: background-color 0.12s, width 0.12s;
  }
  .col-resizer:hover::after, .col-resizer.dragging::after {
    width: 2px; background: var(--primary);
  }
  body.resizing, body.resizing * { cursor: col-resize !important; user-select: none !important; }

  tbody tr { height: 34px; border-bottom: 1px solid var(--border-subtle); cursor: pointer; }
  tbody tr:hover { background: var(--row-hover); }
  tbody tr.active { background: var(--row-selected); box-shadow: inset 2px 0 0 var(--primary); }
  tbody td {
    padding: 0 10px; vertical-align: middle;
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    color: var(--text);
  }
  td.num { font-variant-numeric: tabular-nums; color: var(--text-secondary); font-size: 12px; }
  td.muted { color: var(--text-secondary); }
  th.c-cat, td.c-cat, th.c-date, td.c-date { text-align: center; }
  th.c-size, td.c-size { text-align: right; }

  .tag {
    display: inline-block; padding: 1px 6px; border-radius: 4px;
    font-size: 10.5px; font-weight: 600; letter-spacing: 0.02em;
    background: var(--surface-subtle); color: var(--text-secondary);
    border: 1px solid var(--border);
  }
  .tag-PDF { background: #fef2f2; color: #b91c1c; border-color: #fecaca; }
  .tag-Excel { background: #f0fdf4; color: #15803d; border-color: #bbf7d0; }
  .tag-Word { background: #eff6ff; color: #1d4ed8; border-color: #bfdbfe; }
  .tag-PowerPoint { background: #fff7ed; color: #c2410c; border-color: #fed7aa; }
  .tag-Visio { background: #faf5ff; color: #7e22ce; border-color: #e9d5ff; }

  mark { background: var(--mark-bg); color: var(--mark-fg); padding: 0 1px; border-radius: 2px; }

  .statusbar {
    height: 36px; padding: 0 14px;
    background: var(--bg); border-top: 1px solid var(--border);
    display: flex; align-items: center; justify-content: space-between; gap: 12px;
    font-size: 12px; color: var(--text-muted); font-variant-numeric: tabular-nums;
    flex-shrink: 0;
  }
  .pager { display: flex; align-items: center; gap: 6px; }

  .inspector {
    background: var(--bg); overflow-y: auto; padding: 16px;
    display: flex; flex-direction: column; gap: 14px;
  }
  .inspector-empty { margin: auto; text-align: center; color: var(--text-muted); font-size: 12.5px; }
  .insp-head { display: flex; flex-direction: column; gap: 6px; }
  .insp-title { font-size: 14px; font-weight: 600; word-break: break-word; line-height: 1.35; }
  .insp-actions { display: flex; flex-wrap: wrap; gap: 6px; padding-bottom: 12px; border-bottom: 1px solid var(--border); }

  .dl { display: flex; flex-direction: column; gap: 10px; }
  .dl-row { display: flex; flex-direction: column; gap: 2px; }
  .dl-k { font-size: 11px; font-weight: 600; color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.03em; }
  .dl-v { font-size: 12.5px; color: var(--text); word-break: break-word; }
  .mono { font-family: ui-monospace, SFMono-Regular, Consolas, monospace; font-size: 11.5px; color: var(--text-secondary); }
  .insp-link {
    border: none; background: none; padding: 0; margin: 0;
    font: inherit; color: var(--primary); cursor: pointer; text-align: left;
  }
  .insp-link:hover { text-decoration: underline; }

  .related { padding-top: 12px; border-top: 1px solid var(--border); display: flex; flex-direction: column; gap: 6px; }
  .rel-item {
    padding: 7px 9px; border-radius: var(--radius);
    background: var(--surface); border: 1px solid var(--border);
    font-size: 11.5px; line-height: 1.4;
  }
  .rel-item.clickable { cursor: pointer; display: flex; align-items: center; justify-content: space-between; gap: 8px; }
  .rel-item.clickable:hover { border-color: var(--primary); background: var(--primary-subtle); }
  .rel-item .rel-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; flex: 1; min-width: 0; color: var(--text); }
  .rel-item .rel-meta { color: var(--text-muted); font-variant-numeric: tabular-nums; white-space: nowrap; }

  .snippet-box {
    padding: 8px 10px; border-radius: var(--radius);
    background: var(--surface); border: 1px solid var(--border);
    font-size: 12px; line-height: 1.5; color: var(--text-secondary);
    word-break: break-word;
  }
  .note-wrap { display: flex; flex-direction: column; gap: 6px; }
  .note-input {
    width: 100%; min-height: 54px; max-height: 140px; resize: vertical;
    padding: 7px 9px; border-radius: var(--radius);
    border: 1px solid var(--border); background: var(--surface);
    color: var(--text); font-family: inherit; font-size: 12.5px; line-height: 1.45;
    outline: none;
  }
  .note-input:focus { border-color: var(--primary); }
  .note-bar { display: flex; justify-content: flex-end; gap: 6px; }

  .col-picker-wrap { position: relative; }
  .col-popover {
    position: fixed; z-index: 45; min-width: 190px; padding: 6px;
    background: var(--surface); border: 1px solid var(--border-strong);
    border-radius: var(--radius); box-shadow: var(--shadow-pop);
    display: none; flex-direction: column; gap: 2px;
  }
  .col-popover.open { display: flex; }
  .col-opt {
    display: flex; align-items: center; gap: 8px;
    padding: 5px 8px; border-radius: 4px; cursor: pointer;
    font-size: 12px; color: var(--text); user-select: none;
  }
  .col-opt:hover { background: var(--surface-subtle); }
  .col-opt input { margin: 0; accent-color: var(--primary); }
  .col-sep { height: 1px; background: var(--border); margin: 4px 0; }
  .col-reset {
    border: none; background: none; text-align: left;
    padding: 5px 8px; border-radius: 4px; cursor: pointer;
    font-size: 12px; color: var(--text-secondary); font-family: inherit;
  }
  .col-reset:hover { background: var(--surface-subtle); color: var(--text); }

  .ctx-menu {
    position: fixed; z-index: 50; min-width: 196px; padding: 4px;
    background: var(--surface); border: 1px solid var(--border-strong);
    border-radius: var(--radius); box-shadow: var(--shadow-pop);
    display: none; flex-direction: column; gap: 1px;
  }
  .ctx-menu.open { display: flex; }
  .ctx-item {
    border: none; background: none; width: 100%; text-align: left;
    padding: 6px 10px; border-radius: 4px; cursor: pointer;
    font-size: 12.5px; color: var(--text); font-family: inherit;
    display: flex; align-items: center; justify-content: space-between;
  }
  .ctx-item:hover { background: var(--primary-subtle); color: var(--primary); }
  .ctx-sep { height: 1px; background: var(--border); margin: 3px 4px; }

  td.c-chk, th.c-chk { width: 30px; text-align: center; padding: 0 4px; }
  td.c-chk input, th.c-chk input { margin: 0; accent-color: var(--primary); cursor: pointer; vertical-align: middle; }
  td.c-star, th.c-star { width: 28px; text-align: center; padding: 0 2px; }
  .star-btn {
    border: none; background: none; cursor: pointer; padding: 0 2px;
    font-size: 14px; line-height: 1; color: var(--star-idle);
    transition: color 0.12s;
  }
  .star-btn:hover, .star-btn.on { color: #f59e0b; }

  .sel-bar { display: none; align-items: center; gap: 8px; }
  .sel-bar.show { display: inline-flex; }

  table.hide-c-date .c-date,
  table.hide-c-cat .c-cat,
  table.hide-c-file .c-file,
  table.hide-c-sender .c-sender,
  table.hide-c-recip .c-recip,
  table.hide-c-subject .c-subject,
  table.hide-c-folder .c-folder,
  table.hide-c-size .c-size { display: none !important; }

  .toast {
    position: fixed; bottom: 16px; right: 16px;
    background: var(--text); color: var(--surface);
    padding: 7px 12px; border-radius: var(--radius);
    font-size: 12px; font-weight: 500;
    opacity: 0; pointer-events: none; transition: opacity 0.16s; z-index: 60;
  }
  .toast.show { opacity: 1; }

  @media (max-width: 1280px) { .col-recip { display: none; } }
  @media (max-width: 1024px) {
    .workspace { grid-template-columns: 1fr; grid-template-rows: minmax(0, 1fr) 280px; }
    .grid-pane { border-right: none; border-bottom: 1px solid var(--border); }
  }
  @media (max-width: 720px) { .col-folder, .col-size { display: none; } }
</style>
</head>
<body>
<div class="app">
  <header>
    <div class="header-left">
      <h1 id="appTitle">Outlook Vault</h1>
      <span class="meta-line" id="statsLine"></span>
    </div>
    <div class="header-right">
      <span class="meta-line" id="updatedAt"></span>
      <label class="check" id="autostartWrap" style="display:none;height:28px;"><input type="checkbox" id="fAutostart" /> <span id="lblAutostart">Başlangıçta Aç</span></label>
      <button class="btn" id="langBtn" type="button">EN</button>
    </div>
  </header>

  <div class="toolbar">
    <div class="search-wrap">
      <input id="q" type="text" placeholder="Ara..." autofocus />
      <button class="search-clear" id="qClear">×</button>
    </div>
    <select id="fYear"><option value="">Yıl</option></select>
    <select id="fCat"><option value="">Tür</option></select>
    <select id="fFolder"><option value="">Klasör</option></select>
    <label class="check"><input type="checkbox" id="fUnique" /> <span id="lblUnique">Tekil</span></label>
    <label class="check"><input type="checkbox" id="fStarred" /> <span id="lblStarred">Yıldızlı</span></label>
    <label class="check" id="ftsWrap" style="display:none;"><input type="checkbox" id="fContent" /> <span id="lblContent">Belge içi</span></label>
    <div class="col-picker-wrap">
      <button class="btn" id="colPickerBtn" type="button">Sütunlar</button>
    </div>
    <button class="btn" id="csvBtn">CSV</button>
    <button class="btn" id="resetBtn">Temizle</button>
  </div>

  <div class="workspace">
    <div class="grid-pane">
      <div class="grid-scroll" id="gridScroll">
        <table id="dataTable">
          <thead>
            <tr>
              <th class="c-chk" style="width:30px;"><input type="checkbox" id="chkAll" /></th>
              <th class="c-star" style="width:28px;">★</th>
              <th class="c-date" data-sort="date" style="width:94px;"><span class="th-lbl">Tarih</span><span class="sort-ind"></span></th>
              <th class="c-cat" data-sort="cat" style="width:76px;"><span class="th-lbl">Tür</span><span class="sort-ind"></span></th>
              <th class="c-file" data-sort="file" style="width:23%;"><span class="th-lbl">Dosya</span><span class="sort-ind"></span></th>
              <th class="c-sender" data-sort="sender" style="width:15%;"><span class="th-lbl">Gönderen</span><span class="sort-ind"></span></th>
              <th class="c-recip col-recip" style="width:13%;"><span class="th-lbl">Alıcılar</span></th>
              <th class="c-subject" data-sort="subject" style="width:25%;"><span class="th-lbl">Konu</span><span class="sort-ind"></span></th>
              <th class="c-folder col-folder" data-sort="folder" style="width:96px;"><span class="th-lbl">Klasör</span><span class="sort-ind"></span></th>
              <th class="c-size col-size" data-sort="size" style="width:74px;"><span class="th-lbl">Boyut</span><span class="sort-ind"></span></th>
            </tr>
          </thead>
          <tbody id="tbody"></tbody>
        </table>
      </div>
      <div class="statusbar">
        <div style="display:flex;align-items:center;gap:12px;">
          <span id="resultCount"></span>
          <div class="sel-bar" id="selBar">
            <span id="selCount"></span>
            <button class="btn primary" id="zipBtn" style="height:24px;padding:0 8px;">ZIP İndir</button>
            <button class="btn" id="selClearBtn" style="height:24px;padding:0 8px;">Seçimi Temizle</button>
          </div>
        </div>
        <div class="pager" id="pager"></div>
      </div>
    </div>

    <aside class="inspector" id="detailPane">
      <div class="inspector-empty" id="inspEmpty">Kayıt seçilmedi</div>
    </aside>
  </div>
</div>
<div class="col-popover" id="colPopover"></div>
<div class="ctx-menu" id="ctxMenu"></div>
<div class="toast" id="toast"></div>

<script src="_index/archive_data.js"></script>
<script>
(function() {
  const I18N = {
    tr: {
      locale: "tr-TR",
      searchPlaceholder: "Ara...",
      autostart: "Başlangıçta Aç",
      autostartOn: "Windows ile başlatma açık",
      autostartOff: "Windows ile başlatma kapalı",
      year: "Yıl",
      type: "Tür",
      folder: "Klasör",
      unique: "Tekil",
      starred: "Yıldızlı",
      inDoc: "Belge içi",
      columns: "Sütunlar",
      reset: "Temizle",
      resetCols: "Varsayılana Sıfırla",
      records: "kayıt",
      files: "dosya",
      results: "sonuç",
      searching: "Aranıyor...",
      noResults: "Sonuç bulunamadı",
      prev: "Önceki",
      next: "Sonraki",
      selected: "seçili",
      downloadZip: "ZIP İndir",
      clearSel: "Seçimi Temizle",
      noSelection: "Kayıt seçilmedi",
      open: "Aç",
      openMail: "Maili Aç",
      openMailCtx: "Outlook'ta Maili Aç",
      saveAs: "Farklı Kaydet",
      saveAsCtx: "Farklı Kaydet...",
      reveal: "Klasörde Göster",
      download: "İndir",
      copyPath: "Yolu Kopyala",
      copyFullPath: "Tam Yolu Kopyala",
      copyFileName: "Dosya Adını Kopyala",
      star: "Yıldızla",
      unstar: "Yıldızı Kaldır",
      starBtnOn: "★ Yıldızlı",
      starBtnOff: "☆ Yıldızla",
      noteLabel: "Not / Etiket",
      notePlaceholder: "#etiket veya kısa not...",
      saveNote: "Notu Kaydet",
      matchedText: "Eşleşen Metin",
      date: "Tarih",
      sender: "Gönderen",
      recipients: "Alıcılar",
      subject: "Konu",
      size: "Boyut",
      filePath: "Dosya Yolu",
      sameMailOthers: "Aynı Maildeki Diğer Ekler",
      relatedMails: "İlgili Mailler",
      toastSaved: "Kaydedildi",
      toastNoteSaved: "Not kaydedildi",
      toastNoteDeleted: "Not silindi",
      toastPathCopied: "Yol kopyalandı",
      toastNameCopied: "Dosya adı kopyalandı",
      toastZipPrep: "ZIP hazırlanıyor...",
      toastZipDone: "dosya ZIP olarak indirildi",
      toastZipErr: "ZIP oluşturulamadı",
      toastCsvDone: "kayıt dışa aktarıldı",
      toastErr: "İşlem başarısız",
      cols: {
        "c-date": "Tarih", "c-cat": "Tür", "c-file": "Dosya",
        "c-sender": "Gönderen", "c-recip": "Alıcılar", "c-subject": "Konu",
        "c-folder": "Klasör", "c-size": "Boyut"
      }
    },
    en: {
      locale: "en-US",
      searchPlaceholder: "Search...",
      autostart: "Start with Windows",
      autostartOn: "Start with Windows enabled",
      autostartOff: "Start with Windows disabled",
      year: "Year",
      type: "Type",
      folder: "Folder",
      unique: "Unique",
      starred: "Starred",
      inDoc: "Full-text",
      columns: "Columns",
      reset: "Reset",
      resetCols: "Reset to Defaults",
      records: "records",
      files: "files",
      results: "results",
      searching: "Searching...",
      noResults: "No results found",
      prev: "Previous",
      next: "Next",
      selected: "selected",
      downloadZip: "Download ZIP",
      clearSel: "Clear Selection",
      noSelection: "No item selected",
      open: "Open",
      openMail: "Open Mail",
      openMailCtx: "Open Original Mail in Outlook",
      saveAs: "Save As",
      saveAsCtx: "Save As...",
      reveal: "Show in Folder",
      download: "Download",
      copyPath: "Copy Path",
      copyFullPath: "Copy Full Path",
      copyFileName: "Copy File Name",
      star: "Star",
      unstar: "Remove Star",
      starBtnOn: "★ Starred",
      starBtnOff: "☆ Star",
      noteLabel: "Note / Tags",
      notePlaceholder: "#tag or short note...",
      saveNote: "Save Note",
      matchedText: "Matched Content",
      date: "Date",
      sender: "Sender",
      recipients: "Recipients",
      subject: "Subject",
      size: "Size",
      filePath: "File Path",
      sameMailOthers: "Other Attachments in Same Mail",
      relatedMails: "Related Emails",
      toastSaved: "Saved",
      toastNoteSaved: "Note saved",
      toastNoteDeleted: "Note removed",
      toastPathCopied: "Path copied",
      toastNameCopied: "File name copied",
      toastZipPrep: "Building ZIP...",
      toastZipDone: "files downloaded as ZIP",
      toastZipErr: "Could not create ZIP",
      toastCsvDone: "records exported",
      toastErr: "Operation failed",
      cols: {
        "c-date": "Date", "c-cat": "Type", "c-file": "File",
        "c-sender": "Sender", "c-recip": "Recipients", "c-subject": "Subject",
        "c-folder": "Folder", "c-size": "Size"
      }
    }
  };

  let lang = localStorage.getItem("vault_lang") === "en" ? "en" : "tr";
  const T = () => I18N[lang];

  const DATA = window.ARCHIVE_DATA || { meta: {}, records: [] };
  const RECORDS = DATA.records || [];
  const PAGE_SIZE = 150;

  let localServerAvailable = false;
  let serverBaseDir = "";
  let ftsAvailable = false;
  let ftsMd5Set = null;
  let ftsSnippets = {};
  let ftsReqSeq = 0;
  let filtered = [];
  let page = 1;
  let selectedId = null;
  let sortCol = "date";
  let sortDir = "desc";
  const checkedIds = new Set();

  const STAR_KEY = "archive_stars";
  const starredSet = new Set();
  try {
    const savedStars = JSON.parse(localStorage.getItem(STAR_KEY) || "[]");
    if (Array.isArray(savedStars)) savedStars.forEach(k => starredSet.add(k));
  } catch (_) {}

  function starKey(r) { return r.md5 || String(r.id); }
  function isStarred(r) { return starredSet.has(starKey(r)); }
  function toggleStar(r) {
    const k = starKey(r);
    if (starredSet.has(k)) starredSet.delete(k);
    else starredSet.add(k);
    localStorage.setItem(STAR_KEY, JSON.stringify([...starredSet]));
  }

  function fullDiskPath(r) {
    const relWin = (r.rel_path || "").replace(/\//g, "\\");
    if (serverBaseDir && relWin) return serverBaseDir.replace(/[\\/]+$/, "") + "\\" + relWin;
    return relWin;
  }

  const NOTE_LOCAL_KEY = "archive_notes_local";
  const localNotes = {};
  try {
    Object.assign(localNotes, JSON.parse(localStorage.getItem(NOTE_LOCAL_KEY) || "{}"));
  } catch (_) {}

  function getNote(r) {
    const k = starKey(r);
    return (r.note !== undefined && r.note !== "") ? r.note : (localNotes[k] || "");
  }

  function rebuildHay(r) {
    r._hay = foldTr(
      `${r.file || ""} ${r.subject || ""} ${r.sender_name || ""} ${r.sender_email || ""} ${r.recipients || ""} ${r.folder || ""} ${r.cat || ""} ${r.year || ""} ${r.date || ""} ${r.rel_path || ""} ${getNote(r)}`
    );
  }

  async function saveNoteForRecord(r, text) {
    const clean = String(text || "").trim();
    const k = starKey(r);
    if (clean) localNotes[k] = clean;
    else delete localNotes[k];
    localStorage.setItem(NOTE_LOCAL_KEY, JSON.stringify(localNotes));
    for (const item of RECORDS) {
      if (starKey(item) === k) {
        item.note = clean;
        rebuildHay(item);
      }
    }
    if (localServerAvailable && r.md5) {
      try {
        const res = await fetch("/api/note", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ md5: r.md5, note: clean }),
        });
        const j = await res.json();
        showToast(j.ok ? (clean ? T().toastNoteSaved : T().toastNoteDeleted) : (j.error || T().toastErr));
        return;
      } catch (e) {
        showToast(e.message);
        return;
      }
    }
    showToast(clean ? T().toastNoteSaved : T().toastNoteDeleted);
  }

  async function openMailInOutlook(r) {
    if (!r || !localServerAvailable) return;
    try {
      const res = await fetch(`/api/open-mail?id=${encodeURIComponent(r.id)}`);
      const j = await res.json();
      if (!j.ok) showToast(j.error || T().toastErr);
    } catch (e) {
      showToast(e.message);
    }
  }

  const MIME_BY_EXT = {
    ".pdf": "application/pdf",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".doc": "application/msword",
    ".rtf": "application/rtf",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xls": "application/vnd.ms-excel",
    ".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.12",
    ".csv": "text/csv",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".ppt": "application/vnd.ms-powerpoint",
    ".vsdx": "application/vnd.ms-visio.drawing",
    ".vsd": "application/vnd.visio",
    ".zip": "application/zip",
    ".txt": "text/plain",
    ".json": "application/json",
    ".xml": "application/xml",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".svg": "image/svg+xml",
  };

  async function saveAsRecord(r) {
    if (!r || !r.rel_path) return;
    const dlUrl = localServerAvailable
      ? `/api/download?path=${encodeURIComponent(r.rel_path)}&name=${encodeURIComponent(r.file || "")}`
      : encodeRelUrl(r.rel_path);
    if (typeof window.showSaveFilePicker === "function" && localServerAvailable) {
      try {
        const cleanName = r.file || "document";
        const dotIdx = cleanName.lastIndexOf(".");
        const ext = dotIdx > 0 ? cleanName.slice(dotIdx).toLowerCase() : "";
        const opts = { suggestedName: cleanName };
        const mime = MIME_BY_EXT[ext];
        if (mime) {
          opts.types = [{ description: r.cat || "Document", accept: { [mime]: [ext] } }];
        }
        const handle = await window.showSaveFilePicker(opts);
        const res = await fetch(dlUrl);
        if (!res.ok) { showToast(T().toastErr); return; }
        const writable = await handle.createWritable();
        await res.body.pipeTo(writable);
        showToast(T().toastSaved);
        return;
      } catch (e) {
        if (e && e.name === "AbortError") return;
      }
    }
    const a = document.createElement("a");
    a.href = dlUrl;
    a.download = r.file || "file";
    a.click();
  }

  const byMd5 = new Map();
  const byMail = new Map();
  for (const r of RECORDS) {
    if (r.md5) {
      if (!byMd5.has(r.md5)) byMd5.set(r.md5, []);
      byMd5.get(r.md5).push(r);
    }
    if (r.m) {
      if (!byMail.has(r.m)) byMail.set(r.m, []);
      byMail.get(r.m).push(r);
    }
  }

  const $ = (id) => document.getElementById(id);
  const qEl = $("q"), qClear = $("qClear");
  const fYear = $("fYear"), fCat = $("fCat"), fFolder = $("fFolder"), fUnique = $("fUnique"), fStarred = $("fStarred"), fContent = $("fContent");
  const tbody = $("tbody"), pager = $("pager"), detailPane = $("detailPane"), dataTable = $("dataTable"), ctxMenu = $("ctxMenu"), chkAll = $("chkAll");

  const TR_MAP = {
    "ç":"c", "Ç":"c", "ğ":"g", "Ğ":"g", "ı":"i", "İ":"i", "I":"i",
    "ö":"o", "Ö":"o", "ş":"s", "Ş":"s", "ü":"u", "Ü":"u"
  };
  function foldTr(s) {
    return String(s || "")
      .replace(/[çÇğĞıİIöÖşŞüÜ]/g, ch => TR_MAP[ch] || ch)
      .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .toLowerCase();
  }

  function fmtSize(b) {
    if (!b && b !== 0) return "-";
    const u = ["B", "KB", "MB", "GB"];
    let v = Number(b), i = 0;
    while (v >= 1024 && i < u.length - 1) { v /= 1024; i++; }
    return (i === 0 ? v : v.toFixed(1)) + " " + u[i];
  }

  function esc(s) {
    return String(s || "").replace(/[&<>"']/g, m => ({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;","'":"&#39;"}[m]));
  }

  function highlight(text, foldedTerms) {
    const raw = String(text || "");
    if (!foldedTerms.length || !raw) return esc(raw);
    const folded = foldTr(raw);
    if (folded.length !== raw.length) return esc(raw);
    const ranges = [];
    for (const term of foldedTerms) {
      if (!term) continue;
      let idx = 0;
      while ((idx = folded.indexOf(term, idx)) !== -1) {
        ranges.push([idx, idx + term.length]);
        idx += term.length;
      }
    }
    if (!ranges.length) return esc(raw);
    ranges.sort((a, b) => a[0] - b[0]);
    const merged = [ranges[0]];
    for (let i = 1; i < ranges.length; i++) {
      const last = merged[merged.length - 1];
      if (ranges[i][0] <= last[1]) last[1] = Math.max(last[1], ranges[i][1]);
      else merged.push(ranges[i]);
    }
    let out = "", pos = 0;
    for (const [s, e] of merged) {
      out += esc(raw.slice(pos, s)) + "<mark>" + esc(raw.slice(s, e)) + "</mark>";
      pos = e;
    }
    out += esc(raw.slice(pos));
    return out;
  }

  function showToast(msg) {
    const t = $("toast");
    t.textContent = msg;
    t.classList.add("show");
    clearTimeout(t._timer);
    t._timer = setTimeout(() => t.classList.remove("show"), 1800);
  }

  function encodeRelUrl(rel) {
    return String(rel || "").split("/").map(encodeURIComponent).join("/");
  }

  async function openRecord(rec) {
    if (!rec || !rec.rel_path) return;
    if (localServerAvailable) {
      try {
        const res = await fetch(`/api/open?path=${encodeURIComponent(rec.rel_path)}`);
        const j = await res.json();
        if (!j.ok) showToast(j.error || T().toastErr);
      } catch (e) {
        showToast(e.message);
      }
    } else {
      window.open(encodeRelUrl(rec.rel_path), "_blank", "noopener");
    }
  }

  function applyLanguage() {
    const t = T();
    document.documentElement.lang = lang;
    $("langBtn").textContent = lang === "tr" ? "EN" : "TR";
    qEl.placeholder = t.searchPlaceholder;
    $("lblAutostart").textContent = t.autostart;
    $("lblUnique").textContent = t.unique;
    $("lblStarred").textContent = t.starred;
    $("lblContent").textContent = t.inDoc;
    $("colPickerBtn").textContent = t.columns;
    $("resetBtn").textContent = t.reset;
    $("zipBtn").textContent = t.downloadZip;
    $("selClearBtn").textContent = t.clearSel;
    if (fYear.options[0]) fYear.options[0].textContent = t.year;
    if (fCat.options[0]) fCat.options[0].textContent = t.type;
    if (fFolder.options[0]) fFolder.options[0].textContent = t.folder;

    for (const key of DEFAULT_COL_ORDER) {
      const th = dataTable.querySelector(`thead th.${key} .th-lbl`);
      if (th) th.textContent = t.cols[key];
    }

    const m = DATA.meta || {};
    $("statsLine").textContent = `${(m.total_records || RECORDS.length).toLocaleString(t.locale)} ${t.records} · ${(m.unique_files || 0).toLocaleString(t.locale)} ${t.files} · ${fmtSize(m.unique_bytes || 0)}`;
    $("updatedAt").textContent = m.generated_at || "";

    if (selectedId !== null) {
      const rec = RECORDS.find(x => x.id === selectedId);
      if (rec) renderDetail(rec);
    } else {
      detailPane.innerHTML = `<div class="inspector-empty">${esc(t.noSelection)}</div>`;
    }
    renderTable(getSearchTerms());
  }

  function initFilters() {
    const years = new Set(), cats = new Set(), folders = new Set();
    for (const r of RECORDS) {
      if (r.year) years.add(r.year);
      if (r.cat) cats.add(r.cat);
      if (r.folder) folders.add(r.folder);
    }
    [...years].sort((a,b) => b.localeCompare(a)).forEach(y => {
      fYear.insertAdjacentHTML("beforeend", `<option value="${esc(y)}">${esc(y)}</option>`);
    });
    [...cats].sort().forEach(c => {
      fCat.insertAdjacentHTML("beforeend", `<option value="${esc(c)}">${esc(c)}</option>`);
    });
    [...folders].sort().forEach(f => {
      fFolder.insertAdjacentHTML("beforeend", `<option value="${esc(f)}">${esc(f)}</option>`);
    });
  }

  function getSearchTerms() {
    const rawQ = qEl.value.trim();
    return rawQ ? foldTr(rawQ).split(/[\s,;]+/).filter(Boolean) : [];
  }

  async function runFtsIfNeeded() {
    const rawQ = qEl.value.trim();
    if (!ftsAvailable || !fContent.checked || rawQ.length < 2) {
      ftsMd5Set = null;
      ftsSnippets = {};
      applyFilter();
      return;
    }
    const seq = ++ftsReqSeq;
    $("resultCount").textContent = T().searching;
    try {
      const res = await fetch(`/api/fts?q=${encodeURIComponent(rawQ)}&limit=500`);
      const j = await res.json();
      if (seq !== ftsReqSeq) return;
      ftsMd5Set = new Set(j.md5s || []);
      ftsSnippets = j.snippets || {};
    } catch (_) {
      if (seq !== ftsReqSeq) return;
      ftsMd5Set = new Set();
      ftsSnippets = {};
    }
    applyFilter();
  }

  function applyFilter() {
    const rawQ = qEl.value.trim();
    qClear.style.display = rawQ ? "block" : "none";
    const terms = getSearchTerms();
    const y = fYear.value, c = fCat.value, fl = fFolder.value, onlyUnique = fUnique.checked, onlyStarred = fStarred.checked;
    const useFts = ftsAvailable && fContent.checked && rawQ.length >= 2 && ftsMd5Set !== null;

    filtered = RECORDS.filter(r => {
      if (onlyUnique && r.status !== "saved") return false;
      if (onlyStarred && !isStarred(r)) return false;
      if (y && r.year !== y) return false;
      if (c && r.cat !== c) return false;
      if (fl && r.folder !== fl) return false;
      if (useFts) {
        if (!r.md5 || !ftsMd5Set.has(r.md5)) return false;
      } else if (terms.length) {
        const hay = r._hay;
        for (const t of terms) {
          if (!hay.includes(t)) return false;
        }
      }
      return true;
    });

    const mul = sortDir === "asc" ? 1 : -1;
    filtered.sort((a, b) => {
      if (sortCol === "size") return ((a.size || 0) - (b.size || 0)) * mul;
      if (sortCol === "file") return (a.file || "").localeCompare(b.file || "", T().locale) * mul;
      if (sortCol === "sender") return (a.sender_name || a.sender_email || "").localeCompare(b.sender_name || b.sender_email || "", T().locale) * mul;
      if (sortCol === "subject") return (a.subject || "").localeCompare(b.subject || "", T().locale) * mul;
      if (sortCol === "cat") return (a.cat || "").localeCompare(b.cat || "", T().locale) * mul;
      if (sortCol === "folder") return (a.folder || "").localeCompare(b.folder || "", T().locale) * mul;
      return (a.date || "").localeCompare(b.date || "") * mul;
    });

    updateSortIndicators();
    page = 1;
    renderTable(terms);
  }

  function updateSortIndicators() {
    dataTable.querySelectorAll("thead th[data-sort]").forEach(th => {
      const ind = th.querySelector(".sort-ind");
      if (th.dataset.sort === sortCol) {
        th.classList.add("sorted");
        if (ind) ind.textContent = sortDir === "asc" ? "↑" : "↓";
      } else {
        th.classList.remove("sorted");
        if (ind) ind.textContent = "";
      }
    });
  }

  const COL_DEFS = {
    "c-date":    { sort: "date",    defW: "94px", cls: "c-date num",                render: (r)        => esc((r.date || "").slice(0, 10)) },
    "c-cat":     { sort: "cat",     defW: "76px", cls: "c-cat",                     render: (r)        => `<span class="tag tag-${esc(r.cat)}">${esc(r.cat)}</span>` },
    "c-file":    { sort: "file",    defW: "23%",  cls: "c-file",                    render: (r, terms) => highlight(r.file, terms), title: r => r.file },
    "c-sender":  { sort: "sender",  defW: "15%",  cls: "c-sender muted",            render: (r, terms) => highlight(r.sender_name || r.sender_email || "-", terms), title: r => r.sender_email || r.sender_name || "-" },
    "c-recip":   { sort: null,      defW: "13%",  cls: "c-recip col-recip muted",   render: (r, terms) => highlight(r.recipients || "-", terms), title: r => r.recipients || "-" },
    "c-subject": { sort: "subject", defW: "25%",  cls: "c-subject",                 render: (r, terms) => highlight(r.subject || "-", terms), title: r => r.subject || "-" },
    "c-folder":  { sort: "folder",  defW: "96px", cls: "c-folder col-folder muted", render: (r, terms) => highlight(r.folder, terms), title: r => r.folder },
    "c-size":    { sort: "size",    defW: "74px", cls: "c-size col-size num",       render: (r)        => fmtSize(r.size) },
  };
  const DEFAULT_COL_ORDER = Object.keys(COL_DEFS);
  const ORDER_KEY = "archive_col_order";
  const WIDTH_KEY = "archive_col_widths_v2";
  const HIDE_KEY = "archive_col_hidden";

  let colOrder = [...DEFAULT_COL_ORDER];
  try {
    const savedOrd = JSON.parse(localStorage.getItem(ORDER_KEY) || "null");
    if (Array.isArray(savedOrd) && savedOrd.length === DEFAULT_COL_ORDER.length && savedOrd.every(k => COL_DEFS[k])) {
      colOrder = savedOrd;
    }
  } catch (_) {}

  function renderTable(terms) {
    const t = T();
    const total = filtered.length;
    const totalPages = Math.max(1, Math.ceil(total / PAGE_SIZE));
    if (page > totalPages) page = totalPages;
    const start = (page - 1) * PAGE_SIZE;
    const slice = filtered.slice(start, start + PAGE_SIZE);

    $("resultCount").textContent = `${total.toLocaleString(t.locale)} ${t.results}`;

    if (!slice.length) {
      tbody.innerHTML = `<tr><td colspan="10" style="text-align:center;padding:36px;color:var(--text-muted);">${esc(t.noResults)}</td></tr>`;
      pager.innerHTML = "";
      chkAll.checked = false;
      return;
    }

    tbody.innerHTML = slice.map(r => {
      const activeCls = r.id === selectedId ? "active" : "";
      const starred = isStarred(r);
      const checked = checkedIds.has(r.id);
      const dataCells = colOrder.map(key => {
        const def = COL_DEFS[key];
        const ttl = def.title ? ` title="${esc(def.title(r))}"` : "";
        return `<td class="${def.cls}"${ttl}>${def.render(r, terms)}</td>`;
      }).join("");
      return `
        <tr data-id="${r.id}" class="${activeCls}">
          <td class="c-chk"><input type="checkbox" class="row-chk" data-id="${r.id}" ${checked ? "checked" : ""} /></td>
          <td class="c-star"><button class="star-btn ${starred ? "on" : ""}" data-star-id="${r.id}" type="button">${starred ? "★" : "☆"}</button></td>
          ${dataCells}
        </tr>
      `;
    }).join("");

    chkAll.checked = slice.length > 0 && slice.every(r => checkedIds.has(r.id));
    updateSelectionBar();

    pager.innerHTML = totalPages > 1 ? `
      <button class="btn" id="pPrev" ${page <= 1 ? "disabled" : ""}>${esc(t.prev)}</button>
      <span>${page} / ${totalPages}</span>
      <button class="btn" id="pNext" ${page >= totalPages ? "disabled" : ""}>${esc(t.next)}</button>
    ` : "";

    if ($("pPrev")) $("pPrev").onclick = () => { page--; renderTable(terms); $("gridScroll").scrollTop = 0; };
    if ($("pNext")) $("pNext").onclick = () => { page++; renderTable(terms); $("gridScroll").scrollTop = 0; };
  }

  function renderDetail(r) {
    const t = T();
    selectedId = r.id;
    const relUrl = encodeRelUrl(r.rel_path);
    const siblings = (r.md5 && byMd5.get(r.md5)) || [r];
    const mailOthers = ((r.m && byMail.get(r.m)) || []).filter(x => x.id !== r.id);

    const sameMailHtml = mailOthers.length > 0 ? `
      <div class="related">
        <div class="dl-k">${esc(t.sameMailOthers)} (${mailOthers.length})</div>
        ${mailOthers.map(o => `
          <div class="rel-item clickable" data-jump-id="${o.id}" title="${esc(o.file)}">
            <span class="tag tag-${esc(o.cat)}">${esc(o.cat)}</span>
            <span class="rel-name">${esc(o.file)}</span>
            <span class="rel-meta">${fmtSize(o.size)}</span>
          </div>
        `).join("")}
      </div>
    ` : "";

    const actionBtns = localServerAvailable ? `
      <button class="btn primary" id="btnOpenApp">${esc(t.open)}</button>
      <button class="btn" id="btnOpenMail">${esc(t.openMail)}</button>
      <button class="btn" id="btnSaveAs">${esc(t.saveAs)}</button>
      <button class="btn" id="btnReveal">${esc(t.reveal)}</button>
    ` : `
      <a class="btn primary" href="${relUrl}" target="_blank" rel="noopener">${esc(t.open)}</a>
      <a class="btn" href="${relUrl}" download="${esc(r.file)}">${esc(t.download)}</a>
    `;

    const relatedHtml = siblings.length > 1 ? `
      <div class="related">
        <div class="dl-k">${esc(t.relatedMails)} (${siblings.length})</div>
        ${siblings.map(s => `
          <div class="rel-item">
            <div class="rel-meta">${esc((s.date || "").slice(0, 16))} · ${esc(s.folder)}</div>
            <div>${esc(s.subject || "-")}</div>
            <div class="rel-meta">${esc(s.sender_name || s.sender_email)}</div>
          </div>
        `).join("")}
      </div>
    ` : "";

    const snippetHtml = (r.md5 && ftsSnippets[r.md5]) ? `
      <div class="dl-row">
        <div class="dl-k">${esc(t.matchedText)}</div>
        <div class="snippet-box">${ftsSnippets[r.md5]}</div>
      </div>
    ` : "";

    detailPane.innerHTML = `
      <div class="insp-head">
        <div><span class="tag tag-${esc(r.cat)}">${esc(r.cat)}</span></div>
        <div class="insp-title">${esc(r.file)}</div>
      </div>
      <div class="insp-actions">
        ${actionBtns}
        <button class="btn" id="btnCopyPath">${esc(t.copyPath)}</button>
        <button class="btn" id="btnInspStar">${isStarred(r) ? esc(t.starBtnOn) : esc(t.starBtnOff)}</button>
      </div>
      <div class="dl">
        ${snippetHtml}
        <div class="dl-row">
          <div class="dl-k">${esc(t.noteLabel)}</div>
          <div class="note-wrap">
            <textarea class="note-input" id="noteInput" placeholder="${esc(t.notePlaceholder)}">${esc(getNote(r))}</textarea>
            <div class="note-bar"><button type="button" class="btn" id="btnSaveNote" style="height:25px;">${esc(t.saveNote)}</button></div>
          </div>
        </div>
        <div class="dl-row"><div class="dl-k">${esc(t.date)}</div><div class="dl-v num">${esc(r.date || "-")}</div></div>
        <div class="dl-row"><div class="dl-k">${esc(t.sender)}</div><div class="dl-v">${(r.sender_name || r.sender_email) ? `<button type="button" class="insp-link" id="btnFilterSender">${esc(r.sender_name || r.sender_email)}</button>` : "-"}${r.sender_email ? `<div class="mono">${esc(r.sender_email)}</div>` : ""}</div></div>
        <div class="dl-row"><div class="dl-k">${esc(t.recipients)}</div><div class="dl-v">${esc(r.recipients || "-")}</div></div>
        <div class="dl-row"><div class="dl-k">${esc(t.subject)}</div><div class="dl-v">${esc(r.subject || "-")}</div></div>
        <div class="dl-row"><div class="dl-k">${esc(t.folder)}</div><div class="dl-v">${r.folder ? `<button type="button" class="insp-link" id="btnFilterFolder">${esc(r.folder)}</button>` : "-"}</div></div>
        <div class="dl-row"><div class="dl-k">${esc(t.size)}</div><div class="dl-v num">${fmtSize(r.size)}</div></div>
        <div class="dl-row"><div class="dl-k">${esc(t.filePath)}</div><div class="dl-v mono">${esc(r.rel_path || "-")}</div></div>
        <div class="dl-row"><div class="dl-k">MD5</div><div class="dl-v mono">${esc(r.md5 || "-")}</div></div>
      </div>
      ${sameMailHtml}
      ${relatedHtml}
    `;

    detailPane.querySelectorAll("[data-jump-id]").forEach(el => {
      const targetId = Number(el.dataset.jumpId);
      el.addEventListener("click", () => selectRowById(targetId));
      el.addEventListener("dblclick", () => {
        const rec = selectRowById(targetId);
        if (rec) openRecord(rec);
      });
      el.addEventListener("contextmenu", (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        const rec = RECORDS.find(x => x.id === targetId);
        if (rec) openRecordContextMenu(rec, ev.clientX, ev.clientY);
      });
    });

    $("btnCopyPath").onclick = () => {
      navigator.clipboard?.writeText(fullDiskPath(r)).then(() => showToast(T().toastPathCopied));
    };
    $("btnInspStar").onclick = () => {
      toggleStar(r);
      renderTable(getSearchTerms());
      renderDetail(r);
    };
    if ($("btnFilterSender")) {
      $("btnFilterSender").onclick = () => {
        fContent.checked = false;
        ftsMd5Set = null; ftsSnippets = {};
        qEl.value = r.sender_email || r.sender_name || "";
        applyFilter();
      };
    }
    if ($("btnFilterFolder")) {
      $("btnFilterFolder").onclick = () => {
        fFolder.value = r.folder || "";
        applyFilter();
      };
    }

    $("btnSaveNote").onclick = () => saveNoteForRecord(r, $("noteInput").value);
    $("noteInput").addEventListener("keydown", (ev) => {
      if (ev.ctrlKey && ev.key === "Enter") {
        ev.preventDefault();
        saveNoteForRecord(r, $("noteInput").value);
      }
    });

    if (localServerAvailable) {
      $("btnOpenApp").onclick = () => openRecord(r);
      $("btnOpenMail").onclick = () => openMailInOutlook(r);
      $("btnSaveAs").onclick = () => saveAsRecord(r);
      $("btnReveal").onclick = async () => {
        const res = await fetch(`/api/reveal?path=${encodeURIComponent(r.rel_path)}`);
        const j = await res.json();
        if (!j.ok) showToast(j.error || T().toastErr);
      };
    }
  }

  for (const r of RECORDS) {
    rebuildHay(r);
  }

  function selectRowById(id) {
    const rec = RECORDS.find(x => x.id === id);
    if (!rec) return null;
    tbody.querySelectorAll("tr.active").forEach(el => el.classList.remove("active"));
    const tr = tbody.querySelector(`tr[data-id="${id}"]`);
    if (tr) {
      tr.classList.add("active");
      tr.scrollIntoView({ block: "nearest" });
    }
    renderDetail(rec);
    return rec;
  }

  function updateSelectionBar() {
    const bar = $("selBar");
    if (checkedIds.size > 0) {
      bar.classList.add("show");
      $("selCount").textContent = `${checkedIds.size} ${T().selected}`;
      $("zipBtn").style.display = localServerAvailable ? "inline-flex" : "none";
    } else {
      bar.classList.remove("show");
    }
  }

  tbody.addEventListener("click", (ev) => {
    const starBtn = ev.target.closest("button[data-star-id]");
    if (starBtn) {
      ev.stopPropagation();
      const rec = RECORDS.find(x => x.id === Number(starBtn.dataset.starId));
      if (rec) {
        toggleStar(rec);
        if (fStarred.checked) applyFilter();
        else renderTable(getSearchTerms());
        if (selectedId === rec.id) renderDetail(rec);
      }
      return;
    }
    const chk = ev.target.closest("input.row-chk");
    if (chk) {
      ev.stopPropagation();
      const id = Number(chk.dataset.id);
      if (chk.checked) checkedIds.add(id);
      else checkedIds.delete(id);
      updateSelectionBar();
      return;
    }
    const tr = ev.target.closest("tr[data-id]");
    if (tr) selectRowById(Number(tr.dataset.id));
  });

  chkAll.addEventListener("change", () => {
    tbody.querySelectorAll("input.row-chk").forEach(el => {
      const id = Number(el.dataset.id);
      el.checked = chkAll.checked;
      if (chkAll.checked) checkedIds.add(id);
      else checkedIds.delete(id);
    });
    updateSelectionBar();
  });

  $("selClearBtn").addEventListener("click", () => {
    checkedIds.clear();
    chkAll.checked = false;
    tbody.querySelectorAll("input.row-chk").forEach(el => { el.checked = false; });
    updateSelectionBar();
  });

  $("zipBtn").addEventListener("click", async () => {
    if (!checkedIds.size || !localServerAvailable) return;
    const items = [];
    const seenMd5 = new Set();
    for (const id of checkedIds) {
      const r = RECORDS.find(x => x.id === id);
      if (!r || !r.rel_path) continue;
      if (r.md5 && seenMd5.has(r.md5)) continue;
      if (r.md5) seenMd5.add(r.md5);
      items.push({ path: r.rel_path, name: r.file });
    }
    if (!items.length) return;
    showToast(T().toastZipPrep);
    try {
      const res = await fetch("/api/zip", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ items }),
      });
      if (!res.ok) { showToast(T().toastZipErr); return; }
      const blob = await res.blob();
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `outlook_vault_${new Date().toISOString().slice(0,10)}.zip`;
      a.click();
      URL.revokeObjectURL(a.href);
      showToast(`${items.length} ${T().toastZipDone}`);
    } catch (e) {
      showToast(e.message);
    }
  });

  function closeCtxMenu() { ctxMenu.classList.remove("open"); }
  function openRecordContextMenu(rec, clientX, clientY) {
    if (!rec) return;
    const t = T();
    const actions = [
      { label: t.open, fn: () => openRecord(rec) },
      ...(localServerAvailable ? [
        { label: t.openMailCtx, fn: () => openMailInOutlook(rec) },
        { label: t.reveal, fn: async () => {
          const res = await fetch(`/api/reveal?path=${encodeURIComponent(rec.rel_path)}`);
          const j = await res.json();
          if (!j.ok) showToast(j.error || t.toastErr);
        }},
      ] : []),
      { label: t.saveAsCtx, fn: () => saveAsRecord(rec) },
      { sep: true },
      { label: t.copyFullPath, fn: () => navigator.clipboard?.writeText(fullDiskPath(rec)).then(() => showToast(t.toastPathCopied)) },
      { label: t.copyFileName, fn: () => navigator.clipboard?.writeText(rec.file || "").then(() => showToast(t.toastNameCopied)) },
      { sep: true },
      { label: isStarred(rec) ? t.unstar : t.star, fn: () => {
        toggleStar(rec);
        if (fStarred.checked) applyFilter();
        else renderTable(getSearchTerms());
        if (selectedId !== null) {
          const cur = RECORDS.find(x => x.id === selectedId);
          if (cur) renderDetail(cur);
        }
      }},
    ];

    ctxMenu.innerHTML = "";
    for (const act of actions) {
      if (act.sep) {
        ctxMenu.insertAdjacentHTML("beforeend", `<div class="ctx-sep"></div>`);
        continue;
      }
      const b = document.createElement("button");
      b.type = "button";
      b.className = "ctx-item";
      b.textContent = act.label;
      b.onclick = () => { closeCtxMenu(); act.fn(); };
      ctxMenu.appendChild(b);
    }
    ctxMenu.classList.add("open");
    const mw = ctxMenu.offsetWidth || 200, mh = ctxMenu.offsetHeight || 220;
    const x = Math.min(clientX, window.innerWidth - mw - 8);
    const y = Math.min(clientY, window.innerHeight - mh - 8);
    ctxMenu.style.left = Math.max(8, x) + "px";
    ctxMenu.style.top = Math.max(8, y) + "px";
  }

  tbody.addEventListener("contextmenu", (ev) => {
    const tr = ev.target.closest("tr[data-id]");
    if (!tr) return;
    ev.preventDefault();
    const rec = selectRowById(Number(tr.dataset.id));
    openRecordContextMenu(rec, ev.clientX, ev.clientY);
  });

  document.addEventListener("click", (ev) => {
    if (!ev.target.closest("#ctxMenu")) closeCtxMenu();
    if (!ev.target.closest("#colPopover") && !ev.target.closest("#colPickerBtn")) $("colPopover").classList.remove("open");
  });
  document.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape") { closeCtxMenu(); $("colPopover").classList.remove("open"); }
  });

  tbody.addEventListener("dblclick", (ev) => {
    const tr = ev.target.closest("tr[data-id]");
    if (!tr) return;
    const rec = selectRowById(Number(tr.dataset.id));
    if (rec) openRecord(rec);
  });

  document.addEventListener("keydown", (ev) => {
    if (ev.key === "/" && document.activeElement !== qEl && document.activeElement?.tagName !== "TEXTAREA") {
      ev.preventDefault(); qEl.focus(); qEl.select(); return;
    }
    if (ev.key === "Escape" && document.activeElement === qEl) {
      qEl.value = ""; applyFilter(); return;
    }
    if (document.activeElement === qEl || document.activeElement?.tagName === "TEXTAREA") return;
    if (ev.key === "ArrowDown" || ev.key === "ArrowUp") {
      ev.preventDefault();
      const rows = [...tbody.querySelectorAll("tr[data-id]")];
      if (!rows.length) return;
      const idx = rows.findIndex(r => Number(r.dataset.id) === selectedId);
      const next = ev.key === "ArrowDown" ? Math.min(rows.length - 1, idx + 1) : Math.max(0, idx - 1);
      selectRowById(Number(rows[next].dataset.id));
    } else if (ev.key === "Enter" && selectedId !== null) {
      const rec = RECORDS.find(x => x.id === selectedId);
      if (rec) openRecord(rec);
    }
  });

  let debounceTimer = null;
  qEl.addEventListener("input", () => {
    clearTimeout(debounceTimer);
    debounceTimer = setTimeout(() => {
      if (ftsAvailable && fContent.checked) runFtsIfNeeded();
      else applyFilter();
    }, ftsAvailable && fContent.checked ? 180 : 80);
  });
  qClear.addEventListener("click", () => { qEl.value = ""; ftsMd5Set = null; ftsSnippets = {}; applyFilter(); qEl.focus(); });
  fContent.addEventListener("change", () => runFtsIfNeeded());
  [fYear, fCat, fFolder, fUnique, fStarred].forEach(el => el.addEventListener("change", applyFilter));

  dataTable.querySelectorAll("thead th[data-sort]").forEach(th => {
    th.addEventListener("click", (ev) => {
      if (ev.target.closest(".col-resizer")) return;
      const col = th.dataset.sort;
      if (sortCol === col) sortDir = sortDir === "desc" ? "asc" : "desc";
      else { sortCol = col; sortDir = (col === "date" || col === "size") ? "desc" : "asc"; }
      applyFilter();
    });
  });

  $("csvBtn").addEventListener("click", () => {
    if (!filtered.length) return;
    const cols = ["date","cat","file","sender_name","sender_email","recipients","subject","folder","size","status","rel_path","md5"];
    const headers = lang === "en"
      ? ["Date","Type","File","Sender","Email","Recipients","Subject","Folder","Size","Status","Path","MD5"]
      : ["Tarih","Tur","Dosya","Gonderen","E-posta","Alicilar","Konu","Klasor","Boyut","Durum","Yol","MD5"];
    const csvCell = v => '"' + String(v ?? "").replace(/"/g, '""') + '"';
    const lines = [headers.map(csvCell).join(",")];
    for (const r of filtered) lines.push(cols.map(k => csvCell(r[k])).join(","));
    const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `outlook_vault_${new Date().toISOString().slice(0,10)}.csv`;
    a.click();
    URL.revokeObjectURL(a.href);
    showToast(`${filtered.length} ${T().toastCsvDone}`);
  });

  $("resetBtn").addEventListener("click", () => {
    qEl.value = ""; fYear.value = ""; fCat.value = ""; fFolder.value = "";
    sortCol = "date"; sortDir = "desc"; fUnique.checked = false; fStarred.checked = false; fContent.checked = false;
    ftsMd5Set = null; ftsSnippets = {};
    applyFilter();
  });

  $("langBtn").addEventListener("click", () => {
    lang = lang === "tr" ? "en" : "tr";
    localStorage.setItem("vault_lang", lang);
    applyLanguage();
  });

  if (location.protocol.startsWith("http")) {
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker.register("/sw.js").catch(() => {});
    }
    fetch("/api/ping").then(r => r.json()).then(j => {
      if (j && j.ok) {
        localServerAvailable = true;
        serverBaseDir = j.base_dir || "";
        if (j.fts) {
          ftsAvailable = true;
          $("ftsWrap").style.display = "inline-flex";
        }
        const asWrap = $("autostartWrap"), asChk = $("fAutostart");
        if (asWrap && asChk && typeof j.autostart === "boolean") {
          asWrap.style.display = "inline-flex";
          asChk.checked = j.autostart;
          asChk.onchange = async () => {
            try {
              const res = await fetch("/api/autostart", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ enabled: asChk.checked }),
              });
              const rj = await res.json();
              if (rj.ok) showToast(rj.enabled ? T().autostartOn : T().autostartOff);
              else { asChk.checked = !asChk.checked; showToast(rj.error || T().toastErr); }
            } catch (e) {
              asChk.checked = !asChk.checked;
              showToast(e.message);
            }
          };
        }
        updateSelectionBar();
        fetch("/api/notes").then(nr => nr.json()).then(nj => {
          if (nj && nj.ok && nj.notes) {
            for (const item of RECORDS) {
              if (item.md5 && nj.notes[item.md5]) {
                item.note = nj.notes[item.md5];
                rebuildHay(item);
              }
            }
            if (selectedId !== null) {
              const rec = RECORDS.find(x => x.id === selectedId);
              if (rec) renderDetail(rec);
            }
          }
        }).catch(() => {});
        if (selectedId !== null) {
          const rec = RECORDS.find(x => x.id === selectedId);
          if (rec) renderDetail(rec);
        }
      }
    }).catch(() => {});
  }

  function initColumnControls() {
    const table = dataTable;
    const theadRow = table.querySelector("thead tr");
    const fixedChk = theadRow.querySelector("th.c-chk");
    const fixedStar = theadRow.querySelector("th.c-star");
    const thByKey = {};
    for (const key of DEFAULT_COL_ORDER) {
      const el = theadRow.querySelector("th." + key);
      if (el) {
        el.dataset.colKey = key;
        thByKey[key] = el;
      }
    }

    let hiddenSet = new Set();
    try {
      const savedH = JSON.parse(localStorage.getItem(HIDE_KEY) || "[]");
      if (Array.isArray(savedH)) hiddenSet = new Set(savedH);
    } catch (_) {}

    function getAllThs() {
      return [fixedChk, fixedStar, ...colOrder.map(k => thByKey[k])].filter(Boolean);
    }

    function applyHeaderOrder() {
      theadRow.appendChild(fixedChk);
      theadRow.appendChild(fixedStar);
      for (const k of colOrder) {
        if (thByKey[k]) theadRow.appendChild(thByKey[k]);
      }
    }

    function applyHiddenClasses() {
      for (const key of DEFAULT_COL_ORDER) {
        table.classList.toggle("hide-" + key, hiddenSet.has(key));
      }
    }

    function syncTableWidth() {
      const total = getAllThs().reduce((acc, el) => {
        if (getComputedStyle(el).display === "none") return acc;
        const w = parseFloat(el.style.width);
        return acc + (Number.isFinite(w) ? w : el.offsetWidth);
      }, 0);
      if (total > 0) {
        table.style.width = Math.round(total) + "px";
        table.style.minWidth = "0";
      }
    }

    function loadSavedWidths() {
      try {
        const saved = JSON.parse(localStorage.getItem(WIDTH_KEY) || "null");
        if (saved && typeof saved === "object" && !Array.isArray(saved)) {
          for (const k of DEFAULT_COL_ORDER) {
            if (saved[k] && thByKey[k]) thByKey[k].style.width = saved[k] + "px";
          }
          syncTableWidth();
        }
      } catch (_) {}
    }

    function saveWidths() {
      const widths = {};
      for (const k of DEFAULT_COL_ORDER) {
        const th = thByKey[k];
        if (th) widths[k] = Math.round(parseFloat(th.style.width) || th.getBoundingClientRect().width);
      }
      localStorage.setItem(WIDTH_KEY, JSON.stringify(widths));
    }

    function resetColumns() {
      localStorage.removeItem(WIDTH_KEY);
      localStorage.removeItem(HIDE_KEY);
      localStorage.removeItem(ORDER_KEY);
      hiddenSet.clear();
      colOrder = [...DEFAULT_COL_ORDER];
      applyHeaderOrder();
      applyHiddenClasses();
      table.style.width = "100%";
      table.style.minWidth = "";
      fixedChk.style.width = "30px";
      fixedStar.style.width = "28px";
      for (const k of DEFAULT_COL_ORDER) {
        if (thByKey[k]) thByKey[k].style.width = COL_DEFS[k].defW;
      }
      renderColPopover();
      renderTable(getSearchTerms());
    }

    function openColPopoverAt(x, y) {
      closeCtxMenu();
      const pop = $("colPopover");
      renderColPopover();
      pop.classList.add("open");
      const pw = pop.offsetWidth || 195, ph = pop.offsetHeight || 280;
      pop.style.left = Math.max(8, Math.min(x, window.innerWidth - pw - 8)) + "px";
      pop.style.top = Math.max(8, Math.min(y, window.innerHeight - ph - 8)) + "px";
    }

    function renderColPopover() {
      const t = T();
      const pop = $("colPopover");
      pop.innerHTML = "";
      for (const key of colOrder) {
        const lbl = document.createElement("label");
        lbl.className = "col-opt";
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.checked = !hiddenSet.has(key);
        cb.onchange = () => {
          if (cb.checked) hiddenSet.delete(key);
          else hiddenSet.add(key);
          localStorage.setItem(HIDE_KEY, JSON.stringify([...hiddenSet]));
          applyHiddenClasses();
          if (localStorage.getItem(WIDTH_KEY)) syncTableWidth();
        };
        lbl.appendChild(cb);
        lbl.appendChild(document.createTextNode(t.cols[key]));
        pop.appendChild(lbl);
      }
      pop.insertAdjacentHTML("beforeend", `<div class="col-sep"></div>`);
      const rst = document.createElement("button");
      rst.type = "button";
      rst.className = "col-reset";
      rst.textContent = t.resetCols;
      rst.onclick = () => { resetColumns(); pop.classList.remove("open"); };
      pop.appendChild(rst);
    }

    $("colPickerBtn").addEventListener("click", (ev) => {
      ev.stopPropagation();
      const pop = $("colPopover");
      if (pop.classList.contains("open")) {
        pop.classList.remove("open");
        return;
      }
      const rect = ev.currentTarget.getBoundingClientRect();
      openColPopoverAt(rect.right - 190, rect.bottom + 4);
    });

    theadRow.addEventListener("contextmenu", (ev) => {
      ev.preventDefault();
      openColPopoverAt(ev.clientX, ev.clientY);
    });

    let dragSrcKey = null;
    for (const key of DEFAULT_COL_ORDER) {
      const th = thByKey[key];
      if (!th) continue;
      th.draggable = true;

      th.addEventListener("dragstart", (ev) => {
        if (document.body.classList.contains("resizing")) { ev.preventDefault(); return; }
        dragSrcKey = key;
        th.classList.add("dragging-col");
        ev.dataTransfer.effectAllowed = "move";
        ev.dataTransfer.setData("text/plain", key);
      });
      th.addEventListener("dragover", (ev) => {
        if (!dragSrcKey || dragSrcKey === key) return;
        ev.preventDefault();
        ev.dataTransfer.dropEffect = "move";
        th.classList.add("drag-over");
      });
      th.addEventListener("dragleave", () => th.classList.remove("drag-over"));
      th.addEventListener("drop", (ev) => {
        ev.preventDefault();
        th.classList.remove("drag-over");
        if (!dragSrcKey || dragSrcKey === key) return;
        const fromIdx = colOrder.indexOf(dragSrcKey);
        const toIdx = colOrder.indexOf(key);
        if (fromIdx === -1 || toIdx === -1) return;
        colOrder.splice(fromIdx, 1);
        colOrder.splice(toIdx, 0, dragSrcKey);
        localStorage.setItem(ORDER_KEY, JSON.stringify(colOrder));
        applyHeaderOrder();
        renderTable(getSearchTerms());
      });
      th.addEventListener("dragend", () => {
        dragSrcKey = null;
        getAllThs().forEach(el => el.classList.remove("dragging-col", "drag-over"));
      });

      const handle = document.createElement("div");
      handle.className = "col-resizer";
      th.appendChild(handle);

      handle.addEventListener("dblclick", (ev) => {
        ev.stopPropagation();
        localStorage.removeItem(WIDTH_KEY);
        table.style.width = "100%";
        table.style.minWidth = "";
        for (const k of DEFAULT_COL_ORDER) {
          if (thByKey[k]) thByKey[k].style.width = COL_DEFS[k].defW;
        }
      });

      handle.addEventListener("mousedown", (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        const thsNow = getAllThs();
        const visibleWidths = thsNow.map(el => el.offsetWidth);
        thsNow.forEach((el, i) => { if (visibleWidths[i] > 0) el.style.width = visibleWidths[i] + "px"; });
        syncTableWidth();

        const startX = ev.clientX;
        const startW = parseFloat(th.style.width) || th.offsetWidth;
        handle.classList.add("dragging");
        document.body.classList.add("resizing");

        function onMove(e) {
          const nextW = Math.max(44, startW + (e.clientX - startX));
          th.style.width = nextW + "px";
          syncTableWidth();
        }
        function onUp() {
          handle.classList.remove("dragging");
          document.body.classList.remove("resizing");
          document.removeEventListener("mousemove", onMove);
          document.removeEventListener("mouseup", onUp);
          saveWidths();
        }
        document.addEventListener("mousemove", onMove);
        document.addEventListener("mouseup", onUp);
      });
    }

    applyHeaderOrder();
    applyHiddenClasses();
    renderColPopover();
    loadSavedWidths();
  }

  initColumnControls();
  initFilters();
  applyLanguage();
  applyFilter();
})();
</script>
</body>
</html>
'''


def build_offline_ui(output_dir: Path) -> dict[str, Any]:
    index_dir = output_dir / "_index"
    db_path = index_dir / "attachments_index.db"
    if not db_path.exists():
        raise FileNotFoundError(f"Database not found: {db_path}")

    conn = sqlite3.connect(str(db_path))
    cols = {row[1] for row in conn.execute("PRAGMA table_info(attachments)").fetchall()}
    recip_expr = "COALESCE(recipients, '')" if "recipients" in cols else "''"
    rel_expr = "COALESCE(rel_path, '')" if "rel_path" in cols else "''"

    notes_map: dict[str, str] = {}
    has_notes_tbl = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='user_notes'"
    ).fetchone()
    if has_notes_tbl:
        for nm, nt in conn.execute("SELECT md5, note FROM user_notes").fetchall():
            if nm and nt:
                notes_map[nm] = nt

    cur = conn.execute(
        f"""
        SELECT
            id, store_id, entry_id, received_time, folder_path, sender_name, sender_email,
            {recip_expr} AS recipients, subject, category, original_filename,
            saved_path, {rel_expr} AS rel_path, md5, size_bytes, status
        FROM attachments
        ORDER BY received_time DESC, id DESC
        """
    )

    records: list[dict[str, Any]] = []
    mail_id_map: dict[tuple[str, str], int] = {}
    unique_files = 0
    unique_bytes = 0
    dup_count = 0

    output_resolved = output_dir.resolve()
    for row in cur:
        (
            rid, store_id, entry_id, received_time, folder_path, sender_name, sender_email,
            recipients, subject, category, orig_name, saved_path, stored_rel, md5_hex, size_bytes, status
        ) = row
        m_key = (store_id or "", entry_id or "")
        m_idx = mail_id_map.get(m_key)
        if m_idx is None:
            m_idx = len(mail_id_map) + 1
            mail_id_map[m_key] = m_idx

        rel_path = (stored_rel or "").replace("\\", "/")
        if not rel_path and saved_path:
            try:
                rel_path = Path(saved_path).resolve().relative_to(output_resolved).as_posix()
            except Exception:
                rel_path = os.path.relpath(saved_path, output_dir).replace("\\", "/")

        year = (received_time or "")[:4] if received_time else ""
        if status == "saved":
            unique_files += 1
            unique_bytes += int(size_bytes or 0)
        elif status == "duplicate":
            dup_count += 1

        records.append(
            {
                "id": rid,
                "m": m_idx,
                "date": received_time or "",
                "year": year,
                "folder": folder_path or "",
                "sender_name": sender_name or "",
                "sender_email": sender_email or "",
                "recipients": recipients or "",
                "subject": subject or "",
                "cat": category or "Other",
                "file": orig_name or "",
                "rel_path": rel_path,
                "md5": md5_hex or "",
                "note": notes_map.get(md5_hex or "", ""),
                "size": int(size_bytes or 0),
                "status": status or "saved",
            }
        )
    conn.close()

    payload = {
        "meta": {
            "generated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "total_records": len(records),
            "unique_files": unique_files,
            "unique_bytes": unique_bytes,
            "duplicate_records": dup_count,
        },
        "records": records,
    }

    data_js_path = index_dir / "archive_data.js"
    data_js_path.write_text(
        "window.ARCHIVE_DATA = " + json.dumps(payload, ensure_ascii=False) + ";\n",
        encoding="utf-8",
    )

    html_path = output_dir / "index.html"
    html_path.write_text(HTML_TEMPLATE, encoding="utf-8")

    old_html = output_dir / "arsiv.html"
    if old_html.exists():
        old_html.unlink(missing_ok=True)
    for old_helper in ("viewer.py", "arayuz_ac.bat"):
        p_old = output_dir / old_helper
        if p_old.exists():
            p_old.unlink(missing_ok=True)

    (output_dir / "manifest.webmanifest").write_text(
        json.dumps(MANIFEST_JSON, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (output_dir / "sw.js").write_text(SW_JS_CONTENT, encoding="utf-8")

    meipass = getattr(sys, "_MEIPASS", None)
    asset_roots = [
        Path(meipass) if meipass else None,
        Path(__file__).resolve().parent / "assets",
        Path(__file__).resolve().parent.parent / "dev" / "assets",
    ]
    for icon_name in ("icon-192.png", "icon-512.png"):
        for root in asset_roots:
            if root and (root / icon_name).exists():
                shutil.copy2(root / icon_name, index_dir / icon_name)
                break

    return payload["meta"]


def main() -> None:
    parser = argparse.ArgumentParser(description="Build offline Outlook Vault WebUI.")
    parser.add_argument(
        "--config",
        default=str(Path(__file__).with_name("config.json")),
        help="Path to config.json",
    )
    parser.add_argument("--output", help="Override output directory")
    args = parser.parse_args()

    cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
    out_dir = Path(args.output or cfg["output_dir"])
    if not out_dir.is_absolute():
        out_dir = (Path(args.config).resolve().parent / out_dir).resolve()
    meta = build_offline_ui(out_dir)
    print(
        f"UI updated: {out_dir / 'index.html'} "
        f"({meta['total_records']} records, {meta['unique_files']} unique files)"
    )


if __name__ == "__main__":
    main()

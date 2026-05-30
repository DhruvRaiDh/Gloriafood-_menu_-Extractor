#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import json
import mimetypes
import re
import threading
import time
import uuid
import webbrowser
from html import escape as html_escape
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse
from urllib.request import Request, urlopen

from foodbooking_menu_to_excel import (
    DEFAULT_URL,
    USER_AGENT,
    build_sheets,
    clean_text,
    fetch_json_from_api,
    fetch_rows_with_selenium,
    flatten_api_payload,
    write_xlsx,
)


APP_TITLE = "FoodBooking Extractor"
DEFAULT_OUTPUT_ROOT = Path.cwd() / "exports"
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp", ".avif"}
SESSIONS: dict[str, dict[str, Any]] = {}
SESSIONS_LOCK = threading.Lock()


def safe_name(value: str, fallback: str = "FoodBooking Restaurant") -> str:
    name = clean_text(value) or fallback
    for char in '<>:"/\\|?*':
        name = name.replace(char, "-")
    name = re.sub(r"\s+", " ", name).strip().rstrip(".")
    return name[:120] or fallback


def strip_currency_prefix(value: Any) -> str:
    text = clean_text(value)
    return re.sub(r"^[^\d\-+]*(?=\d)", "", text).strip()


def slugify(value: str, fallback: str = "image") -> str:
    value = clean_text(value).lower()
    value = re.sub(r"[^a-z0-9]+", "-", value)
    return value.strip("-")[:80] or fallback


def summary_value(data: dict[str, Any], field: str) -> str:
    for row in data.get("summary") or []:
        if clean_text(row.get("Field")).lower() == field.lower():
            return clean_text(row.get("Value"))
    return ""


def filtered_summary_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return [
        row
        for row in rows
        if clean_text(row.get("Field")).lower() != "currency"
    ]


def restaurant_name(data: dict[str, Any]) -> str:
    restaurant = data.get("restaurant") if isinstance(data.get("restaurant"), dict) else {}
    return clean_text(restaurant.get("name")) or summary_value(data, "Restaurant") or "FoodBooking Restaurant"


def short_rows(rows: list[dict[str, Any]], limit: int = 150) -> list[dict[str, Any]]:
    return rows[:limit]


def preview_item_rows(rows: list[dict[str, Any]], limit: int = 150) -> list[dict[str, Any]]:
    preview_rows: list[dict[str, Any]] = []
    for row in rows[:limit]:
        preview_row = dict(row)
        preview_row["Price"] = strip_currency_prefix(preview_row.get("Price"))
        preview_rows.append(preview_row)
    return preview_rows


def raw_field_summary(value: Any, prefix: str = "", limit: int = 250) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []

    def add_row(path: str, current: Any) -> None:
        if len(rows) >= limit:
            return
        if isinstance(current, dict):
            rows.append({"Field": path or "$", "Type": "object", "Sample": f"{len(current)} keys"})
            for key, item in current.items():
                add_row(f"{path}.{key}" if path else str(key), item)
        elif isinstance(current, list):
            rows.append({"Field": path or "$", "Type": "array", "Sample": f"{len(current)} items"})
            if current:
                add_row(f"{path}[0]" if path else "[0]", current[0])
        else:
            sample = clean_text(current)
            rows.append({"Field": path or "$", "Type": type(current).__name__, "Sample": sample[:160]})

    add_row(prefix, value)
    return rows[:limit]


def preview_from_data(session_id: str, data: dict[str, Any], source: str, source_url: str) -> dict[str, Any]:
    items = data.get("items") or []
    categories = data.get("categories") or []
    item_image_count = sum(1 for item in items if clean_text(item.get("Image URL")))
    category_image_count = sum(1 for category in categories if clean_text(category.get("Image URL")))
    name = restaurant_name(data)

    return {
        "sessionId": session_id,
        "restaurantName": name,
        "folderSuggestion": safe_name(name),
        "source": source,
        "sourceUrl": source_url,
        "itemCount": len(items),
        "categoryCount": len(categories),
        "itemImageCount": item_image_count,
        "categoryImageCount": category_image_count,
        "items": preview_item_rows(items),
        "categories": short_rows(categories),
        "summary": filtered_summary_rows(data.get("summary") or []),
        "rawFields": raw_field_summary(data),
    }


def fetch_preview(url: str, language: str, timeout: int, selenium_fallback: bool) -> dict[str, Any]:
    raw_payload = None
    source_url = url
    source = "FoodBooking API"

    try:
        raw_payload, source_url = fetch_json_from_api(url, language, timeout)
        data = flatten_api_payload(raw_payload, source_url)
    except Exception:
        if not selenium_fallback:
            raise
        data = fetch_rows_with_selenium(url, timeout, headless=True)
        source = "Selenium DOM fallback"

    session_id = uuid.uuid4().hex
    with SESSIONS_LOCK:
        SESSIONS[session_id] = {
            "raw_payload": raw_payload,
            "data": data,
            "source": source,
            "source_url": source_url,
            "created_at": time.time(),
        }

    preview = preview_from_data(session_id, data, source, source_url)
    if raw_payload is not None:
        preview["rawFields"] = raw_field_summary(raw_payload)
    return preview


def image_extension_from_url(url: str) -> str:
    suffix = Path(urlparse(url).path).suffix.lower()
    return suffix if suffix in IMAGE_EXTENSIONS else ".jpg"


def image_extension_from_response(url: str, response: Any) -> str:
    suffix = Path(urlparse(url).path).suffix.lower()
    if suffix in IMAGE_EXTENSIONS:
        return suffix
    content_type = response.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
    guessed = mimetypes.guess_extension(content_type) if content_type else None
    return ".jpg" if guessed == ".jpe" else guessed or ".jpg"


def download_one_image(url: str, target: Path, timeout: int) -> tuple[str, str]:
    if target.exists() and target.stat().st_size > 0:
        return "skipped_exists", str(target)

    request = Request(url, headers={"User-Agent": USER_AGENT})
    with urlopen(request, timeout=timeout) as response:
        extension = image_extension_from_response(url, response)
        if target.suffix.lower() != extension:
            target = target.with_suffix(extension)
            if target.exists() and target.stat().st_size > 0:
                return "skipped_exists", str(target)
        target.write_bytes(response.read())
    return "downloaded", str(target)


def image_records(data: dict[str, Any], include_items: bool, include_categories: bool) -> list[dict[str, str]]:
    records: list[dict[str, str]] = []

    if include_items:
        for index, item in enumerate(data.get("items") or [], start=1):
            url = clean_text(item.get("Image URL"))
            if not url:
                continue
            category = clean_text(item.get("Category English Name")) or clean_text(item.get("Category Name"))
            title = clean_text(item.get("Item English Name")) or clean_text(item.get("Item Name"))
            item_id = clean_text(item.get("Item ID")) or f"row-{index:03d}"
            records.append(
                {
                    "kind": "item",
                    "category": safe_name(category, "Uncategorized"),
                    "title": title,
                    "id": item_id,
                    "url": url,
                    "base": f"item_{slugify(item_id)}_{slugify(title)}",
                }
            )

    if include_categories:
        for index, category in enumerate(data.get("categories") or [], start=1):
            url = clean_text(category.get("Image URL"))
            if not url:
                continue
            title = clean_text(category.get("Category English Name")) or clean_text(category.get("Category Name"))
            category_id = clean_text(category.get("Category ID")) or f"category-{index:03d}"
            records.append(
                {
                    "kind": "category",
                    "category": "_category_images",
                    "title": title,
                    "id": category_id,
                    "url": url,
                    "base": f"category_{slugify(category_id)}_{slugify(title)}",
                }
            )

    return records


def download_images(
    data: dict[str, Any],
    output_dir: Path,
    include_items: bool,
    include_categories: bool,
    sort_by_category: bool,
    timeout: int,
) -> dict[str, int]:
    images_root = output_dir / "images"
    images_root.mkdir(parents=True, exist_ok=True)
    manifest_path = images_root / "image_download_manifest.csv"
    records = image_records(data, include_items, include_categories)
    counts = {"downloaded": 0, "skipped_exists": 0, "failed": 0}

    with manifest_path.open("w", newline="", encoding="utf-8") as manifest_file:
        writer = csv.DictWriter(
            manifest_file,
            fieldnames=["status", "file", "kind", "category", "id", "title", "url", "error"],
        )
        writer.writeheader()

        for record in records:
            target_dir = images_root / record["category"] if sort_by_category else images_root
            target_dir.mkdir(parents=True, exist_ok=True)
            target = target_dir / f"{record['base']}{image_extension_from_url(record['url'])}"
            row = {key: record.get(key, "") for key in ["kind", "category", "id", "title", "url"]}
            try:
                status, final_path = download_one_image(record["url"], target, timeout)
                counts[status] = counts.get(status, 0) + 1
                writer.writerow(
                    {
                        **row,
                        "status": status,
                        "file": final_path or str(target),
                        "error": "",
                    }
                )
            except Exception as exc:
                counts["failed"] += 1
                writer.writerow({**row, "status": "failed", "file": "", "error": repr(exc)})

    return counts


def export_session(payload: dict[str, Any]) -> dict[str, Any]:
    session_id = clean_text(payload.get("sessionId"))
    with SESSIONS_LOCK:
        session = SESSIONS.get(session_id)
    if not session:
        raise ValueError("Preview session expired or was not found. Fetch preview again.")

    data = session["data"]
    folder_name = safe_name(payload.get("folderName") or restaurant_name(data))
    output_root = Path(clean_text(payload.get("outputRoot")) or DEFAULT_OUTPUT_ROOT).expanduser()
    output_dir = output_root / folder_name
    output_dir.mkdir(parents=True, exist_ok=True)

    excel_name = safe_name(payload.get("excelName") or f"{folder_name}.xlsx", f"{folder_name}.xlsx")
    if not excel_name.lower().endswith(".xlsx"):
        excel_name += ".xlsx"
    excel_path = output_dir / excel_name
    try:
        write_xlsx(excel_path, build_sheets(data, selected_item_headers=payload.get("selectedFields")))
    except PermissionError:
        base_name = excel_name[:-5]
        for i in range(1, 100):
            alt_name = f"{base_name} ({i}).xlsx"
            excel_path = output_dir / alt_name
            try:
                write_xlsx(excel_path, build_sheets(data, selected_item_headers=payload.get("selectedFields")))
                excel_name = alt_name
                break
            except PermissionError:
                continue
        else:
            raise PermissionError(
                f"Could not save Excel because '{excel_name}' is currently open in Excel. "
                "Please close it and try again."
            )

    raw_path = ""
    if payload.get("saveRaw", True):
        raw_path_obj = output_dir / "raw_data.json"
        raw_value = session["raw_payload"] if session.get("raw_payload") is not None else data
        raw_path_obj.write_text(json.dumps(raw_value, ensure_ascii=False, indent=2), encoding="utf-8")
        raw_path = str(raw_path_obj)

    image_counts = {"downloaded": 0, "skipped_exists": 0, "failed": 0}
    if payload.get("downloadItemImages", True) or payload.get("downloadCategoryImages", False):
        image_counts = download_images(
            data=data,
            output_dir=output_dir,
            include_items=bool(payload.get("downloadItemImages", True)),
            include_categories=bool(payload.get("downloadCategoryImages", False)),
            sort_by_category=bool(payload.get("sortImages", True)),
            timeout=int(payload.get("timeout") or 45),
        )

    return {
        "outputDir": str(output_dir),
        "excelPath": str(excel_path),
        "rawPath": raw_path,
        "imageCounts": image_counts,
    }


HTML = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>FoodBooking Extractor</title>
  <style>
    :root {
      color-scheme: light;
      --bg: #f6f8fb;
      --panel: #ffffff;
      --text: #172033;
      --muted: #667085;
      --line: #d8dee8;
      --accent: #0f766e;
      --accent-strong: #0b5f59;
      --danger: #b42318;
      --success: #047857;
      --warning: #b54708;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: Inter, Arial, Helvetica, sans-serif;
      background: var(--bg);
      color: var(--text);
    }
    header {
      padding: 14px 24px;
      border-bottom: 1px solid var(--line);
      background: var(--panel);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
    }
    h1 { font-size: 20px; margin: 0; letter-spacing: 0; }
    main { padding: 18px 24px 28px; max-width: 1680px; margin: 0 auto; }
    .grid {
      display: grid;
      grid-template-columns: 400px minmax(0, 1fr);
      gap: 16px;
      align-items: start;
    }
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 16px;
    }
    label { display: block; font-size: 12px; font-weight: 700; color: var(--muted); margin-bottom: 6px; }
    input[type="text"], input[type="number"] {
      width: 100%;
      height: 36px;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 7px 9px;
      font-size: 14px;
      background: #fff;
    }
    .field { margin-bottom: 13px; }
    .row { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .checks { display: grid; gap: 8px; margin: 10px 0 14px; }
    .checks label { font-weight: 400; color: var(--text); display: flex; gap: 8px; align-items: center; margin: 0; }
    button {
      height: 38px;
      border: 0;
      border-radius: 6px;
      padding: 0 14px;
      background: var(--accent);
      color: #fff;
      font-weight: 700;
      cursor: pointer;
    }
    button.secondary { background: #e8eef3; color: var(--text); }
    button:disabled { opacity: .55; cursor: wait; }
    .buttons { display: flex; gap: 10px; flex-wrap: wrap; }
    .stats {
      display: grid;
      grid-template-columns: repeat(5, minmax(110px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }
    .stat {
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 10px;
      background: #fbfcfd;
      min-height: 68px;
    }
    .stat span { display: block; color: var(--muted); font-size: 12px; margin-bottom: 8px; }
    .stat strong { font-size: 18px; overflow-wrap: anywhere; }
    .tabs { display: flex; gap: 8px; border-bottom: 1px solid var(--line); margin: 8px 0 12px; }
    .tab {
      background: transparent;
      color: var(--muted);
      border-radius: 0;
      height: 34px;
      padding: 0 8px;
      border-bottom: 2px solid transparent;
    }
    .tab.active { color: var(--accent-strong); border-bottom-color: var(--accent); }
    table { width: 100%; border-collapse: collapse; font-size: 13px; }
    th, td { border-bottom: 1px solid var(--line); text-align: left; padding: 8px; vertical-align: top; }
    th { color: var(--muted); font-size: 12px; background: #fbfcfd; position: sticky; top: 0; }
    .table-wrap { max-height: 560px; overflow: auto; border: 1px solid var(--line); border-radius: 8px; background: #fff; }
    img.thumb { width: 54px; height: 54px; object-fit: cover; border-radius: 6px; border: 1px solid var(--line); }
    .log {
      min-height: 96px;
      max-height: 220px;
      overflow: auto;
      white-space: pre-wrap;
      background: #101828;
      color: #f8fafc;
      border-radius: 8px;
      padding: 10px;
      font-size: 12px;
      line-height: 1.45;
      margin-top: 14px;
    }
    .error { color: var(--danger); font-weight: 700; }
    .muted { color: var(--muted); }
    .status-strip {
      margin-top: 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fbfcfd;
      padding: 10px 12px;
      display: grid;
      grid-template-columns: minmax(140px, 1fr) minmax(220px, 2fr) minmax(140px, 1fr);
      gap: 12px;
      font-size: 13px;
    }
    .status-strip span { display: block; color: var(--muted); font-size: 12px; margin-bottom: 4px; }
    .status-strip strong { overflow-wrap: anywhere; }
    .chip {
      display: inline-flex;
      align-items: center;
      min-height: 22px;
      border-radius: 4px;
      padding: 2px 7px;
      background: #ecfdf3;
      color: var(--success);
      font-weight: 700;
    }
    @media (max-width: 980px) {
      .grid { grid-template-columns: 1fr; }
      .stats { grid-template-columns: repeat(2, minmax(120px, 1fr)); }
    }

    /* Modal Styles */
    .modal-overlay {
      position: fixed;
      top: 0; left: 0; right: 0; bottom: 0;
      background: rgba(15, 23, 42, 0.45);
      backdrop-filter: blur(4px);
      display: flex;
      align-items: center;
      justify-content: center;
      z-index: 1000;
      opacity: 0;
      pointer-events: none;
      transition: opacity 0.2s ease;
    }
    .modal-overlay.active {
      opacity: 1;
      pointer-events: auto;
    }
    .modal-card {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 12px;
      width: 100%;
      max-width: 580px;
      box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04);
      transform: translateY(15px);
      transition: transform 0.2s ease;
      display: flex;
      flex-direction: column;
      max-height: 85vh;
    }
    .modal-overlay.active .modal-card {
      transform: translateY(0);
    }
    .modal-header {
      padding: 16px 20px;
      border-bottom: 1px solid var(--line);
      display: flex;
      justify-content: space-between;
      align-items: center;
    }
    .modal-header h3 {
      margin: 0;
      font-size: 16px;
      font-weight: 700;
      color: var(--text);
    }
    .modal-close {
      background: none;
      border: none;
      font-size: 24px;
      color: var(--muted);
      cursor: pointer;
      padding: 4px;
      display: flex;
      align-items: center;
      justify-content: center;
      border-radius: 6px;
      width: 32px;
      height: 32px;
      line-height: 1;
    }
    .modal-close:hover {
      background: #f1f5f9;
      color: var(--text);
    }
    .modal-body {
      padding: 20px;
      overflow-y: auto;
      flex: 1;
    }
    .modal-subheader {
      margin-bottom: 14px;
      font-size: 13px;
      color: var(--muted);
      line-height: 1.5;
    }
    .modal-selection-toolbar {
      display: flex;
      gap: 12px;
      margin-bottom: 14px;
      border-bottom: 1px solid var(--line);
      padding-bottom: 10px;
    }
    .modal-selection-toolbar button {
      background: none;
      border: none;
      color: var(--accent);
      font-weight: 700;
      font-size: 12px;
      cursor: pointer;
      padding: 0;
      height: auto;
    }
    .modal-selection-toolbar button:hover {
      text-decoration: underline;
      color: var(--accent-strong);
    }
    .column-grid {
      display: grid;
      grid-template-columns: repeat(2, 1fr);
      gap: 10px;
    }
    .column-grid label {
      display: flex;
      align-items: center;
      gap: 8px;
      font-size: 13px;
      font-weight: 500;
      color: var(--text);
      cursor: pointer;
      user-select: none;
      padding: 6px 8px;
      border-radius: 6px;
      border: 1px solid transparent;
      transition: background 0.1s, border-color 0.1s;
      margin-bottom: 0;
    }
    .column-grid label:hover {
      background: #f8fafc;
      border-color: var(--line);
    }
    .column-grid input[type="checkbox"] {
      width: 15px;
      height: 15px;
      accent-color: var(--accent);
      cursor: pointer;
      margin: 0;
    }
    .modal-footer {
      padding: 14px 20px;
      border-top: 1px solid var(--line);
      background: #fcfdfe;
      border-radius: 0 0 12px 12px;
      display: flex;
      justify-content: flex-end;
      gap: 10px;
    }
  </style>
</head>
<body>
  <header>
    <h1>FoodBooking Extractor</h1>
    <div class="muted">API preview, Excel export, category-sorted images</div>
  </header>
  <main>
    <div class="grid">
      <section class="panel">
        <div class="field">
          <label for="url">FoodBooking restaurant URL</label>
          <input id="url" type="text" value="__DEFAULT_URL__">
        </div>
        <div class="row">
          <div class="field">
            <label for="language">Language</label>
            <input id="language" type="text" value="en">
          </div>
          <div class="field">
            <label for="timeout">Timeout seconds</label>
            <input id="timeout" type="number" min="5" value="45">
          </div>
        </div>
        <div class="field">
          <label for="outputRoot">Output root folder</label>
          <input id="outputRoot" type="text" value="__OUTPUT_ROOT__">
        </div>
        <div class="field">
          <label for="folderName">Restaurant folder name</label>
          <input id="folderName" type="text" value="">
        </div>
        <div class="field">
          <label for="excelName">Excel file name</label>
          <input id="excelName" type="text" value="">
        </div>
        <div class="checks">
          <label><input id="seleniumFallback" type="checkbox"> Use Selenium fallback if API fails</label>
          <label><input id="saveRaw" type="checkbox" checked> Save raw JSON/data</label>
          <label><input id="downloadItemImages" type="checkbox" checked> Download item images</label>
          <label><input id="downloadCategoryImages" type="checkbox"> Download category images</label>
          <label><input id="sortImages" type="checkbox" checked> Sort images by category</label>
        </div>
        <div class="buttons">
          <button id="fetchBtn" onclick="fetchPreview()">Fetch preview</button>
          <button id="exportBtn" onclick="openExportModal()" disabled>Export Excel + images</button>
          <button id="rawJsonBtn" class="secondary" onclick="viewRawJson()">View Raw JSON</button>
          <button class="secondary" onclick="clearLog()">Clear log</button>
        </div>
        <div id="log" class="log">Ready.</div>
      </section>

      <section class="panel">
        <div class="stats">
          <div class="stat"><span>Restaurant</span><strong id="restaurantName">-</strong></div>
          <div class="stat"><span>Items</span><strong id="itemCount">0</strong></div>
          <div class="stat"><span>Categories</span><strong id="categoryCount">0</strong></div>
          <div class="stat"><span>Images</span><strong id="itemImageCount">0</strong></div>
          <div class="stat"><span>Source</span><strong id="source">-</strong></div>
        </div>
        <div class="tabs">
          <button class="tab active" id="itemsTab" onclick="showTab('items')">Items</button>
          <button class="tab" id="categoriesTab" onclick="showTab('categories')">Categories</button>
          <button class="tab" id="summaryTab" onclick="showTab('summary')">Summary</button>
          <button class="tab" id="rawTab" onclick="showTab('raw')">Raw Fields</button>
        </div>
        <div id="itemsView" class="table-wrap"></div>
        <div id="categoriesView" class="table-wrap" style="display:none"></div>
        <div id="summaryView" class="table-wrap" style="display:none"></div>
        <div id="rawView" class="table-wrap" style="display:none"></div>
        <div class="status-strip">
          <div><span>Export status</span><strong id="exportStatus"><span class="chip">Ready</span></strong></div>
          <div><span>Output folder</span><strong id="outputPath">-</strong></div>
          <div><span>Images</span><strong id="imageStatus">-</strong></div>
        </div>
      </section>
    </div>
  </main>

  <!-- Column Configuration Modal -->
  <div id="exportModal" class="modal-overlay">
    <div class="modal-card">
      <div class="modal-header">
        <h3>Configure Excel Columns</h3>
        <button class="modal-close" onclick="closeExportModal()">&times;</button>
      </div>
      <div class="modal-body">
        <div class="modal-subheader">
          Choose the columns you want to include in the exported Excel spreadsheet. Unchecked columns will not be written.
        </div>
        <div class="modal-selection-toolbar">
          <button onclick="toggleAllColumns(true)">Select All</button>
          <button onclick="toggleAllColumns(false)">Deselect All</button>
        </div>
        <div id="columnGrid" class="column-grid"></div>
      </div>
      <div class="modal-footer">
        <button class="secondary" onclick="closeExportModal()">Cancel</button>
        <button id="modalConfirmBtn" onclick="confirmExport()">Confirm &amp; Export</button>
      </div>
    </div>
  </div>

  <script>
    let currentSessionId = "";
    let currentPreview = null;

    function viewRawJson() {
      const urlVal = value("url");
      if (!urlVal) {
        log("ERROR: Please enter a FoodBooking restaurant URL first.");
        return;
      }
      const rawApiUrl = `/api/raw_json?url=${encodeURIComponent(urlVal)}&language=${encodeURIComponent(value("language") || "en")}`;
      window.open(rawApiUrl, "_blank");
    }

    function log(message) {
      const el = document.getElementById("log");
      el.textContent += "\n" + message;
      el.scrollTop = el.scrollHeight;
    }
    function clearLog() { document.getElementById("log").textContent = "Ready."; }
    function value(id) { return document.getElementById(id).value.trim(); }
    function checked(id) { return document.getElementById(id).checked; }
    function escapeHtml(text) {
      return String(text ?? "").replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
    }
    function stripCurrencyText(text) {
      return String(text ?? "").replace(/^[^\d\-+]*(?=\d)/u, "").trim();
    }
    async function postJson(path, body) {
      const response = await fetch(path, {
        method: "POST",
        headers: {"Content-Type": "application/json"},
        body: JSON.stringify(body)
      });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || "Request failed");
      return data;
    }
    function setBusy(isBusy) {
      document.getElementById("fetchBtn").disabled = isBusy;
      document.getElementById("exportBtn").disabled = isBusy || !currentSessionId;
      document.getElementById("rawJsonBtn").disabled = isBusy;
    }
    function renderTable(targetId, rows, columns) {
      if (!rows.length) {
        document.getElementById(targetId).innerHTML = "<div style='padding:14px' class='muted'>No rows found.</div>";
        return;
      }
      const header = columns.map(col => `<th>${escapeHtml(col.label)}</th>`).join("");
      const body = rows.map(row => {
        const cells = columns.map(col => {
          const raw = col.price ? stripCurrencyText(row[col.key]) : (row[col.key] ?? "");
          if (col.image && raw) return `<td><img class="thumb" src="${escapeHtml(raw)}" loading="lazy"></td>`;
          return `<td>${escapeHtml(raw)}</td>`;
        }).join("");
        return `<tr>${cells}</tr>`;
      }).join("");
      document.getElementById(targetId).innerHTML = `<table><thead><tr>${header}</tr></thead><tbody>${body}</tbody></table>`;
    }
    function renderPreview(data) {
      currentPreview = data;
      currentSessionId = data.sessionId;
      document.getElementById("restaurantName").textContent = data.restaurantName || "-";
      document.getElementById("itemCount").textContent = data.itemCount;
      document.getElementById("categoryCount").textContent = data.categoryCount;
      document.getElementById("itemImageCount").textContent = `${data.itemImageCount} item / ${data.categoryImageCount} category`;
      document.getElementById("source").textContent = data.source || "-";
      document.getElementById("exportStatus").innerHTML = '<span class="chip">Preview ready</span>';
      document.getElementById("outputPath").textContent = "-";
      document.getElementById("imageStatus").textContent = "-";
      if (!value("folderName")) document.getElementById("folderName").value = data.folderSuggestion || "";
      if (!value("excelName")) document.getElementById("excelName").value = (data.folderSuggestion || "FoodBooking Restaurant") + ".xlsx";
      renderTable("itemsView", data.items || [], [
        {key:"Image URL", label:"Image", image:true},
        {key:"Category English Name", label:"Category"},
        {key:"Item English Name", label:"Item"},
        {key:"Price", label:"Price", price:true},
        {key:"Description", label:"Description"},
        {key:"Item ID", label:"Item ID"}
      ]);
      renderTable("categoriesView", data.categories || [], [
        {key:"Image URL", label:"Image", image:true},
        {key:"Category English Name", label:"Category"},
        {key:"Item Count", label:"Items"},
        {key:"Category Active", label:"Active"},
        {key:"Category ID", label:"Category ID"}
      ]);
      renderTable("summaryView", data.summary || [], [
        {key:"Field", label:"Field"},
        {key:"Value", label:"Value"}
      ]);
      renderTable("rawView", data.rawFields || [], [
        {key:"Field", label:"Field"},
        {key:"Type", label:"Type"},
        {key:"Sample", label:"Sample"}
      ]);
      document.getElementById("exportBtn").disabled = false;
    }
    async function fetchPreview() {
      clearLog();
      setBusy(true);
      currentSessionId = "";
      document.getElementById("exportBtn").disabled = true;
      log("Fetching preview...");
      try {
        const data = await postJson("/api/fetch-preview", {
          url: value("url"),
          language: value("language") || "en",
          timeout: Number(value("timeout") || 45),
          seleniumFallback: checked("seleniumFallback")
        });
        renderPreview(data);
        log(`Preview ready: ${data.itemCount} items, ${data.categoryCount} categories, ${data.itemImageCount} item images.`);
      } catch (error) {
        log("ERROR: " + error.message);
      } finally {
        setBusy(false);
      }
    }
    function openExportModal() {
      if (!currentSessionId || !currentPreview) return;

      const grid = document.getElementById("columnGrid");
      grid.innerHTML = "";

      const defaultColumns = [
        "Category Name",
        "Category English Name",
        "Item Name",
        "Item English Name",
        "Description",
        "Price",
        "Category Description",
        "Ingredients",
        "Price Numeric",
        "Tags / Dietary Badges",
        "Allergen IDs",
        "Allergens",
        "Sizes",
        "Option Groups",
        "Additives",
        "Item Active",
        "Category Active",
        "Out Of Stock",
        "Category Order",
        "Item Order",
        "Category ID",
        "Item ID",
        "Image URL",
        "Source"
      ];

      // Check if dual language exists in currentPreview
      const hasDual = currentPreview.items && currentPreview.items.some(
        it => it["Item English Name"] || it["Category English Name"]
      );

      const columnsToRender = defaultColumns.filter(col => {
        if (col === "Category English Name" || col === "Item English Name") {
          return hasDual;
        }
        return true;
      });

      columnsToRender.forEach(col => {
        const label = document.createElement("label");
        // Pre-uncheck database metadata fields to keep output pristine
        const isChecked = !["Category ID", "Item ID", "Price Numeric", "Source"].includes(col);

        label.innerHTML = `
          <input type="checkbox" name="exportCol" value="${escapeHtml(col)}" ${isChecked ? 'checked' : ''}>
          <span>${escapeHtml(col)}</span>
        `;
        grid.appendChild(label);
      });

      document.getElementById("exportModal").classList.add("active");
    }

    function closeExportModal() {
      document.getElementById("exportModal").classList.remove("active");
    }

    function toggleAllColumns(checked) {
      const checkboxes = document.querySelectorAll('#columnGrid input[type="checkbox"]');
      checkboxes.forEach(cb => cb.checked = checked);
    }

    async function confirmExport() {
      closeExportModal();

      const checkedBoxes = document.querySelectorAll('#columnGrid input[type="checkbox"]:checked');
      const selectedFields = Array.from(checkedBoxes).map(cb => cb.value);

      if (selectedFields.length === 0) {
        log("ERROR: Please select at least one column to export.");
        return;
      }

      setBusy(true);
      log("Exporting files with selected columns...");
      try {
        const data = await postJson("/api/export", {
          sessionId: currentSessionId,
          outputRoot: value("outputRoot"),
          folderName: value("folderName"),
          excelName: value("excelName"),
          saveRaw: checked("saveRaw"),
          downloadItemImages: checked("downloadItemImages"),
          downloadCategoryImages: checked("downloadCategoryImages"),
          sortImages: checked("sortImages"),
          timeout: Number(value("timeout") || 45),
          selectedFields: selectedFields
        });
        log("Export complete.");
        log("Folder: " + data.outputDir);
        log("Excel: " + data.excelPath);
        if (data.rawPath) log("Raw data: " + data.rawPath);
        log("Images: " + JSON.stringify(data.imageCounts));
        document.getElementById("exportStatus").innerHTML = '<span class="chip">Complete</span>';
        document.getElementById("outputPath").textContent = data.outputDir;
        document.getElementById("imageStatus").textContent = `${data.imageCounts.downloaded || 0} downloaded, ${data.imageCounts.failed || 0} failed`;
      } catch (error) {
        log("ERROR: " + error.message);
      } finally {
        setBusy(false);
      }
    }
    function showTab(name) {
      for (const tab of ["items", "categories", "summary", "raw"]) {
        document.getElementById(tab + "View").style.display = tab === name ? "" : "none";
        document.getElementById(tab + "Tab").classList.toggle("active", tab === name);
      }
    }
  </script>
</body>
</html>
"""


class GuiHandler(BaseHTTPRequestHandler):
    server_version = "FoodBookingGUI/1.0"

    def log_message(self, format: str, *args: Any) -> None:
        return

    def send_json(self, status: int, payload: dict[str, Any]) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def read_json(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or "0")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8")) if raw else {}

    def do_GET(self) -> None:
        parsed_url = urlparse(self.path)
        path = parsed_url.path
        if path == "/favicon.ico":
            self.send_response(HTTPStatus.NO_CONTENT)
            self.end_headers()
            return

        if path in {"/api/raw", "/api/raw_json"}:
            from urllib.parse import parse_qs
            query = parse_qs(parsed_url.query)
            url_param = query.get("url")
            if not url_param:
                self.send_json(HTTPStatus.BAD_REQUEST, {"error": "Missing 'url' query parameter."})
                return
            target_url = url_param[0]
            language = query.get("language", ["en"])[0]
            timeout = int(query.get("timeout", ["45"])[0])
            try:
                raw_payload, _ = fetch_json_from_api(target_url, language, timeout)
                self.send_json(HTTPStatus.OK, raw_payload)
            except Exception as exc:
                self.send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            return

        if path not in {"/", "/index.html"}:
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        html = HTML.replace("__DEFAULT_URL__", html_escape(DEFAULT_URL)).replace(
            "__OUTPUT_ROOT__", html_escape(str(DEFAULT_OUTPUT_ROOT))
        )
        raw = html.encode("utf-8")
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def do_POST(self) -> None:
        try:
            payload = self.read_json()
            if self.path == "/api/fetch-preview":
                result = fetch_preview(
                    url=clean_text(payload.get("url")),
                    language=clean_text(payload.get("language")) or "en",
                    timeout=int(payload.get("timeout") or 45),
                    selenium_fallback=bool(payload.get("seleniumFallback")),
                )
                self.send_json(HTTPStatus.OK, result)
                return
            if self.path == "/api/export":
                self.send_json(HTTPStatus.OK, export_session(payload))
                return
            self.send_error(HTTPStatus.NOT_FOUND)
        except Exception as exc:
            self.send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def main() -> int:
    parser = argparse.ArgumentParser(description="Run the FoodBooking extractor GUI.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--open", action="store_true", help="Open the GUI in your default browser.")
    args = parser.parse_args()

    server = ThreadingHTTPServer((args.host, args.port), GuiHandler)
    url = f"http://{args.host}:{args.port}/"
    print(f"{APP_TITLE} running at {url}")
    if args.open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping GUI server...")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

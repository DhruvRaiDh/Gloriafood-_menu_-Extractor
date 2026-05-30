from __future__ import annotations

import argparse
import csv
import mimetypes
import re
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile


NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp", ".avif"}
URL_RE = re.compile(r"https?://[^\s<>\"']+", re.IGNORECASE)


def column_to_index(cell_ref: str | None) -> int:
    match = re.match(r"([A-Z]+)", cell_ref or "")
    number = 0
    for char in match.group(1) if match else "":
        number = number * 26 + ord(char) - 64
    return number - 1


def load_shared_strings(workbook_zip: ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in workbook_zip.namelist():
        return []

    root = ET.fromstring(workbook_zip.read("xl/sharedStrings.xml"))
    strings: list[str] = []
    for item in root.findall("main:si", NS):
        strings.append("".join(t.text or "" for t in item.findall(".//main:t", NS)))
    return strings


def load_rows(workbook_zip: ZipFile, sheet_path: str, shared_strings: list[str]) -> list[list[str]]:
    root = ET.fromstring(workbook_zip.read(sheet_path))
    rows: list[list[str]] = []

    for row in root.findall("main:sheetData/main:row", NS):
        values: list[str] = []
        for cell in row.findall("main:c", NS):
            index = column_to_index(cell.attrib.get("r"))
            while len(values) <= index:
                values.append("")

            cell_type = cell.attrib.get("t")
            if cell_type == "inlineStr":
                value = "".join(t.text or "" for t in cell.findall(".//main:t", NS))
            else:
                value_node = cell.find("main:v", NS)
                value = ""
                if value_node is not None and value_node.text is not None:
                    value = shared_strings[int(value_node.text)] if cell_type == "s" else value_node.text

            values[index] = value
        rows.append(values)

    return rows


def iter_sheet_paths(workbook_zip: ZipFile):
    workbook = ET.fromstring(workbook_zip.read("xl/workbook.xml"))
    rels = ET.fromstring(workbook_zip.read("xl/_rels/workbook.xml.rels"))
    rel_targets = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in rels.findall("rel:Relationship", NS)
    }

    for sheet in workbook.findall("main:sheets/main:sheet", NS):
        name = sheet.attrib.get("name", "")
        rel_id = sheet.attrib.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        )
        target = rel_targets[rel_id]
        sheet_path = "xl/" + target.lstrip("/") if not target.startswith("xl/") else target
        yield name, sheet_path


def clean_folder_name(value: str) -> str:
    name = str(value or "").strip() or "Uncategorized"
    for char in '<>:"/\\|?*':
        name = name.replace(char, "-")
    name = re.sub(r"\s+", " ", name).strip().rstrip(".")
    return name[:120] or "Uncategorized"


def slugify(value: str) -> str:
    value = str(value or "").strip().lower()
    value = re.sub(r"[^a-z0-9]+", "-", value)
    return value.strip("-")[:60] or "image"


def value_at(row: list[str], indexes: dict[str, int], names: list[str]) -> str:
    for name in names:
        index = indexes.get(name.lower())
        if index is not None and index < len(row) and str(row[index]).strip():
            return str(row[index]).strip()
    return ""


def extract_urls(value: str) -> list[str]:
    text = str(value or "").strip()
    if not text:
        return []
    if text.lower().startswith(("http://", "https://")) and not re.search(r"\s", text):
        return [text.rstrip(".,;)")]
    return [url.rstrip(".,;)") for url in URL_RE.findall(text)]


def extension_from_response(url: str, response) -> str:
    suffix = Path(urllib.parse.urlparse(url).path).suffix.lower()
    if suffix in IMAGE_EXTENSIONS:
        return suffix

    content_type = response.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
    guessed = mimetypes.guess_extension(content_type) if content_type else None
    if guessed == ".jpe":
        guessed = ".jpg"
    return guessed or ".jpg"


def next_available_path(path: Path) -> Path:
    if not path.exists():
        return path

    stem, suffix = path.stem, path.suffix
    counter = 2
    while True:
        candidate = path.with_name(f"{stem}-{counter}{suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def collect_image_records(workbook_path: Path, include_categories: bool) -> list[dict[str, str]]:
    records: list[dict[str, str]] = []
    seen_urls: set[str] = set()

    with ZipFile(workbook_path) as workbook_zip:
        shared_strings = load_shared_strings(workbook_zip)

        for sheet_name, sheet_path in iter_sheet_paths(workbook_zip):
            if not include_categories and sheet_name != "Menu Items":
                continue

            rows = load_rows(workbook_zip, sheet_path, shared_strings)
            if not rows:
                continue

            headers = [str(header or "").strip() for header in rows[0]]
            indexes = {header.lower(): index for index, header in enumerate(headers)}
            image_columns = [
                index
                for index, header in enumerate(headers)
                if "image" in header.lower() and "url" in header.lower()
            ]
            if not image_columns:
                continue

            for row_number, row in enumerate(rows[1:], start=2):
                category = value_at(row, indexes, ["Category English Name", "Category Name"])
                title = value_at(
                    row,
                    indexes,
                    ["Item English Name", "Item Name", "Category English Name", "Category Name"],
                )
                item_id = value_at(row, indexes, ["Item ID", "Category ID"])

                for column_index in image_columns:
                    cell_value = row[column_index] if column_index < len(row) else ""
                    for url in extract_urls(cell_value):
                        if url in seen_urls:
                            continue
                        seen_urls.add(url)

                        base_parts = [slugify(sheet_name), f"row-{row_number:03d}"]
                        if item_id:
                            base_parts.append(slugify(item_id))
                        if title:
                            base_parts.append(slugify(title))

                        records.append(
                            {
                                "sheet": sheet_name,
                                "row": str(row_number),
                                "id": item_id,
                                "title": title,
                                "category": clean_folder_name(category),
                                "url": url,
                                "base_name": "_".join(base_parts)[:150],
                            }
                        )

    return records


def download_images(
    records: list[dict[str, str]],
    output_dir: Path,
    sort_by_category: bool,
    timeout: int,
    dry_run: bool,
) -> tuple[int, int, int]:
    output_dir.mkdir(exist_ok=True)
    manifest_path = output_dir / "image_download_manifest.csv"
    fieldnames = ["status", "file", "sheet", "row", "id", "title", "category", "url", "error"]

    downloaded = 0
    skipped = 0
    failed = 0

    with manifest_path.open("w", newline="", encoding="utf-8") as manifest_file:
        writer = csv.DictWriter(manifest_file, fieldnames=fieldnames)
        writer.writeheader()

        for index, record in enumerate(records, start=1):
            target_dir = output_dir / record["category"] if sort_by_category else output_dir
            target_dir.mkdir(exist_ok=True)
            row = {key: record.get(key, "") for key in fieldnames}

            if dry_run:
                row["status"] = "dry_run"
                row["file"] = str(target_dir / f"{record['base_name']}.jpg")
                writer.writerow(row)
                print(f"[{index}/{len(records)}] dry-run: {record['url']}")
                continue

            request = urllib.request.Request(
                record["url"],
                headers={"User-Agent": "Mozilla/5.0"},
            )

            try:
                with urllib.request.urlopen(request, timeout=timeout) as response:
                    extension = extension_from_response(record["url"], response)
                    target = next_available_path(target_dir / f"{record['base_name']}{extension}")

                    if target.exists() and target.stat().st_size > 0:
                        skipped += 1
                        status = "skipped_exists"
                    else:
                        target.write_bytes(response.read())
                        downloaded += 1
                        status = "downloaded"

                    row["status"] = status
                    row["file"] = str(target)
                    writer.writerow(row)
                    print(f"[{index}/{len(records)}] {status}: {target}")
            except Exception as exc:
                failed += 1
                row["status"] = "failed"
                row["error"] = repr(exc)
                writer.writerow(row)
                print(f"[{index}/{len(records)}] failed: {record['url']} :: {exc}")
                time.sleep(0.25)

    return downloaded, skipped, failed


def main() -> None:
    parser = argparse.ArgumentParser(description="Download image URLs from an Excel .xlsx workbook.")
    parser.add_argument(
        "workbook",
        nargs="?",
        default="Scraped_Restaurant_Menu.xlsx",
        help="Excel .xlsx file to read. Default: Scraped_Restaurant_Menu.xlsx",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        default="downloaded_images",
        help="Folder where images and manifest will be saved. Default: downloaded_images",
    )
    parser.add_argument(
        "--include-categories",
        action="store_true",
        help="Also download category-sheet images. By default only Menu Items images are downloaded.",
    )
    parser.add_argument(
        "--flat",
        action="store_true",
        help="Do not create category folders; save all images directly in the output folder.",
    )
    parser.add_argument("--timeout", type=int, default=45, help="Download timeout in seconds.")
    parser.add_argument("--dry-run", action="store_true", help="Read Excel and write manifest without downloading.")
    args = parser.parse_args()

    workbook_path = Path(args.workbook)
    if not workbook_path.exists():
        raise SystemExit(f"Workbook not found: {workbook_path}")

    records = collect_image_records(workbook_path, include_categories=args.include_categories)
    print(f"Found {len(records)} unique image URLs")

    downloaded, skipped, failed = download_images(
        records=records,
        output_dir=Path(args.output_dir),
        sort_by_category=not args.flat,
        timeout=args.timeout,
        dry_run=args.dry_run,
    )

    print(f"Done. downloaded={downloaded}, skipped={skipped}, failed={failed}")
    print(f"Manifest: {Path(args.output_dir) / 'image_download_manifest.csv'}")


if __name__ == "__main__":
    main()

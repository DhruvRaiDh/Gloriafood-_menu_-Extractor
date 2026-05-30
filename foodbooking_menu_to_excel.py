#!/usr/bin/env python3
"""
Export a FoodBooking / GloriaFood restaurant menu to Excel.

This script uses the same JSON endpoint that the online menu page uses. That is
more complete than scraping visible text because it includes every category,
item, size, option group, tag, id, active flag, and picture filename returned by
the restaurant menu API.

It writes a real .xlsx file using only Python's standard library.
"""

from __future__ import annotations

import argparse
import gzip
import json
import re
import sys
import time
import zipfile
from datetime import datetime, timezone
from html import escape as xml_escape_raw, unescape as html_unescape
from http.cookiejar import CookieJar
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, unquote, urljoin, urlparse
from urllib.request import HTTPCookieProcessor, Request, build_opener


DEFAULT_URL = (
    "https://www.foodbooking.com/ordering/restaurant/menu?"
    "company_uid=2c39b5e7-9c31-410a-aaa0-aed68004b3a2&"
    "restaurant_uid=5c93fab4-28ed-4dc2-8525-dd00df8a975c&facebook=true"
)
DEFAULT_OUTPUT = "Scraped_Restaurant_Menu.xlsx"
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")
THAI_RE = re.compile(r"[\u0E00-\u0E7F]")
LATIN_RE = re.compile(r"[A-Za-zÀ-ÖØ-öø-ÿ]")
FOODBOOKING_MENU_URL_RE = re.compile(
    r"(?P<url>(?:https?:)?//[^\"'<>\s]+/ordering/restaurant/menu\?[^\"'<>\s]+|"
    r"/ordering/restaurant/menu\?[^\"'<>\s]+)",
    re.IGNORECASE,
)

NON_VEG_KEYWORDS = [
    "anchovy",
    "anchovies",
    "bacon",
    "beef",
    "bolognese",
    "burger beef",
    "burger chicken",
    "burger fish",
    "burger pork",
    "chicken",
    "egg",
    "fish",
    "guanciale",
    "ham",
    "hot dog",
    "hotdog",
    "italian salami",
    "italian sausage",
    "meat",
    "nugget",
    "parma ham",
    "pork",
    "salame",
    "salami",
    "sausage",
    "seafood",
    "tuna",
    "wurstel",
    "würstel",
    "ไก่",
    "ไข่",
    "ซีฟู้ด",
    "ซาลาม",
    "ทูน่า",
    "ปลา",
    "หมู",
    "แฮม",
    "เนื้อวัว",
    "เบคอน",
    "ไส้กรอก",
]


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        value = json.dumps(value, ensure_ascii=False)
    value = str(value)
    value = value.replace("\xa0", " ").replace("\u200b", "")
    value = re.sub(r"\s+", " ", value).strip()
    return value


def xml_escape(value: Any) -> str:
    text = clean_text(value)
    text = ILLEGAL_XML_RE.sub("", text)
    return xml_escape_raw(text, quote=True)


def has_thai(text: str) -> bool:
    return bool(THAI_RE.search(text or ""))


def has_latin(text: str) -> bool:
    return bool(LATIN_RE.search(text or ""))


def split_local_english(label: str) -> tuple[str, str]:
    label = clean_text(label)
    if not label:
        return "", ""
    if not has_thai(label) and has_latin(label):
        return "", label

    match = re.match(
        r"^(?P<local>.*?)[\s]*[-\u2013\u2014][\s]*(?P<english>.+)$",
        label,
    )
    if match and has_latin(match.group("english")):
        return clean_text(match.group("local")), clean_text(match.group("english"))
    return "", ""


def currency_symbol(currency: str) -> str:
    symbols = {
        "THB": "\u0e3f",
        "USD": "$",
        "EUR": "\u20ac",
        "GBP": "\u00a3",
        "INR": "\u20b9",
    }
    return symbols.get((currency or "").upper(), (currency or "").upper() + " ")


def format_money(value: Any, currency: str) -> str:
    if value is None or value == "":
        return ""
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return clean_text(value)
    if numeric.is_integer():
        number = str(int(numeric))
    else:
        number = f"{numeric:.2f}".rstrip("0").rstrip(".")
    return number


def build_picture_url(pictures: dict[str, Any], key: str) -> str:
    picture = pictures.get(key) if pictures else None
    if not isinstance(picture, dict):
        return ""
    filename = clean_text(picture.get("filename"))
    if not filename:
        return ""

    dot = filename.rfind(".")
    if dot == -1:
        stem, ext = filename, ""
    else:
        stem, ext = filename[:dot], filename[dot:]

    density = picture.get("density")
    if density and not re.search(r"_d\d+$", stem):
        filename = f"{stem}_d{density}{ext}"
    return f"https://www.fbgcdn.com/pictures/{filename}"    


def normalize_tags(tags: Any) -> list[str]:
    if tags is None:
        return []
    if isinstance(tags, str):
        return [tag.strip().upper() for tag in re.split(r"[,|;]", tags) if tag.strip()]
    if isinstance(tags, list):
        return [clean_text(tag).upper() for tag in tags if clean_text(tag)]
    return [clean_text(tags).upper()]


def infer_dietary(item: dict[str, Any], category: dict[str, Any]) -> tuple[str, str]:
    tags = normalize_tags(item.get("tags"))
    category_name = clean_text(category.get("name")).lower()
    item_name = clean_text(item.get("name")).lower()
    if "info" in category_name or "ข้อมูล" in category_name:
        return "N/A", "restaurant information item"
    if item.get("price") == 0 and any(token in item_name for token in ("qr code", "line:", "whatsapp")):
        return "N/A", "restaurant information item"

    search_text = " ".join(
        [
            clean_text(category.get("name")),
            clean_text(category.get("description")),
            clean_text(item.get("name")),
            clean_text(item.get("description")),
            clean_text(item.get("ingredients")),
        ]
    ).lower()

    for keyword in NON_VEG_KEYWORDS:
        if keyword.lower() in search_text:
            return "Non-Veg", f"keyword: {keyword}"

    if "VEGAN" in tags:
        return "Veg", "tag: Vegan"
    if "VEGETARIAN" in tags:
        return "Veg", "tag: Vegetarian"

    return "Veg", "no non-veg keyword found"


def format_extra_name(value: str) -> str:
    value = clean_text(value)
    if "." in value:
        value = value.rsplit(".", 1)[-1]
    return value.replace("_", " ").title()


def extract_allergens(item: dict[str, Any], extra_lookup: dict[int, str]) -> tuple[str, str]:
    extras = item.get("extras") if isinstance(item.get("extras"), dict) else {}
    ids = extras.get("menu_item_allergens_ids") or []
    if not isinstance(ids, list):
        ids = [ids]

    names = []
    clean_ids = []
    for raw_id in ids:
        try:
            allergen_id = int(raw_id)
        except (TypeError, ValueError):
            continue
        clean_ids.append(str(allergen_id))
        names.append(extra_lookup.get(allergen_id, str(allergen_id)))
    return "; ".join(clean_ids), "; ".join(names)


def describe_option_groups(groups: list[dict[str, Any]], currency: str) -> str:
    pieces: list[str] = []
    for group in groups or []:
        group_name = clean_text(group.get("name")) or "Options"
        required = "required" if group.get("required") else "optional"
        min_count = group.get("force_min")
        max_count = group.get("force_max")
        count_bits = []
        if min_count not in (None, ""):
            count_bits.append(f"min {min_count}")
        if max_count not in (None, ""):
            count_bits.append(f"max {max_count}")

        options = []
        for option in group.get("options") or []:
            option_name = clean_text(option.get("name"))
            option_price = option.get("price")
            if option_price not in (None, "", 0, 0.0):
                option_name = f"{option_name} (+{format_money(option_price, currency)})"
            if option.get("is_out_of_stock"):
                option_name = f"{option_name} [out of stock]"
            options.append(option_name)

        count_text = f"; {'; '.join(count_bits)}" if count_bits else ""
        option_text = ", ".join([opt for opt in options if opt])
        pieces.append(f"{group_name} [{required}{count_text}]: {option_text}")
    return " | ".join([piece for piece in pieces if piece.strip()])


def describe_sizes(item: dict[str, Any], currency: str) -> str:
    base_price = item.get("price") or 0
    pieces: list[str] = []
    for size in item.get("sizes") or []:
        size_name = clean_text(size.get("name")) or "Size"
        add_price = size.get("price") or 0
        total = base_price + add_price
        piece = f"{size_name}: {format_money(total, currency)}"
        if add_price:
            piece += f" (+{format_money(add_price, currency)})"
        size_groups = describe_option_groups(size.get("groups") or [], currency)
        if size_groups:
            piece += f" [{size_groups}]"
        pieces.append(piece)
    return " | ".join(pieces)


def normalize_input_url(url: str) -> str:
    url = clean_text(url)
    if not url:
        raise ValueError("A FoodBooking URL is required.")
    if not urlparse(url).scheme:
        return "https://" + url.lstrip("/")
    return url


def query_value(url: str, *names: str) -> str:
    query = parse_qs(urlparse(url).query)
    lowered = {key.lower(): value for key, value in query.items()}
    for name in names:
        values = lowered.get(name.lower())
        if values and values[0]:
            return clean_text(values[0])
    return ""


def decode_response_body(response: Any) -> bytes:
    raw = response.read()
    if response.headers.get("Content-Encoding", "").lower() == "gzip":
        raw = gzip.decompress(raw)
    return raw


def response_text(response: Any) -> str:
    raw = decode_response_body(response)
    charset = response.headers.get_content_charset() or "utf-8"
    return raw.decode(charset, errors="replace")


def text_variants(text: str) -> list[str]:
    variants = []
    current = text or ""
    for value in (
        current,
        html_unescape(current),
        unquote(html_unescape(current)),
        current.replace("\\/", "/").replace('\\"', '"'),
        unquote(html_unescape(current)).replace("\\/", "/").replace('\\"', '"'),
    ):
        if value and value not in variants:
            variants.append(value)
    return variants


def clean_discovered_value(value: str) -> str:
    value = html_unescape(unquote(clean_text(value)))
    return value.strip().strip("\"' ,;")


def find_named_value(text: str, names: list[str]) -> str:
    for variant in text_variants(text):
        for name in names:
            escaped_name = re.escape(name)
            patterns = [
                rf"[\"']{escaped_name}[\"']\s*:\s*[\"']([^\"']+)[\"']",
                rf"\b{escaped_name}\b\s*[:=]\s*[\"']?([A-Za-z0-9_-]{{8,}})",
                rf"{escaped_name}=([^&\"'<>\s]+)",
            ]
            for pattern in patterns:
                match = re.search(pattern, variant, re.IGNORECASE)
                if match:
                    return clean_discovered_value(match.group(1))
    return ""


def find_embedded_menu_url(text: str, base_url: str) -> str:
    for variant in text_variants(text):
        variant = variant.replace("\\u0026", "&").replace("\\/", "/")
        match = FOODBOOKING_MENU_URL_RE.search(variant)
        if not match:
            continue
        found = html_unescape(match.group("url")).replace("\\u0026", "&")
        if found.startswith("//"):
            return f"{urlparse(base_url).scheme or 'https'}:{found}"
        return urljoin(base_url, found)
    return ""


def open_page(opener: Any, url: str, timeout: int) -> tuple[str, str]:
    page_headers = {
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    }
    response = opener.open(Request(url, headers=page_headers), timeout=timeout)
    return response.geturl() or url, response_text(response)


def discover_api_details(url: str, timeout: int) -> dict[str, Any]:
    start_url = normalize_input_url(url)
    cookie_jar = CookieJar()
    opener = build_opener(HTTPCookieProcessor(cookie_jar))
    pages: list[tuple[str, str, str]] = []

    final_url, page_text = open_page(opener, start_url, timeout)
    pages.append((start_url, final_url, page_text))

    embedded_url = find_embedded_menu_url(page_text, final_url)
    if embedded_url and embedded_url not in {start_url, final_url}:
        embedded_final_url, embedded_text = open_page(opener, embedded_url, timeout)
        pages.insert(0, (embedded_url, embedded_final_url, embedded_text))

    for requested_url, final_url, text in pages:
        combined_text = "\n".join([requested_url, final_url, text])
        company_uid = (
            query_value(requested_url, "company_uid", "companyUid")
            or query_value(final_url, "company_uid", "companyUid")
            or find_named_value(combined_text, ["company_uid", "companyUid"])
        )
        restaurant_uid = (
            query_value(requested_url, "restaurant_uid", "restaurantUid")
            or query_value(final_url, "restaurant_uid", "restaurantUid")
            or find_named_value(combined_text, ["restaurant_uid", "restaurantUid"])
        )
        if not restaurant_uid:
            continue

        facebook = (
            query_value(requested_url, "facebook")
            or query_value(final_url, "facebook")
            or find_named_value(combined_text, ["facebook"])
        )
        parsed = urlparse(final_url or requested_url)
        if not parsed.scheme or not parsed.netloc:
            continue

        return {
            "opener": opener,
            "api_url": f"{parsed.scheme}://{parsed.netloc}/api/cart/init",
            "source_url": final_url or requested_url,
            "company_uid": company_uid or None,
            "restaurant_uid": restaurant_uid,
            "facebook": facebook,
        }

    raise ValueError(
        "Could not discover FoodBooking restaurant_uid from the URL/page."
    )


def fetch_json_from_api(url: str, language: str, timeout: int) -> tuple[dict[str, Any], str]:
    details = discover_api_details(url, timeout)
    api_url = details["api_url"]
    source_url = details["source_url"]
    company_uid = details["company_uid"]
    restaurant_uid = details["restaurant_uid"]
    facebook = details["facebook"]
    opener = details["opener"]

    parsed = urlparse(api_url)

    source = "facebook" if (facebook and facebook.lower() == "true") else "website"
    body = {
        "#": None,
        "company_uid": company_uid,
        "restaurant_uid": restaurant_uid,
        "facebook": facebook or None,
        "elementId": None,
        "doCheckout": False,
        "operation": None,
        "showBack": False,
        "payload": {
            "language_code": language,
            "init": 1,
            "source": source,
            "reference": None,
        },
    }

    api_headers = {
        "User-Agent": USER_AGENT,
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json",
        "Origin": f"{parsed.scheme}://{parsed.netloc}",
        "Referer": source_url,
    }
    request = Request(
        api_url,
        data=json.dumps(body).encode("utf-8"),
        headers=api_headers,
        method="POST",
    )
    response = opener.open(request, timeout=timeout)
    raw = decode_response_body(response)

    payload = json.loads(raw.decode("utf-8"))
    if "restaurant" not in payload or "menu" not in payload.get("restaurant", {}):
        raise RuntimeError("The API response did not contain restaurant.menu data.")
    return payload, source_url


def flatten_api_payload(payload: dict[str, Any], source_url: str) -> dict[str, Any]:
    restaurant = payload.get("restaurant") or {}
    menu = restaurant.get("menu") or {}
    categories = menu.get("categories") or []
    currency = menu.get("currency") or restaurant.get("currency") or "THB"
    pictures = restaurant.get("pictures") or {}

    extra_lookup = {}
    for detail in payload.get("menu_extra_details") or []:
        if isinstance(detail, dict) and detail.get("id") is not None:
            try:
                extra_lookup[int(detail["id"])] = format_extra_name(detail.get("name"))
            except (TypeError, ValueError):
                pass

    item_rows: list[dict[str, Any]] = []
    category_rows: list[dict[str, Any]] = []

    for cat_index, category in enumerate(categories, start=1):
        cat_name = clean_text(category.get("name"))
        cat_local, cat_english = split_local_english(cat_name)
        cat_description = clean_text(category.get("description"))
        cat_image = build_picture_url(pictures, f"category-{category.get('id')}")
        items = category.get("items") or []

        category_rows.append(
            {
                "Category Order": cat_index,
                "Category Name": cat_name,
                "Category Local Name": cat_local,
                "Category English Name": cat_english,
                "Category Description": cat_description,
                "Category Active": bool(category.get("active")),
                "Item Count": len(items),
                "Category ID": category.get("id"),
                "Image URL": cat_image,
            }
        )

        for item_index, item in enumerate(items, start=1):
            item_name = clean_text(item.get("name"))
            item_local, item_english = split_local_english(item_name)
            tags = normalize_tags(item.get("tags"))
            dietary, dietary_reason = infer_dietary(item, category)
            allergen_ids, allergen_names = extract_allergens(item, extra_lookup)
            base_price = item.get("price")
            category_groups = category.get("groups") or []
            item_groups = item.get("groups") or []
            all_groups = category_groups + item_groups
            groups = describe_option_groups(all_groups, currency)
            sizes = describe_sizes(item, currency)
            item_image = build_picture_url(pictures, f"menu_item-{item.get('id')}")
            item_description = clean_text(item.get("description"))
            ingredients = clean_text(item.get("ingredients")) or item_description or cat_description
            export_description = item_description or ingredients or cat_description

            item_rows.append(
                {
                    "Category Name": cat_name,
                    "Item Name": item_name,
                    "Description": export_description,
                    "Price": format_money(base_price, currency),
                    "Dietary": dietary,
                    "Category English Name": cat_english,
                    "Item English Name": item_english,
                    "Category Description": cat_description,
                    "Ingredients": ingredients,
                    "Price Numeric": base_price,
                    "Dietary Detail": dietary_reason,
                    "Tags / Dietary Badges": "; ".join(tags),
                    "Allergen IDs": allergen_ids,
                    "Allergens": allergen_names,
                    "Sizes": sizes,
                    "Option Groups": groups,
                    "Additives": clean_text(item.get("additives")),
                    "Item Active": bool(item.get("active")),
                    "Category Active": bool(category.get("active")),
                    "Out Of Stock": bool(item.get("is_out_of_stock")),
                    "Category Order": cat_index,
                    "Item Order": item_index,
                    "Category ID": category.get("id"),
                    "Item ID": item.get("id"),
                    "Image URL": item_image,
                    "Source": "FoodBooking API",
                }
            )

    promotions = []
    for promo in (payload.get("promotions") or {}).get("showcase") or []:
        promotions.append(
            {
                "Promotion ID": promo.get("id"),
                "Name": clean_text(promo.get("name")),
                "Description": clean_text(promo.get("description")),
                "Type": clean_text(promo.get("type")),
                "Coupon": clean_text(promo.get("coupon")),
                "Active": bool(promo.get("active")),
                "Sort": promo.get("sort"),
                "Usage Counter": promo.get("usage_counter"),
            }
        )

    expected_count = (
        restaurant.get("menu_item_count")
        or (restaurant.get("settings") or {}).get("menu_item_count")
        or len(item_rows)
    )
    summary_rows = [
        {"Field": "Restaurant", "Value": clean_text(restaurant.get("name"))},
        {"Field": "Restaurant UID", "Value": clean_text(restaurant.get("uid"))},
        {"Field": "Menu Name", "Value": clean_text(menu.get("name"))},
        {"Field": "Category Count", "Value": len(category_rows)},
        {"Field": "Extracted Item Count", "Value": len(item_rows)},
        {"Field": "Restaurant Reported Item Count", "Value": expected_count},
        {"Field": "Count Check", "Value": "OK" if len(item_rows) == expected_count else "MISMATCH"},
        {"Field": "Source URL", "Value": source_url},
        {
            "Field": "Exported At UTC",
            "Value": datetime.now(timezone.utc).replace(microsecond=0).isoformat(),
        },
    ]

    return {
        "restaurant": restaurant,
        "menu": menu,
        "expected_count": expected_count,
        "items": item_rows,
        "categories": category_rows,
        "promotions": promotions,
        "summary": summary_rows,
    }


def column_letter(index: int) -> str:
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def cell_xml(row_index: int, col_index: int, value: Any, header: bool = False) -> str:
    ref = f"{column_letter(col_index)}{row_index}"
    style = ' s="1"' if header else ""
    if value is None:
        return f'<c r="{ref}"{style}/>'
    if isinstance(value, bool):
        text = "TRUE" if value else "FALSE"
        return f'<c r="{ref}" t="inlineStr"{style}><is><t>{text}</t></is></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style}><v>{value}</v></c>'
    text = xml_escape(value)
    return f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">{text}</t></is></c>'


def sheet_xml(rows: list[dict[str, Any]], headers: list[str]) -> str:
    max_row = max(len(rows) + 1, 1)
    max_col = max(len(headers), 1)
    dimension = f"A1:{column_letter(max_col)}{max_row}"

    widths = []
    for idx, header in enumerate(headers, start=1):
        values = [clean_text(header)]
        values.extend(clean_text(row.get(header, "")) for row in rows[:200])
        width = min(max(max((len(value) for value in values), default=10) + 2, 10), 60)
        widths.append(f'<col min="{idx}" max="{idx}" width="{width}" customWidth="1"/>')

    row_parts = []
    header_cells = [cell_xml(1, col_idx, header, header=True) for col_idx, header in enumerate(headers, start=1)]
    row_parts.append(f'<row r="1">{"".join(header_cells)}</row>')
    for row_idx, row in enumerate(rows, start=2):
        cells = [cell_xml(row_idx, col_idx, row.get(header, "")) for col_idx, header in enumerate(headers, start=1)]
        row_parts.append(f'<row r="{row_idx}">{"".join(cells)}</row>')

    auto_filter = f'<autoFilter ref="{dimension}"/>' if headers else ""
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="{dimension}"/>
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>{"".join(widths)}</cols>
  <sheetData>{"".join(row_parts)}</sheetData>
  {auto_filter}
</worksheet>'''


def safe_sheet_name(name: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", " ", clean_text(name))[:31].strip() or "Sheet"
    candidate = cleaned
    counter = 2
    while candidate in used:
        suffix = f" {counter}"
        candidate = cleaned[: 31 - len(suffix)] + suffix
        counter += 1
    used.add(candidate)
    return candidate


def workbook_xml(sheet_names: list[str]) -> str:
    sheets = []
    for idx, name in enumerate(sheet_names, start=1):
        sheets.append(
            f'<sheet name="{xml_escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>'
        )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>{"".join(sheets)}</sheets>
</workbook>'''


def workbook_rels_xml(sheet_count: int) -> str:
    rels = []
    for idx in range(1, sheet_count + 1):
        rels.append(
            f'<Relationship Id="rId{idx}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
    rels.append(
        f'<Relationship Id="rId{sheet_count + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {"".join(rels)}
</Relationships>'''


def content_types_xml(sheet_count: int) -> str:
    sheets = []
    for idx in range(1, sheet_count + 1):
        sheets.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  {"".join(sheets)}
</Types>'''


def styles_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>'''


def root_rels_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''


def core_xml() -> str:
    now = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/"
 xmlns:dcterms="http://purl.org/dc/terms/"
 xmlns:dcmitype="http://purl.org/dc/dcmitype/"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>foodbooking_menu_to_excel.py</dc:creator>
  <cp:lastModifiedBy>foodbooking_menu_to_excel.py</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>'''


def app_xml(sheet_count: int) -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Python</Application>
  <DocSecurity>0</DocSecurity>
  <ScaleCrop>false</ScaleCrop>
  <HeadingPairs>
    <vt:vector size="2" baseType="variant">
      <vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>
      <vt:variant><vt:i4>{sheet_count}</vt:i4></vt:variant>
    </vt:vector>
  </HeadingPairs>
</Properties>'''


def write_xlsx(path: Path, sheets: list[tuple[str, list[dict[str, Any]], list[str]]]) -> None:
    used_names: set[str] = set()
    safe_names = [safe_sheet_name(name, used_names) for name, _, _ in sheets]

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml(len(sheets)))
        zf.writestr("_rels/.rels", root_rels_xml())
        zf.writestr("docProps/core.xml", core_xml())
        zf.writestr("docProps/app.xml", app_xml(len(sheets)))
        zf.writestr("xl/workbook.xml", workbook_xml(safe_names))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml(len(sheets)))
        zf.writestr("xl/styles.xml", styles_xml())
        for idx, (_, rows, headers) in enumerate(sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sheet_xml(rows, headers))


def fetch_rows_with_selenium(url: str, timeout: int, headless: bool) -> dict[str, Any]:
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.webdriver.support.ui import WebDriverWait
        from webdriver_manager.chrome import ChromeDriverManager
    except ImportError as exc:
        raise RuntimeError(
            "Selenium fallback needs: pip install selenium webdriver-manager"
        ) from exc

    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1400,1200")
    options.add_argument("--disable-notifications")

    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    try:
        driver.get(url)
        wait = WebDriverWait(driver, timeout)
        for text in ("Reject all", "Accept all"):
            try:
                button = WebDriverWait(driver, 4).until(
                    EC.element_to_be_clickable(
                        (By.XPATH, f"//*[self::button or @role='button'][contains(., '{text}')]")
                    )
                )
                button.click()
                break
            except Exception:
                pass

        wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, ".m-category-container")))
        for _ in range(20):
            driver.execute_script(
                "const el=document.querySelector('.js-scrollable-content')||document.scrollingElement;"
                "if(el){el.scrollTop=el.scrollHeight;}"
            )
            time.sleep(0.2)

        dom_rows = driver.execute_script(
            """
            return [...document.querySelectorAll('.m-category-container')].flatMap((cat, catIndex) => {
              const catName = (cat.querySelector('.m-category-name-container')?.innerText || '').trim();
              const items = [...cat.querySelectorAll('.m-item-container.js-m-item')];
              return items.map((item, itemIndex) => {
                const lines = (item.innerText || '').split('\\n').map(x => x.trim()).filter(Boolean);
                const priceIndex = lines.findIndex(x => /^\\d+(?:[.,]\\d+)?$/.test(x) || /^฿\\s*\\d+/.test(x));
                const name = lines[0] || '';
                const description = priceIndex > 1 ? lines.slice(1, priceIndex).join(' ') : '';
                const price = priceIndex >= 0 ? lines[priceIndex] : '';
                const badges = lines.filter(x => /allergens:/i.test(x)).join('; ');
                return {
                  'Category Name': catName,
                  'Item Name': name,
                  'Description': description,
                  'Price': price ? price.replace(/^฿\\s*/, '') : '',
                  'Dietary': badges.toLowerCase().includes('vegan') || badges.toLowerCase().includes('vegetarian') ? 'Veg' : 'Check',
                  'Tags / Dietary Badges': badges.replace(/^Allergens:\\s*/i, ''),
                  'Category Order': catIndex + 1,
                  'Item Order': itemIndex + 1,
                  'Source': 'Selenium DOM fallback'
                };
              });
            });
            """
        )
    finally:
        driver.quit()

    summary = [
        {"Field": "Source", "Value": "Selenium DOM fallback"},
        {"Field": "Source URL", "Value": url},
        {"Field": "Extracted Item Count", "Value": len(dom_rows)},
        {
            "Field": "Exported At UTC",
            "Value": datetime.now(timezone.utc).replace(microsecond=0).isoformat(),
        },
    ]
    return {"items": dom_rows, "categories": [], "promotions": [], "summary": summary, "expected_count": len(dom_rows)}


def build_sheets(data: dict[str, Any], selected_item_headers: list[str] | None = None) -> list[tuple[str, list[dict[str, Any]], list[str]]]:
    items = data.get("items") or []
    categories = data.get("categories") or []

    # Check if dual-language names actually exist in the menu
    has_dual_items = any(
        item.get("Item English Name") and item.get("Item Name") != item.get("Item English Name")
        for item in items
    )
    has_dual_categories = any(
        cat.get("Category English Name") and cat.get("Category Name") != cat.get("Category English Name")
        for cat in categories
    )
    has_dual = has_dual_items or has_dual_categories

    item_headers = [
        "Category Name",
        "Item Name",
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
        "Source",
    ]
    if has_dual:
        item_headers.insert(4, "Category English Name")
        item_headers.insert(5, "Item English Name")

    if selected_item_headers is not None:
        item_headers = [h for h in item_headers if h in selected_item_headers]

    category_headers = [
        "Category Order",
        "Category Name",
        "Category Description",
        "Category Active",
        "Item Count",
        "Category ID",
        "Image URL",
    ]
    if has_dual:
        category_headers.insert(2, "Category Local Name")
        category_headers.insert(3, "Category English Name")

    promo_headers = [
        "Promotion ID",
        "Name",
        "Description",
        "Type",
        "Coupon",
        "Active",
        "Sort",
        "Usage Counter",
    ]
    summary_headers = ["Field", "Value"]

    sheets = [
        ("Menu Items", items, item_headers),
        ("Categories", categories, category_headers),
    ]
    if data.get("promotions"):
        sheets.append(("Promotions", data.get("promotions") or [], promo_headers))
    sheets.append(("Summary", data.get("summary") or [], summary_headers))
    return sheets


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Export a FoodBooking restaurant menu to an Excel .xlsx file."
    )
    parser.add_argument("--url", default=DEFAULT_URL, help="FoodBooking menu URL.")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Output .xlsx file path.")
    parser.add_argument("--language", default="en", help="Menu language code used by the API.")
    parser.add_argument("--timeout", type=int, default=30, help="Network/browser timeout in seconds.")
    parser.add_argument(
        "--save-json",
        action="store_true",
        help="Also save the raw API JSON beside the Excel file.",
    )
    parser.add_argument(
        "--allow-count-mismatch",
        action="store_true",
        help="Write the file even if the API item count check does not match.",
    )
    parser.add_argument(
        "--selenium-fallback",
        action="store_true",
        help="If API extraction fails, try Selenium DOM scraping as a backup.",
    )
    parser.add_argument(
        "--show-browser",
        action="store_true",
        help="Show Chrome when Selenium fallback is used.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    output_path = Path(args.output).resolve()

    try:
        print("Finding FoodBooking API details and fetching menu JSON...")
        payload, source_url = fetch_json_from_api(args.url, args.language, args.timeout)
        data = flatten_api_payload(payload, source_url)
        if args.save_json:
            raw_path = output_path.with_suffix(".raw.json")
            raw_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"Saved raw JSON: {raw_path}")
    except (HTTPError, URLError, TimeoutError, RuntimeError, ValueError, json.JSONDecodeError) as exc:
        if not args.selenium_fallback:
            print(f"API extraction failed: {exc}", file=sys.stderr)
            print("Tip: run again with --selenium-fallback if you want browser scraping backup.", file=sys.stderr)
            return 1
        print(f"API extraction failed, trying Selenium fallback: {exc}")
        data = fetch_rows_with_selenium(args.url, args.timeout, headless=not args.show_browser)

    item_count = len(data.get("items") or [])
    expected_count = data.get("expected_count")
    if expected_count and item_count != expected_count and not args.allow_count_mismatch:
        print(
            f"Count check failed: extracted {item_count} items, "
            f"but restaurant API reports {expected_count}.",
            file=sys.stderr,
        )
        print("Use --allow-count-mismatch only if you still want to write the file.", file=sys.stderr)
        return 1

    write_xlsx(output_path, build_sheets(data))
    print(f"Done: wrote {item_count} menu items to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

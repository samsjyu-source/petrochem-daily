#!/usr/bin/env python3
"""
Generate a mobile-friendly static HTML market report (index.html)
from the `maintable` worksheet in `line automatic.xlsx`.
Zero external dependencies (Python 3 standard library only).
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

BRENT_CHART_BASE_URL = (
    "https://ssltvc.investing.com/"
    "?pair_ID=8833&height=340&width=360&interval=300"
    "&plotStyle=line&domain_ID=1&lang_ID=1&timezone_ID=22"
)


def col_letters_to_index(col: str) -> int:
    """Convert Excel column letters (e.g. 'A', 'B', 'AA') to 1-based index."""
    idx = 0
    for ch in col.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def parse_cell_ref(ref: str) -> tuple[int, int]:
    """Split an Excel cell reference like 'AA3' into (row, col_index)."""
    match = re.match(r"^([A-Za-z]+)(\d+)$", ref.strip())
    if not match:
        raise ValueError(f"Invalid cell reference: {ref!r}")
    col_str, row_str = match.groups()
    return int(row_str), col_letters_to_index(col_str)


def excel_serial_to_date(serial_value: str, date1904: bool = False) -> str:
    """Convert an Excel serial date number to YYYY-MM-DD."""
    serial_days = int(float(serial_value))
    if date1904:
        base = dt.date(1904, 1, 1)
        return (base + dt.timedelta(days=serial_days)).isoformat()
    # Excel 1900 date system includes the 1900-02-29 leap year bug (serial 60).
    if serial_days >= 60:
        base = dt.date(1899, 12, 30)
    else:
        base = dt.date(1899, 12, 31)
    return (base + dt.timedelta(days=serial_days)).isoformat()


def load_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    """Read xl/sharedStrings.xml if present."""
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    ns = {"s": MAIN_NS}
    strings: list[str] = []
    for si in root.findall("s:si", ns):
        parts = [t.text or "" for t in si.findall(".//s:t", ns)]
        strings.append("".join(parts))
    return strings


def find_sheet_path(zf: zipfile.ZipFile, sheet_name: str) -> tuple[str, bool]:
    """Locate the worksheet XML path for `sheet_name` and detect 1904 date mode."""
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    ns = {"s": MAIN_NS}

    wb_pr = wb_root.find("s:workbookPr", ns)
    date1904 = False
    if wb_pr is not None:
        raw_1904 = wb_pr.attrib.get("date1904", "").lower()
        date1904 = raw_1904 in ("1", "true")

    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_map: dict[str, str] = {}
    for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        rel_map[rel.attrib["Id"]] = rel.attrib["Target"]

    target_rel_id: str | None = None
    for sheet in wb_root.findall(".//s:sheet", ns):
        if sheet.attrib.get("name") == sheet_name:
            target_rel_id = sheet.attrib.get(f"{{{REL_NS}}}id")
            break

    if not target_rel_id or target_rel_id not in rel_map:
        available = [s.attrib.get("name", "") for s in wb_root.findall(".//s:sheet", ns)]
        raise KeyError(
            f"Worksheet '{sheet_name}' not found. Available sheets: {available}"
        )

    target = rel_map[target_rel_id].lstrip("/")
    if not target.startswith("xl/"):
        target = f"xl/{target}"
    return target, date1904


def read_worksheet_cells(
    zf: zipfile.ZipFile, sheet_path: str, shared_strings: list[str]
) -> dict[tuple[int, int], tuple[str, str | None]]:
    """Return {(row, col): (cell_type, raw_value)} for non-empty cells."""
    root = ET.fromstring(zf.read(sheet_path))
    ns = {"s": MAIN_NS}
    cells: dict[tuple[int, int], tuple[str, str | None]] = {}

    for cell in root.findall(".//s:sheetData/s:row/s:c", ns):
        ref = cell.attrib.get("r")
        if not ref:
            continue
        row, col = parse_cell_ref(ref)
        cell_type = cell.attrib.get("t", "")

        v_el = cell.find("s:v", ns)
        is_el = cell.find("s:is", ns)
        val: str | None = None

        if cell_type == "s" and v_el is not None and v_el.text is not None:
            idx = int(v_el.text)
            val = shared_strings[idx] if 0 <= idx < len(shared_strings) else None
        elif cell_type == "inlineStr" and is_el is not None:
            val = "".join(t.text or "" for t in is_el.findall(".//s:t", ns))
        elif v_el is not None:
            val = v_el.text

        cells[(row, col)] = (cell_type, val)

    return cells


def format_decimal_str(raw_val: str | None, show_plus: bool = False) -> tuple[str, float | None]:
    """Format a numeric string with commas and clean decimals without float drift."""
    if raw_val is None or str(raw_val).strip() == "":
        return "-", None
    text = str(raw_val).strip()
    try:
        dec = Decimal(text)
    except InvalidOperation:
        return text, None

    if dec == 0:
        return "0", 0.0

    sign = ""
    if dec < 0:
        sign = "-"
        dec = -dec
    elif show_plus and dec > 0:
        sign = "+"

    fixed = f"{dec:f}"
    if "." in fixed:
        int_part, frac_part = fixed.split(".", 1)
        frac_part = frac_part.rstrip("0")
    else:
        int_part, frac_part = fixed, ""

    int_formatted = f"{int(int_part):,}"
    formatted = f"{sign}{int_formatted}.{frac_part}" if frac_part else f"{sign}{int_formatted}"
    return formatted, float(Decimal(text))


def detect_unit(item_name: str) -> tuple[str, bool]:
    """Return (unit_label, is_rmb) according to item name rules."""
    lowered = item_name.lower()
    if "domestic" in lowered or "ex-tank" in lowered:
        return "人民幣/噸", True
    return "美元/噸", False


def parse_quote_date(cell: tuple[str, str | None] | None, date1904: bool) -> str:
    """Parse A6 date cell into YYYY-MM-DD (or raw string if already text)."""
    if not cell:
        return "未提供"
    cell_type, val = cell
    if val is None or str(val).strip() == "":
        return "未提供"
    text = str(val).strip()
    if cell_type in ("s", "inlineStr", "str"):
        return text
    try:
        return excel_serial_to_date(text, date1904=date1904)
    except ValueError:
        return text


def extract_market_data(xlsx_path: Path, sheet_name: str = "maintable") -> dict[str, Any]:
    """Extract quote date and grouped petrochemical market items from Excel."""
    if not xlsx_path.exists():
        raise FileNotFoundError(f"找不到 Excel 檔案：{xlsx_path}")

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        shared_strings = load_shared_strings(zf)
        sheet_path, date1904 = find_sheet_path(zf, sheet_name)
        cells = read_worksheet_cells(zf, sheet_path, shared_strings)

    quote_date = parse_quote_date(cells.get((6, 1)), date1904=date1904)

    max_col = max((col for (row, col) in cells if row in (1, 2, 3, 4)), default=1)

    groups_order: list[str] = []
    groups_map: dict[str, list[dict[str, Any]]] = {}
    rmb_count = 0
    total_items = 0

    for col in range(2, max_col + 1):
        group_cell = cells.get((1, col))
        item_cell = cells.get((2, col))
        group_name = (group_cell[1] or "").strip() if group_cell and group_cell[1] else ""
        item_name = (item_cell[1] or "").strip() if item_cell and item_cell[1] else ""

        if not group_name or not item_name:
            continue

        val_cell = cells.get((3, col))
        chg_cell = cells.get((4, col))
        raw_price = val_cell[1] if val_cell else None
        raw_change = chg_cell[1] if chg_cell else None

        price_str, price_num = format_decimal_str(raw_price, show_plus=False)
        change_str, change_num = format_decimal_str(raw_change, show_plus=True)
        unit_label, is_rmb = detect_unit(item_name)

        if is_rmb:
            rmb_count += 1

        if change_num is None:
            trend = "flat"
        elif change_num > 0:
            trend = "up"
        elif change_num < 0:
            trend = "down"
        else:
            trend = "flat"

        if group_name not in groups_map:
            groups_order.append(group_name)
            groups_map[group_name] = []

        groups_map[group_name].append(
            {
                "name": item_name,
                "price": price_str,
                "priceNum": price_num,
                "change": change_str,
                "changeNum": change_num,
                "trend": trend,
                "unit": unit_label,
                "isRmb": is_rmb,
            }
        )
        total_items += 1

    groups = [{"name": name, "items": groups_map[name]} for name in groups_order]

    return {
        "quoteDate": quote_date,
        "generatedAt": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "totalItems": total_items,
        "rmbCount": rmb_count,
        "usdCount": total_items - rmb_count,
        "groups": groups,
    }


def render_html(data: dict[str, Any]) -> str:
    """Render a self-contained, mobile-first HTML page."""
    quote_date = html.escape(data["quoteDate"])
    generated_at = html.escape(data["generatedAt"])
    groups = data["groups"]

    nav_buttons_html = [
        '<button type="button" class="nav-pill is-active" data-group="ALL" aria-pressed="true">'
        f'全部 <span class="pill-count">{data["totalItems"]}</span></button>'
    ]
    for grp in groups:
        g_name_esc = html.escape(grp["name"])
        g_attr_esc = html.escape(grp["name"], quote=True)
        nav_buttons_html.append(
            f'<button type="button" class="nav-pill" data-group="{g_attr_esc}" aria-pressed="false">'
            f'{g_name_esc} <span class="pill-count">{len(grp["items"])}</span></button>'
        )

    sections_html: list[str] = []
    for grp in groups:
        g_name_esc = html.escape(grp["name"])
        g_attr_esc = html.escape(grp["name"], quote=True)
        items_html: list[str] = []

        for item in grp["items"]:
            name_esc = html.escape(item["name"])
            price_esc = html.escape(item["price"])
            change_esc = html.escape(item["change"])
            unit_esc = html.escape(item["unit"])
            unit_cls = "unit-badge is-rmb" if item["isRmb"] else "unit-badge is-usd"

            if item["trend"] == "up":
                trend_cls = "chg-badge is-up"
                trend_icon = "▲"
            elif item["trend"] == "down":
                trend_cls = "chg-badge is-down"
                trend_icon = "▼"
            else:
                trend_cls = "chg-badge is-flat"
                trend_icon = "—"

            items_html.append(
                f"""
                <article class="quote-row">
                  <div class="quote-main">
                    <h3 class="item-name">{name_esc}</h3>
                    <span class="{unit_cls}">{unit_esc}</span>
                  </div>
                  <div class="quote-numbers">
                    <div class="item-price">{price_esc}</div>
                    <div class="{trend_cls}" aria-label="與前日變化 {change_esc}">
                      <span class="chg-icon" aria-hidden="true">{trend_icon}</span>
                      <span>{change_esc}</span>
                    </div>
                  </div>
                </article>"""
            )

        sections_html.append(
            f"""
            <section class="group-card" data-group-section="{g_attr_esc}">
              <header class="group-header">
                <h2 class="group-title">{g_name_esc}</h2>
                <span class="group-count">{len(grp["items"])} 項</span>
              </header>
              <div class="group-list">
                {"".join(items_html)}
              </div>
            </section>"""
        )

    nav_html = "\n          ".join(nav_buttons_html)
    body_sections_html = "\n        ".join(sections_html)
    chart_url_esc = html.escape(BRENT_CHART_BASE_URL, quote=True)
    summary_json = json.dumps(
        {
            "quoteDate": data["quoteDate"],
            "totalItems": data["totalItems"],
            "groups": [g["name"] for g in groups],
        },
        ensure_ascii=False,
    )

    return f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
  <title>石化行情日報｜{quote_date}</title>
  <style>
    :root {{
      --bg: #f1f5f9;
      --surface: #ffffff;
      --surface-soft: #f8fafc;
      --border: #e2e8f0;
      --text: #0f172a;
      --text-muted: #475569;
      --navy: #0f172a;
      --navy-2: #1e293b;
      --accent: #0284c7;
      --accent-soft: #e0f2fe;
      --up-text: #dc2626;
      --up-bg: #fef2f2;
      --up-border: #fecaca;
      --down-text: #059669;
      --down-bg: #ecfdf5;
      --down-border: #a7f3d0;
      --flat-text: #475569;
      --flat-bg: #f1f5f9;
      --flat-border: #cbd5e1;
      --rmb-text: #b45309;
      --rmb-bg: #fef3c7;
      --rmb-border: #fde68a;
      --radius: 16px;
      --shadow: 0 2px 10px rgba(15, 23, 42, 0.06);
    }}

    * {{
      box-sizing: border-box;
    }}

    html {{
      font-size: 16px;
      -webkit-text-size-adjust: 100%;
      scroll-behavior: smooth;
    }}

    body {{
      margin: 0;
      background: var(--bg);
      color: var(--text);
      font-family: -apple-system, BlinkMacSystemFont, "Noto Sans TC", "PingFang TC",
        "Microsoft JhengHei", "Segoe UI", Roboto, sans-serif;
      line-height: 1.5;
    }}

    .app-header {{
      background: linear-gradient(135deg, var(--navy) 0%, var(--navy-2) 100%);
      color: #ffffff;
      padding: 14px 16px 16px;
    }}

    .container {{
      width: 100%;
      max-width: 820px;
      margin: 0 auto;
    }}

    .header-inner {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }}

    .site-title {{
      margin: 0;
      font-size: 1.5rem;
      font-weight: 800;
      letter-spacing: 0.02em;
      line-height: 1.25;
    }}

    .site-subtitle {{
      margin: 4px 0 0;
      font-size: 0.9375rem;
      color: #cbd5e1;
    }}

    .date-pill {{
      display: inline-flex;
      align-items: center;
      gap: 8px;
      background: rgba(255, 255, 255, 0.14);
      border: 1px solid rgba(255, 255, 255, 0.24);
      border-radius: 999px;
      padding: 8px 16px;
      font-size: 1.0625rem;
      font-weight: 700;
      color: #ffffff;
      white-space: nowrap;
    }}

    .date-label {{
      font-weight: 500;
      color: #bae6fd;
      font-size: 0.9375rem;
    }}

    .main-content {{
      padding: 14px 12px 48px;
    }}

    /* Brent Chart Section at Top */
    .chart-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      overflow: hidden;
      margin-bottom: 14px;
    }}

    .chart-header {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 11px 14px;
      border-bottom: 1px solid var(--border);
      background: var(--surface-soft);
    }}

    .chart-title-wrap {{
      display: flex;
      align-items: center;
      gap: 10px;
    }}

    .live-dot {{
      width: 10px;
      height: 10px;
      border-radius: 50%;
      background: #10b981;
      box-shadow: 0 0 0 4px rgba(16, 185, 129, 0.18);
      flex-shrink: 0;
    }}

    .chart-title {{
      margin: 0;
      font-size: 1.1875rem;
      font-weight: 700;
      color: var(--text);
    }}

    .chart-meta {{
      display: inline-flex;
      align-items: center;
      gap: 10px;
      font-size: 0.875rem;
      color: var(--text-muted);
      font-weight: 500;
    }}

    .chart-ext-link {{
      color: var(--accent);
      text-decoration: none;
      font-weight: 700;
    }}

    .chart-ext-link:hover {{
      text-decoration: underline;
    }}

    .chart-frame-wrap {{
      width: 100%;
      padding: 8px;
      display: flex;
      justify-content: center;
      background: var(--surface-soft);
    }}

    .chart-iframe {{
      display: block;
      width: 100%;
      max-width: 100%;
      height: 280px;
      border: 0;
      border-radius: 8px;
      background: #ffffff;
    }}

    /* Sticky Group Navigation Bar */
    .group-nav-wrap {{
      position: sticky;
      top: 0;
      z-index: 50;
      background: rgba(241, 245, 249, 0.94);
      backdrop-filter: blur(8px);
      -webkit-backdrop-filter: blur(8px);
      padding: 10px 0;
      margin: 0 -12px 10px;
      border-bottom: 1px solid rgba(203, 213, 225, 0.7);
    }}

    .group-nav {{
      display: flex;
      align-items: center;
      gap: 8px;
      overflow-x: auto;
      padding: 2px 12px;
      scrollbar-width: none;
      -ms-overflow-style: none;
      scroll-snap-type: x proximity;
    }}

    .group-nav::-webkit-scrollbar {{
      display: none;
    }}

    .nav-pill {{
      flex: 0 0 auto;
      scroll-snap-align: start;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      min-height: 44px;
      padding: 8px 16px;
      border-radius: 999px;
      border: 1.5px solid #cbd5e1;
      background: #ffffff;
      color: var(--text);
      font-family: inherit;
      font-size: 1rem;
      font-weight: 600;
      cursor: pointer;
      transition: background-color 0.15s ease, color 0.15s ease, border-color 0.15s ease;
      -webkit-tap-highlight-color: transparent;
    }}

    .nav-pill:hover {{
      border-color: var(--accent);
      background: #f0f9ff;
    }}

    .nav-pill.is-active {{
      background: var(--navy);
      border-color: var(--navy);
      color: #ffffff;
    }}

    .pill-count {{
      font-size: 0.8125rem;
      font-weight: 700;
      padding: 1px 7px;
      border-radius: 999px;
      background: rgba(15, 23, 42, 0.08);
      color: var(--text-muted);
    }}

    .nav-pill.is-active .pill-count {{
      background: rgba(255, 255, 255, 0.22);
      color: #ffffff;
    }}

    /* Legend & Status Bar */
    .legend-bar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px 14px;
      padding: 6px 4px 12px;
      font-size: 0.9375rem;
      color: var(--text-muted);
    }}

    .legend-items {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 10px;
    }}

    .legend-chip {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      font-weight: 600;
    }}

    .legend-up {{ color: var(--up-text); }}
    .legend-down {{ color: var(--down-text); }}

    /* Group Cards */
    .groups-stack {{
      display: flex;
      flex-direction: column;
      gap: 16px;
    }}

    .group-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      overflow: hidden;
    }}

    .group-card.is-hidden {{
      display: none;
    }}

    .group-header {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      padding: 14px 16px;
      background: var(--surface-soft);
      border-bottom: 1px solid var(--border);
    }}

    .group-title {{
      margin: 0;
      font-size: 1.25rem;
      font-weight: 800;
      color: var(--navy);
      letter-spacing: 0.01em;
    }}

    .group-count {{
      font-size: 0.9375rem;
      font-weight: 700;
      color: var(--accent);
      background: var(--accent-soft);
      padding: 4px 12px;
      border-radius: 999px;
      white-space: nowrap;
    }}

    .group-list {{
      display: flex;
      flex-direction: column;
    }}

    .quote-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 15px 16px;
      border-bottom: 1px solid var(--border);
    }}

    .quote-row:last-child {{
      border-bottom: 0;
    }}

    .quote-main {{
      display: flex;
      flex-direction: column;
      align-items: flex-start;
      gap: 6px;
      min-width: 0;
      flex: 1 1 auto;
    }}

    .item-name {{
      margin: 0;
      font-size: 1.125rem;
      font-weight: 700;
      color: var(--text);
      line-height: 1.35;
      word-break: break-word;
    }}

    .unit-badge {{
      display: inline-block;
      font-size: 0.875rem;
      font-weight: 600;
      padding: 2px 10px;
      border-radius: 6px;
      line-height: 1.4;
    }}

    .unit-badge.is-usd {{
      color: var(--text-muted);
      background: var(--flat-bg);
      border: 1px solid var(--border);
    }}

    .unit-badge.is-rmb {{
      color: var(--rmb-text);
      background: var(--rmb-bg);
      border: 1px solid var(--rmb-border);
    }}

    .quote-numbers {{
      display: flex;
      flex-direction: column;
      align-items: flex-end;
      gap: 6px;
      flex-shrink: 0;
      text-align: right;
    }}

    .item-price {{
      font-size: 1.4375rem;
      font-weight: 800;
      color: var(--navy);
      font-variant-numeric: tabular-nums;
      line-height: 1.2;
      letter-spacing: -0.01em;
    }}

    .chg-badge {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 3px 10px;
      border-radius: 999px;
      font-size: 1rem;
      font-weight: 700;
      font-variant-numeric: tabular-nums;
      line-height: 1.35;
      border: 1px solid transparent;
    }}

    .chg-icon {{
      font-size: 0.78em;
    }}

    .chg-badge.is-up {{
      color: var(--up-text);
      background: var(--up-bg);
      border-color: var(--up-border);
    }}

    .chg-badge.is-down {{
      color: var(--down-text);
      background: var(--down-bg);
      border-color: var(--down-border);
    }}

    .chg-badge.is-flat {{
      color: var(--flat-text);
      background: var(--flat-bg);
      border-color: var(--flat-border);
    }}

    .page-footer {{
      margin-top: 28px;
      padding: 16px 8px;
      text-align: center;
      font-size: 0.875rem;
      color: var(--text-muted);
    }}

    .back-top-btn {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      margin-bottom: 12px;
      min-height: 44px;
      padding: 8px 20px;
      border-radius: 999px;
      border: 1px solid #cbd5e1;
      background: #ffffff;
      color: var(--navy);
      font-family: inherit;
      font-size: 0.9375rem;
      font-weight: 700;
      cursor: pointer;
    }}

    @media (min-width: 640px) {{
      .app-header {{
        padding: 22px 24px 24px;
      }}

      .main-content {{
        padding: 20px 20px 56px;
      }}

      .group-nav-wrap {{
        margin: 0 0 14px;
        border-radius: 14px;
        border: 1px solid rgba(203, 213, 225, 0.8);
      }}

      .chart-iframe {{
        height: 380px;
      }}

      .quote-row {{
        padding: 16px 20px;
      }}

      .item-name {{
        font-size: 1.1875rem;
      }}

      .item-price {{
        font-size: 1.5rem;
      }}
    }}
  </style>
</head>
<body>
  <header class="app-header" id="top">
    <div class="container header-inner">
      <div>
        <h1 class="site-title">石化行情日報</h1>
        <p class="site-subtitle">Daily Petrochemical Market Quotations</p>
      </div>
      <div class="date-pill" aria-label="行情日期 {quote_date}">
        <span class="date-label">行情日期</span>
        <span>{quote_date}</span>
      </div>
    </div>
  </header>

  <main class="main-content">
    <div class="container">
      <!-- Brent Crude Oil Live Chart -->
      <section class="chart-card" aria-label="Brent 油價走勢圖">
        <div class="chart-header">
          <div class="chart-title-wrap">
            <span class="live-dot" aria-hidden="true"></span>
            <h2 class="chart-title">Brent 原油走勢圖</h2>
          </div>
          <span class="chart-meta">
            <span>Investing.com 即時線圖</span>
            <a class="chart-ext-link" href="{chart_url_esc}" target="_blank" rel="noopener noreferrer">另開圖表 ↗</a>
          </span>
        </div>
        <div class="chart-frame-wrap" id="chartContainer">
          <iframe
            id="brentChartFrame"
            class="chart-iframe"
            title="Brent 原油即時走勢圖"
            src="{chart_url_esc}"
            loading="eager"
            referrerpolicy="no-referrer-when-downgrade"
          ></iframe>
        </div>
      </section>

      <!-- Group Navigation Bar -->
      <div class="group-nav-wrap" id="navAnchor">
        <nav class="group-nav" aria-label="群組分類導覽列">
          {nav_html}
        </nav>
      </div>

      <div class="legend-bar">
        <div id="activeStatus">顯示：全部群組（共 {data["totalItems"]} 項）</div>
        <div class="legend-items">
          <span class="legend-chip legend-up">▲ 較前日上漲</span>
          <span class="legend-chip legend-down">▼ 較前日下跌</span>
        </div>
      </div>

      <!-- Market Data Sections -->
      <div class="groups-stack" id="groupsContainer">
        {body_sections_html}
      </div>

      <footer class="page-footer">
        <button type="button" class="back-top-btn" id="backToTopBtn">回到頂部 ▲</button>
        <div>行情日期：{quote_date} ｜ 網頁產生時間：{generated_at}</div>
      </footer>
    </div>
  </main>

  <script>
    (function () {{
      var META = {summary_json};
      var pills = Array.prototype.slice.call(document.querySelectorAll(".nav-pill"));
      var sections = Array.prototype.slice.call(document.querySelectorAll("[data-group-section]"));
      var statusEl = document.getElementById("activeStatus");
      var navAnchor = document.getElementById("navAnchor");
      var backTopBtn = document.getElementById("backToTopBtn");
      var activeGroup = "ALL";

      function setActiveGroup(groupName, shouldScroll) {{
        if (groupName !== "ALL" && activeGroup === groupName) {{
          groupName = "ALL";
        }}
        activeGroup = groupName;

        var visibleItems = 0;
        sections.forEach(function (sec) {{
          var name = sec.getAttribute("data-group-section");
          var match = groupName === "ALL" || name === groupName;
          sec.classList.toggle("is-hidden", !match);
          if (match) {{
            visibleItems += sec.querySelectorAll(".quote-row").length;
          }}
        }});

        pills.forEach(function (btn) {{
          var isMatch = btn.getAttribute("data-group") === groupName;
          btn.classList.toggle("is-active", isMatch);
          btn.setAttribute("aria-pressed", isMatch ? "true" : "false");
          if (isMatch && btn.scrollIntoView) {{
            btn.scrollIntoView({{ behavior: "smooth", block: "nearest", inline: "center" }});
          }}
        }});

        if (statusEl) {{
          statusEl.textContent =
            groupName === "ALL"
              ? "顯示：全部群組（共 " + META.totalItems + " 項）"
              : "顯示：" + groupName + "（共 " + visibleItems + " 項）";
        }}

        if (shouldScroll && navAnchor) {{
          var rect = navAnchor.getBoundingClientRect();
          if (rect.top < 0 || rect.top > window.innerHeight * 0.55) {{
            navAnchor.scrollIntoView({{ behavior: "smooth", block: "start" }});
          }}
        }}
      }}

      pills.forEach(function (btn) {{
        btn.addEventListener("click", function () {{
          setActiveGroup(btn.getAttribute("data-group"), true);
        }});
      }});

      if (backTopBtn) {{
        backTopBtn.addEventListener("click", function () {{
          window.scrollTo({{ top: 0, behavior: "smooth" }});
        }});
      }}

      // Adjust Brent chart URL width/height for mobile vs desktop screen
      var frame = document.getElementById("brentChartFrame");
      var container = document.getElementById("chartContainer");
      var lastAppliedWidth = 0;

      function syncBrentChartSize() {{
        if (!frame || !container) return;
        var innerWidth = Math.max(300, Math.min(Math.floor(container.clientWidth - 16), 780));
        if (Math.abs(innerWidth - lastAppliedWidth) < 28) return;
        lastAppliedWidth = innerWidth;

        var chartHeight = innerWidth < 520 ? 280 : 380;
        frame.style.width = innerWidth + "px";
        frame.style.height = chartHeight + "px";

        var url = new URL(frame.src);
        url.searchParams.set("width", String(innerWidth));
        url.searchParams.set("height", String(chartHeight));
        if (frame.src !== url.toString()) {{
          frame.src = url.toString();
        }}
      }}

      syncBrentChartSize();
      var resizeTimer = null;
      window.addEventListener("resize", function () {{
        clearTimeout(resizeTimer);
        resizeTimer = setTimeout(syncBrentChartSize, 250);
      }});
    }})();
  </script>
</body>
</html>
"""


def main() -> int:
    parser = argparse.ArgumentParser(
        description="將 Excel (maintable) 轉換為手機友善的 GitHub Pages 行情網頁"
    )
    parser.add_argument(
        "--input",
        default="line automatic.xlsx",
        help="輸入的 Excel 檔案路徑 (預設: line automatic.xlsx)",
    )
    parser.add_argument(
        "--sheet",
        default="maintable",
        help="工作表名稱 (預設: maintable)",
    )
    parser.add_argument(
        "--output",
        default="index.html",
        help="輸出的 HTML 檔案路徑 (預設: index.html)",
    )
    args = parser.parse_args()

    xlsx_path = Path(args.input)
    output_path = Path(args.output)

    data = extract_market_data(xlsx_path, sheet_name=args.sheet)
    if data["totalItems"] == 0:
        print("錯誤：在工作表中找不到任何品項資料。", file=sys.stderr)
        return 1

    html_content = render_html(data)
    output_path.write_text(html_content, encoding="utf-8")

    print(f"已成功產生 {output_path}")
    print(f"行情日期：{data['quoteDate']}")
    print(
        f"群組數量：{len(data['groups'])} ｜ 品項總數：{data['totalItems']}"
        f"（美元/噸：{data['usdCount']} 項，人民幣/噸：{data['rmbCount']} 項）"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

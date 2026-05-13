#!/usr/bin/env python3
"""
WC26 Radar Excel Formatter
Converts structured JSON report into a formatted .xlsx with top-10 highlights.
"""

import json
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, Rule
from openpyxl.styles.differential import DifferentialStyle


# ── Colour palette ───────────────────────────────────────────────────────────

DARK_NAVY   = "1F4E79"
ORANGE_TOP  = "FF6B00"   # top-10 row highlight
ORANGE_FONT = "7B3100"
AMBER_LIGHT = "FFF3CD"
GREEN_LIGHT = "E8F5E9"
RED_LIGHT   = "FFEBEE"
BLUE_LIGHT  = "E3F2FD"
GREY_ALT    = "F5F5F5"
WHITE       = "FFFFFF"

RISK_COLOURS = {
    "Clean / low risk":                ("E8F5E9", "1B5E20"),
    "Watchlist":                       ("FFF3CD", "7B3100"),
    "Confirmed visible":               ("FFEBEE", "B71C1C"),
    "Exclude pending legal review":    ("FFEBEE", "B71C1C"),
    "Not visually verified":           ("F5F5F5", "424242"),
    "Safe to monitor":                 ("E8F5E9", "1B5E20"),
    "Safe to approach after visual review": ("E8F5E9", "2E7D32"),
    "Needs compliance review":         ("FFF3CD", "7B3100"),
    "Exclude from paid activity":      ("FFEBEE", "B71C1C"),
    "Not enough evidence":             ("F5F5F5", "424242"),
}

ACTION_COLOURS = {
    "Execute today": ("FFEBEE", "B71C1C"),
    "Monitor 24h":   ("FFF3CD", "7B3100"),
    "Visual-review": ("E3F2FD", "0D47A1"),
    "Watchlist":     ("F5F5F5", "424242"),
}

PRIORITY_COLOURS = {
    "High":   ("FFEBEE", "B71C1C"),
    "Medium": ("FFF3CD", "7B3100"),
    "Low":    ("E8F5E9", "1B5E20"),
}


# ── Style helpers ────────────────────────────────────────────────────────────

def thin():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def header_fill(hex_color=DARK_NAVY):
    return PatternFill("solid", start_color=hex_color)

def solid_fill(hex_color):
    return PatternFill("solid", start_color=hex_color)

def header_font():
    return Font(name="Arial", bold=True, color="FFFFFF", size=10)

def body_font(bold=False, color="000000"):
    return Font(name="Arial", bold=bold, size=9, color=color)

def center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def left():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)

def apply_header(ws, headers, row=1, col_start=1, fill_color=DARK_NAVY):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=col_start + i, value=h)
        c.font = header_font()
        c.fill = header_fill(fill_color)
        c.alignment = center()
        c.border = thin()
    ws.row_dimensions[row].height = 30

def apply_row(ws, row_idx, values, is_top10=False, alt=False, risk_col=None, action_col=None, priority_col=None):
    bg = ORANGE_TOP if is_top10 else (GREY_ALT if alt else WHITE)
    fg = ORANGE_FONT if is_top10 else "000000"
    for col_idx, val in enumerate(values, 1):
        c = ws.cell(row=row_idx, column=col_idx, value=str(val) if val is not None else "")
        c.border = thin()
        c.alignment = left()

        # Risk column colour override
        if risk_col and col_idx == risk_col and val in RISK_COLOURS:
            b, f = RISK_COLOURS[val]
            c.fill = solid_fill(b)
            c.font = body_font(bold=is_top10, color=f)
        elif action_col and col_idx == action_col and val in ACTION_COLOURS:
            b, f = ACTION_COLOURS[val]
            c.fill = solid_fill(b)
            c.font = body_font(bold=is_top10, color=f)
        elif priority_col and col_idx == priority_col and val in PRIORITY_COLOURS:
            b, f = PRIORITY_COLOURS[val]
            c.fill = solid_fill(b)
            c.font = body_font(bold=is_top10, color=f)
        else:
            c.fill = solid_fill(bg)
            c.font = body_font(bold=is_top10, color=fg)

def set_col_widths(ws, widths):
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

def freeze_header(ws):
    ws.freeze_panes = "A2"

def add_auto_filter(ws, last_col, last_row):
    ws.auto_filter.ref = f"A1:{get_column_letter(last_col)}{last_row}"


# ── Sheet builders ───────────────────────────────────────────────────────────

def build_summary_sheet(wb, data, report_date):
    ws = wb.create_sheet("0. Summary")
    ws.sheet_properties.tabColor = DARK_NAVY

    def write_section(title, items, start_row, fill=BLUE_LIGHT):
        c = ws.cell(row=start_row, column=1, value=title)
        c.font = Font(name="Arial", bold=True, size=11, color=DARK_NAVY)
        c.fill = header_fill(DARK_NAVY)
        c.font = header_font()
        ws.merge_cells(f"A{start_row}:B{start_row}")
        ws.row_dimensions[start_row].height = 22
        for i, item in enumerate(items):
            r = start_row + 1 + i
            c = ws.cell(row=r, column=1, value=f"• {item}")
            c.font = body_font()
            c.fill = solid_fill(fill)
            c.alignment = left()
            c.border = thin()
            ws.merge_cells(f"A{r}:B{r}")
            ws.row_dimensions[r].height = 18
        return start_row + 1 + len(items)

    es = data.get("executive_summary", {})
    row = 1

    # Title bar
    c = ws.cell(row=row, column=1, value=f"WC26 Viral Radar — {report_date}")
    c.font = Font(name="Arial", bold=True, size=14, color="FFFFFF")
    c.fill = header_fill(DARK_NAVY)
    c.alignment = center()
    ws.merge_cells(f"A{row}:B{row}")
    ws.row_dimensions[row].height = 36
    row += 2

    row = write_section("🇻🇳 Vietnam — Top 3 Opportunities", es.get("vn_top3", []), row, BLUE_LIGHT)
    row += 1
    row = write_section("🇹🇭 Thailand — Top 3 Opportunities", es.get("th_top3", []), row, GREEN_LIGHT)
    row += 1
    row = write_section("⚠️ Biggest Risk", [es.get("biggest_risk", "")], row, RED_LIGHT)
    row += 1
    row = write_section("🚀 Fastest-Growing Theme", [es.get("fastest_growing_theme", "")], row, AMBER_LIGHT)
    row += 1
    row = write_section("✅ Recommended Action (next 24h)", [es.get("recommended_action_24h", "")], row, GREEN_LIGHT)

    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 30


def build_tiktok_kols_sheet(wb, data, country):
    sheet_name = f"{'1' if country == 'Vietnam' else '2'}. {country[:2]} TikTok KOLs"
    ws = wb.create_sheet(sheet_name)

    headers = ["Handle", "Tier", "Followers (est.)", "Content type", "WC26 relevance",
               "Emerging score", "Gambling / logo status", "Recommended action", "Top 10?"]
    apply_header(ws, headers)

    kols = [k for k in data.get("tiktok_kols", []) if k.get("country") == country]
    # Sort: top10 first, then by emerging score desc
    kols.sort(key=lambda x: (not x.get("is_top10", False), -(x.get("emerging_score") or 0)))

    for i, k in enumerate(kols):
        is_top10 = k.get("is_top10", False)
        alt = i % 2 == 1 and not is_top10
        vals = [
            k.get("handle"),
            k.get("tier"),
            k.get("follower_range"),
            k.get("content_type"),
            k.get("wc26_relevance"),
            k.get("emerging_score"),
            k.get("gambling_status"),
            k.get("recommended_action"),
            "★ TOP 10" if is_top10 else "",
        ]
        apply_row(ws, i + 2, vals, is_top10=is_top10, alt=alt, risk_col=7)
        ws.row_dimensions[i + 2].height = 40

    set_col_widths(ws, [22, 10, 18, 20, 35, 8, 28, 30, 10])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(kols) + 1)


def build_emerging_kols_sheet(wb, data):
    ws = wb.create_sheet("3. Emerging KOLs")

    headers = ["Country", "Handle/Page", "Tier", "Platform", "Why emerging",
               "Best WC26 content angle", "Gambling risk", "Outreach priority"]
    apply_header(ws, headers)

    kols = data.get("emerging_kols", [])
    kols.sort(key=lambda x: {"High": 0, "Medium": 1, "Low": 2}.get(x.get("outreach_priority", "Low"), 3))

    for i, k in enumerate(kols):
        is_top = i < 5
        vals = [
            k.get("country"),
            k.get("handle"),
            k.get("tier"),
            k.get("platform"),
            k.get("why_emerging"),
            k.get("best_content_angle"),
            k.get("gambling_risk"),
            k.get("outreach_priority"),
        ]
        apply_row(ws, i + 2, vals, is_top10=is_top, alt=i % 2 == 1 and not is_top,
                  risk_col=7, priority_col=8)
        ws.row_dimensions[i + 2].height = 40

    set_col_widths(ws, [12, 22, 10, 12, 30, 35, 28, 14])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(kols) + 1)


def build_youtube_sheet(wb, data):
    ws = wb.create_sheet("4. YouTube")

    headers = ["Country", "Channel", "Tier", "Video / topic", "Signal",
               "WC26 angle", "Gambling risk", "Action"]
    apply_header(ws, headers)

    rows = data.get("youtube_radar", [])
    for i, r in enumerate(rows):
        is_top = i < 5
        vals = [r.get("country"), r.get("channel"), r.get("tier"), r.get("video_topic"),
                r.get("signal"), r.get("wc26_angle"), r.get("gambling_risk"), r.get("action")]
        apply_row(ws, i + 2, vals, is_top10=is_top, alt=i % 2 == 1 and not is_top, risk_col=7)
        ws.row_dimensions[i + 2].height = 38

    set_col_widths(ws, [12, 25, 10, 30, 25, 30, 28, 25])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(rows) + 1)


def build_facebook_sheet(wb, data):
    ws = wb.create_sheet("5. Facebook")

    headers = ["Country", "Page / Group", "Type", "Topic / post",
               "Viral signal", "Gambling risk", "Action"]
    apply_header(ws, headers)

    rows = data.get("facebook_radar", [])
    for i, r in enumerate(rows):
        is_top = i < 5
        vals = [r.get("country"), r.get("page_group"), r.get("type"), r.get("topic"),
                r.get("viral_signal"), r.get("gambling_risk"), r.get("action")]
        apply_row(ws, i + 2, vals, is_top10=is_top, alt=i % 2 == 1 and not is_top, risk_col=6)
        ws.row_dimensions[i + 2].height = 38

    set_col_widths(ws, [12, 28, 18, 35, 25, 28, 25])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(rows) + 1)


def build_hashtag_sheet(wb, data):
    ws = wb.create_sheet("6. Hashtags")

    CAT_COLOURS = {
        "Global FIFA":                 ("E3F2FD", DARK_NAVY),
        "Vietnam":                     ("FCE4EC", "880E4F"),
        "Thailand":                    ("E8F5E9", "1B5E20"),
        "Entertainment crossover":     ("FFF3CD", "7B3100"),
        "Gambling risk - monitor only":("FFEBEE", "B71C1C"),
    }

    headers = ["Category", "Hashtag", "Platform", "Use case", "Risk level"]
    apply_header(ws, headers)

    rows = data.get("hashtags", [])
    cat_order = list(CAT_COLOURS.keys())
    rows.sort(key=lambda x: cat_order.index(x.get("category", "")) if x.get("category") in cat_order else 99)

    for i, r in enumerate(rows):
        cat = r.get("category", "")
        bg, fg = CAT_COLOURS.get(cat, (WHITE, "000000"))
        vals = [cat, r.get("hashtag"), r.get("platform"), r.get("use_case"), r.get("risk_level")]
        risk = r.get("risk_level", "Low")
        is_risk = "Gambling" in cat

        for col_idx, val in enumerate(vals, 1):
            c = ws.cell(row=i + 2, column=col_idx, value=str(val) if val else "")
            c.border = thin()
            c.alignment = left()
            if col_idx == 5 and val in ("High", "Medium", "Low"):
                rb, rf = PRIORITY_COLOURS.get(val, (WHITE, "000000"))
                c.fill = solid_fill(rb)
                c.font = body_font(color=rf)
            elif is_risk:
                c.fill = solid_fill("FFEBEE")
                c.font = body_font(bold=True, color="B71C1C")
            else:
                c.fill = solid_fill(bg)
                c.font = body_font(color=fg)
        ws.row_dimensions[i + 2].height = 22

    set_col_widths(ws, [28, 30, 18, 40, 12])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(rows) + 1)


def build_brand_safety_sheet(wb, data):
    ws = wb.create_sheet("7. Brand Safety")

    headers = ["Country", "Account", "Platform", "Risk status",
               "What to check", "Evidence / source", "Recommendation"]
    apply_header(ws, headers, fill_color="B71C1C")

    rows = data.get("brand_safety_audit", [])
    risk_order = ["Exclude from paid activity", "Needs compliance review",
                  "Safe to approach after visual review", "Safe to monitor", "Not enough evidence"]
    rows.sort(key=lambda x: risk_order.index(x.get("risk_status", "")) if x.get("risk_status") in risk_order else 99)

    for i, r in enumerate(rows):
        is_top = r.get("risk_status") in ("Exclude from paid activity", "Needs compliance review")
        vals = [r.get("country"), r.get("account"), r.get("platform"), r.get("risk_status"),
                r.get("what_to_check"), r.get("evidence"), r.get("recommendation")]
        apply_row(ws, i + 2, vals, is_top10=is_top, alt=i % 2 == 1 and not is_top, risk_col=4)
        ws.row_dimensions[i + 2].height = 40

    set_col_widths(ws, [12, 22, 12, 30, 30, 35, 30])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(rows) + 1)


def build_opportunities_sheet(wb, data):
    ws = wb.create_sheet("8. Opportunities")

    headers = ["#", "Country", "Opportunity", "Platform", "Suggested content",
               "KOL / page to approach", "Risk note", "Action"]
    apply_header(ws, headers, fill_color="0F6E56")

    rows = data.get("top_opportunities", [])
    rows.sort(key=lambda x: x.get("priority_rank", 99))

    for r in rows:
        i = r.get("priority_rank", 99) - 1
        is_top = i < 5
        vals = [r.get("priority_rank"), r.get("country"), r.get("opportunity"), r.get("platform"),
                r.get("suggested_content"), r.get("kol_to_approach"), r.get("risk_note"), r.get("action_label")]
        apply_row(ws, i + 2, vals, is_top10=is_top, alt=i % 2 == 1 and not is_top, action_col=8)
        ws.row_dimensions[i + 2].height = 45

    set_col_widths(ws, [4, 10, 35, 12, 35, 28, 25, 16])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(rows) + 1)


def build_top10_actions_sheet(wb, data, report_date):
    """The main daily action sheet — one-page view of everything to execute."""
    ws = wb.create_sheet("9. TOP 10 ACTIONS", 1)  # Insert after Summary
    ws.sheet_properties.tabColor = ORANGE_TOP

    # Title
    c = ws.cell(row=1, column=1, value=f"TOP 10 ACTIONS TO EXECUTE — {report_date}")
    c.font = Font(name="Arial", bold=True, size=13, color="FFFFFF")
    c.fill = solid_fill(ORANGE_TOP)
    c.alignment = center()
    ws.merge_cells(f"A1:H1")
    ws.row_dimensions[1].height = 36

    headers = ["#", "Action label", "Country", "Opportunity", "Platform",
               "Suggested content", "KOL / page", "Risk note"]
    apply_header(ws, headers, row=2, fill_color=DARK_NAVY)

    opps = sorted(data.get("top_opportunities", []), key=lambda x: x.get("priority_rank", 99))[:10]

    action_bg = {
        "Execute today": "B71C1C",
        "Monitor 24h":   "E65100",
        "Visual-review": "1565C0",
        "Watchlist":     "424242",
    }
    action_fg = {
        "Execute today": "FFEBEE",
        "Monitor 24h":   "FFF3CD",
        "Visual-review": "E3F2FD",
        "Watchlist":     "F5F5F5",
    }

    for i, r in enumerate(opps):
        row_idx = i + 3
        label = r.get("action_label", "Monitor 24h")
        bg_h = action_bg.get(label, "424242")
        fg_h = action_fg.get(label, "F5F5F5")

        vals = [r.get("priority_rank"), label, r.get("country"), r.get("opportunity"),
                r.get("platform"), r.get("suggested_content"), r.get("kol_to_approach"), r.get("risk_note")]

        for col_idx, val in enumerate(vals, 1):
            c = ws.cell(row=row_idx, column=col_idx, value=str(val) if val else "")
            c.border = thin()
            c.alignment = left()
            if col_idx == 1:
                c.font = Font(name="Arial", bold=True, size=14, color="FFFFFF")
                c.fill = solid_fill(bg_h)
                c.alignment = center()
            elif col_idx == 2:
                c.font = Font(name="Arial", bold=True, size=10, color=fg_h)
                c.fill = solid_fill(bg_h)
                c.alignment = center()
            else:
                alt_bg = "FFF8F0" if i % 2 == 0 else WHITE
                c.fill = solid_fill(alt_bg)
                c.font = body_font(bold=(col_idx == 4))
        ws.row_dimensions[row_idx].height = 55

    set_col_widths(ws, [4, 16, 10, 35, 12, 38, 28, 25])
    ws.freeze_panes = "A3"

    # Legend
    legend_row = len(opps) + 4
    ws.cell(row=legend_row, column=1, value="Legend:").font = body_font(bold=True)
    for col, (label, bg, fg) in enumerate([
        ("Execute today", "B71C1C", "FFEBEE"),
        ("Monitor 24h",   "E65100", "FFF3CD"),
        ("Visual-review", "1565C0", "E3F2FD"),
        ("Watchlist",     "424242", "F5F5F5"),
    ], 2):
        c = ws.cell(row=legend_row, column=col, value=label)
        c.font = Font(name="Arial", bold=True, size=9, color=fg)
        c.fill = solid_fill(bg)
        c.alignment = center()
        c.border = thin()
    ws.row_dimensions[legend_row].height = 18


def build_search_radar_sheet(wb, data):
    ws = wb.create_sheet("10. Search Radar")

    headers = ["Country", "Search topic", "Local-language query",
               "Top source", "Why it matters", "Suggested headline"]
    apply_header(ws, headers)

    rows = data.get("google_search_radar", [])
    for i, r in enumerate(rows):
        is_top = i < 5
        vals = [r.get("country"), r.get("search_topic"), r.get("local_query"),
                r.get("top_source"), r.get("why_it_matters"), r.get("suggested_headline")]
        apply_row(ws, i + 2, vals, is_top10=is_top, alt=i % 2 == 1 and not is_top)
        ws.row_dimensions[i + 2].height = 40

    set_col_widths(ws, [12, 22, 32, 22, 30, 38])
    freeze_header(ws)
    add_auto_filter(ws, len(headers), len(rows) + 1)


def build_shortlist_sheet(wb, data):
    ws = wb.create_sheet("11. Shortlist")

    sl = data.get("final_shortlist", {})
    sections = [
        ("🇻🇳 Vietnam — Top 10 to monitor", sl.get("vn_top10_monitor", []), BLUE_LIGHT),
        ("🇹🇭 Thailand — Top 10 to monitor", sl.get("th_top10_monitor", []), GREEN_LIGHT),
        ("🇻🇳 Vietnam — Top 5 emerging", sl.get("vn_top5_emerging", []), AMBER_LIGHT),
        ("🇹🇭 Thailand — Top 5 emerging", sl.get("th_top5_emerging", []), AMBER_LIGHT),
        ("⚠️ Gambling review — Top 5", sl.get("top5_gambling_review", []), RED_LIGHT),
        ("✅ Top 10 hashtags to use today", sl.get("top10_hashtags_use", []), BLUE_LIGHT),
        ("👁️ Top 10 hashtags to monitor only", sl.get("top10_hashtags_monitor", []), GREY_ALT),
    ]

    row = 1
    for title, items, bg in sections:
        c = ws.cell(row=row, column=1, value=title)
        c.font = header_font()
        c.fill = header_fill(DARK_NAVY)
        c.alignment = left()
        ws.merge_cells(f"A{row}:C{row}")
        ws.row_dimensions[row].height = 24
        row += 1
        for j, item in enumerate(items):
            rank_c = ws.cell(row=row, column=1, value=j + 1)
            rank_c.font = body_font(bold=True)
            rank_c.fill = solid_fill(bg)
            rank_c.alignment = center()
            rank_c.border = thin()

            item_c = ws.cell(row=row, column=2, value=item)
            item_c.font = body_font()
            item_c.fill = solid_fill(bg)
            item_c.alignment = left()
            item_c.border = thin()
            ws.merge_cells(f"B{row}:C{row}")
            ws.row_dimensions[row].height = 18
            row += 1
        row += 1

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 20


# ── Main builder ─────────────────────────────────────────────────────────────

def build_excel(data: dict, report_date: str, output_dir: Path) -> Path:
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet

    build_summary_sheet(wb, data, report_date)
    build_top10_actions_sheet(wb, data, report_date)
    build_tiktok_kols_sheet(wb, data, "Vietnam")
    build_tiktok_kols_sheet(wb, data, "Thailand")
    build_emerging_kols_sheet(wb, data)
    build_youtube_sheet(wb, data)
    build_facebook_sheet(wb, data)
    build_hashtag_sheet(wb, data)
    build_brand_safety_sheet(wb, data)
    build_opportunities_sheet(wb, data)
    build_search_radar_sheet(wb, data)
    build_shortlist_sheet(wb, data)

    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / f"WC26_Radar_{report_date}.xlsx"
    wb.save(out_path)
    return out_path


# ── Standalone: rebuild Excel from saved JSON ────────────────────────────────

if __name__ == "__main__":
    import argparse, sys
    parser = argparse.ArgumentParser(description="Build Excel from saved JSON")
    parser.add_argument("json_file", help="Path to raw JSON file")
    parser.add_argument("--output", default="reports")
    args = parser.parse_args()

    with open(args.json_file, encoding="utf-8") as f:
        data = json.load(f)

    date_str = data.get("report_date", "unknown")
    out = build_excel(data, date_str, Path(args.output))
    print(f"✅ Excel saved → {out}")

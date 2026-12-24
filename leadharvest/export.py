"""Exporters: CSV, formatted multi-sheet Excel workbook, and interactive HTML dashboard."""

from __future__ import annotations

import csv
import json
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from leadharvest.config import DATA_DIR, DOCS_DIR, FINAL_COLUMNS, LOGS_DIR, SCORING_RULES
from leadharvest.verify import VERIFICATION_COLUMNS


def export_csv(leads: list[dict[str, Any]], path: Path = DATA_DIR / "leads.csv") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=FINAL_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(leads)
    print(f"[export] Wrote {len(leads)} leads to {path}")


def _style_header(ws, row_idx: int, col_count: int, fill_hex: str = "1E3A5F") -> None:
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row_idx].height = 24


def _autofit_columns(ws, max_width: int = 44) -> None:
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, min(len(val), max_width))
        ws.column_dimensions[col_letter].width = max(12, min(max_len + 3, max_width))


def export_excel(
    leads: list[dict[str, Any]],
    verification_rows: list[dict[str, str]],
    city: str,
    duplicates_removed: int,
    path: Path = DATA_DIR / "leads.xlsx",
) -> None:
    wb = Workbook()

    # Sheet 1: Executive Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum["A1"] = f"LeadHarvest — Scenario B: Vending Machine Sales Leads ({city})"
    ws_sum["A1"].font = Font(name="Calibri", size=15, bold=True, color="1E3A5F")
    ws_sum["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M IST')} | Public Data Only | robots.txt Respected"
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="4B5563")

    seg_counts = Counter(r["Segment"] for r in leads)
    pri_counts = Counter(r["Priority"] for r in leads)
    with_phone = sum(1 for r in leads if r["Phone"] != "Not available")
    with_email = sum(1 for r in leads if r["Official Email"] != "Not available")
    mx_verified = sum(1 for r in leads if "MX Verified" in r.get("Email Validation", ""))
    avg_comp = round(sum(r["Completeness (%)"] for r in leads) / max(len(leads), 1), 1)

    metrics = [
        ("Total Unique Leads", len(leads)),
        ("Duplicates Removed", duplicates_removed),
        ("Segments Covered", len(seg_counts)),
        ("High Priority Leads", pri_counts.get("High", 0)),
        ("Medium Priority Leads", pri_counts.get("Medium", 0)),
        ("Low Priority Leads", pri_counts.get("Low", 0)),
        ("Leads with +91 Phone", with_phone),
        ("Leads with Official Email", with_email),
        ("MX-Verified Emails (Bonus)", mx_verified),
        ("Average Completeness (%)", f"{avg_comp}%"),
        ("Cross-Source Checks Logged", len(verification_rows)),
    ]

    ws_sum.append([])
    ws_sum.append(["Metric", "Value"])
    _style_header(ws_sum, 4, 2)
    for label, val in metrics:
        ws_sum.append([label, val])

    ws_sum.append([])
    start_seg = ws_sum.max_row + 1
    ws_sum.append(["Segment Breakdown", "Count"])
    _style_header(ws_sum, start_seg, 2, "0F766E")
    for seg, cnt in seg_counts.most_common():
        ws_sum.append([seg, cnt])
    _autofit_columns(ws_sum, max_width=52)

    # Sheet 2: Leads
    ws_leads = wb.create_sheet("Leads")
    ws_leads.append(FINAL_COLUMNS)
    _style_header(ws_leads, 1, len(FINAL_COLUMNS))
    priority_fills = {
        "High": PatternFill("solid", fgColor="DCFCE7"),
        "Medium": PatternFill("solid", fgColor="FEF9C3"),
        "Low": PatternFill("solid", fgColor="F3F4F6"),
    }
    pri_col_idx = FINAL_COLUMNS.index("Priority") + 1
    url_cols = {
        FINAL_COLUMNS.index("Website") + 1,
        FINAL_COLUMNS.index("Source URL") + 1,
        FINAL_COLUMNS.index("Secondary Source URL") + 1,
    }

    for r_idx, lead in enumerate(leads, start=2):
        ws_leads.append([lead.get(col, "") for col in FINAL_COLUMNS])
        pri_cell = ws_leads.cell(row=r_idx, column=pri_col_idx)
        pri_cell.fill = priority_fills.get(lead["Priority"], priority_fills["Low"])
        pri_cell.font = Font(bold=True)
        for c_idx in url_cols:
            cell = ws_leads.cell(row=r_idx, column=c_idx)
            if isinstance(cell.value, str) and cell.value.startswith(("http://", "https://")):
                cell.hyperlink = cell.value
                cell.font = Font(color="2563EB", underline="single")

    ws_leads.freeze_panes = "B2"
    ws_leads.auto_filter.ref = f"A1:{get_column_letter(len(FINAL_COLUMNS))}{max(len(leads) + 1, 2)}"
    _autofit_columns(ws_leads, max_width=40)

    # Sheet 3: Verification Log
    ws_ver = wb.create_sheet("Verification Log")
    ws_ver.append(VERIFICATION_COLUMNS)
    _style_header(ws_ver, 1, len(VERIFICATION_COLUMNS), "334155")
    for row in verification_rows:
        ws_ver.append([row.get(c, "") for c in VERIFICATION_COLUMNS])
    ws_ver.freeze_panes = "A2"
    ws_ver.auto_filter.ref = f"A1:{get_column_letter(len(VERIFICATION_COLUMNS))}{max(len(verification_rows) + 1, 2)}"
    _autofit_columns(ws_ver, max_width=44)

    # Sheet 4: Priority Rules
    ws_rules = wb.create_sheet("Priority Rules")
    ws_rules.append(["Factor", "Max Points", "Rule Description"])
    _style_header(ws_rules, 1, 3, "4338CA")
    rule_rows = [
        ("Segment Footfall Baseline", 25, "Hospital=25, College/University=23, Corporate/IT Park=22, Hostel/Coaching=18"),
        ("Institution Size", 25, "Only explicitly stated counts (beds/students/staff/rooms); unknown gets neutral baseline 8 (never guessed)"),
        ("Operating Hours / 24x7", 20, "24x7 cues=20, Emergency=18, Hostel/after-hours=15, Corporate shift=12, Standard=8"),
        ("Campus / Canteen Context", 15, "Canteen (+7), Hostel (+5), Campus/OPD (+5), capped at 15; general site=4"),
        ("Contactability", 15, "MX-verified email (+8) or syntax email (+6), valid +91 phone (+5), published role (+2)"),
        ("Priority Threshold: High", "-", f"Total Score >= {SCORING_RULES.high_threshold}"),
        ("Priority Threshold: Medium", "-", f"{SCORING_RULES.medium_threshold} <= Total Score < {SCORING_RULES.high_threshold}"),
        ("Priority Threshold: Low", "-", f"Total Score < {SCORING_RULES.medium_threshold}"),
    ]
    for row in rule_rows:
        ws_rules.append(list(row))
    _autofit_columns(ws_rules, max_width=70)

    # Sheet 5: Robots Audit (first 500 entries)
    audit_path = LOGS_DIR / "robots_audit.csv"
    ws_rob = wb.create_sheet("Robots Audit")
    if audit_path.exists():
        with audit_path.open("r", encoding="utf-8") as fh:
            for idx, r in enumerate(csv.reader(fh), start=1):
                if idx > 501:
                    break
                ws_rob.append(r)
        if ws_rob.max_row >= 1:
            _style_header(ws_rob, 1, ws_rob.max_column, "0F766E")
        ws_rob.freeze_panes = "A2"
    else:
        ws_rob.append(["No robots audit log generated yet."])
    _autofit_columns(ws_rob, max_width=52)

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    print(f"[export] Wrote formatted Excel workbook to {path}")


def export_dashboard_html(
    leads: list[dict[str, Any]],
    verification_rows: list[dict[str, str]],
    city: str,
    duplicates_removed: int,
    output_path: Path = DOCS_DIR / "index.html",
) -> None:
    """Generate a self-contained, offline-ready, GitHub-Pages-ready interactive HTML dashboard."""
    clean_leads = [{k: v for k, v in r.items() if not k.startswith("_")} for r in leads]
    payload = {
        "city": city,
        "generated_at": datetime.now().strftime("%d %b %Y, %H:%M IST"),
        "duplicates_removed": duplicates_removed,
        "high_threshold": SCORING_RULES.high_threshold,
        "medium_threshold": SCORING_RULES.medium_threshold,
        "leads": clean_leads,
        "verification": verification_rows,
    }
    data_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta name="description" content="LeadHarvest — verified institutional vending machine sales prospects for {city}, sourced from public APIs with robots.txt auditing and DNS MX verification." />
  <link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%23102422'/%3E%3Cpath d='M8.5 22.5v-8H12v8zm5.75 0V9.5h3.5v13zm5.75 0v-5.5h3.5v5.5z' fill='%232dd4bf'/%3E%3C/svg%3E" />
  <title>LeadHarvest — {city} Vending Prospects</title>
  <script>
    (function () {{
      try {{
        var saved = localStorage.getItem("lh-theme");
        if (saved === "dark" || saved === "light") {{
          document.documentElement.setAttribute("data-theme", saved);
        }}
      }} catch (e) {{}}
    }})();
  </script>
  <style>
    :root {{
      color-scheme: light;
      /* Calibrated high-survivability light tokens (survive bright/Turbo/vivid displays) */
      --bg: #e9eef3;
      --surface: #ffffff;
      --surface-subtle: #f1f5f9;
      --surface-hover: #f6f9fc;
      --header-bg: #102422;
      --header-border: #1d3b38;
      --header-ink: #f8fafc;
      --header-muted: #b6cbc8;
      --header-btn-bg: rgba(255, 255, 255, 0.08);
      --header-btn-border: rgba(255, 255, 255, 0.22);
      --header-btn-hover: rgba(255, 255, 255, 0.16);
      --border: #c4cdd5;
      --border-strong: #9aa7b4;
      --border-control: #8594a3;
      --ink: #111827;
      --ink-2: #374151;
      --ink-muted: #4b5563;
      --accent: #0f766e;
      --accent-hover: #0d645d;
      --accent-btn: #0f766e;
      --accent-btn-hover: #0d645d;
      --accent-soft: #e6f6f4;
      --accent-border: #7fd4cb;
      --accent-ring: rgba(15, 118, 110, 0.28);
      --high: #16a34a;
      --high-ink: #14532d;
      --high-soft: #e9f9ee;
      --high-border: #a7e3b9;
      --med: #d97706;
      --med-ink: #78350f;
      --med-soft: #fef5e0;
      --med-border: #f5d08a;
      --low: #64748b;
      --low-ink: #334155;
      --low-soft: #eef2f6;
      --low-border: #cbd5e1;
      --danger: #dc2626;
      --danger-ink: #7f1d1d;
      --danger-soft: #fdecec;
      --danger-border: #f4b4b4;
      --seg-1: #0f766e;
      --seg-2: #334155;
      --seg-3: #0369a1;
      --seg-4: #a16207;
      --selected-row: #e6f6f4;
      --selected-row-hover: #d8f0ec;
      --shadow-card: 0 1px 2px rgba(15, 23, 42, 0.06), 0 0 0 1px rgba(15, 23, 42, 0.02);
      --shadow-drawer: -14px 0 38px rgba(15, 23, 42, 0.14), -1px 0 0 rgba(15, 23, 42, 0.08);
      --ease-out: cubic-bezier(0.23, 1, 0.32, 1);
      --font-sans: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
      --font-mono: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
    }}

    [data-theme="dark"] {{
      color-scheme: dark;
      --bg: #0f1316;
      --surface: #171c21;
      --surface-subtle: #1f262d;
      --surface-hover: #1d242b;
      --header-bg: #131a1d;
      --header-border: #2a343b;
      --header-ink: #f1f5f9;
      --header-muted: #9eb0b8;
      --header-btn-bg: rgba(255, 255, 255, 0.06);
      --header-btn-border: #3a4650;
      --header-btn-hover: rgba(255, 255, 255, 0.12);
      --border: #2f3841;
      --border-strong: #46525e;
      --border-control: #52606e;
      --ink: #f0f4f8;
      --ink-2: #cbd5e1;
      --ink-muted: #94a3b8;
      --accent: #2dd4bf;
      --accent-hover: #5eead4;
      --accent-btn: #0f766e;
      --accent-btn-hover: #115e59;
      --accent-soft: rgba(45, 212, 191, 0.12);
      --accent-border: rgba(45, 212, 191, 0.45);
      --accent-ring: rgba(45, 212, 191, 0.32);
      --high: #4ade80;
      --high-ink: #86efac;
      --high-soft: rgba(34, 197, 94, 0.14);
      --high-border: rgba(74, 222, 128, 0.32);
      --med: #fbbf24;
      --med-ink: #fcd34d;
      --med-soft: rgba(245, 158, 11, 0.14);
      --med-border: rgba(251, 191, 36, 0.32);
      --low: #94a3b8;
      --low-ink: #cbd5e1;
      --low-soft: rgba(148, 163, 184, 0.14);
      --low-border: rgba(148, 163, 184, 0.28);
      --danger: #f87171;
      --danger-ink: #fca5a5;
      --danger-soft: rgba(239, 68, 68, 0.15);
      --danger-border: rgba(248, 113, 113, 0.34);
      --seg-1: #2dd4bf;
      --seg-2: #94a3b8;
      --seg-3: #38bdf8;
      --seg-4: #eab308;
      --selected-row: rgba(45, 212, 191, 0.11);
      --selected-row-hover: rgba(45, 212, 191, 0.16);
      --shadow-card: 0 1px 2px rgba(0, 0, 0, 0.35);
      --shadow-drawer: -14px 0 38px rgba(0, 0, 0, 0.52), -1px 0 0 #2f3841;
    }}

    *, *::before, *::after {{ box-sizing: border-box; }}
    ::selection {{ background: #ccfbf1; color: #134e4a; }}

    html {{
      background: var(--bg);
      color: var(--ink);
      font-family: var(--font-sans);
      -webkit-font-smoothing: antialiased;
      text-rendering: optimizeLegibility;
    }}

    body {{
      margin: 0;
      min-height: 100vh;
      line-height: 1.45;
      background: var(--bg);
      color: var(--ink);
      transition: background-color 160ms var(--ease-out), color 160ms var(--ease-out);
    }}

    a {{
      color: var(--accent);
      text-decoration: underline;
      text-decoration-color: rgba(15, 118, 110, 0.35);
      text-underline-offset: 2px;
      transition: color 140ms var(--ease-out), text-decoration-color 140ms var(--ease-out);
    }}
    @media (hover: hover) and (pointer: fine) {{
      a:hover {{ color: var(--accent-hover); text-decoration-color: var(--accent-hover); }}
    }}

    :focus-visible {{
      outline: 2px solid var(--accent);
      outline-offset: 2px;
    }}

    .sr-only {{
      position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px;
      overflow: hidden; clip: rect(0, 0, 0, 0); white-space: nowrap; border: 0;
    }}

    .mono {{ font-family: var(--font-mono); font-size: 0.92em; }}
    .num {{ font-variant-numeric: tabular-nums; }}
    .muted {{ color: var(--ink-muted); }}
    .na {{ color: var(--ink-muted); font-style: italic; }}

    .icon {{
      width: 14px; height: 14px; flex: 0 0 auto;
      stroke: currentColor; stroke-width: 1.75; fill: none;
      stroke-linecap: round; stroke-linejoin: round;
    }}

    /* Anchored full-width workspace header panel (~80px compact band) */
    .site-header {{
      background: var(--header-bg);
      color: var(--header-ink);
      border-bottom: 1px solid var(--header-border);
      transition: background-color 160ms var(--ease-out), border-color 160ms var(--ease-out);
    }}
    .header-inner {{
      max-width: 1400px;
      margin: 0 auto;
      padding: 16px 20px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px 24px;
    }}
    .brand-lockup {{
      display: flex;
      align-items: center;
      gap: 12px;
      min-width: 0;
    }}
    .brand-mark {{
      width: 36px;
      height: 36px;
      border-radius: 8px;
      background: #173a36;
      border: 1px solid rgba(45, 212, 191, 0.35);
      display: flex;
      align-items: center;
      justify-content: center;
      flex: 0 0 auto;
    }}
    .brand-text {{ min-width: 0; }}
    h1 {{
      margin: 0;
      font-size: 20px;
      font-weight: 700;
      letter-spacing: -0.025em;
      color: var(--header-ink);
      line-height: 1.2;
    }}
    .tagline {{
      font-size: 12.5px;
      color: var(--header-muted);
      margin-top: 2px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 4px 8px;
    }}
    .header-sep {{ opacity: 0.45; }}
    .header-actions {{
      display: flex;
      align-items: center;
      gap: 8px;
      flex: 0 0 auto;
    }}
    .header-theme-btn {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      height: 34px;
      padding: 0 11px;
      border-radius: 6px;
      border: 1px solid var(--header-btn-border);
      background: var(--header-btn-bg);
      color: var(--header-ink);
      font-family: inherit;
      font-size: 12.5px;
      font-weight: 500;
      cursor: pointer;
      transition: background-color 140ms var(--ease-out), border-color 140ms var(--ease-out), transform 120ms var(--ease-out);
    }}
    .header-theme-btn:active {{ transform: scale(0.96); }}
    @media (hover: hover) and (pointer: fine) {{
      .header-theme-btn:hover {{ background: var(--header-btn-hover); }}
    }}
    .header-export-btn {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      height: 34px;
      padding: 0 13px;
      border-radius: 6px;
      border: 1px solid rgba(45, 212, 191, 0.55);
      background: #0f766e;
      color: #ffffff;
      font-family: inherit;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
      white-space: nowrap;
      transition: background-color 140ms var(--ease-out), border-color 140ms var(--ease-out), transform 120ms var(--ease-out);
    }}
    .header-export-btn:active {{ transform: scale(0.96); }}
    @media (hover: hover) and (pointer: fine) {{
      .header-export-btn:hover {{ background: #149186; border-color: #5eead4; }}
    }}
    .header-theme-btn:focus-visible,
    .header-export-btn:focus-visible {{
      outline: 2px solid #5eead4;
      outline-offset: 2px;
    }}

    /* Layout shell */
    .shell {{
      max-width: 1400px;
      margin: 0 auto;
      padding: 16px 20px 48px;
    }}

    /* Flat inline summary strip — elevated cleanly off cool neutral canvas */
    .summary-bar {{
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 8px;
      box-shadow: var(--shadow-card);
      overflow: hidden;
      transition: background-color 160ms var(--ease-out), border-color 160ms var(--ease-out);
    }}
    .stat {{
      padding: 12px 14px;
      border-right: 1px solid var(--border);
      min-width: 0;
    }}
    .stat:last-child {{ border-right: 0; }}
    .stat-label {{
      font-size: 11px;
      font-weight: 600;
      color: var(--ink-muted);
      letter-spacing: 0.02em;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }}
    .stat-row {{
      display: flex;
      align-items: baseline;
      gap: 6px;
      margin-top: 3px;
    }}
    .stat-val {{
      font-size: 20px;
      font-weight: 700;
      letter-spacing: -0.02em;
      color: var(--ink);
    }}
    .stat-note {{
      font-size: 11px;
      color: var(--ink-muted);
      white-space: nowrap;
    }}

    /* Slim dual distribution strip — zero redundant chart boxes */
    .dist-strip {{
      display: grid;
      grid-template-columns: 1.25fr 1fr;
      gap: 20px;
      margin-top: 12px;
      padding: 11px 14px;
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 8px;
      box-shadow: var(--shadow-card);
      transition: background-color 160ms var(--ease-out), border-color 160ms var(--ease-out);
    }}
    .dist-head {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 11px;
      font-weight: 600;
      color: var(--ink-muted);
      margin-bottom: 6px;
    }}
    .stacked-track {{
      display: flex;
      height: 6px;
      width: 100%;
      background: var(--surface-subtle);
      border-radius: 999px;
      overflow: hidden;
      gap: 2px;
    }}
    .stacked-seg {{
      height: 100%;
      transform-origin: left center;
      transform: scaleX(0);
      transition: transform 280ms var(--ease-out);
      border-radius: 1px;
    }}
    .stacked-seg.ready {{ transform: scaleX(1); }}
    .legend {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px 14px;
      margin-top: 7px;
      font-size: 11.5px;
      color: var(--ink-2);
    }}
    .legend-item {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      white-space: nowrap;
    }}
    .swatch {{
      width: 7px; height: 7px; border-radius: 50%; flex: 0 0 auto;
    }}

    /* Tabs — clean underline style like Linear / GitHub */
    .nav-row {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-top: 22px;
      border-bottom: 1px solid var(--border);
    }}
    .tabs {{
      display: flex;
      gap: 4px;
    }}
    .tab-btn {{
      position: relative;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: transparent;
      border: 0;
      padding: 9px 12px 11px;
      font-size: 13px;
      font-weight: 500;
      color: var(--ink-muted);
      cursor: pointer;
      border-radius: 6px 6px 0 0;
      transition: color 140ms var(--ease-out), background-color 140ms var(--ease-out), transform 120ms var(--ease-out);
    }}
    .tab-btn::after {{
      content: "";
      position: absolute;
      left: 8px; right: 8px; bottom: -1px;
      height: 2px;
      background: var(--accent);
      transform: scaleX(0);
      transition: transform 180ms var(--ease-out);
    }}
    .tab-btn.active {{
      color: var(--ink);
      font-weight: 600;
    }}
    .tab-btn.active::after {{ transform: scaleX(1); }}
    .tab-count {{
      font-size: 11px;
      font-weight: 600;
      color: var(--ink-muted);
      background: var(--surface-subtle);
      padding: 1px 6px;
      border-radius: 999px;
    }}
    .tab-btn.active .tab-count {{
      background: var(--accent-soft);
      color: var(--accent);
    }}
    @media (hover: hover) and (pointer: fine) {{
      .tab-btn:hover {{ color: var(--ink); background: var(--surface-subtle); }}
    }}
    .tab-btn:active {{ transform: scale(0.98); }}
    .tab-btn:focus-visible {{
      outline: 2px solid var(--accent);
      outline-offset: -3px;
      border-radius: 6px;
    }}

    .nav-actions {{
      display: flex;
      align-items: center;
      gap: 10px;
      padding-bottom: 6px;
    }}

    /* Controls & buttons */
    .toolbar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
      padding: 12px 0;
    }}
    .search-box {{
      position: relative;
      flex: 1 1 250px;
      max-width: 380px;
    }}
    .search-box .icon {{
      position: absolute;
      left: 10px;
      top: 50%;
      transform: translateY(-50%);
      color: var(--ink-muted);
      pointer-events: none;
    }}
    input, select, .btn {{
      font-family: inherit;
      font-size: 13px;
      color: var(--ink);
      background: var(--surface);
      border: 1px solid var(--border-control);
      border-radius: 6px;
      height: 34px;
      line-height: 32px;
      padding: 0 10px;
      caret-color: var(--accent);
      transition: border-color 140ms var(--ease-out), background-color 140ms var(--ease-out), color 140ms var(--ease-out), box-shadow 140ms var(--ease-out), transform 120ms var(--ease-out);
    }}
    select {{
      padding: 0 10px;
      cursor: pointer;
    }}
    .search-box input {{
      width: 100%;
      padding-left: 32px;
      padding-right: 30px;
    }}
    .search-kbd {{
      position: absolute;
      right: 9px;
      top: 50%;
      transform: translateY(-50%);
      pointer-events: none;
      opacity: 0.78;
    }}
    .search-box input:focus ~ .search-kbd,
    .search-box.has-value .search-kbd {{
      display: none;
    }}
    input::placeholder {{ color: var(--ink-muted); opacity: 0.85; }}
    input:focus, select:focus {{
      outline: none;
      border-color: var(--accent);
      box-shadow: 0 0 0 3px var(--accent-ring);
    }}
    .btn {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      font-weight: 500;
      cursor: pointer;
      white-space: nowrap;
      padding: 0 12px;
    }}
    .btn:active, .chip:active, .copy-btn:active {{ transform: scale(0.97); }}
    .btn-primary {{
      background: var(--accent);
      border-color: var(--accent);
      color: #ffffff;
      font-weight: 600;
    }}
    .btn-ghost {{
      border-color: var(--border);
      background: var(--surface);
      color: var(--ink-2);
    }}
    .btn:disabled {{
      opacity: 0.45;
      cursor: not-allowed;
      transform: none;
    }}
    @media (hover: hover) and (pointer: fine) {{
      .btn-primary:hover:not(:disabled) {{ background: var(--accent-hover); border-color: var(--accent-hover); }}
      .btn-ghost:hover:not(:disabled) {{ background: var(--surface-subtle); border-color: var(--border-strong); color: var(--ink); }}
    }}

    /* Quick filter chips */
    .chips {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
    }}
    .chip {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      height: 30px;
      padding: 0 10px;
      font-family: inherit;
      font-size: 12px;
      font-weight: 500;
      color: var(--ink-2);
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 999px;
      cursor: pointer;
      transition: background-color 140ms var(--ease-out), border-color 140ms var(--ease-out), color 140ms var(--ease-out), transform 120ms var(--ease-out);
    }}
    .chip[aria-pressed="true"] {{
      background: var(--accent-soft);
      border-color: var(--accent);
      color: var(--accent);
      font-weight: 600;
    }}
    @media (hover: hover) and (pointer: fine) {{
      .chip:hover {{ border-color: var(--border-strong); color: var(--ink); }}
      .chip[aria-pressed="true"]:hover {{ border-color: var(--accent-hover); }}
    }}
    .row-count {{
      margin-left: auto;
      font-size: 12px;
      color: var(--ink-muted);
      white-space: nowrap;
    }}

    /* Active removable filter pills row (Attio / Apollo pattern) */
    .active-filters {{
      display: none;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
      padding: 0 0 10px;
    }}
    .active-filters.visible {{ display: flex; }}
    .active-pill {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      height: 24px;
      padding: 0 4px 0 9px;
      border-radius: 999px;
      background: var(--accent-soft);
      border: 1px solid var(--accent-border);
      color: var(--accent);
      font-size: 11.5px;
      font-weight: 600;
    }}
    .active-pill button {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 17px;
      height: 17px;
      padding: 0;
      border: 0;
      border-radius: 50%;
      background: transparent;
      color: inherit;
      cursor: pointer;
      transition: background-color 120ms var(--ease-out), transform 100ms var(--ease-out);
    }}
    .active-pill button:active {{ transform: scale(0.92); }}
    @media (hover: hover) and (pointer: fine) {{
      .active-pill button:hover {{ background: rgba(15, 118, 110, 0.16); }}
    }}
    .clear-all-link {{
      background: transparent;
      border: 0;
      padding: 2px 6px;
      color: var(--ink-muted);
      font-family: inherit;
      font-size: 11.5px;
      font-weight: 600;
      cursor: pointer;
      text-decoration: underline;
      text-underline-offset: 2px;
    }}
    @media (hover: hover) and (pointer: fine) {{
      .clear-all-link:hover {{ color: var(--ink); }}
    }}

    /* Flat crisp data table — full-page scroll, sticky header */
    .table-hint {{
      display: none;
      font-size: 12px;
      color: var(--ink-muted);
      margin: 0 0 6px;
    }}
    .table-wrap {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 8px;
      box-shadow: var(--shadow-card);
      overflow-x: auto;
      transition: background-color 160ms var(--ease-out), border-color 160ms var(--ease-out);
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 12.5px;
      min-width: 920px;
    }}
    table.ver-table {{
      min-width: 780px;
    }}
    table.ver-table th.col-inst,
    table.ver-table td.col-inst {{
      min-width: 180px;
      max-width: 240px;
    }}
    .ver-val {{
      max-width: 185px;
      overflow-wrap: anywhere;
    }}
    .ver-src {{
      font-size: 11px;
      margin-top: 2px;
      max-width: 185px;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }}
    .size-col {{ min-width: 116px; max-width: 145px; }}
    .size-source {{
      display: block;
      font-size: 11px;
      color: var(--ink-muted);
      margin-top: 1px;
    }}
    .loc-col {{ min-width: 145px; max-width: 185px; }}
    thead th {{
      position: sticky;
      top: 0;
      z-index: 2;
      background: var(--surface-subtle);
      color: var(--ink-muted);
      font-size: 11px;
      font-weight: 600;
      letter-spacing: 0.03em;
      text-transform: uppercase;
      text-align: left;
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
      white-space: nowrap;
      user-select: none;
    }}
    .sort-btn {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      background: transparent;
      border: 0;
      padding: 0;
      color: inherit;
      font: inherit;
      text-transform: inherit;
      letter-spacing: inherit;
      cursor: pointer;
    }}
    @media (hover: hover) and (pointer: fine) {{
      .sort-btn:hover {{ color: var(--ink); }}
    }}
    th[aria-sort="ascending"] .sort-btn,
    th[aria-sort="descending"] .sort-btn {{
      color: var(--ink);
    }}
    .sort-ind {{
      display: inline-flex;
      opacity: 0.45;
      transition: transform 160ms var(--ease-out), opacity 140ms var(--ease-out);
    }}
    th[aria-sort="ascending"] .sort-ind,
    th[aria-sort="descending"] .sort-ind {{
      opacity: 1;
      color: var(--accent);
    }}
    th[aria-sort="ascending"] .sort-ind {{ transform: rotate(180deg); }}

    tbody td {{
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
      vertical-align: top;
      color: var(--ink-2);
    }}
    tbody tr:last-child td {{ border-bottom: 0; }}
    tbody tr {{
      transition: background-color 120ms var(--ease-out);
    }}
    tbody tr.selected {{
      background: var(--selected-row);
    }}
    @media (hover: hover) and (pointer: fine) {{
      tbody tr.lead-row:hover {{ background: var(--surface-hover); cursor: pointer; }}
      tbody tr.lead-row.selected:hover {{ background: var(--selected-row-hover); }}
    }}

    /* Quiet inline copy button inside Phone & Email table cells */
    .copy-inline-wrap {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      max-width: 100%;
    }}
    .copy-inline-btn {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 20px;
      height: 20px;
      padding: 0;
      border: 1px solid transparent;
      border-radius: 4px;
      background: transparent;
      color: var(--ink-muted);
      cursor: pointer;
      opacity: 0;
      flex: 0 0 auto;
      transition: opacity 120ms var(--ease-out), background-color 120ms var(--ease-out), color 120ms var(--ease-out), transform 100ms var(--ease-out);
    }}
    .copy-inline-btn:focus-visible,
    .copy-inline-btn.copied {{
      opacity: 1;
    }}
    .copy-inline-btn.copied {{
      color: var(--accent);
      background: var(--accent-soft);
      border-color: var(--accent-border);
    }}
    .copy-inline-btn:active {{ transform: scale(0.92); }}
    @media (hover: hover) and (pointer: fine) {{
      tbody tr.lead-row:hover .copy-inline-btn {{ opacity: 0.72; }}
      .copy-inline-btn:hover {{ opacity: 1 !important; background: var(--surface-subtle); border-color: var(--border); color: var(--ink); }}
    }}

    .inst-btn {{
      background: transparent;
      border: 0;
      padding: 0;
      font-family: inherit;
      font-size: 13px;
      font-weight: 600;
      color: var(--ink);
      text-align: left;
      cursor: pointer;
      line-height: 1.3;
    }}
    @media (hover: hover) and (pointer: fine) {{
      .inst-btn:hover {{ color: var(--accent); }}
    }}
    .addr-line {{
      font-size: 11.5px;
      color: var(--ink-muted);
      margin-top: 2px;
      max-width: 205px;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }}

    /* Quiet status indicators — dot + crisp text instead of glowing pills */
    .status {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 12px;
      font-weight: 600;
      white-space: nowrap;
      padding: 2px 7px;
      border-radius: 5px;
      line-height: 1.4;
    }}
    .status-dot {{
      width: 6px; height: 6px; border-radius: 50%; flex: 0 0 auto;
    }}
    .s-high {{ color: var(--high-ink); background: var(--high-soft); border: 1px solid var(--high-border); }}
    .s-high .status-dot {{ background: var(--high); }}
    .s-med {{ color: var(--med-ink); background: var(--med-soft); border: 1px solid var(--med-border); }}
    .s-med .status-dot {{ background: var(--med); }}
    .s-low {{ color: var(--low-ink); background: var(--low-soft); border: 1px solid var(--low-border); }}
    .s-low .status-dot {{ background: var(--low); }}
    .s-danger {{ color: var(--danger-ink); background: var(--danger-soft); border: 1px solid var(--danger-border); }}
    .s-danger .status-dot {{ background: var(--danger); }}

    .email-cell {{
      display: flex;
      flex-direction: column;
      gap: 2px;
      min-width: 220px;
      max-width: 252px;
      overflow-wrap: break-word;
    }}
    .email-meta {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      font-size: 11px;
      font-weight: 600;
    }}
    .em-mx {{ color: var(--accent); }}
    .em-warn {{ color: var(--med-ink); }}
    .em-bad {{ color: var(--danger-ink); }}

    .comp-cell {{
      display: flex;
      align-items: center;
      gap: 7px;
      white-space: nowrap;
    }}
    .mini-track {{
      width: 28px;
      height: 4px;
      background: var(--surface-subtle);
      border-radius: 999px;
      overflow: hidden;
    }}
    .mini-fill {{
      height: 100%;
      background: var(--accent);
      transform-origin: left center;
    }}

    .empty-state {{
      text-align: center;
      padding: 40px 16px;
      color: var(--ink-muted);
    }}
    .empty-state .btn {{ margin-top: 12px; }}

    /* Right-hand slide-over inspector drawer (keeps table visible!) */
    .drawer-backdrop {{
      position: fixed;
      inset: 0;
      z-index: 40;
      background: rgba(24, 24, 27, 0.28);
      opacity: 0;
      pointer-events: none;
      transition: opacity 160ms var(--ease-out);
    }}
    .drawer-backdrop.open {{
      opacity: 1;
      pointer-events: auto;
    }}
    .drawer {{
      position: fixed;
      top: 0;
      right: 0;
      bottom: 0;
      z-index: 50;
      width: min(460px, 100%);
      background: var(--surface);
      box-shadow: var(--shadow-drawer);
      display: flex;
      flex-direction: column;
      transform: translateX(100%);
      transition: transform 220ms var(--ease-out);
    }}
    .drawer.open {{
      transform: translateX(0);
    }}
    .drawer:not(.open) {{
      transition-duration: 160ms;
      pointer-events: none;
    }}
    .drawer-head {{
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 12px;
      padding: 18px 20px 14px;
      border-bottom: 1px solid var(--border);
    }}
    .drawer-title {{
      margin: 0;
      font-size: 17px;
      font-weight: 700;
      letter-spacing: -0.02em;
      color: var(--ink);
      line-height: 1.3;
    }}
    .drawer-sub {{
      font-size: 12px;
      color: var(--ink-muted);
      margin-top: 3px;
    }}
    .drawer-controls {{
      display: flex;
      align-items: center;
      gap: 4px;
      flex: 0 0 auto;
    }}
    .icon-btn {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 30px;
      height: 30px;
      padding: 0;
      border-radius: 6px;
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--ink-2);
      cursor: pointer;
      transition: background-color 140ms var(--ease-out), border-color 140ms var(--ease-out), color 140ms var(--ease-out), transform 120ms var(--ease-out);
    }}
    .icon-btn:active {{ transform: scale(0.95); }}
    .icon-btn:disabled {{ opacity: 0.35; cursor: not-allowed; }}
    @media (hover: hover) and (pointer: fine) {{
      .icon-btn:hover:not(:disabled) {{ background: var(--surface-subtle); color: var(--ink); border-color: var(--border-strong); }}
    }}

    .drawer-body {{
      flex: 1 1 auto;
      overflow-y: auto;
      padding: 16px 20px 24px;
    }}
    .drawer-score-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 12px 14px;
      background: var(--surface-subtle);
      border-radius: 8px;
      margin-bottom: 16px;
    }}
    .drawer-score-val {{
      font-size: 24px;
      font-weight: 700;
      letter-spacing: -0.02em;
      color: var(--ink);
    }}
    .drawer-section {{
      padding: 12px 0;
      border-top: 1px solid var(--border);
    }}
    .drawer-section:first-of-type {{ border-top: 0; padding-top: 0; }}
    .dl-label {{
      font-size: 11px;
      font-weight: 600;
      text-transform: uppercase;
      letter-spacing: 0.03em;
      color: var(--ink-muted);
      margin-bottom: 3px;
    }}
    .dl-val {{
      font-size: 13px;
      color: var(--ink);
      overflow-wrap: anywhere;
    }}
    .dl-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }}
    .copy-btn {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      height: 26px;
      padding: 0 8px;
      border-radius: 5px;
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--ink-2);
      font-family: inherit;
      font-size: 11px;
      font-weight: 600;
      cursor: pointer;
      flex: 0 0 auto;
      transition: background-color 140ms var(--ease-out), border-color 140ms var(--ease-out), color 140ms var(--ease-out), transform 120ms var(--ease-out);
    }}
    .copy-btn.copied {{
      background: var(--accent-soft);
      border-color: var(--accent);
      color: var(--accent);
    }}
    @media (hover: hover) and (pointer: fine) {{
      .copy-btn:hover {{ background: var(--surface-subtle); color: var(--ink); }}
    }}
    .drawer-grid {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 12px 16px;
    }}
    .links-list {{
      display: flex;
      flex-wrap: wrap;
      gap: 12px 16px;
      margin-top: 4px;
      font-size: 13px;
    }}
    .ext-link {{
      display: inline-flex;
      align-items: center;
      gap: 4px;
      font-weight: 500;
    }}
    .drawer-foot {{
      padding: 10px 20px;
      border-top: 1px solid var(--border);
      font-size: 11.5px;
      color: var(--ink-muted);
      display: flex;
      justify-content: space-between;
      align-items: center;
      background: var(--surface-subtle);
    }}
    kbd {{
      font-family: var(--font-mono);
      font-size: 10.5px;
      background: var(--surface);
      border: 1px solid var(--border-strong);
      border-radius: 4px;
      padding: 1px 5px;
      color: var(--ink-2);
    }}

    /* Footer */
    .footer {{
      margin-top: 24px;
      padding-top: 14px;
      border-top: 1px solid var(--border);
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      gap: 8px 24px;
      font-size: 12px;
      color: var(--ink-muted);
    }}
    .footer p {{ margin: 0; max-width: 78ch; }}
    .footer code {{
      font-family: var(--font-mono);
      font-size: 11.5px;
      color: var(--ink-2);
      background: var(--surface-subtle);
      padding: 1px 4px;
      border-radius: 3px;
    }}

    /* Responsive breakpoints */
    @media (max-width: 1180px) {{
      .table-hint {{ display: block; }}
    }}
    @media (max-width: 1024px) {{
      .summary-bar {{ grid-template-columns: repeat(3, minmax(0, 1fr)); }}
      .stat:nth-child(3) {{ border-right: 0; }}
      .stat:nth-child(-n+3) {{ border-bottom: 1px solid var(--border); }}
    }}
    @media (max-width: 760px) {{
      .shell {{ padding: 16px 14px 40px; }}
      .dist-strip {{ grid-template-columns: 1fr; gap: 14px; }}
      .row-count {{ margin-left: 0; width: 100%; }}
      .search-box {{ max-width: none; }}
    }}
    @media (max-width: 520px) {{
      .summary-bar {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
      .stat:nth-child(3) {{ border-right: 1px solid var(--border); }}
      .stat:nth-child(even) {{ border-right: 0; }}
      .stat:nth-child(-n+4) {{ border-bottom: 1px solid var(--border); }}
      .drawer-grid {{ grid-template-columns: 1fr; }}
    }}
    @media (pointer: coarse) {{
      input, select, .btn, .chip, .icon-btn, .copy-btn {{ min-height: 40px; }}
    }}
    @media (prefers-reduced-motion: reduce) {{
      .stacked-seg, .drawer, .drawer-backdrop, .tab-btn::after, .btn, .chip, .copy-btn, .icon-btn, .sort-ind {{
        transition-duration: 0.01ms !important;
      }}
      .drawer {{ transform: none; opacity: 0; }}
      .drawer.open {{ opacity: 1; }}
    }}
  </style>
</head>
<body>
  <header class="site-header">
    <div class="header-inner">
      <div class="brand-lockup">
        <div class="brand-mark" aria-hidden="true">
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none">
            <rect x="4" y="12" width="4" height="8" rx="1" fill="#2dd4bf"/>
            <rect x="10" y="6" width="4" height="14" rx="1" fill="#ffffff"/>
            <rect x="16" y="10" width="4" height="10" rx="1" fill="#2dd4bf" opacity="0.8"/>
          </svg>
        </div>
        <div class="brand-text">
          <h1>LeadHarvest</h1>
          <div class="tagline">
            <span>Verified institutional vending prospects</span>
            <span class="header-sep" aria-hidden="true">·</span>
            <strong id="city-name" style="color:var(--header-ink);font-weight:600"></strong>
            <span class="header-sep" aria-hidden="true">·</span>
            <span>Updated <span id="gen-at"></span></span>
            <span class="header-sep" aria-hidden="true">·</span>
            <span class="num"><strong id="dups-removed" style="color:var(--header-ink);font-weight:600"></strong> duplicates removed</span>
          </div>
        </div>
      </div>
      <div class="header-actions">
        <button type="button" class="header-theme-btn" id="theme-toggle" aria-label="Switch color theme" onclick="toggleTheme()">
          <span id="theme-icon" style="display:inline-flex" aria-hidden="true"></span>
          <span id="theme-label">Dark</span>
        </button>
        <button type="button" class="header-export-btn" onclick="exportFilteredCsv()">
          <svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v12m0 0-4-4m4 4 4-4M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/></svg>
          Export CSV
        </button>
      </div>
    </div>
  </header>

  <div class="shell">
    <main>
      <section class="summary-bar" id="summary-bar" aria-label="Dataset summary"></section>

      <section class="dist-strip" aria-label="Segment and priority mix">
        <div>
          <div class="dist-head">
            <span>Segment mix</span>
            <span class="num" id="seg-total"></span>
          </div>
          <div class="stacked-track" id="seg-bar"></div>
          <div class="legend" id="seg-legend"></div>
        </div>
        <div>
          <div class="dist-head">
            <span>Priority tiers</span>
            <span class="num" id="pri-thresholds"></span>
          </div>
          <div class="stacked-track" id="pri-bar"></div>
          <div class="legend" id="pri-legend"></div>
        </div>
      </section>

      <div class="nav-row">
        <div class="tabs" role="tablist" aria-label="Dashboard views">
          <button type="button" class="tab-btn active" id="tab-leads" role="tab" aria-selected="true" aria-controls="leads-view" onclick="switchTab('leads')">
            Prospects <span class="tab-count num" id="count-leads">0</span>
          </button>
          <button type="button" class="tab-btn" id="tab-ver" role="tab" aria-selected="false" aria-controls="ver-view" tabindex="-1" onclick="switchTab('ver')">
            Verification Log <span class="tab-count num" id="count-ver">0</span>
          </button>
        </div>
        <div class="nav-actions">
          <span class="muted" style="font-size:12px">Press <kbd>/</kbd> to search · Click any row to inspect</span>
        </div>
      </div>

      <div id="leads-view" role="tabpanel" aria-labelledby="tab-leads">
        <div class="toolbar">
          <div class="search-box" id="search-box">
            <svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
            <label class="sr-only" for="search">Search leads</label>
            <input type="text" id="search" placeholder="Search institution, area, email, phone..." />
            <kbd class="search-kbd" aria-hidden="true">/</kbd>
          </div>
          <label class="sr-only" for="filter-segment">Filter by segment</label>
          <select id="filter-segment"><option value="">All segments</option></select>
          <label class="sr-only" for="filter-priority">Filter by priority</label>
          <select id="filter-priority">
            <option value="">All priorities</option>
            <option value="High">High</option>
            <option value="Medium">Medium</option>
            <option value="Low">Low</option>
          </select>
          <div class="chips" role="group" aria-label="Quick filters">
            <button type="button" class="chip" id="chip-mx" aria-pressed="false" onclick="toggleChip('mx')">MX verified</button>
            <button type="button" class="chip" id="chip-size" aria-pressed="false" onclick="toggleChip('size')">Has size</button>
          </div>
          <span class="row-count num" id="row-count" role="status" aria-live="polite"></span>
        </div>
        <div class="active-filters" id="active-filters" aria-label="Active filters"></div>

        <p class="table-hint">Scroll horizontally to view all columns.</p>
        <div class="table-wrap">
          <table>
            <caption class="sr-only">Institutional vending machine prospect leads</caption>
            <thead>
              <tr>
                <th scope="col" data-sort="Institution Name" aria-sort="none">
                  <button type="button" class="sort-btn" onclick="sortBy('Institution Name')">Institution <span class="sort-ind" aria-hidden="true"><svg class="icon" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg></span></button>
                </th>
                <th scope="col" data-sort="Segment" aria-sort="none">
                  <button type="button" class="sort-btn" onclick="sortBy('Segment')">Segment <span class="sort-ind" aria-hidden="true"><svg class="icon" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg></span></button>
                </th>
                <th scope="col" data-sort="Priority Score" aria-sort="descending">
                  <button type="button" class="sort-btn" onclick="sortBy('Priority Score')">Score <span class="sort-ind" aria-hidden="true"><svg class="icon" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg></span></button>
                </th>
                <th scope="col">Phone (+91)</th>
                <th scope="col">Official Email</th>
                <th scope="col">Approx. Size</th>
                <th scope="col">Suggested Location</th>
                <th scope="col" data-sort="Completeness (%)" aria-sort="none">
                  <button type="button" class="sort-btn" onclick="sortBy('Completeness (%)')">Complete <span class="sort-ind" aria-hidden="true"><svg class="icon" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg></span></button>
                </th>
              </tr>
            </thead>
            <tbody id="leads-body"></tbody>
          </table>
        </div>
      </div>

      <div id="ver-view" role="tabpanel" aria-labelledby="tab-ver" style="display:none">
        <div class="toolbar">
          <span class="muted" style="font-size:12.5px">Independent cross-source checks comparing OpenStreetMap, Wikidata, official websites, and live DNS MX records.</span>
          <span class="row-count num" id="ver-count"></span>
        </div>
        <p class="table-hint">Scroll horizontally to view all columns.</p>
        <div class="table-wrap">
          <table class="ver-table">
            <caption class="sr-only">Cross-source verification log</caption>
            <thead>
              <tr>
                <th scope="col">ID</th>
                <th scope="col" class="col-inst">Institution</th>
                <th scope="col">Segment</th>
                <th scope="col">Field</th>
                <th scope="col">Primary Value</th>
                <th scope="col">Second Source / Value</th>
                <th scope="col">Outcome</th>
              </tr>
            </thead>
            <tbody id="ver-body"></tbody>
          </table>
        </div>
      </div>
    </main>

    <footer class="footer">
      <p><strong>Public sources only:</strong> OpenStreetMap Overpass API, Wikidata SPARQL, and official institution websites permitted by <code>robots.txt</code> (audited in <code>logs/robots_audit.csv</code>). Unknown fields remain <em>"Not available"</em> — never guessed. Click any row to inspect scoring rationale and provenance.</p>
      <span class="num" id="footer-stats"></span>
    </footer>
  </div>

  <div class="drawer-backdrop" id="drawer-backdrop" onclick="closeDrawer()"></div>
  <aside class="drawer" id="drawer" role="dialog" aria-modal="true" aria-labelledby="drawer-title" aria-hidden="true" inert>
    <div id="drawer-inner" style="display:flex;flex-direction:column;height:100%"></div>
  </aside>

  <script id="lead-data" type="application/json">{data_json}</script>
  <script>
    const DATA = JSON.parse(document.getElementById("lead-data").textContent);
    const leads = DATA.leads || [];
    const verifications = DATA.verification || [];

    let sortKey = "Priority Score";
    let sortDesc = true;
    let filteredLeads = [...leads];
    let activeIdx = -1;
    let lastFocused = null;
    const chips = {{ mx: false, size: false }};

    const COPY_ICON = '<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>';
    const COPY_SM_ICON = '<svg class="icon" style="width:12px;height:12px" viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>';
    const CHECK_ICON = '<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12 5 5 9-11"/></svg>';
    const CHECK_SM_ICON = '<svg class="icon" style="width:12px;height:12px" viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12 5 5 9-11"/></svg>';
    const X_SM_ICON = '<svg class="icon" style="width:11px;height:11px" viewBox="0 0 24 24" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';
    const MOON_ICON = '<svg class="icon" viewBox="0 0 24 24"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8Z"/></svg>';
    const SUN_ICON = '<svg class="icon" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2m0 16v2M4.9 4.9l1.4 1.4m11.4 11.4 1.4 1.4M2 12h2m16 0h2M6.3 17.7l-1.4 1.4M19.1 4.9l-1.4 1.4"/></svg>';
    const EXT_ICON = '<svg class="icon" style="width:12px;height:12px" viewBox="0 0 24 24" aria-hidden="true"><path d="M7 17 17 7M8 7h9v9"/></svg>';

    function syncThemeButton() {{
      const isDark = document.documentElement.getAttribute("data-theme") === "dark";
      document.getElementById("theme-icon").innerHTML = isDark ? SUN_ICON : MOON_ICON;
      document.getElementById("theme-label").textContent = isDark ? "Light" : "Dark";
      document.getElementById("theme-toggle").setAttribute("aria-label", isDark ? "Switch to light mode" : "Switch to dark mode");
    }}

    function toggleTheme() {{
      const isDark = document.documentElement.getAttribute("data-theme") === "dark";
      const next = isDark ? "light" : "dark";
      document.documentElement.setAttribute("data-theme", next);
      try {{ localStorage.setItem("lh-theme", next); }} catch (e) {{}}
      syncThemeButton();
    }}

    function renderActiveFilters(q, seg, pri) {{
      const box = document.getElementById("active-filters");
      const pills = [];
      if (q) pills.push(`<span class="active-pill">Search: &ldquo;${{esc(q)}}&rdquo;<button type="button" aria-label="Clear search" onclick="removeFilter('q')">${{X_SM_ICON}}</button></span>`);
      if (seg) pills.push(`<span class="active-pill">${{esc(seg)}}<button type="button" aria-label="Remove segment filter" onclick="removeFilter('seg')">${{X_SM_ICON}}</button></span>`);
      if (pri) pills.push(`<span class="active-pill">${{esc(pri)}} priority<button type="button" aria-label="Remove priority filter" onclick="removeFilter('pri')">${{X_SM_ICON}}</button></span>`);
      if (chips.mx) pills.push(`<span class="active-pill">MX verified<button type="button" aria-label="Remove MX verified filter" onclick="removeFilter('mx')">${{X_SM_ICON}}</button></span>`);
      if (chips.size) pills.push(`<span class="active-pill">Has size<button type="button" aria-label="Remove Has size filter" onclick="removeFilter('size')">${{X_SM_ICON}}</button></span>`);
      if (pills.length) {{
        box.innerHTML = pills.join("") + `<button type="button" class="clear-all-link" onclick="clearFilters()">Clear all</button>`;
        box.classList.add("visible");
      }} else {{
        box.innerHTML = "";
        box.classList.remove("visible");
      }}
    }}

    function removeFilter(kind) {{
      if (kind === "q") document.getElementById("search").value = "";
      else if (kind === "seg") document.getElementById("filter-segment").value = "";
      else if (kind === "pri") document.getElementById("filter-priority").value = "";
      else if (kind === "mx" || kind === "size") {{
        chips[kind] = false;
        document.getElementById(`chip-${{kind}}`).setAttribute("aria-pressed", "false");
      }}
      applyFilters();
    }}

    function inlineCopyBtn(val, label) {{
      if (!isAvailable(val)) return "";
      return `<button type="button" class="copy-inline-btn" aria-label="Copy ${{label}}" title="Copy ${{label}}" data-copy="${{esc(val)}}" onclick="event.stopPropagation();copyInline(this.dataset.copy, this)">${{COPY_SM_ICON}}</button>`;
    }}

    function copyInline(text, btn) {{
      const done = () => {{
        btn.classList.add("copied");
        btn.innerHTML = CHECK_SM_ICON;
        setTimeout(() => {{
          btn.classList.remove("copied");
          btn.innerHTML = COPY_SM_ICON;
        }}, 1300);
      }};
      if (navigator.clipboard && navigator.clipboard.writeText) {{
        navigator.clipboard.writeText(text).then(done).catch(() => fallbackCopy(text, done));
      }} else {{
        fallbackCopy(text, done);
      }}
    }}

    document.getElementById("city-name").textContent = DATA.city;
    document.getElementById("gen-at").textContent = DATA.generated_at;
    document.getElementById("dups-removed").textContent = DATA.duplicates_removed;
    document.getElementById("count-leads").textContent = leads.length;
    document.getElementById("count-ver").textContent = verifications.length;
    document.getElementById("ver-count").textContent = `${{verifications.length}} checks logged`;

    function esc(s) {{
      return String(s ?? "").replace(/[&<>"']/g, c => ({{"&":"&amp;","<":"&lt;",">":"&gt;","\\"":"&quot;","'":"&#39;"}}[c]));
    }}

    function safeUrl(u) {{
      try {{
        const p = new URL(u);
        return p.protocol === "http:" || p.protocol === "https:" ? p.href : "";
      }} catch {{
        return "";
      }}
    }}

    function sourceLabel(url, kind) {{
      if (kind === "primary") {{
        if (url.includes("wikidata.org")) return "Wikidata record";
        if (url.includes("openstreetmap.org")) return "OpenStreetMap record";
        return "Primary source";
      }}
      if (/\\.pdf(\\?|#|$)/i.test(url)) return "Reference PDF";
      if (/contact/i.test(url)) return "Contact page";
      return "Secondary page";
    }}

    function isAvailable(val) {{
      const s = String(val ?? "").trim().toLowerCase();
      return s !== "" && s !== "not available" && s !== "none" && s !== "n/a";
    }}

    function formatSize(val) {{
      if (!isAvailable(val)) return `<span class="na">Not available</span>`;
      const m = String(val).match(/^(.+?)\\s*\\(([^)]+)\\)\\s*$/);
      if (!m) return `<span>${{esc(val)}}</span>`;
      return `<span>${{esc(m[1])}}</span><span class="size-source">${{esc(m[2])}}</span>`;
    }}

    function formatValue(val, cls) {{
      if (!isAvailable(val)) return `<span class="na">Not available</span>`;
      return `<span class="${{cls || ""}}">${{esc(val)}}</span>`;
    }}

    function renderSummary() {{
      const total = leads.length;
      const colleges = leads.filter(r => r.Segment === "College / University").length;
      const hospitals = leads.filter(r => r.Segment === "Hospital").length;
      const high = leads.filter(r => r.Priority === "High").length;
      const mx = leads.filter(r => (r["Email Validation"] || "").includes("MX Verified")).length;
      const phones = leads.filter(r => isAvailable(r.Phone)).length;
      const verifiedInsts = new Set(verifications.map(v => v["Institution Name"])).size;
      const avgComp = total ? Math.round(leads.reduce((a, b) => a + (b["Completeness (%)"] || 0), 0) / total) : 0;

      const items = [
        ["Unique leads", total, `${{colleges}} col · ${{hospitals}} hosp`],
        ["High priority", high, `score ≥ ${{DATA.high_threshold}}`],
        ["+91 phones", phones, `${{total ? Math.round(phones / total * 100) : 0}}%`],
        ["MX-verified", mx, "emails live"],
        ["Verified leads", verifiedInsts, `${{verifications.length}} checks`],
        ["Completeness", `${{avgComp}}%`, "core fields"],
      ];
      document.getElementById("summary-bar").innerHTML = items.map(([label, val, note]) => `
        <div class="stat">
          <div class="stat-label">${{esc(label)}}</div>
          <div class="stat-row">
            <span class="stat-val num">${{esc(val)}}</span>
            <span class="stat-note num">${{esc(note)}}</span>
          </div>
        </div>
      `).join("");

      document.getElementById("footer-stats").textContent = `${{total}} unique prospects · ${{verifiedInsts}} cross-source verified`;
    }}

    function renderDistribution() {{
      const total = Math.max(leads.length, 1);
      const segMap = {{}};
      leads.forEach(r => segMap[r.Segment] = (segMap[r.Segment] || 0) + 1);
      const segColors = ["var(--seg-1)", "var(--seg-2)", "var(--seg-3)", "var(--seg-4)"];
      const segEntries = Object.entries(segMap).sort((a, b) => b[1] - a[1]);

      document.getElementById("seg-total").textContent = `${{leads.length}} total`;
      document.getElementById("seg-bar").innerHTML = segEntries.map(([k, v], i) =>
        `<div class="stacked-seg" style="width:${{(v / total) * 100}}%;background:${{segColors[i % segColors.length]}}" title="${{esc(k)}}: ${{v}}"></div>`
      ).join("");
      document.getElementById("seg-legend").innerHTML = segEntries.map(([k, v], i) =>
        `<span class="legend-item"><span class="swatch" style="background:${{segColors[i % segColors.length]}}"></span>${{esc(k.replace(" / ", "/"))}} <strong class="num">${{v}}</strong></span>`
      ).join("");

      const priEntries = [
        ["High", leads.filter(r => r.Priority === "High").length, "var(--high)"],
        ["Medium", leads.filter(r => r.Priority === "Medium").length, "var(--med)"],
        ["Low", leads.filter(r => r.Priority === "Low").length, "var(--low)"],
      ];
      document.getElementById("pri-thresholds").textContent = `H ≥${{DATA.high_threshold}} · M ≥${{DATA.medium_threshold}} · L <${{DATA.medium_threshold}}`;
      document.getElementById("pri-bar").innerHTML = priEntries.map(([k, v, c]) =>
        `<div class="stacked-seg" style="width:${{(v / total) * 100}}%;background:${{c}}" title="${{esc(k)}}: ${{v}}"></div>`
      ).join("");
      document.getElementById("pri-legend").innerHTML = priEntries.map(([k, v, c]) =>
        `<span class="legend-item"><span class="swatch" style="background:${{c}}"></span>${{esc(k)}} <strong class="num">${{v}}</strong></span>`
      ).join("");

      requestAnimationFrame(() => {{
        document.querySelectorAll(".stacked-seg").forEach(el => el.classList.add("ready"));
      }});
    }}

    function populateSegments() {{
      const segs = [...new Set(leads.map(r => r.Segment))].sort();
      const sel = document.getElementById("filter-segment");
      segs.forEach(s => {{
        const opt = document.createElement("option");
        opt.value = s; opt.textContent = s;
        sel.appendChild(opt);
      }});
    }}

    function priorityLabel(p) {{
      const cls = p === "High" ? "s-high" : p === "Medium" ? "s-med" : "s-low";
      return `<span class="status ${{cls}}"><span class="status-dot" aria-hidden="true"></span>${{esc(p)}} priority</span>`;
    }}

    function priorityBadge(p, score) {{
      const cls = p === "High" ? "s-high" : p === "Medium" ? "s-med" : "s-low";
      return `<span class="status ${{cls}} num"><span class="status-dot" aria-hidden="true"></span>${{esc(score)}} · ${{esc(p)}}</span>`;
    }}

    function emailStatus(status) {{
      const s = status || "";
      if (s.includes("MX Verified")) return `<span class="email-meta em-mx">${{CHECK_ICON}} MX verified</span>`;
      if (s.includes("Invalid")) return `<span class="email-meta em-bad">${{esc(s)}}</span>`;
      if (s.includes("No MX")) return `<span class="email-meta em-warn">No MX record</span>`;
      return "";
    }}

    function outcomeClass(outcome) {{
      const o = outcome || "";
      if (o.includes("Mismatch")) return "s-med";
      if (o.includes("Invalid") || o.includes("Fail") || o.includes("Error")) return "s-danger";
      if (o.includes("Match") || o.includes("Verified")) return "s-high";
      return "s-low";
    }}

    function toggleChip(name) {{
      chips[name] = !chips[name];
      document.getElementById(`chip-${{name}}`).setAttribute("aria-pressed", String(chips[name]));
      applyFilters();
    }}

    function applyFilters() {{
      const rawQ = document.getElementById("search").value.trim();
      const q = rawQ.toLowerCase();
      document.getElementById("search-box").classList.toggle("has-value", rawQ.length > 0);
      const seg = document.getElementById("filter-segment").value;
      const pri = document.getElementById("filter-priority").value;
      renderActiveFilters(rawQ, seg, pri);

      filteredLeads = leads.filter(r => {{
        if (seg && r.Segment !== seg) return false;
        if (pri && r.Priority !== pri) return false;
        if (chips.mx && !(r["Email Validation"] || "").includes("MX Verified")) return false;
        if (chips.size && !isAvailable(r["Approx. Size"])) return false;
        if (!q) return true;
        return [r["Institution Name"], r.Address, r.Phone, r["Official Email"], r["Suggested Machine Location"], r["Approx. Size"]]
          .join(" ").toLowerCase().includes(q);
      }});

      filteredLeads.sort((a, b) => {{
        const av = a[sortKey] ?? "", bv = b[sortKey] ?? "";
        if (typeof av === "number" && typeof bv === "number") return sortDesc ? bv - av : av - bv;
        return sortDesc ? String(bv).localeCompare(String(av)) : String(av).localeCompare(String(bv));
      }});

      document.querySelectorAll("th[data-sort]").forEach(th => {{
        th.setAttribute("aria-sort", th.dataset.sort === sortKey ? (sortDesc ? "descending" : "ascending") : "none");
      }});
      document.getElementById("row-count").textContent = `${{filteredLeads.length}} of ${{leads.length}}`;
      document.getElementById("count-leads").textContent = filteredLeads.length;

      if (!filteredLeads.length) {{
        document.getElementById("leads-body").innerHTML =
          `<tr><td colspan="8" class="empty-state"><div>No prospects match the active filters.</div><button type="button" class="btn btn-ghost" onclick="clearFilters()">Clear filters</button></td></tr>`;
        return;
      }}

      document.getElementById("leads-body").innerHTML = filteredLeads.map((r, i) => {{
        const comp = r["Completeness (%)"] || 0;
        const selected = i === activeIdx && document.getElementById("drawer").classList.contains("open") ? " selected" : "";
        return `
          <tr class="lead-row${{selected}}" data-idx="${{i}}" onclick="openDrawer(${{i}}, this.querySelector('.inst-btn'))">
            <td>
              <button type="button" class="inst-btn" onclick="event.stopPropagation();openDrawer(${{i}}, this)">${{esc(r["Institution Name"])}}</button>
              <div class="addr-line" title="${{esc(r.Address)}}">${{isAvailable(r.Address) ? esc(r.Address) : '<span class="na">Address not available</span>'}}</div>
            </td>
            <td style="white-space:nowrap">${{esc(r.Segment.replace(" / ", " / "))}}</td>
            <td>${{priorityBadge(r.Priority, r["Priority Score"])}}</td>
            <td style="white-space:nowrap"><span class="copy-inline-wrap">${{formatValue(r.Phone, "mono num")}}${{inlineCopyBtn(r.Phone, "phone")}}</span></td>
            <td>
              <div class="email-cell">
                <span class="copy-inline-wrap">${{formatValue(r["Official Email"])}}${{inlineCopyBtn(r["Official Email"], "email")}}</span>
                ${{isAvailable(r["Official Email"]) ? emailStatus(r["Email Validation"]) : ""}}
              </div>
            </td>
            <td class="size-col">${{formatSize(r["Approx. Size"])}}</td>
            <td class="loc-col">${{formatValue(r["Suggested Machine Location"])}}</td>
            <td>
              <div class="comp-cell">
                <div class="mini-track" aria-hidden="true"><div class="mini-fill" style="transform:scaleX(${{comp / 100}})"></div></div>
                <span class="num" style="font-weight:600">${{esc(comp)}}%</span>
              </div>
            </td>
          </tr>
        `;
      }}).join("");
    }}

    function clearFilters() {{
      document.getElementById("search").value = "";
      document.getElementById("filter-segment").value = "";
      document.getElementById("filter-priority").value = "";
      chips.mx = false; chips.size = false;
      document.getElementById("chip-mx").setAttribute("aria-pressed", "false");
      document.getElementById("chip-size").setAttribute("aria-pressed", "false");
      applyFilters();
      document.getElementById("search").focus();
    }}

    function sortBy(key) {{
      if (sortKey === key) sortDesc = !sortDesc;
      else {{ sortKey = key; sortDesc = key === "Priority Score" || key === "Completeness (%)"; }}
      applyFilters();
    }}

    function copyText(text, btn) {{
      const done = () => {{
        btn.classList.add("copied");
        btn.innerHTML = `${{CHECK_ICON}} Copied`;
        setTimeout(() => {{
          btn.classList.remove("copied");
          btn.innerHTML = `${{COPY_ICON}} Copy`;
        }}, 1400);
      }};
      if (navigator.clipboard && navigator.clipboard.writeText) {{
        navigator.clipboard.writeText(text).then(done).catch(() => fallbackCopy(text, done));
      }} else {{
        fallbackCopy(text, done);
      }}
    }}

    function fallbackCopy(text, done) {{
      const ta = document.createElement("textarea");
      ta.value = text; ta.style.position = "fixed"; ta.style.opacity = "0";
      document.body.appendChild(ta); ta.select();
      try {{ document.execCommand("copy"); done(); }} catch {{}}
      document.body.removeChild(ta);
    }}

    function renderDrawerContent(idx) {{
      const r = filteredLeads[idx];
      if (!r) return;
      const hasPrev = idx > 0;
      const hasNext = idx < filteredLeads.length - 1;
      const phoneCopy = isAvailable(r.Phone)
        ? `<button type="button" class="copy-btn" data-copy="${{esc(r.Phone)}}" onclick="copyText(this.dataset.copy, this)">${{COPY_ICON}} Copy</button>`
        : "";
      const emailCopy = isAvailable(r["Official Email"])
        ? `<button type="button" class="copy-btn" data-copy="${{esc(r['Official Email'])}}" onclick="copyText(this.dataset.copy, this)">${{COPY_ICON}} Copy</button>`
        : "";

      const links = [];
      if (safeUrl(r["Source URL"])) {{
        links.push(`<a class="ext-link" href="${{esc(safeUrl(r["Source URL"]))}}" target="_blank" rel="noopener">${{esc(sourceLabel(r["Source URL"], "primary"))}} ${{EXT_ICON}}</a>`);
      }}
      if (isAvailable(r.Website) && safeUrl(r.Website)) {{
        links.push(`<a class="ext-link" href="${{esc(safeUrl(r.Website))}}" target="_blank" rel="noopener">Official website ${{EXT_ICON}}</a>`);
      }}
      if (isAvailable(r["Secondary Source URL"]) && r["Secondary Source URL"] !== r.Website && safeUrl(r["Secondary Source URL"])) {{
        links.push(`<a class="ext-link" href="${{esc(safeUrl(r["Secondary Source URL"]))}}" target="_blank" rel="noopener">${{esc(sourceLabel(r["Secondary Source URL"], "secondary"))}} ${{EXT_ICON}}</a>`);
      }}

      document.getElementById("drawer-inner").innerHTML = `
        <div class="drawer-head">
          <div style="min-width:0">
            <h2 class="drawer-title" id="drawer-title">${{esc(r["Institution Name"])}}</h2>
            <div class="drawer-sub">${{esc(r.Segment)}} · ${{esc(r.City)}} · ${{esc(r["Date Collected"])}}</div>
          </div>
          <div class="drawer-controls">
            <button type="button" class="icon-btn" aria-label="Previous lead" ${{hasPrev ? "" : "disabled"}} onclick="stepDrawer(-1)">
              <svg class="icon" viewBox="0 0 24 24"><path d="m18 15-6-6-6 6"/></svg>
            </button>
            <button type="button" class="icon-btn" aria-label="Next lead" ${{hasNext ? "" : "disabled"}} onclick="stepDrawer(1)">
              <svg class="icon" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg>
            </button>
            <button type="button" class="icon-btn" id="drawer-close" aria-label="Close inspector" onclick="closeDrawer()">
              <svg class="icon" viewBox="0 0 24 24"><path d="M18 6 6 18M6 6l12 12"/></svg>
            </button>
          </div>
        </div>
        <div class="drawer-body">
          <div class="drawer-score-row">
            <div>
              <div class="dl-label" style="margin-bottom:2px">Priority score</div>
              <div class="drawer-score-val num">${{esc(r["Priority Score"])}}<span class="muted" style="font-size:13px;font-weight:500"> / 100</span></div>
            </div>
            ${{priorityLabel(r.Priority)}}
          </div>

          <div class="drawer-section">
            <div class="dl-label">Phone (+91)</div>
            <div class="dl-row">
              <div class="dl-val">${{formatValue(r.Phone, "mono num")}}</div>
              ${{phoneCopy}}
            </div>
          </div>

          <div class="drawer-section">
            <div class="dl-label">Official email</div>
            <div class="dl-row">
              <div class="dl-val">${{formatValue(r["Official Email"])}}</div>
              ${{emailCopy}}
            </div>
            <div style="margin-top:4px;font-size:11.5px" class="muted">Validation: ${{esc(r["Email Validation"])}}</div>
          </div>

          <div class="drawer-section drawer-grid">
            <div>
              <div class="dl-label">Contact role (on site)</div>
              <div class="dl-val">${{formatValue(r["Contact Role"])}}</div>
            </div>
            <div>
              <div class="dl-label">Recommended target role</div>
              <div class="dl-val">${{formatValue(r["Recommended Target Role"])}}</div>
            </div>
            <div>
              <div class="dl-label">Approx. size</div>
              <div class="dl-val">${{formatValue(r["Approx. Size"])}}</div>
            </div>
            <div>
              <div class="dl-label">Completeness</div>
              <div class="dl-val num">${{esc(r["Completeness (%)"])}}% · ${{esc(r["Data Quality Flag"])}}</div>
            </div>
          </div>

          <div class="drawer-section">
            <div class="dl-label">Suggested machine location</div>
            <div class="dl-val">${{formatValue(r["Suggested Machine Location"])}}</div>
          </div>

          <div class="drawer-section">
            <div class="dl-label">Address</div>
            <div class="dl-val">${{formatValue(r.Address)}}</div>
          </div>

          <div class="drawer-section">
            <div class="dl-label">Scoring breakdown</div>
            <div class="dl-val mono" style="font-size:12px;color:var(--ink-2);line-height:1.55">${{esc(r["Priority Reason"])}}</div>
          </div>

          <div class="drawer-section">
            <div class="dl-label">Provenance</div>
            <div class="links-list">${{links.length ? links.join("") : '<span class="na">No external links</span>'}}</div>
          </div>
        </div>
        <div class="drawer-foot">
          <span class="num">Lead ${{idx + 1}} of ${{filteredLeads.length}}</span>
          <span><kbd>↑</kbd> <kbd>↓</kbd> navigate · <kbd>Esc</kbd> close</span>
        </div>
      `;
    }}

    function highlightSelectedRow() {{
      document.querySelectorAll("tr.lead-row").forEach(tr => {{
        tr.classList.toggle("selected", Number(tr.dataset.idx) === activeIdx && document.getElementById("drawer").classList.contains("open"));
      }});
    }}

    function openDrawer(idx, trigger) {{
      if (!filteredLeads[idx]) return;
      activeIdx = idx;
      lastFocused = trigger || document.activeElement;
      renderDrawerContent(idx);
      const drawer = document.getElementById("drawer");
      const backdrop = document.getElementById("drawer-backdrop");
      drawer.removeAttribute("inert");
      drawer.classList.add("open");
      drawer.setAttribute("aria-hidden", "false");
      backdrop.classList.add("open");
      highlightSelectedRow();
      document.getElementById("drawer-close").focus();
    }}

    function stepDrawer(delta) {{
      const next = activeIdx + delta;
      if (next < 0 || next >= filteredLeads.length) return;
      activeIdx = next;
      renderDrawerContent(next);
      highlightSelectedRow();
      const row = document.querySelector(`tr.lead-row[data-idx="${{next}}"]`);
      if (row) row.scrollIntoView({{ block: "nearest" }});
    }}

    function closeDrawer() {{
      const drawer = document.getElementById("drawer");
      const backdrop = document.getElementById("drawer-backdrop");
      drawer.classList.remove("open");
      drawer.setAttribute("aria-hidden", "true");
      drawer.setAttribute("inert", "");
      backdrop.classList.remove("open");
      highlightSelectedRow();
      if (lastFocused && typeof lastFocused.focus === "function") lastFocused.focus();
      lastFocused = null;
    }}

    function renderVerification() {{
      document.getElementById("ver-body").innerHTML = verifications.map(v => `
        <tr>
          <td class="mono num" style="font-weight:600;white-space:nowrap">${{esc(v["Verification ID"])}}</td>
          <td class="col-inst" style="font-weight:600;color:var(--ink)">${{esc(v["Institution Name"])}}</td>
          <td style="white-space:nowrap">${{esc(v.Segment)}}</td>
          <td style="white-space:nowrap">${{esc(v["Field Checked"])}}</td>
          <td class="mono ver-val" style="font-size:12px">${{esc(v["Primary Value"])}}</td>
          <td>
            <div class="mono ver-val" style="font-size:12px">${{esc(v["Secondary Value"])}}</div>
            <div class="muted ver-src" title="${{esc(v["Secondary Source"])}}">${{esc(v["Secondary Source"])}}</div>
          </td>
          <td><span class="status ${{outcomeClass(v.Outcome)}}"><span class="status-dot" aria-hidden="true"></span>${{esc(v.Outcome)}}</span></td>
        </tr>
      `).join("");
    }}

    function switchTab(tab) {{
      const isLeads = tab === "leads";
      document.getElementById("leads-view").style.display = isLeads ? "block" : "none";
      document.getElementById("ver-view").style.display = isLeads ? "none" : "block";
      const tabLeads = document.getElementById("tab-leads");
      const tabVer = document.getElementById("tab-ver");
      tabLeads.classList.toggle("active", isLeads);
      tabVer.classList.toggle("active", !isLeads);
      tabLeads.setAttribute("aria-selected", String(isLeads));
      tabVer.setAttribute("aria-selected", String(!isLeads));
      tabLeads.tabIndex = isLeads ? 0 : -1;
      tabVer.tabIndex = isLeads ? -1 : 0;
    }}

    function exportFilteredCsv() {{
      if (!filteredLeads.length) return;
      const cols = Object.keys(filteredLeads[0]);
      const csv = [cols.join(",")].concat(
        filteredLeads.map(r => cols.map(c => `"${{String(r[c] ?? "").replace(/"/g, '""')}}"`).join(","))
      ).join("\\n");
      const blob = new Blob(["\\uFEFF" + csv], {{ type: "text/csv;charset=utf-8;" }});
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `leadharvest_${{DATA.city.toLowerCase()}}_filtered.csv`;
      a.click(); URL.revokeObjectURL(url);
    }}

    document.getElementById("search").addEventListener("input", applyFilters);
    document.getElementById("filter-segment").addEventListener("change", applyFilters);
    document.getElementById("filter-priority").addEventListener("change", applyFilters);

    document.querySelector('[role="tablist"]').addEventListener("keydown", e => {{
      if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
      e.preventDefault();
      const next = e.target.id === "tab-leads" ? "ver" : "leads";
      switchTab(next);
      document.getElementById(next === "leads" ? "tab-leads" : "tab-ver").focus();
    }});

    document.addEventListener("keydown", e => {{
      const drawer = document.getElementById("drawer");
      if (e.key === "/" && !e.ctrlKey && !e.metaKey && !e.altKey) {{
        const tag = (e.target && e.target.tagName) || "";
        if (!["INPUT", "SELECT", "TEXTAREA"].includes(tag) && !drawer.classList.contains("open")) {{
          e.preventDefault();
          switchTab("leads");
          setTimeout(() => document.getElementById("search").focus(), 0);
          return;
        }}
      }}
      if (!drawer.classList.contains("open")) return;
      if (e.key === "Escape") {{ closeDrawer(); return; }}
      if (e.key === "ArrowDown" || e.key === "j") {{ e.preventDefault(); stepDrawer(1); return; }}
      if (e.key === "ArrowUp" || e.key === "k") {{ e.preventDefault(); stepDrawer(-1); return; }}
      if (e.key !== "Tab") return;
      const focusables = [...drawer.querySelectorAll("a[href], button:not([disabled]), [tabindex]:not([tabindex='-1'])")];
      if (!focusables.length) return;
      const first = focusables[0], last = focusables[focusables.length - 1];
      if (e.shiftKey && document.activeElement === first) {{ e.preventDefault(); last.focus(); }}
      else if (!e.shiftKey && document.activeElement === last) {{ e.preventDefault(); first.focus(); }}
    }});

    syncThemeButton();
    renderSummary();
    renderDistribution();
    populateSegments();
    applyFilters();
    renderVerification();
  </script>
</body>
</html>
"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(html, encoding="utf-8")
    print(f"[export] Wrote interactive HTML dashboard to {output_path}")

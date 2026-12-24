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
  <title>LeadHarvest — Vending Machine B2B Lead Dashboard ({city})</title>
  <style>
    :root {{
      --bg: #0f172a;
      --surface: #1e293b;
      --surface-2: #263348;
      --border: #334155;
      --text: #f1f5f9;
      --muted: #94a3b8;
      --accent: #38bdf8;
      --green: #22c55e;
      --green-bg: rgba(34, 197, 94, 0.14);
      --amber: #f59e0b;
      --amber-bg: rgba(245, 158, 11, 0.14);
      --slate: #94a3b8;
      --slate-bg: rgba(148, 163, 184, 0.14);
      --indigo: #818cf8;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Inter, sans-serif;
      background: linear-gradient(180deg, #0b1120 0%, #0f172a 100%);
      color: var(--text);
      min-height: 100vh;
    }}
    a {{ color: var(--accent); text-decoration: none; }}
    a:hover {{ text-decoration: underline; }}
    .wrap {{ max-width: 1360px; margin: 0 auto; padding: 28px 20px 60px; }}
    header {{
      display: flex; flex-wrap: wrap; justify-content: space-between; align-items: flex-end;
      gap: 16px; border-bottom: 1px solid var(--border); padding-bottom: 20px; margin-bottom: 24px;
    }}
    .badge {{
      display: inline-block; font-size: 12px; font-weight: 600; letter-spacing: 0.04em;
      text-transform: uppercase; padding: 4px 10px; border-radius: 999px;
      background: rgba(56, 189, 248, 0.14); color: var(--accent); margin-bottom: 8px;
    }}
    h1 {{ margin: 0; font-size: 28px; letter-spacing: -0.02em; }}
    .subtitle {{ color: var(--muted); margin-top: 6px; font-size: 14px; }}
    .header-meta {{ text-align: right; color: var(--muted); font-size: 13px; }}
    .kpis {{
      display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
      gap: 14px; margin-bottom: 24px;
    }}
    .card {{
      background: var(--surface); border: 1px solid var(--border); border-radius: 12px;
      padding: 16px 18px;
    }}
    .kpi-label {{ font-size: 12px; color: var(--muted); text-transform: uppercase; letter-spacing: 0.04em; }}
    .kpi-val {{ font-size: 28px; font-weight: 700; margin-top: 6px; }}
    .kpi-sub {{ font-size: 12px; color: var(--muted); margin-top: 4px; }}
    .charts {{
      display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr));
      gap: 16px; margin-bottom: 24px;
    }}
    .chart-title {{ font-size: 14px; font-weight: 600; margin: 0 0 14px; color: var(--text); }}
    .bar-row {{ margin-bottom: 12px; }}
    .bar-head {{ display: flex; justify-content: space-between; font-size: 13px; margin-bottom: 5px; }}
    .bar-track {{ height: 10px; background: var(--bg); border-radius: 999px; overflow: hidden; }}
    .bar-fill {{ height: 100%; border-radius: 999px; transition: width 0.4s ease; }}
    .controls {{
      display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 16px; align-items: center;
    }}
    input, select, button {{
      background: var(--surface); color: var(--text); border: 1px solid var(--border);
      border-radius: 8px; padding: 9px 12px; font-size: 14px;
    }}
    input {{ flex: 1 1 240px; }}
    button.primary {{
      background: var(--accent); color: #0b1120; border-color: var(--accent);
      font-weight: 600; cursor: pointer;
    }}
    button.primary:hover {{ filter: brightness(1.08); }}
    button.tab-btn {{ cursor: pointer; font-weight: 600; }}
    button.tab-btn.active {{ background: var(--surface-2); border-color: var(--accent); color: var(--accent); }}
    .tabs {{ display: flex; gap: 8px; margin-bottom: 16px; }}
    .table-wrap {{
      background: var(--surface); border: 1px solid var(--border); border-radius: 12px;
      overflow: auto; max-height: 620px;
    }}
    table {{ width: 100%; border-collapse: collapse; font-size: 13px; min-width: 980px; }}
    th, td {{ padding: 11px 12px; border-bottom: 1px solid var(--border); text-align: left; vertical-align: top; }}
    th {{
      position: sticky; top: 0; background: #162235; color: var(--muted); font-size: 11px;
      text-transform: uppercase; letter-spacing: 0.04em; cursor: pointer; user-select: none;
    }}
    th:hover {{ color: var(--text); }}
    tbody tr {{ transition: background 0.12s; }}
    tbody tr:hover {{ background: rgba(56, 189, 248, 0.06); cursor: pointer; }}
    .pill {{
      display: inline-block; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700;
      white-space: nowrap;
    }}
    .pill-high {{ background: var(--green-bg); color: var(--green); }}
    .pill-medium {{ background: var(--amber-bg); color: var(--amber); }}
    .pill-low {{ background: var(--slate-bg); color: var(--slate); }}
    .pill-mx {{ background: rgba(129, 140, 248, 0.18); color: var(--indigo); font-weight: 600; }}
    .muted {{ color: var(--muted); }}
    .modal-backdrop {{
      position: fixed; inset: 0; background: rgba(2, 6, 23, 0.72);
      display: none; align-items: center; justify-content: center; padding: 20px; z-index: 50;
    }}
    .modal {{
      background: var(--surface); border: 1px solid var(--border); border-radius: 14px;
      max-width: 680px; width: 100%; max-height: 88vh; overflow: auto; padding: 24px;
    }}
    .modal h2 {{ margin: 0 0 6px; font-size: 20px; }}
    .detail-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-top: 16px; }}
    .detail-item {{ background: var(--bg); border: 1px solid var(--border); border-radius: 8px; padding: 10px 12px; }}
    .detail-item label {{ display: block; font-size: 11px; color: var(--muted); text-transform: uppercase; margin-bottom: 4px; }}
    .footer-note {{
      margin-top: 26px; font-size: 12px; color: var(--muted); line-height: 1.6;
      border-top: 1px solid var(--border); padding-top: 14px;
    }}
  </style>
</head>
<body>
  <div class="wrap">
    <header>
      <div>
        <div class="badge">Scenario B · Vending Machine Sales</div>
        <h1>LeadHarvest Prospect Dashboard</h1>
        <div class="subtitle">Public, compliant B2B lead pipeline — City: <strong id="city-name"></strong> · Zero login-gated or LinkedIn scraping</div>
      </div>
      <div class="header-meta">
        <div>Generated: <span id="gen-at"></span></div>
        <div>Duplicates removed: <strong id="dups-removed"></strong></div>
      </div>
    </header>

    <section class="kpis" id="kpis"></section>
    <section class="charts">
      <div class="card"><h3 class="chart-title">Leads by Segment</h3><div id="seg-chart"></div></div>
      <div class="card"><h3 class="chart-title">Priority Distribution</h3><div id="pri-chart"></div></div>
      <div class="card"><h3 class="chart-title">Contact & Verification Coverage</h3><div id="cov-chart"></div></div>
    </section>

    <div class="tabs">
      <button class="tab-btn active" id="tab-leads" onclick="switchTab('leads')">Prospect Leads</button>
      <button class="tab-btn" id="tab-ver" onclick="switchTab('ver')">Verification Log</button>
    </div>

    <div id="leads-view">
      <div class="controls">
        <input type="text" id="search" placeholder="Search institution, address, email, phone, or location..." />
        <select id="filter-segment"><option value="">All Segments</option></select>
        <select id="filter-priority">
          <option value="">All Priorities</option>
          <option value="High">High</option>
          <option value="Medium">Medium</option>
          <option value="Low">Low</option>
        </select>
        <button class="primary" onclick="exportFilteredCsv()">Export Filtered CSV</button>
        <span class="muted" id="row-count"></span>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th onclick="sortBy('Institution Name')">Institution ↕</th>
              <th onclick="sortBy('Segment')">Segment ↕</th>
              <th onclick="sortBy('Priority Score')">Score / Priority ↕</th>
              <th>Phone (+91)</th>
              <th>Official Email</th>
              <th>Approx. Size</th>
              <th>Suggested Machine Location</th>
              <th onclick="sortBy('Completeness (%)')">Complete ↕</th>
            </tr>
          </thead>
          <tbody id="leads-body"></tbody>
        </table>
      </div>
    </div>

    <div id="ver-view" style="display:none">
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>ID</th>
              <th>Institution</th>
              <th>Segment</th>
              <th>Field</th>
              <th>Primary Value</th>
              <th>Secondary Source / Value</th>
              <th>Outcome</th>
            </tr>
          </thead>
          <tbody id="ver-body"></tbody>
        </table>
      </div>
    </div>

    <div class="footer-note">
      <strong>Compliance & Methodology:</strong> Collected exclusively from public sources (OpenStreetMap Overpass API, Wikidata, and official institution websites where allowed by <code>robots.txt</code>). Requests are rate-limited (1.5s/domain) and audited in <code>logs/robots_audit.csv</code>. Unknown fields are explicitly marked <em>"Not available"</em> — never guessed. Click any lead row to inspect full provenance and scoring breakdown.
    </div>
  </div>

  <div class="modal-backdrop" id="modal-backdrop" onclick="closeModal(event)">
    <div class="modal" id="modal-content"></div>
  </div>

  <script id="lead-data" type="application/json">{data_json}</script>
  <script>
    const DATA = JSON.parse(document.getElementById("lead-data").textContent);
    const leads = DATA.leads || [];
    const verifications = DATA.verification || [];
    let sortKey = "Priority Score";
    let sortDesc = true;
    let filteredLeads = [...leads];

    document.getElementById("city-name").textContent = DATA.city;
    document.getElementById("gen-at").textContent = DATA.generated_at;
    document.getElementById("dups-removed").textContent = DATA.duplicates_removed;

    function esc(s) {{
      return String(s ?? "").replace(/[&<>"']/g, c => ({{"&":"&amp;","<":"&lt;",">":"&gt;","\\"":"&quot;","'":"&#39;"}}[c]));
    }}

    function renderKPIs() {{
      const total = leads.length;
      const colleges = leads.filter(r => r.Segment === "College / University").length;
      const hospitals = leads.filter(r => r.Segment === "Hospital").length;
      const high = leads.filter(r => r.Priority === "High").length;
      const mx = leads.filter(r => (r["Email Validation"] || "").includes("MX Verified")).length;
      const avgComp = total ? (leads.reduce((a, b) => a + (b["Completeness (%)"] || 0), 0) / total).toFixed(0) : 0;

      const items = [
        ["Total Leads", total, "Target: 50+ unique"],
        ["Colleges", colleges, "Target: 15+"],
        ["Hospitals", hospitals, "Target: 15+"],
        ["High Priority", high, `Score ≥ ${{DATA.high_threshold}} / 100`],
        ["MX-Verified Emails", mx, "DNS MX checked (bonus)"],
        ["Avg Completeness", avgComp + "%", verifications.length + " checks logged"],
      ];
      document.getElementById("kpis").innerHTML = items.map(([l, v, s]) =>
        `<div class="card"><div class="kpi-label">${{esc(l)}}</div><div class="kpi-val">${{esc(v)}}</div><div class="kpi-sub">${{esc(s)}}</div></div>`
      ).join("");
    }}

    function renderBars(elId, rows, total) {{
      document.getElementById(elId).innerHTML = rows.map(([label, count, color]) => {{
        const pct = total ? Math.round((count / total) * 100) : 0;
        return `<div class="bar-row">
          <div class="bar-head"><span>${{esc(label)}}</span><span><strong>${{count}}</strong> (${{pct}}%)</span></div>
          <div class="bar-track"><div class="bar-fill" style="width:${{pct}}%;background:${{color}}"></div></div>
        </div>`;
      }}).join("");
    }}

    function renderCharts() {{
      const segMap = {{}};
      leads.forEach(r => segMap[r.Segment] = (segMap[r.Segment] || 0) + 1);
      const segColors = ["#38bdf8", "#818cf8", "#22c55e", "#f59e0b"];
      renderBars("seg-chart", Object.entries(segMap).sort((a,b) => b[1]-a[1]).map(([k,v], i) => [k, v, segColors[i % segColors.length]]), leads.length);

      const priRows = [
        ["High Priority", leads.filter(r => r.Priority === "High").length, "#22c55e"],
        ["Medium Priority", leads.filter(r => r.Priority === "Medium").length, "#f59e0b"],
        ["Low Priority", leads.filter(r => r.Priority === "Low").length, "#64748b"],
      ];
      renderBars("pri-chart", priRows, leads.length);

      const covRows = [
        ["+91 Phone Available", leads.filter(r => r.Phone !== "Not available").length, "#38bdf8"],
        ["Official Email", leads.filter(r => r["Official Email"] !== "Not available").length, "#818cf8"],
        ["Published Size", leads.filter(r => r["Approx. Size"] !== "Not available").length, "#22c55e"],
        ["Cross-Source Verified", verifications.length, "#f59e0b"],
      ];
      renderBars("cov-chart", covRows, leads.length);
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

    function priBadge(p, score) {{
      const cls = p === "High" ? "pill-high" : p === "Medium" ? "pill-medium" : "pill-low";
      return `<span class="pill ${{cls}}">${{esc(p)}} · ${{score}}</span>`;
    }}

    function applyFilters() {{
      const q = document.getElementById("search").value.toLowerCase().trim();
      const seg = document.getElementById("filter-segment").value;
      const pri = document.getElementById("filter-priority").value;

      filteredLeads = leads.filter(r => {{
        if (seg && r.Segment !== seg) return false;
        if (pri && r.Priority !== pri) return false;
        if (!q) return true;
        return [r["Institution Name"], r.Address, r.Phone, r["Official Email"], r["Suggested Machine Location"], r["Approx. Size"]]
          .join(" ").toLowerCase().includes(q);
      }});

      filteredLeads.sort((a, b) => {{
        const av = a[sortKey] ?? "", bv = b[sortKey] ?? "";
        if (typeof av === "number" && typeof bv === "number") return sortDesc ? bv - av : av - bv;
        return sortDesc ? String(bv).localeCompare(String(av)) : String(av).localeCompare(String(bv));
      }});

      document.getElementById("row-count").textContent = `${{filteredLeads.length}} of ${{leads.length}} leads`;
      document.getElementById("leads-body").innerHTML = filteredLeads.map((r, i) => `
        <tr onclick="openLead(${{i}})">
          <td><strong>${{esc(r["Institution Name"])}}</strong><div class="muted" style="font-size:11px;margin-top:2px">${{esc(r.Address)}}</div></td>
          <td>${{esc(r.Segment)}}</td>
          <td>${{priBadge(r.Priority, r["Priority Score"])}}</td>
          <td style="white-space:nowrap">${{esc(r.Phone)}}</td>
          <td>
            ${{esc(r["Official Email"])}}
            ${{(r["Email Validation"] || "").includes("MX Verified") ? '<div style="margin-top:3px"><span class="pill pill-mx">MX Verified</span></div>' : ''}}
          </td>
          <td>${{esc(r["Approx. Size"])}}</td>
          <td>${{esc(r["Suggested Machine Location"])}}</td>
          <td><strong>${{esc(r["Completeness (%)"])}}%</strong></td>
        </tr>
      `).join("");
    }}

    function sortBy(key) {{
      if (sortKey === key) sortDesc = !sortDesc;
      else {{ sortKey = key; sortDesc = key === "Priority Score" || key === "Completeness (%)"; }}
      applyFilters();
    }}

    function openLead(idx) {{
      const r = filteredLeads[idx];
      if (!r) return;
      const fields = [
        ["Segment", r.Segment],
        ["Priority", `${{r.Priority}} (${{r["Priority Score"]}} / 100)`],
        ["Phone (+91)", r.Phone],
        ["Official Email", `${{r["Official Email"]}} (${{r["Email Validation"]}})`],
        ["Contact Role (On Site)", r["Contact Role"]],
        ["Recommended Target Role", r["Recommended Target Role"]],
        ["Approx. Size", r["Approx. Size"]],
        ["Suggested Machine Location", r["Suggested Machine Location"]],
        ["Address", r.Address],
        ["Quality Flag", `${{r["Data Quality Flag"]}} (${{r["Completeness (%)"]}}%)`],
      ];
      document.getElementById("modal-content").innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:12px">
          <div><h2>${{esc(r["Institution Name"])}}</h2><div class="muted">${{esc(r.City)}} · Collected ${{esc(r["Date Collected"])}}</div></div>
          <button onclick="document.getElementById('modal-backdrop').style.display='none'">Close</button>
        </div>
        <div class="detail-grid">
          ${{fields.map(([l, v]) => `<div class="detail-item"><label>${{esc(l)}}</label><div>${{esc(v)}}</div></div>`).join("")}}
        </div>
        <div class="detail-item" style="margin-top:12px">
          <label>Priority Score Reasoning</label>
          <div>${{esc(r["Priority Reason"])}}</div>
        </div>
        <div class="detail-item" style="margin-top:12px">
          <label>Provenance Links</label>
          <div style="display:flex;flex-wrap:wrap;gap:14px;margin-top:4px">
            <a href="${{esc(r["Source URL"])}}" target="_blank" rel="noopener">Primary Source (OSM) ↗</a>
            ${{r.Website && r.Website !== "Not available" ? `<a href="${{esc(r.Website)}}" target="_blank" rel="noopener">Official Website ↗</a>` : ""}}
            ${{r["Secondary Source URL"] && r["Secondary Source URL"] !== "Not available" && r["Secondary Source URL"] !== r.Website ? `<a href="${{esc(r["Secondary Source URL"])}}" target="_blank" rel="noopener">Contact Page ↗</a>` : ""}}
          </div>
        </div>
      `;
      document.getElementById("modal-backdrop").style.display = "flex";
    }}

    function closeModal(e) {{
      if (e.target.id === "modal-backdrop") e.target.style.display = "none";
    }}

    function renderVerification() {{
      document.getElementById("ver-body").innerHTML = verifications.map(v => `
        <tr>
          <td><strong>${{esc(v["Verification ID"])}}</strong></td>
          <td>${{esc(v["Institution Name"])}}</td>
          <td>${{esc(v.Segment)}}</td>
          <td>${{esc(v["Field Checked"])}}</td>
          <td>${{esc(v["Primary Value"])}}</td>
          <td><div>${{esc(v["Secondary Value"])}}</div><div class="muted" style="font-size:11px">${{esc(v["Secondary Source"])}}</div></td>
          <td><span class="pill pill-high">${{esc(v.Outcome)}}</span></td>
        </tr>
      `).join("");
    }}

    function switchTab(tab) {{
      document.getElementById("leads-view").style.display = tab === "leads" ? "block" : "none";
      document.getElementById("ver-view").style.display = tab === "ver" ? "block" : "none";
      document.getElementById("tab-leads").classList.toggle("active", tab === "leads");
      document.getElementById("tab-ver").classList.toggle("active", tab === "ver");
    }}

    function exportFilteredCsv() {{
      if (!filteredLeads.length) return;
      const cols = Object.keys(filteredLeads[0]);
      const csv = [cols.join(",")].concat(
        filteredLeads.map(r => cols.map(c => `"${{String(r[c] ?? "").replace(/"/g, '""')}}"`).join(","))
      ).join("\\n");
      const blob = new Blob([csv], {{ type: "text/csv;charset=utf-8;" }});
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `leadharvest_${{DATA.city.toLowerCase()}}_filtered.csv`;
      a.click(); URL.revokeObjectURL(url);
    }}

    document.getElementById("search").addEventListener("input", applyFilters);
    document.getElementById("filter-segment").addEventListener("change", applyFilters);
    document.getElementById("filter-priority").addEventListener("change", applyFilters);

    renderKPIs();
    renderCharts();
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

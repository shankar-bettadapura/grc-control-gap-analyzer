import csv
import os
import argparse
from datetime import datetime
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from iso27001_controls import CONTROLS, STATUSES, DOMAIN_WEIGHTS

STATUS_SCORES = {
    "Fully Implemented":     0,
    "Partially Implemented": 1,
    "Not Implemented":       2,
    "Not Applicable":       -1,
}

RISK_LEVELS = {
    "Critical": (7,   10),
    "High":     (5,   6.9),
    "Medium":   (3,   4.9),
    "Low":      (0,   2.9),
}

COLOURS = {
    "header_bg":   "1A1A2E",
    "header_fg":   "FFFFFF",
    "domain_bg":   "0F3460",
    "domain_fg":   "FFFFFF",
    "fully":       "1B5E20",
    "partially":   "E65100",
    "not_impl":    "B71C1C",
    "na":          "424242",
    "critical_bg": "FFCDD2",
    "high_bg":     "FFE0B2",
    "medium_bg":   "FFF9C4",
    "low_bg":      "C8E6C9",
    "alt_row":     "F5F5F5",
    "white":       "FFFFFF",
}

STATUS_COLOURS = {
    "Fully Implemented":     "1B5E20",
    "Partially Implemented": "E65100",
    "Not Implemented":       "B71C1C",
    "Not Applicable":        "424242",
}

RISK_COLOURS = {
    "Critical": "FFCDD2",
    "High":     "FFE0B2",
    "Medium":   "FFF9C4",
    "Low":      "C8E6C9",
    "N/A":      "F5F5F5",
}


def _fill(hex_colour):
    return PatternFill("solid", start_color=hex_colour, fgColor=hex_colour)

def _font(bold=False, colour="000000", size=10):
    return Font(bold=bold, color=colour, size=size, name="Arial")

def _border():
    thin = Side(style="thin", color="CCCCCC")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def _center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def _left():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)


def score_control(status, domain):
    gap = STATUS_SCORES.get(status, 0)
    if gap == -1:
        return None
    weight = DOMAIN_WEIGHTS.get(domain, 2)
    raw = gap * weight
    return round((raw / 6) * 10, 1)

def get_risk_level(score):
    if score is None:
        return "N/A"
    for level, (low, high) in RISK_LEVELS.items():
        if low <= score <= high:
            return level
    return "Low"

def load_inventory(csv_path):
    inventory = {}
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            inventory[row["control_id"].strip()] = {
                "status": row.get("status", "Not Implemented").strip(),
                "owner":  row.get("owner", "Unassigned").strip(),
                "notes":  row.get("notes", "").strip(),
            }
    results = []
    for ctrl in CONTROLS:
        cid = ctrl["id"]
        inv = inventory.get(cid, {})
        status = inv.get("status", "Not Implemented")
        owner  = inv.get("owner", "Unassigned")
        notes  = inv.get("notes", "")
        score  = score_control(status, ctrl["domain"])
        results.append({
            "id":     cid,
            "domain": ctrl["domain"],
            "name":   ctrl["name"],
            "status": status,
            "owner":  owner,
            "notes":  notes,
            "score":  score,
            "risk":   get_risk_level(score),
        })
    return results


def build_excel(data, org_name, output_path):
    wb = Workbook()
    ws_summary  = wb.active
    ws_summary.title = "Executive Summary"
    ws_register = wb.create_sheet("Control Register")
    ws_heatmap  = wb.create_sheet("Gap Heatmap")
    ws_roadmap  = wb.create_sheet("Remediation Roadmap")

    # --- Executive Summary ---
    ws_summary.merge_cells("A1:F1")
    ws_summary["A1"] = f"{org_name} — ISO 27001:2022 Control Gap Analysis"
    ws_summary["A1"].font      = _font(bold=True, colour=COLOURS["header_fg"], size=14)
    ws_summary["A1"].fill      = _fill(COLOURS["header_bg"])
    ws_summary["A1"].alignment = _center()
    ws_summary.row_dimensions[1].height = 30

    scored = [r for r in data if r["score"] is not None]
    total  = len(scored)

    by_status = defaultdict(int)
    by_risk   = defaultdict(int)
    for r in scored:
        by_status[r["status"]] += 1
        by_risk[r["risk"]]     += 1

    compliance_pct = round(by_status["Fully Implemented"] / total * 100, 1) if total else 0

    kpi_labels = ["Total Controls", "Compliance %", "Critical Gaps", "High Gaps", "Partial Controls"]
    kpi_values = [
        total,
        f"{compliance_pct}%",
        by_risk.get("Critical", 0),
        by_risk.get("High", 0),
        by_status.get("Partially Implemented", 0),
    ]

    for col_idx, (label, value) in enumerate(zip(kpi_labels, kpi_values), start=1):
        col_letter = get_column_letter(col_idx)
        ws_summary.merge_cells(f"{col_letter}3:{col_letter}4")
        ws_summary[f"{col_letter}3"] = label
        ws_summary[f"{col_letter}3"].font      = _font(bold=True, colour=COLOURS["header_fg"], size=9)
        ws_summary[f"{col_letter}3"].fill      = _fill(COLOURS["domain_bg"])
        ws_summary[f"{col_letter}3"].alignment = _center()
        ws_summary.merge_cells(f"{col_letter}5:{col_letter}6")
        ws_summary[f"{col_letter}5"] = value
        ws_summary[f"{col_letter}5"].font      = _font(bold=True, colour=COLOURS["header_fg"], size=16)
        ws_summary[f"{col_letter}5"].fill      = _fill(COLOURS["domain_bg"])
        ws_summary[f"{col_letter}5"].alignment = _center()
        ws_summary.column_dimensions[col_letter].width = 20

    domain_headers = ["Domain", "Total", "Fully Impl.", "Partial", "Not Impl.", "Compliance %"]
    for col_idx, header in enumerate(domain_headers, start=1):
        c = ws_summary.cell(row=8, column=col_idx, value=header)
        c.font      = _font(bold=True, colour=COLOURS["header_fg"], size=10)
        c.fill      = _fill(COLOURS["header_bg"])
        c.alignment = _center()
        c.border    = _border()

    domain_data = defaultdict(lambda: {"total": 0, "full": 0, "partial": 0, "notimpl": 0})
    for r in scored:
        d = domain_data[r["domain"]]
        d["total"] += 1
        if r["status"] == "Fully Implemented":       d["full"]    += 1
        elif r["status"] == "Partially Implemented": d["partial"] += 1
        elif r["status"] == "Not Implemented":       d["notimpl"] += 1

    for row_idx, (domain, dd) in enumerate(sorted(domain_data.items()), start=9):
        pct = round(dd["full"] / dd["total"] * 100, 1) if dd["total"] else 0
        row_vals = [domain, dd["total"], dd["full"], dd["partial"], dd["notimpl"], f"{pct}%"]
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws_summary.cell(row=row_idx, column=col_idx, value=val)
            c.font      = _font(size=10)
            c.fill      = _fill(COLOURS["alt_row"] if row_idx % 2 == 0 else COLOURS["white"])
            c.alignment = _center()
            c.border    = _border()

    # --- Control Register ---
    reg_headers = ["Control ID", "Domain", "Control Name", "Status",
                   "Risk Score", "Risk Level", "Owner", "Notes"]
    col_widths  = [10, 20, 38, 22, 10, 12, 18, 55]

    for col_idx, (header, width) in enumerate(zip(reg_headers, col_widths), start=1):
        c = ws_register.cell(row=1, column=col_idx, value=header)
        c.font      = _font(bold=True, colour=COLOURS["header_fg"], size=10)
        c.fill      = _fill(COLOURS["header_bg"])
        c.alignment = _center()
        c.border    = _border()
        ws_register.column_dimensions[get_column_letter(col_idx)].width = width
    ws_register.row_dimensions[1].height = 22
    ws_register.freeze_panes = "A2"

    prev_domain = None
    data_row = 2
    for r in data:
        if r["domain"] != prev_domain:
            ws_register.merge_cells(f"A{data_row}:H{data_row}")
            dc = ws_register.cell(row=data_row, column=1, value=r["domain"])
            dc.font      = _font(bold=True, colour=COLOURS["domain_fg"], size=10)
            dc.fill      = _fill(COLOURS["domain_bg"])
            dc.alignment = _left()
            ws_register.row_dimensions[data_row].height = 16
            data_row += 1
            prev_domain = r["domain"]

        score_display = r["score"] if r["score"] is not None else "N/A"
        row_bg = RISK_COLOURS.get(r["risk"], COLOURS["white"])
        row_vals = [r["id"], r["domain"], r["name"], r["status"],
                    score_display, r["risk"], r["owner"], r["notes"]]

        for col_idx, val in enumerate(row_vals, start=1):
            c = ws_register.cell(row=data_row, column=col_idx, value=val)
            c.border    = _border()
            c.alignment = _left() if col_idx in (3, 8) else _center()
            if col_idx == 4:
                c.font = _font(bold=True, colour=COLOURS["header_fg"], size=9)
                c.fill = _fill(STATUS_COLOURS.get(r["status"], COLOURS["na"]))
            else:
                c.font = _font(size=9)
                c.fill = _fill(row_bg)
        ws_register.row_dimensions[data_row].height = 20
        data_row += 1

    # --- Gap Heatmap ---
    ws_heatmap.merge_cells("A1:F1")
    ws_heatmap["A1"] = "Gap Heatmap — Risk Distribution by Domain"
    ws_heatmap["A1"].font      = _font(bold=True, colour=COLOURS["header_fg"], size=13)
    ws_heatmap["A1"].fill      = _fill(COLOURS["header_bg"])
    ws_heatmap["A1"].alignment = _center()
    ws_heatmap.row_dimensions[1].height = 28

    heatmap_headers = ["Domain", "Critical", "High", "Medium", "Low"]
    for col_idx, header in enumerate(heatmap_headers, start=1):
        c = ws_heatmap.cell(row=3, column=col_idx, value=header)
        c.font      = _font(bold=True, colour=COLOURS["header_fg"], size=10)
        c.fill      = _fill(COLOURS["header_bg"])
        c.alignment = _center()
        c.border    = _border()
        ws_heatmap.column_dimensions[get_column_letter(col_idx)].width = 20

    heat_map = defaultdict(lambda: defaultdict(int))
    for r in scored:
        heat_map[r["domain"]][r["risk"]] += 1

    domains    = list(dict.fromkeys(r["domain"] for r in data))
    risk_order = ["Critical", "High", "Medium", "Low"]

    for row_idx, domain in enumerate(domains, start=4):
        ws_heatmap.cell(row=row_idx, column=1, value=domain).font = _font(bold=True, size=10)
        ws_heatmap.cell(row=row_idx, column=1).fill      = _fill(COLOURS["alt_row"])
        ws_heatmap.cell(row=row_idx, column=1).alignment = _left()
        ws_heatmap.cell(row=row_idx, column=1).border    = _border()
        ws_heatmap.row_dimensions[row_idx].height = 22

        for col_idx, risk in enumerate(risk_order, start=2):
            val = heat_map[domain].get(risk, 0)
            c = ws_heatmap.cell(row=row_idx, column=col_idx, value=val if val > 0 else "")
            c.font      = _font(bold=(val > 0), size=11)
            c.fill      = _fill(RISK_COLOURS[risk]) if val > 0 else _fill(COLOURS["white"])
            c.alignment = _center()
            c.border    = _border()

    # --- Remediation Roadmap ---
    road_headers = ["Priority", "Control ID", "Control Name", "Risk Level",
                    "Current Status", "Owner", "Recommended Action"]
    road_widths  = [10, 12, 38, 12, 22, 18, 55]

    for col_idx, (header, width) in enumerate(zip(road_headers, road_widths), start=1):
        c = ws_roadmap.cell(row=1, column=col_idx, value=header)
        c.font      = _font(bold=True, colour=COLOURS["header_fg"], size=10)
        c.fill      = _fill(COLOURS["header_bg"])
        c.alignment = _center()
        c.border    = _border()
        ws_roadmap.column_dimensions[get_column_letter(col_idx)].width = width
    ws_roadmap.row_dimensions[1].height = 22
    ws_roadmap.freeze_panes = "A2"

    ACTIONS = {
        "Not Implemented":       "Develop and implement control from scratch; assign owner and target date; track via risk register.",
        "Partially Implemented": "Identify specific gaps in implementation; create remediation plan with milestones; schedule internal review.",
    }

    gaps = [r for r in data if r["status"] not in ("Fully Implemented", "Not Applicable")]
    gaps_sorted = sorted(gaps, key=lambda x: ({"Critical":0,"High":1,"Medium":2,"Low":3}.get(x["risk"], 4),
                                               -(x["score"] or 0)))

    for priority, r in enumerate(gaps_sorted, start=1):
        row_idx = priority + 1
        action  = ACTIONS.get(r["status"], "Review current implementation status.")
        row_vals = [priority, r["id"], r["name"], r["risk"],
                    r["status"], r["owner"], action]
        row_bg = RISK_COLOURS.get(r["risk"], COLOURS["white"])
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws_roadmap.cell(row=row_idx, column=col_idx, value=val)
            c.border    = _border()
            c.font      = _font(size=9)
            c.fill      = _fill(row_bg)
            c.alignment = _left() if col_idx in (3, 7) else _center()
        ws_roadmap.row_dimensions[row_idx].height = 28

    wb.save(output_path)
    return output_path


def build_html(data, org_name, output_path):
    scored = [r for r in data if r["score"] is not None]
    total  = len(scored)

    by_status = defaultdict(int)
    by_risk   = defaultdict(int)
    for r in scored:
        by_status[r["status"]] += 1
        by_risk[r["risk"]]     += 1

    compliance_pct = round(by_status["Fully Implemented"] / total * 100, 1) if total else 0

    css = """
    <style>
      body { background: #0d1117; color: #c9d1d9; font-family: Arial, sans-serif;
             font-size: 13px; padding: 24px; }
      h1   { color: #f0f6fc; font-size: 22px; margin-bottom: 4px; }
      h2   { color: #f0f6fc; font-size: 15px; border-bottom: 1px solid #30363d;
             padding-bottom: 8px; margin-bottom: 16px; }
      .section { background: #161b22; border: 1px solid #30363d; border-radius: 8px;
                 padding: 20px; margin-bottom: 24px; }
      .kpi-grid { display: grid; grid-template-columns: repeat(5, 1fr); gap: 14px;
                  margin-bottom: 24px; }
      .kpi-card { background: #161b22; border: 1px solid #30363d; border-radius: 8px;
                  padding: 16px; text-align: center; }
      .kpi-card .label { font-size: 11px; color: #8b949e; text-transform: uppercase;
                         margin-bottom: 8px; }
      .kpi-card .value { font-size: 28px; font-weight: 700; color: #f0f6fc; }
      table  { width: 100%; border-collapse: collapse; }
      th     { background: #21262d; color: #8b949e; font-size: 11px;
               text-transform: uppercase; padding: 8px 12px; text-align: left;
               border-bottom: 1px solid #30363d; }
      td     { padding: 8px 12px; border-bottom: 1px solid #30363d; vertical-align: top; }
      tr:hover { background: #21262d; }
      .badge { display: inline-block; padding: 2px 8px; border-radius: 12px;
               font-size: 11px; font-weight: 600; }
      .full    { background: #1a3d20; color: #56d364; }
      .partial { background: #3d2a00; color: #ffa94d; }
      .notimpl { background: #3d0000; color: #ff7b7b; }
      .na      { background: #2a2a2a; color: #8b949e; }
      .crit  { background: #3d1a1a; color: #ff7b7b; padding: 2px 8px;
               border-radius: 4px; font-size: 11px; font-weight: 700; }
      .high  { background: #3d2a00; color: #ffa94d; padding: 2px 8px;
               border-radius: 4px; font-size: 11px; font-weight: 700; }
      .med   { background: #3d3a00; color: #e3c76f; padding: 2px 8px;
               border-radius: 4px; font-size: 11px; font-weight: 700; }
      .low   { background: #1a3d1a; color: #56d364; padding: 2px 8px;
               border-radius: 4px; font-size: 11px; font-weight: 700; }
      .domain-row { background: #0f3460; color: #ffffff; font-weight: 700;
                    padding: 6px 12px; }
      .footer { text-align: center; color: #8b949e; font-size: 11px;
                margin-top: 32px; padding-top: 16px; border-top: 1px solid #30363d; }
    </style>
    """

    def status_badge(status):
        cls = {"Fully Implemented":     "badge full",
               "Partially Implemented": "badge partial",
               "Not Implemented":       "badge notimpl",
               "Not Applicable":        "badge na"}.get(status, "badge na")
        return f'<span class="{cls}">{status}</span>'

    def risk_badge(risk):
        cls = {"Critical": "crit", "High": "high",
               "Medium":   "med",  "Low":  "low"}.get(risk, "na")
        return f'<span class="{cls}">{risk}</span>'

    kpi_html = f"""
    <div class="kpi-grid">
      <div class="kpi-card"><div class="label">Compliance</div>
        <div class="value">{compliance_pct}%</div></div>
      <div class="kpi-card"><div class="label">Critical Gaps</div>
        <div class="value">{by_risk.get("Critical", 0)}</div></div>
      <div class="kpi-card"><div class="label">High Gaps</div>
        <div class="value">{by_risk.get("High", 0)}</div></div>
      <div class="kpi-card"><div class="label">Partial Controls</div>
        <div class="value">{by_status.get("Partially Implemented", 0)}</div></div>
      <div class="kpi-card"><div class="label">Fully Implemented</div>
        <div class="value">{by_status.get("Fully Implemented", 0)}</div></div>
    </div>
    """

    domain_data = defaultdict(lambda: {"total": 0, "full": 0, "partial": 0, "notimpl": 0})
    for r in scored:
        d = domain_data[r["domain"]]
        d["total"] += 1
        if r["status"] == "Fully Implemented":       d["full"]    += 1
        elif r["status"] == "Partially Implemented": d["partial"] += 1
        elif r["status"] == "Not Implemented":       d["notimpl"] += 1

    domain_rows = ""
    for domain, dd in sorted(domain_data.items()):
        pct = round(dd["full"] / dd["total"] * 100, 1) if dd["total"] else 0
        domain_rows += f"""
        <tr>
          <td><strong>{domain}</strong></td>
          <td style="text-align:center">{dd["total"]}</td>
          <td style="text-align:center;color:#56d364">{dd["full"]}</td>
          <td style="text-align:center;color:#ffa94d">{dd["partial"]}</td>
          <td style="text-align:center;color:#ff7b7b">{dd["notimpl"]}</td>
          <td style="text-align:center">{pct}%</td>
        </tr>"""

    domain_table = f"""
    <div class="section">
      <h2>Compliance by Domain</h2>
      <table>
        <thead>
          <tr>
            <th>Domain</th><th>Total</th><th>Fully Impl.</th>
            <th>Partial</th><th>Not Impl.</th><th>Compliance %</th>
          </tr>
        </thead>
        <tbody>{domain_rows}</tbody>
      </table>
    </div>
    """

    control_rows = ""
    prev_domain  = None
    for r in data:
        if r["domain"] != prev_domain:
            control_rows += f'<tr><td colspan="7" class="domain-row">{r["domain"]}</td></tr>'
            prev_domain = r["domain"]
        score_display = r["score"] if r["score"] is not None else "N/A"
        control_rows += f"""
        <tr>
          <td style="font-family:monospace">{r["id"]}</td>
          <td>{r["name"]}</td>
          <td>{status_badge(r["status"])}</td>
          <td style="text-align:center">{score_display}</td>
          <td>{risk_badge(r["risk"])}</td>
          <td>{r["owner"]}</td>
          <td style="color:#8b949e;font-size:12px">{r["notes"]}</td>
        </tr>"""

    control_table = f"""
    <div class="section">
      <h2>Full Control Register</h2>
      <table>
        <thead>
          <tr>
            <th>ID</th><th>Control Name</th><th>Status</th>
            <th>Score</th><th>Risk</th><th>Owner</th><th>Notes</th>
          </tr>
        </thead>
        <tbody>{control_rows}</tbody>
      </table>
    </div>
    """

    ACTIONS = {
        "Not Implemented":       "Develop and implement control from scratch; assign owner and target date; track via risk register.",
        "Partially Implemented": "Identify specific gaps in implementation; create remediation plan with milestones; schedule internal review.",
    }

    gaps = [r for r in data if r["status"] not in ("Fully Implemented", "Not Applicable")]
    gaps_sorted = sorted(gaps, key=lambda x: ({"Critical":0,"High":1,"Medium":2,"Low":3}.get(x["risk"], 4),
                                               -(x["score"] or 0)))

    road_rows = ""
    for priority, r in enumerate(gaps_sorted, start=1):
        action = ACTIONS.get(r["status"], "Review current implementation status.")
        road_rows += f"""
        <tr>
          <td style="text-align:center;font-weight:700">{priority}</td>
          <td style="font-family:monospace">{r["id"]}</td>
          <td>{r["name"]}</td>
          <td>{risk_badge(r["risk"])}</td>
          <td>{status_badge(r["status"])}</td>
          <td>{r["owner"]}</td>
          <td style="color:#8b949e;font-size:12px">{action}</td>
        </tr>"""

    roadmap_table = f"""
    <div class="section">
      <h2>Remediation Roadmap</h2>
      <table>
        <thead>
          <tr>
            <th>#</th><th>ID</th><th>Control</th><th>Risk</th>
            <th>Status</th><th>Owner</th><th>Recommended Action</th>
          </tr>
        </thead>
        <tbody>{road_rows}</tbody>
      </table>
    </div>
    """

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{org_name} — ISO 27001 Gap Analysis</title>
  {css}
</head>
<body>
  <div class="section">
    <h1>{org_name} — ISO 27001:2022 Annex A Control Gap Analysis</h1>
    <p style="color:#8b949e;font-size:12px">
      Assessment Date: {datetime.now().strftime("%d %B %Y")} &nbsp;|&nbsp;
      Framework: ISO/IEC 27001:2022 &nbsp;|&nbsp;
      Controls Assessed: {total}
    </p>
  </div>
  {kpi_html}
  {domain_table}
  {control_table}
  {roadmap_table}
  <div class="footer">
    Generated by GRC Control Gap Analyzer — {org_name} — {datetime.now().strftime("%d %B %Y")}
  </div>
</body>
</html>"""

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html)
    return output_path


def main():
    parser = argparse.ArgumentParser(description="ISO 27001:2022 Annex A Control Gap Analyzer")
    parser.add_argument("-i", "--input",  required=True,       help="Path to control inventory CSV")
    parser.add_argument("-o", "--output", default=".",         help="Output directory")
    parser.add_argument("-n", "--org",    default="Organization", help="Organisation name")
    args = parser.parse_args()

    os.makedirs(args.output, exist_ok=True)

    print(f"[*] Loading inventory: {args.input}")
    data = load_inventory(args.input)

    scored     = [r for r in data if r["score"] is not None]
    total      = len(scored)
    by_status  = defaultdict(int)
    by_risk    = defaultdict(int)
    for r in scored:
        by_status[r["status"]] += 1
        by_risk[r["risk"]]     += 1
    compliance_pct = round(by_status["Fully Implemented"] / total * 100, 1) if total else 0

    print(f"[*] Controls: {total} scored | Compliance: {compliance_pct}% | Critical: {by_risk.get('Critical',0)} | High: {by_risk.get('High',0)}")

    safe_org  = args.org.replace(" ", "_")
    xlsx_path = os.path.join(args.output, f"{safe_org}_Gap_Analysis.xlsx")
    html_path = os.path.join(args.output, f"{safe_org}_Gap_Analysis.html")

    print("[*] Generating Excel workbook...")
    build_excel(data, args.org, xlsx_path)
    print(f"    -> {xlsx_path}")

    print("[*] Generating HTML report...")
    build_html(data, args.org, html_path)
    print(f"    -> {html_path}")

    print("\n[+] Done.")


if __name__ == "__main__":
    main()
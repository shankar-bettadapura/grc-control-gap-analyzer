# GRC Control Gap Analyzer

**ISO 27001:2022 Annex A — Automated Control Gap Assessment, Risk Scoring, and Report Generation**

A Python command-line tool that ingests a control inventory CSV, maps it against all 93 ISO 27001:2022 Annex A controls, scores residual risk using a domain-weighted model, and produces two professional deliverables: a dark-themed HTML report with a gap heatmap and a colour-coded Excel workbook with an executive summary, full control register, and prioritised remediation roadmap.

---

## Features

- **Full ISO 27001:2022 Annex A coverage** — all 93 controls across four domains (Organizational, People, Physical, Technological), maintained as a structured Python module for easy updates
- **Domain-weighted risk scoring** — gap scores normalised to a 0-10 scale, with domain risk weights reflecting relative criticality (Organizational and Technological domains weighted higher given attack surface)
- **Four-tier risk classification** — Critical, High, Medium, and Low thresholds derived from gap score and domain weight
- **HTML report** — dark-themed, single-file output with KPI summary tiles, domain compliance progress bars, gap heatmap, full control register with status and risk badges, and a prioritised remediation roadmap
- **Excel workbook** — four worksheets: Executive Summary with KPI tiles and domain compliance table, full Control Register with conditional colour coding by status and risk, Gap Heatmap matrix, and Remediation Roadmap sorted by risk score
- **Simple CSV input** — lightweight interface requiring only control_id, status, owner, and notes columns; any control absent from the input CSV is automatically scored as Not Implemented

---

## Quick Start

### 1. Clone the repository

git clone https://github.com/shankar-bettadapura/grc-control-gap-analyzer.git
cd grc-control-gap-analyzer

### 2. Install dependencies

pip install openpyxl

### 3. Prepare your input CSV

The tool accepts a CSV with four columns:

| Column | Required | Description |
|---|---|---|
| control_id | Yes | ISO 27001 control ID (e.g. A.5.1, A.8.12) |
| status | Yes | One of: Fully Implemented, Partially Implemented, Not Implemented, Not Applicable |
| owner | Yes | Control owner name or role |
| notes | No | Implementation notes or gaps |

A sample inventory for a fictional fintech organisation is included as sample_input.csv.

### 4. Run the analyzer

python gap_analyzer.py -i sample_input.csv -o output/ -n "Your Organisation Name"

**Arguments:**

| Flag | Description |
|---|---|
| -i / --input | Path to control inventory CSV (required) |
| -o / --output | Output directory for reports (default: current directory) |
| -n / --org | Organisation name used in report headers |

### 5. Review outputs

The tool writes two files to the output directory:

output/
├── YourOrg_Gap_Analysis.html   # Open in any browser
└── YourOrg_Gap_Analysis.xlsx   # Open in Excel or LibreOffice Calc

---

## Sample Output

Running against the included sample_input.csv (NovaSphere Technologies — fictional fintech):

[*] Loading inventory: sample_input.csv
[*] Controls: 93 scored | Compliance: 50.5% | Critical: 8 | High: 32
[*] Generating Excel workbook...
    -> output/NovaSphere_Technologies_Gap_Analysis.xlsx
[*] Generating HTML report...
    -> output/NovaSphere_Technologies_Gap_Analysis.html

[+] Done.

---

## Risk Scoring Model

| Status | Gap Score |
|---|---|
| Fully Implemented | 0 |
| Partially Implemented | 1 |
| Not Implemented | 2 |
| Not Applicable | Excluded |

Domain weights reflect relative exploitability:

| Domain | Weight |
|---|---|
| A.5 Organizational | 3 |
| A.6 People | 2 |
| A.7 Physical | 2 |
| A.8 Technological | 3 |

Risk classification:

| Risk Level | Score Range |
|---|---|
| Critical | 7-10 |
| High | 5-6.9 |
| Medium | 3-4.9 |
| Low | 0-2.9 |

---

## Project Structure

grc-control-gap-analyzer/
├── gap_analyzer.py        # Core engine: scoring, Excel and HTML generation, CLI
├── iso27001_controls.py   # All 93 ISO 27001:2022 Annex A controls
├── sample_input.csv       # Fictional NovaSphere Technologies inventory
└── README.md

---

## Use Cases

This tool replicates the core deliverable of a GRC analyst engagement: ingesting a raw control inventory, systematically identifying and scoring gaps against a recognised framework, and producing artefacts suitable for both technical teams and executive stakeholders. Analysts can extend the tool by adding additional frameworks (NIST CSF, PCI-DSS, SOC 2) as control definition modules, or by connecting it to a GRC platform API to pull live inventory data rather than a static CSV.

---

## Author

**Shankar Bettadapura** — Cybersecurity and IT GRC professional, M.S. Cybersecurity Studies (AMU), CompTIA Security+, CISA/CRISC/ISO 42001 in progress.

LinkedIn: https://www.linkedin.com/in/shankar-bettadapura
Substack: https://shankarbettadapura.substack.com
GitHub: https://github.com/shankar-bettadapura

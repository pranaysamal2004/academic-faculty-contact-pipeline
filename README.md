# academic-faculty-contact-pipeline
Two-stage Python pipeline for discovering university department/lab directories and extracting structured STEM faculty, postdoc, research scholar, and PhD researcher contacts into multi-sheet Excel workbooks—with automatic JS WAF bypass via DrissionPage.
# Academic Faculty & Research Contact Pipeline

A two-stage, multi-tier Python data extraction pipeline that discovers university department, faculty, postdoc, and lab directories and extracts structured academic contacts (Professors, Associate/Assistant Professors, Lecturers, Postdoctoral Researchers, Research Scholars, and PhD Students) into formatted multi-sheet Excel (`.xlsx`) workbooks.

Built for large-scale, high-noise university portals—including sites protected by JavaScript WAF challenges (e.g., RuiSu) and dynamic JS-rendered rosters.

## Architecture & Workflow

```text
Input Excel (Tier1_Tracker)
        │
        ▼
Stage 1: stage1_discover_urls_v3.py
  ├── Pass 1: Parallel HTTP health-checks (requests, 15 threads)
  ├── Multi-tier link discovery (Primary Faculty + Postdoc/Lab/PhD subpages)
  └── Pass 2: DrissionPage Chrome solver (--retry-waf / --retry-failed)
        │
        ▼
Department_URL_Master.xlsx (verified URLs, Page Type, Status, Fetch Mode)
        │
        ▼
Stage 2: stage2_extract_contacts_v3.py
  ├── Pass 1: Parallel extraction across verified list & profile pages
  ├── 1-hop lab/group link crawling for Postdocs & PhD Students
  ├── Pass 2: Single-browser DrissionPage pass for WAF-protected URLs
  └── Bilingual role detection, email normalization & noise filtering
        │
        ▼
Extracted_Contacts_MultiTier.xlsx (All_Contacts, Summary + Department tabs)
```

## Key Features

- **2-Pass Hybrid Fetching:** Uses fast parallel `requests` threads for standard HTML portals and automatically routes WAF/JS-challenged or timed-out domains through a single headless-off `DrissionPage` Chrome instance (blocking images, fonts, and media while keeping JS active).
- **Multi-Tier Discovery:** Collects primary faculty rosters plus up to two secondary people directories per department (`Secondary People URLs`) covering postdoctoral researchers, research staff, labs, and PhD students.
- **Recovery Modes:** Supports `--retry-waf` and `--retry-failed` flags on Stage 1 to re-check only blocked, timed-out, or JS-rendered non-vocational pages in Chrome without re-running completed rows.
- **Anti-Noise & Accuracy Safeguards:**
  - Requires at least 3 personal emails (`MIN_EMAILS_FOR_TABLE = 3`) before classifying a page as a table so stray footer emails don't skip full faculty profile grids.
  - Skips outer wrapper containers (`div`/`article`) enclosing multiple distinct emails to prevent repeating one person's name across neighboring cards.
  - Strips administrative and CV-history noise (e.g., mailbox links, awards, past postdoc mentions, recruitment lines) and prioritizes current academic ranks before assigning `Postdoc` or `PhD Student`.
  - Decodes URL-encoded separators, removes embedded line breaks inside emails, splits concatenated dual emails, and filters generic office mailboxes and defunct/typo domains.
- **Automated Excel Reporting:** Exports styled `.xlsx` workbooks with live Excel formulas (`COUNTIF`, `SUM`, `IF`), conditional formatting, auto-filters, clickable `mailto:`/URL hyperlinks, `All_Contacts`, `Summary` (Department & Role Category breakdowns), and individual department tabs.

## Requirements

- Python 3.10+
- Google Chrome installed (required for Pass 2 `DrissionPage` browser recovery)

Install dependencies:

```bash
pip install -r requirements.txt
```

## Configuration

Update the file paths at the top of each script before running a batch:

**`stage1_discover_urls_v3.py`**
```python
INPUT_FILE = r"data/input_department_urls.xlsx"
INPUT_SHEET = "Tier1_Tracker"
MASTER_FILE = r"data/Department_URL_Master.xlsx"
```

**`stage2_extract_contacts_v3.py`**
```python
MASTER_FILE = r"data/Department_URL_Master.xlsx"
OUTPUT_FILE = r"data/Extracted_Contacts_MultiTier.xlsx"
```

## Usage

```bash
# 1. Discover and health-check department, faculty, postdoc, and lab URLs
python stage1_discover_urls_v3.py

# 2. (Optional) Recover WAF-blocked, timed-out, and JS-rendered pages in Chrome
python stage1_discover_urls_v3.py --retry-failed

# 3. Extract, classify, deduplicate, and export structured contacts
python stage2_extract_contacts_v3.py
```

## Output Schema

Every contact sheet (`All_Contacts` and per-department tabs) uses a consistent 8-column schema:

| Column | Description |
|---|---|
| `Name` | Cleaned person name |
| `Role Category` | `Faculty`, `Postdoc`, `Research Scholar`, or `PhD Student` |
| `Designation` | Standardized title (e.g., `Professor`, `Associate Professor`, `Postdoctoral Researcher`, `PhD Student`) |
| `Mail Id` | Validated, deduplicated email address |
| `Department` | Matched STEM department |
| `University` | Source university name |
| `Country` | Country label |
| `Source URL` | Exact profile or roster page URL |

## Data & Privacy Note

No scraped contact datasets or personal email files are included in this repository. All `.xlsx` and `.csv` outputs are excluded via `.gitignore`.

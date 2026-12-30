# Job Search Agent

An end-to-end, automated job search pipeline written in Python. It discovers fresh roles across direct company ATS APIs and major job portals, scores every posting against your skills and experience level, maintains a deduplicated Excel CRM/tracker, automatically discovers new company ATS boards over time, and generates tailored ATS-friendly resumes in both `.docx` and `.pdf` formats.

---

## Table of Contents

- [Architecture & Data Flow](#architecture--data-flow)
- [Key Features](#key-features)
- [Project Structure](#project-structure)
- [Module Deep Dive](#module-deep-dive)
  - [1. Direct ATS Career Scraper (`career_scraper.py`)](#1-direct-ats-career-scraper-career_scraperpy)
  - [2. Multi-Board Job Scraper (`jobspy_scraper.py`)](#2-multi-board-job-scraper-jobspy_scraperpy)
  - [3. Apify Multi-Actor Scraper (`apify_scraper.py`)](#3-apify-multi-actor-scraper-apify_scraperpy)
  - [4. YoE-Aware ATS Scoring Engine (`scoring.py`)](#4-yoe-aware-ats-scoring-engine-scoringpy)
  - [5. Excel Job Tracker CLI (`job_tracker.py`)](#5-excel-job-tracker-cli-job_trackerpy)
  - [6. Recruiting Company Sync & ATS Auto-Discovery (`sync_companies.py`)](#6-recruiting-company-sync--ats-auto-discovery-sync_companiespy)
  - [7. Tailored Resume Builder (`resume_builder.py`)](#7-tailored-resume-builder-resume_builderpy)
- [Configuration (`targets_config.json`)](#configuration-targets_configjson)
- [Excel Workbook Schema](#excel-workbook-schema)
- [Setup & Installation](#setup--installation)
- [Complete CLI Reference & Workflows](#complete-cli-reference--workflows)
- [Tailored Resume JSON Schema](#tailored-resume-json-schema)
- [Privacy & Security](#privacy--security)
- [License](#license)

---

## Architecture & Data Flow

The pipeline follows a modular **Scrape → Score → Track → Sync & Auto-Discover → Tailor** lifecycle, with a self-expanding feedback loop that discovers new company ATS boards from newly scraped URLs.

```mermaid
flowchart TB
    subgraph Inputs["Configuration & Local Inputs"]
        CFG["targets_config.json - Keywords & ATS board slugs"]
        ENV[".env - Optional APIFY_TOKEN"]
        MASTER["Master Resume - .pdf or .docx"]
    end

    subgraph Scrapers["Multi-Source Scraping Layer"]
        ATS["career_scraper.py - Greenhouse, Lever, Ashby, SmartRecruiters, Workday"]
        JSPY["jobspy_scraper.py - Naukri, Indeed, LinkedIn"]
        APFY["apify_scraper.py - LinkedIn, Indeed, Glassdoor"]
    end

    subgraph Scoring["Filtering & Scoring Layer"]
        SCORE["scoring.py - Title filter, Dream boost, Skill overlap & YoE alignment"]
    end

    subgraph Storage["Tracking & Feedback Loop"]
        TRKCLI["job_tracker.py - URL sanitizer, dedup & lock-safe save"]
        XLSX[("Excel Job Tracker - Profile, Dream list, Jobs, Internships, People, Messages, Recruiting Companies")]
        SYNC["sync_companies.py - Company tracker & ATS URL auto-discovery"]
    end

    subgraph Tailoring["Application Generation"]
        RBUILD["resume_builder.py - extract-master & generate"]
        OUT["Applications/Job_ID_Company_Role/ - .docx, .pdf & tailoring_summary.md"]
    end

    CFG --> ATS
    CFG --> JSPY
    CFG --> APFY
    ENV -.-> APFY
    XLSX -->|"Profile & Dream list"| APFY
    XLSX -->|"Dream list"| JSPY

    ATS --> SCORE
    JSPY --> SCORE
    APFY --> SCORE

    SCORE -->|"Scored JSON"| TRKCLI
    TRKCLI -->|"Deduplicated rows"| XLSX
    XLSX --> SYNC
    SYNC -->|"Updates Dream list & Recruiting Companies"| XLSX
    SYNC -.->|"Appends newly discovered ATS board slugs"| CFG

    MASTER --> RBUILD
    XLSX -->|"Top Jobs & JDs"| RBUILD
    RBUILD --> OUT
```

---

## Key Features

- **Zero-Credit Direct ATS Scraping:** Queries public JSON APIs for **Greenhouse**, **Lever**, **Ashby**, **SmartRecruiters**, and **Workday** concurrently (`ThreadPoolExecutor`, 8 workers) with no API keys or scraping credits required.
- **Multi-Board Portal Scraping:** Aggregates postings from **Naukri**, **Indeed**, and **LinkedIn** via `python-jobspy`, plus optional **Apify** actor integration for **LinkedIn**, **Indeed**, and **Glassdoor**.
- **YoE-Aware ATS Scoring:** Evaluates every job on a `1.0–9.8` scale using skill overlap, healthcare/domain relevance, dream-company prioritization, and automatic years-of-experience extraction from job descriptions.
- **Self-Expanding ATS Radar:** `sync_companies.py` inspects every scraped job URL and automatically adds newly encountered Greenhouse, Lever, Ashby, and SmartRecruiters company slugs to `targets_config.json`.
- **Excel-Lock-Safe CRM Tracker:** Deduplicates URLs (preserving critical job ID query params while stripping tracking/UTM noise) and handles `PermissionError` gracefully—if Excel has your workbook open, updates save to a timestamped pending copy in `Applications/` instead of failing.
- **Dual-Format ATS Resume Generation:** Reads your local master resume (`.pdf`/`.docx`) and builds clean, single-column tailored `.docx` and `.pdf` resumes along with a Markdown change summary.

---

## Project Structure

```text
job-search-agent/
├── scripts/
│   ├── apify_scraper.py      # Parallel Apify scraper (LinkedIn, Indeed, Glassdoor)
│   ├── career_scraper.py     # Parallel direct ATS API scraper (5 ATS platforms)
│   ├── jobspy_scraper.py     # Multi-board India job scraper via python-jobspy
│   ├── job_tracker.py        # Excel workbook CLI (jobs, internships, people, messages)
│   ├── resume_builder.py     # Master resume extractor & tailored DOCX/PDF generator
│   ├── scoring.py            # Shared title filter, YoE parser & ATS scoring engine
│   ├── sync_companies.py     # Recruiting companies aggregator & ATS board auto-discovery
│   └── targets_config.json   # Keywords, locations, exclusions & monitored ATS boards
├── .env.example              # Environment variable template (APIFY_TOKEN)
├── .gitignore                # Protects secrets, venv, personal resumes & tracker outputs
├── LICENSE                   # MIT License
├── requirements.txt          # Python dependencies
└── README.md
```

---

## Module Deep Dive

### 1. Direct ATS Career Scraper (`career_scraper.py`)

Scrapes company career portals directly using their public JSON endpoints (standard library `urllib` + `ThreadPoolExecutor` with 8 workers):

| ATS Platform | Endpoint Pattern | Timestamp / Freshness Handling |
| :--- | :--- | :--- |
| **Greenhouse** | `boards-api.greenhouse.io/v1/boards/{slug}/jobs?content=true` | `first_published` / `updated_at` ISO timestamp → `age_hours` |
| **Lever** | `api.lever.co/v0/postings/{slug}?mode=json` | Epoch ms (`createdAt`) → `age_hours` |
| **Ashby** | `api.ashbyhq.com/posting-api/job-board/{slug}` | `publishedAt` ISO timestamp → `age_hours` |
| **SmartRecruiters** | `api.smartrecruiters.com/v1/companies/{slug}/postings?limit=50&country=in` | `releasedDate` ISO timestamp → `age_hours` |
| **Workday** | Tenant CXS POST endpoint (`searchText`, `limit=20`) | Parses relative text (`Today`, `Yesterday`, `N+ days ago`) → `age_hours` |

- Strips HTML from descriptions, checks location & title filters from `targets_config.json`, optionally enforces `--max-age-hours`, scores each role, and sorts newest-first (then highest score).

---

### 2. Multi-Board Job Scraper (`jobspy_scraper.py`)

Wraps [`python-jobspy`](https://github.com/speedyapply/JobSpy) to scrape **Naukri**, **Indeed** (`country_indeed="India"`), and **LinkedIn** across configurable search queries and locations:

- Loads your `Dream list` companies from the Excel tracker via `scoring.load_dream_companies()`.
- Filters titles against `title_exclude_keywords` and `role_include_keywords`.
- Deduplicates postings by normalized URL (ignoring query strings) and sorts newest-first, then highest score.

---

### 3. Apify Multi-Actor Scraper (`apify_scraper.py`)

Runs up to three Apify actors in parallel (`ThreadPoolExecutor`, 3 workers) using inputs read directly from the Excel tracker's `Profile` and `Dream list` tabs:

| Source | Apify Actor | Key Behavior |
| :--- | :--- | :--- |
| **LinkedIn** | `curious_coder/linkedin-jobs-scraper` | Searches India roles sorted newest-first (`sortBy=DD`) with lookback `f_TPR` |
| **Indeed** | `valig/indeed-jobs-scraper` | Queries India postings (`sort_by=newest`); automatically sets `level=entry_level` if `yoe < 3` |
| **Glassdoor** | `valig/glassdoor-jobs-scraper` | Searches India roles with `daysOld` and `sortBy=date_desc` |

- If `APIFY_TOKEN` is not set in `.env` or environment variables, the script exits cleanly with `"status": "skipped"` rather than failing the pipeline.
- Normalizes heterogeneous actor payloads into a single unified job schema and preserves query parameters on Indeed links (where `jk=` identifies the job).

---

### 4. YoE-Aware ATS Scoring Engine (`scoring.py`)

Every scraper delegates filtering and scoring to `scoring.py` so rankings are consistent across sources.

```mermaid
flowchart LR
    A["Job Title & JD"] --> B{"Title Matches? (Exclude senior if YoE < 3)"}
    B -->|No| DROP["Skip Posting"]
    B -->|Yes| C["Base Score: 5.0"]
    C --> D["Dream Company: +1.0"]
    D --> E["Skill Matches: +0.38 each (max +3.0)"]
    E --> F["Domain Signals (Clinical/Pharma/RWE): +0.8"]
    F --> G{"Candidate YoE < 2? Parse JD Years"}
    G -->|"Entry signal & <= 2 yrs"| H1["+0.8"]
    G -->|"3-4+ yrs required"| H2["-1.0 + Gap Note"]
    G -->|"5+ yrs required"| H3["-2.0 + Stretch Gap"]
    G -->|"Otherwise"| H4["+0.0"]
    H1 & H2 & H3 & H4 --> I["Clamp 1.0 to 9.8 -> Score, Fit & Gaps"]
```

- **Title Filtering (`title_matches`):** Excludes senior/leadership titles (`senior`, `sr.`, `lead`, `principal`, `staff`, `manager`, `director`, `vp`, `head of`, `architect`, `iii`, `iv`) when `yoe < 3`, and requires role-relevant title hints.
- **Required Years Parser (`detect_required_years`):** Extracts minimum experience requirements (`0–20` years) from job descriptions via regex.
- **Transferable Skill Gap Detection:** Automatically notes transferable tools in `Gaps` (e.g., Snowflake → transferable from Redshift; Looker → transferable from Power BI).

---

### 5. Excel Job Tracker CLI (`job_tracker.py`)

A command-line interface over `openpyxl` for managing your job search CRM workbook:

- **Smart URL Deduplication:** Strips tracking/UTM query parameters while retaining job-identifying keys (`jk`, `jobid`, `job_id`, `gh_jid`, `career_job_req_id`, `company`).
- **Excel File-Lock Protection:** If Microsoft Excel has the workbook open (`PermissionError`), writes changes to `Applications/Prashant_Job_Tracker_pending_<YYYYMMDD_HHMMSS>.xlsx` and prints a warning instead of losing data.
- **Cell-Length Safety:** Caps stored job descriptions at `45,000` characters to stay safely within Excel's limits.
- **Subcommands:** `read-profile`, `add-jobs`, `add-internships`, `add-people`, `add-messages`, `update-job-notes`, and `list-jobs`.

---

### 6. Recruiting Company Sync & ATS Auto-Discovery (`sync_companies.py`)

Maintains company-level hiring visibility and grows your direct-ATS radar automatically:

1. Aggregates all tracked postings across both `Jobs` and `Internships` sheets.
2. Updates the `Last Radar check` column on the `Dream list` sheet (e.g., `2026-12-30 (2 active)` or `2026-12-30 (checked)`).
3. Rebuilds the `Recruiting Companies` tab sorted by **Dream List first → Active Role Count → Most Recent Date**.
4. Scans all tracked job URLs with regex patterns for **Greenhouse**, **Lever**, **Ashby**, and **SmartRecruiters** boards. Any new company slug not already in `targets_config.json` is appended automatically under `"Auto-discovered Recruiting"`.

---

### 7. Tailored Resume Builder (`resume_builder.py`)

Automates master resume inspection and tailored document generation:

- **`extract-master`:** Auto-discovers your local master resume (`.pdf` or `.docx`) in the project root and extracts clean text (including paragraphs and tables in `.docx`).
- **`generate`:** Takes a structured JSON file and outputs a dedicated folder under `Applications/Job_<id>_<Company>_<Role>/` containing:
  1. `<Candidate>_<Company>_<Role>.docx` — Clean single-column ATS-friendly Word resume (`python-docx`).
  2. `<Candidate>_<Company>_<Role>.pdf` — Matching PDF resume (`fpdf2`) with Unicode-to-Latin-1 sanitization (`–`, `—`, smart quotes, bullets, `₹` → `INR `).
  3. `tailoring_summary.md` — Audit log of exact customizations made for that role.

---

## Configuration (`targets_config.json`)

Edit `scripts/targets_config.json` to customize your job search targeting:

| Key | Purpose |
| :--- | :--- |
| `location_keywords` | Allowed location substrings for ATS filtering (e.g., `india`, `bengaluru`, `gurugram`, `remote`, `apac`) |
| `role_include_keywords` | Positive title keywords (e.g., `data analyst`, `analytics engineer`, `clinical data`, `rwe`) |
| `title_exclude_keywords` | Seniority keywords excluded for early-career candidates (`senior`, `lead`, `manager`, `director`, etc.) |
| `skill_keywords` | Skills checked against title + JD to compute the ATS match score (`sql`, `python`, `aws`, `dbt`, `power bi`, etc.) |
| `greenhouse_boards` | List of `{ "company", "slug", "category" }` objects for Greenhouse |
| `lever_boards` | List of `{ "company", "slug", "category" }` objects for Lever |
| `ashby_boards` | List of `{ "company", "slug", "category" }` objects for Ashby |
| `smartrecruiters_boards` | List of `{ "company", "slug", "category" }` objects for SmartRecruiters |
| `workday_boards` | List of `{ "company", "url", "site_base", "search_text", "category" }` objects for Workday |

---

## Excel Workbook Schema

By default, tracker scripts look for `Prashant_Job_Tracker.xlsx` in the repository root (overridable via `--tracker path/to/tracker.xlsx`).

| Sheet Name | Creation | Columns |
| :--- | :--- | :--- |
| **Profile** | User-created | Key-value pairs in Col A / Col B: `Target roles (up to 3)`, `Locations`, `Years of experience`, `Top skills (up to 8)` |
| **Dream list** | User-created | `Company`, `Why I want it`, `Team I'd join`, `Priority`, `Last Radar check` |
| **Jobs** | User-created | `ID`, `Date found`, `Company`, `Role`, `Link`, `Source`, `Score`, `Why it fits`, `Gaps`, `Status`, `Notes`, `Job description` *(auto-added if missing)* |
| **People** | User-created | `Company`, `Name`, `Role`, `Type`, `LinkedIn URL`, `Latest post or talk`, `Post link`, `Found by`, `Date found`, `Stage` |
| **Messages** | User-created | `Date`, `Person`, `Company`, `For`, `Channel`, `Message`, `Sent?`, `Reply?` |
| **Internships** | Auto-created | `ID`, `Date found`, `Company`, `Role`, `Location`, `Stipend / Type`, `Link`, `Source`, `Score`, `Why it fits`, `Gaps`, `Status`, `Applied date`, `Notes`, `Job description` |
| **Recruiting Companies** | Auto-created | `Company`, `Active Roles`, `Latest Role`, `Source`, `Last Seen Recruiting`, `Top Link`, `Dream List?` |

---

## Setup & Installation

### Prerequisites
- Python **3.10+** (tested on Python 3.12)

### 1. Clone the repository & create a virtual environment

```powershell
git clone https://github.com/PrashantDes/job-search-agent.git
cd job-search-agent
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

*(On macOS/Linux, activate with `source .venv/bin/activate`.)*

### 2. Configure environment variables (optional)

Only required if you want to run `apify_scraper.py`:

```powershell
Copy-Item .env.example .env
# Edit .env and set APIFY_TOKEN=your_apify_api_token
```

---

## Complete CLI Reference & Workflows

### Daily Job Discovery Pipeline

```powershell
# 1. Scrape direct ATS career boards (zero credits, last 72 hours)
python scripts/career_scraper.py --max-age-hours 72 --output Applications/latest_ats.json

# 2. Scrape Naukri, Indeed, and LinkedIn via JobSpy (last 48 hours)
python scripts/jobspy_scraper.py `
  --sites naukri indeed linkedin `
  --queries "Clinical Data Analyst" "Analytics Engineer" "Junior Data Engineer" `
  --locations "India" `
  --hours-old 48 `
  --results-wanted 15 `
  --output Applications/latest_jobspy.json

# 3. (Optional) Scrape LinkedIn, Indeed, and Glassdoor via Apify
python scripts/apify_scraper.py `
  --actors linkedin indeed glassdoor `
  --days 3 `
  --limit 15 `
  --output Applications/latest_apify.json

# 4. Ingest deduplicated jobs into the Excel tracker
python scripts/job_tracker.py add-jobs --input Applications/latest_ats.json
python scripts/job_tracker.py add-jobs --input Applications/latest_jobspy.json
python scripts/job_tracker.py add-jobs --input Applications/latest_apify.json

# 5. Update Recruiting Companies sheet, Dream list check dates & auto-discover new ATS boards
python scripts/sync_companies.py
```

### Tracker Inspection & CRM Commands

```powershell
# Export profile, dream companies, and existing links as JSON
python scripts/job_tracker.py read-profile

# List top 10 new roles ranked by score
python scripts/job_tracker.py list-jobs --status New --top 10

# Add internships, networking contacts, or outreach message drafts
python scripts/job_tracker.py add-internships --input Applications/latest_internships.json
python scripts/job_tracker.py add-people --input Applications/people.json
python scripts/job_tracker.py add-messages --input Applications/messages.json

# Append a note to a specific job row by ID
python scripts/job_tracker.py update-job-notes --job-id 1 --note "Tailored resume generated; applied via referral"
```

### Resume Extraction & Tailoring

```powershell
# Extract text from your master resume in the workspace root
python scripts/resume_builder.py extract-master

# Generate tailored DOCX, PDF, and tailoring_summary.md
python scripts/resume_builder.py generate --input Applications/tailored_job_1.json
```

---

## Tailored Resume JSON Schema

`resume_builder.py generate --input <file.json>` expects a JSON payload structured as follows:

```json
{
  "job_id": 1,
  "company": "Acme Health",
  "role": "Data Analyst",
  "name": "Your Name",
  "headline": "Data Analyst | SQL • Python • AWS • Power BI",
  "contact_items": [
    "City, Country",
    "you@example.com",
    "linkedin.com/in/yourprofile",
    "github.com/yourusername"
  ],
  "summary": "Concise 2-3 sentence summary tailored to the target job description.",
  "skills": [
    { "category": "Data & Cloud", "items": "SQL, Python, Pandas, AWS (S3, Glue, Redshift, Athena)" },
    { "category": "BI & Modeling", "items": "Power BI, DAX, dbt, Star Schema, ETL/ELT" }
  ],
  "experience": [
    {
      "role": "Data Analyst Intern",
      "company": "Example Corp",
      "dates": "Jan 2026 - Present",
      "bullets": [
        "Built automated SQL/Python ETL pipelines reducing weekly reporting time by 60%."
      ]
    }
  ],
  "projects": [
    {
      "name": "Job Search Agent",
      "tech": "Python, OpenPyXL, ATS APIs, JobSpy",
      "bullets": [
        "Engineered a multi-source scraping and ATS scoring pipeline across 5+ career platforms."
      ]
    }
  ],
  "education": [
    {
      "degree": "B.Tech / B.Sc in Data Science",
      "institution": "Your University",
      "details": "2022 - 2026"
    }
  ],
  "certifications": [
    "AWS Certified Data Engineer - Associate"
  ],
  "tailoring_notes": [
    "Highlighted clinical data modeling and SQL/Python ETL keywords from the JD.",
    "Reordered skills section to prioritize Redshift and Power BI."
  ]
}
```

---

## Privacy & Security

- **No hardcoded credentials:** `APIFY_TOKEN` is loaded exclusively from environment variables or a git-ignored `.env` file.
- **Personal data excluded:** `.gitignore` automatically ignores `.env`, `.venv/`, `Applications/`, all `*.xlsx` tracker workbooks, and personal `*Resume*`/`*CV*` `.pdf` and `.docx` files so private contact details and application history are never committed.

---

## License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.

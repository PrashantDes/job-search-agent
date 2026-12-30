# Job Search Agent

An automated, multi-source job search pipeline built in Python. It scrapes fresh job openings from direct company ATS boards and major job portals, scores each role against your target skills and experience level, tracks applications and recruiting companies in an Excel workbook, and generates ATS-friendly tailored resumes (`.docx` + `.pdf`).

## Features

- **Direct ATS Career Scraper (`scripts/career_scraper.py`)** — Zero-credit parallel scraping of public ATS APIs: **Greenhouse**, **Lever**, **Ashby**, **SmartRecruiters**, and **Workday**.
- **Multi-Board Job Scraper (`scripts/jobspy_scraper.py`)** — Scrapes **Naukri**, **Indeed**, and **LinkedIn** using `python-jobspy`, sorted newest-first with URL deduplication.
- **Apify Multi-Actor Scraper (`scripts/apify_scraper.py`)** — Optional parallel scraping of LinkedIn, Indeed, and Glassdoor via Apify actors.
- **YoE-Aware ATS Scoring (`scripts/scoring.py`)** — Scores jobs (`1.0–9.8`) using keyword overlap, domain alignment, dream-company boosts, and required years-of-experience detection with gap explanations.
- **Excel Job Tracker CLI (`scripts/job_tracker.py`)** — Reads your profile/dream list and safely appends deduplicated jobs, internships, networking contacts, and outreach drafts (with automatic fallback saves if Excel has the file locked).
- **Recruiting Company Sync & ATS Auto-Discovery (`scripts/sync_companies.py`)** — Aggregates actively hiring companies into a `Recruiting Companies` sheet and automatically discovers new Greenhouse, Lever, Ashby, and SmartRecruiters board slugs from scraped URLs.
- **Tailored Resume Builder (`scripts/resume_builder.py`)** — Extracts text from a local master resume (`.pdf` or `.docx`) and generates clean, ATS-friendly tailored `.docx` and `.pdf` resumes along with a Markdown tailoring summary.

## Project Structure

```text
job-search-agent/
├── scripts/
│   ├── apify_scraper.py      # Apify LinkedIn / Indeed / Glassdoor scraper
│   ├── career_scraper.py     # Direct ATS API scraper (Greenhouse, Lever, Ashby, SmartRecruiters, Workday)
│   ├── jobspy_scraper.py     # python-jobspy scraper (Naukri, Indeed, LinkedIn)
│   ├── job_tracker.py        # CLI to read/update the Excel job tracker
│   ├── resume_builder.py     # Master resume reader & tailored DOCX/PDF generator
│   ├── scoring.py            # Shared title filtering, dream-company matching & ATS scoring
│   ├── sync_companies.py     # Recruiting companies tracker & ATS board auto-discovery
│   └── targets_config.json   # Target locations, role/skill keywords, and ATS board slugs
├── .env.example              # Template for environment variables
├── .gitignore                # Excludes .env, .venv, personal resumes, trackers & outputs
├── requirements.txt          # Python dependencies
└── README.md
```

## Setup

### 1. Create and activate a virtual environment

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. Configure environment variables (optional)

Only needed if you use `apify_scraper.py`:

```powershell
Copy-Item .env.example .env
# Edit .env and add your APIFY_TOKEN
```

### 3. Configure targets & tracker workbook

- Customize `scripts/targets_config.json` with your target locations, role keywords, skill keywords, and company ATS board slugs.
- Create your Excel tracker workbook (default: `Prashant_Job_Tracker.xlsx`, or pass `--tracker path/to/tracker.xlsx`) with tabs: `Profile`, `Dream list`, `Jobs`, `People`, and `Messages` (`Internships` and `Recruiting Companies` are created automatically).

## Usage

### Scrape direct ATS career boards (no API key required)

```powershell
python scripts/career_scraper.py --max-age-hours 72 --output Applications/latest_ats.json
```

### Scrape Naukri, Indeed, and LinkedIn via JobSpy

```powershell
python scripts/jobspy_scraper.py --queries "Data Analyst" "Analytics Engineer" --hours-old 48 --output Applications/latest_jobspy.json
```

### Scrape via Apify (requires `APIFY_TOKEN` in `.env`)

```powershell
python scripts/apify_scraper.py --days 3 --limit 15 --output Applications/latest_apify.json
```

### Add scraped jobs to the Excel tracker & sync recruiting companies

```powershell
python scripts/job_tracker.py add-jobs --input Applications/latest_ats.json
python scripts/sync_companies.py
```

### List top-scoring jobs from the tracker

```powershell
python scripts/job_tracker.py list-jobs --status New --top 10
```

### Generate a tailored resume (DOCX + PDF)

```powershell
python scripts/resume_builder.py extract-master
python scripts/resume_builder.py generate --input path/to/tailored_resume.json
```

## Privacy

Personal files (`.env`, master resumes, Excel trackers, and generated application folders in `Applications/`) are excluded via `.gitignore` so you can safely publish the codebase without exposing sensitive information.

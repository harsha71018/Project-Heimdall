# 🛡️ Project Heimdall v1.5.1

![Python 3.10-3.13](https://img.shields.io/badge/Python-3.10%E2%80%933.13-blue?logo=python&logoColor=white)
[![Tests](https://github.com/harsha71018/Project-Heimdall/actions/workflows/tests.yml/badge.svg)](https://github.com/harsha71018/Project-Heimdall/actions/workflows/tests.yml)
![Platforms](https://img.shields.io/badge/Platforms-LinkedIn%20%7C%20Naukri%20%7C%20Employer%20boards-0A66C2)

Heimdall finds entry-level jobs and builds an Excel shortlist with links to the original postings. Track applications and notes across searches. The shared configuration targets four roles in Hyderabad, with a **24-hour LinkedIn window** and a **48-hour Naukri window**.

**[What's new in v1.5.1](CHANGELOG.md#151---2026-12-28)** — Heimdall checks that Naukri returned the intended posting, pauses LinkedIn queries after rate limits, and records which AI model replied. Private profiles, 14 optional employer boards and per-posting CSV audits remain available.

After installing dependencies, check your version and preview the active settings offline.

```bash
python main.py --version
python main.py --dry-run
```

On Windows, use `run.bat --version` or `run.bat --dry-run`. Neither command searches for jobs or updates your tracker.

---

## 📑 Table of Contents
- [⚠️ Default Profile Notice](#-default-profile-notice-customization-first-steps)
- [🌐 Sources and API keys](#-sources-and-api-keys)
- [How It Works](#-how-it-works)
- [Quick Start Guide (Windows, macOS, Linux)](#-quick-start-guide-for-you-or-a-friend)
- [How to Customize for Your Own Role & City](#-how-to-customize-for-your-own-role--city)
- [Scraping Modes & Credit Budgeting](#-scraping-modes--credit-budgeting)
- [Understanding the Excel Tracker](#-understanding-the-excel-tracker)
- [Automating Daily Sweeps (Windows Task Scheduler & macOS Cron)](#-automating-daily-sweeps-windows-task-scheduler--macos-cron)
- [Architecture & Tech Stack](#-architecture--file-reference)
- [How to Share This Tool with Friends](#-how-to-share-this-tool-with-friends)
- [Testing & Production Verification](#-testing--production-verification)
- [Troubleshooting](#-troubleshooting)

---

## ⚠️ Default Profile Notice (Customization First-Steps)

> [!IMPORTANT]
> **Out-of-the-Box Configuration:**
> This repository ships pre-configured with the author's target job search profile:
> * **Roles:** Data Analyst, Data Annotator, SQL Developer, Power BI Developer
> * **Location:** Hyderabad, India (with Remote support)
> * **Experience Level:** 0–2 Years of Experience (Entry-Level / Fresher)
> * **Tracked Skills:** SQL, Power BI, Python, Excel, Tableau, DAX
>
> To use your own roles or skills, create a [private profile](#private-search-profiles) and keep `config.yaml` as the shared default.

---

## 🌐 Sources and API keys

LinkedIn works without API keys. Add keys for Naukri search and optional AI filtering. Provider limits and model availability can change.

| Platform | Engine | Cost & API Key Requirement | Included In |
| :--- | :--- | :--- | :--- |
| **LinkedIn** | JobSpy | No API key required | All search modes except `--portals-only` |
| **Direct employers** | Greenhouse, Lever, Ashby, SmartRecruiters | Public posting APIs, no Firecrawl credits | Optional via `--portals` or `--portals-only` |
| **Naukri.com** | Firecrawl Search and Scrape v2 | Uses Firecrawl credits when configured | `frugal` (snippets), `balanced`, `exhaustive`, `deep` |
| **AI filtering** | OpenRouter | Optional key. Uses the configured primary model and fallback. | All modes when enabled |

> [!NOTE]
> Indeed is disabled in the shared configuration. The default JobSpy source is LinkedIn.

> [!NOTE]
> **Enterprise ATS Direct Links:** Direct application links (Workday, Greenhouse, Lever, Taleo, etc.) are recognized and validated when surfaced by JobSpy through aggregator listings; Firecrawl itself targets Naukri listings.

> [!TIP]
> **Zero-Cost Operation without API Key:**
> If you don't provide API keys in `.env`, Project Heimdall runs cleanly on **LinkedIn** via JobSpy with **zero cost, zero tokens, and zero API keys needed**.

---

## 🧠 How It Works

```mermaid
flowchart TD
    A["User launches run.bat / Task Scheduler"] --> B{"Choose Mode<br/>(Frugal / Balanced / Exhaustive / Deep)"}
    B --> C["Local JobSpy Engine<br/>(LinkedIn & Direct Corporate ATS Portals)"]
    B --> D["Firecrawl Search v2 Engine<br/>(Naukri.com Listings)"]
    B --> P["Optional direct employer feeds"]
    P --> F
    C --> F["Tier-1 Gate: Stale Dates, Seniority & Off-Domain Pruning"]
    D --> F
    F --> H["Tier-1 Gate: Closed-Job Pre-Filter"]
    H --> G["Tier-1 Gate: Experience requirements and verified fresher eligibility"]
    G --> J["Freshness Engine (seen_jobs.json)"]
    J --> E["Native Job Identity & Cross-Platform Deduplication"]
    E --> I["Tier-2 Gate: AI Semantic Decision Gatekeeper"]
    I --> K["Excel Dashboard Generator<br/>(Leads, Applications, Funnel Audit)"]
    K --> L["Dual Output & Persistent Memory<br/>(Tracker_Latest.xlsx + leads/ + applications.json)"]
    L --> M["Analytics Logger<br/>(run_log.csv)"]
```

1. **Job sources**:
   - **Direct employers (optional)**: Fetch each selected catalogue once per run and match the active profile locally. Fetch additional descriptions only for relevant postings.
   - **JobSpy (Free, Local)**: Queries LinkedIn directly with full description fetching for accurate skill matching, discovering direct corporate ATS application links (Workday, Greenhouse, Taleo) for free.
   - **Naukri via Firecrawl** combines quoted and unquoted searches. Page requests are shared by native posting ID across titles and queries. The parser separates requirements from employer history and related jobs. A remote or freelance clue can trigger a page check when the listed office is elsewhere. The posting must confirm remote work without a conflicting location requirement. Missing city evidence appears as "Location unconfirmed".
   - Ordinary matches get page checks first. Up to two additional candidates per run can use remaining slots within the existing per-role limits. Set `firecrawl.verification_limit` to `0` to disable those extra checks. Frugal mode reads only snippets. If verification fails, the original restrictions remain in force.
2. **Two-Tier Quality Gating**:
   - **Tier-1 Deterministic Engine**:
     - Collects all detected mandatory experience requirements from description bodies and Naukri URL slugs (`-1-to-2-years-`). Preferred experience is excluded from the mandatory ceiling; a low URL range cannot override a higher explicit description requirement. Relevant excerpts reach the AI even when they occur after the first 400 description characters.
     - Detects and drops senior listings (`Senior`, `Sr.`, `Lead`, `Manager`, `Architect`, `Principal`, `Director`).
     - Prunes off-domain noise (`Receptionist`, `Voice Process`, `Telecaller`, `Customer Service`, `SME`, `Engineer II/III`).
     - The default upper limit is three years. A Naukri range starting at zero and ending at four or five years can qualify when the posting explicitly welcomes freshers. Mandatory experience requirements still apply. Ranges such as 2–5 and 0–7 remain excluded with the default settings.
     - **Closed-Job Pre-Filter**: Automatically drops postings where the description shows `"No longer accepting applications"` or `"Job has expired"`.
   - **Tier-2 AI Semantic Decision Gatekeeper**:
     - Evaluates candidates in a single batch via OpenRouter's free tier (`openrouter/free`).
     - Classifies genuine entry-level suitability (0–2 YOE) and domain relevance, rating fit from 1–10. Fails open gracefully if offline or no key is present.
3. **Freshness Tracking**:
   - Remembers previously seen jobs in `seen_jobs.json` with a 45-day rolling retention window.
   - New listings are highlighted as **`🟢 NEW`** (Bold Green).
   - Repeated listings from earlier runs are tagged as **`⚪ SEEN`** (Slate Gray).
   - New leads appear first. LinkedIn and employer feeds default to 24 hours. Naukri defaults to 48 hours, using a calendar date range for discovery. An explicit age in a freshly fetched Naukri header takes precedence over the date encoded in the job ID. Without that age, Heimdall includes the cutoff date. Day-level dates are approximate. An unreadable date is flagged for review.
4. **Excel output and application history**:
   - Clickable native **"Apply Now"** buttons jump straight to the application page.
   - Application Status dropdowns with 10 options: `Not Applied`, `Applied`, `Referral Requested`, `Screening Call`, `Interviewing`, `Assessment`, `Rejected`, `Offer Received`, **`Ignored`** (slate-gray), and **`Not Accepting Applications`** (crimson).
   - **Persistent Memory**: Status and notes sync independently. Only conflicting edits to the same field use workbook modification time; previously consumed edits are not replayed when another field changes. Legacy unstamped workbooks retain their existing precedence rules.
   - **Stable Job Identity**: LinkedIn, Naukri, and Indeed URL variants share a native job ID while Apply Now keeps the original link. Existing ledger keys migrate automatically, with byte-preserving `.identity-*.bak` backups. Colliding application records remain recoverable in `_identity_conflicts`; field timestamps select the active values. Backups contain personal tracking data and remain gitignored.
   - **Run Ownership**: The operating system holds the run lock until exit, even beyond 30 minutes, and releases it after a crash. `heimdall.lock` normally remains on disk; its presence alone does not mean a run is active. An inaccessible lock blocks the run with exit code 2.
   - **Dual Output**: Generates both a timestamped archive in `leads/` (e.g. `leads/Job_Leads_2026-10-14_011000.xlsx`) and the stable desktop anchor `Tracker_Latest.xlsx`.
   - **Manual Review** appears when a posting has missing details or conflicting requirements. Check the original link before applying.
   - **Applied & In Progress**: Permanent Kanban board tracking active applications across all past and future runs. Postings marked as `Ignored` or `Not Accepting Applications` are automatically excluded to keep your active pipeline clean.
   - **Run Summary**: Full audit table displaying raw candidates, filter drops (including closed postings), and credit consumption.
   - **Posting audit** — Each run with candidates saves a CSV in `audits/` or `profiles/<name>/audits/`, even if every candidate is rejected. Naukri hits share one row per posting ID. JobSpy and employer feeds record individual results. Check `initial_checks`, `page_check`, `evidence`, `outcome` and `reasons` for the decision path, including AI rejections. These files are ignored by Git. They omit full descriptions and prompts.
   - **Protected Against File Locks**: If open in Excel, saves safely to `_Latest.xlsx` without crashing.

---

## 🤝 How to Share This Tool with Friends

Build a shareable archive from your last local commit. Git includes the committed files and leaves private profiles, keys and workbooks out.

```bash
git archive --format=zip --prefix=Project-Heimdall/ -o Project-Heimdall.zip HEAD
```

When sharing this project or creating a custom package for a friend, follow these privacy rules:

### ✅ Core package files
- `config.yaml` (shared four-role search configuration)
- `requirements.txt` (dependencies)
- `.env.example` (API key template)
- `.gitignore` (prevents accidental credential leaks)
- `.gitattributes` (Windows batch file line endings)
- `LICENSE` (MIT License)
- `CHANGELOG.md` (version history & release notes)
- `url_utils.py` (shared URL canonicalizer & identity query isolation)
- `ledger_utils.py` (identity migration and recovery backups)
- `run_lock.py` (process-owned run locking)
- `extractor.py` (skills extraction logic)
- `scraper.py` (scraping engine)
- `naukri.py` (listing details and eligibility checks)
- `posting_audit.py` (per-posting decision history)
- `portals.py` (public employer board connectors and registry)
- `search_profiles.py` (private configuration overrides)
- `ai_gatekeeper.py` (Tier-2 AI semantic decision gatekeeper)
- `excel_generator.py` (Excel builder)
- `main.py` (command-line entry point and version)
- `run.bat` (1-click interactive runner)
- `run_scheduled.bat` (headless scheduler runner)
- `README.md` (this guide)
- `tests/` (unit and regression test suite)

### ⛔ NEVER Share These Files:
- `profiles/` (personal settings, workbooks, history and logs; ignored by Git).
- `audits/` and `posting_audit_*.csv` (private search and rejection history).
- **`.env`** (⚠️ Contains your private API key! Never share this file).
- `seen_jobs*.json` (Contains your personal run history).
- `applications*.json` (Your personal application notes).
- `run_log*.csv` (Your credit usage and run analytics).
- `Tracker_Latest*.xlsx` / `leads/` (Your personal job leads).
- `__pycache__/` (Machine-specific compiled cache).

---

## ⚡ Quick Start Guide (For You or a Friend)

### Step 1: Install Python
Ensure Python 3.10+ (tested and verified up to Python 3.13) is installed.
- Download from [python.org](https://www.python.org/downloads/).
- **Important**: Check the box that says **"Add python.exe to PATH"** during installation.

### Step 2: Set Up API Keys (Optional but Recommended)
1. In the project folder, make a copy of `.env.example` and rename it to `.env`.
2. For Naukri, create a key at [Firecrawl](https://www.firecrawl.dev) and check your available credits.
3. (Optional) Get a free API key from [OpenRouter.ai](https://openrouter.ai) to enable the Tier-2 AI Semantic Decision Gatekeeper using free models (`openrouter/free`).
4. Paste the keys inside `.env`:
   ```env
   FIRECRAWL_API_KEY=fc-YOUR_API_KEY_HERE
   OPENROUTER_API_KEY=sk-or-v1-YOUR_KEY_HERE
   ```
> **Note**: If you don't provide API keys, Project Heimdall runs cleanly on **LinkedIn** via JobSpy with **zero cost, zero tokens, and zero API keys needed**.

### Step 3: Run the Tool!

#### 🪟 On Windows:
- **1-Click Launch**: Double-click **`run.bat`**.
  - The launchers prefer `.venv`, then `venv`, then a system Python installation. The interactive launcher checks dependencies and offers a mode selection.
- **Command Line**:
  ```cmd
  py -m pip install -r requirements.txt
  py main.py --mode balanced
  ```

#### 🍎 On macOS & Linux:
Project Heimdall runs natively on macOS (Intel & Apple Silicon) and Linux:
```bash
# 1. Clone repository
git clone https://github.com/harsha71018/Project-Heimdall.git
cd Project-Heimdall

# 2. Set up virtual environment
python3 -m venv venv
source venv/bin/activate

# 3. Install requirements
pip install -r requirements.txt

# 4. Launch Heimdall
python3 main.py --mode balanced
```
*Note: The generated `.xlsx` spreadsheets open seamlessly in **Microsoft Excel for Mac**, **Apple Numbers**, or **Google Sheets**.*

---

## ⚙️ How to Customize for Your Own Role & City

### Private search profiles

Create the folder `profiles` and save a file such as `profiles/local.yaml`. Only include fields you want to override. Nested settings are merged, while each supplied list replaces its public counterpart.

```yaml
search:
  job_titles: ["Data Analyst", "SQL Developer"]
  location: Hyderabad
  hours_old: 24
  direct_portals: false
  portal_ids: []  # All 14 when enabled. To limit the selection, use e.g. [bosch, mongodb].
skills_filter:
  target_skills: ["SQL", "Excel", "Python", "Power BI"]
```

Run from the repository root. On Windows with a virtual environment, replace `python` with `.\.venv\Scripts\python.exe` if needed.

```bash
python main.py --dry-run                          # Shared defaults
python main.py --profile local --dry-run          # Preview effective settings offline
python main.py --profile local                    # Use the private settings
python main.py --profile local --portals          # Include employer feeds for this run
python main.py --profile local --portals-only     # Skip LinkedIn and Firecrawl
```

Precedence is base config → private profile → CLI overrides. Use `--profile local` for `profiles/local.yaml`. Each profile writes its own `Tracker_Latest.xlsx`, `leads/`, `audits/`, `applications.json`, `seen_jobs.json` and `run_log.csv` under `profiles/local/`. Profile names use lowercase letters, digits, hyphens and underscores. A missing profile stops the run. `--output` is reserved for runs without a profile. The default launchers use the shared configuration.

Git ignores the entire `profiles/` directory. External search providers still receive search terms. When enabled with a key, OpenRouter receives the target titles, preferred skills, location and job excerpts. Set `ai_gatekeeper: {enabled: false}` in your profile to turn this off.

### Direct employer feeds

Set `search.direct_portals: true` to include employer feeds by default in a profile. Select by ID under `search.portal_ids`:

| Provider | Employer IDs |
| --- | --- |
| Greenhouse | `mongodb`, `okta`, `zscaler`, `databricks`, `gitlab` |
| SmartRecruiters | `bosch`, `nagarro`, `sopra-steria`, `sutherland`, `wns`, `freshworks`, `allegis` |
| Lever | `ahead` |
| Ashby | `snowflake` |

The portal filter looks for a configured title phrase and location in the posting metadata, then checks the publication date (creation date on Lever) against `hours_old`. A recent edit alone does not count. SmartRecruiters defaults to India (`search.portal_country: in`). The other catalogues use the employer's public board. The main seniority, experience, duplicate and optional AI checks still apply.

Per employer, `search.portal_max_pages` defaults to 10 SmartRecruiters pages of 100. `search.portal_max_details` defaults to 12 extra detail requests for Greenhouse or SmartRecruiters. A cap or failed response marks that feed incomplete and retains usable rows. If a portal-only run is incomplete with zero usable results, it exits with code 1 and preserves the tracker. A complete zero-match run refreshes it. Use a separate profile for experiments.

Only active jobs from a successful export enter the profile's 45-day freshness history. Jobs awaiting review and rejected jobs stay out of that history. The v9 run log adds a separate `manual_review` count and migrates v1–v8 files with `N/A` for unknown historical values.

### How experience evidence is handled

Heimdall combines experience requirements from copies of the same posting before filtering them. A five-year minimum on one copy also excludes a copy without a description. Different posting IDs stay independent even when the company and title match.

Heimdall looks back 45 days in the current profile's dated posting audits. It records newly observed requirements with a local timestamp and keeps the date of earlier evidence separate. Missing text cannot reset that date. A previously observed minimum can exclude an incomplete result. A new in-range requirement conflicting with a previous exclusion goes to Manual Review. Earlier LinkedIn audits can supply explicit experience exclusions. Historical AI judgments and legacy Naukri redirect data are excluded. Deleting a profile's audits also removes this source of experience history.

### Tier 1: Configuration File (`config.yaml`) — *No Python Knowledge Needed*
These are the main fields available in [`config.yaml`](config.yaml) or a private profile:

```yaml
search:
  # 1. Target Job Titles
  job_titles:
    - "Data Analyst"
    - "SQL Developer"
    - "Power BI Developer"
    - "Data Annotator"

  # 2. Target City or "Remote"
  location: "Hyderabad"

  # 3. Experience Ceiling & Strict Range Ceiling (in years)
  # NOTE: Setting max_experience_years > 2 automatically disables the Fresher/Junior Title Gate!
  max_experience_years: 2
  max_range_ceiling_years: 3   # Default upper limit for advertised ranges

  # 4. Target Platforms
  platforms:
    - "linkedin"

  # 5. LinkedIn and direct employers
  hours_old: 24

firecrawl:
  hours_old: 48
  query_strategy: hybrid  # exact, relaxed or hybrid
  clean_job_description: true
  verification_limit: 2   # Per run, within the existing page budget

skills_filter:
  # 6. Tech stack keywords (matches appear in column F)
  target_skills:
    - "SQL"
    - "Python"
    - "Power BI"
    - "Excel"
    - "Tableau"
```

### Tier 2: Quick Command-Line Overrides
Use `--hours` to override every source for one run. The more specific `--naukri-hours` wins for Naukri when both are present. A configuration without `firecrawl.hours_old` inherits `search.hours_old`.

Perform instant one-off sweeps for a different role, location, or timeframe without modifying `config.yaml`:
```bash
# Windows
py main.py --role "DevOps Engineer" --location "Pune" --hours 48 --mode frugal

# macOS / Linux
python3 main.py --role "Python Developer" --location "Remote" --hours 24 --mode balanced
```

### Tier 3: Advanced Portals & Regional Filters (`scraper.py`)
For advanced users targeting non-metro cities or proprietary company career portals:
- **Regional Cities:** If searching Tier-2 cities (e.g. *Kochi, Indore, Coimbatore, Jaipur*), add the city name to `KNOWN_CITIES` in `scraper.py` so Naukri company names are cleanly parsed from URL slugs.
- **Role keywords:** The Naukri parser recognizes configured title prefixes before applying its fallback keyword rules.
- **Custom Enterprise ATS:** Add specific corporate job board domains to `KNOWN_ATS_JOB_PATTERNS` or `KNOWN_ENTERPRISE_PORTALS` in `scraper.py` to whitelist proprietary company portals.

---

## 💳 Scraping Modes & Credit Budgeting

Balanced requests 10 LinkedIn results per role to reduce pagination. Frugal requests 8 and Exhaustive requests 14. LinkedIn searches wait eight seconds between roles by default. If JobSpy reports a rate limit, Heimdall keeps any returned rows and waits at least 60 seconds before the next LinkedIn search. A local `.linkedin_retry_at` timestamp carries the pause across launches. Configure `search.linkedin_delay_seconds` and `search.linkedin_cooldown_seconds` in a profile.

Naukri pages that redirect to a results list or another posting are rejected before extracting the employer, experience or city. An unavailable page can still fall back to the original search excerpt. Confirmed locations in posting headers take priority over guesses from the URL.

The run log and workbook record the AI status, requested route and model name returned by OpenRouter. The posting audit attributes a model only to rows with a decision. An unreported model stays marked `unreported`. If AI fails, Heimdall keeps the rule-based shortlist.

When launching [`run.bat`](run.bat), an interactive menu prompts for intensity:

```text
=====================================================================
Select Scraping Intensity for Today:
  [1] Balanced   - Check up to 4 Naukri pages per role
  [2] Frugal     - Search snippets only
  [3] Exhaustive - Check up to 10 Naukri pages per role
=====================================================================
Auto-selecting [1] in 5 seconds...
```

| Mode | Search requests for four roles in hybrid mode | Maximum page requests |
| :--- | ---: | ---: |
| **Frugal** | 8 | 0 |
| **Balanced** | 8 | 16 |
| **Exhaustive** (alias **`deep`**) | 8 | 40 |

Each search requests up to 10 hits. Only one query per role runs with `exact` (quoted) or `relaxed` (unquoted). Rate-limit retries may add requests. New listings with matching title words get priority for detailed checks. Leads outside the page budget or with unavailable details use the search excerpt. Check requirements on the original posting before applying. The run log tracks raw hits, distinct IDs, pages read, failed page requests and the change in credit balance.

> [!TIP]
> **CLI Ergonomics (`--mode deep`):**
> `--mode deep` is an intuitive CLI alias for `--mode exhaustive` (e.g., `run.bat deep` or `py main.py --mode deep`). Both invoke the exact same comprehensive engine parameters: 10 full-page markdown scrapes per role on Naukri and 14 listings per role on LinkedIn.

---

## 📊 Understanding the Excel Tracker

By default, a successful run writes two workbooks.
1. **Timestamped Archive**: `leads/Job_Leads_YYYY-MM-DD_HHMMSS.xlsx`
2. **Stable Desktop Anchor**: `Tracker_Latest.xlsx`

A completed search with no matches refreshes the workbook with an empty shortlist. If no source finishes and no eligible leads survive, Heimdall exits with code 1 and preserves the previous workbook. An incomplete `--portals-only` run with no leads has the same safeguard. Usable leads from partial results can still be exported.

### Active Job Leads
The first 12 columns keep their original positions. The final two columns show the AI decision when available.

| Col # | Column Name | Format / Behavior |
| :---: | :--- | :--- |
| **A** | `Sl. No` | Sequential index (1, 2, 3...) |
| **B** | `Lead Status` | **`🟢 NEW`** (Emerald Bold) for fresh leads; **`⚪ SEEN`** (Slate Gray) for repeats. |
| **C** | `Date Posted` | Posting date or "Recent". |
| **D** | `Company Name` | Sanitized employer name. |
| **E** | `Job Title / Role` | Official designation. |
| **F** | `Main Skills Required`| Highlighted matching tech stack keywords. |
| **G** | `Experience Level` | Extracted range (e.g. `1 - 2 Years`, `Fresher`). |
| **H** | `Location / Mode` | Work model (`Hybrid`, `On-site`, `Remote`). |
| **I** | `Platform` | Source platform (`Naukri`, `LinkedIn`, `Indeed`, etc.). |
| **J** | `Apply Action` | **Clickable blue button** linking directly to the job post. |
| **K** | `Application Status` | **Interactive Dropdown**: `Not Applied`, `Applied`, `Referral Requested`, `Screening Call`, `Interviewing`, `Assessment`, `Rejected`, `Offer Received`, `Ignored` (slate-gray), and `Not Accepting Applications` (crimson). Ignored and closed jobs stay out of Applied & In Progress. |
| **L** | `Referral / Notes` | Free-text space for tracking referrals, HR contacts, or follow-ups. Preserved across runs! |
| **M** | `AI fit / 10` | Reported fit score. A missing score stays blank. |
| **N** | `AI explanation` | Model explanation when supplied. The posting audit also saves scores and explanations for rejected jobs. |

### Manual Review
This optional sheet contains incomplete descriptions and conflicting experience evidence. Missing descriptions, title-only text, access prompts, short excerpts with fewer than eight words and no experience signal, and ellipsis-truncated snippets under 250 characters go here. A substantial description can still qualify without a numeric experience range.

Open the original listing in column J. The reason for review appears in N. Status and notes in K and L sync with the same application history as active leads. Review rows skip AI evaluation and stay out of the active total.

### Applied & In Progress (Permanent Kanban View)
A dedicated view displaying every job you have marked as `Applied`, `Interviewing`, etc., or added notes to.
- Never disappears when tomorrow's fresh scrape runs.
- Includes **Sl. No**, **Company Name**, **Job Title**, **Location**, **Platform**, **View Job link**, **Application Status**, **Notes**, and **Last Updated**.
- Edits made on this sheet automatically sync back to `applications.json`!

### Run Summary
See the run time, mode, source windows, raw candidates, employer feed failures, Naukri page checks, rejection counts, retained leads by source and Firecrawl credits. For a specific job, look up its URL in the corresponding `posting_audit_*.csv` file.

---

## ⏰ Automating Daily Sweeps (Windows Task Scheduler & macOS Cron)

### 🪟 Windows (Task Scheduler)
You can have Windows automatically run a silent Frugal scan every morning at 8:00 AM so fresh leads are ready when you wake up:

1. Open **Command Prompt** (or PowerShell).
2. Run this single command:
   ```cmd
   schtasks /create /tn "Project-Heimdall" /tr "\"C:\path\to\Project-Heimdall\run_scheduled.bat\"" /sc daily /st 08:00
   ```
*(Replace `C:\path\to\Project-Heimdall` with your actual project directory path).*

- Uses [`run_scheduled.bat`](run_scheduled.bat), which includes automatic 5 MB log rotation, timestamp logging, and unbuffered execution.
- Runs in **Frugal mode** using search snippets without separate page requests.

### 🍎 macOS & Linux (`cron`)
To schedule Project Heimdall to run automatically at 8:00 AM every day on macOS or Linux:

1. Open your terminal and edit your crontab:
   ```bash
   crontab -e
   ```
2. Add this single cron entry:
   ```bash
   0 8 * * * cd /path/to/Project-Heimdall && ./venv/bin/python3 main.py --mode balanced >> run.log 2>&1
   ```
*(Replace `/path/to/Project-Heimdall` with your actual project path).*

---

## 📁 Architecture & File Reference

```text
Project-Heimdall/
├── .github/                  # GitHub Actions CI workflow (Python 3.10-3.13 matrix)
├── config.yaml               # User search configuration, skills, and mode parameters
├── requirements.txt          # Python dependency requirements (tested minimum bounds)
├── .env.example              # Template for API keys
├── .env                      # [PRIVATE] Live Firecrawl and OpenRouter API keys
├── .gitignore                # Protects credentials, logs, and personal outputs
├── LICENSE                   # Open-source MIT License
├── CHANGELOG.md              # Detailed version history and release audit log
├── url_utils.py              # Shared URL canonicalizer & identity query isolation
├── ledger_utils.py           # Identity migration and recovery backups
├── run_lock.py               # OS-held run lock with crash recovery
├── extractor.py              # Skill keyword matcher & experience/work-mode parser
├── scraper.py                # Source orchestration, eligibility checks and seen ledger
├── naukri.py                 # Listing sections, header fields and posting age
├── posting_audit.py          # Private per-run CSV of posting decisions
├── portals.py                # Employer catalogue registry and four connectors
├── search_profiles.py        # Private profiles and settings validation
├── ai_gatekeeper.py          # Tier-2 AI Semantic Decision Gatekeeper (OpenRouter free model integration)
├── experience_history.py     # Per-profile experience evidence and review rules
├── excel_generator.py        # Active leads, manual review, application tracking and run summary
├── main.py                   # CLI orchestrator, credit delta checks & CSV migration logger
├── run.bat                   # 1-Click interactive launcher with countdown
├── run_scheduled.bat         # Headless unattended runner with 5MB log rotation
├── Tracker_Latest.xlsx       # Stable desktop anchor for daily tracking
├── leads/                    # Timestamped historical archive folder (auto-generated)
├── audits/                   # Posting decisions for the default profile
├── seen_jobs.json            # Persistent URL ledger with 45-day rolling pruning
├── applications.json         # Persistent application status & notes ledger
├── run_log.csv               # Historical telemetry: timestamp, mode, credits, candidates, drops
└── tests/                    # Unit and regression test suite
    ├── test_phase2.py
    ├── test_refinements.py
    ├── test_experience_order.py
    ├── test_nan_url.py
    ├── test_job_automation_hardening.py
    ├── test_profiles_and_portals.py
    ├── test_naukri.py
    └── test_review_regressions.py
```

### 📦 Required Libraries & Tech Stack

| Dependency | Purpose | Why It Was Chosen |
| :--- | :--- | :--- |
| `python-jobspy` | Multi-platform TLS scraping across LinkedIn | Bypasses basic bot gates without browser overhead or paid APIs. |
| `pandas` | In-memory tabular deduplication & transformations | High-speed deduplication across candidate dataframes and CSV export. |
| `openpyxl` | Dynamic Excel dashboard generation | Native conditional formatting, cell dropdown validation, formula protection, and multi-sheet preservation. |
| `pyyaml` | Configuration parser | Clean, human-readable settings structure for zero-code user customization. |
| `requests` | Resilient HTTP transport | Handles REST communication with Firecrawl API & OpenRouter AI endpoint. |
| `python-dotenv` | Local settings | Loads API keys from the Git-ignored `.env` file. |

---

## 🧪 Testing & Production Verification

The automated tests cover Naukri page budgets, remote work and fresher evidence, per-posting audit files, source-specific windows, private profile isolation, portal pagination, partial failure recovery, exported-only freshness, CSV upgrades, URL validation, date bounds, experience limits, closed postings, AI fallback, application tracking and synchronization, atomic persistence, formula injection protection and post-AI source counts.

To run the complete test suite:
```powershell
py -m unittest discover tests -v
```

---

## 🛠️ Troubleshooting

### 1. "PermissionError: [Errno 13] Permission denied"
- **Cause**: An Excel file is currently open in Microsoft Excel while the script is running.
- **Solution**: The engine automatically catches this and saves a clean copy to `_Latest.xlsx` without crashing. Simply close Excel and your edits will sync on the next run.

### 2. Missing Dependencies
- Run:
  ```cmd
  py -m pip install -r requirements.txt
  ```

---

## 🎯 Final Pro-Tip for Landing the Offer
1. **Apply within the first 24 hours**: Filter for `🟢 NEW` every morning. The earliest applicants get reviewed first.
2. **Use Autofill Extensions**: Install tools like *Simplify Copilot* in Chrome/Edge. When you click **"Apply Now"** from Excel, it will pre-fill complex Workday/Taleo applications in seconds.
3. **Follow-Up**: Note the HR or hiring manager in Column L (`Referral / Notes`) and reach out on LinkedIn.

---

## ⚖️ License & Disclaimer

### License
This project is licensed under the [MIT License](LICENSE) - see the LICENSE file for details.

### Disclaimer
Use Heimdall for personal job searches and check each platform's terms and usage limits. JobSpy makes requests from your machine. Firecrawl receives Naukri search terms and selected posting URLs. When enabled, OpenRouter receives your target roles, skills, location and job excerpts. Check the original posting before applying.

# Changelog

All notable changes to Project Heimdall will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [1.5.1] - 2026-12-28

### Fixed
- Reject Naukri redirects, mismatched posting IDs and search pages before reading job requirements. Preserve the original URL and record the rejection.
- Recognize Mohali and additional Indian cities. Use explicit city labels in posting headers even when the city is absent from the built-in list.
- Pace LinkedIn queries and honor rate-limit cooldowns across launches while retaining usable partial results.

### Changed
- Use `openrouter/free` by default. Custom fallback models remain optional.
- Combine experience requirements for duplicate posting IDs. Reuse timestamped observations from the same profile's previous 45 days of posting audits.
- Add a Manual Review sheet with working application links, statuses and notes for incomplete or conflicting listings. Keep review rows out of AI requests, active totals and seen history.
- Record the responding model, route, fit score and explanation where supplied. Include rejection details in the per-posting audit.
- Limit Balanced to 10 LinkedIn results per role. Frugal and Exhaustive keep their previous targets.
- Run log v9 adds AI attribution, rate limits, invalid Naukri pages and a separate manual review count. Existing v1–v8 logs migrate automatically.

## [1.5.0] - 2026-12-27

### Added
- Use `--profile NAME` for private search preferences, workbooks, application history, seen jobs and logs. Preview the effective settings with `--dry-run`.
- Search 14 employer boards through Greenhouse, SmartRecruiters, Lever and Ashby with `--portals` or `--portals-only`.
- Inspect a private CSV of posting links, search hits, page evidence and rejection reasons for each run that returns candidates, even when none qualify.
- Check the installed release with `python main.py --version` or `run.bat --version`.

### Changed
- Naukri combines quoted and unquoted searches over 48 hours. LinkedIn and employer feeds use 24 hours. The shared four roles and Hyderabad location are unchanged. Use `--naukri-hours` for a separate Naukri window.
- Up to two promising Naukri postings per run can use remaining page slots to verify remote work or fresher eligibility. A hiring office elsewhere or a 0–5 year range can qualify with explicit page evidence. Mandatory requirements still apply.
- Run log schema v7 records employer activity, AI rejections, search windows, unique Naukri IDs, page checks and city mismatches. Existing v1–v6 logs migrate automatically.
- Windows launchers prefer a local `.venv` or `venv` and return the job search exit code.

### Fixed
- Remove related jobs, employer history and navigation from Naukri descriptions. Prefer listing metadata for city, title, company and posting age. Reject conflicting work locations and show new leads first.
- Share one Naukri page lookup per native ID across search variants and roles. Keep snippets available when a page request fails.
- Preserve distinct Greenhouse posting IDs on supported employer links and flag listings that lack location evidence.
- Mark new URLs seen only after a successful export. Retain valid postings on partial feed failures. Preserve the tracker when no source completes and no lead survives, or when an incomplete employer-only search yields no leads.
- Use configured titles and preferred skills for AI domain matching and recognize custom Naukri title prefixes.

## [1.4.0] - 2026-11-20

### Added
- **Deterministic City Extraction (`scraper.py`)**: Prioritized configured `default_loc` search location before checking known cities, and sorted `KNOWN_CITIES` to eliminate Python process-level hash seed randomization on multi-city Naukri listings.
- **Dynamic AI Gatekeeper Prompts & Correct Referer (`ai_gatekeeper.py`)**: Config-driven system prompt dynamically references `max_experience_years` and `search.location`, and updated `HTTP-Referer` to `https://github.com/harsha71018/Project-Heimdall`.
- **Telemetry & Run Summary Tracking for AI Rejections (`main.py`, `excel_generator.py`)**: Captured and recorded `dropped_ai_gatekeeper` across run stats, console funnel output, and Excel Tab 3 (`Run Summary`).
- **POSIX Flock CI Coverage (`.github/workflows/tests.yml`)**: Added `ubuntu-latest` Python 3.12 CI job alongside Windows matrix to ensure both `msvcrt.locking` and `fcntl.flock` run lock implementations are verified automatically.

### Fixed
- **Counter Reset for Closed Jobs (`scraper.py`)**: Added `dropped_closed_job = 0` to `scrape_all_roles()` counter reset block to prevent cumulative drift across consecutive runs, and surfaced closed drops in console funnel output.
- **JobSpy Partial Pagination Errors**: Preserved valid returned leads even when per-platform error attributes (`df.attrs['errors']`) indicate secondary page failures, recording platform errors without dropping collected jobs.
- **Independent Application Sync & Native Job ID Migration**: Sync Excel status and notes independently with per-field conflict timestamps; normalize LinkedIn, Naukri, and Indeed URL variants by native job ID with byte-preserving backups.
- **Pre-Dedup Filtering & Experience Evaluation**: Filter closed and ineligible postings before deduplication, and evaluate all detected mandatory experience requirements against configured ceilings.
- **Dead Import Cleanup**: Removed unused imports across `scraper.py`, `ai_gatekeeper.py`, and `excel_generator.py`.
- **Documentation & Test Count Sync (`README.md`)**: Updated verified test count to 89, corrected dynamic Naukri lookback description, LinkedIn listing count, and timestamp format with seconds.

### Validation
- Expanded test suite to 89 automated unit and acceptance tests covering deterministic location selection, counter resets, dynamic AI prompts, and JobSpy partial-failure pagination retention.

## [1.3.0] - 2026-11-14

### Added
- **Tier-2 AI Semantic Decision Gatekeeper (`ai_gatekeeper.py`)**: Batched LLM validation using OpenRouter free models (`nvidia/nemotron-3-ultra-550b-a55b:free`), with strict string-boolean parsing (`"false"` -> `False`), robust null guards, and fail-open resilience.
- **Strict Profile Tracker Isolation**: Replaced broad globbing with precise regex in `excel_generator.py` so secondary profile workbooks (e.g. `Tracker_Latest_IT_Support.xlsx`) never contaminate the main tracker ledger.
- **Conflict Precedence Fix for Stamped Human Edits**: Unchanged stamped cells in a primary workbook can no longer overwrite newer human edits recorded from archive sheets.
- **Zero-Match Tracker Refresh**: When scraping sources succeed but return zero matching leads, `Tracker_Latest.xlsx` is refreshed with an empty state and fresh timestamp instead of leaving yesterday's stale listings.
- **Closed-Job Pre-Filter**: Scans description text for `"No longer accepting applications"` and `"Job has expired"`, dropping dead postings before AI or Excel export.
- **Telemetry Schema v5**: Added `dropped_closed_job` to `RUN_LOG_HEADERS` (15 columns) with full backward compatibility across legacy v1–v4 schemas.
- **Automated Regression Suite (64 Tests)**: Expanded test suite to 64 automated unit tests covering credential isolation, malformed AI responses, NaN handling, conflict precedence, profile isolation, post-AI source count reconciliation, and failed-source classification across HTTP errors and malformed 200 responses.

### Fixed
- **Post-AI Source Count Reconciliation**: Preserved `_source_engine` through scraper enrichment until after AI gatekeeper filtering, ensuring `fc_retained` + `jobspy_retained` perfectly reconciles with `total_unique_jobs` in telemetry and console summaries.
- **Strict Source Failure Classification on Malformed HTTP 200**: Deferred `fc_queries_successful` increment until after JSON decoding and root schema validation succeed. Malformed HTTP 200 responses now increment `fc_errors` and leave successful query counters at 0, preventing false-clean tracker wipes when combined with JobSpy failures.
- **Depleted Source Handling (HTTP 402)**: Explicitly tracked per-engine query attempts and successes; runs experiencing source failures that gather zero leads exit with code 1 and refrain from refreshing the empty tracker.
- **Test Isolation & Stale Value Precedence Regression**: Wrapped AI Gatekeeper tests in credential-isolated environments to prevent outbound network calls, and strengthened archive regression tests using stale non-default (`Applied`) primary values.
- **Missing Location Crash**: Fixed `AttributeError: 'float' object has no attribute 'strip'` on NaN location/description values in `extractor.py`.
- **Credential Separation**: Removed erroneous `GEMINI_API_KEY` fallback in OpenRouter client to prevent credential cross-talk.
- **Title Filtering Refinement**: Allowed entry-level consulting titles (`Graduate Data Analytics Consultant`, `Associate Consultant`, `Trainee Consultant`) while continuing to reject senior/lead/package consultants.
- **Atomic Workbook Writes**: `_safe_save` now writes to temporary files before atomic replacement (`os.replace`) to guard against partial or interrupted saves.
- **Archive Timestamp Collision**: Upgraded archive naming from `%Y-%m-%d_%H%M` to `%Y-%m-%d_%H%M%S`.

## [1.2.0] - 2026-10-21

### Added
- **Hidden Provenance Stamps (`_sync_stamp`)**: Workbooks generated by `generate()` now embed a hidden sheet recording initial status/notes. Human edits in dated `leads/*.xlsx` archives are now reliably distinguished from stale baseline values and preserved across subsequent runs without weakening primary tracker precedence.
- **Shared URL Utilities (`url_utils.py`)**: Extracted `canonicalize_job_url` and `IDENTITY_QUERY_PARAMS` into a single module, imported by both `scraper.py` and `excel_generator.py` to prevent ledger key divergence.
- **Windows-Safe Atomic Run Lock (`heimdall.lock`)**: Prevents race conditions between manual runs and Windows Task Scheduler using `os.O_CREAT | os.O_EXCL` with a 30-minute staleness timeout.
- **Dynamic Firecrawl Lookback Mapping**: Configured `search.hours_old` is now mapped via `_tbs_for_hours()` to Firecrawl search tokens (`qdr:d`, `qdr:w`, `qdr:m`, `qdr:y`) instead of hardcoding past-week filtering.
- **Unlisted Host Telemetry**: Added `dropped_unlisted_host` counter across Firecrawl and JobSpy collection paths to make funnel filtering math completely explainable in the Run Summary.
- **CLI Ergonomics**: Added `--mode deep` as a native alias for `--mode exhaustive`.
- **Empty Config Crash Guard**: Bulletproofed `load_config()` to return `{}` on empty 0-byte YAML files.
- **Automated CI Workflow**: GitHub Actions matrix workflow verifying all 44 unit tests across Python 3.10, 3.11, 3.12, and 3.13.
- **MIT License**: Added official MIT License file and copyright notice.

### Fixed
- **Archive Status Retention (Bug B1)**: Resolved silent loss of application status edits made inside dated `leads/` spreadsheets.
- **Compact Naukri Experience Slugs (Bug B3)**: Widened regex to parse `-0-2-years-` in addition to `-0-to-2-years-`, preventing company name corruption.
- **Title Fresher Marker Preservation (Bug B4)**: Preserved fresher markers when titles are structured as `"Data Analyst - Fresher - Company"`.
- **Telemetry Schema Migration (Bug B8)**: Added `jobspy_candidates` to `RUN_LOG_HEADERS` (14-column header) with full backward-compatibility for legacy 7, 8, and 13-column schemas.
- **Dependency Hygiene**: Upgraded `python-jobspy>=1.3.0` (verified 1.4.0), removed unneeded transitive dependencies (`tls-client`, `markdownify`, `pydantic`), and verified compatibility with `pandas 3.0.x` and `numpy 2.5.x`.
- **Method Encapsulation**: Exposed public `save_seen_jobs()` on `MultiPlatformJobScraper` (maintaining `_save_seen_jobs` alias for backward compatibility) and removed dead logger.

### Security
- Added `*.html` to `.gitignore` to prevent accidental public disclosure of personal resume files.
- Added comprehensive disclaimer on platform Terms of Service, personal-use bounds, and cloud query privacy.

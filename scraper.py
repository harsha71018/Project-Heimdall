import os
import re
import json
import time
import tempfile
from pathlib import Path
import math
from email.utils import parsedate_to_datetime
import requests
import pandas as pd
from datetime import datetime, timedelta
from typing import List, Dict, Any, Tuple, Optional
from urllib.parse import urlsplit, parse_qs
from dotenv import load_dotenv
from jobspy import scrape_jobs
from extractor import JobRequirementExtractor
from url_utils import canonicalize_job_url, IDENTITY_QUERY_PARAMS
from ledger_utils import backup_identity_migration
from portals import GREENHOUSE_PAGES, collect_portals
from naukri import (InvalidPostingPage, clean_listing, explicit_city, header_fields,
                    page_evidence, posted_age, validate_detail_page, verification_hints,
                    without_display_range)
from posting_audit import PostingAudit
from experience_history import combine, posting_key, recent_requirements, review_reason

# Load environment variables (.env)
load_dotenv()


def record_retention(frame, stats, *, before_ai=False):
    counts = frame["_source_engine"].value_counts()
    for engine, prefix in (("firecrawl", "fc"), ("jobspy", "jobspy"), ("portal", "portal")):
        count = int(counts.get(engine, 0))
        stats[f"{prefix}_retained"] = count
        if before_ai:
            stats[f"{prefix}_retained_pre_ai"] = count


class MultiPlatformJobScraper:
    """
    Scrapes jobs across LinkedIn, Indeed, Glassdoor, and ZipRecruiter using JobSpy,
    and extends to Naukri, LinkedIn & regional portals using Firecrawl Search v2.
    Features:
    - Experience ceiling gate (drops senior roles > max_experience_years)
    - Naukri URL slug ground-truth experience parsing
    - Cross-run freshness engine via seen_jobs.json (🟢 NEW vs ⚪ SEEN)
    - Ground-truth Firecrawl credit tracking and per-engine attribution
    """

    KNOWN_CITIES = {
        'hyderabad', 'secunderabad', 'bengaluru', 'bangalore', 'pune',
        'mumbai', 'delhi', 'gurugram', 'gurgaon', 'noida', 'chennai',
        'kolkata', 'ahmedabad', 'mohali', 'chandigarh', 'kochi', 'indore',
        'jaipur', 'coimbatore', 'visakhapatnam', 'bhubaneswar', 'india', 'remote', 'hybrid'
    }

    ROLE_KEYWORDS = {
        'data', 'analyst', 'annotator', 'sql', 'developer', 'power',
        'bi', 'fresher', 'junior', 'intern',
        'engineer', 'specialist', 'associate', 'trainee', 'consultant',
        'service', 'desk', 'support', 'itsm', 'infra',
        'infrastructure', 'administrator', 'admin', 'l1', 'end', 'user'
    }

    # Pre-compiled experience ceiling patterns
    _MIXED_MO_TO_YR_RE = re.compile(
        r'\b(\d+(?:\.\d+)?)\+?\s*(?:months?|mos?)\s*(?:[-–—]|to)\s*(\d+(?:\.\d+)?)\+?\s*(?:years?|yrs?|yoe)\b'
    )
    _MIXED_YR_TO_MO_RE = re.compile(
        r'\b(\d+(?:\.\d+)?)\+?\s*(?:years?|yrs?|yoe)\s*(?:[-–—]|to)\s*(\d+(?:\.\d+)?)\+?\s*(?:months?|mos?)\b'
    )
    _YR_RANGE_RE = re.compile(
        r'\b(\d+(?:\.\d+)?)\+?\s*(?:[-–—]|to)\s*(\d+(?:\.\d+)?)\+?\s*(?:years?|yrs?|yoe)\b'
    )
    _YR_SINGLE_RE = re.compile(
        r'\b(\d+(?:\.\d+)?)\+?\s*(?:years?|yrs?|yoe)\b'
    )
    _MO_RANGE_RE = re.compile(
        r'\b(\d+(?:\.\d+)?)\+?\s*(?:[-–—]|to)\s*(\d+(?:\.\d+)?)\+?\s*(?:months?|mos?)\b'
    )
    _MO_SINGLE_RE = re.compile(
        r'\b(\d+(?:\.\d+)?)\+?\s*(?:months?|mos?)\b'
    )
    _FRESHER_WORD_RE = re.compile(
        r'\b(?:fresher|freshers|intern|internship|entry[\s-]*level|trainee|new\s+grad|fresh\s+graduate)\b'
    )
    _LINKEDIN_CITY_SUFFIX_RE = re.compile(
        r'\s*[-–—]\s*(?:Greater\s+)?(?:' + '|'.join(sorted(KNOWN_CITIES, key=len, reverse=True)) + r')\b.*$',
        re.IGNORECASE
    )

    def __init__(self, config: Dict[str, Any], active_mode: str = "balanced"):
        self.config = config.get("search", {})
        self.firecrawl_config = config.get("firecrawl", {})
        self.naukri_hours = self.firecrawl_config.get("hours_old", self.config.get("hours_old", 48))
        self.query_strategy = self.firecrawl_config.get("query_strategy", "exact")
        self.clean_naukri = self.firecrawl_config.get("clean_job_description", True)
        self.verification_limit = self.firecrawl_config.get("verification_limit", 2)
        self.audit = PostingAudit()
        self.modes_config = config.get("modes", {})
        self.output_config = config.get("output", {})
        self.role_prefixes = sorted(
            (re.findall(r"[a-z0-9]+", title.lower()) for title in self.config.get("job_titles", [])),
            key=len, reverse=True,
        )
        self.portal_only = self.config.get("portals_only", False)
        self.target_skills = config.get("skills_filter", {}).get("target_skills", [])
        self.extractor = JobRequirementExtractor(self.target_skills)
        self.firecrawl_api_key = os.getenv("FIRECRAWL_API_KEY", "").strip()
        self.active_mode = active_mode
        self.linkedin_delay = self.config.get("linkedin_delay_seconds", 8)
        self.linkedin_cooldown = self.config.get("linkedin_cooldown_seconds", 60)
        # The CLI sets a shared, timestamp-only marker under the process run lock.
        self.experience_history = {}
        self.cooldown_file = None
        self._retry_at = 0

        # Selected mode parameters
        mode_settings = self.modes_config.get(self.active_mode, {})
        self.search_limit_per_role = mode_settings.get("search_limit_per_role", 4)
        self.detail_limit_per_role = mode_settings.get("detail_limit_per_role", self.search_limit_per_role)
        self.deep_scrape = mode_settings.get("deep_scrape", True)
        self.timeout = mode_settings.get("timeout", 60 if self.deep_scrape else 20)
        self.max_experience_years = int(
            self.config.get("max_experience_years", config.get("max_experience_years", 2))
        )

        # Per-engine retention stats, funnel counters, and candidate count for analytics
        self.last_run_stats = {
            "portal_candidates": 0,
            "portal_queries_attempted": 0,
            "portal_queries_successful": 0,
            "portal_errors": 0,
            "portal_retained": 0,
            "portal_retained_pre_ai": 0,
            "fc_candidates": 0,
            "fc_unique_ids": 0,
            "fc_detail_attempts": 0,
            "fc_detail_errors": 0,
            "fc_identity_mismatches": 0,
            "fc_verification_attempts": 0,
            "dropped_invalid_company": 0,
            "dropped_location_naukri": 0,
            "fc_markdown_hits": 0,
            "fc_retained": 0,
            "fc_retained_pre_ai": 0,
            "fc_errors": 0,
            "fc_queries_attempted": 0,
            "fc_queries_successful": 0,
            "jobspy_candidates": 0,
            "jobspy_retained": 0,
            "jobspy_retained_pre_ai": 0,
            "jobspy_errors": 0,
            "linkedin_rate_limits": 0,
            "jobspy_queries_attempted": 0,
            "jobspy_queries_successful": 0,
            "jobspy_queries_partial": 0,
            "queries_attempted": 0,
            "dropped_stale_naukri": 0,
            "dropped_future_naukri": 0,
            "unparseable_naukri_dates": 0,
            "dropped_senior_title": 0,
            "dropped_experience_ceiling": 0,
            "dropped_closed_job": 0,
            "dropped_unlisted_host": 0,
        }

        # Persistent seen jobs ledger (45-day retention to exceed Naukri window)
        self.seen_jobs_file = (
            self.output_config.get("seen_jobs_file")
            or self.config.get("seen_jobs_file")
            or config.get("seen_jobs_file")
            or "seen_jobs.json"
        )
        self.seen_jobs = self._load_seen_jobs(max_days=45)

    def _load_seen_jobs(self, max_days: int = 45) -> Dict[str, str]:
        """Loads previously seen job URLs and prunes entries older than max_days."""
        if not os.path.exists(self.seen_jobs_file):
            return {}
        try:
            with open(self.seen_jobs_file, "r", encoding="utf-8") as f:
                data = json.load(f)

            if not isinstance(data, dict):
                return {}

            cutoff = datetime.now()
            pruned = {}
            for url, date_str in data.items():
                url = canonicalize_job_url(url) or url
                if url in pruned and pruned[url] >= str(date_str):
                    continue
                try:
                    entry_date = datetime.strptime(str(date_str), "%Y-%m-%d")
                    if (cutoff - entry_date).days <= max_days:
                        pruned[url] = str(date_str)
                except Exception:
                    # Keep if date format unparseable to avoid premature data loss
                    pruned[url] = str(date_str)
            return pruned
        except Exception:
            return {}

    def save_seen_jobs(self, exported=None) -> None:
        """Commit only URLs from a successful export, preserving their first display date."""
        updated = self.seen_jobs.copy()
        if exported is not None and "final_apply_url" in exported:
            today = datetime.now().date().isoformat()
            for url in exported["final_apply_url"]:
                key = canonicalize_job_url(url)
                if key:
                    updated.setdefault(key, today)
        abs_target = os.path.abspath(self.seen_jobs_file)
        parent_dir = os.path.dirname(abs_target)
        os.makedirs(parent_dir, exist_ok=True)
        tmp_path = None
        try:
            if os.path.exists(abs_target):
                with open(abs_target, encoding="utf-8") as old_file:
                    old_data = json.load(old_file)
                if any((canonicalize_job_url(key) or key) != key for key in old_data):
                    backup_identity_migration(abs_target)
            with tempfile.NamedTemporaryFile(
                mode="w", dir=parent_dir, delete=False, encoding="utf-8", suffix=".tmp"
            ) as tmp_f:
                tmp_path = tmp_f.name
                json.dump(updated, tmp_f, indent=2)
                tmp_f.flush()
                os.fsync(tmp_f.fileno())
            os.replace(tmp_path, abs_target)
            self.seen_jobs = updated
        except Exception as e:
            print(f"[!] Warning: Could not save {self.seen_jobs_file}: {e}")
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    # Backward compatibility alias
    _save_seen_jobs = save_seen_jobs

    def get_remaining_credits(self) -> Optional[int]:
        """
        Queries Firecrawl API for live remaining credit balance.
        Defensively handles both v2 camelCase (remainingCredits) and v1 snake_case (remaining_credits).
        Returns integer if successful, or None if unavailable.
        """
        if not self.firecrawl_api_key or self.portal_only or not self.firecrawl_config.get("enabled", True):
            return None

        headers = {"Authorization": f"Bearer {self.firecrawl_api_key}"}
        endpoints = [
            "https://api.firecrawl.dev/v2/team/credit-usage",
            "https://api.firecrawl.dev/v1/team/credit-usage"
        ]

        for url in endpoints:
            try:
                res = requests.get(url, headers=headers, timeout=10)
                if res.status_code == 200:
                    data = res.json().get("data", {})
                    if isinstance(data, dict):
                        val = data.get("remainingCredits", data.get("remaining_credits"))
                        if val is not None and isinstance(val, (int, float)):
                            return int(val)
            except Exception:
                continue

        return None

    def _linkedin_throttled(self, error):
        """Respect a 429 even if JobSpy returned valid rows before the error."""
        response = getattr(error, "response", None)
        code = getattr(response, "status_code", None)
        if code != 429 and not re.search(r"\b429\b|too many requests|rate[ -]?limit", str(error), re.I):
            return
        now = time.time()
        seconds = self.linkedin_cooldown
        retry = getattr(response, "headers", {}).get("Retry-After", "")
        if retry:
            try:
                delay = int(retry) if str(retry).isdigit() else parsedate_to_datetime(retry).timestamp() - now
                seconds = max(seconds, math.ceil(delay))
            except (TypeError, ValueError, OverflowError, OSError):
                pass
        self.last_run_stats["linkedin_rate_limits"] += 1
        self._retry_at = max(self._retry_at, math.ceil(now + seconds))
        print(f"   [!] LinkedIn rate limit. Waiting at least {seconds}s before another query.")
        if self.cooldown_file:
            try:
                self.cooldown_file.write_text(str(self._retry_at), encoding="ascii")
            except OSError:
                print("   [!] LinkedIn cooldown will only apply in this process.")

    def _wait_for_jobspy(self, first, linkedin):
        if not linkedin:
            if not first:
                time.sleep(2)
            return
        if first and self.cooldown_file:
            try:
                saved = int(self.cooldown_file.read_text(encoding="ascii"))
                if 0 < saved <= time.time() + 86400:
                    self._retry_at = max(self._retry_at, saved)
            except (OSError, ValueError):
                pass
        wait = max(0 if first else self.linkedin_delay, math.ceil(self._retry_at - time.time()))
        if wait:
            print(f"   [*] Pausing {wait}s before the next LinkedIn query.")
            time.sleep(wait)

    def scrape_all_roles(self) -> pd.DataFrame:
        """
        Aggregates direct job postings from employer feeds, Firecrawl and JobSpy,
        tagging engine origins, enforcing experience ceiling, and marking cross-run freshness.
        """
        job_titles = self.config.get("job_titles", ["Data Analyst"])
        location = self.config.get("location", "Hyderabad")
        platforms = self.config.get("platforms", ["linkedin"])
        mode_settings = self.modes_config.get(self.active_mode, {})
        results_wanted = int(mode_settings.get(
            "jobspy_results",
            self.config.get("results_wanted_per_role", 10 if self.active_mode == "balanced" else 12)
        ))
        hours_old = self.config.get("hours_old", 24)
        country_indeed = self.config.get("indeed_country", "india")

        firecrawl_enabled = self.firecrawl_config.get("enabled", True) and not self.portal_only
        use_firecrawl = firecrawl_enabled and bool(self.firecrawl_api_key)

        if firecrawl_enabled and not self.firecrawl_api_key:
            print("\n[!] WARNING: Firecrawl is enabled in config.yaml, but FIRECRAWL_API_KEY is missing in .env.")
            print("    Skipping Firecrawl engine (Naukri/regional search) and continuing with JobSpy.\n")

        # Reset candidate, retention, and funnel counters at the start of each run
        self.last_run_stats = dict.fromkeys(self.last_run_stats, 0)
        self.audit = PostingAudit()
        folder = self.output_config.get("audit_dir")
        if folder is None:
            folder = Path(self.output_config.get("run_log_file", "run_log.csv")).parent / "audits"
        self.experience_history = recent_requirements(folder, datetime.now())
        all_results = []
        if self.config.get("direct_portals", False):
            print("\n[*] Checking direct employer feeds...")
            listings = collect_portals(self.config, self.last_run_stats, self._is_direct_job_url, self.audit)
            if listings:
                # Prefer verified employer links when an aggregator shares the same URL.
                all_results.append(pd.DataFrame(listings))

        # -------------------------------------------------------------
        # 1. Search Naukri, then fetch at most one page per native job ID.
        # -------------------------------------------------------------
        if use_firecrawl:
            print(f"\n[*] [Firecrawl v2] Naukri, {self.query_strategy} search, {self.naukri_hours}h")
            styles = ("exact", "relaxed") if self.query_strategy == "hybrid" else (self.query_strategy,)
            searches = [(title, style) for title in job_titles for style in styles]
            candidates = []
            for idx, (title, style) in enumerate(searches):
                if idx:
                    time.sleep(12.5)
                fc_df = self._scrape_with_firecrawl(title, location, limit=self.search_limit_per_role, style=style)
                if not fc_df.empty:
                    candidates.extend(fc_df.to_dict("records"))
            if candidates:
                fc_df = pd.DataFrame(self._prepare_naukri(candidates, location))
                fc_df["_source_engine"] = "firecrawl"
                all_results.append(fc_df)

        # -------------------------------------------------------------
        # 2. Local JobSpy Engine
        # -------------------------------------------------------------
        jobspy_titles = [] if self.portal_only else job_titles
        if jobspy_titles:
            print(f"\n[*] [JobSpy Engine] Querying direct feeds ({', '.join(platforms)})...")
        linkedin = any(str(p).lower() == "linkedin" for p in platforms)
        for idx, title in enumerate(jobspy_titles):
            self._wait_for_jobspy(idx == 0, linkedin)
            print(f"[*] [Scraping] Searching for '{title}' in '{location}' across {platforms}...")
            try:
                self.last_run_stats["queries_attempted"] += 1
                self.last_run_stats["jobspy_queries_attempted"] = self.last_run_stats.get("jobspy_queries_attempted", 0) + 1
                jobs_df = scrape_jobs(
                    site_name=platforms,
                    search_term=title,
                    location=location,
                    results_wanted=results_wanted,
                    hours_old=hours_old,
                    country_indeed=country_indeed,
                    fetch_description=True,
                    verbose=0
                )

                # 1. Inspect and record JobSpy per-platform errors
                if not isinstance(jobs_df, pd.DataFrame):
                    raise ValueError("JobSpy returned no results table")
                platform_errors = jobs_df.attrs.get("errors") or {}

                if platform_errors:
                    self.last_run_stats["jobspy_errors"] += len(platform_errors)
                    for err_platform, err_msg in platform_errors.items():
                        if linkedin and str(err_platform).lower() == "linkedin":
                            self._linkedin_throttled(err_msg)
                        print(f"   [!] JobSpy platform error on '{err_platform}' for '{title}': {err_msg}")

                # 2. Check whether at least one requested platform completed.
                has_rows = not jobs_df.empty
                requested_platforms = {str(p).lower() for p in platforms} if platforms else set()
                failed_platforms = {str(p).lower() for p in platform_errors.keys()}
                all_requested_failed = bool(requested_platforms and requested_platforms.issubset(failed_platforms))

                # 3. Process returned rows if any (never discard valid leads returned before a pagination/rate-limit error)
                if has_rows:
                    self.last_run_stats["jobspy_candidates"] += len(jobs_df)
                    valid_mask = jobs_df.apply(self._row_has_valid_direct_url, axis=1)
                    audit_ids = []
                    for (_, job), valid in zip(jobs_df.iterrows(), valid_mask):
                        direct = self._clean_http_url(job.get("job_url_direct"))
                        url = direct if direct and self._is_direct_job_url(direct) else job.get("job_url")
                        index = self.audit.add(
                            job.get("site", "JobSpy"), url=url, title=job.get("title", ""),
                            company=job.get("company", ""), location=job.get("location", ""),
                            searches=title, posting_id=job.get("id", ""),
                        )
                        if not valid:
                            self.audit.reject(index, "No supported direct posting URL")
                        audit_ids.append(index)
                    jobs_df = jobs_df.assign(_audit_id=audit_ids)
                    self.last_run_stats["dropped_unlisted_host"] = self.last_run_stats.get("dropped_unlisted_host", 0) + int((~valid_mask).sum())
                    clean_df = jobs_df[valid_mask].copy()
                    if not clean_df.empty:
                        clean_df["search_query"] = title
                        clean_df["_source_engine"] = "jobspy"
                        all_results.append(clean_df)
                        print(f"   -> Found {len(clean_df)} direct postings for '{title}'.")
                elif all_requested_failed:
                    print(f"   [!] All requested platforms failed with zero jobs returned for '{title}'.")
                else:
                    print(f"   -> No listings found for '{title}'.")

                # Only count processed tables. Partial results can contribute
                # leads but cannot by themselves confirm a clean zero.
                if not all_requested_failed or has_rows:
                    self.last_run_stats["jobspy_queries_successful"] += 1
                    if all_requested_failed:
                        self.last_run_stats["jobspy_queries_partial"] += 1

            except Exception as e:
                self.last_run_stats["jobspy_errors"] += 1
                if linkedin:
                    self._linkedin_throttled(e)
                print(f"   [!] Warning: Error while scraping '{title}': {str(e)}")

        if not all_results:
            print("[!] No job results collected from any platform.")
            return pd.DataFrame()

        combined_df = pd.concat(all_results, ignore_index=True)

        # Deduplicate based on canonical URL and cross-platform company/title/location
        print(f"\n[*] Direct job rows entering local filters: {len(combined_df)}")
        # Merge requirements across live copies before enforcing the experience ceiling.
        enriched_df = self._deduplicate_jobs(self._enrich_jobs(combined_df))
        self.audit.kept(enriched_df)
        if "lead_status" in enriched_df:
            # Keep the original order within each freshness group.
            enriched_df = enriched_df.sort_values(
                "lead_status", key=lambda s: s.str.contains("SEEN"), kind="stable"
            ).reset_index(drop=True)
        print(f"[*] Candidates after filtering and deduplication: {len(enriched_df)}")

        # Record exact per-engine retention statistics
        if "_source_engine" in enriched_df.columns:
            record_retention(enriched_df, self.last_run_stats, before_ai=True)

        return enriched_df

    @staticmethod
    def _tbs_for_hours(hours: int) -> str:
        """Maps a lookback window onto Firecrawl/Google 'tbs' freshness tokens."""
        if hours <= 24:
            return "qdr:d"
        if hours == 24 * 7:
            return "qdr:w"
        now = datetime.now()
        start = now - timedelta(hours=hours)
        return f"cdr:1,cd_min:{start:%m/%d/%Y},cd_max:{now:%m/%d/%Y}"

    def _scrape_with_firecrawl(self, title: str, location: str, limit: int = 4, *, style="exact") -> pd.DataFrame:
        """Run one search. Page requests are budgeted across all result sets."""
        headers = {
            "Authorization": f"Bearer {self.firecrawl_api_key}",
            "Content-Type": "application/json"
        }

        terms = f'"{title}" "{location}"' if style == "exact" else f"{title} {location}"
        payload: Dict[str, Any] = {
            "query": f"{terms} site:naukri.com/job-listings",
            "limit": limit,
            "tbs": self._tbs_for_hours(self.naukri_hours)
        }

        try:
            self.last_run_stats["queries_attempted"] = self.last_run_stats.get("queries_attempted", 0) + 1
            self.last_run_stats["fc_queries_attempted"] = self.last_run_stats.get("fc_queries_attempted", 0) + 1
            print(f"   [Firecrawl v2] {style} search for '{title}' in '{location}'...")
            res = requests.post(
                "https://api.firecrawl.dev/v2/search",
                headers=headers,
                json=payload,
                timeout=self.timeout
            )

            if res.status_code == 402:
                print("   [!] Firecrawl credits depleted (HTTP 402 Payment Required). Continuing with local JobSpy.")
                self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                return pd.DataFrame()

            if res.status_code == 429:
                retry_after = res.headers.get("Retry-After")
                wait_secs = int(retry_after) if retry_after and retry_after.isdigit() else 15
                print(f"   [!] Firecrawl rate limited (HTTP 429). Backing off {wait_secs}s before retrying once...")
                time.sleep(wait_secs)
                try:
                    res = requests.post(
                        "https://api.firecrawl.dev/v2/search",
                        headers=headers,
                        json=payload,
                        timeout=self.timeout
                    )
                except Exception as e:
                    print(f"   [!] Firecrawl retry request failed: {e}")
                    self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                    return pd.DataFrame()

            if res.status_code != 200:
                print(f"   [!] Firecrawl v2 returned status {res.status_code}: {res.text[:100]}")
                self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                return pd.DataFrame()

            # Attempt to decode JSON response safely
            try:
                raw_json = res.json()
            except Exception as e:
                print(f"   [!] Firecrawl response JSON decode failed: {e}")
                self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                return pd.DataFrame()

            if not isinstance(raw_json, dict):
                print(f"   [!] Firecrawl returned non-dictionary root JSON structure: {type(raw_json)}")
                self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                return pd.DataFrame()

            if raw_json.get("success") is False:
                err_msg = raw_json.get("error", "Unknown API error")
                print(f"   [!] Firecrawl API returned unsuccessful status: {err_msg}")
                self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                return pd.DataFrame()

            raw_data = raw_json.get("data")
            if raw_data is None:
                print("   [!] Firecrawl response missing or null 'data' container.")
                self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                return pd.DataFrame()

            if isinstance(raw_data, list):
                candidate_items = raw_data
            elif isinstance(raw_data, dict):
                if "web" in raw_data:
                    web_val = raw_data.get("web")
                    if not isinstance(web_val, list):
                        print(f"   [!] Firecrawl 'data.web' container is not a list: {type(web_val)}")
                        self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                        return pd.DataFrame()
                    candidate_items = web_val
                else:
                    # Valid empty dict structure with no search matches
                    candidate_items = []
            else:
                print(f"   [!] Firecrawl 'data' field has invalid container type: {type(raw_data)}")
                self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                return pd.DataFrame()

            # Strictly validate that all search result entries are valid dictionary objects
            for idx, item in enumerate(candidate_items):
                if not isinstance(item, dict):
                    print(f"   [!] Firecrawl search result entry #{idx} is not a dictionary: {type(item)}")
                    self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
                    return pd.DataFrame()

            items = candidate_items

            # Only increment fc_queries_successful after container and item schema validation succeed
            self.last_run_stats["fc_queries_successful"] = self.last_run_stats.get("fc_queries_successful", 0) + 1

            self.last_run_stats["fc_candidates"] += len(items)
            if not items:
                print("   -> No search results.")
                return pd.DataFrame()

            rows = []
            for item in items:
                url = item.get("url", "")
                title_raw = self.extractor._safe_str(item.get("title"))
                desc = self.extractor._safe_str(item.get("description"))

                if not self._is_direct_job_url(url) or not self._matches_host(urlsplit(url).hostname or "", "naukri.com"):
                    index = self.audit.add("Firecrawl", url=url, title=title_raw, searches=f"{title} ({style})")
                    self.audit.reject(index, "Not a direct Naukri posting URL")
                    self.last_run_stats["dropped_unlisted_host"] = self.last_run_stats.get("dropped_unlisted_host", 0) + 1
                    continue

                role, company = self._extract_clean_metadata(title_raw, url, "Naukri")
                _, _, city = header_fields(desc)
                confirmed_loc = self._extract_location_from_metadata(url, city or title_raw, default_loc=location)
                if confirmed_loc == "Location unconfirmed" and city:
                    confirmed_loc = explicit_city(city) or confirmed_loc

                rows.append({
                    "company": company,
                    "title": role,
                    "location": confirmed_loc,
                    "site": "Naukri",
                    "job_url": url,
                    "job_url_direct": url,
                    "description": f"{title_raw}\n\n{desc}",
                    "_search_title": title_raw,
                    "_search_style": style,
                    "date_posted": "Recent",
                    "search_query": title
                })

            print(f"   -> {len(items)} results, {len(rows)} direct Naukri links.")
            return pd.DataFrame(rows)

        except requests.exceptions.Timeout:
            print(f"   [!] Firecrawl request timed out after {self.timeout}s for '{title}'.")
            self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
            return pd.DataFrame()
        except Exception as e:
            print(f"   [!] Firecrawl Search Error: {str(e)}")
            self.last_run_stats["fc_errors"] = self.last_run_stats.get("fc_errors", 0) + 1
            return pd.DataFrame()

    def _fetch_naukri_page(self, url: str) -> str:
        """A failed detail request leaves the original search evidence available."""
        self.last_run_stats["fc_detail_attempts"] += 1
        try:
            response = requests.post(
                "https://api.firecrawl.dev/v2/scrape",
                headers={"Authorization": f"Bearer {self.firecrawl_api_key}"},
                json={"url": url, "formats": ["markdown"], "maxAge": 0},
                timeout=self.timeout,
            )
            response.raise_for_status()
            payload = response.json()
            data = payload.get("data") if isinstance(payload, dict) and payload.get("success") else None
            if not isinstance(data, dict):
                raise ValueError("missing page data")
            meta = data.get("metadata") or {}
            status = meta.get("statusCode", 200) if isinstance(meta, dict) else 0
            if status in (404, 410):
                return "This job has expired"
            markdown = data.get("markdown")
            if status != 200 or not isinstance(markdown, str) or not markdown.strip():
                raise ValueError(f"no usable page (status {status})")
            if re.search(r"(?im)^\s*#?\s*(?:access denied|verify you are human|just a moment\b)", markdown):
                raise ValueError("access challenge")
            validate_detail_page(url, meta, markdown)
            self.last_run_stats["fc_markdown_hits"] += 1
            return markdown.strip()
        except (requests.RequestException, ValueError) as exc:
            self.last_run_stats["fc_detail_errors"] += 1
            print(f"   [!] Naukri page unavailable ({exc}). Using search excerpt.")
            return ""

    def _naukri_checks(self, row, variants, target):
        """Return initial exclusions and whether fresh evidence could resolve all of them."""
        title = row.get("title", "")
        city = row.get("location")
        exp = self._extract_naukri_slug_experience(row.get("job_url", ""))
        upper = self.config.get("max_range_ceiling_years", 3 if self.max_experience_years <= 2 else None)
        wrong_city = self._wrong_city(city, target)
        senior = self.max_experience_years <= 2 and self._is_senior_title(title)
        checks = []
        if wrong_city:
            checks.append(f"City {city} outside {target}")
        if senior:
            checks.append(f"Excluded title: {title}")
        wide = False
        if exp and not self._within_ceiling(exp, self.max_experience_years, upper):
            low, high = map(int, re.findall(r"\d+", exp))
            if low > self.max_experience_years:
                checks.append(f"Minimum {low} exceeds {self.max_experience_years} years")
                return checks, False
            checks.append(f"Upper end {high} exceeds {upper} years")
            if low != 0 or high > 5:
                return checks, False
            wide = True
        if senior or not checks:
            return checks, False

        # The short display title can stop at the first dash before "Freelance".
        # A freelance clue earns a check, never an assumption about work location.
        hints = [verification_hints(v.get("description", "")) for v in variants]
        remote = any(r for r, _ in hints)
        fresher = any(f for _, f in hints)
        return checks, (not wrong_city or remote) and (not wide or fresher or remote)

    def _prepare_naukri(self, candidates: list[dict], location: str) -> list[dict]:
        """Share one detail request across queries and roles, keeping original apply URLs."""
        groups = {}
        for row in candidates:
            groups.setdefault(self._resolve_row_canonical_url(row), []).append(row)
        self.last_run_stats["fc_unique_ids"] = len(groups)
        print(f"[*] Naukri: {len(groups)} distinct postings across {len(candidates)} direct hits.")
        remaining = dict.fromkeys(self.config.get("job_titles", ["Data Analyst"]), self.detail_limit_per_role)
        verification_left = self.verification_limit
        prepared = []

        def representative(variants):
            return max(variants, key=lambda v: (
                bool(self._extract_naukri_slug_experience(v.get("job_url", ""))),
                not self._is_invalid_company(v.get("company", "")),
                len(v.get("description", "")),
            ))

        selected = {key: representative(rows) for key, rows in groups.items()}
        decisions = {key: self._naukri_checks(selected[key], rows, location) for key, rows in groups.items()}

        def priority(key):
            # Spend the page budget on unseen, on-topic titles first. Synonyms
            # can still reach the AI filter even with no literal title overlap.
            matches = any(set(re.findall(r"\w+", v.get("search_query", "").lower()))
                          & set(re.findall(r"\w+", v.get("_search_title", v.get("title", "")).lower())) for v in groups[key])
            return bool(decisions[key][0]), key in self.seen_jobs, not matches

        for key in sorted(groups, key=priority):
            variants = groups[key]
            row = selected[key]
            url = row.get("job_url", "")
            checks, verify = decisions[key]
            index = self.audit.add(
                "Naukri", posting_id=key.rsplit("-", 1)[-1], url=url,
                title=row.get("_search_title", row.get("title", "")), company=row.get("company", ""),
                location=row.get("location", ""), range=self._extract_naukri_slug_experience(url) or "",
                searches=" | ".join(f"{v.get('search_query', '')} ({v.get('_search_style', '')})" for v in variants),
                hits=len(variants), initial_checks=" | ".join(checks),
            )
            for v in variants:
                v["_audit_id"] = index
            role = next((v["search_query"] for v in variants if remaining.get(v.get("search_query"), 0)), None)
            if not self.deep_scrape or row.get("site") != "Naukri":
                self.audit.update(index, page_check="Snippets only")
            elif checks and not verify:
                self.audit.update(index, page_check="Skipped by initial checks")
            elif not role or (verify and not verification_left):
                self.audit.update(index, page_check="Verification limit" if verify and not verification_left else "Role limit")
            else:
                remaining[role] -= 1
                if verify:
                    verification_left -= 1
                    self.last_run_stats["fc_verification_attempts"] += 1
                kind = "Verification" if verify else "Standard"
                try:
                    page = self._fetch_naukri_page(url)
                except InvalidPostingPage as exc:
                    self.last_run_stats["fc_identity_mismatches"] += 1
                    self.audit.update(index, page_check=f"{kind} rejected", evidence=str(exc))
                    self.audit.reject(index, f"Invalid Naukri page: {exc}")
                    print(f"   [!] Skipping mismatched Naukri page: {exc}")
                    continue
                self.audit.update(index, page_check=kind if page else f"{kind} failed")
                if page:
                    page_title, company, cities = header_fields(page)
                    if cities:
                        actual = self._extract_location_from_metadata("", cities, location)
                        if actual == "Location unconfirmed":
                            actual = explicit_city(cities)
                        if actual:
                            row["location"] = actual
                    if page_title:
                        row["title"] = page_title
                    if company and not self._is_invalid_company(company):
                        row["company"] = company
                    row["description"] = page
                    row["_posted_age"] = posted_age(page)
                    remote, entry, inactive = page_evidence(page)
                    row["_remote_verified"] = remote
                    row["_entry_verified"] = entry if verify else ""
                    row["_inactive"] = inactive
                    evidence = [s for s in (cities, "Remote confirmed" if remote else "",
                                             entry, "Inactive" if inactive else "") if s]
                    self.audit.update(index, title=page_title or row.get("_search_title") or row["title"],
                                      company=row["company"], location=row.get("location", ""),
                                      evidence=" | ".join(evidence))
                    prepared.append(row)
                    continue
            # A numeric-only duplicate must not erase an exclusion from the full
            # URL if verification was unavailable. For eligible IDs keep multiple
            # snippets so a closed first copy cannot hide an open second copy.
            prepared.extend([row] if checks else variants)
        return prepared

    @staticmethod
    def _matches_host(host: str, target_domain: str) -> bool:
        """Strict domain boundary check: matches target_domain or its subdomains."""
        return host == target_domain or host.endswith("." + target_domain)

    @staticmethod
    def _clean_http_url(val: Any) -> Optional[str]:
        """Returns string URL if valid non-empty http(s) string with valid hostname, else None."""
        if not isinstance(val, str):
            return None
        val = val.strip()
        if not val:
            return None
        try:
            parsed = urlsplit(val)
            if parsed.scheme.lower() in ("http", "https") and parsed.hostname:
                return val
        except Exception:
            return None
        return None

    # Dedicated ATS platforms with required individual job page path patterns
    KNOWN_ATS_JOB_PATTERNS = {
        "greenhouse.io": r'/[a-zA-Z0-9_-]+/jobs/\d+',
        "lever.co": r'/[a-zA-Z0-9_-]+/[0-9a-fA-F-]{8,}(?:/apply)?',
        "myworkdayjobs.com": r'(?:/[a-zA-Z0-9_.-]+){1,3}/job/(?:[^/]+/)?[a-zA-Z0-9_.-]*[a-zA-Z0-9_-]',
        "myworkdaysite.com": r'(?:/[a-zA-Z0-9_.-]+){1,3}/job/(?:[^/]+/)?[a-zA-Z0-9_.-]*[a-zA-Z0-9_-]',
        "smartrecruiters.com": r'/[a-zA-Z0-9_-]+/\d{8,}(?:-[a-zA-Z0-9_-]+)?',
        "ashbyhq.com": r'/[a-zA-Z0-9_-]+/[a-zA-Z0-9_-]{8,}(?:/application)?',
        "taleo.net": r'/careersection/[^/]+/jobdetail\.ftl',
        "icims.com": r'/jobs/\d+/(?:[a-zA-Z0-9_-]+/)?job',
        "keka.com": r'/careers/jobdetails/[a-zA-Z0-9_-]+',
        "workable.com": r'(?:/[a-zA-Z0-9_-]+)?/j/[0-9a-zA-Z]{6,}',
    }

    # Enterprise career portals with required individual job page patterns
    KNOWN_ENTERPRISE_PORTALS = {
        "careers.google.com": r'/jobs/results/\d+(?:-[a-zA-Z0-9_-]+)?',
        "amazon.jobs": r'(?:/[a-zA-Z]{2})?/jobs/\d+(?:/[a-zA-Z0-9_-]+)?',
        "careers.microsoft.com": r'(?:/professionals|/careers)?(?:/[a-zA-Z]{2}(?:/[a-zA-Z]{2})?)?/job/\d+(?:/[a-zA-Z0-9_-]+)?',
        "wipro.com": r'/job/[^/]+/\d+(?:-[a-zA-Z_]+)?',
        "hcltech.com": r'/job/[^/]+/\d+(?:-[a-zA-Z_]+)?',
        "hsbc.com": r'/job/[^/]+/\d+',
        "micron.com": r'(?:/careers)?/job/\d+',
        "trinet.com": r'(?:/careers)?/job/\d+',
        "pepsicojobs.com": r'/jobs/\d+/(?:[a-zA-Z0-9_-]+/)?job',
        "infor.com": r'/postings/[0-9a-fA-F-]{36}',
        "oraclecloud.com": r'/hcmUI/CandidateExperience/[a-zA-Z]{2}/sites/[^/]+/requisitions/preview/\d+',
        "deloitte.com": r'/(?:[a-zA-Z]{2}_[a-zA-Z]{2}/)?careersUSI/JobDetail/[^/]+/\d+',
        "ttcportals.com": r'/jobs/\d+-[a-zA-Z0-9_-]+',
    }

    def _row_has_valid_direct_url(self, r: Any) -> bool:
        """Checks if either job_url_direct or job_url is a valid direct job listing."""
        u_direct = self._clean_http_url(r.get("job_url_direct"))
        u_job = self._clean_http_url(r.get("job_url"))
        return bool(
            (u_direct and self._is_direct_job_url(u_direct)) or
            (u_job and self._is_direct_job_url(u_job))
        )

    def _is_direct_job_url(self, url: str) -> bool:
        """
        Validates whether a URL points directly to an individual job application page.
        Fail-closed default: rejects unknown hosts, search pages, non-job paths, and trailing garbage.
        """
        clean_url = self._clean_http_url(url)
        if not clean_url:
            return False

        try:
            parsed = urlsplit(clean_url)
            query_params = parse_qs(parsed.query)
        except Exception:
            return False

        host = (parsed.hostname or "").lower()
        path = parsed.path.rstrip('/')
        u_lower = clean_url.lower()

        disallowed_patterns = [
            "-jobs-in-", "-vacancies-in-", "/jobs-in-", "job-vacancies",
            "/jobs/search", "/jobs/collections", "/jobs?q=", "/cmp/",
            "tcs-power-bi-jobs", "analyst-jobs", "developer-jobs",
            "/jobs-search", "/jobs?search="
        ]
        if any(bad in u_lower for bad in disallowed_patterns):
            return False

        # 1. Naukri Direct Job (requires numeric ID at end of path)
        if self._matches_host(host, "naukri.com"):
            return bool(re.fullmatch(r'/job-listings-(?:[a-zA-Z0-9_-]+-)?\d{10,14}', path))

        # 2. LinkedIn Direct Job
        if self._matches_host(host, "linkedin.com"):
            return bool(re.fullmatch(r'/jobs/view/(?:[a-zA-Z0-9_-]+-)?\d+', path))

        # 3. Indeed Direct Job (validates full hex token on viewjob path or direct hash slug; supports .com and .co.in)
        if self._matches_host(host, "indeed.com") or self._matches_host(host, "indeed.co.in"):
            jk_vals = query_params.get("jk", [])
            has_valid_jk = bool(jk_vals and re.fullmatch(r'[a-f0-9]{16}', jk_vals[0], re.I))
            is_viewjob_path = bool(re.fullmatch(r'/(?:m/)?viewjob|/rc/clk', path))
            is_direct_slug = bool(re.fullmatch(r'/job/[a-zA-Z0-9_-]+-[a-f0-9]{16}', path))
            return (has_valid_jk and is_viewjob_path) or is_direct_slug

        # 4. Glassdoor Direct Job
        if self._matches_host(host, "glassdoor.com") or self._matches_host(host, "glassdoor.co.in"):
            jl_vals = query_params.get("jl", [])
            has_valid_jl = bool(jl_vals and re.fullmatch(r'\d+', jl_vals[0]))
            is_listing_path = bool(re.fullmatch(r'/job-listing/[a-zA-Z0-9_-]+', path))
            is_htm_path = bool(re.fullmatch(r'/job/[a-zA-Z0-9_-]+\.htm', path, re.I))
            return (has_valid_jl and is_listing_path) or is_htm_path

        # 5. ZipRecruiter & ZipApply Direct Job
        if self._matches_host(host, "ziprecruiter.com"):
            return bool(
                re.fullmatch(r'/jobs/(?:[a-zA-Z0-9_-]*/)?\d+', path) or
                re.fullmatch(r'/job/[a-zA-Z0-9_-]+/[a-zA-Z0-9_-]+', path) or
                re.fullmatch(r'/c/[a-zA-Z0-9_-]+/job/[a-zA-Z0-9_-]+', path) or
                re.fullmatch(r'/k/job/[a-zA-Z0-9_-]+', path)
            )
        if self._matches_host(host, "zipapply.com"):
            return bool(re.fullmatch(r'/(?:job|jobs|apply)/[a-zA-Z0-9_-]+', path))

        # 6. BambooHR (query id validation or numeric career path)
        if self._matches_host(host, "bamboohr.com"):
            if re.fullmatch(r'/careers/\d+', path):
                return True
            id_vals = query_params.get("id", [])
            if path == '/jobs/view.php' and id_vals and re.fullmatch(r'\d+', id_vals[0]):
                return True
            return False

        # 7. Accenture (requires job id query parameter)
        if self._matches_host(host, "accenture.com"):
            id_vals = query_params.get("id", [])
            return bool(
                id_vals and re.fullmatch(r'[a-zA-Z0-9_-]+', id_vals[0]) and
                re.fullmatch(r'/(?:[a-zA-Z]{2}-[a-zA-Z]{2}/)?careers/jobdetails', path, re.IGNORECASE)
            )

        # 8. Infosys (requires jobReferenceCode query parameter)
        if self._matches_host(host, "infosys.com"):
            ref_vals = query_params.get("jobReferenceCode", [])
            return bool(
                ref_vals and re.fullmatch(r'[a-zA-Z0-9_-]+', ref_vals[0]) and
                re.fullmatch(r'/jobdesc', path, re.IGNORECASE)
            )

        # 9. Njoyn ATS (requires page=jobdetails and JobID parameter)
        if self._matches_host(host, "njoyn.com"):
            page_vals = query_params.get("page", [])
            job_vals = query_params.get("JobID", [])
            return bool(
                page_vals == ["jobdetails"] and job_vals and
                re.fullmatch(r'[a-zA-Z0-9_-]+', job_vals[0]) and
                re.fullmatch(r'/corp/xweb/XWeb\.asp', path, re.IGNORECASE)
            )

        if host in GREENHOUSE_PAGES:
            ids = query_params.get("gh_jid", [])
            return (parsed.scheme == "https" and path == GREENHOUSE_PAGES[host]
                    and len(ids) == 1 and bool(re.fullmatch(r"[0-9]+", ids[0])))

        # 10. Dedicated ATS Providers
        for ats_domain, pattern in self.KNOWN_ATS_JOB_PATTERNS.items():
            if self._matches_host(host, ats_domain):
                if ats_domain == "taleo.net":
                    job_vals = query_params.get("job", [])
                    has_valid_job = bool(job_vals and re.fullmatch(r'\d+', job_vals[0]))
                    return has_valid_job and bool(re.fullmatch(pattern, path, re.IGNORECASE))
                return bool(re.fullmatch(pattern, path, re.IGNORECASE))

        # 11. Enterprise Portals
        for portal_domain, pattern in self.KNOWN_ENTERPRISE_PORTALS.items():
            if self._matches_host(host, portal_domain):
                return bool(re.fullmatch(pattern, path, re.IGNORECASE))

        return False

    CITY_ALIASES = {"bangalore": "bengaluru", "gurgaon": "gurugram", "secunderabad": "hyderabad"}
    GENERAL_LOCATIONS = {"india", "hybrid", "remote", "location unconfirmed", ""}

    @classmethod
    def _city_key(cls, value):
        name = (value or "").split(",")[0].strip().lower()
        return cls.CITY_ALIASES.get(name, name)

    @classmethod
    def _wrong_city(cls, actual, target):
        city, wanted = cls._city_key(actual), cls._city_key(target)
        return (wanted not in cls.GENERAL_LOCATIONS and city not in cls.GENERAL_LOCATIONS
                and city != wanted)

    def _extract_location_from_metadata(self, url: str, text: str, default_loc: str) -> str:
        """A city on the listing URL outranks search text and navigation links."""
        wanted = self._city_key(default_loc)
        cities = (self.KNOWN_CITIES | {wanted}) - self.GENERAL_LOCATIONS
        ordered = sorted(cities, key=lambda city: (self._city_key(city) != wanted, city))
        path = urlsplit(url).path.replace("-", " ").lower()
        label = re.split(r"\bjobs\s+in\b", text, maxsplit=1, flags=re.I)[0].lower()
        for source in (path, label):
            for city in ordered:
                if re.search(rf'\b{re.escape(city)}\b', source):
                    return city.title()
        return "Location unconfirmed"

    def _extract_clean_metadata(self, raw_title: str, url: str, site: str) -> Tuple[str, str]:
        """Extracts clean Role Title and actual Company Name from the URL and title text."""
        role = raw_title
        company = "Hiring Company"

        if site == "Naukri":
            path = urlsplit(url).path.rstrip('/')
            m = re.search(r'/job-listings-(.+?)-\d{10,14}$', path)
            if m:
                slug = m.group(1).lower()
                slug = re.sub(r'-\d+(?:-to-|-)\d+-years?', '', slug)
                tokens = slug.split('-')

                # The displayed title can be more specific than the search term,
                # e.g. "SQL Server Developer (Fresher)" for "SQL Developer".
                displayed = re.findall(r"[a-z0-9]+", raw_title.split(" - ")[0].lower())
                if raw_title.rstrip().endswith(("...", "…")):
                    # A truncated two-part title may contain a specialization
                    # followed by an entry marker that was cut off in search.
                    visible = re.findall(r"[a-z0-9]+", raw_title.lower())
                    if tokens[:len(visible)] == visible:
                        displayed = visible
                prefixes = sorted([displayed, *self.role_prefixes], key=len, reverse=True)
                start_idx = next((len(prefix) for prefix in prefixes
                                  if prefix and tokens[:len(prefix)] == prefix), 0)
                while start_idx < len(tokens) and tokens[start_idx] in self.ROLE_KEYWORDS:
                    start_idx += 1

                end_idx = len(tokens)
                while end_idx > start_idx and (tokens[end_idx-1] in self.KNOWN_CITIES or tokens[end_idx-1] in ['hiring', 'opening', 'job', 'jobs']):
                    end_idx -= 1

                # Some titles end in a city repeated after the company in the URL.
                # Only strip it when both the displayed suffix and the slug agree.
                suffix = raw_title.rsplit(" - ", 1)[-1].strip().lower()
                if (start_idx + 1 < end_idx and suffix in self.KNOWN_CITIES
                        and tokens[start_idx] == suffix and suffix in tokens[end_idx:]):
                    start_idx += 1
                company_tokens = tokens[start_idx:end_idx]
                deduped_tokens = []
                for t in company_tokens:
                    if t not in deduped_tokens and t != 'hiring':
                        deduped_tokens.append(t)

                if deduped_tokens:
                    candidate_co = ' '.join(deduped_tokens).title()
                    if candidate_co.lower() not in self.KNOWN_CITIES:
                        company = candidate_co

            cleaned = re.sub(r'\s*-\s*\d+\s*(?:to|-)\s*\d+\s*years?.*$', '', raw_title, flags=re.I).strip()
            cleaned = re.sub(r'\s*[-|]\s*Naukri\.com.*$', '', cleaned, flags=re.I).strip()
            parts = [p.strip() for p in cleaned.split(' - ')]
            fresher_markers = ("fresher", "intern", "internship", "junior", "trainee", "entry level")
            if len(parts) >= 2 and parts[0].lower() in ["fresher", "intern", "junior", "sr"]:
                role = f"{parts[0]} {parts[1]}"
            elif len(parts) >= 2 and parts[1].lower() in fresher_markers:
                role = f"{parts[0]} ({parts[1]})"
            elif parts:
                role = parts[0]

        elif site == "LinkedIn":
            m = re.search(r'/jobs/view/([^/?]+)', url)
            if m and "-at-" in m.group(1):
                slug_parts = m.group(1).split("-at-")
                role = slug_parts[0].replace("-", " ").title()
                co_part = re.sub(r'-\d+$', '', slug_parts[1]).replace("-", " ").title()
                company = co_part
            else:
                cleaned = re.sub(r'\s*[-|]\s*LinkedIn.*$', '', raw_title, flags=re.I).strip()
                if " at " in cleaned:
                    parts = cleaned.split(" at ", 1)
                    role = parts[0].strip()
                    company = parts[1].split(" - ")[0].strip()
                elif " hiring " in cleaned:
                    parts = cleaned.split(" hiring ", 1)
                    company = parts[0].strip()
                    role = parts[1].split(" in ")[0].strip()

            company = self._LINKEDIN_CITY_SUFFIX_RE.sub('', company).strip()

        else:
            role = raw_title.split(" - ")[0].strip()

        return role, company

    def _is_invalid_company(self, company: str) -> bool:
        """Checks if company name is a placeholder, city, or blank."""
        if not company or len(company) < 2:
            return True
        c_lower = company.lower().strip()
        if c_lower in self.KNOWN_CITIES or c_lower in ["hiring company", "company", "unknown company"]:
            return True
        if any(f"{city}," in c_lower for city in self.KNOWN_CITIES):
            return True
        return False

    def _extract_naukri_slug_experience(self, url: str) -> Optional[str]:
        """
        Finding 1 Fix: Extracts authoritative ground-truth experience range from Naukri URL slug.
        e.g., ...careernet-hyderabad-5-to-8-years-120626011886 -> '5 - 8 Years'
        """
        try:
            parsed = urlsplit((url or "").strip())
            host = (parsed.hostname or "").lower()
            if not self._matches_host(host, "naukri.com"):
                return None
            path = parsed.path.rstrip('/')
            m = re.search(r'-(\d{1,2})(?:-to-|-)(\d{1,2})-years?-', path.lower())
            if m:
                return f"{m.group(1)} - {m.group(2)} Years"
        except Exception:
            return None
        return None

    @staticmethod
    def _naukri_posted_date(url: str) -> Optional[datetime]:
        """
        Decodes the DDMMYY creation date prefix embedded in Naukri trailing job IDs.
        e.g., job-listings-...-150225005334 -> 15-02-25 (Feb 15, 2025).
        Returns datetime object if valid calendar date, else None.
        """
        try:
            parsed = urlsplit(url.strip())
            host = (parsed.hostname or "").lower()
            if not (host == "naukri.com" or host.endswith(".naukri.com")):
                return None
            path = parsed.path.rstrip('/')
            m = re.search(r'-(\d{6})\d{4,8}$', path)
            if not m:
                return None
            return datetime.strptime(m.group(1), "%d%m%y")
        except Exception:
            return None

    def _within_ceiling(self, exp_str: str, max_years: int = 2, max_upper_years: Optional[float] = None) -> bool:
        """
        Gates rows against max experience ceiling.
        Evaluates numeric experience ranges and standalone values first (using range-blanking
        so upper bounds of valid ranges are never mistaken for standalone minimums),
        then checks word-bounded fresher/entry-level tokens.
        If max_upper_years is provided, also rejects ranges where the upper bound exceeds it.
        """
        if not exp_str or exp_str in ["Not Specified", "General Requirements"]:
            return True

        if ";" in exp_str:
            # A years entry on one copy must not hide a second minimum in months.
            return all(self._within_ceiling(part.strip(), max_years, max_upper_years)
                       for part in exp_str.split(";"))
        remaining = exp_str.lower()
        min_years_found: List[float] = []

        # 1. Mixed unit ranges: "6 months to 1 year" or "1 year to 36 months"
        for m in self._MIXED_MO_TO_YR_RE.finditer(remaining):
            low = float(m.group(1)) / 12.0
            high = float(m.group(2))
            min_years_found.append(low)
            if max_upper_years is not None and high > max_upper_years:
                return False
        remaining = self._MIXED_MO_TO_YR_RE.sub(" ", remaining)

        for m in self._MIXED_YR_TO_MO_RE.finditer(remaining):
            low = float(m.group(1))
            high = float(m.group(2)) / 12.0
            min_years_found.append(low)
            if max_upper_years is not None and high > max_upper_years:
                return False
        remaining = self._MIXED_YR_TO_MO_RE.sub(" ", remaining)

        # 2. Year ranges: "0 - 2 Years", "5-8 years", "1+ to 4 years", "3–5 YOE"
        for m in self._YR_RANGE_RE.finditer(remaining):
            low = float(m.group(1))
            high = float(m.group(2))
            min_years_found.append(low)
            if max_upper_years is not None and high > max_upper_years:
                return False
        remaining = self._YR_RANGE_RE.sub(" ", remaining)

        # 3. Standalone / Plus Years: "5+ years", "2 yrs", "4 YOE"
        for m in self._YR_SINGLE_RE.finditer(remaining):
            min_years_found.append(float(m.group(1)))
        remaining = self._YR_SINGLE_RE.sub(" ", remaining)

        # 4. Month ranges & Standalone Months (only when no year requirement was found)
        if not min_years_found:
            for m in self._MO_RANGE_RE.finditer(remaining):
                low = float(m.group(1)) / 12.0
                high = float(m.group(2)) / 12.0
                min_years_found.append(low)
                if max_upper_years is not None and high > max_upper_years:
                    return False
            remaining = self._MO_RANGE_RE.sub(" ", remaining)

            for m in self._MO_SINGLE_RE.finditer(remaining):
                min_years_found.append(float(m.group(1)) / 12.0)

        if min_years_found:
            return max(min_years_found) <= max_years

        # 5. Word-bounded fresher/intern check when no numeric requirement is present
        if self._FRESHER_WORD_RE.search(exp_str.lower()):
            return True

        return True

    SENIOR_TITLE_PATTERN = re.compile(
        r'\b(?:sr\.?|senior|lead|principal|architect|manager|head|director|vp)\b',
        re.IGNORECASE
    )

    NON_SENIOR_FALSE_POSITIVES_RE = re.compile(
        r'\b(?:lead\s+generation|lead\s+gen)\b',
        re.IGNORECASE
    )

    EXCLUDED_TITLE_PATTERN = re.compile(
        r'\b(?:'
        r'receptionist|front\s+desk|front\s+office|'
        r'customer\s+service|voice\s+process|telecaller|telecalling|bpo|call\s+center|'
        r'people\s+operations|hr\s+intern|recruiter|talent\s+acquisition|'
        r'sme\b|subject\s+matter\s+expert|'
        r'package\s+consultant|consultant\b|'
        r'engineer\s+(?:ii|iii|2|3)|analyst\s+(?:ii|iii|2|3)|'
        r'(?:service\s+desk\s+)?(?:analyst\s+)?l[2-9]\b|level\s+[2-9]\b|'
        r'sap\s+vss|openstack'
        r')\b',
        re.IGNORECASE
    )

    CLOSED_JOB_PATTERN = re.compile(
        r'\b(?:'
        r'no\s+longer\s+accepting\s+applications|'
        r'not\s+accepting\s+applications|'
        r'applications\s+are\s+closed|'
        r'applications\s+have\s+closed|'
        r'this\s+job\s+is\s+closed|'
        r'this\s+job\s+has\s+expired|'
        r'job\s+posting\s+has\s+expired|'
        r'posting\s+is\s+no\s+longer\s+active|'
        r'position\s+has\s+been\s+filled'
        r')\b',
        re.IGNORECASE
    )

    def _is_senior_title(self, title: str, url: str = "", company: str = "") -> bool:
        """
        Detects senior, lead, management, or explicitly off-domain titles.
        Ignores url and company so company names in URL slugs never cause false drops.
        Only strips non-seniority phrases ('lead generation', 'lead gen') before matching.
        """
        clean_title = (title or "").replace("-", " ").replace("_", " ").lower()
        clean_title = self.NON_SENIOR_FALSE_POSITIVES_RE.sub(" ", clean_title)
        if bool(self.SENIOR_TITLE_PATTERN.search(clean_title)):
            return True
        # Allow entry-level consultant roles (e.g. Graduate Data Analytics Consultant, Associate Consultant)
        if re.search(r'\b(?:associate|graduate|trainee|junior|entry[\s-]level)\s+(?:[a-z]+\s+)*consultant\b', clean_title):
            return False
        if bool(self.EXCLUDED_TITLE_PATTERN.search(clean_title)):
            return True
        return False

    def _resolve_row_canonical_url(self, row: Any) -> str:
        """Resolves and canonicalizes the best direct URL for a DataFrame row."""
        u_direct = self._clean_http_url(row.get("job_url_direct"))
        u_job = self._clean_http_url(row.get("job_url"))
        if u_direct and self._is_direct_job_url(u_direct):
            raw_url = u_direct
        elif u_job and self._is_direct_job_url(u_job):
            raw_url = u_job
        else:
            raw_url = u_direct or u_job or ""
        return canonicalize_job_url(raw_url) if raw_url else ""

    def _deduplicate_jobs(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Removes duplicate postings using two-stage deduplication:
        1. Exact canonical URL match (preserving distinct ?jk= / ATS query IDs while collapsing UTM variants).
        2. Cross-platform (clean_company, clean_title, clean_location) match so identical requisitions
           scraped across different job boards (e.g. Naukri vs LinkedIn) are deduplicated, while
           preserving multiple distinct openings from the same company on the same board.
        """
        if df.empty:
            return df

        work_df = df.copy()
        # Prefer a usable description over a blank duplicate, regardless of query order.
        if "review_reason" in work_df:
            work_df = work_df.sort_values("review_reason", key=lambda col: col.ne(""), kind="stable")
        if "_posting_key" in work_df:
            duplicate = work_df["_posting_key"].ne("") & work_df["_posting_key"].duplicated()
            for index in work_df.loc[duplicate].get("_audit_id", []):
                self.audit.reject(index, "Duplicate posting ID or URL")
            work_df = work_df.loc[~duplicate].drop(columns=["_posting_key"])
        work_df["_canon_url"] = work_df.apply(self._resolve_row_canonical_url, axis=1)

        # Stage 1: Deduplicate rows sharing the exact same non-empty canonical URL
        has_url_mask = work_df["_canon_url"] != ""
        if has_url_mask.any():
            url_dups = work_df[has_url_mask].duplicated(subset=["_canon_url"], keep="first")
            drop_indices = url_dups[url_dups].index
            for index in work_df.loc[drop_indices].get("_audit_id", []):
                self.audit.reject(index, "Duplicate posting ID or URL")
            work_df.drop(index=drop_indices, inplace=True)

        # Stage 2: Cross-platform deduplication on (clean_company, clean_title, clean_location)
        work_df["clean_company"] = work_df["company"].fillna("").astype(str).str.strip().str.lower()
        work_df["clean_title"] = work_df["title"].fillna("").astype(str).str.strip().str.lower()
        work_df["clean_location"] = work_df["location"].fillna("").astype(str).str.strip().str.lower()

        def _extract_host(c_url: str) -> str:
            if not c_url:
                return ""
            try:
                return (urlsplit(c_url).hostname or "").lower()
            except Exception:
                return ""

        work_df["_host"] = work_df["_canon_url"].apply(_extract_host)

        seen_triplets: Dict[Tuple[str, str, str], str] = {}
        drop_stage2 = []
        for idx, row in work_df.iterrows():
            co = row["clean_company"]
            ti = row["clean_title"]
            loc = row["clean_location"]
            host = row["_host"]
            canon_u = row["_canon_url"]

            # Distinct employer requisitions can share every display field.
            # Only a canonical URL match is strong enough to collapse them.
            if row.get("_source_engine") == "portal":
                continue
            if not co or not ti:
                continue

            triplet = (co, ti, loc)
            if triplet not in seen_triplets:
                seen_triplets[triplet] = host
            else:
                first_host = seen_triplets[triplet]
                if not canon_u or not first_host or host != first_host:
                    self.audit.reject(row.get("_audit_id"), "Same company, title and location on another platform")
                    drop_stage2.append(idx)

        if drop_stage2:
            work_df.drop(index=drop_stage2, inplace=True)

        work_df.drop(
            columns=["clean_company", "clean_title", "clean_location", "_canon_url", "_host"],
            inplace=True
        )
        return work_df.copy()

    def _enrich_jobs(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Parse descriptions to extract skills, experience, and clean apply links.
        Applies:
        - Senior title & slug heuristic gate (<= 2 YOE ceiling)
        - Description requirements plus Naukri slug experience evidence
        - Post-fetch experience ceiling gate (<= max_experience_years)
        - Cross-run freshness tracker (🟢 NEW vs ⚪ SEEN) via canonicalize_job_url()
        """
        enriched_rows = []
        candidates = []
        max_upper = self.config.get("max_range_ceiling_years", 3.0 if self.max_experience_years <= 2 else None)
        observations = {}
        now = datetime.now()
        today = now.date()

        for _, row in df.iterrows():
            job_dict = row.to_dict()
            audit_id = job_dict.get("_audit_id")
            job_dict.pop("_search_style", None)
            search_title = job_dict.pop("_search_title", None)
            page_age = job_dict.pop("_posted_age", None)
            # Mixed-source concatenation fills missing booleans with NaN (truthy).
            remote = job_dict.pop("_remote_verified", False) is True
            entry = self.extractor._safe_str(job_dict.pop("_entry_verified", ""))
            inactive = job_dict.pop("_inactive", False) is True

            u_direct = self._clean_http_url(row.get("job_url_direct"))
            u_job = self._clean_http_url(row.get("job_url"))
            if u_direct and self._is_direct_job_url(u_direct):
                final_url_str = u_direct
            elif u_job and self._is_direct_job_url(u_job):
                final_url_str = u_job
            else:
                final_url_str = u_direct or u_job or ""

            # Date-only IDs approximate creation time. A fresh detail page may
            # explicitly report a more recent posting, e.g. a renewed vacancy.
            naukri_date = None
            date_status = None
            final_host = (urlsplit(final_url_str).hostname or "").lower() if final_url_str else ""
            if self._matches_host(final_host, "naukri.com"):
                if self.clean_naukri:
                    job_dict["description"] = clean_listing(self.extractor._safe_str(job_dict.get("description")))
                if job_dict.get("site") == "Naukri":
                    city = self.extractor._safe_str(job_dict.get("location"))
                    target = self.config.get("location", "Hyderabad")
                    if not remote and self._wrong_city(city, target):
                        self.last_run_stats["dropped_location_naukri"] += 1
                        self.audit.reject(audit_id, f"{city} outside {target}, remote work unconfirmed")
                        continue
                    if self._is_invalid_company(self.extractor._safe_str(job_dict.get("company"))):
                        self.last_run_stats["dropped_invalid_company"] += 1
                        self.audit.reject(audit_id, "Missing or invalid company")
                        continue
                naukri_date = self._naukri_posted_date(final_url_str)
                if naukri_date and naukri_date.date() > today:
                    self.last_run_stats["dropped_future_naukri"] += 1
                    self.audit.reject(audit_id, f"Future date in posting ID: {naukri_date.date()}")
                    continue
                if pd.notna(page_age):
                    if page_age > timedelta(hours=self.naukri_hours):
                        self.last_run_stats["dropped_stale_naukri"] += 1
                        self.audit.reject(audit_id, f"Page age {page_age} exceeds {self.naukri_hours} hours")
                        continue
                    naukri_date = now - page_age
                    date_status = "relative"
                elif naukri_date is not None:
                    if naukri_date.date() < (now - timedelta(hours=self.naukri_hours)).date():
                        self.last_run_stats["dropped_stale_naukri"] += 1
                        self.audit.reject(audit_id, f"ID date {naukri_date.date()} outside {self.naukri_hours} hours")
                        continue
                    date_status = "parsed"
                else:
                    self.last_run_stats["unparseable_naukri_dates"] += 1
                    date_status = "unparseable"

            # Drop jobs that are already closed or no longer accepting applications
            desc_text = str(job_dict.get("description", ""))
            title_text = str(job_dict.get("title", ""))
            closed = self.CLOSED_JOB_PATTERN.search(desc_text) or self.CLOSED_JOB_PATTERN.search(title_text)
            if inactive or closed:
                self.last_run_stats["dropped_closed_job"] = self.last_run_stats.get("dropped_closed_job", 0) + 1
                self.audit.reject(audit_id, "Inactive hiring" if inactive else f"Closed: {closed[0]}")
                continue

            # Preserve description requirements even when the URL advertises a lower range
            slug_exp = self._extract_naukri_slug_experience(final_url_str)
            verified_wide = bool(entry and slug_exp and re.fullmatch(r"0 - [1-5] Years", slug_exp)
                                 and not self._within_ceiling(slug_exp, self.max_experience_years, max_upper))
            if verified_wide:
                # The zero-minimum display badge is advisory only after a full page
                # explicitly confirms fresher eligibility. Check every JD requirement.
                job_dict["description"] = without_display_range(desc_text, slug_exp)
            extracted_info = self.extractor.process_job(job_dict)
            body_exp = extracted_info["experience"]
            evidence = [body_exp] if body_exp != "Not Specified" else []
            if slug_exp and not verified_wide and slug_exp not in evidence:
                evidence.append(slug_exp)
            key = posting_key(job_dict.get("site"), job_dict.get("id"), final_url_str)
            job_dict["_posting_key"] = key
            if key:
                observations.setdefault(key, []).extend(evidence)
            job_dict["experience_evidence"] = extracted_info["experience_evidence"] + ([f"URL range: {slug_exp}"] if slug_exp else [])
            job_dict["experience_conflict"] = bool(slug_exp and body_exp != "Not Specified" and
                self._within_ceiling(body_exp, self.max_experience_years, max_upper) !=
                self._within_ceiling(slug_exp, self.max_experience_years, max_upper))
            description = self.extractor._safe_str(job_dict.get("description"))
            label = self.extractor._safe_str(search_title) or self.extractor._safe_str(job_dict.get("title"))
            job_dict["review_reason"] = review_reason(description, label, combine([body_exp]))
            if verified_wide:
                job_dict["experience_evidence"].append(f"Page confirms: {entry}")
                job_dict["experience_conflict"] = False
                job_dict["extracted_experience"] = f"Fresher eligible (listed {slug_exp})"

            # Feature 2: Cross-run freshness tagging using canonical URL
            norm_url = canonicalize_job_url(final_url_str)
            if norm_url and norm_url in self.seen_jobs:
                lead_status = "⚪ SEEN"
            else:
                lead_status = "🟢 NEW"

            job_dict["lead_status"] = lead_status
            job_dict["extracted_skills"] = extracted_info["skills"]
            mode = extracted_info["work_mode"]
            location = self.extractor._safe_str(job_dict.get("location"))
            if remote:
                mode = "Remote" if not location or location == "Location unconfirmed" else f"Remote ({location} office)"
                job_dict["location"] = mode
            elif not location or location == "Location unconfirmed":
                mode = f"{mode} (Location unconfirmed)" if mode in ("Hybrid", "Remote") else "Location unconfirmed"
            elif mode in ("Hybrid", "Remote") and location.lower() != mode.lower():
                mode = f"{mode} ({location})"
            job_dict["work_mode"] = mode
            job_dict["final_apply_url"] = final_url_str

            date_val = job_dict.get("date_posted")
            if pd.notna(date_val) and str(date_val).strip() not in ["", "Recent"]:
                job_dict["formatted_date"] = str(date_val)
            elif naukri_date:
                job_dict["formatted_date"] = naukri_date.strftime("%Y-%m-%d") + (" (est.)" if date_status == "relative" else "")
            elif date_status == "unparseable":
                job_dict["formatted_date"] = "Unverified (Date Parse Failed)"
            else:
                job_dict["formatted_date"] = "Recent"

            candidates.append((job_dict, evidence))

        # Collect mandatory requirements before discarding any ineligible copy.
        for job_dict, evidence in candidates:
            audit_id = job_dict.get("_audit_id")
            key = job_dict["_posting_key"]
            current = combine(observations.get(key, evidence))
            previous = self.experience_history.get(key)
            final_exp = current or "Not Specified"
            description = self.extractor._safe_str(job_dict.get("description"))
            if current and current != combine(evidence):
                job_dict["experience_evidence"].append(f"Same posting: {current}")
            if previous:
                timestamp, past = previous
                self.audit.update(audit_id, previous_experience=past,
                                  experience_recorded_at=timestamp.isoformat(timespec="seconds"))
                if not current:
                    final_exp = past
                    job_dict["experience_evidence"].append(f"Earlier posting ({timestamp.date()}): {past}")
                elif (not self._within_ceiling(past, self.max_experience_years, max_upper)
                      and self._within_ceiling(current, self.max_experience_years, max_upper)):
                    job_dict["review_reason"] = f"Conflicting experience. Earlier requirement on {timestamp.date()}: {past}"
            self.audit.update(audit_id, experience_observed=current, description_length=len(description))
            # An excluded title can still carry a minimum missing from another copy.
            if self.max_experience_years <= 2 and self._is_senior_title(
                str(job_dict.get("title", "")),
                job_dict['final_apply_url'],
                company=str(job_dict.get("company", ""))
            ):
                self.last_run_stats["dropped_senior_title"] += 1
                self.audit.reject(audit_id, f"Senior or excluded title: {job_dict.get('title', '')}")
                continue

            if not self._within_ceiling(final_exp, max_years=self.max_experience_years, max_upper_years=max_upper):
                self.last_run_stats["dropped_experience_ceiling"] += 1
                self.audit.reject(audit_id, f"Experience outside limits (min <= {self.max_experience_years}, "
                                  f"upper <= {max_upper}): {final_exp}")
                continue
            if job_dict["review_reason"]:
                if job_dict["extracted_skills"] == "General Technical Skills":
                    job_dict["extracted_skills"] = "Not verified"
                if job_dict["work_mode"].startswith("On-site"):
                    job_dict["work_mode"] = self.extractor._safe_str(job_dict.get("location")) or "Location unconfirmed"
            job_dict.setdefault("extracted_experience", final_exp)
            enriched_rows.append(job_dict)

        return pd.DataFrame(enriched_rows)

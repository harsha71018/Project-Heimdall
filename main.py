import os
import sys
import csv
import uuid
import yaml
import argparse
from datetime import datetime
from pathlib import Path

# Ensure UTF-8 output encoding on Windows consoles
if sys.platform.startswith("win"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

from scraper import MultiPlatformJobScraper, record_retention
from excel_generator import ExcelDashboardGenerator
from ai_gatekeeper import AIGatekeeper
from run_lock import acquire_run_lock, release_run_lock
from search_profiles import apply_profile, load_config, validate_config
from portals import selected_boards

__version__ = "1.5.1"

V5_HEADERS = [
    "timestamp", "mode", "credits_used", "fc_candidates", "fc_markdown_hits",
    "fc_retained", "jobspy_candidates", "jobspy_retained", "total_unique_jobs",
    "dropped_stale_naukri", "dropped_future_naukri", "unparseable_naukri_dates",
    "dropped_senior_title", "dropped_experience_ceiling", "dropped_closed_job"
]

V6_HEADERS = V5_HEADERS + [
    "dropped_ai_gatekeeper", "portal_candidates", "portal_retained",
    "portal_queries_attempted", "portal_queries_successful", "portal_errors",
]

V7_HEADERS = V6_HEADERS + [
    "search_hours", "naukri_hours", "naukri_query_strategy", "fc_queries_attempted",
    "fc_queries_successful", "fc_unique_ids", "fc_detail_attempts", "fc_detail_errors",
    "dropped_location_naukri",
]

V8_HEADERS = V7_HEADERS + [
    "ai_status", "ai_route", "ai_model", "linkedin_rate_limits", "fc_identity_mismatches",
]

RUN_LOG_HEADERS = V8_HEADERS + ["manual_review"]

# Schemas shipped before the current header list. Existing run_log.csv files MUST
# stay recognised or the run log silently stops appending for existing users.
LEGACY_RUN_LOG_HEADERS = [
    V8_HEADERS,
    V7_HEADERS,
    V6_HEADERS,
    V5_HEADERS,
    [  # v1 - 7 columns
        "timestamp", "mode", "credits_used", "fc_candidates",
        "fc_retained", "jobspy_retained", "total_unique_jobs"
    ],
    [  # v2 - 8 columns (added fc_markdown_hits)
        "timestamp", "mode", "credits_used", "fc_candidates", "fc_markdown_hits",
        "fc_retained", "jobspy_retained", "total_unique_jobs"
    ],
    [  # v3 - 13 columns (shipped until jobspy_candidates was added)
        "timestamp", "mode", "credits_used", "fc_candidates", "fc_markdown_hits",
        "fc_retained", "jobspy_retained", "total_unique_jobs",
        "dropped_stale_naukri", "dropped_future_naukri", "unparseable_naukri_dates",
        "dropped_senior_title", "dropped_experience_ceiling"
    ],
    [  # v4 - 14 columns (shipped until dropped_closed_job was added)
        "timestamp", "mode", "credits_used", "fc_candidates", "fc_markdown_hits",
        "fc_retained", "jobspy_candidates", "jobspy_retained", "total_unique_jobs",
        "dropped_stale_naukri", "dropped_future_naukri", "unparseable_naukri_dates",
        "dropped_senior_title", "dropped_experience_ceiling"
    ],
]


def migrate_and_append_run_log(log_file: str, row_data: dict) -> bool:
    """
    Logs run analytics to run_log.csv with backward-compatible schema migration.
    - If file does not exist or is empty, creates it with RUN_LOG_HEADERS and writes the row.
    - If existing headers match RUN_LOG_HEADERS, appends the new row in append mode.
    - If existing headers match a recognized legacy schema, performs an atomic
      migration by copying transformed rows to a process-scoped temporary file, appending
      the new row, and replacing the original file via os.replace.
    - If existing headers are unrecognized, preserves the file byte-for-byte without
      modifying or appending, prints a warning, and returns False.
    Returns True if the log was successfully updated or migrated; False otherwise.
    """
    file_exists = os.path.exists(log_file)
    if not file_exists:
        try:
            with open(log_file, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(RUN_LOG_HEADERS)
                writer.writerow([row_data.get(h, "") for h in RUN_LOG_HEADERS])
            return True
        except Exception as e:
            print(f"[!] Warning: Could not write to {log_file}: {e}")
            return False

    try:
        with open(log_file, "r", encoding="utf-8") as f:
            reader = csv.reader(f)
            first_line = next(reader, None)

        if first_line is None:
            with open(log_file, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(RUN_LOG_HEADERS)
                writer.writerow([row_data.get(h, "") for h in RUN_LOG_HEADERS])
            return True

        if first_line == RUN_LOG_HEADERS:
            with open(log_file, "a", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow([row_data.get(h, "") for h in RUN_LOG_HEADERS])
            return True

        if not any(first_line == legacy for legacy in LEGACY_RUN_LOG_HEADERS):
            print(f"[!] Warning: Unrecognized {log_file} schema. Leaving file untouched and skipping log append.")
            return False

        migrated_rows = []
        with open(log_file, "r", encoding="utf-8") as f:
            dict_reader = csv.DictReader(f)
            for r in dict_reader:
                # Columns absent from a legacy schema become "N/A".
                new_row = []
                for h in RUN_LOG_HEADERS:
                    val = r.get(h)
                    new_row.append("N/A" if val is None else val)
                migrated_rows.append(new_row)

        temp_file = f"{log_file}.{os.getpid()}_{uuid.uuid4().hex[:8]}.tmp"
        try:
            with open(temp_file, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(RUN_LOG_HEADERS)
                writer.writerows(migrated_rows)
                writer.writerow([row_data.get(h, "") for h in RUN_LOG_HEADERS])
            os.replace(temp_file, log_file)
            return True
        finally:
            if os.path.exists(temp_file):
                try:
                    os.remove(temp_file)
                except OSError:
                    pass
    except Exception as e:
        print(f"[!] Warning: Could not migrate or append to {log_file}: {e}")
        return False


def format_run_log_status(log_updated: bool, log_file: str) -> str:
    """Formats the console status message reflecting whether run_log.csv was updated."""
    abs_path = os.path.abspath(log_file)
    if log_updated:
        return f"[+] Run Log Updated                     : {abs_path}"
    return f"[!] Run Log Update Skipped / Failed     : {abs_path}"


LOCK_FILE = "heimdall.lock"


def parse_args():
    """Parses command-line arguments."""
    parser = argparse.ArgumentParser(description="Automated Multi-Platform Job Hunter & Excel Generator")
    parser.add_argument("--version", action="version", version=f"Project Heimdall v{__version__}")
    parser.add_argument("--mode", type=str, choices=["frugal", "balanced", "exhaustive", "deep"], help="Scraping intensity mode")
    parser.add_argument("--role", type=str, help="Specific job role to search for (overrides config)")
    parser.add_argument("--location", type=str, help="Location to search for (overrides config)")
    parser.add_argument("--hours", type=int, help="Override the lookback for all sources")
    parser.add_argument("--naukri-hours", type=int, help="Override only Naukri, taking precedence over --hours")
    parser.add_argument("--output", type=str, help="Output Excel filename")
    parser.add_argument("--config", type=str, default="config.yaml", help="Path to config.yaml")
    parser.add_argument("--profile", help="Private overrides from profiles/NAME.yaml with separate outputs")
    sources = parser.add_mutually_exclusive_group()
    sources.add_argument("--portals", action="store_true", help="Include the configured direct employer feeds")
    sources.add_argument("--portals-only", action="store_true", help="Search only direct employers, skipping JobSpy and Firecrawl")
    parser.add_argument("--dry-run", action="store_true", help="Validate configuration and simulate run without scraping")
    args = parser.parse_args()
    if args.mode == "deep":
        args.mode = "exhaustive"
    return args


def main():
    args = parse_args()
    try:
        config = load_config(args.config)
        if Path(args.config).resolve().is_relative_to(Path("profiles").resolve()):
            raise ValueError("Use --profile NAME to load private settings with their own tracker")
        if args.profile is not None:
            if args.output:
                raise ValueError("Private profiles write to their own tracker. Omit --output.")
            apply_profile(config, args.profile)
    except (OSError, ValueError, yaml.YAMLError) as exc:
        sys.exit(f"Configuration error: {exc}")

    # Apply CLI overrides BEFORE initializing scraper
    if not isinstance(config.get("search", {}), dict) or not isinstance(config.get("output", {}), dict):
        sys.exit("Configuration error: search and output must be YAML mappings")
    config.setdefault("search", {})
    config.setdefault("output", {})
    if args.role:
        config["search"]["job_titles"] = [args.role]
    if args.location:
        config["search"]["location"] = args.location
    if args.hours is not None:
        config["search"]["hours_old"] = args.hours
    if args.naukri_hours is not None or args.hours is not None:
        if not isinstance(config.get("firecrawl", {}), dict):
            sys.exit("Configuration error: firecrawl must be a YAML mapping")
        config.setdefault("firecrawl", {})["hours_old"] = args.naukri_hours if args.naukri_hours is not None else args.hours
    if args.output:
        config["output"]["filename"] = args.output

    if args.portals or args.portals_only:
        config["search"]["direct_portals"] = True
    if args.portals_only:
        config["firecrawl"] = {"enabled": False}
    config["search"]["portals_only"] = args.portals_only
    try:
        validate_config(config)
        boards = selected_boards(config["search"])
    except ValueError as exc:
        sys.exit(f"Configuration error: {exc}")

    # Determine Active Mode (CLI flag > config default_mode > "balanced")
    active_mode = args.mode or config.get("default_mode", "balanced")

    # Initialize scraper with active mode and overridden config
    scraper = MultiPlatformJobScraper(config, active_mode=active_mode)

    roles = config["search"].get("job_titles", [])
    location = config["search"].get("location", "Hyderabad")
    platforms = config["search"].get("platforms", ["linkedin"])

    print("=" * 70)
    print(f"  [*] PROJECT HEIMDALL v{__version__} — JOB DISCOVERY & APPLICATION TRACKER")
    print("=" * 70)
    print(f"[+] PROFILE        : {args.profile or args.config}")
    print(f"[+] TRACKER        : {args.output or config['output'].get('stable_filename', 'Tracker_Latest.xlsx')}")
    print(f"[+] ACTIVE MODE    : {active_mode.upper()}")
    if args.portals_only:
        print("[+] SOURCES        : Direct employers only")
    elif config.get("firecrawl", {}).get("enabled", True):
        print(f"[+] NAUKRI         : {scraper.naukri_hours}h, {scraper.query_strategy}, up to {scraper.search_limit_per_role} hits per query")
        if scraper.deep_scrape:
            print(f"[+] PAGE CHECKS    : Up to {scraper.detail_limit_per_role} distinct Naukri pages per role")
            print(f"[+] VERIFICATION   : Up to {scraper.verification_limit} borderline postings within that budget per run")
        else:
            print("[+] PAGE CHECKS    : Search snippets only")
    print(f"[+] FEED WINDOW    : {config['search'].get('hours_old', 24)}h (JobSpy and employer feeds)")
    print(f"[+] TARGET ROLES   : {', '.join(roles)}")
    if args.dry_run:
        print(f"[+] TARGET SKILLS  : {', '.join(scraper.extractor.target_skills)}")
    print(f"[+] LOCATION       : {location}")
    if not args.portals_only:
        print(f"[+] PLATFORMS      : {', '.join(platforms)}")
    if boards:
        print(f"[+] EMPLOYER FEEDS : {', '.join(boards)}")
    print("-" * 70)

    if args.dry_run:
        print("[*] DRY-RUN MODE: Configuration validated successfully. Exiting without network calls.")
        print("=" * 70)
        return

    if not acquire_run_lock():
        print(f"[!] Run lock unavailable (another run or inaccessible lock: {LOCK_FILE}). Exiting.")
        sys.exit(2)

    try:
        if args.profile:
            os.makedirs(os.path.dirname(config["output"]["run_log_file"]), exist_ok=True)
        # Reload persistent state only after acquiring exclusive run ownership.
        scraper.seen_jobs = scraper._load_seen_jobs(max_days=45)
        scraper.cooldown_file = Path(".linkedin_retry_at")
        # Pre-flight Credit Check
        start_credits = scraper.get_remaining_credits()
        if start_credits is not None:
            print(f"[*] Firecrawl Live Balance : {start_credits:,} credits available.")
            if active_mode == "exhaustive" and start_credits < 50:
                print("[!] Warning: Less than 50 credits remaining. Consider using 'balanced' or 'frugal' mode.")
        elif not args.portals_only:
            print("[*] Firecrawl Balance Check: No active key or endpoint unreachable (continuing gracefully).")

        # 1. Scrape and Enrich Jobs
        enriched_jobs_df = scraper.scrape_all_roles()

        # Missing descriptions must never become verified matches via AI or fail-open.
        manual_review = enriched_jobs_df.iloc[:0]
        if "review_reason" in enriched_jobs_df:
            needs_review = enriched_jobs_df["review_reason"].fillna("").ne("")
            manual_review = enriched_jobs_df.loc[needs_review].copy()
            enriched_jobs_df = enriched_jobs_df.loc[~needs_review].copy().reset_index(drop=True)
            scraper.audit.manual_review(manual_review)
            if "_source_engine" in enriched_jobs_df:
                record_retention(enriched_jobs_df, scraper.last_run_stats, before_ai=True)

        # Tier-2 AI Semantic Decision Gatekeeper
        ai_cfg = config.get("ai_gatekeeper", {})
        ai_result = {"ai_status": "no candidates" if enriched_jobs_df.empty else "disabled",
                     "ai_route": "", "ai_model": ""}
        if not enriched_jobs_df.empty and ai_cfg.get("enabled", True):
            gatekeeper = AIGatekeeper(config)
            ai_result["ai_status"] = "no key"
            if gatekeeper.is_active:
                pre_ai_count = len(enriched_jobs_df)
                before_ai = enriched_jobs_df
                enriched_jobs_df = gatekeeper.filter_dataframe(before_ai)
                scraper.audit.after_ai(before_ai, enriched_jobs_df, gatekeeper.last_rejections, gate=gatekeeper)
                for key, value in (("ai_status", gatekeeper.last_status), ("ai_route", gatekeeper.last_route),
                                   ("ai_model", gatekeeper.last_model)):
                    if isinstance(value, str):
                        ai_result[key] = value
                last_dropped = getattr(gatekeeper, "last_dropped_count", None)
                dropped_ai_count = last_dropped if isinstance(last_dropped, int) else max(0, pre_ai_count - len(enriched_jobs_df))
                scraper.last_run_stats["dropped_ai_gatekeeper"] = dropped_ai_count

        # Reconcile per-engine retention counts after AI filtering
        if "_source_engine" in enriched_jobs_df.columns:
            record_retention(enriched_jobs_df, scraper.last_run_stats)
            enriched_jobs_df = enriched_jobs_df.drop(columns=["_source_engine", "_audit_id"], errors="ignore")

        # Post-flight Credit Check & Delta Computation
        end_credits = scraper.get_remaining_credits()
        if args.portals_only:
            credits_used = 0
            credit_audit_str = "Firecrawl disabled"
        elif isinstance(start_credits, int) and isinstance(end_credits, int) and start_credits >= end_credits:
            credits_used = start_credits - end_credits
            credit_audit_str = f"{start_credits:,} before -> {end_credits:,} after ({credits_used} credits used this run)"
        else:
            credits_used = "unknown"
            credit_audit_str = "Delta calculation unavailable"

        # Read per-engine and funnel stats
        stats = scraper.last_run_stats
        fc_candidates = stats.get("fc_candidates", 0)
        fc_markdown_hits = stats.get("fc_markdown_hits", 0)
        fc_retained = stats.get("fc_retained", 0)
        jobspy_candidates = stats.get("jobspy_candidates", 0)
        jobspy_retained = stats.get("jobspy_retained", 0)
        dropped_stale_naukri = stats.get("dropped_stale_naukri", 0)
        dropped_future_naukri = stats.get("dropped_future_naukri", 0)
        unparseable_naukri_dates = stats.get("unparseable_naukri_dates", 0)
        dropped_senior_title = stats.get("dropped_senior_title", 0)
        dropped_experience_ceiling = stats.get("dropped_experience_ceiling", 0)
        total_unique = len(enriched_jobs_df)

        log_file = config["output"].get("run_log_file", "run_log.csv")
        audit_folder = config["output"].get("audit_dir", Path(log_file).parent / "audits")
        audit_file = scraper.audit.save(audit_folder)
        if audit_file:
            print(f"[+] Posting audit: {audit_file}")
        row_data = {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "mode": active_mode,
            **ai_result,
            "credits_used": credits_used,
            "fc_candidates": fc_candidates,
            "fc_markdown_hits": fc_markdown_hits,
            "fc_retained": fc_retained,
            "jobspy_candidates": jobspy_candidates,
            "jobspy_retained": jobspy_retained,
            "total_unique_jobs": total_unique,
            "manual_review": len(manual_review),
            "dropped_stale_naukri": dropped_stale_naukri,
            "dropped_future_naukri": dropped_future_naukri,
            "unparseable_naukri_dates": unparseable_naukri_dates,
            "dropped_senior_title": dropped_senior_title,
            "dropped_experience_ceiling": dropped_experience_ceiling,
            "dropped_closed_job": stats.get("dropped_closed_job", 0),
            "dropped_ai_gatekeeper": stats.get("dropped_ai_gatekeeper", 0),
            "search_hours": config["search"].get("hours_old", 24),
            "naukri_hours": scraper.naukri_hours if not args.portals_only else "N/A",
            "naukri_query_strategy": scraper.query_strategy if not args.portals_only else "N/A",
        }

        for key in ("portal_candidates", "portal_retained", "portal_queries_attempted",
                    "portal_queries_successful", "portal_errors", "fc_queries_attempted",
                    "fc_queries_successful", "fc_unique_ids", "fc_detail_attempts",
                    "fc_detail_errors", "dropped_location_naukri", "linkedin_rate_limits",
                    "fc_identity_mismatches"):
            row_data[key] = stats.get(key, 0)

        log_updated = migrate_and_append_run_log(log_file, row_data)
        log_status_str = format_run_log_status(log_updated, log_file)

        # Instantiate generator early so applications.json syncs even on 0-job runs
        output_filename = args.output if args.output else None
        dashboard_gen = ExcelDashboardGenerator(config)

        if boards:
            print(f"[*] Employers: {row_data['portal_retained']} retained from "
                  f"{row_data['portal_candidates']} listings, "
                  f"{row_data['portal_queries_successful']}/{len(boards)} feeds complete, "
                  f"{row_data['portal_errors']} incomplete or failed.")

        # Partial pages can yield useful leads. An empty export needs at least
        # one completed source, even if a failed source returned raw rows.
        has_completed_source = (
            stats.get("fc_queries_successful", 0) > 0
            or stats.get("portal_queries_successful", 0) > 0
            or stats.get("jobspy_queries_successful", 0) > stats.get("jobspy_queries_partial", 0)
        )
        incomplete_portal_sweep = args.portals_only and row_data["portal_errors"] > 0
        if enriched_jobs_df.empty and (not has_completed_source or incomplete_portal_sweep):
            print("[!] Search failed or incomplete. Existing tracker preserved.")
            print(log_status_str)
            sys.exit(1)

        generated_file = dashboard_gen.generate(enriched_jobs_df, output_path=output_filename,
                                               run_stats={**stats, **row_data}, manual_review=manual_review)
        if not enriched_jobs_df.empty:
            scraper.save_seen_jobs(enriched_jobs_df)

        print("\n" + "=" * 70)
        if not manual_review.empty:
            print(f"[*] Manual Review: {len(manual_review)} postings need a check. See the separate Excel tab.")
        if enriched_jobs_df.empty:
            print("[*] No active matches. Refreshed the tracker.")
        else:
            print(f"[+] Total active opportunities: {total_unique}")
        if not args.portals_only:
            print(f"    Naukri: {fc_retained} retained from {fc_candidates} hits ({row_data['fc_unique_ids']} distinct IDs)")
            print(f"    Firecrawl: {row_data['fc_queries_successful']}/{row_data['fc_queries_attempted']} searches successful, "
                  f"{fc_markdown_hits}/{row_data['fc_detail_attempts']} pages read, "
                  f"{stats.get('fc_verification_attempts', 0)} verification checks, "
                  f"{row_data['fc_detail_errors']} page errors, {row_data['fc_identity_mismatches']} invalid pages, "
                  f"{row_data['dropped_location_naukri']} city mismatches, "
                  f"{stats.get('dropped_invalid_company', 0)} invalid companies")
            print(f"    JobSpy: {jobspy_retained} retained from {jobspy_candidates} candidates, "
                  f"{row_data['linkedin_rate_limits']} LinkedIn rate limits")
        print(f"    Filtered: {dropped_senior_title} senior, {dropped_experience_ceiling} ceiling, "
              f"{stats.get('dropped_closed_job', 0)} closed, {stats.get('dropped_ai_gatekeeper', 0)} AI-rejected, "
              f"{stats.get('dropped_unlisted_host', 0)} unlisted-host URLs, {dropped_stale_naukri} stale Naukri, "
              f"{dropped_future_naukri} future Naukri ({unparseable_naukri_dates} unparseable retained)")
        print(f"[+] Firecrawl credit audit: {credit_audit_str}")
        print(f"[+] Output file: {os.path.abspath(generated_file)}")
        print(log_status_str)
        print("=" * 70)
        if enriched_jobs_df.empty:
            sys.exit(0)
        print("\nNext Steps:")
        print(" 1. Open the generated Excel file.")
        print(" 2. Review the top extracted skills in column F.")
        print(" 3. Click the 'Apply Now' button in column J to jump straight to the post/careers page.")
        print(" 4. Update the 'Application Status' dropdown as you apply in column K.")
        print("=" * 70)

    finally:
        release_run_lock()

if __name__ == "__main__":
    main()

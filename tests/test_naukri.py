import csv
import io
import json
import os
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import MagicMock, patch

import pandas as pd
import requests

from main import V6_HEADERS, main, migrate_and_append_run_log
from naukri import clean_listing, header_fields, posted_age
from posting_audit import PostingAudit
from scraper import MultiPlatformJobScraper
from search_profiles import load_config, validate_config
from url_utils import canonicalize_job_url


CONFIG = Path(__file__).resolve().parents[1] / "config.yaml"


def posting(days=0, city="hyderabad", suffix="123456"):
    date = (datetime.now() - timedelta(days=days)).strftime("%d%m%y")
    return {
        "title": "SQL Server Developer (Fresher) - " + city.title(),
        "url": f"https://www.naukri.com/job-listings-sql-server-developer-fresher-acme-{city}-0-to-2-years-{date}{suffix}",
        "description": "SQL, SSMS and joins.",
    }


def response(data):
    result = MagicMock(status_code=200)
    result.json.return_value = {"success": True, "data": data}
    return result


PAGE = """# SQL Server Developer (Fresher)
[Acme](https://www.naukri.com/acme-jobs-careers-123)
0 - 2 years
[Hyderabad](https://www.naukri.com/jobs-in-hyderabad " Jobs in Hyderabad")
Posted: 2 days agoOpenings: 1
## Job description
Write queries in SQL Server.
## About the company
The founders have a combined total of 50 years' experience.
## Acme roles    you might be interested in
### [Analyst](https://www.naukri.com/job-listings-other-123456789012)
5-10 Yrs
No longer accepting applications
"""


class NaukriTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.cfg = load_config(CONFIG)
        self.cfg["output"]["seen_jobs_file"] = str(self.root / "seen.json")
        self.cfg["search"]["job_titles"] = ["SQL Developer"]

    def run_search(self, replies, mode="balanced", seen=None):
        sc = MultiPlatformJobScraper(self.cfg, active_mode=mode)
        sc.firecrawl_api_key = "test"
        sc.seen_jobs = seen or {}
        with patch("scraper.requests.post", side_effect=replies) as post, \
             patch("scraper.scrape_jobs", return_value=pd.DataFrame()) as jobspy, \
             patch("scraper.time.sleep"):
            frame = sc.scrape_all_roles()
        self.calls = post.call_args_list
        self.jobspy_args = jobspy.call_args.kwargs
        self.stats = sc.last_run_stats
        self.audit = sc.audit
        return frame

    def test_hybrid_uses_separate_windows_and_one_page_per_native_id(self):
        a = posting(4)
        b = dict(a, url=a["url"].replace("acme-", "acme-ltd-") + "?src=search")
        frame = self.run_search([response({"web": [a]}), response([b]), response({"markdown": PAGE})])
        self.assertEqual(self.jobspy_args["hours_old"], 24)
        self.assertEqual(self.jobspy_args["site_name"], ["linkedin"])
        self.assertEqual(len(self.calls), 3)
        first, second, page = [call.kwargs["json"] for call in self.calls]
        self.assertEqual(first["query"], '"SQL Developer" "Hyderabad" site:naukri.com/job-listings')
        self.assertEqual(second["query"], 'SQL Developer Hyderabad site:naukri.com/job-listings')
        now = datetime.now()
        self.assertEqual(first["tbs"], f"cdr:1,cd_min:{now-timedelta(days=2):%m/%d/%Y},cd_max:{now:%m/%d/%Y}")
        self.assertEqual(first["tbs"], second["tbs"])
        self.assertNotIn("scrapeOptions", first)
        self.assertEqual(page["url"], a["url"])
        self.assertEqual(page["maxAge"], 0)
        self.assertEqual(self.stats["fc_candidates"], 2)
        self.assertEqual(self.stats["fc_unique_ids"], 1)
        self.assertEqual(self.stats["fc_markdown_hits"], 1)
        self.assertEqual(len(frame), 1)
        self.assertEqual(frame.iloc[0].extracted_experience, "0 - 2 Years")
        self.assertEqual(frame.iloc[0].final_apply_url, a["url"])
        self.assertNotIn("founders", frame.iloc[0].description)

    def test_frugal_reads_snippet_only_and_excludes_recommendations(self):
        job = posting()
        job["description"] = "# SQL Server Developer (Fresher)\n" + PAGE.split("## About the company")[1].split("\n", 2)[2]
        frame = self.run_search([response([]), response([job])], "frugal")
        self.assertEqual(len(self.calls), 2)
        self.assertEqual(self.stats["fc_detail_attempts"], 0)
        self.assertEqual(frame.iloc[0].company, "Acme")
        self.assertNotIn("5-10", frame.iloc[0].description)

    def test_confirmed_wrong_city_is_skipped_even_when_navigation_mentions_target(self):
        job = posting(city="ahmedabad")
        job["description"] = "Jobs in Hyderabad · Jobs in Chennai. Companies ... SQL skills"
        sc = MultiPlatformJobScraper(self.cfg)
        self.assertEqual(sc._extract_location_from_metadata(job["url"], job["description"], "Hyderabad"), "Ahmedabad")
        self.assertEqual(sc._extract_location_from_metadata("", job["description"], "Hyderabad"), "Location unconfirmed")
        frame = self.run_search([response([job]), response([])])
        self.assertTrue(frame.empty)
        self.assertEqual(self.stats["dropped_location_naukri"], 1)
        self.assertEqual(self.stats["fc_detail_attempts"], 0)

    def test_page_header_outranks_slug_and_body_mentions(self):
        page = PAGE.replace("[Hyderabad]", "[Pune]").replace("Write queries", "Hyderabad team. Write queries")
        frame = self.run_search([response([posting()]), response([]), response({"markdown": page})])
        self.assertTrue(frame.empty)
        self.assertEqual(self.stats["dropped_location_naukri"], 1)
        self.assertEqual(header_fields(PAGE), ("SQL Server Developer (Fresher)", "Acme", "Hyderabad"))

    def test_stale_header_and_unrelated_card_age(self):
        page = PAGE.replace("2 days", "49 hours")
        frame = self.run_search([response([posting()]), response([]), response({"markdown": page})])
        self.assertTrue(frame.empty)
        self.assertEqual(self.stats["dropped_stale_naukri"], 1)
        self.assertIsNone(posted_age("## Similar jobs\nPosted: 1 hour ago"))

    def test_frugal_date_boundary_and_new_first(self):
        seen, fresh, stale = posting(), posting(2), posting(3)
        frame = self.run_search([response([seen, stale]), response([fresh])], "frugal",
                                {canonicalize_job_url(seen["url"]): "seen"})
        self.assertEqual(frame.final_apply_url.tolist(), [fresh["url"], seen["url"]])
        self.assertEqual(self.stats["dropped_stale_naukri"], 1)

    def test_keep_late_requirements_after_intro_and_reject_real_minimum(self):
        page = PAGE.replace("## Acme roles", "## Required skills\nMinimum 5 years of professional experience.\n## Acme roles")
        self.assertIn("Minimum 5", clean_listing(page))
        frame = self.run_search([response([posting()]), response([]), response({"markdown": page})])
        self.assertTrue(frame.empty)
        self.assertEqual(self.stats["dropped_experience_ceiling"], 1)

    def test_partial_search_failure_and_detail_fallback_preserve_valid_snippet(self):
        frame = self.run_search([requests.Timeout(), response([posting()]), requests.Timeout()])
        self.assertEqual(len(frame), 1)
        self.assertEqual(self.stats["fc_queries_successful"], 1)
        self.assertEqual(self.stats["fc_errors"], 1)
        self.assertEqual(self.stats["fc_detail_errors"], 1)
        self.assertIn("SSMS", frame.iloc[0].description)

    def test_budget_and_no_resurrection_of_expired_page(self):
        self.cfg["modes"]["balanced"]["detail_limit_per_role"] = 1
        frame = self.run_search([response([posting(), posting(suffix="654321")]), response([]),
                                 response({"metadata": {"statusCode": 410}})])
        self.assertEqual(self.stats["fc_detail_attempts"], 1)
        self.assertEqual(self.stats["dropped_closed_job"], 1)
        self.assertEqual(len(frame), 1)

    def test_numeric_url_and_full_slug_share_one_request(self):
        job = posting()
        short = dict(job, url="https://www.naukri.com/job-listings-" + job["url"].split("-")[-1])
        frame = self.run_search([response([short]), response([job]), response({"markdown": PAGE})])
        self.assertEqual(len(frame), 1)
        self.assertEqual(frame.iloc[0].final_apply_url, job["url"])
        self.assertEqual(self.stats["fc_detail_attempts"], 1)

    def test_config_validation_and_legacy_window(self):
        for key, value in (("query_strategy", "both"), ("hours_old", True), ("hours_old", -1),
                           ("clean_job_description", "false")):
            with self.subTest(key=key), self.assertRaises(ValueError):
                validate_config(dict(self.cfg, firecrawl={key: value}))
        self.cfg["firecrawl"] = {}
        self.assertEqual(MultiPlatformJobScraper(self.cfg).naukri_hours, 24)
        self.run_search([response([])], "frugal")
        self.assertEqual(len(self.calls), 1)
        self.assertEqual(self.calls[0].kwargs["json"]["tbs"], "qdr:d")

    def test_cli_global_and_source_overrides(self):
        for extra, fc in (([], 72), (["--naukri-hours", "48"], 48)):
            output = io.StringIO()
            with patch.object(sys, "argv", ["main.py", "--config", str(CONFIG), "--dry-run", "--hours", "72", *extra]), \
                 redirect_stdout(output):
                main()
            self.assertIn(f"NAUKRI         : {fc}h", output.getvalue())
            self.assertIn("FEED WINDOW    : 72h", output.getvalue())

    def test_v6_log_preserves_previous_counts(self):
        log = self.root / "log.csv"
        with log.open("w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(V6_HEADERS)
            writer.writerow(range(len(V6_HEADERS)))
        self.assertTrue(migrate_and_append_run_log(str(log), {"naukri_hours": 48}))
        with log.open(newline="", encoding="utf-8") as f:
            old, new = list(csv.DictReader(f))
        self.assertEqual(old["portal_errors"], "20")
        self.assertEqual(old["naukri_hours"], "N/A")
        self.assertEqual(new["naukri_hours"], "48")

    def test_overlapping_remote_and_wide_exceptions_need_one_verified_page(self):
        job = posting(city="bengaluru")
        job.update(title="Hindi language - Freelance SQL Developer",
                   url=job["url"].replace("0-to-2", "0-to-5"))
        page = """# Freelance SQL Developer
[Acme](https://www.naukri.com/acme-jobs-careers-123)
0 - 5 years
[Remote](https://www.naukri.com/remote-jobs)
Hiring office located in [Bengaluru](https://www.naukri.com/jobs-in-bengaluru)
Posted: 2 days ago
## Job description
No prior SQL experience is required."""
        frame = self.run_search([response([job]), response([job]), response({"markdown": page})])
        self.assertEqual(self.stats["fc_verification_attempts"], 1)
        self.assertEqual(self.stats["fc_detail_attempts"], 1)
        self.assertEqual(len(frame), 1)
        self.assertEqual(frame.iloc[0].work_mode, "Remote (Bengaluru office)")
        self.assertIn("Fresher eligible", frame.iloc[0].extracted_experience)
        record, = self.audit.records.values()
        self.assertEqual(record["hits"], 2)
        self.assertIn("City Bengaluru", record["initial_checks"])
        self.assertIn("Upper end 5", record["initial_checks"])
        self.assertEqual(record["outcome"], "retained")
        self.assertIn("No prior SQL experience", record["evidence"])

    def test_unconfirmed_remote_negation_and_hybrid_cannot_override_city(self):
        job = dict(posting(city="pune"), title="Freelance SQL Developer")
        for clue in ("Freelance", "Remote support", "Not remote", "Remote\nHybrid work",
                     "Fully remote, must be based in Pune", "Remote\nRemote work is not available",
                     "Not a remote role", "Fully remote (Pune only)", "Remote\nWFO required"):
            with self.subTest(clue=clue):
                page = f"# SQL Developer\nLocation: Pune\n## Job description\n{clue}"
                df = self.run_search([response([job]), response([]), response({"markdown": page})])
                self.assertTrue(df.empty)
                self.assertEqual(self.stats["dropped_location_naukri"], 1)
                self.assertIn("remote work unconfirmed", self.audit.records[0]["reasons"])

    def test_wide_zero_minimum_requires_explicit_entry_evidence(self):
        job = posting()
        job["url"] = job["url"].replace("0-to-2", "0-to-5")
        for text, accepted in (("Freshers welcome.", True), ("No experience required.", True),
                               ("Experience in SQL.", False), ("No freshers.", False),
                               ("Not an entry-level position.", False), ("Freshers cannot apply.", False),
                               ("Mentor freshers on database tasks.", False),
                               ("Freshers welcome. Minimum 5 years of professional experience.", False),
                               ("Freshers welcome.\nRequirements: 4-7 years of experience.", False),
                               ("Freshers welcome. Requirements are not yet active.", False),
                               ("Experienced candidates only.\n## Similar jobs\nFreshers welcome.", False)):
            with self.subTest(text=text):
                page = f"# SQL Developer\n0 - 5 years\n## Job description\n{text}"
                frame = self.run_search([response([job]), response([]), response({"markdown": page})])
                self.assertEqual(bool(len(frame)), accepted)
                self.assertEqual(self.stats["fc_detail_attempts"], 1)

    def test_remote_and_broad_range_still_obey_age_and_closure_checks(self):
        job = dict(posting(city="pune"), title="Remote SQL Developer")
        job["url"] = job["url"].replace("0-to-2", "0-to-5")
        for text, field in (("Posted: 49 hours ago", "dropped_stale_naukri"),
                            ("Applications are closed", "dropped_closed_job")):
            page = f"# SQL Developer\nRemote\n0-5 years\n{text}\n## Job description\nFreshers welcome."
            frame = self.run_search([response([job]), response([]), response({"markdown": page})])
            self.assertTrue(frame.empty)
            self.assertEqual(self.stats[field], 1)

    def test_regular_requests_take_priority_and_frugal_never_verifies(self):
        self.cfg["modes"]["balanced"]["detail_limit_per_role"] = 1
        remote = dict(posting(city="pune"), title="Remote SQL Developer")
        normal = posting(suffix="333333")
        frame = self.run_search([response([remote, normal]), response([]), response({"markdown": PAGE})])
        self.assertEqual(self.calls[-1].kwargs["json"]["url"], normal["url"])
        self.assertEqual(len(frame), 1)
        self.assertEqual(self.stats["fc_verification_attempts"], 0)
        frame = self.run_search([response([remote]), response([])], "frugal")
        self.assertTrue(frame.empty)
        self.assertEqual(len(self.calls), 2)

    def test_verification_budget_and_failed_reads_never_bypass_filters(self):
        self.cfg["firecrawl"]["verification_limit"] = 1
        jobs = [dict(posting(city="pune", suffix=str(123456+i)), title="Remote SQL Developer") for i in range(3)]
        frame = self.run_search([response(jobs), response([]), requests.Timeout()])
        self.assertTrue(frame.empty)
        self.assertEqual(self.stats["fc_detail_attempts"], 1)
        self.assertEqual(self.stats["fc_detail_errors"], 1)
        self.assertEqual([d["page_check"] for d in self.audit.records.values()],
                         ["Verification failed", "Verification limit", "Verification limit"])
        for bad in (True, -1, "1"):
            self.cfg["firecrawl"]["verification_limit"] = bad
            with self.assertRaises(ValueError):
                validate_config(self.cfg)

    def test_no_relaxation_for_positive_minimum_senior_or_unmarked_wide_job(self):
        jobs = []
        for n, (years, title) in enumerate((("2-to-5", "Freelance SQL Developer"),
                                            ("0-to-7", "SQL Developer Fresher"),
                                            ("0-to-5", "SQL Developer"),
                                            ("0-to-5", "Senior SQL Developer Remote"))):
            job = posting(suffix=str(888880+n))
            jobs.append(dict(job, title=title, url=job["url"].replace("0-to-2", years)))
        self.assertTrue(self.run_search([response(jobs), response([])]).empty)
        self.assertEqual(self.stats["fc_detail_attempts"], 0)
        self.assertTrue(all(d["reasons"] for d in self.audit.records.values()))

    def test_numeric_copy_cannot_hide_wide_range_if_verification_fails(self):
        job = posting()
        job["url"] = job["url"].replace("0-to-2", "0-to-5")
        short = dict(job, url="https://www.naukri.com/job-listings-" + job["url"].split("-")[-1])
        frame = self.run_search([response([short]), response([job]), requests.Timeout()])
        self.assertTrue(frame.empty)
        record, = self.audit.records.values()
        self.assertEqual(record["hits"], 2)
        self.assertEqual(record["page_check"], "Verification failed")
        self.assertIn("0 - 5 Years", record["reasons"])

    def test_only_a_header_badge_is_exempt_from_experience_filter(self):
        job = posting()
        job["url"] = job["url"].replace("0-to-2", "0-to-5")
        for header in ("", "## Job description\n", "Posted: 1 day ago\n"):
            page = f"# SQL Developer\n{header}Freshers welcome.\nExperience required\n0 - 5 Years"
            df = self.run_search([response([job]), response([]), response({"markdown": page})])
            self.assertTrue(df.empty)
            self.assertIn("Experience outside limits", self.audit.records[0]["reasons"])

    def test_audit_is_private_and_written_even_when_no_jobs_qualify(self):
        old = os.getcwd()
        self.addCleanup(os.chdir, old)
        os.chdir(self.root)
        Path("profiles").mkdir()
        Path("profiles/test.yaml").write_text("search:\n  job_titles: [SQL Developer]\n", encoding="utf8")
        job = posting(city="pune")
        with patch.dict(os.environ, {"FIRECRAWL_API_KEY": "test", "OPENROUTER_API_KEY": ""}), \
             patch.object(sys, "argv", ["main.py", "--config", str(CONFIG), "--profile", "test"]), \
             patch("scraper.time.sleep"), patch("scraper.requests.get"), \
             patch("scraper.requests.post", side_effect=[response([job]), response([job])]), \
             patch("scraper.scrape_jobs", return_value=pd.DataFrame()), \
             patch.object(MultiPlatformJobScraper, "get_remaining_credits", return_value=None):
            with self.assertRaises(SystemExit) as stop:
                main()
        self.assertEqual(stop.exception.code, 0)
        self.assertFalse(Path("audits").exists())
        audit, = Path("profiles/test/audits").glob("*.csv")
        with audit.open(encoding="utf-8-sig", newline="") as f:
            row, = list(csv.DictReader(f))
        self.assertEqual(row["url"], job["url"])
        self.assertEqual(row["hits"], "2")
        self.assertEqual(row["outcome"], "rejected")
        self.assertIn("Pune", row["reasons"])

    def test_audit_escapes_cells_and_omits_tracking_and_descriptions(self):
        audit = PostingAudit()
        index = audit.add("JobSpy", title=" =Bad()", url="https://www.linkedin.com/jobs/view/42?token=private")
        audit.reject(index, "No supported direct posting URL")
        f = audit.save(self.root)
        with f.open(encoding="utf-8-sig", newline="") as stream:
            row, = list(csv.DictReader(stream))
        self.assertTrue(row["title"].startswith("'"))
        self.assertNotIn("private", row["url"])
        self.assertNotIn("description", row)
        self.assertNotEqual(f, audit.save(self.root))

    def test_audit_preserves_case_sensitive_apply_parameters(self):
        audit = PostingAudit()
        link = "https://careers.example.com/Jobs?jobReferenceCode=ACme42"
        index = audit.add("JobSpy", url=link + "&utm_source=internal#details")
        self.assertEqual(audit.records[index]["url"], link)

    def test_ai_rejection_replaces_retained_outcome_with_reasons(self):
        from ai_gatekeeper import AIGatekeeper
        gate = AIGatekeeper(self.cfg)
        gate.api_key = "test"
        body = json.dumps({"decisions": [{"id": 0, "fit_score": 3, "is_domain_match": False}]})
        res = MagicMock(status_code=200)
        res.json.return_value = {"choices": [{"message": {"content": body}}]}
        frame = self.run_search([response([posting()]), response([])], "frugal")
        with patch("ai_gatekeeper.requests.post", return_value=res):
            result = gate.filter_dataframe(frame)
        self.audit.after_ai(frame, result, gate.last_rejections)
        self.assertEqual(self.audit.records[0]["outcome"], "rejected")
        self.assertIn("role mismatch", self.audit.records[0]["reasons"])
        self.assertIn("fit 3 below", self.audit.records[0]["reasons"])

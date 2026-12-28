import csv
from contextlib import redirect_stdout
from datetime import datetime, timedelta, timezone
import io
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

import openpyxl
import pandas as pd
import requests
import yaml

from ai_gatekeeper import AIGatekeeper
from main import __version__, main, migrate_and_append_run_log, V5_HEADERS
from portals import selected_boards
from scraper import MultiPlatformJobScraper
from search_profiles import apply_profile, load_config
from url_utils import canonicalize_job_url


ROOT = Path(__file__).resolve().parents[1]


def recent():
    return (datetime.now(timezone.utc) - timedelta(minutes=10)).isoformat()


def greenhouse_post(number=123):
    return {
        "id": number, "title": "Junior Data Analyst", "location": {"name": "Hyderabad, India"},
        "first_published": recent(), "absolute_url": f"https://www.mongodb.com/careers/job/?gh_jid={number}"
    }


def smart_post(number=744000167812373):
    return {"id": str(number), "name": "Data Analyst", "releasedDate": recent(),
            "location": {"city": "Hyderabad", "country": "in"}}


def smart_details():
    return {
        "postingUrl": "https://jobs.smartrecruiters.com/Sutherland/744000167812373-data-analyst",
        "jobAd": {"sections": {"jobDescription": {"text": "<p>SQL and Excel</p>"},
                               "qualifications": {"text": "0-2 years of experience"}}}
    }


class PortalTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.addCleanup(os.chdir, os.getcwd())
        os.chdir(self.temp.name)
        self.env = patch.dict(os.environ, {"OPENROUTER_API_KEY": "", "FIRECRAWL_API_KEY": "unused"})
        self.env.start()
        self.addCleanup(self.env.stop)
        self.base = ROOT / "config.yaml"
        Path("profiles").mkdir()
        self.profile = Path("profiles/local.yaml")
        self.folder = Path("profiles/local")
        self.settings = {"search": {"portal_ids": ["mongodb"]}}
        self.write_profile()

    def write_profile(self):
        self.profile.write_text(yaml.safe_dump(self.settings), encoding="utf-8")

    def run_cli(self, *args):
        with patch.object(sys, "argv", ["main.py", "--config", str(self.base), *args]):
            main()

    def scraper(self, **overrides):
        config = load_config(self.base)
        config["search"].update(direct_portals=True, portals_only=True, **overrides)
        return MultiPlatformJobScraper(config)

    def test_private_settings_replace_lists_and_isolate_state(self):
        base = load_config(self.base)
        self.assertFalse(selected_boards(base["search"]))
        self.settings.update(skills_filter={"target_skills": ["DAX"]},
                             output={"stable_filename": "Tracker_Latest.xlsx"})
        self.settings["search"]["job_titles"] = ["Power BI Developer"]
        self.write_profile()
        apply_profile(base, "local")
        self.assertEqual(base["search"]["job_titles"], ["Power BI Developer"])
        self.assertEqual(base["search"]["platforms"], ["linkedin"])
        self.assertEqual(base["search"]["hours_old"], 24)
        self.assertEqual(base["skills_filter"]["target_skills"], ["DAX"])
        self.assertEqual(AIGatekeeper(base).target_titles, ["Power BI Developer"])
        self.assertEqual(AIGatekeeper(base).target_skills, ["DAX"])
        for key in ("stable_filename", "leads_dir", "applications_file", "seen_jobs_file", "run_log_file"):
            self.assertEqual(Path(base["output"][key]).parent, self.folder)
        self.assertEqual(len(load_config(self.base)["search"]["job_titles"]), 4)

    def test_unsafe_or_missing_profiles_and_unknown_feeds_fail_before_running(self):
        for name in ("../outside", "missing"):
            with self.assertRaises(SystemExit):
                self.run_cli("--profile", name, "--dry-run")
        self.settings["search"]["portal_ids"] = ["typo"]
        self.write_profile()
        with self.assertRaises(SystemExit):
            self.run_cli("--profile", "local", "--portals", "--dry-run")
        self.assertFalse(self.folder.exists())

    def test_portal_dry_run_makes_no_requests_or_files(self):
        with patch("requests.sessions.Session.request") as network, patch("scraper.scrape_jobs") as jobspy:
            self.run_cli("--profile", "local", "--portals-only", "--dry-run")
        network.assert_not_called()
        jobspy.assert_not_called()
        self.assertFalse(self.folder.exists())
        self.assertEqual(len(selected_boards({"direct_portals": True})), 14)

    def test_version_matches_documentation_without_loading_config(self):
        output = io.StringIO()
        with patch("main.load_config") as load, redirect_stdout(output), self.assertRaises(SystemExit) as stop:
            self.run_cli("--version")
        self.assertEqual(stop.exception.code, 0)
        load.assert_not_called()
        self.assertEqual(output.getvalue().strip(), f"Project Heimdall v{__version__}")
        self.assertIn(f"v{__version__}", (ROOT / "README.md").read_text(encoding="utf-8"))
        self.assertIn(f"## [{__version__}] - ", (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"))

    def test_jobspy_partial_only_refreshes_if_a_lead_survives(self):
        self.settings.update(firecrawl={"enabled": False})
        self.write_profile()
        self.folder.mkdir()
        stable = self.folder / "Tracker_Latest.xlsx"
        book = openpyxl.Workbook()
        book.active["A1"] = "Previous leads"
        book.save(stable)
        book.close()
        original = stable.read_bytes()
        partial = pd.DataFrame([{
            "title": "Senior Data Analyst", "company": "Acme", "location": "Hyderabad",
            "site": "linkedin", "job_url": "https://www.linkedin.com/jobs/view/123456", "description": "SQL",
        }])
        partial.attrs["errors"] = {"linkedin": "Page 2 timed out"}
        args = ("--profile", "local", "--role", "Data Analyst")
        for response in (None, partial):
            with patch("scraper.scrape_jobs", return_value=response), self.assertRaises(SystemExit) as stop:
                self.run_cli(*args)
            self.assertEqual(stop.exception.code, 1)
            self.assertEqual(stable.read_bytes(), original)
            self.assertFalse((self.folder / "seen_jobs.json").exists())
        partial.loc[0, "title"] = "Junior Data Analyst"
        partial.loc[0, "description"] = "Build and maintain SQL reports for the finance team."
        with patch("scraper.scrape_jobs", return_value=partial):
            self.run_cli(*args)
        book = openpyxl.load_workbook(stable)
        try:
            self.assertEqual(book.active["E2"].value, "Junior Data Analyst")
        finally:
            book.close()
        with patch("scraper.scrape_jobs", return_value=pd.DataFrame()), self.assertRaises(SystemExit) as stop:
            self.run_cli(*args)
        self.assertEqual(stop.exception.code, 0)
        book = openpyxl.load_workbook(stable)
        try:
            self.assertEqual(book.active["D2"].value, "No Jobs Found")
        finally:
            book.close()

    def test_greenhouse_identity_and_host_boundaries(self):
        scraper = self.scraper()
        first, second = (greenhouse_post(i)["absolute_url"] for i in (123, 456))
        self.assertTrue(scraper._is_direct_job_url(first))
        self.assertNotEqual(canonicalize_job_url(first), canonicalize_job_url(second))
        self.assertEqual(canonicalize_job_url(first), canonicalize_job_url(first + "&utm_source=x"))
        for url in (first.replace("mongodb.com", "mongodb.com.example.org"), first.replace("123", "bad"),
                    first + "&gh_jid=321", first.replace("/job/", "/search/")):
            self.assertFalse(scraper._is_direct_job_url(url))

    def test_only_exported_jobs_become_seen_and_private_runs_stay_private(self):
        public = Path("Tracker_Latest.xlsx")
        public.write_bytes(b"public workbook")
        posts = [greenhouse_post(1), greenhouse_post(2)]
        response = [{"jobs": posts}, {"content": "&lt;p&gt;Build reports from customer data using SQL and Python.&lt;/p&gt;"},
                    {"content": "Analyze operational data and build monthly reports using Excel."}]
        with patch("portals._get", side_effect=response) as get, patch("scraper.scrape_jobs") as spy, \
             patch("scraper.requests.get") as credits, patch("main.AIGatekeeper") as gate:
            gate.return_value.filter_dataframe.side_effect = lambda frame: frame.iloc[[1]].copy()
            self.run_cli("--profile", "local", "--portals-only")
            self.assertEqual(get.call_count, 3)
            spy.assert_not_called()
            credits.assert_not_called()
        urls = [canonicalize_job_url(row["absolute_url"]) for row in posts]
        self.assertEqual(set(json.loads((self.folder / "seen_jobs.json").read_text())), {urls[1]})
        self.assertEqual(public.read_bytes(), b"public workbook")
        self.assertFalse(Path("run_log.csv").exists())
        with (self.folder / "run_log.csv").open() as file:
            row = next(csv.DictReader(file))
        self.assertEqual((row["portal_retained"], row["dropped_ai_gatekeeper"], row["total_unique_jobs"]), ("1","1","1"))
        with patch("portals._get", side_effect=response):
            self.run_cli("--profile", "local", "--portals-only")
        wb = openpyxl.load_workbook(self.folder / "Tracker_Latest.xlsx")
        try:
            self.assertIn("NEW", wb.active["B2"].value)
            self.assertIn("SEEN", wb.active["B3"].value)
            self.assertEqual(wb.active["J2"].hyperlink.target, posts[0]["absolute_url"])
            self.assertEqual(dict(wb["Run Summary"].values)["Employer Leads Retained"], 2)
        finally:
            wb.close()

    def test_failed_export_does_not_mark_seen(self):
        with patch("portals._get", side_effect=[{"jobs": [greenhouse_post()]}, {"content": "Build dashboards for finance teams in SQL and Excel."}]), \
             patch("main.ExcelDashboardGenerator.generate", side_effect=PermissionError), \
             self.assertRaises(PermissionError):
            self.run_cli("--profile", "local", "--portals-only")
        self.assertFalse((self.folder / "seen_jobs.json").exists())

    def test_partial_pagination_keeps_real_matches(self):
        scraper = self.scraper(portal_ids=["sutherland"])
        first = {"content": [smart_post()], "totalFound": 2}
        with patch("portals._get", side_effect=[first, smart_details(), requests.Timeout("partial")]) as get:
            result = scraper.scrape_all_roles()
        self.assertEqual(get.call_args.kwargs["offset"], 1)
        self.assertEqual(len(result), 1)
        self.assertIn("Excel", result.iloc[0]["extracted_skills"])
        self.assertEqual(scraper.last_run_stats["portal_errors"], 1)
        self.assertEqual(scraper.last_run_stats["portal_queries_successful"], 0)

    def test_one_empty_board_cannot_hide_an_incomplete_portal_only_run(self):
        self.settings["search"]["portal_ids"] = ["ahead", "mongodb"]
        self.write_profile()
        with patch("portals._get", side_effect=[[], requests.Timeout("down")]), \
             self.assertRaises(SystemExit) as stop:
            self.run_cli("--profile", "local", "--portals-only")
        self.assertEqual(stop.exception.code, 1)
        self.assertFalse((self.folder / "Tracker_Latest.xlsx").exists())

    def test_profile_cli_overrides_reach_the_actual_portal_search(self):
        self.settings["search"]["job_titles"] = ["SQL Developer"]
        self.settings["skills_filter"] = {"target_skills": ["DAX"]}
        self.write_profile()
        post = dict(greenhouse_post(), title="Data Analyst", location={"name": "Pune"})
        with patch("portals._get", side_effect=[{"jobs": [post]}, {"content": "Build dashboards for finance teams with SQL and DAX."}]):
            self.run_cli("--profile", "local", "--portals-only", "--location", "Pune", "--role", "Data Analyst")
        wb = openpyxl.load_workbook(self.folder / "Tracker_Latest.xlsx")
        try:
            self.assertEqual(wb.active["F2"].value, "DAX")
            self.assertIn("Pune", wb.active["H2"].value)
        finally:
            wb.close()

    def test_incomplete_zero_preserves_tracker_and_clean_zero_refreshes(self):
        self.folder.mkdir()
        stable = self.folder / "Tracker_Latest.xlsx"
        wb = openpyxl.Workbook()
        wb.save(stable)
        wb.close()
        original = stable.read_bytes()
        for payload in ({"jobs": None}, {"jobs": [None]}, {"jobs": [], "meta": {"total": 5}}):
            with patch("portals._get", return_value=payload), self.assertRaises(SystemExit) as stop:
                self.run_cli("--profile", "local", "--portals-only")
            self.assertEqual(stop.exception.code, 1)
            self.assertEqual(stable.read_bytes(), original)
        with patch("portals._get", return_value={"jobs": []}), self.assertRaises(SystemExit) as stop:
            self.run_cli("--profile", "local", "--portals-only")
        self.assertEqual(stop.exception.code, 0)
        self.assertNotEqual(stable.read_bytes(), original)

    def test_lever_and_ashby_multiple_locations_and_stale_roles(self):
        scraper = self.scraper(portal_ids=["ahead", "snowflake", "ahead"])
        lever = {
            "id": "abcde123", "text": "SQL Developer", "categories": {"location": "Pune",
                "allLocations": ["Pune", "Hyderabad"]},
            "createdAt": int(datetime.fromisoformat(recent()).timestamp() * 1000),
            "hostedUrl": "https://jobs.lever.co/thinkahead/abcde123", "descriptionPlain": "SQL",
            "lists": [{"content": "<li>Fresher</li>"}],
        }
        ashby = {
            "id": "abcd2345", "title": "Power BI Developer", "location": "Bangalore",
            "secondaryLocations": [{"location": "Hyderabad"}], "publishedAt": recent(),
            "jobUrl": "https://jobs.ashbyhq.com/snowflake/abcd2345", "descriptionPlain": "DAX",
        }
        stale = (datetime.now(timezone.utc) - timedelta(days=4)).isoformat()
        jobs = [ashby, dict(ashby, id="old", publishedAt=stale), dict(ashby, id="hidden", isListed=False),
                dict(ashby, id="wrong-city", secondaryLocations=[]), dict(ashby, id="wrong-title", title="Unrelated")]
        with patch("portals._get", side_effect=[[lever], {"jobs": jobs}]) as get:
            result = scraper.scrape_all_roles()
        self.assertEqual(get.call_count, 2)
        self.assertEqual(set(result["title"]), {"SQL Developer", "Power BI Developer"})
        self.assertEqual(scraper.last_run_stats["portal_queries_successful"], 2)
        self.assertEqual(scraper.last_run_stats["portal_errors"], 0)

    def test_greenhouse_does_not_treat_edited_as_new_or_fetch_irrelevant_details(self):
        old = (datetime.now(timezone.utc) - timedelta(days=5)).isoformat()
        jobs = [dict(greenhouse_post(), first_published=old, updated_at=recent()),
                dict(greenhouse_post(456), title="Unrelated"),
                dict(greenhouse_post(789), location={"name": "Pune"})]
        with patch("portals._get", return_value={"jobs": jobs}) as get:
            result = self.scraper(portal_ids=["mongodb"]).scrape_all_roles()
        self.assertTrue(result.empty)
        self.assertEqual(get.call_count, 1)

    def test_combined_sources_share_url_identity_and_preserve_distinct_openings(self):
        scraper = self.scraper(portal_ids=["mongodb"])
        scraper.portal_only = False
        scraper.firecrawl_api_key = ""
        scraper.config["job_titles"] = ["Data Analyst"]
        one, two = greenhouse_post(1), greenhouse_post(2)
        jobspy = pd.DataFrame([{"job_url": one["absolute_url"], "title": one["title"],
                                "location": "Hyderabad, India", "company": "MongoDB", "description": "SQL"},
                               {"job_url": "https://www.linkedin.com/jobs/view/1234",
                                "title": "Data Analyst", "company": "Acme", "location": "Hyderabad",
                                "description": "SQL"}])
        with patch("portals._get", side_effect=[{"jobs": [one, two]}, {"content": "SQL"}, {"content": "SQL"}]), \
             patch("scraper.scrape_jobs", return_value=jobspy):
            result = scraper.scrape_all_roles()
        self.assertEqual(len(result), 3)
        self.assertEqual(scraper.last_run_stats["portal_retained"], 2)
        self.assertEqual(scraper.last_run_stats["jobspy_retained"], 1)

    def test_run_log_v5_upgrade_retains_existing_rows(self):
        with open("run_log.csv", "w", newline="") as file:
            writer = csv.writer(file)
            writer.writerow(V5_HEADERS)
            writer.writerow(["old"] * 15)
        self.assertTrue(migrate_and_append_run_log("run_log.csv", {"portal_retained": 3, "dropped_ai_gatekeeper": 1}))
        with open("run_log.csv") as file:
            old, new = list(csv.DictReader(file))
        self.assertEqual(old["dropped_closed_job"], "old")
        self.assertEqual(old["portal_retained"], "N/A")
        self.assertEqual(new["portal_retained"], "3")
        self.assertEqual(new["dropped_ai_gatekeeper"], "1")

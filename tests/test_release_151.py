"""Offline regressions for page identity, LinkedIn pacing and AI attribution."""

import csv
import json
import os
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import MagicMock, call, patch

import pandas as pd
import requests
from openpyxl import load_workbook

from ai_gatekeeper import AIGatekeeper
from main import RUN_LOG_HEADERS, V7_HEADERS, main, migrate_and_append_run_log
from naukri import InvalidPostingPage, explicit_city, validate_detail_page
from posting_audit import PostingAudit
from scraper import MultiPlatformJobScraper
from search_profiles import load_config, validate_config


CONFIG = Path(__file__).resolve().parents[1] / "config.yaml"
DOMAIN = "https://www.naukri.com/"
JOB = DOMAIN + "job-listings-data-analyst-acme-hyderabad-0-to-2-years-261226006237"


def response(body, status=200):
    result = MagicMock(status_code=status)
    result.json.return_value = body
    return result


def ai_response(decisions, model="example/backend:free"):
    content = json.dumps({"decisions": decisions})
    return response({"model": model, "choices": [{"message": {"content": content}}]})


def linkedin_row():
    return pd.DataFrame([{
        "title": "Data Analyst", "company": "Acme", "location": "Hyderabad",
        "description": "Entry level SQL and Excel", "site": "linkedin",
        "job_url": "https://www.linkedin.com/jobs/view/1234567890",
    }])


class ReleaseTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.addCleanup(os.chdir, os.getcwd())
        os.chdir(temp.name)
        self.cfg = load_config(CONFIG)
        self.cfg["search"]["job_titles"] = ["Data Analyst", "SQL Developer"]
        self.cfg["firecrawl"]["enabled"] = False

    def test_resolved_url_beats_echoed_request(self):
        for field, changed in (
            ("url", DOMAIN + "data-analyst-jobs-in-hyderabad?expJD=true"),
            ("ogUrl", DOMAIN + "job-listings-261226006596"),
            ("canonicalURL", JOB.replace("naukri.com", "naukri.com.example")),
            ("og:url", "https://example.com/other"),
        ):
            with self.subTest(field=field), self.assertRaises(InvalidPostingPage):
                validate_detail_page(JOB, {"sourceURL": JOB, field: changed}, "# Data Analyst")

    def test_native_id_allows_tracking_and_recommendations(self):
        page = ("# Data Analyst\n## Job description\nBuild dashboards.\n## Similar jobs\n"
                "[A](/job-listings-261226001111)\n[B](/job-listings-261226002222)")
        validate_detail_page(JOB, {"url": DOMAIN + "job-listings-261226006237?src=abc",
                                   "canonicalUrl": JOB + "/"}, page)
        validate_detail_page(JOB, {"title": "Data Analyst Jobs in Hyderabad | Acme"}, page)

    def test_search_page_without_final_url(self):
        for body in ("# Software Engineer Jobs In Hyderabad Secunderabad\n5,550 jobs",
                     "[A](/job-listings-261226001111)\n[B](/job-listings-261226002222)"):
            with self.subTest(body=body), self.assertRaises(InvalidPostingPage):
                validate_detail_page(JOB, {"sourceURL": JOB}, body)

    def test_invalid_page_never_replaces_company_or_experience(self):
        sc = MultiPlatformJobScraper(self.cfg)
        sc.firecrawl_api_key = "fake"
        data = {"markdown": "# Wrong role\n[Other](https://www.naukri.com/other-jobs-careers-1)\n12 years",
                "metadata": {"sourceURL": JOB, "url": DOMAIN + "developer-jobs-in-hyderabad"}}
        row = dict(site="Naukri", title="Data Analyst", job_url=JOB, company="Acme",
                   location="Hyderabad", search_query="Data Analyst", description="Junior")
        with patch("scraper.requests.post", return_value=response({"success": True, "data": data})):
            self.assertEqual(sc._prepare_naukri([row, row.copy()], "Hyderabad"), [])
        self.assertEqual(sc.last_run_stats["fc_detail_attempts"], 1)
        self.assertEqual(sc.last_run_stats["fc_identity_mismatches"], 1)
        self.assertEqual(sc.last_run_stats["fc_markdown_hits"], 0)
        record, = sc.audit.records.values()
        self.assertEqual((record["company"], record["outcome"]), ("Acme", "rejected"))
        self.assertIn("Invalid Naukri page", record["reasons"])

    def test_city_evidence_skips_wrong_city_before_page_request(self):
        self.cfg["firecrawl"].update(enabled=True, query_strategy="exact")
        self.cfg["search"]["job_titles"] = ["Data Analyst"]
        stamp = datetime.now().strftime("%d%m%y")
        items = [{"title": "Data Analyst", "url": JOB.replace("hyderabad", city).replace(
            "261226006237", stamp + suffix), "description": body} for city, suffix, body in (
                ("mohali", "123456", "Jobs in Hyderabad"),
                ("", "123457", "Location: Guntur"),
            )]
        sc = MultiPlatformJobScraper(self.cfg)
        sc.firecrawl_api_key = "fake"
        with patch("scraper.requests.post", return_value=response({"success": True, "data": items})) as post, \
             patch("scraper.scrape_jobs", return_value=pd.DataFrame()):
            self.assertTrue(sc.scrape_all_roles().empty)
        post.assert_called_once()
        self.assertEqual(sc.last_run_stats["dropped_location_naukri"], 2)
        self.assertEqual({r["location"] for r in sc.audit.records.values()}, {"Mohali", "Guntur"})

    def test_repeated_city_in_title_and_slug_does_not_become_company(self):
        sc = MultiPlatformJobScraper(self.cfg)
        slug = "job-listings-business-associate-mohali-acme-ltd-mohali-0-to-1-years-280126019264"
        _, company = sc._extract_clean_metadata("Business Associate - Mohali", DOMAIN + slug, "Naukri")
        self.assertEqual(company, "Acme Ltd")
        _, company = sc._extract_clean_metadata("Business Associate", DOMAIN + slug, "Naukri")
        self.assertEqual(company, "Mohali Acme Ltd")

    def test_generic_location_labels_do_not_invent_a_city(self):
        for label in ("Not disclosed", "Anywhere in India", "Remote", "To be decided", "Work from home"):
            self.assertEqual(explicit_city(label), "")
        self.assertEqual(explicit_city("Guntur, Andhra Pradesh"), "Guntur")

    def test_linkedin_spacing_and_partial_rate_limit(self):
        for throttled, seconds in ((False, 8), (True, 60)):
            with self.subTest(throttled=throttled):
                sc = MultiPlatformJobScraper(self.cfg)
                first = linkedin_row()
                if throttled:
                    first.attrs["errors"] = {"linkedin": "response status code 429 (blocked)"}
                with patch("scraper.scrape_jobs", side_effect=[first, pd.DataFrame()]) as jobs, \
                     patch("scraper.time.time", return_value=100), patch("scraper.time.sleep") as wait:
                    result = sc.scrape_all_roles()
                self.assertEqual(jobs.call_count, 2)
                self.assertEqual(len(result), 1)
                self.assertEqual(wait.call_args_list, [call(seconds)])
                self.assertEqual(sc.last_run_stats["linkedin_rate_limits"], int(throttled))
                self.assertEqual(sc.last_run_stats["jobspy_queries_partial"], int(throttled))

    def test_last_query_retry_after_carries_to_next_launch(self):
        self.cfg["search"]["job_titles"] = ["Data Analyst"]
        resp = requests.Response()
        resp.status_code = 429
        resp.headers["Retry-After"] = "95"
        marker = Path(".linkedin_retry_at")
        first = MultiPlatformJobScraper(self.cfg)
        first.cooldown_file = marker
        with patch("scraper.time.time", return_value=100), patch("scraper.time.sleep") as wait, \
             patch("scraper.scrape_jobs", side_effect=requests.HTTPError(response=resp)):
            first.scrape_all_roles()
        wait.assert_not_called()
        self.assertEqual(marker.read_text(encoding="ascii"), "195")
        for now, expected in ((105, [call(90)]), (196, [])):
            sc = MultiPlatformJobScraper(self.cfg)
            sc.cooldown_file = marker
            with patch("scraper.time.time", return_value=now), patch("scraper.time.sleep") as wait, \
                 patch("scraper.scrape_jobs", return_value=pd.DataFrame()):
                sc.scrape_all_roles()
            self.assertEqual(wait.call_args_list, expected)

    def test_retry_after_http_date_and_ordinary_network_errors(self):
        sc = MultiPlatformJobScraper(self.cfg)
        resp = requests.Response()
        resp.status_code = 429
        resp.headers["Retry-After"] = "Thu, 01 Jan 1970 00:04:00 GMT"
        with patch("scraper.time.time", return_value=100), patch("scraper.time.sleep") as wait:
            sc._linkedin_throttled("network unavailable")
            sc._linkedin_throttled(requests.HTTPError(response=resp))
            sc._wait_for_jobspy(False, True)
        wait.assert_called_once_with(140)
        self.assertEqual(sc.last_run_stats["linkedin_rate_limits"], 1)

    def test_delay_validation(self):
        for field in ("linkedin_delay_seconds", "linkedin_cooldown_seconds"):
            for invalid in (0, -1, 3601, 1.5, True):
                with self.subTest(field=field, invalid=invalid), self.assertRaisesRegex(ValueError, field):
                    validate_config({**self.cfg, "search": {**self.cfg["search"], field: invalid}})

    def test_fallback_model_only_attributed_to_judged_rows(self):
        self.cfg["ai_gatekeeper"].update(model="missing", fallback_model="openrouter/free")
        gate = AIGatekeeper(self.cfg)
        gate.api_key = "fake"
        audit = PostingAudit()
        rows = pd.DataFrame({"_audit_id": [audit.add("linkedin"), audit.add("linkedin")]}, index=[4, 5])
        answers = [response({}, 404), ai_response([{"id": "4", "fit_score": 2},
                                                   {"id": 5, "fit_score": None}, {"id": 888, "fit_score": 9}])]
        with patch("ai_gatekeeper.requests.post", side_effect=answers):
            filtered = gate.filter_dataframe(rows)
        audit.after_ai(rows, filtered, gate.last_rejections, gate=gate)
        self.assertEqual(list(filtered.index), [5])
        self.assertEqual(gate.last_status, "partial")
        self.assertEqual(audit.records[0]["ai_route"], "openrouter/free")
        self.assertEqual(audit.records[0]["ai_model"], "example/backend:free")
        self.assertEqual(audit.records[1]["ai_status"], "no decision")
        self.assertNotIn("ai_model", audit.records[1])

    def test_unreported_model_and_failed_request_clear_previous_results(self):
        gate = AIGatekeeper(self.cfg)
        gate.api_key = "fake"
        frame = linkedin_row()
        for model in (None, "=CMD()"):
            with patch("ai_gatekeeper.requests.post", return_value=ai_response([{"id": 0, "fit_score": 2}], model)):
                self.assertTrue(gate.filter_dataframe(frame).empty)
                self.assertEqual(gate.last_model, "unreported")
        with patch("ai_gatekeeper.requests.post", side_effect=requests.Timeout):
            self.assertIs(gate.filter_dataframe(frame), frame)
        self.assertEqual((gate.last_status, gate.last_model, gate.evaluated_ids), ("failed open", "", set()))
        self.assertEqual(gate.last_rejections, {})
        self.assertEqual(gate.last_route, "openrouter/free")

    def test_v7_migration_never_attributes_a_model_to_historical_runs(self):
        with open("run_log.csv", "w", encoding="utf8", newline="") as stream:
            csv.writer(stream).writerows([V7_HEADERS, ["old"] * len(V7_HEADERS)])
        self.assertTrue(migrate_and_append_run_log("run_log.csv", {"ai_model": "new/model"}))
        with open("run_log.csv", encoding="utf8", newline="") as stream:
            old, new = csv.DictReader(stream)
        self.assertTrue(all(old[h] == "old" for h in V7_HEADERS))
        self.assertTrue(all(old[h] == "N/A" for h in RUN_LOG_HEADERS[len(V7_HEADERS):]))
        self.assertEqual(new["ai_model"], "new/model")

    def test_zero_matches_still_report_responding_model_everywhere(self):
        args = ["main.py", "--config", str(CONFIG), "--role", "Data Analyst"]
        reply = ai_response([{"id": 0, "fit_score": 2}])
        with patch.dict(os.environ, {"FIRECRAWL_API_KEY": "", "OPENROUTER_API_KEY": "fake"}), \
             patch.object(sys, "argv", args), patch("scraper.scrape_jobs", return_value=linkedin_row()), \
             patch.object(MultiPlatformJobScraper, "get_remaining_credits", return_value=None), \
             patch("ai_gatekeeper.requests.post", return_value=reply) as request, self.assertRaises(SystemExit) as stop:
            main()
        self.assertEqual(stop.exception.code, 0)
        request.assert_called_once()
        self.assertEqual(request.call_args.kwargs["json"]["model"], "openrouter/free")
        audit_file, = Path("audits").glob("*.csv")
        for file in (Path("run_log.csv"), audit_file):
            with file.open(encoding="utf-8-sig", newline="") as stream:
                entry, = csv.DictReader(stream)
            self.assertEqual(entry["ai_route"], "openrouter/free")
            self.assertEqual(entry["ai_model"], "example/backend:free")
            self.assertEqual(entry["ai_status"], "evaluated")
        book = load_workbook("Tracker_Latest.xlsx", read_only=True)
        self.addCleanup(book.close)
        summary = dict(book["Run Summary"].iter_rows(max_col=2, values_only=True))
        self.assertEqual(summary["AI Response Model"], "example/backend:free")
        self.assertEqual(summary["AI Route"], "openrouter/free")

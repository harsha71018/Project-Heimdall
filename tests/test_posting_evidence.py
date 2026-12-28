"""Experience reconciliation and workbook regression tests. No live services."""

import csv
import json
import os
import sys
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import MagicMock, patch

import pandas as pd
from openpyxl import load_workbook

from ai_gatekeeper import AIGatekeeper
from excel_generator import ExcelDashboardGenerator
from experience_history import recent_requirements, review_reason
from main import V8_HEADERS, main, migrate_and_append_run_log
from scraper import MultiPlatformJobScraper
from search_profiles import load_config


CONFIG = Path(__file__).resolve().parents[1] / "config.yaml"
GOOD = "Maintain SQL reporting and build dashboards for the finance team."
URL = "https://www.linkedin.com/jobs/view/4504752467"


def job(description, number="4504752467", **extras):
    return dict({"title": "Data Analyst", "site": "linkedin", "company": "Acme",
                 "location": "Hyderabad", "description": description, "id": "li-" + number,
                 "job_url": f"https://www.linkedin.com/jobs/view/{number}"}, **extras)


def reply(decisions):
    answer = MagicMock(status_code=200)
    answer.json.return_value = {
        "model": "test/example:free",
        "choices": [{"message": {"content": json.dumps({"decisions": decisions})}}],
    }
    return answer


class EvidenceTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.addCleanup(os.chdir, os.getcwd())
        os.chdir(temp.name)
        self.config = load_config(CONFIG)
        self.config["firecrawl"]["enabled"] = False
        self.config["search"]["job_titles"] = ["Data Analyst"]

    def run_search(self, *rows, mode="balanced"):
        sc = MultiPlatformJobScraper(self.config, active_mode=mode)
        with patch("scraper.scrape_jobs", return_value=pd.DataFrame(rows)) as request:
            frame = sc.scrape_all_roles()
        self.limit = request.call_args.kwargs["results_wanted"]
        self.sc = sc
        return frame

    def run_cli(self, jobs, answer, empty=False):
        with patch.dict(os.environ, {"OPENROUTER_API_KEY": "fake", "FIRECRAWL_API_KEY": ""}), \
             patch.object(sys, "argv", ["main.py", "--config", str(CONFIG), "--role", "Data Analyst"]), \
             patch.object(MultiPlatformJobScraper, "get_remaining_credits", return_value=None), \
             patch("scraper.scrape_jobs", return_value=pd.DataFrame(jobs)), \
             patch("ai_gatekeeper.requests.post", return_value=answer) as post:
            if empty:
                with self.assertRaises(SystemExit) as stop:
                    main()
                self.assertEqual(stop.exception.code, 0)
            else:
                main()
        return post

    def test_balanced_requests_ten_exhaustive_stays_fourteen(self):
        for mode, count in (("balanced", 10), ("exhaustive", 14), ("frugal", 8)):
            self.run_search(mode=mode)
            self.assertEqual(self.limit, count)

    def test_incomplete_copy_cannot_escape_other_copies_minimum(self):
        empty = job(None, job_url="https://in.linkedin.com/jobs/view/analyst-4504752467")
        full = job("Minimum 5 years of experience.")
        for rows in ([empty, full, full], [full, empty, full]):
            self.assertTrue(self.run_search(*rows).empty)
            self.assertEqual(self.sc.last_run_stats["dropped_experience_ceiling"], 3)
            for entry in self.sc.audit.records.values():
                self.assertIn("5 Years", entry["experience_observed"])
                self.assertIn("5 Years", entry["reasons"])

    def test_excluded_title_cannot_hide_a_minimum_from_other_copies(self):
        self.assertTrue(self.run_search(job(GOOD), job("5+ years required", title="Senior Analyst")).empty)
        self.assertEqual(self.sc.last_run_stats["dropped_experience_ceiling"], 1)
        self.assertEqual(self.sc.last_run_stats["dropped_senior_title"], 1)

    def test_same_id_different_apply_links_share_requirements(self):
        first = job(None, job_url_direct="https://www.linkedin.com/jobs/view/111111")
        second = job("Minimum 5 years of experience.", job_url_direct="https://www.linkedin.com/jobs/view/222222")
        self.assertTrue(self.run_search(first, second).empty)

    def test_different_ids_same_labels_stay_independent(self):
        frame = self.run_search(job("Minimum 5 years of experience."), job(GOOD, "777777"))
        self.assertEqual(frame["id"].tolist(), ["li-777777"])
        self.assertEqual(frame.iloc[0]["review_reason"], "")

    def test_rich_copy_beats_title_only_in_either_order(self):
        full = job(GOOD + " Minimum 1 year of experience.")
        for pair in ([job("Data Analyst"), full], [full, job(None)]):
            frame = self.run_search(*pair)
            self.assertEqual(len(frame), 1)
            self.assertEqual(frame.iloc[0]["description"], full["description"])
            self.assertFalse(frame.iloc[0]["review_reason"])

    def test_mixed_units_and_preferred_experience(self):
        frame = self.run_search(job("1 year of experience"), job("Minimum 36 months of experience."))
        self.assertTrue(frame.empty)
        frame = self.run_search(job(GOOD), job("5 years of experience preferred."))
        self.assertEqual(len(frame), 1)

    def test_short_truncated_and_unavailable_descriptions(self):
        for value in ("SQL", "Data Analyst", "N/A", "Unavailable...", "Sign in to see more information",
                      "Apply today for a job in our growing team..."):
            self.assertTrue(review_reason(value, "Data Analyst", ""))
        self.assertFalse(review_reason(GOOD, "Data Analyst", ""))
        self.assertTrue(self.run_search(job(float("nan"))).iloc[0]["review_reason"])

    def test_profile_history_uses_timestamp_without_refreshing_a_missing_value(self):
        folder = Path("profiles/local/audits")
        self.config["output"]["audit_dir"] = str(folder)
        self.run_search(job("Minimum 5 years of experience."))
        audit_file = self.sc.audit.save(folder)
        with audit_file.open(encoding="utf-8-sig", newline="") as stream:
            record, = csv.DictReader(stream)
        self.assertIn(datetime.fromisoformat(record["experience_observed_at"]).strftime("%Y-%m-%d_%H%M%S"),
                      audit_file.name)
        prior = datetime.now().replace(microsecond=0) - timedelta(days=4)
        audit_file.rename(folder / f"posting_audit_{prior:%Y-%m-%d_%H%M%S}_abc12345.csv")
        self.assertTrue(self.run_search(job(None)).empty)
        row = self.sc.audit.records[0]
        self.assertEqual(row["experience_observed"], "")
        self.assertEqual(row["experience_recorded_at"], prior.isoformat())
        self.sc.audit.save(folder)
        self.assertEqual(recent_requirements(folder, datetime.now())[URL][0], prior)
        self.assertFalse(recent_requirements(folder, datetime.now() + timedelta(days=46)))
        self.config["output"]["audit_dir"] = "profiles/other/audits"
        self.assertTrue(self.run_search(job(None)).iloc[0]["review_reason"])

    def test_only_prior_observed_numbers_are_imported_from_legacy_audit(self):
        folder = Path("audits")
        folder.mkdir()
        path = folder / f"posting_audit_{datetime.now():%Y-%m-%d_%H%M%S}_abc12345.csv"
        with path.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(["source", "url", "reasons"])
            reason = "Experience outside limits (min <= 2, upper <= 3): 3 - 13 Years; 3+ Yrs"
            writer.writerow(["linkedin", URL, reason])
            writer.writerow(["linkedin", URL + "9", "AI: fit 2 below 6"])
            writer.writerow(["Naukri", "https://www.naukri.com/job-listings-261226006237", reason])
        self.assertEqual(set(recent_requirements(folder, datetime.now())), {URL})
        self.assertTrue(self.run_search(job(None)).empty)
        self.assertIn("3 - 13 Years", self.sc.audit.records[0]["reasons"])
        changed = self.run_search(job("Minimum 1 year of experience."))
        self.assertIn("Conflicting", changed.iloc[0]["review_reason"])
        self.sc.audit.manual_review(changed)
        self.sc.audit.save(folder)
        self.assertTrue(self.run_search(job(None)).empty)

    def test_review_only_never_calls_ai_or_marks_seen_and_status_round_trips(self):
        post = self.run_cli([job(None)], None, empty=True)
        post.assert_not_called()
        self.assertFalse(Path("seen_jobs.json").exists())
        with open("run_log.csv", encoding="utf8") as stream:
            row, = csv.DictReader(stream)
        self.assertEqual((row["manual_review"], row["total_unique_jobs"], row["jobspy_retained"]), ("1", "0", "0"))
        book = load_workbook("Tracker_Latest.xlsx")
        try:
            self.assertEqual(book.active["D2"].value, "No Jobs Found")
            sheet = book["Manual Review"]
            self.assertEqual(sheet["J2"].hyperlink.target, URL)
            self.assertIn("unavailable", sheet["N2"].value)
            self.assertTrue(sheet.data_validations.count)
            sheet["K2"], sheet["L2"] = "Applied", "Checked with recruiter"
            book.save("Tracker_Latest.xlsx")
        finally:
            book.close()
        gen = ExcelDashboardGenerator(self.config)
        self.assertEqual(gen.applications_ledger[URL]["status"], "Applied")
        self.assertEqual(gen.applications_ledger[URL]["notes"], "Checked with recruiter")
        gen.generate(self.run_search(job(GOOD)))
        book = load_workbook("Tracker_Latest.xlsx")
        try:
            self.assertEqual(book.active["K2"].value, "Applied")
            self.assertEqual(book.active["L2"].value, "Checked with recruiter")
        finally:
            book.close()

    def test_mixed_batch_scores_explanations_and_review_ids_stay_aligned(self):
        decisions = [{"id": 1, "fit_score": 2, "reason": "Wrong domain."},
                     {"id": 0, "fit_score": 8.5, "reason": "=untrusted()"}]
        post = self.run_cli([job(None), job(GOOD, "777777"), job(GOOD, "888888")], reply(decisions))
        post.assert_called_once()
        payload = post.call_args.kwargs["json"]["messages"][1]["content"]
        self.assertEqual(len(json.loads(payload.split("\n", 1)[1])), 2)
        audit, = Path("audits").glob("*.csv")
        with audit.open(encoding="utf-8-sig", newline="") as stream:
            review, yes, no = csv.DictReader(stream)
        self.assertEqual((review["outcome"], review["ai_fit_score"]), ("manual_review", ""))
        self.assertEqual((yes["ai_fit_score"], yes["ai_explanation"]), ("8.5", "'=untrusted()"))
        self.assertEqual((no["ai_fit_score"], no["ai_explanation"]), ("2.0", "Wrong domain."))
        self.assertEqual(set(json.loads(Path("seen_jobs.json").read_text())), {job(GOOD, "777777")["job_url"]})
        book = load_workbook("Tracker_Latest.xlsx")
        try:
            self.assertEqual(book.active["M2"].value, 8.5)
            self.assertEqual(book.active["N2"].value, "'=untrusted()")
            self.assertEqual(book.active["N2"].data_type, "s")
            self.assertEqual(book["Manual Review"]["J2"].hyperlink.target, URL)
        finally:
            book.close()

    def test_missing_score_does_not_report_the_fail_open_default(self):
        gate = AIGatekeeper(self.config)
        gate.api_key = "test"
        with patch("ai_gatekeeper.requests.post", return_value=reply([{"id": 0, "is_domain_match": True}])):
            result = gate.filter_dataframe(pd.DataFrame([job(GOOD)]))
        self.assertEqual(result.iloc[0]["ai_fit_score"], "")
        self.assertEqual(result.iloc[0]["ai_explanation"], "")

    def test_v8_history_migrates_without_fabricated_review_counts(self):
        with open("run_log.csv", "w", encoding="utf8", newline="") as stream:
            csv.writer(stream).writerows([V8_HEADERS, ["old"] * len(V8_HEADERS)])
        self.assertTrue(migrate_and_append_run_log("run_log.csv", {"manual_review": 5}))
        with open("run_log.csv", encoding="utf8", newline="") as stream:
            old, new = csv.DictReader(stream)
        self.assertTrue(all(old[h] == "old" for h in V8_HEADERS))
        self.assertEqual((old["manual_review"], new["manual_review"]), ("N/A", "5"))

import os
import re
import json
import glob
import tempfile
import uuid
from datetime import datetime
from typing import Dict, Any, Optional, List, Tuple

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
import pandas as pd
from url_utils import canonicalize_job_url, IDENTITY_QUERY_PARAMS
from ledger_utils import backup_identity_migration, normalize_applications

SYNC_STAMP_SHEET = "_sync_stamp"


class ExcelDashboardGenerator:
    """
    Builds a styled, interactive Excel Workbook for job application tracking.
    Features:
    - Native openpyxl hyperlinks (handles long UTM tracking URLs safely)
    - Persistent Application Status & Notes memory via applications.json (atomic writes)
    - Archive-safe sync: leads/ sorted by filename, Tracker_Latest*.xlsx always takes final precedence
    - Dedicated 'Applied & In Progress' tab preserving active applications across days
    - Tab 'Run Summary' audit dashboard
    - Formula injection sanitization for untrusted strings
    """

    APPLIED_TAB_NAME = "Applied & In Progress"
    REVIEW_TAB_NAME = "Manual Review"

    def __init__(self, config: Dict[str, Any]):
        self.experience_ceiling = config.get("search", {}).get("max_experience_years", 2)
        self.output_config = config.get("output", {})
        self.filename = self.output_config.get("filename", "Job_Applications_Tracker.xlsx")
        self.sheet_name = self.output_config.get("sheet_name", "Active Job Leads")
        self.status_options = self.output_config.get("status_options", [
            "Not Applied", "Applied", "Referral Requested",
            "Screening Call", "Interviewing", "Assessment", "Rejected", "Offer Received", "Ignored", "Not Accepting Applications"
        ])
        self.leads_dir = self.output_config.get("leads_dir", "leads")
        self.stable_filename = self.output_config.get("stable_filename", "Tracker_Latest.xlsx")
        self.applications_file = self.output_config.get("applications_file", "applications.json")
        self.applications_ledger = self._sync_and_load_applications()

    @staticmethod
    def _stamp_key(url: str, company: str, title: str) -> str:
        """Ledger key for a row: canonical URL, falling back to company::title."""
        norm = canonicalize_job_url(url) if url else ""
        if norm:
            return norm
        return f"{(company or '').strip().lower()}::{(title or '').strip().lower()}"

    @staticmethod
    def _file_mtime(path: str) -> float:
        try:
            return os.path.getmtime(path)
        except OSError:
            return 0.0

    @staticmethod
    def _read_sync_stamps(wb) -> Dict[str, Tuple[str, str]]:
        """
        Reads the hidden stamp sheet written by generate().

        Maps key -> (status, notes) exactly as written when the workbook was
        generated. A cell whose CURRENT value differs from its stamp is a HUMAN
        EDIT and must win over the ledger - even from a dated leads/ archive.

        Workbooks without a stamp sheet (hand-made, or created before this
        feature) keep the previous precedence rules unchanged.
        """
        stamps: Dict[str, Tuple[str, str]] = {}
        if SYNC_STAMP_SHEET not in wb.sheetnames:
            return stamps
        ws = wb[SYNC_STAMP_SHEET]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            status = "" if len(row) < 2 or row[1] is None else str(row[1])
            notes = "" if len(row) < 3 or row[2] is None else str(row[2])
            stamp_key = canonicalize_job_url(str(row[0])) or str(row[0])
            stamps[str(row[0])] = (status, notes)
            stamps.setdefault(stamp_key, (status, notes))
        return stamps

    @staticmethod
    def _sanitize_cell_value(val: Any) -> str:
        """Neutralizes spreadsheet formula injection on untrusted strings."""
        if val is None:
            return ""
        s = str(val)
        if s and s != "-" and s[0] in ("=", "+", "-", "@"):
            return f"'{s}"
        return s

    @staticmethod
    def _unescape_cell_value(val: Any) -> str:
        """Strips leading formula-escape single quote when syncing back from Excel."""
        if val is None:
            return ""
        s = str(val).strip()
        if len(s) > 1 and s[0] == "'" and s[1] in ("=", "+", "-", "@"):
            return s[1:].strip()
        return s

    def _atomic_save_applications(self, ledger: Dict[str, Dict[str, str]]) -> None:
        """Atomically writes applications.json using a temp file and os.replace."""
        abs_target = os.path.abspath(self.applications_file)
        parent_dir = os.path.dirname(abs_target)
        os.makedirs(parent_dir, exist_ok=True)
        tmp_path = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="w", dir=parent_dir, delete=False, encoding="utf-8", suffix=".tmp"
            ) as tmp_f:
                tmp_path = tmp_f.name
                json.dump(ledger, tmp_f, indent=2)
                tmp_f.flush()
                os.fsync(tmp_f.fileno())
            os.replace(tmp_path, abs_target)
        except Exception as e:
            print(f"[!] Warning: Could not save '{self.applications_file}': {e}")
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    def _get_ordered_sync_candidates(self) -> List[Tuple[str, bool]]:
        """
        Gathers candidate tracker workbooks as (filepath, is_primary_tracker) tuples:
        1. Historical archives in leads/Job_Leads_*.xlsx sorted strictly by filename
           (so opening an old archive in Excel and touching its mtime never overrides newer runs).
        2. Primary trackers (Tracker_Latest*.xlsx and filename) sorted by mtime and placed LAST
           so edits in Tracker_Latest*.xlsx always win and can revert statuses to 'Not Applied'.
        """
        archive_candidates = []
        primary_candidates = []
        seen_abs = set()

        if os.path.isdir(self.leads_dir):
            pattern = os.path.join(self.leads_dir, "Job_Leads_*.xlsx")
            lead_files = sorted(glob.glob(pattern), key=lambda p: os.path.basename(p))
            for p in lead_files:
                abs_p = os.path.abspath(p)
                if os.path.exists(abs_p) and abs_p not in seen_abs:
                    seen_abs.add(abs_p)
                    archive_candidates.append((p, False))

        primary_raw = []
        if self.stable_filename:
            base, ext = os.path.splitext(self.stable_filename)
            dir_name = os.path.dirname(self.stable_filename) or "."
            base_name = os.path.basename(base)
            # Strictly match stable_filename and its direct lock fallbacks (_Latest, timestamps).
            # Do NOT match different profile workbooks like Tracker_Latest_IT_Support.xlsx
            file_pattern = re.compile(
                rf"^{re.escape(base_name)}(?:_Latest)*(_\d{{8}}_\d{{6}})?{re.escape(ext)}$",
                re.IGNORECASE
            )
            if os.path.isdir(dir_name):
                try:
                    for fname in os.listdir(dir_name):
                        if file_pattern.match(fname):
                            candidate = os.path.join(dir_name, fname)
                            if os.path.isfile(candidate):
                                primary_raw.append(candidate)
                except OSError:
                    pass
            if os.path.exists(self.stable_filename) and self.stable_filename not in primary_raw:
                primary_raw.append(self.stable_filename)

        if self.filename and os.path.exists(self.filename):
            primary_raw.append(self.filename)

        def _mtime_key(path: str):
            try:
                return (round(os.path.getmtime(path), 3), os.path.basename(path))
            except OSError:
                return (0.0, os.path.basename(path))

        primary_raw.sort(key=_mtime_key)
        for p in primary_raw:
            abs_p = os.path.abspath(p)
            if abs_p not in seen_abs:
                seen_abs.add(abs_p)
                primary_candidates.append((p, True))

        return archive_candidates + primary_candidates

    def _sync_sheet_into_ledger(
        self,
        ws,
        ledger: Dict[str, Dict[str, str]],
        allow_revert: bool = False,
        baseline: Optional[Dict[str, Dict[str, str]]] = None,
        initial_ledger_keys: Optional[set] = None,
        stamps: Optional[Dict[str, Tuple[str, str]]] = None,
        source_mtime: float = 0.0,
        source_id: str = "",
        source_version: str = ""
    ) -> int:
        """Extracts status, notes, and job metadata from a worksheet into ledger."""
        if baseline is None:
            baseline = {}
        if initial_ledger_keys is None:
            initial_ledger_keys = set()

        headers = [str(cell.value or "").strip() for cell in ws[1]]
        header_indices = {}
        for idx, h in enumerate(headers, 1):
            h_lower = h.lower()
            if "application status" in h_lower:
                header_indices["status"] = idx
            elif "referral / notes" in h_lower or "notes" in h_lower:
                header_indices["notes"] = idx
            elif "apply action" in h_lower or "apply" in h_lower:
                header_indices["apply"] = idx
            elif "company" in h_lower:
                header_indices["company"] = idx
            elif "title" in h_lower:
                header_indices["title"] = idx
            elif "location" in h_lower:
                header_indices["location"] = idx
            elif "platform" in h_lower:
                header_indices["platform"] = idx

        status_col = header_indices.get("status")
        notes_col = header_indices.get("notes")
        apply_col = header_indices.get("apply")
        company_col = header_indices.get("company")
        title_col = header_indices.get("title")
        location_col = header_indices.get("location")
        platform_col = header_indices.get("platform")

        if not (status_col or notes_col):
            return 0

        updates = 0
        for row in range(2, ws.max_row + 1):
            raw_status = ws.cell(row=row, column=status_col).value if status_col else ""
            raw_notes = ws.cell(row=row, column=notes_col).value if notes_col else ""

            status_val = self._unescape_cell_value(raw_status)
            notes_val = self._unescape_cell_value(raw_notes)

            apply_cell = ws.cell(row=row, column=apply_col) if apply_col else None
            url_target = ""
            if apply_cell:
                if apply_cell.hyperlink and apply_cell.hyperlink.target:
                    url_target = str(apply_cell.hyperlink.target).strip()
                elif apply_cell.value and str(apply_cell.value).strip().startswith("http"):
                    url_target = str(apply_cell.value).strip()

            norm_url = canonicalize_job_url(url_target) if url_target else ""
            company_orig = self._unescape_cell_value(
                ws.cell(row=row, column=company_col).value if company_col else ""
            )
            title_orig = self._unescape_cell_value(
                ws.cell(row=row, column=title_col).value if title_col else ""
            )
            location_orig = self._unescape_cell_value(
                ws.cell(row=row, column=location_col).value if location_col else ""
            )
            platform_orig = self._unescape_cell_value(
                ws.cell(row=row, column=platform_col).value if platform_col else ""
            )

            company_val = company_orig.lower()
            title_val = title_orig.lower()

            if norm_url:
                key = norm_url
            elif company_val and title_val and company_val not in ("no jobs found", "no active applications yet"):
                key = f"{company_val}::{title_val}"
            else:
                key = ""

            if not key:
                continue

            # --- Human-edit detection (archive data-loss fix) ---------------
            # The stamp records what generate() wrote into this cell. If the cell
            # now differs, a human edited it - that edit must be honoured even
            # when it lives in a dated leads/ archive.
            legacy_key = canonicalize_job_url(url_target, native_ids=False) or key
            stamp = stamps.get(legacy_key, stamps.get(key)) if stamps else None
            existing_meta = ledger.get(key, {})
            observations = dict(existing_meta.get("_sync_observations", {}))
            observation_key = source_id + "::" + legacy_key
            previous = observations.get(observation_key)
            # Once an edit was consumed, compare against the last observed cells.
            # A subsequent notes-only save must not replay the earlier status edit.
            if stamp is not None and source_id:
                if previous and previous[0] == source_version:
                    stamp = tuple(previous[1:3])
                observed = [source_version, status_val, notes_val]
                if previous != observed:
                    observations[observation_key] = observed
                    if key in ledger:
                        ledger[key]["_sync_observations"] = observations
                        updates += 1
            is_human_edit = stamp is not None and (
                status_val != stamp[0] or notes_val != stamp[1]
            )

            if is_human_edit:
                existing_meta = ledger.get(key, {})
                field_times = dict(existing_meta.get("_field_edited_at", {}))
                if "_field_edited_at" not in existing_meta and existing_meta.get("_edited_at"):
                    field_times = dict.fromkeys(("status", "notes"), existing_meta["_edited_at"])
                merged = {
                    "status": existing_meta.get("status", stamp[0] or "Not Applied"),
                    "notes": existing_meta.get("notes", stamp[1]),
                }
                changed = False
                for field, value, original in (("status", status_val or "Not Applied", stamp[0] or "Not Applied"),
                                                ("notes", notes_val, stamp[1])):
                    if value != original and source_mtime >= (field_times.get(field) or 0):
                        merged[field] = value
                        field_times[field] = source_mtime
                        changed = True
                if not changed:
                    continue

                ledger[key] = {
                    **existing_meta,
                    **merged,
                    "company": company_orig or existing_meta.get("company", ""),
                    "title": title_orig or existing_meta.get("title", ""),
                    "location": location_orig or existing_meta.get("location", ""),
                    "platform": platform_orig or existing_meta.get("platform", ""),
                    "url": url_target or existing_meta.get("url", ""),
                    "last_updated": datetime.now().strftime("%Y-%m-%d"),
                    "_edited_at": max(field_times.values(), default=0),
                    "_field_edited_at": field_times,
                    **({"_sync_observations": observations} if source_id else {}),
                }
                updates += 1
                continue

            # Fix N2: Old archives in leads/ cannot resurrect or modify keys already in applications.json
            if not allow_revert and key in initial_ledger_keys:
                continue

            eff_status = status_val if (status_val and status_val != "None") else "Not Applied"
            eff_notes = notes_val or ""

            # Fix N1: If cell matches pre-sync baseline, skip so unchanged tabs don't stomp active edits
            if key in baseline:
                base_status = baseline[key].get("status", "Not Applied")
                base_notes = baseline[key].get("notes", "")
                if eff_status == base_status and eff_notes == base_notes:
                    continue

            # CONFLICT RESOLUTION FIX:
            # If the ledger already holds an active human edit (e.g. from an archive edit), an unchanged
            # stamped cell in another sheet (such as an untouched primary tracker) must NEVER overwrite it!
            if key in ledger and ledger[key].get("_edited_at") is not None:
                continue

            is_default_empty = (status_val in ["", "Not Applied", "None"]) and not notes_val
            if is_default_empty:
                if allow_revert and key in ledger:
                    prev_status = ledger[key].get("status", "Not Applied")
                    prev_notes = ledger[key].get("notes", "")
                    # A human edit recorded from another workbook (e.g. a dated
                    # leads/ archive) must not be reverted by a stale primary.
                    pending_human_edit = ledger[key].get("_edited_at") is not None
                    if (prev_status != "Not Applied" or prev_notes != "") and not pending_human_edit:
                        existing_meta = ledger[key]
                        ledger[key] = {
                            **existing_meta,
                            "status": "Not Applied",
                            "notes": "",
                            "company": company_orig or existing_meta.get("company", ""),
                            "title": title_orig or existing_meta.get("title", ""),
                            "location": location_orig or existing_meta.get("location", ""),
                            "platform": platform_orig or existing_meta.get("platform", ""),
                            "url": url_target or existing_meta.get("url", ""),
                            "last_updated": datetime.now().strftime("%Y-%m-%d"),
                            "_edited_at": existing_meta.get("_edited_at"),
                        }
                        updates += 1
                continue

            clean_status = status_val if status_val and status_val != "None" else "Not Applied"
            existing_meta = ledger.get(key, {})
            ledger[key] = {
                **existing_meta,
                "status": clean_status,
                "notes": notes_val,
                "company": company_orig or existing_meta.get("company", ""),
                "title": title_orig or existing_meta.get("title", ""),
                "location": location_orig or existing_meta.get("location", ""),
                "platform": platform_orig or existing_meta.get("platform", ""),
                "url": url_target or existing_meta.get("url", ""),
                "last_updated": datetime.now().strftime("%Y-%m-%d"),
                "_edited_at": existing_meta.get("_edited_at"),
            }
            updates += 1

        return updates

    def _sync_and_load_applications(self) -> Dict[str, Dict[str, str]]:
        """
        Loads existing applications.json memory as baseline source of truth, then
        syncs newly recorded statuses/notes across historical archives (sorted by filename)
        followed by Tracker_Latest*.xlsx (which always has final precedence and revert rights).
        """
        ledger: Dict[str, Dict[str, str]] = {}
        if os.path.exists(self.applications_file):
            try:
                with open(self.applications_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if isinstance(data, dict):
                        ledger = data
            except Exception as e:
                print(f"[!] Warning: Could not read '{self.applications_file}': {e}")

        normalized = normalize_applications(ledger)
        migrated = normalized != ledger
        if migrated:
            backup_identity_migration(self.applications_file)
            ledger = normalized

        initial_ledger_keys = set(ledger.keys())
        candidate_files = self._get_ordered_sync_candidates()
        total_updates = 0

        for target_file, is_primary in candidate_files:
            wb = None
            try:
                wb = openpyxl.load_workbook(target_file, data_only=True)
                stamps = self._read_sync_stamps(wb)
                source_mtime = self._file_mtime(target_file)
                sheets_to_read = []
                if self.sheet_name in wb.sheetnames:
                    sheets_to_read.append(wb[self.sheet_name])
                else:
                    sheets_to_read.append(wb.active)

                for tab in (self.REVIEW_TAB_NAME, self.APPLIED_TAB_NAME):
                    if tab in wb.sheetnames and wb[tab] not in sheets_to_read:
                        sheets_to_read.append(wb[tab])

                baseline = {k: dict(v) for k, v in ledger.items()}

                for ws in sheets_to_read:
                    total_updates += self._sync_sheet_into_ledger(
                        ws,
                        ledger,
                        allow_revert=is_primary,
                        baseline=baseline,
                        initial_ledger_keys=initial_ledger_keys,
                        stamps=stamps,
                        source_mtime=source_mtime,
                        source_id=os.path.normcase(os.path.abspath(target_file)) + "::" + ws.title,
                        source_version=str(wb[SYNC_STAMP_SHEET].cell(1, 4).value or "") if stamps else ""
                    )

            except PermissionError:
                print(f"[!] Warning: Tracker file '{target_file}' is currently locked in Excel.")
                print(f"    Proceeding safely with existing '{self.applications_file}' memory.")
            except Exception as e:
                print(f"[!] Warning: Could not sync from '{target_file}': {e}")
            finally:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass

        if total_updates > 0 or migrated:
            self._atomic_save_applications(ledger)

        return ledger

    def generate(self, jobs_df: pd.DataFrame, output_path: str = None, run_stats: dict = None,
                 *, manual_review: pd.DataFrame | None = None) -> str:
        """
        Creates and styles the Excel spreadsheet from the enriched DataFrame.
        Produces:
          - Tab 1: Active Job Leads (today's scraped leads with status/notes carried over)
          - Manual Review for incomplete postings, when needed
          - Applied & In Progress (permanent tracker of all active applications in applications.json)
          - Run Summary (detailed funnel audit statistics)
          - Dual outputs: timestamped archive in leads/ and stable Tracker_Latest.xlsx in root.
        """
        save_stable = False
        stamp_rows = []
        if jobs_df is not None and "_source_engine" in jobs_df.columns:
            jobs_df = jobs_df.drop(columns=["_source_engine"])
        if output_path is not None:
            primary_target = output_path
        else:
            os.makedirs(self.leads_dir, exist_ok=True)
            now_str = datetime.now().strftime("%Y-%m-%d_%H%M%S")
            primary_target = os.path.join(self.leads_dir, f"Job_Leads_{now_str}.xlsx")
            save_stable = True

        wb = openpyxl.Workbook()
        try:
            wb.active.title = self.sheet_name
            review_count = 0 if manual_review is None else len(manual_review)

            headers = [
                "Sl. No",
                "Lead Status",
                "Date Posted",
                "Company Name",
                "Job Title / Role",
                "Main Skills Required",
                "Experience Level",
                "Location / Mode",
                "Platform",
                "Apply Action",
                "Application Status",
                "Referral / Notes"
            ]

            # Pre-allocated Theme Colors, Fonts & Alignments
            header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
            header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")

            row_alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
            row_white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

            apply_btn_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
            apply_btn_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF", underline="single")

            skill_font = Font(name="Segoe UI Semibold", size=10, color="047857")
            standard_font = Font(name="Segoe UI", size=10, color="1E293B")
            company_font = Font(name="Segoe UI", size=10, bold=True, color="0F172A")
            applied_font = Font(name="Segoe UI Semibold", size=10, color="2563EB")
            new_lead_font = Font(name="Segoe UI", size=10, bold=True, color="047857")
            seen_lead_font = Font(name="Segoe UI", size=10, color="64748B")
            summary_val_font = Font(name="Segoe UI Semibold", size=10, color="0F172A")
            ignored_font = Font(name="Segoe UI Semibold", size=10, color="94A3B8")
            closed_font = Font(name="Segoe UI Semibold", size=10, color="DC2626")

            align_center = Alignment(horizontal="center", vertical="center")
            align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)
            align_left = Alignment(vertical="center")
            wrap_left = Alignment(vertical="center", wrap_text=True)
            wrap_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
            align_indent = Alignment(vertical="center", indent=1)

            thin_border = Border(
                left=Side(style='thin', color='E2E8F0'),
                right=Side(style='thin', color='E2E8F0'),
                top=Side(style='thin', color='E2E8F0'),
                bottom=Side(style='thin', color='E2E8F0')
            )

            ledger_metadata_updated = False
            status_list_str = f'"{",".join(self.status_options)}"'

            def write_leads(ws, frame, *, review=False):
                nonlocal ledger_metadata_updated
                sheet_headers = headers + ["AI fit / 10", "Review reason" if review else "AI explanation"]
                ws.append(sheet_headers)
                ws.views.sheetView[0].showGridLines = True
                # The two lead sheets share the exact same editable status/notes layout.
                ws.row_dimensions[1].height = 28
                for col_idx in range(1, len(sheet_headers) + 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = align_header
                    cell.border = thin_border

                if frame is None or frame.empty:
                    ws.append([
                        1, "N/A", "N/A", "No Jobs Found",
                        f"See Manual Review ({review_count})" if review_count else "Try adjusting search query or location",
                        "-", "-", "-", "-", "No Link", "Not Applied", ""
                    ])
                else:
                    for row_num, (_, row) in enumerate(frame.iterrows(), 1):
                        row_idx = ws.max_row + 1
                        ws.row_dimensions[row_idx].height = 24

                        is_even = (row_idx % 2 == 0)
                        current_fill = row_alt_fill if is_even else row_white_fill

                        lead_status = str(row.get("lead_status", "🟢 NEW"))
                        date_posted = str(row.get("formatted_date", "Recent"))
                        company_raw = str(row.get("company", "Hiring Company"))
                        title_raw = str(row.get("title", "Job Role"))
                        skills_raw = str(row.get("extracted_skills", "General Technical Skills"))
                        exp_raw = str(row.get("extracted_experience", "Not Specified"))
                        work_mode_raw = str(row.get("work_mode", row.get("location", "Hyderabad, India")))
                        platform_raw = str(row.get("site", "Web")).capitalize()
                        apply_url = str(row.get("final_apply_url", "")).strip()

                        # Memory lookup: check canonical URL or company::title in applications_ledger
                        norm_url = canonicalize_job_url(apply_url) if apply_url else ""
                        fallback_key = f"{company_raw.strip().lower()}::{title_raw.strip().lower()}"
                        matched_key = (
                            norm_url if (norm_url and norm_url in self.applications_ledger)
                            else (fallback_key if fallback_key in self.applications_ledger else None)
                        )
                        saved_entry = self.applications_ledger.get(matched_key) if matched_key else None

                        if saved_entry:
                            status_val = saved_entry.get("status", "Not Applied")
                            notes_val = saved_entry.get("notes", "")
                            # Backfill metadata in ledger if missing
                            if not saved_entry.get("company") or not saved_entry.get("url"):
                                saved_entry["company"] = company_raw
                                saved_entry["title"] = title_raw
                                saved_entry["location"] = work_mode_raw
                                saved_entry["platform"] = platform_raw
                                saved_entry["url"] = apply_url
                                ledger_metadata_updated = True
                        else:
                            status_val = "Not Applied"
                            notes_val = ""

                        stamp_rows.append([
                            self._stamp_key(apply_url, company_raw, title_raw),
                            status_val, notes_val
                        ])

                        c1 = ws.cell(row=row_idx, column=1, value=row_num)
                        c2 = ws.cell(row=row_idx, column=2, value=self._sanitize_cell_value(lead_status))
                        c3 = ws.cell(row=row_idx, column=3, value=self._sanitize_cell_value(date_posted))
                        c4 = ws.cell(row=row_idx, column=4, value=self._sanitize_cell_value(company_raw))
                        c5 = ws.cell(row=row_idx, column=5, value=self._sanitize_cell_value(title_raw))
                        c6 = ws.cell(row=row_idx, column=6, value=self._sanitize_cell_value(skills_raw))
                        c7 = ws.cell(row=row_idx, column=7, value=self._sanitize_cell_value(exp_raw))
                        c8 = ws.cell(row=row_idx, column=8, value=self._sanitize_cell_value(work_mode_raw))
                        c9 = ws.cell(row=row_idx, column=9, value=self._sanitize_cell_value(platform_raw))
                        c10 = ws.cell(row=row_idx, column=10)
                        c11 = ws.cell(row=row_idx, column=11, value=self._sanitize_cell_value(status_val))
                        c12 = ws.cell(row=row_idx, column=12, value=self._sanitize_cell_value(notes_val))
                        score = row.get("ai_fit_score", "")
                        c13 = ws.cell(row_idx, 13, value=float(score) if not review and pd.notna(score)
                                      and isinstance(score, (int, float)) else "")
                        explanation = row.get("review_reason" if review else "ai_explanation", "")
                        c14 = ws.cell(row_idx, 14, value=self._sanitize_cell_value(explanation))

                        for c in [c1, c2, c3, c4, c5, c6, c7, c8, c9, c11, c12, c13, c14]:
                            c.fill = current_fill
                            c.border = thin_border
                            c.alignment = align_left

                        c1.alignment = align_center
                        if review:
                            c2.value = "Check details"
                            c2.font = Font(name="Segoe UI", size=10, color="92400E", bold=True)
                        else:
                            c2.font = new_lead_font if "NEW" in lead_status else seen_lead_font
                        c2.alignment = align_center
                        c3.alignment = align_center
                        c4.font = company_font
                        c5.font = standard_font
                        c6.font = skill_font
                        c7.alignment = c13.alignment = align_center
                        c14.alignment = wrap_left
                        if explanation:
                            ws.row_dimensions[row_idx].height = max(48, 16 * (1 + len(str(explanation)) // 45))
                            c4.alignment = c5.alignment = c6.alignment = c8.alignment = wrap_left
                        # Keep the verified experience range and hiring office visible.
                        if len(exp_raw) > 22 or len(work_mode_raw) > 22:
                            ws.row_dimensions[row_idx].height = max(48, ws.row_dimensions[row_idx].height)
                            c3.alignment = c7.alignment = wrap_center
                            c4.alignment = c5.alignment = c6.alignment = c8.alignment = wrap_left
                        c9.alignment = align_center
                        c11.alignment = align_center
                        c11.font = (
                            ignored_font if status_val == "Ignored"
                            else closed_font if status_val == "Not Accepting Applications"
                            else applied_font if (status_val and status_val != "Not Applied")
                            else standard_font
                        )
                        c12.font = standard_font

                        # Native openpyxl Hyperlink
                        c10.border = thin_border
                        if apply_url and apply_url.lower().startswith(("http://", "https://")):
                            c10.value = "Check listing" if review else "Apply Now"
                            c10.hyperlink = apply_url
                            c10.font = apply_btn_font
                            c10.fill = apply_btn_fill
                            c10.alignment = align_center
                        else:
                            c10.value = "Link Unavailable"
                            c10.font = standard_font
                            c10.fill = current_fill
                            c10.alignment = align_center

                # Add status validation to column K on both lead sheets.
                if ws.max_row >= 2:
                    status_dv = DataValidation(
                        type="list",
                        formula1=status_list_str,
                        allow_blank=True,
                        showErrorMessage=True
                    )
                    status_dv.error = "Please select a valid application status"
                    status_dv.errorTitle = "Invalid Status"
                    ws.add_data_validation(status_dv)
                    status_dv.add(f"K2:K{ws.max_row}")

                last_col_letter = get_column_letter(len(sheet_headers))
                ws.auto_filter.ref = f"A1:{last_col_letter}{ws.max_row}"
                ws.freeze_panes = "A2"

                col_widths = {
                    1: 8, 2: 15, 3: 14, 4: 26, 5: 34, 6: 35,
                    7: 22, 8: 22, 9: 15, 10: 18, 11: 20, 12: 28, 13: 13, 14: 56
                }
                for col_idx, width in col_widths.items():
                    ws.column_dimensions[get_column_letter(col_idx)].width = width

            write_leads(wb.active, jobs_df)
            if review_count:
                write_leads(wb.create_sheet(self.REVIEW_TAB_NAME), manual_review, review=True)
            if ledger_metadata_updated:
                self._atomic_save_applications(self.applications_ledger)

            # -----------------------------------------------------------------
            # Build Tab 2: Applied & In Progress (Permanent Kanban View)
            # -----------------------------------------------------------------
            ws_applied = wb.create_sheet(title=self.APPLIED_TAB_NAME)
            ws_applied.views.sheetView[0].showGridLines = True
            applied_headers = [
                "Sl. No",
                "Company Name",
                "Job Title / Role",
                "Location / Mode",
                "Platform",
                "Apply Action",
                "Application Status",
                "Referral / Notes",
                "Last Updated"
            ]
            ws_applied.append(applied_headers)
            ws_applied.row_dimensions[1].height = 28

            for col_idx in range(1, len(applied_headers) + 1):
                cell = ws_applied.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = align_header
                cell.border = thin_border

            active_apps = [
                (k, v) for k, v in self.applications_ledger.items()
                if isinstance(v, dict) and (
                    v.get("status", "Not Applied") not in ("", "Not Applied", "None", "Ignored", "Not Accepting Applications")
                    or (bool(str(v.get("notes", "")).strip()) and v.get("status") not in ("Ignored", "Not Accepting Applications"))
                )
            ]

            if not active_apps:
                ws_applied.append([
                    1, "No Active Applications Yet",
                    "Mark jobs as 'Applied' in Tab 1 to track them permanently here",
                    "-", "-", "No Link", "Not Applied", "", "-"
                ])
            else:
                for app_idx, (key, entry) in enumerate(active_apps, 1):
                    r_idx = ws_applied.max_row + 1
                    ws_applied.row_dimensions[r_idx].height = 24
                    c_fill = row_alt_fill if (r_idx % 2 == 0) else row_white_fill

                    co_str = entry.get("company") or (key.split("::")[0].title() if "::" in key else "Tracked Company")
                    ti_str = entry.get("title") or (key.split("::")[1].title() if "::" in key else "Tracked Role")
                    loc_str = entry.get("location") or "-"
                    plat_str = entry.get("platform") or "-"
                    url_str = entry.get("url") or (key if key.startswith("http") else "")
                    st_str = entry.get("status", "Applied")
                    nt_str = entry.get("notes", "")
                    upd_str = entry.get("last_updated", "-")

                    stamp_rows.append([
                        self._stamp_key(url_str, co_str, ti_str),
                        st_str, nt_str
                    ])

                    ca1 = ws_applied.cell(row=r_idx, column=1, value=app_idx)
                    ca2 = ws_applied.cell(row=r_idx, column=2, value=self._sanitize_cell_value(co_str))
                    ca3 = ws_applied.cell(row=r_idx, column=3, value=self._sanitize_cell_value(ti_str))
                    ca4 = ws_applied.cell(row=r_idx, column=4, value=self._sanitize_cell_value(loc_str))
                    ca5 = ws_applied.cell(row=r_idx, column=5, value=self._sanitize_cell_value(plat_str))
                    ca6 = ws_applied.cell(row=r_idx, column=6)
                    ca7 = ws_applied.cell(row=r_idx, column=7, value=self._sanitize_cell_value(st_str))
                    ca8 = ws_applied.cell(row=r_idx, column=8, value=self._sanitize_cell_value(nt_str))
                    ca9 = ws_applied.cell(row=r_idx, column=9, value=self._sanitize_cell_value(upd_str))

                    for c in [ca1, ca2, ca3, ca4, ca5, ca7, ca8, ca9]:
                        c.fill = c_fill
                        c.border = thin_border
                        c.alignment = align_left

                    ca1.alignment = align_center
                    ca2.font = company_font
                    ca3.font = standard_font
                    ca5.alignment = align_center
                    ca7.alignment = align_center
                    ca7.font = ignored_font if st_str == "Ignored" else (closed_font if st_str == "Not Accepting Applications" else (applied_font if st_str != "Not Applied" else standard_font))
                    ca8.font = standard_font
                    ca9.alignment = align_center
                    ca9.font = standard_font

                    ca6.border = thin_border
                    if url_str and url_str.lower().startswith(("http://", "https://")):
                        ca6.value = "View Job"
                        ca6.hyperlink = url_str
                        ca6.font = apply_btn_font
                        ca6.fill = apply_btn_fill
                        ca6.alignment = align_center
                    else:
                        ca6.value = "Link Unavailable"
                        ca6.font = standard_font
                        ca6.fill = c_fill
                        ca6.alignment = align_center

            if ws_applied.max_row >= 2:
                applied_dv = DataValidation(
                    type="list",
                    formula1=status_list_str,
                    allow_blank=True,
                    showErrorMessage=True
                )
                ws_applied.add_data_validation(applied_dv)
                applied_dv.add(f"G2:G{ws_applied.max_row}")

            ws_applied.auto_filter.ref = f"A1:{get_column_letter(len(applied_headers))}{ws_applied.max_row}"
            ws_applied.freeze_panes = "A2"
            applied_widths = {1: 8, 2: 26, 3: 34, 4: 22, 5: 15, 6: 18, 7: 20, 8: 30, 9: 16}
            for col_idx, width in applied_widths.items():
                ws_applied.column_dimensions[get_column_letter(col_idx)].width = width

            # -----------------------------------------------------------------
            # Build Tab 3: Run Summary
            # -----------------------------------------------------------------
            ws_summary = wb.create_sheet(title="Run Summary")
            ws_summary.views.sheetView[0].showGridLines = True
            ws_summary.append(["Audit Metric", "Value"])
            ws_summary.row_dimensions[1].height = 26

            for col_idx in [1, 2]:
                cell = ws_summary.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = align_center
                cell.border = thin_border

            stats = run_stats or {}
            mode_val = str(stats.get("mode", "frugal")).upper()
            total_leads_val = len(jobs_df) if jobs_df is not None else 0
            fc_cands = int(stats.get("fc_candidates", 0) or 0)
            if "jobspy_candidates" in stats:
                jobspy_cands = int(stats.get("jobspy_candidates", 0) or 0)
            else:
                jobspy_cands = int(stats.get("jobspy_retained", total_leads_val) or 0)
            total_raw_candidates = fc_cands + jobspy_cands + stats.get("portal_candidates", 0)

            credits_val = stats.get("credits_used", 0)
            sr_dropped = stats.get("dropped_senior_title", 0)
            ceil_dropped = stats.get("dropped_experience_ceiling", 0)
            ts_val = stats.get("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M"))

            summary_rows = [
                ("Run Timestamp", ts_val),
                ("Scraping Mode", mode_val),
                ("Total Raw Candidates Gathered", total_raw_candidates),
                ("Senior Roles Filtered", sr_dropped),
                (f"Experience Ceiling Filtered (> {self.experience_ceiling} YOE)", ceil_dropped),
                ("Closed / Expired Postings Filtered", stats.get("dropped_closed_job", 0)),
                ("Manual Review (excluded from active)", review_count),
                ("AI Gatekeeper Rejected (Tier-2)", stats.get("dropped_ai_gatekeeper", 0)),
                ("Employer Listings Scanned", stats.get("portal_candidates", 0)),
                ("Employer Leads Retained", stats.get("portal_retained", 0)),
                ("Employer Feeds Complete", stats.get("portal_queries_successful", 0)),
                ("Employer Feeds Incomplete / Failed", stats.get("portal_errors", 0)),
                ("JobSpy / Employer Window (hours)", stats.get("search_hours", "N/A")),
                ("Naukri Window (hours)", stats.get("naukri_hours", "N/A")),
                ("Naukri Search Strategy", stats.get("naukri_query_strategy", "N/A")),
                ("Distinct Naukri Postings", stats.get("fc_unique_ids", 0)),
                ("AI Status", stats.get("ai_status", "N/A")),
                ("AI Route", stats.get("ai_route") or "N/A"),
                ("AI Response Model", stats.get("ai_model") or "N/A"),
                ("LinkedIn Rate Limits", stats.get("linkedin_rate_limits", 0)),
                ("Naukri Invalid Pages", stats.get("fc_identity_mismatches", 0)),
                ("Naukri Pages Read", stats.get("fc_markdown_hits", 0)),
                ("Naukri Verification Attempts", stats.get("fc_verification_attempts", 0)),
                ("Naukri City Mismatches", stats.get("dropped_location_naukri", 0)),
                ("Naukri Invalid Companies", stats.get("dropped_invalid_company", 0)),
                ("Naukri Stale Postings", stats.get("dropped_stale_naukri", 0)),
                ("Naukri Future Dates", stats.get("dropped_future_naukri", 0)),
                ("Naukri Leads Retained", stats.get("fc_retained", 0)),
                ("JobSpy Leads Retained", stats.get("jobspy_retained", 0)),
                ("Final Verified Leads Retained", total_leads_val),
                ("Firecrawl Credits Consumed", credits_val)
            ]

            for r_idx, (metric, val) in enumerate(summary_rows, 2):
                ws_summary.row_dimensions[r_idx].height = 22
                c_m = ws_summary.cell(row=r_idx, column=1, value=metric)
                c_v = ws_summary.cell(row=r_idx, column=2, value=val)

                c_fill = row_alt_fill if (r_idx % 2 == 0) else row_white_fill
                c_m.fill = c_fill
                c_m.font = standard_font
                c_m.border = thin_border
                c_m.alignment = align_indent

                c_v.fill = c_fill
                c_v.font = summary_val_font
                c_v.border = thin_border
                c_v.alignment = align_center

            ws_summary.column_dimensions["A"].width = 40
            ws_summary.column_dimensions["B"].width = min(76, max(24, len(stats.get("ai_model") or "") + 5))

            # --- Hidden provenance stamp sheet -------------------------------
            # Records what generate() wrote into each row so the next run can
            # tell a human edit apart from a stale echo.
            ws_stamp = wb.create_sheet(title=SYNC_STAMP_SHEET)
            ws_stamp.sheet_state = "hidden"
            ws_stamp.append(["key", "status", "notes"])
            ws_stamp.cell(1, 4, uuid.uuid4().hex)
            for _row_vals in stamp_rows:
                ws_stamp.append(_row_vals)

            saved_file = self._safe_save(wb, primary_target)
            if save_stable:
                saved_stable = self._safe_save(wb, self.stable_filename)
                try:
                    st = os.stat(saved_file)
                    os.utime(saved_stable, (st.st_atime, st.st_mtime))
                except OSError:
                    pass

            print(f"\n[+] Excel Workbook successfully created: {os.path.abspath(saved_file)}")
            return saved_file
        finally:
            try:
                wb.close()
            except Exception:
                pass

    def _safe_save(self, wb, output_path: str) -> str:
        """Saves workbook safely, falling back if the target or fallback file is locked by Excel."""
        parent = os.path.dirname(os.path.abspath(output_path))
        if parent:
            os.makedirs(parent, exist_ok=True)
        def _atomic_write(dest_path: str) -> None:
            dest_dir = os.path.dirname(os.path.abspath(dest_path)) or "."
            tmp_fd, tmp_path = tempfile.mkstemp(dir=dest_dir, prefix="wb_tmp_", suffix=".xlsx")
            os.close(tmp_fd)
            try:
                wb.save(tmp_path)
                os.replace(tmp_path, dest_path)
            finally:
                if os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass

        try:
            _atomic_write(output_path)
            return output_path
        except PermissionError:
            base, ext = os.path.splitext(output_path)
            fallback_path = f"{base}_Latest{ext}"
            print(f"\n[!] Warning: '{output_path}' is currently open in Excel.")
            print(f"    Saving clean copy to: '{fallback_path}' instead.")
            try:
                _atomic_write(fallback_path)
                return fallback_path
            except PermissionError:
                ts_fallback = f"{base}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"
                _atomic_write(ts_fallback)
                return ts_fallback

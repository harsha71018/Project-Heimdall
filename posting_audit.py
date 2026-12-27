"""Private, per-run posting decisions. Never persist full descriptions or prompts."""

import csv
import os
import tempfile
from datetime import datetime
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit
from uuid import uuid4

from url_utils import IDENTITY_QUERY_PARAMS


def _link(value):
    """Keep original job slugs, discarding tracking params, credentials and fragments."""
    if not isinstance(value, str):
        return ""
    try:
        parts = urlsplit(value)
        if parts.scheme not in ("http", "https") or not parts.hostname:
            return ""
        # Ledger keys are case-insensitive. Working links can be case-sensitive.
        query = urlencode([(k, v) for k, v in parse_qsl(parts.query) if k.lower() in IDENTITY_QUERY_PARAMS])
        return urlunsplit((parts.scheme, parts.hostname, parts.path, query, ""))
    except ValueError:
        return ""


def _cell(value):
    text = str(value).strip()
    return "'" + text if text.startswith(("=", "+", "-", "@")) else text


class PostingAudit:
    fields = ("source", "posting_id", "title", "company", "url", "location", "range",
              "searches", "hits", "initial_checks", "page_check", "evidence",
              "outcome", "reasons")

    def __init__(self):
        self.records = {}

    def add(self, source, *, url="", **values):
        index = len(self.records)
        self.records[index] = dict(source=source, url=_link(url), hits=1, outcome="pending",
                                   reasons="")
        self.records[index].update(values)
        return index

    def update(self, index, **values):
        if "url" in values:
            values["url"] = _link(values["url"])
        if index in self.records:
            self.records[index].update(values)

    def reject(self, index, reason):
        record = self.records.get(index)
        if record is None:
            return
        record["outcome"] = "rejected"
        reasons = record["reasons"].split(" | ") if record["reasons"] else []
        if reason not in reasons:
            record["reasons"] = " | ".join([*reasons, reason])

    def kept(self, frame):
        # Any surviving variant wins over rejected copies of the same Naukri ID.
        for index in frame.get("_audit_id", []):
            self.update(index, outcome="retained", reasons="")

    def after_ai(self, before, after, rejections):
        if "_audit_id" not in before:
            return
        if not isinstance(rejections, dict):
            rejections = {}
        kept = set(after.get("_audit_id", []))
        for row_index, index in before["_audit_id"].items():
            if index not in kept:
                self.reject(index, rejections.get(row_index, "AI gate rejected"))
        self.kept(after)

    def save(self, folder):
        """Write all outcomes, including clean zero-match runs, without blocking export."""
        if not self.records:
            return None
        temp = None
        try:
            folder = Path(folder)
            folder.mkdir(parents=True, exist_ok=True)
            target = folder / f"posting_audit_{datetime.now():%Y-%m-%d_%H%M%S}_{uuid4().hex[:8]}.csv"
            with tempfile.NamedTemporaryFile(dir=folder, mode="w", newline="", encoding="utf-8-sig",
                                             suffix=".tmp", delete=False) as stream:
                temp = Path(stream.name)
                writer = csv.writer(stream)
                writer.writerow(self.fields)
                for record in self.records.values():
                    writer.writerow([_cell(record.get(field, "")) for field in self.fields])
            os.replace(temp, target)
            return target
        except OSError as error:
            print(f"[!] Could not save posting audit: {error}")
            return None
        finally:
            if temp and temp.exists():
                try:
                    temp.unlink()
                except OSError:
                    pass

"""Use the profile's dated audit files for short-lived, posting-specific evidence."""

import csv
from datetime import datetime, timedelta
from pathlib import Path
import re

from url_utils import canonicalize_job_url


def posting_key(site, posting_id, url):
    """A LinkedIn card can have a separate employer apply URL."""
    if str(site).lower() == "linkedin" and re.fullmatch(r"(?:li-)?\d+", str(posting_id)):
        number = str(posting_id).removeprefix("li-")
        return f"https://www.linkedin.com/jobs/view/{number}"
    return canonicalize_job_url(url)


def recent_requirements(folder, now, days=45):
    """Read only direct observations. Never extend the lifetime of inherited evidence."""
    history = {}
    for path in sorted(Path(folder).glob("posting_audit_*.csv")):
        match = re.fullmatch(r"posting_audit_(\d{4}-\d{2}-\d{2}_\d{6})_[a-f0-9]+\.csv", path.name)
        if not match:
            continue
        try:
            timestamp = datetime.strptime(match[1], "%Y-%m-%d_%H%M%S")
            if not now - timedelta(days=days) <= timestamp <= now:
                continue
            with path.open(encoding="utf-8-sig", newline="") as stream:
                for row in csv.DictReader(stream, strict=True):
                    value = row.get("experience_observed") or ""
                    if "experience_observed" not in row and (row.get("source") or "").lower() == "linkedin":
                        # Legacy Naukri results could refer to unrelated jobs after redirects.
                        reason = row.get("reasons") or ""
                        if reason.startswith("Experience outside limits ("):
                            value = reason.partition("): ")[2].split(" | ")[0]
                    # An unconfirmed contradiction should not erase the earlier requirement.
                    if (row.get("reasons") or "").startswith("Conflicting experience."):
                        continue
                    if not value or len(value) > 1024 or not re.search(r"\d", value):
                        continue
                    key = posting_key(row.get("source"), row.get("posting_id"), row.get("url"))
                    if not key:
                        continue
                    if key not in history or history[key][0] < timestamp:
                        history[key] = (timestamp, value)
                    elif history[key][0] == timestamp:
                        history[key] = (timestamp, combine([history[key][1], value]))
        except (OSError, ValueError, csv.Error) as exc:
            print(f"[!] Cannot read experience history from {path.name}: {exc}")
    return history


def combine(observations):
    return "; ".join(dict.fromkeys(
        part.strip() for observation in observations for part in observation.split(";")
        if part.strip() and part.strip() != "Not Specified"
    ))


def review_reason(description, title, current):
    """Missing requirements differ from a substantive JD with no years specified."""
    text = " ".join(description.split()).strip()
    if (text.casefold() in {"", "-", "<na>", "nan", "none", "null", "n/a", "na", "not specified",
                           "not available", "no description", "no description available",
                           "description unavailable", "not provided", "see job description",
                           title.strip().casefold()}
            or re.match(r"^(?:sign in to|join to view|access denied|verify you are human)", text, re.I)):
        return "Description unavailable. Confirm duties and minimum experience."
    if (not current and len(text.split()) < 8) or (len(text) < 250 and text.endswith(("...", "…"))):
        return "Short or truncated description. Confirm duties and minimum experience."
    return ""

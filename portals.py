"""Read-only public job boards. Fetch a catalogue once, then match titles locally."""

from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from html import unescape
import re
from urllib.parse import urlsplit

import requests

from posting_audit import PostingAudit


@dataclass(frozen=True)
class Board:
    company: str
    provider: str
    tenant: str


BOARDS = {
    "mongodb": Board("MongoDB", "greenhouse", "mongodb"),
    "okta": Board("Okta", "greenhouse", "okta"),
    "zscaler": Board("Zscaler", "greenhouse", "zscaler"),
    "databricks": Board("Databricks", "greenhouse", "databricks"),
    "gitlab": Board("GitLab", "greenhouse", "gitlab"),
    "ahead": Board("AHEAD", "lever", "thinkahead"),
    "snowflake": Board("Snowflake", "ashby", "snowflake"),
    "bosch": Board("Bosch", "smartrecruiters", "BoschGroup"),
    "nagarro": Board("Nagarro", "smartrecruiters", "Nagarro1"),
    "sopra-steria": Board("Sopra Steria", "smartrecruiters", "SopraSteria1"),
    "sutherland": Board("Sutherland", "smartrecruiters", "Sutherland"),
    "wns": Board("WNS", "smartrecruiters", "WNSGlobalServices144"),
    "freshworks": Board("Freshworks", "smartrecruiters", "Freshworks"),
    "allegis": Board("Allegis Global Solutions", "smartrecruiters", "AllegisGlobalSolutions"),
}

# Custom Greenhouse pages must have the registered host, path and numeric posting ID.
GREENHOUSE_PAGES = {
    "www.mongodb.com": "/careers/job",
    "www.okta.com": "/company/careers/job-listing",
    "databricks.com": "/company/careers/open-positions/job",
}


def selected_boards(search):
    enabled = search.get("direct_portals", False)
    if not isinstance(enabled, bool):
        raise ValueError("search.direct_portals must be true or false")
    if not enabled:
        return []
    ids = search.get("portal_ids", [])
    if not isinstance(ids, list) or any(not isinstance(key, str) or key not in BOARDS for key in ids):
        raise ValueError("search.portal_ids must be a list chosen from " + ", ".join(BOARDS))
    country = search.get("portal_country", "in")
    if not isinstance(country, str) or not re.fullmatch("[a-zA-Z]{2}", country):
        raise ValueError("search.portal_country must be a two-letter country code")
    for key, default in (("portal_max_pages", 10), ("portal_max_details", 12)):
        value = search.get(key, default)
        if type(value) is not int or value < 1:
            raise ValueError(f"search.{key} must be a positive integer")
    return list(dict.fromkeys(ids or BOARDS))


def _get(url, **params):
    response = requests.get(url, params=params, timeout=(5, 20))
    response.raise_for_status()
    return response.json()


def _items(data):
    if not isinstance(data, list):
        raise ValueError("missing or malformed postings list")
    return data


def _catalogue(board, search):
    tenant = board.tenant
    if board.provider == "smartrecruiters":
        url = f"https://api.smartrecruiters.com/v1/companies/{tenant}/postings"
        offset = 0
        country = search.get("portal_country", "in").lower()
        for _ in range(search.get("portal_max_pages", 10)):
            page = _get(url, country=country, limit=100, offset=offset)
            jobs = _items(page["content"])
            total = page["totalFound"]
            if type(total) is not int or total < 0 or (total > offset and not jobs):
                raise ValueError("incomplete postings page")
            yield from jobs
            offset += len(jobs)
            if offset >= total:
                return
        raise ValueError("portal_max_pages reached before the final page")
    if board.provider == "greenhouse":
        data = _get(f"https://boards-api.greenhouse.io/v1/boards/{tenant}/jobs")
        jobs = _items(data["jobs"])
        yield from jobs
        if data.get("meta", {}).get("total", len(jobs)) > len(jobs):
            raise ValueError("incomplete Greenhouse catalogue")
    elif board.provider == "lever":
        yield from _items(_get(f"https://api.lever.co/v0/postings/{tenant}", mode="json"))
    else:
        data = _get(f"https://api.ashbyhq.com/posting-api/job-board/{tenant}")
        yield from _items(data["jobs"])


def _published(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return datetime.fromtimestamp(value / 1000, timezone.utc)
    if not isinstance(value, str):
        raise ValueError("missing publication date")
    stamp = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if stamp.tzinfo is None:
        raise ValueError("ambiguous publication date")
    return stamp


def _metadata(provider, job):
    if provider == "greenhouse":
        return job["title"], job["location"]["name"], job.get("first_published")
    if provider == "smartrecruiters":
        loc = job["location"]
        place = loc.get("fullLocation") or ", ".join(filter(None, (loc.get("city"), loc.get("region"), loc.get("country"))))
        if loc.get("remote") is True and "remote" not in place.lower():
            place = f"Remote | {place}"
        return job["name"], place, job.get("releasedDate")
    if provider == "lever":
        info = job["categories"]
        places = info.get("allLocations") or [info["location"]]
        if job.get("workplaceType") == "remote":
            places = ["Remote", *places]
        return job["text"], " | ".join(places), job.get("createdAt")
    places = [job["location"]] + [p["location"] for p in job.get("secondaryLocations", [])]
    if job.get("isRemote") is True:
        places.insert(0, "Remote")
    return job["title"], " | ".join(places), job.get("publishedAt")


def _plain(html):
    return " ".join(unescape(re.sub(r"<[^>]*>", " ", unescape(html))).split())


def _details(board, job):
    tenant = board.tenant
    key = str(job["id"])
    if board.provider in ("greenhouse", "smartrecruiters") and not key.isdigit():
        raise ValueError("missing numeric posting ID")
    if board.provider == "greenhouse":
        data = _get(f"https://boards-api.greenhouse.io/v1/boards/{tenant}/jobs/{key}")
        if str(data.get("id", key)) != key:
            raise ValueError("Greenhouse detail does not match requested posting")
        return job["absolute_url"], _plain(data["content"])
    if board.provider == "smartrecruiters":
        data = _get(f"https://api.smartrecruiters.com/v1/companies/{tenant}/postings/{key}")
        if str(data.get("id", key)) != key:
            raise ValueError("SmartRecruiters detail does not match requested posting")
        if data.get("active") is False:
            return None, None
        sections = data["jobAd"]["sections"]
        body = " ".join(_plain(sections.get(name, {}).get("text", ""))
                        for name in ("jobDescription", "qualifications", "additionalInformation"))
        return data["postingUrl"], body
    if board.provider == "lever":
        sections = [_plain(item["content"]) for item in job.get("lists", [])]
        return job["hostedUrl"], "\n".join([job["descriptionPlain"], *sections, job.get("additionalPlain") or ""])
    return job["jobUrl"], job["descriptionPlain"]


def _phrase(value):
    # Match whole words and allow punctuation or whitespace between words.
    return re.compile(r"(?<!\w)" + r"[\W_]+".join(map(re.escape, value.strip().split())) + r"(?!\w)", re.I)


def collect_portals(search, stats, valid_url, audit=None):
    """Retain valid rows on partial failures. Only complete feeds count as successful."""
    if audit is None:
        audit = PostingAudit()
    now = datetime.now(timezone.utc)
    cutoff = now - timedelta(hours=search.get("hours_old", 24))
    roles = [(role, _phrase(role)) for role in search["job_titles"]]
    city = _phrase(search.get("location", "Hyderabad"))
    rows = []
    for key in selected_boards(search):
        board = BOARDS[key]
        stats["portal_queries_attempted"] += 1
        stats["queries_attempted"] += 1
        details = 0
        ids = set()
        problem = None
        before = len(rows)
        try:
            for job in _catalogue(board, search):
                index = None
                try:
                    if not isinstance(job, dict) or not job.get("id"):
                        raise ValueError("malformed posting")
                    url = (job.get("absolute_url") or job.get("postingUrl") or job.get("hostedUrl")
                           or job.get("jobUrl") or job.get("ref"))
                    index = audit.add(board.company, posting_id=job["id"], company=board.company,
                                      title=job.get("title") or job.get("name") or job.get("text", ""), url=url)
                    if job.get("isListed") is False or job.get("active") is False:
                        audit.reject(index, "Inactive or unlisted")
                        continue
                    if job["id"] in ids:
                        audit.reject(index, "Duplicate employer posting ID")
                        continue
                    ids.add(job["id"])
                    stats["portal_candidates"] += 1
                    title, place, date = _metadata(board.provider, job)
                    audit.update(index, location=place, title=title)
                    if not isinstance(title, str) or not title.strip() or not isinstance(place, str):
                        raise ValueError("malformed title or location")
                    if not city.search(place):
                        audit.reject(index, "Outside target location")
                        continue
                    role = next((name for name, pattern in roles if pattern.search(title)), None)
                    if not role:
                        audit.reject(index, "No configured title matched")
                        continue
                    published = _published(date)
                    deadline = job.get("application_deadline")
                    if deadline and _published(deadline) <= now:
                        audit.reject(index, "Application deadline passed")
                        continue
                    if not cutoff <= published <= now:
                        audit.reject(index, f"Published outside search window: {published.date()}")
                        continue
                    if board.provider in ("smartrecruiters", "greenhouse"):
                        if details >= search.get("portal_max_details", 12):
                            problem = "portal_max_details reached"
                            audit.reject(index, problem)
                            continue
                        details += 1
                    url, description = _details(board, job)
                    if url is None and description is None:
                        audit.reject(index, "Inactive posting")
                        continue
                    if not isinstance(url, str) or urlsplit(url).scheme != "https" or not valid_url(url):
                        raise ValueError("unsupported posting URL")
                    if not isinstance(description, str) or not description.strip():
                        raise ValueError("empty posting description")
                    audit.update(index, searches=role, url=url)
                    rows.append({
                        "company": board.company, "site": "Employer", "title": title,
                        "location": place, "description": description, "job_url": url,
                        "date_posted": published.date().isoformat(), "search_query": role,
                        "_source_engine": "portal",
                        "_audit_id": index,
                    })
                except (KeyError, TypeError, ValueError, AttributeError, OverflowError, OSError) as exc:
                    problem = str(exc) or "invalid posting"
                    if index is None:
                        index = audit.add(board.company)
                    audit.reject(index, problem if isinstance(exc, ValueError) else f"Posting error: {type(exc).__name__}")
        except (KeyError, TypeError, ValueError, AttributeError, OSError) as exc:
            problem = str(exc) or "unavailable catalogue"
        if problem:
            stats["portal_errors"] += 1
            print(f"[!] {board.company}: incomplete feed ({problem})")
        else:
            stats["portal_queries_successful"] += 1
        print(f"    {board.company}: {len(ids)} listings, {len(rows) - before} matched before eligibility filters")
    return rows

"""Read a Naukri listing without treating related job cards as requirements."""

import re
from datetime import timedelta
from urllib.parse import urlsplit


# Both full pages and search excerpts can contain entire recommendation panels.
_FOOTER = re.compile(
    r"^(?:share this job\b|(?:similar|related|recommended|other) jobs\b|"
    r"(?:.{0,140}\s+)?(?:roles|jobs) you (?:might|may) (?:also )?be interested in\b|"
    r"more jobs (?:at|from)\b|salary insights\b|recommended for you\b|"
    r"reviews$|company reviews$|beware of imposters\b)", re.I
)
_ABOUT = re.compile(r"^about (?:the |our )?(?:company|employer|organisation|organization|us)\s*[:\-]?$", re.I)
_RESUME = re.compile(
    r"^(?:job description|(?:job |key )?responsibilities|roles (?:&|and) responsibilities|"
    r"(?:job |candidate |experience |skill )?requirements|(?:educational |required )?qualifications?|"
    r"experience|eligibility|education|key skills|required skills|preferred candidate profile)\b", re.I
)
_JOB_BODY = re.compile(r"(?im)^\s*(?:#{1,6}\s*|\*+)?job description\b")
_CITY_LINK = re.compile(r"\[([^\]\n]+)\]\(https?://(?:www\.)?naukri\.com/jobs-in-", re.I)
_COMPANY = re.compile(
    r"\[(?:posted by )?([^\[\]\n]+)\]\(https?://(?:www\.)?naukri\.com/[^)\n]*-jobs-careers-\d+", re.I
)
_AGE = re.compile(
    r"(?im)^\s*posted\s*:\s*(\d{1,4})(\+?)\s*(minutes?|mins?|hours?|hrs?|days?|weeks?)\s+ago"
)


def listing_header(text: str) -> str:
    """Limit metadata to the posting, before its body or any follow-on cards."""
    header = _JOB_BODY.split(text[:4000], maxsplit=1)[0]
    return re.split(r"(?m)^##\s+", header, maxsplit=1)[0]


def header_fields(text: str) -> tuple[str, str, str]:
    header = listing_header(text)
    title = re.search(r"(?m)^#\s+([^\n]+)", header)
    company = _COMPANY.search(header)
    cities = [c for c in _CITY_LINK.findall(header) if not c.lower().startswith("jobs in ")]
    location = re.search(r"(?im)^\s*(?:job |work )?location\s*:\s*([^\n]+)", header)
    return (
        title[1].strip() if title else "",
        company[1].strip() if company else "",
        ", ".join(cities) or (location[1].strip() if location else ""),
    )


def posted_age(text: str) -> timedelta | None:
    """Only read an explicit age from the fetched posting header, never a search excerpt."""
    match = _AGE.search(listing_header(text))
    if not match:
        return None
    amount = int(match[1])
    minutes = {"m": 1, "h": 60, "d": 1440, "w": 10080}[match[3][0].lower()]
    return timedelta(minutes=amount * minutes, seconds=int(bool(match[2])))


def clean_listing(text: str) -> str:
    """Keep the job header, duties and qualifications, including late requirements."""
    # Drop images and review links before stripping link destinations. Embedded URLs
    # often contain a different location, role or experience range.
    text = re.sub(r"!\[[^\]\n]*\]\([^)\n]*\)", "", text)
    text = re.sub(r"\[[^\]]*\]\(https?://(?:www\.)?ambitionbox\.com/[^)]*\)", "", text, flags=re.I)
    text = re.sub(r"\[([^\]\n]*)\]\([^)\n]*\)", r"\1", text)
    text = re.sub(r"\\+([_\-])", r"\1", text)
    output = []
    in_company = False
    for line in text.splitlines():
        line = " ".join(line.replace("**", "").strip("# \t\\").split())
        if not line:
            continue
        if _FOOTER.match(line):
            break
        if _ABOUT.match(line):
            in_company = True
            continue
        if in_company:
            if not _RESUME.match(line):
                continue
            in_company = False
        if line.lower().startswith("jobs in "):
            # A search excerpt can join the navigation bar to the real description.
            parts = re.split(r"\.{3}|…", line, maxsplit=1)
            if len(parts) < 2 or not parts[1].strip():
                continue
            line = parts[1].strip()
        if re.match(r"^(?:explore categories\b|login to apply\b|register to apply\b)", line, re.I):
            continue
        output.append(line)
    return "\n".join(output)


# Search hints only buy a page read. They never establish eligibility.
_REMOTE_HINT = re.compile(
    r"\b(?:freelanc(?:e|er|ing)|remote(?!\s+(?:support|desktop|access|troubleshooting))|"
    r"wfh|work[- ]from[- ]home)\b", re.I
)
_REMOTE_CONFIRMED = re.compile(
    r"(?im)^(?:(?:location|work (?:mode|arrangement))\s*:\s*)?(?:remote|wfh|work from home)\s*$|"
    r"\b(?:(?:fully|completely|entirely|100%)\s+remote\b(?!\s+(?:support|desktop|access))|"
    r"remote (?:role|position|job|opportunity)|work (?:from home|remotely|from anywhere))\b"
)
_REMOTE_CONFLICT = re.compile(
    r"\b(?:hybrid|on[- ]?site|wfo|work from (?:the )?office|(?:no|non|not|never|isn't)[ -](?:a |an )?(?:fully )?"
    r"(?:remote|wfh|work from home)|remote (?:support|desktop|access|troubleshooting)|"
    r"(?:remote(?: work)?|wfh|work from home)\s+(?:is )?(?:not|unavailable|only (?:in|from))|"
    r"remote\s*[(\-:]\s*[a-z ]{2,35} only|"
    r"must (?:be (?:based|located)|reside|live) in|local candidates only|"
    r"(?:only|restricted to) (?:candidates|residents) (?:from|in))\b", re.I
)
_FRESHER = re.compile(
    r"\b(?:freshers?|new grads?|fresh graduates?|entry[- ]level|intern(?:ship)?|"
    r"no (?:[a-z]+ ){0,3}experience "
    r"(?:(?:is )?(?:required|necessary|needed))|experience (?:is )?not required|"
    r"zero experience)\b", re.I
)
_NO_FRESHERS = re.compile(
    r"\b(?:no freshers?|not (?:for |open to |an? )?(?:freshers?|entry[- ]level|new grads?)|"
    r"freshers? (?:are |need |do |should )?(?:not|cannot|ineligible|excluded|please excuse)|"
    r"(?:mentor|train|supervise) (?:freshers?|interns?)|experienced (?:candidates|applicants) only)\b", re.I
)
_INACTIVE = re.compile(
    r"\b(?:requirements?|hiring|vacanc(?:y|ies)|opening|position|job) "
    r"(?:(?:is|are) )?(?:not (?:yet )?active|on hold|paused|inactive)\b", re.I
)


def verification_hints(text: str) -> tuple[bool, bool]:
    clean = clean_listing(text)
    remote = bool(_REMOTE_HINT.search(clean) and not _REMOTE_CONFLICT.search(clean))
    fresher = bool(_FRESHER.search(clean) and not _NO_FRESHERS.search(clean))
    return remote, fresher


def page_evidence(markdown: str) -> tuple[bool, str, bool]:
    """Use only the listing's own text, never neighboring cards or search snippets."""
    clean = clean_listing(markdown)
    remote = bool(_REMOTE_CONFIRMED.search(clean) and not _REMOTE_CONFLICT.search(clean))
    evidence = _FRESHER.search(clean)
    return remote, evidence[0] if evidence and not _NO_FRESHERS.search(clean) else "", bool(_INACTIVE.search(clean))


def without_display_range(text: str, advertised: str) -> str:
    """Remove the matching standalone header badge only, preserving mandatory JD ranges."""
    lo, hi = re.findall(r"\d+", advertised)
    badge = rf"(?im)^[ \t]*{lo}\s*(?:-|–|—|to)\s*{hi}\s*(?:years?|yrs?)[ \t]*$"
    boundary = _JOB_BODY.search(text) or _AGE.search(text)
    if not boundary:
        return text
    split = boundary.start()
    return re.sub(badge, "", text[:split], count=1) + text[split:]


class InvalidPostingPage(Exception):
    """The returned document belongs to another posting or a results page."""


def _native_id(url):
    try:
        parsed = urlsplit(url)
        host = (parsed.hostname or "").lower()
        if parsed.scheme not in ("https", "http") or not (host == "naukri.com" or host.endswith(".naukri.com")):
            return None
        match = re.fullmatch(r"/job-listings-(?:[\w-]+-)?(\d{10,14})/?", parsed.path, re.I)
        return match[1] if match else None
    except (TypeError, ValueError, AttributeError):
        return None


def validate_detail_page(requested, metadata, markdown):
    """Check resolved URLs before trusting any title, city or experience on the page."""
    expected = _native_id(requested)
    if not expected:
        raise InvalidPostingPage("Missing expected Naukri posting ID")
    # sourceURL echoes the request. It cannot establish the identity of the response.
    for key in ("url", "ogUrl", "og:url", "canonicalURL", "canonicalUrl"):
        value = metadata.get(key)
        if not value:
            continue
        actual = _native_id(value)
        if actual is None:
            raise InvalidPostingPage(f"{key} redirects away from job {expected}")
        if actual != expected:
            raise InvalidPostingPage(f"{key} identifies job {actual} instead of {expected}")

    # Some responses omit the final URL or retain the old address after a redirect.
    # Do not mistake recommendation cards below a genuine job for a results list.
    header = listing_header(markdown)
    heading = header_fields(markdown)[0]
    # A site's generic browser title can say "jobs in" even on a real detail page.
    page_title = metadata.get("title") or ""
    label = heading or page_title
    if (re.search(r"\b(?:jobs in|job vacancies in|search results for)\b", str(label), re.I)
            or re.search(r"\b[\d,]+\s+[^|\n]{0,100}job vacancies in\b", str(page_title), re.I)):
        raise InvalidPostingPage("Search results heading instead of a posting")
    linked_ids = set(re.findall(r"/job-listings-(?:[\w-]+-)?(\d{10,14})(?=[/?#\s)\x22]|$)", header, re.I))
    if len(linked_ids - {expected}) > 1:
        raise InvalidPostingPage("Multiple other posting IDs in the page header")


def explicit_city(label):
    """Accept a city label in a structured posting header, never free-form prose."""
    name = label.split(",", 1)[0].split("(", 1)[0].strip()
    if (re.fullmatch(r"[A-Za-z][A-Za-z .'-]{1,48}", name)
            and len(name.split()) <= 4
            and not re.search(r"\b(?:anywhere|india|remote|hybrid|home|wfh|office|flexible|"
                              r"locations?|multiple|unspecified|disclosed|preferred|available|"
                              r"any|across|pan|various|onsite|site|unconfirmed|jobs|unknown|not|"
                              r"tbd|to be|based|depending|relocate|work)\b", name, re.I)):
        return name.title()
    return ""

"""Private, opt-in overrides for a checked-in Heimdall configuration."""

import re
from pathlib import Path

import yaml


def load_config(config_path="config.yaml"):
    with open(config_path, encoding="utf-8") as stream:
        data = yaml.safe_load(stream)
    if data is None:
        return {}
    if not isinstance(data, dict):
        raise ValueError(f"{config_path} must contain a YAML mapping")
    return data


def _merge(base, overrides):
    for key, value in overrides.items():
        if isinstance(base.get(key), dict) and isinstance(value, dict):
            _merge(base[key], value)
        else:
            base[key] = value


def apply_profile(config, name):
    """Merge maps recursively, replace lists, and always isolate profile state."""
    if not re.fullmatch(r"[a-z0-9][a-z0-9_-]{0,47}", name) or re.fullmatch(
        r"con|prn|aux|nul|com[1-9]|lpt[1-9]", name
    ):
        raise ValueError("Use lowercase letters, numbers, underscores or hyphens for the profile name")
    root = Path("profiles")
    path = root / f"{name}.yaml"
    overrides = load_config(path)
    if not overrides:
        raise ValueError(f"Empty profile: {path}")
    _merge(config, overrides)
    if not isinstance(config.get("output", {}), dict):
        raise ValueError("output must be a YAML mapping")
    folder = root / name
    config.setdefault("output", {}).update(
        stable_filename=str(folder / "Tracker_Latest.xlsx"),
        filename=str(folder / "Job_Applications_Tracker.xlsx"),
        applications_file=str(folder / "applications.json"),
        seen_jobs_file=str(folder / "seen_jobs.json"),
        leads_dir=str(folder / "leads"),
        run_log_file=str(folder / "run_log.csv"),
        audit_dir=str(folder / "audits"),
    )


def validate_config(config):
    for section in ("search", "skills_filter", "output", "firecrawl", "ai_gatekeeper", "modes"):
        if not isinstance(config.get(section, {}), dict):
            raise ValueError(f"{section} must be a YAML mapping")
    search = config.get("search", {})
    lists = {"search.job_titles": search.get("job_titles")}
    if "platforms" in search:
        lists["search.platforms"] = search["platforms"]
    if "target_skills" in config.get("skills_filter", {}):
        lists["skills_filter.target_skills"] = config["skills_filter"]["target_skills"]
    for field, values in lists.items():
        if not isinstance(values, list) or not values or not all(isinstance(v, str) and v.strip() for v in values):
            raise ValueError(f"{field} must be a non-empty list of strings")
    location = search.get("location", "Hyderabad")
    if not isinstance(location, str) or not location.strip():
        raise ValueError("search.location must be a non-empty string")
    for field, default in (("linkedin_delay_seconds", 8), ("linkedin_cooldown_seconds", 60)):
        value = search.get(field, default)
        if type(value) is not int or not 1 <= value <= 3600:
            raise ValueError(f"search.{field} must be an integer from 1 to 3600")
    hours = search.get("hours_old", 24)
    if type(hours) is not int or hours <= 0:
        raise ValueError("search.hours_old must be a positive integer")
    fc = config.get("firecrawl", {})
    window = fc.get("hours_old", hours)
    if type(window) is not int or window <= 0:
        raise ValueError("firecrawl.hours_old must be a positive integer")
    if fc.get("query_strategy", "exact") not in ("exact", "relaxed", "hybrid"):
        raise ValueError("firecrawl.query_strategy must be exact, relaxed or hybrid")
    if not isinstance(fc.get("clean_job_description", True), bool):
        raise ValueError("firecrawl.clean_job_description must be true or false")
    limit = fc.get("verification_limit", 2)
    if type(limit) is not int or limit < 0:
        raise ValueError("firecrawl.verification_limit must be a non-negative integer")
    for name, settings in config.get("modes", {}).items():
        if not isinstance(settings, dict):
            raise ValueError(f"modes.{name} must be a YAML mapping")
        for field in ("search_limit_per_role", "detail_limit_per_role"):
            if field in settings and (type(settings[field]) is not int or settings[field] <= 0):
                raise ValueError(f"modes.{name}.{field} must be a positive integer")
    for section in ("firecrawl", "ai_gatekeeper"):
        if not isinstance(config.get(section, {}).get("enabled", True), bool):
            raise ValueError(f"{section}.enabled must be true or false")
    years = search.get("max_experience_years", 2)
    if type(years) is not int or years < 0:
        raise ValueError("search.max_experience_years must be a non-negative integer")
    upper = search.get("max_range_ceiling_years")
    if upper is not None and (type(upper) not in (int, float) or not 0 <= upper < float("inf")):
        raise ValueError("search.max_range_ceiling_years must be a non-negative number or null")

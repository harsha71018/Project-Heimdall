"""
AI Decision Gatekeeper (Tier-2 Semantic Validation)
Evaluates candidate leads using OpenRouter's free tier (e.g. nvidia/nemotron-3-ultra-550b-a55b:free).
Fails open: if no key is set or API is unreachable, it smoothly logs a notice and returns the original DataFrame.
"""

import os
import json
import re
import math
from typing import Dict, Any
import requests
import pandas as pd


def parse_json_loose(text: str) -> Any:
    """Parses JSON from model responses, stripping markdown wrappers if present."""
    if not text:
        return None
    cleaned = re.sub(r"^```(?:json)?", "", text.strip(), flags=re.M).strip()
    cleaned = re.sub(r"```$", "", cleaned.strip(), flags=re.M).strip()
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        m = re.search(r"(\[.*\]|\{.*\})", text, flags=re.S)
        if m:
            try:
                return json.loads(m.group(1))
            except json.JSONDecodeError:
                return None
    return None


class AIGatekeeper:
    """
    Tier-2 Semantic Validator.
    Takes candidate DataFrame and runs a single-batch classification call
    evaluating true fresher/entry-level eligibility and domain relevance.
    """

    def __init__(self, config: Dict[str, Any]):
        self.ai_cfg = config.get("ai_gatekeeper", {})
        self.enabled = self.ai_cfg.get("enabled", True)
        self.api_key = os.getenv("OPENROUTER_API_KEY", "").strip()
        self.provider = self.ai_cfg.get("provider", "openrouter").lower()
        self.model = self.ai_cfg.get("model", "nvidia/nemotron-3-ultra-550b-a55b:free")
        self.fallback_model = self.ai_cfg.get("fallback_model", "openrouter/free")
        self.min_fit_score = float(self.ai_cfg.get("min_fit_score", 6.0))
        self.target_titles = config.get("search", {}).get("job_titles", ["Data Analyst", "SQL Developer"])
        self.max_experience_years = config.get("search", {}).get("max_experience_years", 2)
        self.location = config.get("search", {}).get("location", "India")
        self.target_skills = config.get("skills_filter", {}).get("target_skills", [])
        self.last_dropped_count = 0
        self.last_rejections = {}

    @staticmethod
    def _parse_bool(val: Any, default: bool = True) -> bool:
        """Strictly and safely parses boolean values including string representations."""
        if val is None:
            return default
        if isinstance(val, bool):
            return val
        if isinstance(val, (int, float)):
            return bool(val)
        if isinstance(val, str):
            s = val.strip().lower()
            if s in ("false", "0", "no", "f", "off"):
                return False
            if s in ("true", "1", "yes", "t", "on"):
                return True
        return default

    @staticmethod
    def _parse_float(val: Any, default: float = 7.0) -> float:
        """Safely parses float scores, gracefully defaulting on non-numeric or non-finite values."""
        if val is None:
            return default
        try:
            f = float(val)
            if math.isnan(f) or math.isinf(f):
                return default
            return f
        except (ValueError, TypeError):
            return default

    @property
    def is_active(self) -> bool:
        return bool(self.enabled and self.api_key)

    def filter_dataframe(self, df: pd.DataFrame) -> pd.DataFrame:
        self.last_dropped_count = 0
        self.last_rejections = {}
        if df.empty:
            return df

        if not self.enabled:
            print("[*] [AI Gatekeeper] Disabled in config.yaml. Skipping Tier-2 semantic validation.")
            return df

        if not self.api_key:
            print("[*] [AI Gatekeeper] No OPENROUTER_API_KEY in .env. Tier-1 deterministic filters applied.")
            return df

        print(f"\n[*] [AI Gatekeeper] Evaluating {len(df)} candidate leads with {self.model}...")

        # Prepare batch prompt payload
        leads_payload = []
        for idx, row in df.iterrows():
            leads_payload.append({
                "id": int(idx),
                "title": str(row.get("title", "")),
                "company": str(row.get("company", "")),
                "experience": str(row.get("extracted_experience", "Not Specified")),
                "location": str(row.get("location", "")),
                "snippet": str(row.get("description", ""))[:400],
                "experience_evidence": row.get("experience_evidence", []),
                "experience_conflict": row.get("experience_conflict", False)
            })

        roles_str = ", ".join(self.target_titles)
        system_prompt = (
            f"You are an expert recruiter specializing in entry-level (0-{self.max_experience_years} YOE) staffing in {self.location}.\n"
            f"Target roles wanted: {roles_str}.\n"
            f"Preferred skills (optional): {', '.join(self.target_skills)}.\n"
            f"Candidate ceiling: strictly <= {self.max_experience_years} years of experience.\n"
            "A posting marked 'Fresher eligible' has explicit page evidence. A maximum in the advertised "
            "range is not a mandatory minimum. Reject conflicting mandatory requirements. "
            "A remote job's hiring office does not by itself restrict the worker's city.\n"
            "Evaluate each job listing:\n"
            f"- is_fresher_eligible (bool): true if a fresher/junior (0-{self.max_experience_years} years) is genuinely eligible. false if the role asks for >{self.max_experience_years} years, is a Senior/Lead/Architect role, SME, or lateral hire.\n"
            f"- is_domain_match (bool): true if this role genuinely matches one of the target domains ({roles_str}). Judge by the duties and configured targets. Technical and non-technical roles are eligible when in scope.\n"
            "- fit_score (float 1-10): rate match against entry-level target role.\n"
            "- reason (str): short 1-sentence explanation.\n\n"
            "Respond ONLY with a valid JSON object matching this schema:\n"
            '{"decisions": [{"id": 0, "is_fresher_eligible": true, "is_domain_match": true, "fit_score": 8.5, "reason": "..."}]}'
        )

        user_prompt = f"Jobs to evaluate:\n{json.dumps(leads_payload, indent=2)}"

        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json",
            "HTTP-Referer": "https://github.com/harsha71018/Project-Heimdall",
            "X-Title": "Project Heimdall Job Hunter"
        }

        # Try primary model, fallback if error
        models_to_try = [self.model]
        if self.fallback_model and self.fallback_model != self.model:
            models_to_try.append(self.fallback_model)

        raw_response_text = None
        for current_model in models_to_try:
            try:
                payload = {
                    "model": current_model,
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt}
                    ],
                    "temperature": 0.1,
                    "response_format": {"type": "json_object"}
                }
                res = requests.post(
                    "https://openrouter.ai/api/v1/chat/completions",
                    headers=headers,
                    json=payload,
                    timeout=35
                )
                if res.status_code == 200:
                    data = res.json()
                    choices = data.get("choices", [])
                    if choices:
                        raw_response_text = choices[0].get("message", {}).get("content", "")
                        break
                else:
                    print(f"   [!] OpenRouter HTTP {res.status_code} for {current_model}: {res.text[:120]}")
            except Exception as e:
                print(f"   [!] Error querying {current_model}: {e}")

        if not raw_response_text:
            print("[!] Warning: AI Gatekeeper failed all attempts. Gracefully keeping Tier-1 filtered leads.")
            return df

        try:
            parsed = parse_json_loose(raw_response_text)
            if not isinstance(parsed, dict) or not isinstance(parsed.get("decisions"), list):
                print("[!] Warning: Could not parse AI Gatekeeper JSON response as a valid decisions list. Keeping Tier-1 leads.")
                return df

            raw_decisions = parsed.get("decisions") or []
            decisions_map = {}
            for d in raw_decisions:
                if isinstance(d, dict) and "id" in d:
                    try:
                        dec_id = int(d["id"])
                        decisions_map[dec_id] = d
                    except (ValueError, TypeError):
                        continue

            keep_indices = []
            dropped_count = 0
            for idx in df.index:
                dec = decisions_map.get(int(idx))
                if not isinstance(dec, dict):
                    # If specific ID was missing from response or malformed, fail-safe keep
                    keep_indices.append(idx)
                    continue

                is_fresher = self._parse_bool(dec.get("is_fresher_eligible"), default=True)
                is_domain = self._parse_bool(dec.get("is_domain_match"), default=True)
                score = self._parse_float(dec.get("fit_score"), default=7.0)

                if is_fresher and is_domain and score >= self.min_fit_score:
                    keep_indices.append(idx)
                else:
                    dropped_count += 1
                    failures = []
                    if not is_fresher:
                        failures.append("fresher ineligible")
                    if not is_domain:
                        failures.append("role mismatch")
                    if score < self.min_fit_score:
                        failures.append(f"fit {score:g} below {self.min_fit_score:g}")
                    self.last_rejections[idx] = "AI: " + ", ".join(failures)

            self.last_dropped_count = dropped_count
            retained_df = df.loc[keep_indices].copy()
            print(f"[+] [AI Gatekeeper] Retained {len(retained_df)} verified leads (Dropped {dropped_count} experienced/off-domain leads).")
            return retained_df
        except Exception as e:
            print(f"[!] Warning: Exception during AI decision processing: {e}. Gracefully keeping Tier-1 leads.")
            return df

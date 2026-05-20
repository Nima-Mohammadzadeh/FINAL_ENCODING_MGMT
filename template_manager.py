"""
BarTender Template Manager
===========================
Matching engine for .btw template rules + file copy operations.
Called from app.py during job creation and via API endpoints.

Matching Scoring (higher = better match):
  UPC match          → 20 pts  (most specific)
  Customer match     → 12 pts
  Label Size match   → 8  pts
  Inlay Type match   → 6  pts
  is_default         → 1  pt   (tiebreaker)
"""

import os
import shutil
from datetime import datetime


# ── Matching Engine ───────────────────────────────────────────────────────────

def score_rule(rule: dict, job: dict) -> int:
    """
    Score a single rule against job data.
    Returns 0 if the rule is a hard mismatch (non-empty field that doesn't match).
    Returns positive score if all non-empty rule fields match.
    """
    score = 0

    def field_match(rule_field, job_field, points):
        rv = (rule.get(rule_field) or "").strip()
        jv = (job.get(job_field)   or "").strip()
        if rv == "":
            return 0           # wildcard — don't add points, don't disqualify
        if rv.lower() == jv.lower():
            return points
        return -999            # hard mismatch — disqualify

    score += field_match("match_upc",        "upc",        20)
    score += field_match("match_customer",   "customer",   12)
    score += field_match("match_label_size", "label_size",  8)
    score += field_match("match_inlay_type", "inlay_type",  6)

    if score < 0:
        return 0   # disqualified

    if rule.get("is_default"):
        score += 1

    # A rule with zero specific criteria is a catch-all — lowest possible valid score
    return max(score, 0)


def match_templates(rules_with_templates: list[dict], job: dict) -> list[dict]:
    """
    Score all active rules against the job and return a ranked list.

    Each entry in rules_with_templates is a dict with rule fields + template fields joined.
    Returns list of matches sorted by score desc, then priority asc.
    Each match includes 'score' and 'template_*' fields.
    """
    scored = []
    for r in rules_with_templates:
        if not r.get("rule_active", True):
            continue
        if not r.get("template_active", True):
            continue
        s = score_rule(r, job)
        if s > 0:
            scored.append({**r, "score": s})

    # Sort: score desc, then priority asc (lower number = higher priority)
    scored.sort(key=lambda x: (-x["score"], x.get("priority", 99)))
    return scored


# ── File Operations ───────────────────────────────────────────────────────────

def copy_template_to_job(template_path: str, job_dir: str,
                         job_number: str, template_name: str) -> dict:
    """
    Copy a .btw template file into the job's Print/ folder.
    Renamed to include the job number for traceability.

    Returns dict: {success, dest_path, error}
    """
    result = {"success": False, "dest_path": None, "error": None}

    if not template_path:
        result["error"] = "No template path specified"
        return result

    if not os.path.isfile(template_path):
        result["error"] = f"Template file not found: {template_path}"
        return result

    try:
        print_dir = os.path.join(job_dir, "Print")
        os.makedirs(print_dir, exist_ok=True)

        # Keep original filename but prefix with job number
        original_name = os.path.basename(template_path)
        dest_name     = f"{job_number} - {original_name}"
        dest_path     = os.path.join(print_dir, dest_name)

        shutil.copy2(template_path, dest_path)
        result["success"]   = True
        result["dest_path"] = dest_path
    except Exception as e:
        result["error"] = str(e)

    return result


def get_template_file_info(file_path: str) -> dict:
    """Return metadata about a .btw file on disk."""
    if not file_path or not os.path.isfile(file_path):
        return {"exists": False, "size_kb": None, "modified": None}
    stat = os.stat(file_path)
    return {
        "exists":   True,
        "size_kb":  round(stat.st_size / 1024, 1),
        "modified": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M"),
    }


def validate_btw_path(path: str) -> tuple[bool, str]:
    """Validate a .btw file path. Returns (is_valid, message)."""
    if not path:
        return False, "Path is required"
    if not path.lower().endswith(".btw"):
        return False, "File must be a .btw BarTender template"
    if not os.path.isfile(path):
        return False, f"File not found: {path}"
    return True, "OK"

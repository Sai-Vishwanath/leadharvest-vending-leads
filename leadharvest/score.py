"""Transparent rule-based buyer qualification & priority scoring (High/Medium/Low)."""

from __future__ import annotations

import re
from typing import Any

from leadharvest.config import SCORING_RULES, SUGGESTED_LOCATIONS

SEGMENT_BASE_SCORES = {
    "Hospital": 25,
    "College / University": 23,
    "Corporate Office / IT Park": 22,
    "Hostel / Coaching Centre": 18,
}


def _parse_numeric_size(size_text: str) -> tuple[int | None, str]:
    if not size_text or size_text == "Not available":
        return None, ""
    match = re.search(r"([\d,]+)\s*(bed|student|employee|staff|room|capacity)", size_text, re.I)
    if not match:
        return None, ""
    value = int(match.group(1).replace(",", ""))
    unit = match.group(2).lower()
    return value, unit


def _size_score(segment: str, size_text: str) -> tuple[int, str]:
    val, unit = _parse_numeric_size(size_text)
    if val is None:
        return 8, "size unknown (baseline 8)"

    if unit.startswith("bed"):
        if val >= 300:
            return 25, f"{val:,} beds (25)"
        if val >= 100:
            return 19, f"{val:,} beds (19)"
        return 12, f"{val:,} beds (12)"

    if unit.startswith("student"):
        if val >= 2000:
            return 25, f"{val:,} students (25)"
        if val >= 500:
            return 18, f"{val:,} students (18)"
        return 12, f"{val:,} students (12)"

    if unit.startswith(("employee", "staff")):
        if val >= 1000:
            return 25, f"{val:,} staff (25)"
        if val >= 250:
            return 18, f"{val:,} staff (18)"
        return 12, f"{val:,} staff (12)"

    if unit.startswith(("room", "capacity")):
        if val >= 200:
            return 22, f"{val:,} {unit} (22)"
        if val >= 60:
            return 16, f"{val:,} {unit} (16)"
        return 11, f"{val:,} {unit} (11)"

    return 10, f"size noted (10)"


def _suggest_location(segment: str, flags: dict[str, bool], emergency: str) -> str:
    if segment == "Hospital":
        if emergency == "yes" or flags.get("emergency"):
            return "Emergency Wing Waiting Area & OPD Main Lobby"
        return SUGGESTED_LOCATIONS[segment]
    if segment == "College / University":
        if flags.get("hostel"):
            return "Hostel Block Common Area & Central Library Lobby"
        return SUGGESTED_LOCATIONS[segment]
    if segment == "Corporate Office / IT Park":
        return "Main Tower Reception Lobby & After-Hours Pantry Corridor"
    return SUGGESTED_LOCATIONS.get(segment, "Main Entrance Lobby")


def score_lead(rec: dict[str, Any]) -> None:
    """Populate Priority Score, Priority, Priority Reason, and Suggested Machine Location."""
    seg = rec["Segment"]
    flags = rec.get("_context_flags") or {}
    opening_hours = (rec.get("_opening_hours") or "").lower()
    emergency = (rec.get("_emergency") or "").lower()

    reasons: list[str] = []

    # 1. Segment footfall baseline (0-25)
    seg_pts = SEGMENT_BASE_SCORES.get(seg, 15)
    reasons.append(f"segment {seg_pts}")

    # 2. Institution size (0-25)
    size_pts, size_note = _size_score(seg, rec.get("Approx. Size", "Not available"))
    reasons.append(size_note)

    # 3. Extended / 24x7 hours (0-20)
    hours_pts = 0
    if "24/7" in opening_hours or flags.get("24_7"):
        hours_pts = 20
        reasons.append("24x7 ops (20)")
    elif emergency == "yes" or flags.get("emergency"):
        hours_pts = 18
        reasons.append("emergency/night ops (18)")
    elif seg == "Hostel / Coaching Centre" or flags.get("hostel"):
        hours_pts = 15
        reasons.append("after-hours hostel/study (15)")
    elif seg == "Corporate Office / IT Park":
        hours_pts = 12
        reasons.append("shift/office hours (12)")
    else:
        hours_pts = 8
        reasons.append("standard hours (8)")

    # 4. Campus / canteen / multi-building context (0-15)
    ctx_pts = 0
    ctx_labels = []
    if flags.get("canteen"):
        ctx_pts += 7
        ctx_labels.append("canteen")
    if flags.get("hostel"):
        ctx_pts += 5
        ctx_labels.append("hostel")
    if flags.get("campus"):
        ctx_pts += 5
        ctx_labels.append("campus/OPD")
    ctx_pts = min(ctx_pts, SCORING_RULES.max_campus_context_points)
    if ctx_labels:
        reasons.append(f"{'+'.join(ctx_labels)} ({ctx_pts})")
    else:
        ctx_pts = 4
        reasons.append("general site (4)")

    # 5. Contactability & verification readiness (0-15)
    contact_pts = 0
    email_status = rec.get("Email Validation", "")
    if rec.get("Official Email", "Not available") != "Not available":
        contact_pts += 8 if "MX Verified" in email_status else 6
    if rec.get("Phone", "Not available") != "Not available":
        contact_pts += 5
    if rec.get("Contact Role", "Not available") != "Not available":
        contact_pts += 2
    contact_pts = min(contact_pts, SCORING_RULES.max_contactability_points)
    reasons.append(f"reachability {contact_pts}")

    total = min(100, seg_pts + size_pts + hours_pts + ctx_pts + contact_pts)
    if total >= SCORING_RULES.high_threshold:
        priority = "High"
    elif total >= SCORING_RULES.medium_threshold:
        priority = "Medium"
    else:
        priority = "Low"

    rec["Priority Score"] = total
    rec["Priority"] = priority
    rec["Priority Reason"] = "; ".join(reasons)
    rec["Suggested Machine Location"] = _suggest_location(seg, flags, emergency)

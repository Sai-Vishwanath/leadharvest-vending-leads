"""Data normalization (+91 phone formatting, URL cleanup), deduplication, and quality flags."""

from __future__ import annotations

import re
from difflib import SequenceMatcher
from typing import Any
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse

from leadharvest.config import RECOMMENDED_TARGET_ROLES

GENERIC_HOSTS = {
    "facebook.com",
    "m.facebook.com",
    "instagram.com",
    "linkedin.com",
    "twitter.com",
    "x.com",
    "youtube.com",
    "google.com",
    "sites.google.com",
    "goo.gl",
    "linktr.ee",
    "wikipedia.org",
    "en.wikipedia.org",
    "dpal.kar.nic.in",
}


def normalize_phone_india(raw: str) -> str:
    """Normalize an Indian phone number into clean +91 format, or 'Not available'."""
    if not raw or str(raw).strip().lower() in ("", "not available", "none", "n/a"):
        return "Not available"

    # Handle multi-number strings separated by ; / , |
    candidates = re.split(r"[;/|]|,(?=\s*(?:\+91|0|\d{2,5}))", str(raw))
    for cand in candidates:
        digits = re.sub(r"\D", "", cand)
        if not digits:
            continue

        # Toll-free numbers (leave clearly labeled)
        if digits.startswith("1800") and len(digits) in (10, 11):
            return f"1800-{digits[4:7]}-{digits[7:]}"

        had_trunk_zero = cand.lstrip().startswith("0")

        # Strip country code prefix
        if digits.startswith("0091") and len(digits) >= 14:
            digits = digits[4:]
        elif digits.startswith("91") and len(digits) == 12:
            digits = digits[2:]
        elif digits.startswith("91") and len(digits) == 13 and digits[2] == "0":
            had_trunk_zero = True
            digits = digits[3:]

        # Strip trunk 0 for landlines or 11-digit mobiles
        if digits.startswith("0") and len(digits) == 11:
            had_trunk_zero = True
            digits = digits[1:]

        # Metro STD landlines (checked before mobile so Bengaluru 080-2xxx/4xxx/6xxx
        # formats cleanly while 8050xxxxxx mobiles stay grouped as 5-5!)
        is_metro_std = digits[:2] in ("11", "20", "22", "33", "40", "44", "79", "80")
        looks_like_landline = is_metro_std and (
            had_trunk_zero or (len(digits) == 10 and digits[2] in "12346")
        )
        if len(digits) == 10 and looks_like_landline:
            return f"+91 {digits[:2]} {digits[2:6]} {digits[6:]}"

        # 10-digit Indian mobile number
        if len(digits) == 10 and digits[0] in "6789":
            return f"+91 {digits[:5]} {digits[5:]}"

        # Fallback metro landline
        if len(digits) == 10 and is_metro_std:
            return f"+91 {digits[:2]} {digits[2:6]} {digits[6:]}"

        # Other Indian STD landline (3-digit STD + 7-digit number, or 4-digit STD + 6-digit number)
        if len(digits) == 10:
            return f"+91 {digits[:3]} {digits[3:6]} {digits[6:]}"

        # Occasionally 10-11 digits remaining with leading 0
        if len(digits) == 11 and digits[0] == "0":
            d = digits[1:]
            return f"+91 {d[:2]} {d[2:6]} {d[6:]}"

    return "Not available"


def pick_best_phone(osm_phone: str, enriched_phones: list[str]) -> str:
    """Return the first valid normalized +91 phone, preferring OSM then website."""
    for candidate in [osm_phone] + list(enriched_phones or []):
        norm = normalize_phone_india(candidate)
        if norm != "Not available":
            return norm
    return "Not available"


def normalize_url(raw: str) -> str:
    """Strip tracking query params and normalize scheme/whitespace."""
    if not raw or not str(raw).strip():
        return "Not available"
    url = str(raw).strip()
    if not url.startswith(("http://", "https://")):
        url = f"https://{url}"
    try:
        parsed = urlparse(url)
    except ValueError:
        return "Not available"
    if not parsed.netloc or "." not in parsed.netloc:
        return "Not available"
    clean_query = [
        (k, v)
        for k, v in parse_qsl(parsed.query)
        if not k.lower().startswith(("utm_", "fbclid", "gclid", "mc_"))
    ]
    scheme = parsed.scheme.lower()
    netloc = parsed.netloc.lower()
    path = parsed.path.rstrip("/") or ""
    return urlunparse((scheme, netloc, path, "", urlencode(clean_query), ""))


def _domain_key(url: str) -> str:
    if not url or url == "Not available":
        return ""
    parsed = urlparse(url)
    if parsed.path.lower().endswith(".pdf"):
        return ""
    host = parsed.netloc.lower().replace("www.", "")
    if host in GENERIC_HOSTS:
        return ""
    return host


def _name_key(name: str) -> str:
    cleaned = re.sub(r"[^a-z0-9\s]", " ", name.lower())
    cleaned = re.sub(r"\b(the|ltd|limited|pvt|private|india|bangalore|bengaluru)\b", " ", cleaned)
    return " ".join(cleaned.split())


def deduplicate_records(records: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], int]:
    """Remove duplicate institutions using normalized domain and fuzzy name matching."""
    kept: list[dict[str, Any]] = []
    seen_domains: dict[tuple[str, str], dict[str, Any]] = {}
    duplicates_removed = 0

    def richness(rec: dict[str, Any]) -> int:
        score = 0
        if rec.get("Official Email", "Not available") != "Not available":
            score += 3
        if rec.get("Phone", "Not available") != "Not available":
            score += 2
        if rec.get("Address", "Not available") != "Not available":
            score += 1
        if rec.get("Approx. Size", "Not available") != "Not available":
            score += 2
        if rec.get("Contact Role", "Not available") != "Not available":
            score += 1
        return score

    for rec in sorted(records, key=richness, reverse=True):
        seg = rec["Segment"]
        dom = _domain_key(rec.get("Website", ""))
        nk = _name_key(rec["Institution Name"])

        if dom and (seg, dom) in seen_domains:
            duplicates_removed += 1
            continue

        is_dup = False
        for existing in kept:
            if existing["Segment"] != seg:
                continue
            ek = _name_key(existing["Institution Name"])
            if nk == ek or SequenceMatcher(None, nk, ek).ratio() >= 0.90:
                is_dup = True
                break

        if is_dup:
            duplicates_removed += 1
            continue

        kept.append(rec)
        if dom:
            seen_domains[(seg, dom)] = rec

    return kept, duplicates_removed


def compute_completeness(rec: dict[str, Any]) -> tuple[int, str]:
    """Compute completeness percentage across core Scenario B fields and set a quality flag."""
    core_fields = [
        "Institution Name",
        "Segment",
        "Address",
        "City",
        "Phone",
        "Official Email",
        "Contact Role",
        "Approx. Size",
        "Source URL",
    ]
    present = sum(
        1
        for field in core_fields
        if str(rec.get(field, "")).strip().lower() not in ("", "not available", "none", "n/a")
    )
    pct = round((present / len(core_fields)) * 100)

    has_phone = rec.get("Phone", "Not available") != "Not available"
    has_email = rec.get("Official Email", "Not available") != "Not available"
    has_addr = rec.get("Address", "Not available") != "Not available"
    has_size = rec.get("Approx. Size", "Not available") != "Not available"

    if has_phone and has_email and has_addr and has_size:
        flag = "Complete"
    elif has_phone and has_email and has_addr:
        flag = "Good (Size Not Published)"
    elif (has_phone or has_email) and has_addr:
        flag = "Partial (Missing Email/Phone)"
    elif has_phone or has_email:
        flag = "Partial (Missing Address)"
    else:
        flag = "Incomplete (Needs Manual Lookup)"
    return pct, flag


def build_normalized_record(raw: dict[str, Any], date_collected: str) -> dict[str, Any]:
    """Transform a raw enriched record into the standardized Scenario B schema."""
    osm_email = (raw.get("email") or "").strip().lower()
    enriched_emails = [
        e for e in (raw.get("enriched_emails") or [])
        if "@test." not in e.lower() and "@staging." not in e.lower()
    ]
    official_email = osm_email if ("@" in osm_email) else (enriched_emails[0] if enriched_emails else "Not available")

    phone = pick_best_phone(raw.get("phone", ""), raw.get("enriched_phones") or [])
    address = raw.get("address") or "Not available"
    if address == "Not available" and raw.get("website_address"):
        address = raw["website_address"]

    website = normalize_url(raw.get("website_final_url") or raw.get("website") or "")
    contact_page = normalize_url(raw.get("contact_page_url") or "")
    if website.lower().endswith(".pdf") or "dpal.kar.nic.in" in website.lower():
        secondary_url = website
        website = "Not available"
    else:
        secondary_url = contact_page if contact_page != "Not available" else website

    osm_size = raw.get("osm_size") or "Not available"
    site_size = raw.get("website_size") or "Not available"
    if osm_size != "Not available":
        approx_size = f"{osm_size} (OSM tag)"
    elif site_size != "Not available":
        approx_size = site_size
    else:
        approx_size = "Not available"

    roles = raw.get("found_roles") or []
    contact_role = ", ".join(roles[:2]) if roles else "Not available"

    rec = {
        "Institution Name": raw["name"].strip(),
        "Segment": raw["segment"],
        "Address": address,
        "City": raw["city"],
        "Phone": phone,
        "Official Email": official_email,
        "Contact Role": contact_role,
        "Recommended Target Role": RECOMMENDED_TARGET_ROLES.get(raw["segment"], "Administrative Officer"),
        "Approx. Size": approx_size,
        "Suggested Machine Location": "Not available",
        "Priority Score": 0,
        "Priority": "Low",
        "Priority Reason": "",
        "Website": website,
        "Email Validation": "Not available",
        "Completeness (%)": 0,
        "Data Quality Flag": "",
        "Source URL": raw["source_url"],
        "Secondary Source URL": secondary_url,
        "Date Collected": date_collected,
        # Internal metadata for scoring & verification (stripped before export)
        "_context_flags": raw.get("context_flags") or {},
        "_opening_hours": raw.get("opening_hours") or "",
        "_emergency": raw.get("emergency") or "",
        "_website_status": raw.get("website_status") or "",
        "_osm_phone": raw.get("phone") or "",
        "_enriched_phones": raw.get("enriched_phones") or [],
        "_osm_email": osm_email,
        "_enriched_emails": enriched_emails,
        "_wikidata": raw.get("wikidata") or "",
        "_wikipedia": raw.get("wikipedia") or "",
    }
    return rec

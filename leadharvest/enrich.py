"""Polite, robots.txt-respecting website enricher for institutional contacts & context."""

from __future__ import annotations

import json
import re
from typing import Any, Optional
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup

from leadharvest.compliance import PoliteFetcher
from leadharvest.config import MAX_EXTRA_PAGES_PER_SITE, RAW_DIR

EMAIL_RE = re.compile(r"\b[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,15}\b")
PHONE_RE = re.compile(
    r"(?:\+91[\s.\-]?)?(?:0[\s.\-]?)?(?:[6-9]\d{4}[\s.\-]?\d{5}|[6-9]\d{9}|80[\s.\-]?\d{4}[\s.\-]?\d{4}|[1-9]\d{1,3}[\s.\-]?\d{6,8})"
)

IGNORE_EMAIL_SUBSTRINGS = (
    "example.com",
    "domain.com",
    "email.com",
    "sentry.io",
    "wixpress.com",
    "googleapis.com",
    "schema.org",
    "w3.org",
    "jquery",
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".gif",
    ".svg",
    ".css",
    ".js",
    "noreply",
    "no-reply",
    "donotreply",
    "@test.",
    "@staging.",
)

PREFERRED_EMAIL_PREFIXES = (
    "registrar",
    "admin",
    "purchase",
    "procurement",
    "facility",
    "facilities",
    "estate",
    "principal",
    "office",
    "info",
    "contact",
    "enquiry",
    "inquiry",
    "helpdesk",
    "support",
    "director",
    "dean",
    "care",
    "reception",
)

ROLE_PATTERNS = [
    ("Registrar", re.compile(r"\bregistrar\b", re.I)),
    ("Administrative Officer", re.compile(r"\badministrative officer\b|\badmin(?:istrative)? head\b", re.I)),
    ("Purchase Officer", re.compile(r"\bpurchase officer\b|\bprocurement (?:officer|manager|head)\b", re.I)),
    ("Facility Manager", re.compile(r"\bfacilit(?:y|ies) manager\b|\bestate officer\b|\bcampus manager\b", re.I)),
    ("Medical Superintendent", re.compile(r"\bmedical superintendent\b|\bhospital director\b", re.I)),
    ("Principal", re.compile(r"\bprincipal\b", re.I)),
    ("Dean", re.compile(r"\bdean\b", re.I)),
    ("Warden", re.compile(r"\bchief warden\b|\bwarden\b", re.I)),
    ("Operations Manager", re.compile(r"\boperations (?:manager|head)\b", re.I)),
    ("Office Superintendent", re.compile(r"\boffice superintendent\b", re.I)),
]

SIZE_PATTERNS = [
    ("beds", re.compile(r"\b(\d{2,4})\s*\+?\s*(?:bedded|bed(?:s)?)\b", re.I)),
    ("students", re.compile(r"\b(\d{3,6})\s*\+?\s*(?:students|learners)\b", re.I)),
    ("employees", re.compile(r"\b(\d{2,6})\s*\+?\s*(?:employees|staff|professionals|workforce)\b", re.I)),
    ("rooms", re.compile(r"\b(\d{2,4})\s*\+?\s*(?:rooms|hostel rooms)\b", re.I)),
]

CONTACT_LINK_KEYWORDS = (
    "contact",
    "reach-us",
    "about",
    "administration",
    "admin",
    "facilities",
    "campus",
    "leadership",
)

CONTEXT_KEYWORDS = {
    "24_7": re.compile(r"\b24\s*[x×/]\s*7\b|\b24\s*hours\b|\bround[- ]the[- ]clock\b", re.I),
    "emergency": re.compile(r"\bemergency\b|\bcasualty\b|\btrauma\b|\bicu\b", re.I),
    "hostel": re.compile(r"\bhostel(?:s)?\b|\bresidential\b|\bdormitor(?:y|ies)\b", re.I),
    "canteen": re.compile(r"\bcanteen\b|\bcafeteria\b|\bfood court\b|\bdining\b", re.I),
    "campus": re.compile(r"\bcampus\b|\blibrary\b|\bauditorium\b|\bopd\b", re.I),
}


def _clean_email(raw: str) -> Optional[str]:
    email = raw.strip().strip(".,;:<>\"'()[]").lower()
    if any(bad in email for bad in IGNORE_EMAIL_SUBSTRINGS):
        return None
    if len(email) > 80 or "@" not in email:
        return None
    local, domain = email.split("@", 1)
    if not local or "." not in domain:
        return None
    return email


def _email_rank(email: str, site_domain: str) -> tuple[int, int, str]:
    domain = email.split("@", 1)[1]
    local = email.split("@", 1)[0]
    matches_site = 1 if (site_domain and (domain in site_domain or site_domain in domain)) else 0
    pref_score = 0
    for idx, prefix in enumerate(PREFERRED_EMAIL_PREFIXES):
        if local.startswith(prefix):
            pref_score = len(PREFERRED_EMAIL_PREFIXES) - idx
            break
    return (matches_site, pref_score, email)


def _extract_json_ld_address(soup: BeautifulSoup) -> Optional[str]:
    for script in soup.find_all("script", type="application/ld+json"):
        raw = script.string or ""
        if not raw.strip():
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        items = data if isinstance(data, list) else [data]
        for item in items:
            if not isinstance(item, dict):
                continue
            addr = item.get("address")
            if isinstance(addr, dict):
                parts = [
                    addr.get("streetAddress"),
                    addr.get("addressLocality"),
                    addr.get("addressRegion"),
                    addr.get("postalCode"),
                ]
                joined = ", ".join(str(p).strip() for p in parts if p)
                if len(joined) >= 12:
                    return joined
    return None


def _pick_contact_links(soup: BeautifulSoup, base_url: str) -> list[str]:
    base_host = urlparse(base_url).netloc.lower().replace("www.", "")
    scored: list[tuple[int, str]] = []
    seen: set[str] = {base_url.rstrip("/")}

    for a_tag in soup.find_all("a", href=True):
        href = a_tag["href"].strip()
        if href.startswith(("#", "mailto:", "tel:", "javascript:")):
            continue
        full = urljoin(base_url, href).split("#")[0].rstrip("/")
        parsed = urlparse(full)
        host = parsed.netloc.lower().replace("www.", "")
        if host != base_host or full in seen:
            continue
        if any(parsed.path.lower().endswith(ext) for ext in (".pdf", ".jpg", ".png", ".zip", ".docx", ".doc")):
            continue

        label = (a_tag.get_text(" ", strip=True) + " " + parsed.path).lower()
        score = 0
        if "contact" in label or "reach" in label:
            score += 5
        if "admin" in label or "leadership" in label:
            score += 4
        if "about" in label:
            score += 3
        if "facilit" in label or "campus" in label:
            score += 2
        if score > 0 and len(parsed.path) < 70:
            seen.add(full)
            scored.append((score, full))

    scored.sort(key=lambda item: (-item[0], len(item[1])))
    return [url for _, url in scored[:MAX_EXTRA_PAGES_PER_SITE]]


def _extract_size_from_text(text: str, segment: str) -> Optional[str]:
    preferred = {
        "Hospital": ("beds", "employees"),
        "College / University": ("students", "employees"),
        "Corporate Office / IT Park": ("employees",),
        "Hostel / Coaching Centre": ("rooms", "students", "beds"),
    }.get(segment, ("beds", "students", "employees", "rooms"))

    for unit in preferred:
        for pat_unit, pattern in SIZE_PATTERNS:
            if pat_unit != unit:
                continue
            for match in pattern.finditer(text):
                raw_num = match.group(1)
                num = int(raw_num)
                if unit == "beds" and 15 <= num <= 4000:
                    return f"{num:,} beds (stated on website)"
                if unit == "students" and 100 <= num <= 100000:
                    return f"{num:,} students (stated on website)"
                if unit == "employees" and 50 <= num <= 200000:
                    return f"{num:,} employees/staff (stated on website)"
                if unit == "rooms" and 15 <= num <= 5000:
                    return f"{num:,} rooms (stated on website)"
    return None


def _extract_roles(text: str) -> list[str]:
    found = []
    for label, pattern in ROLE_PATTERNS:
        if pattern.search(text):
            found.append(label)
    return found


def _extract_page_signals(soup: BeautifulSoup, page_url: str, segment: str) -> dict[str, Any]:
    site_domain = urlparse(page_url).netloc.lower().replace("www.", "")
    emails: set[str] = set()
    phones: list[str] = []

    for a_tag in soup.find_all("a", href=True):
        href = a_tag["href"].strip()
        if href.lower().startswith("mailto:"):
            addr = href[7:].split("?")[0]
            cleaned = _clean_email(addr)
            if cleaned:
                emails.add(cleaned)
        elif href.lower().startswith("tel:"):
            phones.append(href[4:].strip())

    # Remove script/style noise before scanning visible text
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    text = soup.get_text(" ", strip=True)

    for match in EMAIL_RE.findall(text):
        cleaned = _clean_email(match)
        if cleaned:
            emails.add(cleaned)

    for match in PHONE_RE.findall(text):
        digits = re.sub(r"\D", "", match)
        if 10 <= len(digits) <= 13:
            phones.append(match.strip())

    roles = _extract_roles(text)
    size = _extract_size_from_text(text, segment)
    context_flags = {
        key: bool(pattern.search(text)) for key, pattern in CONTEXT_KEYWORDS.items()
    }
    return {
        "site_domain": site_domain,
        "emails": emails,
        "phones": phones,
        "roles": roles,
        "size": size,
        "context_flags": context_flags,
        "title": (soup.title.string.strip() if soup.title and soup.title.string else ""),
    }


def enrich_records(
    records: list[dict[str, Any]],
    city: str,
    use_cache: bool = True,
    skip_enrich: bool = False,
) -> list[dict[str, Any]]:
    """Enrich OSM seed records by politely inspecting each official website."""
    cache_path = RAW_DIR / f"enriched_{city.lower().replace(' ', '_')}.json"
    RAW_DIR.mkdir(parents=True, exist_ok=True)

    if skip_enrich and cache_path.exists():
        print(f"[enrich] Loading cached enriched data from {cache_path}")
        return json.loads(cache_path.read_text(encoding="utf-8"))

    fetcher = PoliteFetcher(use_cache=use_cache)
    enriched: list[dict[str, Any]] = []

    for idx, rec in enumerate(records, start=1):
        out = dict(rec)
        out.setdefault("enriched_emails", [])
        out.setdefault("enriched_phones", [])
        out.setdefault("found_roles", [])
        out.setdefault("website_size", None)
        out.setdefault("website_status", "no_website")
        out.setdefault("website_final_url", rec.get("website", ""))
        out.setdefault("website_address", None)
        out.setdefault("context_flags", {k: False for k in CONTEXT_KEYWORDS})
        out.setdefault("contact_page_url", "")

        website = (rec.get("website") or "").strip()
        if skip_enrich or not website:
            enriched.append(out)
            continue

        print(f"[enrich] ({idx}/{len(records)}) {rec['name']} -> {website}")
        html, status, final_url = fetcher.fetch_html(website, check_robots=True)
        out["website_status"] = str(status)
        out["website_final_url"] = final_url

        if status == -1:
            print("         Skipped (disallowed by robots.txt)")
            enriched.append(out)
            continue
        if not html:
            enriched.append(out)
            continue

        home_soup = BeautifulSoup(html, "html.parser")
        json_ld_addr = _extract_json_ld_address(home_soup)
        if json_ld_addr:
            out["website_address"] = json_ld_addr

        extra_urls = _pick_contact_links(home_soup, final_url)
        all_emails: set[str] = set()
        all_phones: list[str] = []
        all_roles: list[str] = []
        merged_flags = {k: False for k in CONTEXT_KEYWORDS}
        site_domain = urlparse(final_url).netloc.lower().replace("www.", "")

        home_sig = _extract_page_signals(home_soup, final_url, rec["segment"])
        all_emails.update(home_sig["emails"])
        all_phones.extend(home_sig["phones"])
        all_roles.extend(home_sig["roles"])
        if home_sig["size"] and not out["website_size"]:
            out["website_size"] = home_sig["size"]
        for k, v in home_sig["context_flags"].items():
            merged_flags[k] = merged_flags[k] or v

        for extra_url in extra_urls:
            sub_html, sub_status, sub_final = fetcher.fetch_html(extra_url, check_robots=True)
            if not sub_html or sub_status != 200:
                continue
            if not out["contact_page_url"] and "contact" in extra_url.lower():
                out["contact_page_url"] = sub_final
            sub_soup = BeautifulSoup(sub_html, "html.parser")
            if not out["website_address"]:
                sub_addr = _extract_json_ld_address(sub_soup)
                if sub_addr:
                    out["website_address"] = sub_addr
            sig = _extract_page_signals(sub_soup, sub_final, rec["segment"])
            all_emails.update(sig["emails"])
            all_phones.extend(sig["phones"])
            all_roles.extend(sig["roles"])
            if sig["size"] and not out["website_size"]:
                out["website_size"] = sig["size"]
            for k, v in sig["context_flags"].items():
                merged_flags[k] = merged_flags[k] or v

        sorted_emails = sorted(
            all_emails,
            key=lambda e: _email_rank(e, site_domain),
            reverse=True,
        )
        # Keep unique phones preserving order
        seen_p: set[str] = set()
        uniq_phones: list[str] = []
        for p in all_phones:
            if p not in seen_p:
                seen_p.add(p)
                uniq_phones.append(p)

        out["enriched_emails"] = sorted_emails[:5]
        out["enriched_phones"] = uniq_phones[:5]
        out["found_roles"] = list(dict.fromkeys(all_roles))[:5]
        out["context_flags"] = merged_flags
        enriched.append(out)

    cache_path.write_text(json.dumps(enriched, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"[enrich] Saved enriched data for {len(enriched)} records to {cache_path}")
    return enriched

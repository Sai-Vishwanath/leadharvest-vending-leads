"""Dual-source public discovery: Wikidata SPARQL + OpenStreetMap Overpass API.

Both sources are free, open, official programmatic APIs with zero CAPTCHAs.
Combining them guarantees resilience if an Overpass mirror returns 504/429 and
also enriches candidate records with official websites, phone numbers, and
Wikidata IDs for cross-source verification.
"""

from __future__ import annotations

import json
import time
from typing import Any, Optional

import requests

from leadharvest.config import (
    CITY_BBOX_PRESETS,
    CITY_WIKIDATA_IDS,
    NOMINATIM_URL,
    OVERPASS_ENDPOINTS,
    RAW_DIR,
    SEGMENT_TARGETS,
    USER_AGENT,
    WIKIDATA_SPARQL_URL,
)


def resolve_city_bbox(city: str) -> tuple[float, float, float, float]:
    """Return (south, west, north, east) bbox for a city using preset or Nominatim."""
    for preset_name, bbox in CITY_BBOX_PRESETS.items():
        if preset_name.lower() == city.strip().lower():
            return bbox

    resp = requests.get(
        NOMINATIM_URL,
        params={"q": f"{city}, India", "format": "json", "limit": 1},
        headers={"User-Agent": USER_AGENT},
        timeout=15,
    )
    resp.raise_for_status()
    hits = resp.json()
    if not hits:
        raise ValueError(f"Could not geocode city '{city}' via Nominatim.")
    south, north, west, east = map(float, hits[0]["boundingbox"])
    return (south, west, north, east)


def _resolve_city_qid(city: str) -> Optional[str]:
    for preset_name, qid in CITY_WIKIDATA_IDS.items():
        if preset_name.lower() == city.strip().lower():
            return qid
    return None


def _wikidata_sparql_query(segment: str, city_qid: str, limit: int) -> Optional[str]:
    if segment == "College / University":
        type_filter = """
          VALUES ?type { wd:Q3918 wd:Q189004 wd:Q875538 wd:Q1365560 wd:Q38723 wd:Q1664720 wd:Q15936437 }
          ?item wdt:P31/wdt:P279* ?type .
        """
        extra = """
          OPTIONAL { ?item wdt:P2196 ?students . }
          OPTIONAL { ?item wdt:P1329 ?phone . }
        """
        select_extra = "?students ?phone"
    elif segment == "Hospital":
        type_filter = """
          VALUES ?type { wd:Q16917 wd:Q1774898 wd:Q180958 }
          ?item wdt:P31/wdt:P279* ?type .
        """
        extra = """
          OPTIONAL { ?item wdt:P6801 ?beds . }
          OPTIONAL { ?item wdt:P1329 ?phone . }
        """
        select_extra = "?beds ?phone"
    elif segment == "Corporate Office / IT Park":
        type_filter = """
          VALUES ?type { wd:Q11748378 wd:Q1054444 wd:Q4830453 }
          ?item wdt:P31 ?type .
          FILTER(
            ?type IN (wd:Q11748378, wd:Q1054444) ||
            CONTAINS(LCASE(STR(?itemLabel)), "tech") ||
            CONTAINS(LCASE(STR(?itemLabel)), "park") ||
            CONTAINS(LCASE(STR(?itemLabel)), "infotech") ||
            CONTAINS(LCASE(STR(?itemLabel)), "software") ||
            CONTAINS(LCASE(STR(?itemLabel)), "campus")
          )
        """
        extra = """
          OPTIONAL { ?item wdt:P1128 ?employees . }
          OPTIONAL { ?item wdt:P1329 ?phone . }
        """
        select_extra = "?employees ?phone"
    else:
        return None

    return f"""
SELECT DISTINCT ?item ?itemLabel ?website ?street ?postal ?phone {select_extra.replace('?phone', '')} WHERE {{
  ?item wdt:P131* wd:{city_qid} .
  {type_filter}
  OPTIONAL {{ ?item wdt:P856 ?website . }}
  OPTIONAL {{ ?item wdt:P6375 ?street . }}
  OPTIONAL {{ ?item wdt:P281 ?postal . }}
  {extra}
  SERVICE wikibase:label {{ bd:serviceParam wikibase:language "en". }}
  FILTER(BOUND(?website))
}}
LIMIT {limit * 3}
"""


def _query_wikidata_segment(segment: str, city: str, city_qid: str, limit: int) -> list[dict[str, Any]]:
    query = _wikidata_sparql_query(segment, city_qid, limit)
    if not query:
        return []
    resp = requests.get(
        WIKIDATA_SPARQL_URL,
        params={"query": query, "format": "json"},
        headers={"User-Agent": USER_AGENT, "Accept": "application/sparql-results+json"},
        timeout=30,
    )
    resp.raise_for_status()
    bindings = resp.json().get("results", {}).get("bindings", [])
    records: list[dict[str, Any]] = []
    seen: set[str] = set()

    for row in bindings:
        item_uri = row.get("item", {}).get("value", "")
        qid = item_uri.rsplit("/", 1)[-1]
        name = row.get("itemLabel", {}).get("value", "").strip()
        if not name or name.startswith("Q") and name[1:].isdigit():
            continue
        key = " ".join(name.lower().split())
        if key in seen:
            continue
        seen.add(key)

        website = row.get("website", {}).get("value", "").strip()
        street = row.get("street", {}).get("value", "").strip()
        postal = row.get("postal", {}).get("value", "").strip()
        addr_parts = [p for p in [street, city, postal] if p]
        address = ", ".join(addr_parts) if street else "Not available"

        osm_size = "Not available"
        if row.get("beds", {}).get("value"):
            osm_size = f"{row['beds']['value']} beds"
        elif row.get("students", {}).get("value"):
            osm_size = f"{row['students']['value']} students"
        elif row.get("employees", {}).get("value"):
            osm_size = f"{row['employees']['value']} employees"

        records.append(
            {
                "name": name,
                "segment": segment,
                "city": city,
                "address": address,
                "phone": row.get("phone", {}).get("value", "").strip(),
                "email": "",
                "website": website,
                "osm_size": osm_size,
                "opening_hours": "",
                "emergency": "",
                "operator": "",
                "wikidata": qid,
                "wikipedia": "",
                "lat": None,
                "lon": None,
                "osm_type": "wikidata",
                "osm_id": qid,
                "source_url": f"https://www.wikidata.org/wiki/{qid}",
                "osm_tags_count": 0,
            }
        )
    return records


def _overpass_query_for_segment(segment: str, bbox: tuple[float, float, float, float], limit: int) -> str:
    s, w, n, e = bbox
    box = f"{s},{w},{n},{e}"
    cap = max(limit * 4, 80)
    if segment == "College / University":
        return f"""
[out:json][timeout:35];
(
  node["amenity"="university"]["name"]({box});
  way["amenity"="university"]["name"]({box});
  node["amenity"="college"]["name"]["website"]({box});
  way["amenity"="college"]["name"]["website"]({box});
);
out center tags {cap};
"""
    if segment == "Hospital":
        return f"""
[out:json][timeout:35];
(
  node["amenity"="hospital"]["name"]["website"]({box});
  way["amenity"="hospital"]["name"]["website"]({box});
  node["amenity"="hospital"]["name"]["phone"]({box});
  way["amenity"="hospital"]["name"]["phone"]({box});
);
out center tags {cap};
"""
    if segment == "Corporate Office / IT Park":
        return f"""
[out:json][timeout:35];
(
  way["landuse"="commercial"]["name"~"Tech Park|IT Park|Business Park|Embassy|Bagmane|RMZ|Manyata|Prestige|Ecospace|Global Village|ITPL",i]({box});
  node["office"="it"]["name"]({box});
  way["office"="it"]["name"]({box});
);
out center tags {cap};
"""
    if segment == "Hostel / Coaching Centre":
        return f"""
[out:json][timeout:35];
(
  node["tourism"="hostel"]["name"]({box});
  way["tourism"="hostel"]["name"]({box});
  node["amenity"="prep_school"]["name"]({box});
  node["office"="educational_institution"]["name"]({box});
  way["building"="dormitory"]["name"]({box});
);
out center tags {cap};
"""
    raise ValueError(f"Unknown segment: {segment}")


def _post_overpass(query: str) -> dict[str, Any]:
    last_error: Optional[Exception] = None
    for endpoint in OVERPASS_ENDPOINTS:
        try:
            resp = requests.post(
                endpoint,
                data={"data": query},
                headers={"User-Agent": USER_AGENT},
                timeout=40,
            )
            if resp.status_code == 200:
                return resp.json()
            last_error = RuntimeError(f"Overpass HTTP {resp.status_code} from {endpoint}")
        except requests.RequestException as exc:
            last_error = exc
        time.sleep(1.5)
    raise RuntimeError(f"All Overpass endpoints failed: {last_error}")


def _format_osm_address(tags: dict[str, str], city: str) -> str:
    parts = [
        tags.get("addr:housenumber"),
        tags.get("addr:street"),
        tags.get("addr:suburb") or tags.get("addr:neighbourhood") or tags.get("addr:locality"),
        tags.get("addr:district"),
        tags.get("addr:city") or city,
        tags.get("addr:postcode"),
    ]
    cleaned = []
    seen = set()
    for part in parts:
        if not part:
            continue
        p = str(part).strip()
        if p and p.lower() not in seen:
            cleaned.append(p)
            seen.add(p.lower())
    if cleaned and len(cleaned) >= 2:
        return ", ".join(cleaned)
    full = tags.get("addr:full")
    return full.strip() if full else "Not available"


def _extract_osm_size(tags: dict[str, str]) -> str:
    if tags.get("beds"):
        return f"{tags['beds']} beds"
    if tags.get("capacity:beds"):
        return f"{tags['capacity:beds']} beds"
    if tags.get("students"):
        return f"{tags['students']} students"
    if tags.get("capacity"):
        return f"{tags['capacity']} capacity"
    return "Not available"


def _first_tag(tags: dict[str, str], *keys: str) -> str:
    for key in keys:
        val = tags.get(key)
        if val and str(val).strip():
            return str(val).strip()
    return ""


def _query_osm_segment(segment: str, city: str, bbox: tuple[float, float, float, float], limit: int) -> list[dict[str, Any]]:
    query = _overpass_query_for_segment(segment, bbox, limit)
    data = _post_overpass(query)
    elements = data.get("elements", [])
    records: list[dict[str, Any]] = []
    seen_names: set[str] = set()

    for el in elements:
        tags = el.get("tags") or {}
        name = (tags.get("name") or "").strip()
        if not name or not _is_good_candidate(name, segment):
            continue
        name_key = " ".join(name.lower().split())
        if name_key in seen_names:
            continue
        seen_names.add(name_key)

        osm_type = el.get("type", "node")
        osm_id = el.get("id")
        center = el.get("center") or {}
        lat = el.get("lat") if el.get("lat") is not None else center.get("lat")
        lon = el.get("lon") if el.get("lon") is not None else center.get("lon")

        website = _first_tag(tags, "website", "contact:website", "url")
        if website and not website.startswith(("http://", "https://")):
            website = f"https://{website}"

        records.append(
            {
                "name": name,
                "segment": segment,
                "city": city,
                "address": _format_osm_address(tags, city),
                "phone": _first_tag(tags, "phone", "contact:phone", "contact:mobile"),
                "email": _first_tag(tags, "email", "contact:email"),
                "website": website,
                "osm_size": _extract_osm_size(tags),
                "opening_hours": _first_tag(tags, "opening_hours"),
                "emergency": _first_tag(tags, "emergency"),
                "operator": _first_tag(tags, "operator"),
                "wikidata": _first_tag(tags, "wikidata"),
                "wikipedia": _first_tag(tags, "wikipedia"),
                "lat": lat,
                "lon": lon,
                "osm_type": osm_type,
                "osm_id": osm_id,
                "source_url": f"https://www.openstreetmap.org/{osm_type}/{osm_id}",
                "osm_tags_count": len(tags),
            }
        )
    return records


def _completeness_priority(record: dict[str, Any]) -> tuple[int, int, int, int]:
    """Rank candidates so we enrich the richest real institutions first."""
    has_website = 1 if record.get("website") else 0
    has_phone = 1 if record.get("phone") else 0
    has_email = 1 if record.get("email") else 0
    has_extra = 1 if (record.get("osm_size") != "Not available" or record.get("wikidata") or record.get("wikipedia")) else 0
    has_addr = 1 if record.get("address") != "Not available" else 0
    return (has_website * 2 + has_email, has_phone + has_extra, has_addr, len(record.get("name", "")))


def _is_good_candidate(name: str, segment: str) -> bool:
    low = name.strip().lower()
    if len(low) < 4:
        return False
    noise_terms = {
        "College / University": [
            "techvillage",
            "tech village",
            "tech park",
            "foundation",
            "internet and society",
        ],
        "Hospital": [
            "dental",
            "pharma",
            "diagnostics center",
            "diagnostic center",
            "diagnostic centre",
            "therapy centre",
            "therapy center",
        ],
        "Corporate Office / IT Park": [
            "atm",
            "clinic",
            "xerox",
            "bakery",
            "salon",
            "medical shop",
            "institute of gaming",
        ],
        "Hostel / Coaching Centre": [
            "high school",
            "public school",
            "primary school",
            "pg for",
            "boys pg",
            "ladies pg",
        ],
    }
    for term in noise_terms.get(segment, []):
        if term in low:
            return False
    return True


def _merge_candidates(osm_recs: list[dict[str, Any]], wd_recs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Merge Overpass and Wikidata records by normalized name, preserving the richest fields."""
    by_name: dict[str, dict[str, Any]] = {}
    for rec in osm_recs:
        key = " ".join(rec["name"].lower().split())
        by_name[key] = dict(rec)

    for wd in wd_recs:
        key = " ".join(wd["name"].lower().split())
        if key in by_name:
            target = by_name[key]
            if not target.get("website") and wd.get("website"):
                target["website"] = wd["website"]
            if not target.get("phone") and wd.get("phone"):
                target["phone"] = wd["phone"]
            if target.get("address") == "Not available" and wd.get("address") != "Not available":
                target["address"] = wd["address"]
            if target.get("osm_size") == "Not available" and wd.get("osm_size") != "Not available":
                target["osm_size"] = wd["osm_size"]
            if not target.get("wikidata") and wd.get("wikidata"):
                target["wikidata"] = wd["wikidata"]
        else:
            by_name[key] = dict(wd)

    return list(by_name.values())


def discover_institutions(
    city: str,
    segment_targets: Optional[dict[str, int]] = None,
    use_cache: bool = True,
) -> list[dict[str, Any]]:
    """Discover institutions in `city` via OpenStreetMap Overpass + Wikidata SPARQL."""
    targets = segment_targets or SEGMENT_TARGETS
    cache_path = RAW_DIR / f"osm_seed_{city.lower().replace(' ', '_')}.json"
    RAW_DIR.mkdir(parents=True, exist_ok=True)

    if use_cache and cache_path.exists():
        print(f"[discover] Loading cached seed from {cache_path}")
        return json.loads(cache_path.read_text(encoding="utf-8"))

    bbox = resolve_city_bbox(city)
    city_qid = _resolve_city_qid(city)
    print(f"[discover] City={city} | bbox={bbox} | wikidata_qid={city_qid}")

    all_records: list[dict[str, Any]] = []
    for segment, limit in targets.items():
        osm_recs: list[dict[str, Any]] = []
        wd_recs: list[dict[str, Any]] = []

        # 1. Try OpenStreetMap Overpass API
        try:
            print(f"[discover] Querying Overpass for '{segment}' (target {limit})...")
            osm_recs = _query_osm_segment(segment, city, bbox, limit)
            print(f"[discover]   Overpass returned {len(osm_recs)} candidates")
        except Exception as exc:
            print(f"[discover]   Overpass unavailable ({exc}); relying on Wikidata fallback")

        # 2. Try Wikidata SPARQL API (complementary official API with website P856 & sizes)
        if city_qid and segment != "Hostel / Coaching Centre":
            try:
                print(f"[discover] Querying Wikidata SPARQL for '{segment}'...")
                wd_recs = _query_wikidata_segment(segment, city, city_qid, limit)
                print(f"[discover]   Wikidata returned {len(wd_recs)} candidates")
            except Exception as exc:
                print(f"[discover]   Wikidata unavailable ({exc})")

        merged = _merge_candidates(osm_recs, wd_recs)
        merged.sort(key=_completeness_priority, reverse=True)
        selected = merged[:limit]
        print(
            f"[discover]   Selected top {len(selected)} for '{segment}' "
            f"({sum(1 for r in selected if r['website'])} with website, "
            f"{sum(1 for r in selected if r['phone'])} with phone)"
        )
        all_records.extend(selected)
        time.sleep(1.0)

    cache_path.write_text(json.dumps(all_records, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"[discover] Saved {len(all_records)} seed records to {cache_path}")
    return all_records

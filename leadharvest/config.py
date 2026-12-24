"""Configuration, city presets, rate limits, and scoring weights."""

from dataclasses import dataclass
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
RAW_DIR = DATA_DIR / "raw"
LOGS_DIR = BASE_DIR / "logs"
CACHE_DIR = BASE_DIR / "cache" / "http"
DOCS_DIR = BASE_DIR / "docs"
OUTREACH_DIR = BASE_DIR / "outreach"

# Transparent, polite crawler identity
USER_AGENT = (
    "LeadHarvestBot/1.0 "
    "(+https://github.com/leadharvest-demo; B2B research assessment; rate-limited)"
)

# Rate limiting & safety limits
DOMAIN_MIN_INTERVAL_SEC = 1.5
REQUEST_TIMEOUT_SEC = 15
MAX_HTML_BYTES = 2 * 1024 * 1024  # 2 MB safety cap
MAX_EXTRA_PAGES_PER_SITE = 3
MAX_RETRIES = 2

# Default target per segment (buffers above 50 total, >=15 colleges, >=15 hospitals)
SEGMENT_TARGETS = {
    "College / University": 28,
    "Hospital": 28,
    "Corporate Office / IT Park": 16,
    "Hostel / Coaching Centre": 12,
}

# Overpass API mirrors (public, open, free, no API key required)
OVERPASS_ENDPOINTS = [
    "https://overpass-api.de/api/interpreter",
    "https://lz4.overpass-api.de/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
]

WIKIDATA_SPARQL_URL = "https://query.wikidata.org/sparql"

NOMINATIM_URL = "https://nominatim.openstreetmap.org/search"

# Preset bounding boxes (south, west, north, east) for fast demo runs.
# Any unlisted city falls back cleanly to Nominatim geocoding.
CITY_BBOX_PRESETS = {
    "Bengaluru": (12.8600, 77.4900, 13.0900, 77.7400),
    "Hyderabad": (17.2800, 78.3200, 17.5000, 78.5500),
    "Pune": (18.4500, 73.7800, 18.6000, 73.9500),
    "Mumbai": (18.9000, 72.8000, 19.2200, 72.9700),
    "Chennai": (12.9500, 80.1700, 13.1500, 80.3000),
    "Jaipur": (26.8200, 75.7200, 26.9800, 75.8800),
    "Delhi": (28.4800, 76.9500, 28.8000, 77.3000),
}

# Wikidata city Q-IDs for resilient secondary/primary discovery
CITY_WIKIDATA_IDS = {
    "Bengaluru": "Q1355",
    "Hyderabad": "Q1361",
    "Pune": "Q1538",
    "Mumbai": "Q1156",
    "Chennai": "Q1352",
    "Jaipur": "Q66485",
    "Delhi": "Q1353",
}

DEFAULT_CITY = "Bengaluru"

# Recommended outreach contact role by segment (stored separately from verified role)
RECOMMENDED_TARGET_ROLES = {
    "College / University": "Registrar / Administrative Officer",
    "Hospital": "Facility Manager / Purchase Officer",
    "Corporate Office / IT Park": "Facility Manager / Workplace Admin",
    "Hostel / Coaching Centre": "Warden / Administrative Officer",
}

# Practical suggested machine locations by segment
SUGGESTED_LOCATIONS = {
    "College / University": "Central Library Lobby / Main Academic Block Corridor",
    "Hospital": "OPD Waiting Area / Emergency Wing Visitor Lobby",
    "Corporate Office / IT Park": "Main Reception Lobby / Floor Pantry Zone",
    "Hostel / Coaching Centre": "Ground Floor Common Room / Entrance Lobby",
}

# Final CSV/Excel column order
FINAL_COLUMNS = [
    "Institution Name",
    "Segment",
    "Address",
    "City",
    "Phone",
    "Official Email",
    "Contact Role",
    "Recommended Target Role",
    "Approx. Size",
    "Suggested Machine Location",
    "Priority Score",
    "Priority",
    "Priority Reason",
    "Website",
    "Email Validation",
    "Completeness (%)",
    "Data Quality Flag",
    "Source URL",
    "Secondary Source URL",
    "Date Collected",
]


@dataclass(frozen=True)
class ScoringRules:
    """Transparent weights for vending machine buyer qualification (0-100)."""

    max_segment_points: int = 25
    max_size_points: int = 25
    max_hours_points: int = 20
    max_campus_context_points: int = 15
    max_contactability_points: int = 15
    high_threshold: int = 68
    medium_threshold: int = 50


SCORING_RULES = ScoringRules()


def ensure_dirs() -> None:
    """Create required output directories if they do not exist."""
    for directory in (DATA_DIR, RAW_DIR, LOGS_DIR, CACHE_DIR, DOCS_DIR, OUTREACH_DIR):
        directory.mkdir(parents=True, exist_ok=True)

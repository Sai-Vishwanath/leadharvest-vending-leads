# LeadHarvest — B2B Vending Machine Sales Lead Pipeline

**Live Interactive Dashboard:** https://sai-vishwanath.github.io/leadharvest-vending-leads/  
**Repository:** https://github.com/Sai-Vishwanath/leadharvest-vending-leads  
**Chosen Scenario:** **Scenario B — Vending Machine Sales Lead Generation**  
**Default City:** **Bengaluru** *(no specific city was assigned; Bengaluru was selected for its high density of accredited hospitals, colleges, IT parks, and student hubs — the CLI also supports preset metros and other Indian cities via `--city <name>`)*  
**Track:** Software Developer / SaaS Intern Ready (reproducible Python CLI + unit tests + interactive web dashboard)

---

## Executive Snapshot (Verified Run — 24 Dec 2026)

| Metric | Result | Assignment Requirement |
|---|---:|---|
| **Total Unique Leads** | **73** | ≥ 50 |
| **Colleges / Universities** | **23** | ≥ 15 |
| **Hospitals** | **23** | ≥ 15 |
| **Corporate Offices / IT Parks** | **16** | ≥ 3 segments total (we cover **4**) |
| **Hostels / Coaching Centres** | **11** | — |
| **Duplicates Removed** | **3** | Deduplicated dataset |
| **Leads with `+91` Phone** | **54 (74.0%)** | Normalized to `+91` |
| **Leads with Official Email** | **44 (60.3%)** | Public institutional emails only |
| **DNS MX-Verified Emails *(Bonus)*** | **40** | Live mail-server check via `dnspython` |
| **Average Completeness** | **72.5%** | Unknowns explicitly marked `"Not available"` |
| **Cross-Source Verification Checks** | **25** | ≥ 10 |
| **`robots.txt` Checks Audited** | **157** *(2 domains skipped on 403)* | Respect `robots.txt` & rate limit |
| **Priority Breakdown** | **High: 23 · Medium: 34 · Low: 16** | Transparent rule-based scoring |

---

## Deliverables Map

| # | Deliverable | Path |
|---|---|---|
| 1 | Source code & CLI | [run_pipeline.py](run_pipeline.py) & [leadharvest/](leadharvest/) |
| 2 | Lead dataset (CSV & styled Excel) | [data/leads.csv](data/leads.csv) · [data/leads.xlsx](data/leads.xlsx) *(5 tabs)* |
| 3 | Verification log (25 checks) | [data/verification_log.csv](data/verification_log.csv) |
| 4 | Outreach drafts (College + Hospital) | [outreach/outreach_drafts.md](outreach/outreach_drafts.md) |
| 5 | Interactive Web Dashboard *(Bonus)* | [docs/index.html](docs/index.html) *(offline-ready & GitHub Pages ready)* |
| 6 | Compliance audit log | [logs/robots_audit.csv](logs/robots_audit.csv) |
| 7 | Unit tests | [tests/test_pipeline.py](tests/test_pipeline.py) |

---

## Architecture & Pipeline Flow

```mermaid
flowchart LR
    A["1. Discover\nOSM Overpass API\n+ Wikidata SPARQL"] --> B["2. Polite Enrich\nOfficial Websites\nrobots.txt + 1.5s limit"]
    B --> C["3. Clean & Validate\n+91 Phone, Dedup,\nDNS MX Check"]
    C --> D["4. Qualify & Score\n0-100 Score\nHigh / Medium / Low"]
    D --> E["5. Verify & Export\nLog, CSV, Excel,\nWeb Dashboard"]
```

### Why This Stack? (Engineering & Tooling Rationale)
- **Python 3 + standard libraries (`requests`, `beautifulsoup4`, `openpyxl`, `dnspython`, `urllib.robotparser`):** Lightweight, readable, fast to run live during a 5-minute demo, zero paid API keys, zero brittle browser automation.
- **Dual-source public discovery (`discover.py`):** Combines **OpenStreetMap Overpass API** and **Wikidata SPARQL API** (both official, free, open, CAPTCHA-free APIs). When public Overpass mirrors briefly return `HTTP 504`, Wikidata ensures resilient discovery and provides permanent entity IDs (`Q...`) for cross-source verification.
- **Disk caching (`cache/http/`) + incremental safety:** Re-running the pipeline replays cached pages instantly without re-hitting institutional websites, making live demos reliable and polite.
- **Zero-CDN interactive dashboard (`docs/index.html`):** Pure HTML/CSS/JS with embedded JSON — opens straight from disk *with zero internet*, and can be served live via **GitHub Pages** (`Settings → Pages → Deploy from branch: main → /docs`) in two clicks.
- **Unit-tested core logic (`tests/test_pipeline.py`):** Covers Indian mobile vs. STD landline formatting (including Bengaluru `080-2xxx/4xxx/6xxx` vs. `8050xxxxxx` mobiles!), URL tracking-parameter stripping, domain/fuzzy-name deduplication, priority scoring, and strict completeness calculation.

---

## Setup & Run Instructions

```bash
# 1. Clone and enter the repository
git clone https://github.com/Sai-Vishwanath/leadharvest-vending-leads.git
cd leadharvest-vending-leads

# 2. Create and activate a virtual environment
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run unit tests (instant, offline)
python -m unittest discover -s tests -v

# 5. Run the pipeline (uses cached Bengaluru data by default — fast demo!)
python run_pipeline.py --city Bengaluru --use-cache --verify-limit 25
```

### Useful CLI Flags
| Flag | Purpose |
|---|---|
| `--city "Pune"` | Run the exact same pipeline for any Indian city (presets + Nominatim geocoding) |
| `--fresh` | Ignore local caches and fetch fresh public data |
| `--skip-enrich` | Re-run cleaning, MX validation, scoring, verification, and exports from cached JSON |
| `--no-dns` | Run completely offline without DNS MX lookups |
| `--verify-limit 30` | Cap the number of cross-source verification entries (default `25`, requirement `≥ 10`) |

### City Coverage & Known Trade-Offs
- **7 preset metro cities (best dual-source coverage):** `Bengaluru`, `Hyderabad`, `Pune`, `Mumbai`, `Chennai`, `Jaipur`, and `Delhi` ship with curated bounding boxes **and** Wikidata Q-IDs, so discovery combines **OpenStreetMap Overpass API + Wikidata SPARQL** for stronger fallback resilience and website coverage. *(The committed snapshot is **Bengaluru**, and GitHub Pages serves this static snapshot — browsers cannot run Python scraping or DNS MX lookups without a backend.)*
- **Other / smaller Indian cities (e.g., Udaipur, Noida):** Supported via dynamic Nominatim geocoding + Overpass API (`--city "Noida" --fresh`), **but** smaller Tier-2/Tier-3 cities often have sparser `website`/`phone` tags on OpenStreetMap and do not currently have preset Wikidata Q-IDs, so they may yield fewer enriched contacts and require more manual follow-up.
- **Note on multi-city runs:** Running `--city <other>` writes to the default `data/` and `docs/` paths, so back up Bengaluru's outputs before running another city locally.

---

## Priority Scoring Rubric (0–100 Points)

Defined in [leadharvest/config.py](leadharvest/config.py) and implemented in [leadharvest/score.py](leadharvest/score.py). **Every lead stores its exact `Priority Reason` breakdown.** Unknown fields are marked `"Not available"` and never guessed.

| Factor | Max Pts | Rule |
|---|---:|---|
| **Segment footfall baseline** | **25** | Hospital `25`, College/University `23`, Corporate/IT Park `22`, Hostel/Coaching `18` |
| **Institution size** | **25** | Only explicitly stated counts (beds, students, staff, rooms) from OSM/official site; unknown receives neutral baseline **`8`** (flagged honestly) |
| **Extended / 24×7 hours** | **20** | Explicit `24x7` cues (`20`), emergency/night ops (`18`), hostel/after-hours (`15`), corporate shift (`12`), standard (`8`) |
| **Campus / canteen context** | **15** | Canteen/cafeteria (`+7`), hostel (`+5`), campus/library/OPD (`+5`), capped at `15`; general site (`4`) |
| **Contactability** | **15** | MX-verified email (`+8`) or syntax-valid email (`+6`), valid `+91` phone (`+5`), published on-site contact role (`+2`) |

**Thresholds:**
- **High:** Score ≥ **68** *(23 leads)*
- **Medium:** Score **50–67** *(34 leads)*
- **Low:** Score < **50** *(16 leads — typically missing phone, email, and published size; flagged for manual lookup)*

> Note on roles: `Contact Role` strictly records roles **found verbatim on the institution's public website** (or `"Not available"`). `Recommended Target Role` is kept in a separate column so verified facts are never mixed with assumptions.

---

## Ethics, Compliance & Ground-Rules Checklist

- **Public data only:** Zero login-gated, paywalled, or CAPTCHA-bypassed sources (no JustDial, Zomato, Sulekha, IndiaMART, or Google Maps scraping).
- **No automated LinkedIn scraping:** Zero LinkedIn code or requests.
- **`robots.txt` respected & audited:** `RobotsChecker` checks `/robots.txt` before every website crawl and records every decision in [logs/robots_audit.csv](logs/robots_audit.csv). During the Bengaluru run (**157 checks**), two domains returned `HTTP 403` on `/robots.txt` (`iimb.ac.in` and `questforsuccess.in`) and were **conservatively skipped**.
- **Rate-limited requests:** Enforced minimum `1.5s` gap per domain + transparent `User-Agent` + retry with backoff on `429`/`503`.
- **Business/official contacts only:** No personal data of students, patients, or individual staff.
- **No spamming:** Outreach drafts in [outreach/outreach_drafts.md](outreach/outreach_drafts.md) are drafts only and were **not sent**.

---

## Data Quality Notes & Honest Caveats
1. **Shared government PDF URLs:** Four distinct hospitals on OSM linked to the same Karnataka government PDF (`dpal.kar.nic.in/.../Recognised Hospitals.pdf`). We excluded `.pdf` links and `dpal.kar.nic.in` from domain deduplication so distinct hospitals were preserved rather than falsely merged.
2. **Stale/redirected domains:** During spot-checking, `citech.in` (listed on OSM for *Cambridge Institute of Technology*) redirected to an unrelated domain (`youcool2u.com`), causing an expected `Invalid (Domain Not Found)` MX check on the email — flagged transparently in `Email Validation` for manual follow-up rather than hidden.
3. **Seed noise filtering:** Manual pre-crawl review removed 8 misclassified OSM/Wikidata records (NGO, think tank, dental clinic, pharmacy, diagnostic/therapy centres, gaming institute, high school) and re-segmented *Embassy TechVillage, Bengaluru* from College to `Corporate Office / IT Park`. Those exclusion rules now live inside `_is_good_candidate()` in [discover.py](leadharvest/discover.py).
4. **Published size scarcity:** Only `7/73` institutions explicitly published headcount/bed numbers on their homepage/contact pages or OSM tags; the other `66/73` are honestly marked `"Not available"` per the brief's no-guessing rule.
5. **Cross-source verification summary (`25` checks):** `13 Match`, `7 Mismatch (Site Updated)`, `3 Verified (MX Live)`, `1 Verified Existence`, `1 Verified Active`. Self-comparisons (Wikidata vs. Wikidata) are explicitly blocked in [verify.py](leadharvest/verify.py).

---

## Interactive Web Dashboard (Bonus)

**Live URL:** https://sai-vishwanath.github.io/leadharvest-vending-leads/ *(or open [docs/index.html](docs/index.html) directly from disk — zero server or build step needed).*

Features:
- Compact anchored header with brand mark, **Light / Graphite Dark theme toggle** (`localStorage` persisted), and primary **Export CSV** action
- High-contrast light surfaces and borders calibrated to stay legible across bright/vivid displays (`#e9eef3` canvas, `#ffffff` cards, `#c4cdd5` borders)
- Flat summary bar + dual stacked distribution strips (**Segment mix** & **Priority tiers**) keeping the prospect table immediately above the fold
- Instant search (**`/`** shortcut), segment/priority filters, **`MX verified`** / **`Has size`** quick chips, and **removable active filter pills**
- Sortable columns, inline **Copy** buttons on `+91` phones & emails, and a **right-hand slide-over inspector drawer** with `↑`/`↓` (`J`/`K`) keyboard triage, scoring breakdown, and clickable provenance links
- Dedicated **Verification Log** tab with severity-colored outcomes (`Match`, `Mismatch (Site Updated)`, `Verified (MX Live)`)
- One-click UTF-8 BOM **Export CSV** (exports the currently filtered view)

---

## AI Usage Note

In accordance with Section 5 (AI policy), AI assistance (**Google Antigravity / Gemini**) was used during this project for:
- Structuring the modular Python architecture (`leadharvest/`), `argparse` CLI, and unit tests.
- Writing the boilerplate for the HTML/CSS/JS dashboard (`docs/index.html`), Excel styling (`openpyxl`), and initial README/outreach draft outlines.
- Reviewing data-quality audit output to catch edge cases (e.g., Bengaluru `080` landline vs. `8050` mobile formatting, shared `dpal.kar.nic.in` PDF deduplication bug, staging `@test.` emails, and Wikidata self-comparison checks).

All live data collection ran against public APIs/websites from the local environment with `robots.txt` enforcement, outputs were verified directly against `data/leads.csv`, `data/verification_log.csv`, and `logs/robots_audit.csv`, and the author owns and can explain every line of code in the live demo.

---

## 5-Minute Live Demo Plan (28 December)

1. **0:00 – 0:45 | Problem & Approach:** Scenario B (vending machines), Bengaluru choice + `--city` generality, why Overpass + Wikidata + official sites beats fragile scraping.
2. **0:45 – 1:45 | Live Run & Tests:** Run `python -m unittest discover -s tests -v` (7/7 pass in <10ms), then `python run_pipeline.py --city Bengaluru --skip-enrich` (fast end-to-end demo producing CSV, Excel, verification log, and dashboard).
3. **1:45 – 3:00 | Dashboard & Data Quality:** Open `docs/index.html`, filter to `High` priority Hospitals/Colleges, click a lead (e.g., *KNS Institute of Technology* or *Ayurvaid Hospital*) to show the transparent `Priority Reason`, MX badge, `+91` phone, and clickable sources.
4. **3:00 – 4:00 | Ethics, Verification & Gotchas Caught:** Show `logs/robots_audit.csv` (highlighting `iimb.ac.in` skipped on 403), `data/verification_log.csv` (25 checks), and briefly mention the shared PDF dedup bug & `080` landline test catch.
5. **4:00 – 5:00 | Outreach & Q&A:** Walk through the two tailored drafts in `outreach/outreach_drafts.md` and take questions.

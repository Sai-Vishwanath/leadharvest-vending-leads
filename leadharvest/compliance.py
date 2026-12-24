"""Compliance helpers: robots.txt auditing, per-domain rate limiting, and disk caching."""

from __future__ import annotations

import csv
import hashlib
import json
import threading
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional
from urllib.parse import urlparse
from urllib.robotparser import RobotFileParser

import requests

from leadharvest.config import (
    CACHE_DIR,
    DOMAIN_MIN_INTERVAL_SEC,
    LOGS_DIR,
    MAX_HTML_BYTES,
    MAX_RETRIES,
    REQUEST_TIMEOUT_SEC,
    USER_AGENT,
)


def _utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _origin(url: str) -> str:
    parsed = urlparse(url)
    return f"{parsed.scheme}://{parsed.netloc}".lower()


class RateLimiter:
    """Enforces a polite minimum interval between consecutive requests to the same domain."""

    def __init__(self, min_interval: float = DOMAIN_MIN_INTERVAL_SEC) -> None:
        self.min_interval = min_interval
        self._last_hit: dict[str, float] = {}
        self._lock = threading.Lock()

    def wait(self, url: str) -> None:
        domain = urlparse(url).netloc.lower()
        with self._lock:
            now = time.monotonic()
            last = self._last_hit.get(domain, 0.0)
            wait_for = self.min_interval - (now - last)
            if wait_for > 0:
                time.sleep(wait_for)
            self._last_hit[domain] = time.monotonic()


class RobotsChecker:
    """Checks robots.txt per domain and writes an auditable CSV log."""

    def __init__(
        self,
        session: requests.Session,
        audit_path: Path = LOGS_DIR / "robots_audit.csv",
        user_agent: str = USER_AGENT,
    ) -> None:
        self.session = session
        self.audit_path = audit_path
        self.user_agent = user_agent
        self._parsers: dict[str, tuple[Optional[RobotFileParser], str]] = {}
        self._logged_targets: set[str] = set()
        self.audit_path.parent.mkdir(parents=True, exist_ok=True)
        if not self.audit_path.exists():
            with self.audit_path.open("w", newline="", encoding="utf-8") as fh:
                writer = csv.writer(fh)
                writer.writerow(
                    ["timestamp", "origin", "robots_url", "target_url", "allowed", "note"]
                )

    def _load_parser(self, origin: str) -> tuple[Optional[RobotFileParser], str]:
        if origin in self._parsers:
            return self._parsers[origin]

        robots_url = f"{origin}/robots.txt"
        parser = RobotFileParser()
        parser.set_url(robots_url)
        try:
            resp = self.session.get(
                robots_url,
                timeout=8,
                allow_redirects=True,
                headers={"User-Agent": self.user_agent},
            )
            if resp.status_code == 200 and resp.text:
                # Some servers return HTML soft-404s for /robots.txt
                snippet = resp.text[:200].lower()
                if "<html" in snippet or "<!doctype" in snippet:
                    result = (None, "Soft-404 HTML returned for robots.txt; default allow")
                else:
                    parser.parse(resp.text.splitlines())
                    result = (parser, "Parsed robots.txt (HTTP 200)")
            elif resp.status_code in (404, 410):
                result = (None, f"No robots.txt (HTTP {resp.status_code}); default allow")
            elif resp.status_code in (401, 403):
                # Conservative: if robots.txt itself is forbidden, skip crawling
                result = (None, f"robots.txt HTTP {resp.status_code}; crawl skipped conservatively")
                parser.parse(["User-agent: *", "Disallow: /"])
                result = (parser, f"robots.txt HTTP {resp.status_code}; crawl skipped conservatively")
            else:
                result = (None, f"robots.txt returned HTTP {resp.status_code}; default allow")
        except requests.RequestException as exc:
            result = (None, f"robots.txt unreachable ({type(exc).__name__}); default allow")

        self._parsers[origin] = result
        return result

    def can_fetch(self, url: str) -> bool:
        origin = _origin(url)
        robots_url = f"{origin}/robots.txt"
        parser, note = self._load_parser(origin)
        allowed = True if parser is None else parser.can_fetch(self.user_agent, url)

        if url not in self._logged_targets:
            self._logged_targets.add(url)
            row = [_utc_now(), origin, robots_url, url, str(allowed), note]
            for attempt in range(4):
                try:
                    with self.audit_path.open("a", newline="", encoding="utf-8") as fh:
                        csv.writer(fh).writerow(row)
                    break
                except PermissionError:
                    time.sleep(0.15 * (attempt + 1))
        return allowed


class PoliteFetcher:
    """HTTP fetcher with robots.txt enforcement, rate limiting, retries, and disk cache."""

    def __init__(
        self,
        use_cache: bool = True,
        cache_dir: Path = CACHE_DIR,
        audit_path: Path = LOGS_DIR / "robots_audit.csv",
    ) -> None:
        self.use_cache = use_cache
        self.cache_dir = cache_dir
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.session = requests.Session()
        self.session.headers.update(
            {
                "User-Agent": USER_AGENT,
                "Accept": "text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.8",
                "Accept-Language": "en-IN,en;q=0.9",
            }
        )
        self.limiter = RateLimiter()
        self.robots = RobotsChecker(self.session, audit_path=audit_path)

    def _cache_path(self, url: str) -> Path:
        digest = hashlib.sha256(url.encode("utf-8")).hexdigest()[:24]
        return self.cache_dir / f"{digest}.json"

    def fetch_html(self, url: str, check_robots: bool = True) -> tuple[Optional[str], int, str]:
        """Return (html_text, status_code, final_url). Uses disk cache when enabled."""
        if not url.startswith(("http://", "https://")):
            return None, 0, url

        cache_file = self._cache_path(url)
        if self.use_cache and cache_file.exists():
            try:
                cached = json.loads(cache_file.read_text(encoding="utf-8"))
                return cached.get("text"), int(cached.get("status", 0)), cached.get("final_url", url)
            except (json.JSONDecodeError, OSError):
                pass

        if check_robots and not self.robots.can_fetch(url):
            return None, -1, url  # -1 indicates disallowed by robots.txt

        last_status = 0
        final_url = url
        for attempt in range(MAX_RETRIES + 1):
            self.limiter.wait(url)
            try:
                resp = self.session.get(
                    url,
                    timeout=REQUEST_TIMEOUT_SEC,
                    allow_redirects=True,
                    stream=True,
                )
                last_status = resp.status_code
                final_url = resp.url

                if last_status in (429, 503) and attempt < MAX_RETRIES:
                    retry_after = resp.headers.get("Retry-After")
                    sleep_s = min(int(retry_after), 10) if retry_after and retry_after.isdigit() else 2 * (attempt + 1)
                    resp.close()
                    time.sleep(sleep_s)
                    continue

                content_type = resp.headers.get("Content-Type", "").lower()
                if last_status != 200 or ("text/html" not in content_type and "xhtml" not in content_type):
                    resp.close()
                    self._write_cache(cache_file, None, last_status, final_url)
                    return None, last_status, final_url

                chunks = []
                total = 0
                for chunk in resp.iter_content(chunk_size=16384):
                    total += len(chunk)
                    if total > MAX_HTML_BYTES:
                        break
                    chunks.append(chunk)
                resp.close()
                raw = b"".join(chunks)
                encoding = resp.encoding or "utf-8"
                text = raw.decode(encoding, errors="replace")
                self._write_cache(cache_file, text, last_status, final_url)
                return text, last_status, final_url
            except requests.RequestException:
                if attempt < MAX_RETRIES:
                    time.sleep(1.5 * (attempt + 1))
                    continue
                self._write_cache(cache_file, None, 0, final_url)
                return None, 0, final_url

        return None, last_status, final_url

    def _write_cache(self, path: Path, text: Optional[str], status: int, final_url: str) -> None:
        if not self.use_cache:
            return
        try:
            path.write_text(
                json.dumps({"status": status, "final_url": final_url, "text": text}, ensure_ascii=False),
                encoding="utf-8",
            )
        except OSError:
            pass

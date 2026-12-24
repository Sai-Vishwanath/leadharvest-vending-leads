"""Email syntax and DNS MX validation (bonus quality check)."""

from __future__ import annotations

import re

try:
    import dns.exception
    import dns.resolver

    HAS_DNSPYTHON = True
except ImportError:
    HAS_DNSPYTHON = False

EMAIL_SYNTAX_RE = re.compile(r"^[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,15}$")


class EmailValidator:
    """Validates official business email syntax and caches DNS MX record lookups."""

    def __init__(self, check_dns: bool = True) -> None:
        self.check_dns = check_dns and HAS_DNSPYTHON
        self._mx_cache: dict[str, str] = {}

    def _check_domain_mx(self, domain: str) -> str:
        domain = domain.lower().strip()
        if domain in self._mx_cache:
            return self._mx_cache[domain]

        if not self.check_dns:
            return "Syntax OK (DNS Unchecked)"

        try:
            resolver = dns.resolver.Resolver()
            resolver.lifetime = 4.0
            answers = resolver.resolve(domain, "MX")
            result = "Valid (MX Verified)" if len(answers) > 0 else "Syntax OK (No MX Record)"
        except dns.resolver.NXDOMAIN:
            result = "Invalid (Domain Not Found)"
        except dns.resolver.NoAnswer:
            result = "Syntax OK (No MX Record)"
        except dns.resolver.NoNameservers:
            result = "Syntax OK (DNS Unreachable)"
        except dns.exception.Timeout:
            result = "Syntax OK (DNS Timeout)"
        except Exception:
            result = "Syntax OK (DNS Unchecked)"

        self._mx_cache[domain] = result
        return result

    def validate(self, email: str) -> str:
        if not email or email.strip().lower() in ("", "not available", "none", "n/a"):
            return "Not available"
        cleaned = email.strip().lower()
        if not EMAIL_SYNTAX_RE.match(cleaned):
            return "Invalid Syntax"
        domain = cleaned.split("@", 1)[1]
        return self._check_domain_mx(domain)

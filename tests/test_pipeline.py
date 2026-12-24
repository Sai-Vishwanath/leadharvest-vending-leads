"""Unit tests for core LeadHarvest normalization, deduplication, and scoring logic."""

from __future__ import annotations

import unittest

from leadharvest.normalize import (
    compute_completeness,
    deduplicate_records,
    normalize_phone_india,
    normalize_url,
)
from leadharvest.score import score_lead
from leadharvest.validate import EmailValidator


class TestLeadHarvestCore(unittest.TestCase):
    def test_phone_normalization_mobile(self) -> None:
        self.assertEqual(normalize_phone_india("9845012345"), "+91 98450 12345")
        self.assertEqual(normalize_phone_india("+91-98450-12345"), "+91 98450 12345")
        self.assertEqual(normalize_phone_india("09845012345"), "+91 98450 12345")
        self.assertEqual(normalize_phone_india("91 98450 12345"), "+91 98450 12345")
        self.assertEqual(normalize_phone_india("8050123456"), "+91 80501 23456")

    def test_phone_normalization_landline_and_invalid(self) -> None:
        self.assertEqual(normalize_phone_india("080-26781234"), "+91 80 2678 1234")
        self.assertEqual(normalize_phone_india("+91 80 2678 1234"), "+91 80 2678 1234")
        self.assertEqual(normalize_phone_india("1800 425 1234"), "1800-425-1234")
        self.assertEqual(normalize_phone_india("12345"), "Not available")
        self.assertEqual(normalize_phone_india(""), "Not available")

    def test_url_normalization_strips_tracking(self) -> None:
        self.assertEqual(
            normalize_url("http://example.edu.in/contact/?utm_source=osm&ref=1"),
            "http://example.edu.in/contact?ref=1",
        )
        self.assertEqual(normalize_url("not-a-url"), "Not available")

    def test_deduplication_by_domain_and_name(self) -> None:
        rows = [
            {
                "Institution Name": "ABC Institute of Technology",
                "Segment": "College / University",
                "Website": "https://www.abcit.edu.in",
                "Phone": "+91 80 2222 3333",
                "Official Email": "registrar@abcit.edu.in",
                "Address": "Bengaluru",
                "Approx. Size": "2000 students",
                "Contact Role": "Registrar",
            },
            {
                "Institution Name": "ABC Institute of Technology Bengaluru",
                "Segment": "College / University",
                "Website": "https://abcit.edu.in",
                "Phone": "Not available",
                "Official Email": "Not available",
                "Address": "Not available",
                "Approx. Size": "Not available",
                "Contact Role": "Not available",
            },
            {
                "Institution Name": "City General Hospital",
                "Segment": "Hospital",
                "Website": "https://citygeneral.org",
                "Phone": "+91 80 4444 5555",
                "Official Email": "admin@citygeneral.org",
                "Address": "Bengaluru",
                "Approx. Size": "400 beds",
                "Contact Role": "Facility Manager",
            },
        ]
        kept, removed = deduplicate_records(rows)
        self.assertEqual(len(kept), 2)
        self.assertEqual(removed, 1)

    def test_scoring_and_priority_tiers(self) -> None:
        high_hospital = {
            "Segment": "Hospital",
            "Approx. Size": "500 beds (stated on website)",
            "Official Email": "admin@hospital.org",
            "Email Validation": "Valid (MX Verified)",
            "Phone": "+91 80 4000 5000",
            "Contact Role": "Facility Manager",
            "_context_flags": {"24_7": True, "emergency": True, "canteen": True, "campus": True},
            "_opening_hours": "24/7",
            "_emergency": "yes",
        }
        score_lead(high_hospital)
        self.assertEqual(high_hospital["Priority"], "High")
        self.assertGreaterEqual(high_hospital["Priority Score"], 68)
        self.assertIn("Emergency", high_hospital["Suggested Machine Location"])

    def test_completeness_never_counts_not_available(self) -> None:
        rec = {
            "Institution Name": "Test College",
            "Segment": "College / University",
            "Address": "MG Road, Bengaluru",
            "City": "Bengaluru",
            "Phone": "+91 80 2222 1111",
            "Official Email": "info@test.edu.in",
            "Contact Role": "Not available",
            "Approx. Size": "Not available",
            "Source URL": "https://www.openstreetmap.org/way/123",
        }
        pct, flag = compute_completeness(rec)
        self.assertEqual(pct, 78)
        self.assertEqual(flag, "Good (Size Not Published)")

    def test_email_syntax_validation_offline(self) -> None:
        validator = EmailValidator(check_dns=False)
        self.assertEqual(validator.validate("info@college.edu.in"), "Syntax OK (DNS Unchecked)")
        self.assertEqual(validator.validate("bad-email"), "Invalid Syntax")
        self.assertEqual(validator.validate("Not available"), "Not available")


if __name__ == "__main__":
    unittest.main()

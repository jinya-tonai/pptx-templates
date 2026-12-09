import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))
from deck_spec import (build_sources_workbook, eval_calc, format_point,
                       resolve_deck, validate_deck)


def sample_deck():
    return {
        "mode": "consulting",
        "strict_sources": True,
        "sources": [{"id": "s1", "kind": "user_provided", "name": "資料",
                     "tier": "user", "published": "2026-12-09"}],
        "data_points": [
            {"id": "customers", "label": "顧客数", "value": 100, "unit": "社",
             "source_id": "s1", "excerpt": "顧客は100社", "locator": "A1"},
            {"id": "rate", "label": "導入率", "value": 0.2, "unit": "%",
             "source_id": "s1", "excerpt": "導入率は20%", "locator": "A2"},
            {"id": "adopters", "label": "導入社数", "value": 20, "unit": "社",
             "derived_from": ["customers", "rate"], "formula": "顧客数 × 導入率",
             "calc": "customers * rate", "estimate": True,
             "assumptions": ["導入率は前提値"], "locator": "A1〜A2から計算"},
        ],
        "decision_audit": {
            "constraints": [{"item": "予算", "reflected": True}],
            "alternatives": [{"option": "何もしない", "triage": "drop"}],
            "failure_threshold": {"driver": "導入率", "threshold": "10%未満"},
            "cases": {"base": "20%", "stress": "10%"},
            "gates": [
                {"metric": "利用率", "threshold": "30%", "when": "90日後", "response": "止める"},
                {"metric": "問い合わせ", "threshold": "想定超", "when": "月次", "response": "緩める"},
            ],
        },
        "slides": [{
            "id": "p1", "template": "message_bullets",
            "title": "導入は{{data:adopters}}を見込む",
            "basis": {"head": "根拠", "text": "顧客数と導入率の前提から計算"},
            "bullets": [{"head": "対象は{{data:customers}}", "body": "導入率は{{data:rate}}"}],
        }],
    }


class DeckSpecTest(unittest.TestCase):
    def test_format(self):
        self.assertEqual(format_point({"value": 0.18, "unit": "%"}), "18%")
        self.assertEqual(format_point({"value": 12000, "unit": "社"}), "12,000社")

    def test_calc_with_hyphen_id(self):
        self.assertEqual(eval_calc("a-b * 2", {"a-b": 3}), 6)

    def test_resolve_and_validate(self):
        deck = sample_deck()
        errors, warnings = validate_deck(deck)
        self.assertEqual(errors, [])
        self.assertEqual(warnings, [])
        resolved = resolve_deck(deck)
        self.assertIn("20社", resolved["slides"][0]["title"])
        self.assertEqual(resolved["slides"][0]["source"], "資料")

    def test_calc_mismatch_is_error(self):
        deck = sample_deck()
        deck["data_points"][2]["value"] = 21
        errors, _ = validate_deck(deck)
        self.assertTrue(any("再計算" in e for e in errors))

    def test_ghost_placeholder(self):
        deck = {"slides": [{
            "template": "bar_chart", "status": "ghost", "title": "見込みを示す",
            "takeaway_to_prove": "順位を示す",
            "data_requirements": [{"description": "地域別値"}],
            "categories": ["A"],
            "series": [{"name": "値", "values": [{"placeholder": True, "label": "Aの値"}]}],
        }]}
        errors, _ = validate_deck(deck)
        self.assertEqual(errors, [])
        self.assertEqual(resolve_deck(deck)["slides"][0]["series"][0]["values"], [0])

    def test_sources_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "sources.xlsx")
            build_sources_workbook(sample_deck(), out)
            self.assertTrue(os.path.getsize(out) > 0)


if __name__ == "__main__":
    unittest.main()

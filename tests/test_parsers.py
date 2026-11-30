import json
import requests
import unittest
from datetime import datetime, timezone

from scan_nhtw import parse_boc, parse_norges, parse_sbv, parse_nbc, parse_bol


TODAY = datetime.now(timezone.utc).date().isoformat()


class ParserTests(unittest.TestCase):
    def test_bank_of_canada_selects_latest_per_series_and_drops_stale(self):
        payload = {
            "observations": [
                {"d": "2019-12-31", "FXVNDCAD": {"v": "0.000056"}},
                {"d": TODAY, "FXUSDCAD": {"v": "1.4000"}, "FXJPYCAD": {"v": "0.0090"}},
            ]
        }
        parsed = parse_boc([json.dumps(payload).encode("utf-8")])
        self.assertAlmostEqual(parsed.per_usd["JPY"], 1.4 / 0.009)
        self.assertNotIn("VND", parsed.per_usd)
        self.assertEqual(parsed.as_of, TODAY)

    def test_sbv_parser_accepts_only_published_usd_vnd_reference(self):
        payload = {
            "bank": "sbv",
            "rate_date": TODAY,
            "rates": [
                {"base": "USD", "quote": "VND", "type": "reference", "value": 25350.0, "derived": False},
                {"base": "EUR", "quote": "VND", "type": "reference", "value": 29000.0, "derived": True},
            ],
        }
        parsed = parse_sbv([json.dumps(payload).encode("utf-8")])
        self.assertEqual(parsed.per_usd["VND"], 25350.0)
        self.assertEqual(parsed.as_of, TODAY)

    def test_sbv_parser_rejects_derived_or_non_reference_rate(self):
        payload = {
            "bank": "sbv",
            "rate_date": TODAY,
            "rates": [
                {"base": "USD", "quote": "VND", "type": "indicative", "value": 25350.0, "derived": True},
            ],
        }
        with self.assertRaises(ValueError):
            parse_sbv([json.dumps(payload).encode("utf-8")])


    def test_nbc_parser_accepts_published_reference_usd_khr_pair(self):
        payload = {
            "bank": "nbc", "rate_date": TODAY, "source": "USD", "target": "KHR",
            "rate": 4060, "rate_type": "reference", "derived": False,
        }
        parsed = parse_nbc([json.dumps(payload).encode("utf-8")])
        self.assertEqual(parsed.per_usd["KHR"], 4060)
        self.assertEqual(parsed.as_of, TODAY)

    def test_nbc_parser_rejects_derived_pair(self):
        payload = {
            "bank": "nbc", "rate_date": TODAY, "source": "USD", "target": "KHR",
            "rate": 4060, "rate_type": "reference", "derived": True,
        }
        with self.assertRaises(ValueError):
            parse_nbc([json.dumps(payload).encode("utf-8")])

    def test_bol_parser_accepts_published_buy_usd_lak_pair(self):
        payload = {
            "bank": "bol", "rate_date": TODAY, "source": "USD", "target": "LAK",
            "rate": 22466, "rate_type": "buy", "derived": False,
        }
        parsed = parse_bol([json.dumps(payload).encode("utf-8")])
        self.assertEqual(parsed.per_usd["LAK"], 22466)
        self.assertEqual(parsed.as_of, TODAY)

    def test_norges_sdmx_headers_and_unit_multiplier(self):
        csv_text = (
            "STRUCTURE,STRUCTURE_ID,ACTION,FREQ:Frequency,BASE_CUR:Base Currency,"
            "QUOTE_CUR:Quote Currency,TENOR:Tenor,TIME_PERIOD:Time Period,"
            "OBS_VALUE:Observation Value,DECIMALS:Decimals,CALCULATED:Calculated,"
            "UNIT_MULT:Unit Multiplier,COLLECTION:Collection Indicator\n"
            f"dataflow,NB:EXR,I,B:Business,USD:US dollar,NOK:Norwegian krone,SP:Spot,{TODAY},9.75,4,false,0:Units,C\n"
            f"dataflow,NB:EXR,I,B:Business,JPY:Japanese yen,NOK:Norwegian krone,SP:Spot,{TODAY},6.11,4,false,2:Hundreds,C\n"
        )
        parsed = parse_norges([csv_text.encode("utf-8")])
        self.assertAlmostEqual(parsed.per_usd["JPY"], 9.75 / (6.11 / 100))
        self.assertEqual(parsed.as_of, TODAY)


    def test_rate_matrix_keeps_numeric_rates_and_date_row_without_dtype_conflict(self):
        from scan_nhtw import build_rate_matrix
        matrix = build_rate_matrix(
            {"ECB": {"USD": 1.0, "EUR": 0.92}},
            {"ECB": "2026-11-27"},
        )
        self.assertEqual(matrix.loc["ngay_du_lieu", "ECB"], "2026-11-27")
        self.assertEqual(matrix.loc["EUR", "ECB"], 0.92)
        self.assertEqual(matrix.dtypes["ECB"], object)

    def test_missing_ecos_key_is_optional_and_not_backlogged(self):
        from scan_nhtw import missing_key_result
        status, note, item = missing_key_result({
            "name": "Bank of Korea (ECOS)", "key_env": "ECOS_API_KEY", "optional": True
        })
        self.assertIn("nguồn tùy chọn", status)
        self.assertIn("KRW vẫn lấy từ ECB/Federal Reserve H.10", note)
        self.assertIsNone(item)

    def test_missing_required_key_still_enters_backlog(self):
        from scan_nhtw import missing_key_result
        status, note, item = missing_key_result({
            "name": "Example source", "key_env": "EXAMPLE_API_KEY"
        })
        self.assertIn("thiếu EXAMPLE_API_KEY", status)
        self.assertEqual(note, "")
        self.assertEqual(item["hang_muc"], "Example source")

    def test_quality_states_and_comparator_label_are_separate(self):
        from scan_nhtw import evaluate_quality
        policy = {"max_deviation_pct": 1.0, "max_age_days": 7, "min_comparators": 1}
        self.assertEqual(evaluate_quality(True, 1, 2, 0.99, policy), "OK")
        self.assertEqual(evaluate_quality(True, 1, 2, 1.01, policy), "SUY_GIAM")
        self.assertEqual(evaluate_quality(True, 8, 2, 0.1, policy), "SUY_GIAM")
        self.assertEqual(evaluate_quality(False, None, 0, None, policy), "LOI")

    def test_pegs_and_usd_do_not_degrade_only_for_missing_comparators(self):
        from scan_nhtw import evaluate_quality
        policy = {"max_deviation_pct": 1.0, "max_age_days": 7, "min_comparators": 1}
        for code in ("USD", "AED", "SAR", "VND"):
            with self.subTest(code=code):
                self.assertEqual(evaluate_quality(True, 0, 0, None, policy, exempt_comparators=True), "OK")

    def test_safe_error_message_redacts_ecos_url_and_key(self):
        from scan_nhtw import safe_error_message

        fake_key = "FAKE_ECOS_KEY_123"
        exc = requests.HTTPError(
            "403 Client Error: Forbidden for url: "
            f"https://ecos.bok.or.kr/api/StatisticSearch/{fake_key}/json/en/1/10"
        )
        message = safe_error_message(exc, (fake_key,))

        self.assertIn("403 Client Error", message)
        self.assertIn("***", message)
        self.assertNotIn(fake_key, message)
        self.assertNotIn("ecos.bok.or.kr", message)
        self.assertNotIn("https://", message)


if __name__ == "__main__":
    unittest.main()

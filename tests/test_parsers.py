import json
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


    def test_nbc_parser_uses_published_middle_usd_khr_rate(self):
        payload = {
            "bank": "nbc", "rate_date": TODAY,
            "rates": [
                {"base": "USD", "quote": "KHR", "type": "buy", "value": 4050, "derived": False},
                {"base": "USD", "quote": "KHR", "type": "middle", "value": 4060, "derived": False},
                {"base": "USD", "quote": "KHR", "type": "sell", "value": 4070, "derived": False},
            ],
        }
        parsed = parse_nbc([json.dumps(payload).encode("utf-8")])
        self.assertEqual(parsed.per_usd["KHR"], 4060)
        self.assertEqual(parsed.as_of, TODAY)

    def test_nbc_parser_rejects_derived_middle_rate(self):
        payload = {
            "bank": "nbc", "rate_date": TODAY,
            "rates": [{"base": "USD", "quote": "KHR", "type": "middle", "value": 4060, "derived": True}],
        }
        with self.assertRaises(ValueError):
            parse_nbc([json.dumps(payload).encode("utf-8")])

    def test_bol_parser_uses_mean_of_published_buy_and_sell(self):
        payload = {
            "bank": "bol", "rate_date": TODAY,
            "rates": [
                {"base": "USD", "quote": "LAK", "type": "buy", "value": 22482, "derived": False},
                {"base": "USD", "quote": "LAK", "type": "sell", "value": 22705, "derived": False},
            ],
        }
        parsed = parse_bol([json.dumps(payload).encode("utf-8")])
        self.assertAlmostEqual(parsed.per_usd["LAK"], (22482 + 22705) / 2)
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


if __name__ == "__main__":
    unittest.main()

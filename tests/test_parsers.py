import json
import unittest
from datetime import datetime, timezone

from scan_nhtw import parse_boc, parse_norges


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

    def test_norges_sdmx_headers_and_unit_multiplier(self):
        csv_text = (
            "STRUCTURE,STRUCTURE_ID,ACTION,FREQ:Frequency,BASE_CUR:Base Currency,"
            "QUOTE_CUR:Quote Currency,TENOR:Tenor,TIME_PERIOD:Time Period,"
            "OBS_VALUE:Observation Value,DECIMALS:Decimals,CALCULATED:Calculated,"
            "UNIT_MULT:Unit Multiplier,COLLECTION:Collection Indicator\\n"
            f"dataflow,NB:EXR,I,B:Business,USD:US dollar,NOK:Norwegian krone,SP:Spot,{TODAY},9.75,4,false,0:Units,C\\n"
            f"dataflow,NB:EXR,I,B:Business,JPY:Japanese yen,NOK:Norwegian krone,SP:Spot,{TODAY},6.11,4,false,2:Hundreds,C\\n"
        )
        parsed = parse_norges([csv_text.encode("utf-8")])
        self.assertAlmostEqual(parsed.per_usd["JPY"], 9.75 / (6.11 / 100))
        self.assertEqual(parsed.as_of, TODAY)


if __name__ == "__main__":
    unittest.main()

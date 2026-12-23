import unittest
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from normalizers import (  # noqa: E402
    brand_for_developer_list,
    build_developer_mapping,
    classify_platform,
    normalize_date,
    parse_size_details,
    parse_size_gb,
    split_contributors,
)


class SizeParserTests(unittest.TestCase):
    def test_common_units(self):
        self.assertEqual(parse_size_gb("512mb"), 0.5)
        self.assertEqual(parse_size_gb("RAM 128 MB"), 0.125)
        self.assertEqual(parse_size_gb("1.7GB"), 1.7)
        self.assertEqual(parse_size_gb("2 Gigabytes"), 2.0)
        self.assertEqual(parse_size_gb("1 TB"), 1024.0)

    def test_alternative_values_are_flagged_and_max_is_kept(self):
        info = parse_size_details("512MB for Windows XP or 1GB for Windows Vista/7")
        self.assertEqual(info["values_gb"], [0.5, 1.0])
        self.assertTrue(info["multi"])
        self.assertEqual(info["value_gb"], 1.0)

    def test_strict_lower_bound(self):
        info = parse_size_details("Higher than 8GB")
        self.assertEqual(info["value_gb"], 8.0)
        self.assertTrue(info["strict"])

    def test_placeholders_have_no_value(self):
        for raw in ("?", "probe", "Not Listed", "", None):
            self.assertIsNone(parse_size_details(raw)["value_gb"])


class OtherNormalizerTests(unittest.TestCase):
    def test_date_formats(self):
        self.assertEqual(normalize_date("2024-05-22")[0], "2024-05-22")
        self.assertEqual(normalize_date("May 22, 2024")[0], "2024-05-22")
        self.assertTrue(normalize_date("bad")[1].startswith("无法解析"))
        self.assertEqual(normalize_date("")[1], "missing")

    def test_platform_classification(self):
        self.assertEqual(classify_platform("PC (Windows)"), ("PC", 1, 0))
        self.assertEqual(classify_platform("Web Browser"), ("Browser", 0, 1))
        self.assertEqual(classify_platform("PC (Windows), Web Browser"), ("PC+Browser", 1, 1))
        self.assertEqual(classify_platform("unknown"), ("Unknown", 0, 0))

    def test_contributor_splitting_keeps_suffixes(self):
        self.assertEqual(split_contributors("Cygames, Inc."), ["Cygames, Inc."])
        self.assertEqual(split_contributors("Expansive Worlds , Avalanche Studios"), ["Expansive Worlds", "Avalanche Studios"])
        self.assertEqual(split_contributors("Turbine, Inc., Someone Else"), ["Turbine, Inc.", "Someone Else"])

    def test_brand_mapping_is_conservative_and_explicit(self):
        values = ["NCSoft", "NCSOFT", "NC", "Plarium Games", "Plarium Global Ltd", "Valve"]
        mapping = build_developer_mapping(values)
        self.assertEqual(mapping["NCSOFT"], "NCSoft")
        self.assertEqual(mapping["NC"], "NCSoft")
        self.assertEqual(mapping["Plarium Games"], "Plarium")
        self.assertEqual(mapping["Plarium Global Ltd"], "Plarium")
        self.assertEqual(mapping["Valve"], "Valve")
        brands, raws = brand_for_developer_list("Plarium Games, Valve", mapping)
        self.assertEqual(brands, ["Plarium", "Valve"])
        self.assertEqual(raws, ["Plarium Games", "Valve"])


if __name__ == "__main__":
    unittest.main(verbosity=2)

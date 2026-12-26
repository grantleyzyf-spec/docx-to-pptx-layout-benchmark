import unittest
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import check_pptx_fidelity as checker


class FidelityBenchmarkTests(unittest.TestCase):
    def test_all_reference_fixtures_pass(self):
        fixtures = sorted((ROOT / "fixtures").glob("*.pptx"))
        self.assertGreaterEqual(len(fixtures), 3)
        for fp in fixtures:
            res = checker.inspect_pptx(fp)
            self.assertTrue(res["pass"], f"Fixture failed: {res}")
            self.assertEqual(res["empty_slides"], 0)
            self.assertTrue(res["bilingual_cjk_latin"])

    def test_table_and_image_counts(self):
        r1 = checker.inspect_pptx(ROOT / "fixtures" / "01_bilingual_lesson_plan.pptx")
        self.assertEqual(r1["native_tables"], 1)
        self.assertEqual(r1["images"], 1)

        r2 = checker.inspect_pptx(ROOT / "fixtures" / "02_clinical_metrics_tables.pptx")
        self.assertEqual(r2["native_tables"], 2)

        r3 = checker.inspect_pptx(ROOT / "fixtures" / "03_engineering_figures_brief.pptx")
        self.assertEqual(r3["native_tables"], 1)
        self.assertEqual(r3["images"], 2)


if __name__ == "__main__":
    unittest.main()

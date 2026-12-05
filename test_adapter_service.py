import math, os, sys, unittest
import numpy as np
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))
from core.exceptions import ValidationError  # noqa: E402
from modules.dose_response import model as D  # noqa: E402
from modules.dose_response.adapter import to_ui_result  # noqa: E402
from modules.statistics.parsing import parse_numbers  # noqa: E402
from services.analysis_service import STATISTICAL_TESTS, flatten_scalars, run_statistical_test  # noqa: E402

CONC = [0.01, 0.03, 0.1, 0.3, 1, 3, 10, 30, 100, 300]
GOOD = [[float(D.four_pl(math.log10(x), 5, 100, math.log10(2.5), -1.2))] * 3 for x in CONC]


class TestAdapter(unittest.TestCase):
    def test_identifiable_maps_to_legacy_shape(self):
        sr = D.fit_four_pl([0.0] + CONC, [[100, 100, 100]] + GOOD)
        u = to_ui_result(sr, [0.0] + CONC, [[100, 100, 100]] + GOOD)
        for k in ("kind", "unit", "method", "ic50", "ic50_ci", "ic50_abs", "hill", "y0", "yinf", "r2", "rmse", "n_conc", "min_replicates",
                  "points", "curve", "trend", "flags", "level", "status", "analysis_id", "scientific"):
            self.assertIn(k, u)
        self.assertAlmostEqual(u["ic50"], 2.5, delta=1e-4)
        self.assertAlmostEqual(u["y0"], 100.0, delta=1e-3); self.assertAlmostEqual(u["yinf"], 5.0, delta=1e-3)   # decreasing: top at zero dose
        self.assertEqual(u["points"][0]["conc"], 0.0)
        self.assertEqual(u["scientific"]["analysis_id"], sr.analysis_id)

    def test_not_identifiable_never_exposes_a_number(self):
        flat = [[100.0, 99.0, 101.0]] * 5
        c = [0.01, 0.1, 1, 10, 100]
        u = to_ui_result(D.fit_four_pl(c, flat), c, flat)
        self.assertEqual(u["status"], "not_identifiable")
        for k in ("ic50", "ic50_ci", "ic50_abs", "hill", "y0", "yinf"):
            self.assertIsNone(u[k], k)
        self.assertEqual(u["level"], "RED"); self.assertTrue(all(f["level"] == "RED" for f in u["flags"])); self.assertTrue(u["flags"])
        self.assertEqual(u["curve"], {"x": [], "y": []}); self.assertEqual(len(u["points"]), 5)   # data still plottable


class TestParsing(unittest.TestCase):
    def test_numbers_and_missing_tokens(self):
        self.assertEqual(parse_numbers("1, 2.5\n3;NA  nan -"), [1.0, 2.5, 3.0, None, None, None])
        self.assertEqual(parse_numbers(""), [])

    def test_garbage_is_rejected_not_dropped(self):
        with self.assertRaises(ValidationError) as cm:
            parse_numbers("1 2 three 4", "group A")
        self.assertIn("three", str(cm.exception)); self.assertIn("group A", str(cm.exception))


class TestService(unittest.TestCase):
    def test_every_registered_test_runs_and_names_its_method(self):
        two = {"A": "4.5 5.1 4.8 5.0 4.9 5.3", "B": "5.6 5.9 5.4 5.7 6.0 5.8"}
        three = {**two, "C": "5.0 5.4 5.9 5.2 5.6 5.1"}
        inputs = {"one": {"A": two["A"]}, "two": two, "paired": two, "multi": three, "multi_control": three, "xy": {"x": "1 2 3 4 5 6", "y": "2.1 3.9 6.2 7.8 10.1 12.2"},
                  "pvalues": {"p": "0.01 0.04 0.03"}}
        seen = set()
        for key, (label, kind) in STATISTICAL_TESTS.items():
            r = run_statistical_test(key, inputs[kind])
            self.assertIn(r.status, ("ok", "ok_with_warnings"), key)
            seen.add(r.method)
        self.assertEqual(len(seen), len(STATISTICAL_TESTS))   # no two keys resolve to the same method

    def test_missing_policy_and_validation(self):
        with self.assertRaises(ValidationError): run_statistical_test("welch_t", {"A": "1 2 NA 4 5", "B": "2 3 4 5 9"})
        r = run_statistical_test("welch_t", {"A": "1 2 NA 4 5", "B": "2 3 4 5 9"}, drop_missing=True)
        self.assertTrue(any("removed" in w for w in r.warnings))
        with self.assertRaises(ValidationError): run_statistical_test("nope", {})
        with self.assertRaises(ValidationError): run_statistical_test("welch_t", {"A": "1 2 3"})

    def test_flatten(self):
        rows = dict(flatten_scalars(run_statistical_test("student_t", {"A": "1 2 3 4 5", "B": "2 4 6 8 10"}).result))
        self.assertIn("p_value", rows); self.assertIn("df", rows)


if __name__ == "__main__":
    unittest.main()


from services.analysis_service import compare_with_stored, make_stat_dataset, rerun_statistical  # noqa: E402


class TestReproducibility(unittest.TestCase):
    def _stored(self):
        texts = {"A": "4.5 5.1 4.8 5.0 4.9", "B": "5.6 5.9 5.4 5.7 6.0"}
        opts = {"alternative": "two-sided", "confidence": 0.95, "drop_missing": False, "adjust_method": "holm"}
        ds = make_stat_dataset("welch_t", texts, opts)
        return ds, rerun_statistical(ds)

    def test_rerun_from_archived_inputs_reproduces(self):
        ds, first = self._stored()
        cmp = compare_with_stored(first.to_dict(), rerun_statistical(ds))
        self.assertTrue(cmp["reproduced"], cmp)
        self.assertEqual(cmp["differences"], [])

    def test_changed_input_or_tampered_result_is_detected(self):
        ds, first = self._stored()
        stored = first.to_dict()
        stored["result"]["p_value"] = stored["result"]["p_value"] * 1.01          # tampered stored value
        cmp = compare_with_stored(stored, rerun_statistical(ds))
        self.assertFalse(cmp["reproduced"]); self.assertTrue(any("p_value" in d for d in cmp["differences"]))
        ds2 = {**ds, "texts": {"A": "4.5 5.1 4.8 5.0 4.9", "B": "5.6 5.9 5.4 5.7 6.1"}}
        self.assertFalse(compare_with_stored(first.to_dict(), rerun_statistical(ds2))["reproduced"])

    def test_environment_difference_is_reported_not_hidden(self):
        ds, first = self._stored()
        stored = first.to_dict(); stored["environment"]["scipy"] = "0.0.0-other"
        cmp = compare_with_stored(stored, rerun_statistical(ds))
        self.assertTrue(cmp["reproduced"]); self.assertIn("scipy", cmp["environment_differences"])

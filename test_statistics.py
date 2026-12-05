"""Scientific tests for modules.statistics.methods.

Expected values come from (a) closed-form/hand calculations, (b) tests/scientific/reference_math.py
(independent code path), or (c) published constants stated in the comments.
"""
import math
import os
import sys
import unittest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))

from core.exceptions import ValidationError  # noqa: E402
from modules.statistics import methods as M  # noqa: E402
from tests.scientific import reference_math as R  # noqa: E402

X = [4.5, 5.1, 4.8, 5.0, 4.9, 5.3, 4.7]
Y = [5.6, 5.9, 5.4, 5.7, 6.0, 5.8, 6.2, 5.5]
NAN = float("nan")


class TestDescriptive(unittest.TestCase):
    def test_hand_computed_dataset(self):
        # classic dataset 2,4,4,4,5,5,7,9: mean 5, sum of squares 32 -> sample variance 32/7
        r = M.descriptive_statistics([2, 4, 4, 4, 5, 5, 7, 9])
        self.assertAlmostEqual(r.result["mean"], 5.0, places=12)
        self.assertAlmostEqual(r.result["sd"], math.sqrt(32 / 7), places=12)
        self.assertAlmostEqual(r.result["sem"], math.sqrt(32 / 7) / math.sqrt(8), places=12)
        self.assertEqual(r.result["median"], 4.5)
        # published t critical value: t(0.975, df=7) = 2.364624
        self.assertAlmostEqual(r.uncertainty["t_critical"], 2.364624, places=5)
        lo, hi = r.uncertainty["ci_mean"]
        self.assertAlmostEqual(hi - 5.0, 2.364624 * r.result["sem"], places=5)
        self.assertAlmostEqual(5.0 - lo, 2.364624 * r.result["sem"], places=5)

    def test_n1_sd_undefined_and_warned(self):
        r = M.descriptive_statistics([3.0])
        self.assertIsNone(r.result["sd"])
        self.assertTrue(any("n=1" in w for w in r.warnings))

    def test_missing_error_vs_drop_reported(self):
        with self.assertRaises(ValidationError):
            M.descriptive_statistics([1, 2, NAN])
        r = M.descriptive_statistics([1, 2, None, 3], missing="drop")
        self.assertEqual(r.result["n"], 3)
        self.assertEqual(r.status, "ok_with_warnings")
        self.assertTrue(any("1 missing" in w for w in r.warnings))

    def test_invalid_inputs(self):
        for bad in ([], [NAN], ["a", "b"], [1, float("inf")]):
            with self.assertRaises(ValidationError):
                M.descriptive_statistics(bad)


class TestStudentAndWelch(unittest.TestCase):
    def test_student_matches_manual_formula_and_numeric_p(self):
        r = M.student_t_test(X, Y)
        n1, n2 = len(X), len(Y)
        sp2 = ((n1 - 1) * R.var(X) + (n2 - 1) * R.var(Y)) / (n1 + n2 - 2)
        t = (R.mean(X) - R.mean(Y)) / math.sqrt(sp2 * (1 / n1 + 1 / n2))
        self.assertAlmostEqual(r.result["t"], t, places=10)
        self.assertEqual(r.result["df"], n1 + n2 - 2)
        self.assertAlmostEqual(r.result["p_value"], R.t_two_sided_p(t, n1 + n2 - 2), places=7)
        self.assertAlmostEqual(r.result["cohens_d"], (R.mean(X) - R.mean(Y)) / math.sqrt(sp2), places=10)
        j = 1 - 3 / (4 * (n1 + n2 - 2) - 1)
        self.assertAlmostEqual(r.result["hedges_g"], r.result["cohens_d"] * j, places=12)
        lo, hi = r.uncertainty["ci_mean_difference"]
        tcrit = 2.160369  # published t(0.975, df=13)
        se = math.sqrt(sp2 * (1 / n1 + 1 / n2))
        self.assertAlmostEqual(hi, (R.mean(X) - R.mean(Y)) + tcrit * se, places=4)
        self.assertEqual(r.method, "Independent two-sample Student's t-test")

    def test_welch_matches_manual_satterthwaite(self):
        r = M.welch_t_test(X, Y)
        n1, n2 = len(X), len(Y)
        v1, v2 = R.var(X), R.var(Y)
        se2 = v1 / n1 + v2 / n2
        t = (R.mean(X) - R.mean(Y)) / math.sqrt(se2)
        df = se2 ** 2 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1))
        self.assertAlmostEqual(r.result["t"], t, places=10)
        self.assertAlmostEqual(r.result["df"], df, places=8)
        self.assertEqual(r.result["df_method"], "Welch-Satterthwaite")
        self.assertAlmostEqual(r.result["p_value"], R.t_two_sided_p(t, df), places=6)

    def test_student_and_welch_are_different_methods_with_different_df(self):
        a, b = M.student_t_test([1, 2, 3, 4, 5], [2, 4, 6, 8, 20]), M.welch_t_test([1, 2, 3, 4, 5], [2, 4, 6, 8, 20])
        self.assertNotEqual(a.method, b.method)
        self.assertNotAlmostEqual(a.result["df"], b.result["df"], places=3)

    def test_one_sided_p_is_half_when_direction_matches(self):
        two, less = M.welch_t_test(X, Y), M.welch_t_test(X, Y, alternative="less")
        self.assertAlmostEqual(less.result["p_value"], two.result["p_value"] / 2, places=10)

    def test_unequal_variance_warning_for_student(self):
        r = M.student_t_test([10, 10.1, 9.9, 10.05, 9.95], [1, 20, 5, 35, -10])
        self.assertTrue(any("unequal variances" in w for w in r.warnings))

    def test_input_validation(self):
        with self.assertRaises(ValidationError): M.student_t_test([1], [1, 2, 3])
        with self.assertRaises(ValidationError): M.student_t_test([2, 2, 2], [2, 2, 2])
        with self.assertRaises(ValidationError): M.welch_t_test([1, 2, NAN], [1, 2, 3])
        with self.assertRaises(ValidationError): M.welch_t_test(X, Y, alternative="bigger")
        with self.assertRaises(ValidationError): M.welch_t_test(X, Y, confidence=1.2)
        r = M.welch_t_test([1, 2, NAN, 4, 5], [2, 3, 4, 5, 9], missing="drop")
        self.assertEqual(r.result["n"], [4, 5])
        self.assertIn("missing_values", [c.name for c in r.quality_checks])


class TestPaired(unittest.TestCase):
    def test_matches_manual(self):
        a = [10.2, 11.5, 9.8, 12.1, 10.9, 11.7]
        b = [9.6, 11.0, 9.9, 11.2, 10.1, 11.0]
        r = M.paired_t_test(a, b)
        d = [p - q for p, q in zip(a, b)]
        t = R.mean(d) / math.sqrt(R.var(d) / len(d))
        self.assertAlmostEqual(r.result["t"], t, places=10)
        self.assertEqual(r.result["df"], 5)
        self.assertAlmostEqual(r.result["p_value"], R.t_two_sided_p(t, 5), places=7)
        self.assertAlmostEqual(r.result["cohens_dz"], R.mean(d) / math.sqrt(R.var(d)), places=10)

    def test_listwise_deletion_reported_and_length_mismatch_rejected(self):
        r = M.paired_t_test([1, 2, 3, NAN, 5], [2, 2.5, 4.1, 4, 6.5], missing="drop")
        self.assertEqual(r.result["n_pairs"], 4)
        self.assertTrue(any("removed" in w for w in r.warnings))
        with self.assertRaises(ValidationError): M.paired_t_test([1, 2, 3], [1, 2])
        with self.assertRaises(ValidationError): M.paired_t_test([1, 2, 3], [2, 3, 4])  # constant difference


class TestAnova(unittest.TestCase):
    G = {"A": [4.2, 5.1, 4.8, 5.5, 4.9], "B": [6.1, 5.8, 6.6, 6.0, 6.4, 5.9], "C": [5.0, 5.4, 5.9, 5.2, 5.6]}

    def test_ss_f_and_exact_closed_form_p(self):
        r = M.one_way_anova(self.G)
        vals = list(self.G.values())
        allv = [v for g in vals for v in g]
        gm = R.mean(allv)
        ssb = sum(len(g) * (R.mean(g) - gm) ** 2 for g in vals)
        ssw = sum(sum((v - R.mean(g)) ** 2 for v in g) for g in vals)
        k, n = 3, len(allv)
        f = (ssb / (k - 1)) / (ssw / (n - k))
        self.assertAlmostEqual(r.result["ss_between"], ssb, places=10)
        self.assertAlmostEqual(r.result["ss_within"], ssw, places=10)
        self.assertAlmostEqual(r.result["F"], f, places=10)
        self.assertEqual((r.result["df_between"], r.result["df_within"]), (2, 13))
        self.assertAlmostEqual(r.result["p_value"], R.f_sf_d1_2(f, n - k), places=10)  # exact survival fn for d1=2
        self.assertAlmostEqual(r.result["eta_squared"], ssb / (ssb + ssw), places=12)
        msw = ssw / (n - k)
        self.assertAlmostEqual(r.result["omega_squared"], (ssb - 2 * msw) / (ssb + ssw + msw), places=12)

    def test_two_groups_equals_student_squared(self):
        a = M.one_way_anova({"x": X, "y": Y})
        s = M.student_t_test(X, Y)
        self.assertAlmostEqual(a.result["F"], s.result["t"] ** 2, places=8)
        self.assertAlmostEqual(a.result["p_value"], s.result["p_value"], places=8)

    def test_posthoc_tukey_and_dunnett_structure_and_consistency(self):
        t = M.tukey_hsd(self.G)
        self.assertEqual(t.result["n_comparisons"], 3)
        for row in t.result["comparisons"]:
            manual = R.mean(self.G[row["group_a"]]) - R.mean(self.G[row["group_b"]])
            self.assertAlmostEqual(row["mean_difference_a_minus_b"], manual, places=10)
            self.assertLessEqual(row["ci_low"], manual); self.assertLessEqual(manual, row["ci_high"])
            self.assertGreaterEqual(row["p_adjusted"], 0.0); self.assertLessEqual(row["p_adjusted"], 1.0)
            # CI half-width must equal q_crit * sqrt(MSw/2 * (1/na + 1/nb)); with MSw from independent calc
            ssw = sum(sum((v - R.mean(g)) ** 2 for v in g) for g in self.G.values()); msw = ssw / (16 - 3)
            na, nb = len(self.G[row["group_a"]]), len(self.G[row["group_b"]])
            half = (row["ci_high"] - row["ci_low"]) / 2
            qcrit = half / math.sqrt(msw / 2 * (1 / na + 1 / nb))
            self.assertAlmostEqual(qcrit, 3.73, delta=0.02)  # published studentized-range table: q(0.95; k=3, df=13) = 3.73
        d = M.dunnett_test(self.G["A"], {"B": self.G["B"], "C": self.G["C"]})
        self.assertEqual(d.result["n_comparisons"], 2)
        ab = next(r for r in t.result["comparisons"] if (r["group_a"], r["group_b"]) == ("A", "B"))
        da = next(r for r in d.result["comparisons"] if r["treatment"] == "B")
        # Dunnett adjusts for fewer comparisons than Tukey -> its adjusted p must not exceed Tukey's for the same contrast
        self.assertLessEqual(da["p_adjusted"], ab["p_adjusted"] + 1e-12)
        self.assertAlmostEqual(da["mean_difference_treatment_minus_control"], R.mean(self.G["B"]) - R.mean(self.G["A"]), places=10)

    def test_invalid(self):
        with self.assertRaises(ValidationError): M.one_way_anova({"a": [1, 2, 3]})
        with self.assertRaises(ValidationError): M.one_way_anova({"a": [1], "b": [2, 3]})
        with self.assertRaises(ValidationError): M.one_way_anova({"a": [1, 1], "b": [1, 1]})


class TestNonParametric(unittest.TestCase):
    def test_mann_whitney_hand_derived_exact_case(self):
        # x entirely below y with n=3,3 -> U_x=0 ; exact two-sided p = 2/C(6,3) = 0.1 (hand-derived)
        r = M.mann_whitney_u_test([1, 2, 3], [4, 5, 6], method="exact")
        self.assertEqual(r.result["U_x"], 0.0)
        self.assertAlmostEqual(r.result["p_value"], 0.1, places=12)
        self.assertAlmostEqual(r.result["rank_biserial_correlation"], -1.0, places=12)
        self.assertAlmostEqual(r.result["common_language_effect_size"], 0.0, places=12)

    def test_mann_whitney_vs_bruteforce_u_and_enumerated_exact_p(self):
        x, y = [1.1, 4.3, 2.2, 8.0, 5.5], [3.0, 6.1, 7.7, 9.4]
        r = M.mann_whitney_u_test(x, y, method="exact")
        self.assertAlmostEqual(r.result["U_x"], R.mann_whitney_u_bruteforce(x, y), places=12)
        self.assertAlmostEqual(r.result["p_value"], R.mann_whitney_exact_two_sided_p(x, y), places=12)
        self.assertAlmostEqual(r.result["U_x"] + r.result["U_y"], len(x) * len(y), places=12)

    def test_mann_whitney_ties_with_exact_is_warned(self):
        r = M.mann_whitney_u_test([1, 2, 2, 3], [2, 4, 5, 6], method="exact")
        self.assertTrue(r.result["ties_present"])
        self.assertTrue(any("Ties" in w for w in r.warnings))

    def test_wilcoxon_hand_derived_and_enumerated(self):
        # five positive differences: W+=15, W-=0 ; exact two-sided p = 2/2^5 = 0.0625 (hand-derived)
        r = M.wilcoxon_signed_rank_test([1.0, 2.0, 3.0, 4.0, 5.0], [0.0] * 5)
        self.assertEqual((r.result["W_plus"], r.result["W_minus"]), (15.0, 0.0))
        self.assertAlmostEqual(r.result["p_value"], 0.0625, places=12)
        self.assertAlmostEqual(r.result["rank_biserial_correlation"], 1.0, places=12)
        d = [1.5, -0.5, 2.5, 3.1, -1.2, 0.7, 4.4]
        r2 = M.wilcoxon_signed_rank_test(d)
        self.assertAlmostEqual(r2.result["p_value"], R.wilcoxon_exact_two_sided_p(d), places=12)

    def test_wilcoxon_zero_differences_discarded_and_reported(self):
        r = M.wilcoxon_signed_rank_test([1, 2, 3, 4, 5, 6, 7], [1, 1, 1, 1, 1, 1, 1])
        self.assertEqual(r.result["n_zero_differences_discarded"], 1)
        self.assertTrue(any("zero difference" in w for w in r.warnings))
        with self.assertRaises(ValidationError): M.wilcoxon_signed_rank_test([1, 2], [1, 2])

    def test_kruskal_matches_independent_ranks_and_closed_form_p(self):
        g = {"a": [2.1, 3.4, 1.9, 5.0], "b": [6.2, 7.1, 5.8, 6.6, 7.9], "c": [3.3, 4.1, 2.9, 4.8]}
        r = M.kruskal_wallis_test(g)
        h = R.kruskal_h(list(g.values()))
        self.assertAlmostEqual(r.result["H"], h, places=10)
        self.assertAlmostEqual(r.result["p_value"], math.exp(-h / 2), places=10)  # chi-square df=2 survival is exp(-x/2)
        n = 13
        self.assertAlmostEqual(r.result["eta_squared_H"], (h - 3 + 1) / (n - 3), places=10)

    def test_kruskal_with_ties(self):
        g = [[1, 2, 2, 3], [2, 3, 4, 4], [5, 5, 6, 7]]
        self.assertAlmostEqual(M.kruskal_wallis_test(g).result["H"], R.kruskal_h(g), places=10)

    def test_pairwise_mwu_holm_is_labelled_not_dunn(self):
        r = M.pairwise_mann_whitney_holm({"a": [1, 2, 3, 4], "b": [5, 6, 7, 8], "c": [2, 3, 9, 10]})
        self.assertIn("Holm", r.method)
        self.assertTrue(any("Dunn" in l for l in r.limitations))
        for row in r.result["comparisons"]:
            self.assertGreaterEqual(row["p_holm"], row["p_raw"] - 1e-12)


class TestMultipleComparisons(unittest.TestCase):
    P = [0.01, 0.04, 0.03, 0.005]  # hand-derived adjustments below

    def test_bonferroni_hand_values(self):
        self.assertEqual([round(v, 12) for v in M.adjust_pvalues(self.P, "bonferroni").result["adjusted"]], [0.04, 0.16, 0.12, 0.02])

    def test_holm_hand_values(self):
        # sorted .005,.01,.03,.04 -> 4*.005=.02, 3*.01=.03, 2*.03=.06, 1*.04=.04 -> running max .02,.03,.06,.06
        self.assertEqual([round(v, 12) for v in M.adjust_pvalues(self.P, "holm").result["adjusted"]], [0.03, 0.06, 0.06, 0.02])

    def test_benjamini_hochberg_hand_values(self):
        # p*m/rank = .02,.02,.04,.04 ; enforce monotonic from the top
        self.assertEqual([round(v, 12) for v in M.adjust_pvalues(self.P, "benjamini-hochberg").result["adjusted"]], [0.02, 0.04, 0.04, 0.02])

    def test_validation(self):
        for bad in ([], [0.5, 1.2], [-0.1], [NAN, 0.2]):
            with self.assertRaises(ValidationError): M.adjust_pvalues(bad)
        with self.assertRaises(ValidationError): M.adjust_pvalues([0.1], "sidak")

    def test_never_below_raw(self):
        r = M.adjust_pvalues([0.2, 0.001, 0.5, 0.03], "holm")
        for a, p in zip(r.result["adjusted"], r.result["raw"]): self.assertGreaterEqual(a, p)


class TestCorrelationRegression(unittest.TestCase):
    x = [1.0, 2.0, 3.5, 4.0, 5.5, 6.0, 7.5, 8.0]
    y = [2.3, 2.9, 4.8, 4.4, 6.9, 6.1, 8.8, 8.5]

    def test_pearson_matches_manual_and_numeric_p(self):
        r = M.correlation(self.x, self.y, "pearson")
        rr = R.pearson(self.x, self.y)
        self.assertAlmostEqual(r.result["coefficient"], rr, places=12)
        n = len(self.x)
        t = rr * math.sqrt((n - 2) / (1 - rr * rr))
        self.assertAlmostEqual(r.result["p_value"], R.t_two_sided_p(t, n - 2), places=7)
        z, se = math.atanh(rr), 1 / math.sqrt(n - 3)
        self.assertAlmostEqual(r.uncertainty["ci"][0], math.tanh(z - 1.959964 * se), places=5)  # 1.959964 = z(0.975)

    def test_spearman_equals_pearson_on_average_ranks(self):
        x = [1, 2, 2, 4, 5, 7, 8, 9]; y = [3, 1, 4, 4, 8, 6, 9, 12]
        r = M.correlation(x, y, "spearman")
        self.assertAlmostEqual(r.result["coefficient"], R.pearson(R.ranks(x), R.ranks(y)), places=12)
        self.assertTrue(any("Ties" in w for w in r.warnings))
        self.assertIn("approximate", r.uncertainty["ci_method"])

    def test_perfect_monotone_spearman_is_one(self):
        self.assertAlmostEqual(M.correlation([1, 2, 3, 4, 5], [1, 8, 27, 64, 125], "spearman").result["coefficient"], 1.0, places=12)

    def test_perfect_correlation_has_undefined_ci_not_a_crash(self):
        for method in ("pearson", "spearman"):
            r = M.correlation([1, 2, 3, 4, 5], [2, 4, 6, 8, 10], method)
            self.assertAlmostEqual(abs(r.result["coefficient"]), 1.0, places=12)
            self.assertIsNone(r.uncertainty["ci"]); self.assertIn("undefined", r.uncertainty["ci_method"])
            self.assertTrue(any("Perfect" in w for w in r.warnings))

    def test_correlation_validation(self):
        with self.assertRaises(ValidationError): M.correlation([1, 2, 3], [1, 2, 3])
        with self.assertRaises(ValidationError): M.correlation([1, 1, 1, 1], [1, 2, 3, 4])
        with self.assertRaises(ValidationError): M.correlation([1, 2, 3, 4], [1, 2, 3, 4], "kendall")

    def test_regression_matches_closed_form(self):
        r = M.linear_regression(self.x, self.y)
        s, i, se_s, se_i, r2 = R.ols(self.x, self.y)
        for key, ref in (("slope", s), ("intercept", i), ("slope_se", se_s), ("intercept_se", se_i), ("r_squared", r2)):
            self.assertAlmostEqual(r.result[key], ref, places=10, msg=key)
        tcrit = 2.446912  # published t(0.975, df=6)
        self.assertAlmostEqual(r.uncertainty["ci_slope"][1], s + tcrit * se_s, places=5)

    def test_exact_line_and_influence_flag(self):
        r = M.linear_regression([1, 2, 3, 4, 5], [3, 5, 7, 9, 11])
        self.assertAlmostEqual(r.result["slope"], 2.0, places=12); self.assertAlmostEqual(r.result["intercept"], 1.0, places=12)
        out = M.linear_regression([1, 2, 3, 4, 5, 6, 7, 8, 9, 10], [1.1, 2.0, 2.9, 4.2, 5.0, 6.1, 7.0, 7.9, 9.1, 40.0])
        self.assertTrue(any("Cook" in w or "standardised" in w for w in out.warnings))

    def test_regression_validation(self):
        with self.assertRaises(ValidationError): M.linear_regression([1, 1, 1], [1, 2, 3])
        with self.assertRaises(ValidationError): M.linear_regression([1, 2], [1, 2])


class TestResultContract(unittest.TestCase):
    def test_contract_fields_and_checksum_determinism(self):
        a, b = M.welch_t_test(X, Y), M.welch_t_test(X, Y)
        self.assertEqual(a.input_checksum, b.input_checksum)
        self.assertNotEqual(a.analysis_id, b.analysis_id)
        self.assertNotEqual(a.input_checksum, M.welch_t_test(X, Y[:-1]).input_checksum)
        d = a.to_dict()
        for key in ("analysis_id", "module", "method", "algorithm_version", "parameters", "input_summary", "input_checksum", "result",
                    "uncertainty", "quality_checks", "warnings", "limitations", "references", "timestamp_utc", "software_version", "environment", "status"):
            self.assertIn(key, d)
        self.assertTrue(any("statistical significance does not establish" in l for l in d["limitations"]))
        self.assertTrue(len(d["references"]) >= 2)
        import json; json.loads(a.to_json())  # strict JSON round trip


if __name__ == "__main__":
    unittest.main()

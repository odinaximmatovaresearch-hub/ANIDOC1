"""UI flow tests against a FAKE Streamlit (widgets return defaults or values pre-set in session_state).

LIMITATION: this exercises application logic, DB writes and rendering code paths, NOT real Streamlit rendering
or browser behaviour. Stubs are installed only while app.py is imported (sys.modules is restored afterwards).
"""
import hashlib, importlib.util, os, sys, tempfile, types, unittest
from unittest.mock import MagicMock

import numpy as np
import pandas as pd

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, ROOT)


class Rerun(Exception):
    pass


class SS(dict):
    __getattr__ = dict.get
    def __setattr__(self, k, v): self[k] = v


class Ctx:
    def __enter__(self): return self
    def __exit__(self, *a): return False
    def __getattr__(self, n): return getattr(FAKE, n)


class Fake:
    column_config = types.SimpleNamespace(NumberColumn=lambda *a, **k: None, TextColumn=lambda *a, **k: None)

    def __init__(self): self.session_state = SS(); self.sidebar = Ctx(); self.press = set(); self.errors = []
    def __getattr__(self, name):
        if name == "error":
            return lambda m, *a, **k: self.errors.append(str(m))
        return lambda *a, **k: None
    def cache_resource(self, *a, **k): return (lambda f: f) if not (a and callable(a[0])) else a[0]
    cache_data = cache_resource
    def _kv(self, key, default): return self.session_state[key] if key is not None and key in self.session_state else default
    def text_input(self, label, value="", key=None, **k): return self._kv(key, value)
    text_area = text_input
    def number_input(self, label, min_value=None, max_value=None, value=None, step=None, key=None, **k):
        return self._kv(key, value if value is not None else (min_value if min_value is not None else 0))
    def selectbox(self, label, options, index=0, key=None, **k):
        options = list(options); v = self.session_state.get(key) if key else None
        return v if (v is not None and v in options) else (options[index] if options else None)
    def multiselect(self, label, options, default=None, **k): return list(default or [])
    def radio(self, label, options, index=0, key=None, **k): return self._kv(key, list(options)[index])
    def checkbox(self, label, value=False, key=None, **k): return self._kv(key, value)
    toggle = checkbox
    def slider(self, label, mn=0, mx=1, value=0, *a, key=None, **k): return self._kv(key, value)
    def button(self, label, key=None, **k): return (key in self.press) or (label in self.press)
    def form_submit_button(self, label, **k): return label in self.press
    def download_button(self, *a, **k): return False
    def columns(self, spec, **k): return [Ctx() for _ in range(len(spec) if isinstance(spec, (list, tuple)) else int(spec))]
    def tabs(self, labels): return [Ctx() for _ in labels]
    def container(self, *a, **k): return Ctx()
    expander = form = spinner = chat_message = container
    def data_editor(self, df, **k): return df
    def chat_input(self, *a, **k): return None
    def file_uploader(self, *a, **k): return None
    def rerun(self): raise Rerun()


FAKE = Fake()


def load_app():
    names = ("streamlit", "streamlit.components", "streamlit.components.v1", "altair", "bcrypt")
    saved = {n: sys.modules.get(n) for n in names}
    comp, v1 = types.ModuleType("streamlit.components"), types.ModuleType("streamlit.components.v1")
    v1.html = lambda *a, **k: None; comp.v1 = v1; FAKE.components = comp
    sys.modules.update({"streamlit": FAKE, "streamlit.components": comp, "streamlit.components.v1": v1, "altair": MagicMock()})
    try:
        import bcrypt  # noqa: F401
    except ImportError:
        bc = types.ModuleType("bcrypt"); bc.gensalt = lambda rounds=12: b"s"; bc.hashpw = lambda p, s: b"H" + hashlib.sha256(p).digest()
        bc.checkpw = lambda p, h: h == b"H" + hashlib.sha256(p).digest(); sys.modules["bcrypt"] = bc
    try:
        spec = importlib.util.spec_from_file_location("app_flows", os.path.join(ROOT, "app.py"))
        m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
    finally:
        for n, mod in saved.items():
            sys.modules.pop(n, None) if mod is None else sys.modules.__setitem__(n, mod)
    return m


class TestUiFlows(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        os.environ["ONCO_DB_PATH"] = os.path.join(cls.tmp.name, "flows.db"); os.environ["ONCO_BACKUP_DIR"] = os.path.join(cls.tmp.name, "bk")
        cls.A = load_app(); A = cls.A; A.init_db()
        ok, _ = A.register_user("dana", "Dana D", "", "Lab", "Str0ngPassw0rd!", "Str0ngPassw0rd!"); assert ok
        cls.user, _ = A.authenticate("dana", "Str0ngPassw0rd!")
        cls.cid = A.create_case(cls.user["id"], "Flow case", "Research project", "Breast cancer", "")
        cls.eid = A.save_experiment(cls.user["id"], cls.cid, None, "Flow exp", "Breast cancer", "MCF-7",
                                    "Compound X will reduce viability of MCF-7 cells by at least 50 % at 10 uM", "design " * 30, ["In vitro"],
                                    dict(n_per_group=3, n_groups=2, n_comparisons=1, alpha=0.05, test="Welch t-test", correction="None",
                                         replicate_type="Biological (independent animals / experiments)", power_target=0.8))
        FAKE.session_state.clear(); FAKE.session_state.update({"user": cls.user, "active_case_id": cls.cid, f"exp_sel_{cls.cid}": cls.eid})

    @classmethod
    def tearDownClass(cls): cls.tmp.cleanup()

    def run_main(self, *press):
        FAKE.press = set(press); FAKE.errors.clear()
        try: self.A.main()
        except Rerun: pass
        finally: FAKE.press = set()

    def test_01_all_tabs_render(self):
        self.run_main(); self.assertEqual(FAKE.errors, [])

    def test_02_new_engine_result_is_stored_with_provenance_and_archived(self):
        A = self.A; self.run_main(f"iv_run_{self.eid}")
        c = A.list_calculations(self.user["id"], self.cid, self.eid, "in_vitro")[0]["results"]
        self.assertEqual(c["status"], "ok"); self.assertIn("scientific", c)
        self.assertEqual(len(c["scientific"]["input_checksum"]), 64)
        with A.core_connect(A.DB_PATH) as conn:
            row = conn.execute("SELECT module,status,validation_status FROM analyses").fetchone()
            self.assertEqual(tuple(row), ("dose_response", "ok", "not_validated"))
            self.assertGreaterEqual(conn.execute("SELECT COUNT(*) FROM audit_log").fetchone()[0], 1)

    def test_03_new_engine_agrees_with_independent_legacy_fitter_on_example_data(self):
        A = self.A
        df = A.default_iv_df(); conc, reps = A.parse_iv_table(df, False, 0.0)
        legacy = A.fit_dose_response(conc, reps, "IC50", "µM", False)["ic50"]
        new = A.fit_four_pl(conc, reps).result["relative_midpoint"]
        self.assertAlmostEqual(new / legacy, 1.0, delta=1e-3)   # two independently written fitters, same optimum

    def test_04_flat_data_is_not_identifiable_through_the_ui(self):
        A = self.A; orig = A.default_iv_df
        A.default_iv_df = lambda: pd.DataFrame({"Concentration": [0, 0.01, 0.1, 1, 10, 100], "Rep 1": [100, 100, 99, 101, 100, 100],
                                                "Rep 2": [99, 101, 100, 99, 100, 101], "Rep 3": [101, 99, 100, 100, 99, 100], "Rep 4": [np.nan] * 6}).astype(float)
        try: self.run_main(f"iv_run_{self.eid}")
        finally: A.default_iv_df = orig
        c = A.list_calculations(self.user["id"], self.cid, self.eid, "in_vitro")[0]["results"]
        self.assertEqual(c["status"], "not_identifiable"); self.assertIsNone(c["ic50"]); self.assertEqual(c["level"], "RED")

    def test_05_statistics_tab_runs_archives_rejects_bad_input_and_reproduces(self):
        A, cid = self.A, self.cid
        ss = FAKE.session_state
        ss.update({f"st_key_{cid}": "welch_t", f"st_{cid}_welch_t_0": "4.5 5.1 4.8 5.0 4.9 5.3", f"st_{cid}_welch_t_1": "5.6 5.9 5.4 5.7 6.0 5.8"})
        self.run_main(f"st_run_{cid}")
        last = ss[f"last_stat_{cid}"]; self.assertEqual(last["method"], "Independent two-sample Welch's t-test")
        ss[f"st_{cid}_welch_t_1"] = "5.6 abc 5.4"; self.run_main(f"st_run_{cid}")
        self.assertNotIn(f"last_stat_{cid}", ss); self.assertTrue(any("abc" in e for e in FAKE.errors))
        with A.core_connect(A.DB_PATH) as conn:
            sid = [i for i in A.AnalysisRepository(conn).list(self.user["id"], cid) if i["module"] == "statistics"][0]["id"]
            stored = A.AnalysisRepository(conn).get(self.user["id"], sid); ds = A.DatasetRepository(conn).get(self.user["id"], stored["dataset_id"])
        self.assertTrue(A.compare_with_stored(stored["full_result"], A.rerun_statistical(ds["content"]))["reproduced"])
        ss[f"rr_{cid}"] = sid; self.run_main(f"rrb_{cid}"); self.assertEqual(FAKE.errors, [])

    def test_06_exports_and_review_handle_new_result_shape(self):
        A = self.A; u, cid = self.user, self.cid
        rep = A.build_report_data(u, A.get_case(u["id"], cid), A.list_experiments(u["id"], cid), A.list_calculations(u["id"], cid),
                                  A.list_critiques(u["id"], cid), [], [], False)
        for fn in (A.build_docx, A.build_pdf, A.build_xlsx): self.assertGreater(len(fn(rep)), 5000)
        rv = A.rule_based_review(A.get_experiment(u["id"], self.eid), A.list_calculations(u["id"], cid, self.eid))
        self.assertTrue(any(f["category"] == "Dose-response analysis" for f in rv["findings"]))


if __name__ == "__main__":
    unittest.main()

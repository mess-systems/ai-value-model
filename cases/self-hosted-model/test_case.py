"""Run with python3 -m unittest discover -s cases/self-hosted-model."""
from pathlib import Path
import subprocess
import tempfile
import unittest

from openpyxl import load_workbook
import yaml

from build import HERE, NAME, build, recalculate, verify
from economics import TASKS, capacity, crossover, gpu_count, load, pilot_threshold, run, vary, workload
from workbook import create


class ModelTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.groups, cls.scenarios = load(HERE / "inputs.yaml")
        cls.p = cls.scenarios["b"]

    def test_capacity_reserves_headroom_and_splits_lengths(self):
        measured = self.groups["OCC-4B on one A100"]
        self.assertIn("16 parallel", measured["short"]["note"])
        self.assertIn("8 parallel", measured["long"]["note"])
        self.assertIn("p95 8.2 s", measured["long"]["note"])
        self.assertAlmostEqual(capacity(self.p["short"], 300, 0.25), 2.3425)
        self.assertAlmostEqual(capacity(self.p["long"], 300, 0.25), 0.53)
        # Coincident peak, two long tasks with different answer lengths, one short.
        demand = (6000*.20*300/212 + 3000*.15*220/212 + 11000*.25*300/937) / (20*3600*.75)
        self.assertAlmostEqual(workload(self.p)["demand"], demand)

    def test_whole_gpus_and_routing(self):
        self.assertEqual(gpu_count(.01, 2), 2)
        self.assertEqual(gpu_count(2, 1), 2)
        self.assertEqual(gpu_count(2.00001, 1), 3)
        busy = vary(self.p, "volume", 21)
        self.assertEqual(run(busy, "GPU")["gpus"], 2)
        self.assertEqual(run(busy, "Hybrid")["gpus"], 1)
        self.assertEqual(run(dict(busy, route=1), "Hybrid"), run(busy, "API"))
        self.assertEqual(run(dict(busy, route=0), "Hybrid"), run(busy, "GPU"))

    def test_cheaper_interval_is_strict_and_restarts_at_next_gpu(self):
        self.assertEqual(crossover(100, 50, 0.5, 60, 1), 120)
        self.assertEqual(crossover(100, 50, 0.5, 60, 2), 240)
        # The bill drops below the API only within each fleet's usable interval.
        for first, last in [(326900, 354614), (653799, 709228), (980699, 1063842)]:
            for n in (first - 1, first, last, last + 1):
                p = vary(self.p, "volume", n / 20000)
                self.assertEqual(run(p, "GPU")["unit"] < run(p, "API")["unit"], first <= n <= last)

    def test_no_base_npv_crossover_at_any_fleet_size(self):
        self.assertIsNone(crossover(100, 50, 0.5, 100, 1))
        self.assertIsNone(crossover(100, 0, 0.5, 60, 1))
        w = workload(self.p)
        self.assertIsNone(crossover(w["volume"], w["api"], w["demand"], 730*self.p["gpu"], 1))
        cap = w["volume"] / w["demand"]
        self.assertAlmostEqual(cap, 354614.12965323)
        # At the last feasible task each card saves the most API spend.
        for size in (1, 2, 3, 10, 100):
            last = int(size * cap)
            for n in (last, last + 1, int(size * 355525.17403) + 1):
                p = vary(self.p, "volume", n / w["volume"])
                local = run(p, "GPU")
                if n <= last + 1:
                    self.assertEqual(local["gpus"], size + (n > last))
                self.assertLess(local["npv"], run(p, "API")["npv"])

    def test_optimistic_ramp_still_allows_a_win(self):
        for n in (343602, 343603, 354614, 354615, 687205, 687206, 709228, 709229):
            p = vary(self.scenarios["o"], "volume", n / 20000)
            wins = 343603 <= n <= 354614 or 687206 <= n <= 709228
            self.assertEqual(run(p, "GPU")["npv"] > run(p, "API")["npv"], wins)

    def test_api_pilot_threshold_is_a_joint_zero(self):
        scale = pilot_threshold(self.p)
        self.assertAlmostEqual(scale, 0.8676676812)
        at_zero = vary(self.p, "auto", scale)
        for task, expected in zip(TASKS, (0.39045046, 0.52060061, 0.30368369)):
            self.assertAlmostEqual(at_zero[task + "_auto"], expected)
        self.assertAlmostEqual(run(at_zero, "API")["npv"], 0)
        self.assertLess(run(vary(self.p, "auto", scale - .001), "API")["npv"], 0)
        self.assertGreater(run(vary(self.p, "auto", scale + .001), "API")["npv"], 0)

    def test_no_pilot_threshold_if_a_rate_would_exceed_one(self):
        self.assertIsNone(pilot_threshold(self.scenarios["p"]))
        self.assertIsNone(pilot_threshold(vary(self.p, "auto", 0)))

    def test_idle_time_is_paid_and_unused_time_has_no_value(self):
        empty = vary(self.p, "volume", 0)
        self.assertAlmostEqual(run(empty, "GPU")["rent"], 160 * self.p["gpu"])
        self.assertAlmostEqual(run(dict(empty, always=1), "GPU")["rent"], 730 * self.p["gpu"])
        self.assertIsNone(run(empty, "GPU")["unit"])
        self.assertEqual(workload(dict(self.p, conversion=0))["saved"], 0)

    def test_private_paths_are_paired_and_outside_git(self):
        with self.assertRaises(ValueError):
            build(HERE / "inputs.yaml")
        with self.assertRaises(ValueError):
            build(HERE / "inputs.yaml", HERE)


class WorkbookTests(unittest.TestCase):
    def test_pilot_rates_zero_the_live_api_npv(self):
        groups, _ = load(HERE / "inputs.yaml")
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            dest = root / "calculated"
            dest.mkdir()
            create(groups, root / NAME, False)
            recalculate(root / NAME, dest, root / "profile")
            saved = load_workbook(dest / NAME, data_only=True)
            self.assertEqual(saved["Results"]["C21"].value, "None")
            for row, limit in enumerate((354614, 709228, 1063842), 40):
                self.assertEqual(saved["Fleet"][f"C{row}"].value, limit)
                self.assertEqual(saved["Fleet"][f"E{row}"].value, "None")
            # Feed the full-precision threshold cells back into the editable base rates.
            book = load_workbook(dest / NAME)
            rows = [c.row for c in book["Inputs"]["B"] if c.value == "Completed without a person"]
            self.assertEqual(len(rows), len(TASKS))
            for letter, row in zip("CDE", rows):
                book["Inputs"][f"E{row}"] = saved["Results"][letter+"64"].value
            changed = root / "threshold.xlsx"
            book.save(changed)
            recalculate(changed, dest, root / "profile")
            result = load_workbook(dest / changed.name, data_only=True)["Results"]
            self.assertAlmostEqual(result["D7"].value, 0)
            self.assertAlmostEqual(result["F64"].value, 1)

    def test_private_build_and_live_volume_edit(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            doc = yaml.safe_load((HERE / "inputs.yaml").read_text())
            doc["inputs"]["Support"]["support_volume"]["value"] = 7000
            path = root / "private example.yaml"
            path.write_text(yaml.safe_dump(doc, sort_keys=False))
            subprocess.run([HERE.parents[1] / "tools" / "build.sh", "--case", HERE.name,
                            "--inputs", path.name, "--output-dir", "output"], cwd=root, check=True)
            saved = root / "output" / NAME
            before = load_workbook(saved, data_only=True)["Results"]
            self.assertEqual(before["C18"].value, 21000)
            self.assertEqual(before["E11"].value, 1)
            book = load_workbook(saved)
            inputs = book["Inputs"]
            row = next(cell.row for cell in inputs["B"] if cell.value == "Support requests")
            inputs[f"E{row}"] = 500000
            changed = root / "changed.xlsx"
            book.save(changed)
            dest = root / "recalculated"
            dest.mkdir()
            recalculate(changed, dest, root / "profile")
            _, scenarios = load(path)
            for params in scenarios.values():
                params["support_volume"] = 500000
            verify(dest / changed.name, scenarios)
            after = load_workbook(dest / changed.name, data_only=True)["Results"]
            for cell in ("C64", "D64", "E64", "F64"):
                self.assertNotEqual(before[cell].value, after[cell].value)
            for cell in ("E11", "E14", "E10", "E7"):  # GPU count, rent, unit cost, NPV
                self.assertNotEqual(before[cell].value, after[cell].value)


if __name__ == "__main__":
    unittest.main()

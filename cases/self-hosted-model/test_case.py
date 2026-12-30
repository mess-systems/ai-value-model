"""Run with python3 -m unittest discover -s cases/self-hosted-model."""
from pathlib import Path
import subprocess
import tempfile
import unittest

from openpyxl import load_workbook
import yaml

from build import HERE, NAME, build, recalculate, verify
from economics import capacity, crossover, gpu_count, load, run, vary, workload


class ModelTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.p = load(HERE / "inputs.yaml")[1]["b"]

    def test_capacity_reserves_headroom_and_splits_lengths(self):
        self.assertAlmostEqual(capacity(937, 300, 0.25), 2.3425)
        self.assertAlmostEqual(capacity(256, 300, 0.25), 0.64)
        # Coincident peak, two long tasks with different answer lengths, one short.
        demand = (6000*.20*300/256 + 3000*.15*220/256 + 11000*.25*300/937) / (20*3600*.75)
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
        for n, cheaper in [(326899, False), (326900, True), (403974, True), (403975, False)]:
            p = vary(self.p, "volume", n / 20000)
            self.assertEqual(run(p, "GPU")["unit"] < run(p, "API")["unit"], cheaper)
        for n in (355525, 355526):
            p = vary(self.p, "volume", n / 20000)
            self.assertEqual(run(p, "GPU")["npv"] > run(p, "API")["npv"], n == 355526)

    def test_no_crossover_even_with_more_gpus(self):
        self.assertIsNone(crossover(100, 50, 0.5, 100, 1))
        self.assertIsNone(crossover(100, 0, 0.5, 60, 1))
        w = workload(self.p)
        self.assertIsNone(crossover(w["volume"], w["api"], w["demand"], 730*self.p["gpu"], 1))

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
            for cell in ("E11", "E14", "E10", "E7"):  # GPU count, rent, unit cost, NPV
                self.assertNotEqual(before[cell].value, after[cell].value)


if __name__ == "__main__":
    unittest.main()

import contextlib
import io
import os
from pathlib import Path
import sys
import tempfile
import unittest

os.environ["MPLBACKEND"] = "Agg"
import matplotlib.pyplot as plt
import numpy as np
from openpyxl import load_workbook
from pyDecision.algorithm import (
    ahp_method, critic_method, dematel_method, entropy_method, gra_method,
    promethee_ii, topsis_method, vikor_method,
)

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "examples"))
import ahp
import entropy
import gra
import topsis
from _shared import CRITERIA, DATA, DIRECTIONS, SITES, WEIGHTS, export, ranked_rows

QUIET = {"graph": False, "verbose": False}


class EvaluationTests(unittest.TestCase):
    def assert_weights(self, weights, count):
        self.assertEqual(weights.shape, (count,))
        self.assertTrue(np.isfinite(weights).all())
        self.assertTrue((weights >= 0).all())
        self.assertAlmostEqual(float(weights.sum()), 1.0)

    def test_ahp_exact_ratios_and_cr(self):
        for n in (3, 5, 8):
            values = np.arange(1, n + 1, dtype=float)
            matrix = values[:, None] / values
            for method in ("mean", "geometric", "max_eigen"):
                with self.subTest(n=n, method=method):
                    weights, cr = ahp_method(matrix, wd=method)
                    self.assert_weights(weights, n)
                    np.testing.assert_allclose(weights, values / values.sum(), atol=1e-12)
                    self.assertAlmostEqual(cr, 0.0, places=12)
        matrix = np.array([[1, 9, 1/9], [1/9, 1, 9], [9, 1/9, 1]], dtype=float)
        _, cr = ahp_method(matrix, wd="max_eigen")
        self.assertAlmostEqual(cr, ((1 + 9 + 1/9) - 3) / 2 / 0.58)
        self.assertGreater(cr, 0.1)

    def test_entropy_equal_information_and_cost_direction(self):
        matrix = np.array([[1., 4.], [2., 2.], [4., 1.]])
        weights = entropy_method(matrix, ("max", "min"))
        self.assert_weights(weights, 2)
        # 倒数成本与收益成比例，概率同为 1/7、2/7、4/7（忽略官方 epsilon）。
        np.testing.assert_allclose(weights, [0.5, 0.5], atol=1e-8)
        second = np.array([[1., 1.], [2., 2.], [4., 4.], [9., 9.]])
        benefit = entropy_method(second, ("max", "max"))
        mixed = entropy_method(second, ("max", "min"))
        divergence = []
        for column in (second[:, 0], 1 / second[:, 1]):
            probabilities = column / column.sum()
            divergence.append(1 + np.dot(probabilities, np.log(probabilities)) / np.log(len(column)))
        np.testing.assert_allclose(mixed, divergence / np.sum(divergence), atol=1e-8)
        self.assertFalse(np.allclose(benefit, mixed))

    def test_topsis_exact_distance_and_direction(self):
        # A=(4,1), B=(1,4), 两列范数相同，0.75/0.25 的距离比例可手算。
        matrix = np.array([[4., 1.], [1., 4.]])
        w = [0.75, 0.25]
        np.testing.assert_allclose(topsis_method(matrix, w, ("max", "min"), **QUIET), [1, 0])
        np.testing.assert_allclose(topsis_method(matrix, w, ("max", "max"), **QUIET), [0.75, 0.25])
        np.testing.assert_allclose(topsis_method(matrix, w, ("min", "max"), **QUIET), [0, 1])

    def test_gra_exact_coefficients_and_direction(self):
        matrix = np.array([[4., 1.], [1., 4.]])
        w = [0.75, 0.25]
        # epsilon=0.5 时，理想端系数 1，最差端 1/3；上游再除以 2 个方案。
        np.testing.assert_allclose(gra_method(matrix, ("max", "min"), w, **QUIET), [1/2, 1/6])
        np.testing.assert_allclose(gra_method(matrix, ("max", "max"), w, **QUIET), [5/12, 1/4])
        np.testing.assert_allclose(gra_method(matrix, ("min", "max"), w, **QUIET), [1/6, 1/2])

    def test_shape_changes_and_sample_ranking(self):
        fourth = np.array([7., 8., 5., 9.])
        for matrix, directions in (
            (DATA[:3, :2], DIRECTIONS[:2]),
            (DATA, DIRECTIONS),
            (np.column_stack((DATA, fourth)), (*DIRECTIONS, "max")),
        ):
            m, n = matrix.shape
            weights = entropy_method(matrix, directions)
            self.assert_weights(weights, n)
            for scores, upper in (
                (topsis_method(matrix, weights, directions, **QUIET), 1),
                (gra_method(matrix, directions, weights, **QUIET), 1/m),
            ):
                self.assertEqual(scores.shape, (m,))
                self.assertTrue(np.isfinite(scores).all())
                self.assertTrue(((scores >= 0) & (scores <= upper + 1e-12)).all())
        self.assertEqual([row[0] for row in ranked_rows(["A", "B", "C"], np.array([0.7, 0.7, 0.1]))],
                         [1, 1, 3])

    def test_critic_opposing_normalized_columns(self):
        matrix = np.array([[1., 1.], [2., 2.], [3., 3.]])
        weights = critic_method(matrix, ("max", "min"))
        self.assert_weights(weights, 2)
        np.testing.assert_allclose(weights, [0.5, 0.5], atol=1e-9)

    def test_dematel_one_way_influence(self):
        matrix = np.array([[0., 2., 0.], [0., 0., 0.], [0., 0., 0.]])
        # X²=0，所以总影响为 X；第一个指标影响第二个，第三个孤立。
        with contextlib.redirect_stdout(io.StringIO()):
            prominence, relation, weights = dematel_method(matrix)
        plt.close("all")
        np.testing.assert_allclose(prominence, [1, 1, 0])
        np.testing.assert_allclose(relation, [1, -1, 0])
        np.testing.assert_allclose(weights, [0.5, 0.5, 0])
        self.assert_weights(weights, 3)

    def test_vikor_and_promethee_ii_dominance(self):
        X = np.array([[4., 1.], [1., 4.]])
        w = [0.75, 0.25]
        s, r, q, solution = vikor_method(X, w, ("max", "min"), **QUIET)
        for result, expected in ((s, 1), (r, 0.75), (q, 1)):
            np.testing.assert_allclose(result, [[1, 0], [2, expected]])
        self.assertEqual(solution[0, 0], 1)
        X[:, 1] *= -1
        zeros = [0, 0]
        result = promethee_ii(X, w, zeros, zeros, zeros, ["t1", "t1"], verbose=False)
        np.testing.assert_allclose(result, [[1, 1], [2, -1]])

    def test_excel_exports_match_python(self):
        outputs = [
            (ahp, "指标权重", 2, [0.5, 0.25, 0.25]),
            (entropy, "指标权重", 3, entropy_method(DATA, DIRECTIONS)),
            (topsis, "方案排名", 3, np.sort(topsis_method(DATA, WEIGHTS, DIRECTIONS, **QUIET))[::-1]),
            (gra, "方案排名", 3, np.sort(gra_method(DATA, DIRECTIONS, WEIGHTS, **QUIET))[::-1]),
        ]
        with tempfile.TemporaryDirectory(dir=ROOT / "tests") as folder:
            for module, name, column, expected in outputs:
                with self.subTest(example=module.__name__), contextlib.redirect_stdout(io.StringIO()):
                    path = module.main(Path(folder))
                    workbook = load_workbook(path, read_only=True, data_only=True)
                    try:
                        rows = list(workbook[name].values)[1:]
                        values = [row[column - 1] for row in rows]
                        self.assertTrue(np.isfinite(values).all())
                        np.testing.assert_allclose(values, expected)
                        if module is not ahp:
                            header, *input_rows = list(workbook["评价矩阵"].values)
                            self.assertEqual(header, ("方案", *CRITERIA))
                            self.assertEqual(tuple(row[0] for row in input_rows), SITES)
                            np.testing.assert_allclose([row[1:] for row in input_rows], DATA)
                        self.assertFalse(any(cell.data_type == "e" for sheet in workbook for row in sheet for cell in row))
                    finally:
                        workbook.close()

    def test_export_rejects_nonfinite_results(self):
        with tempfile.TemporaryDirectory(dir=ROOT / "tests") as folder:
            for value in (float("nan"), float("inf")):
                with self.assertRaisesRegex(ValueError, "NaN 或 Inf"):
                    export("invalid.xlsx", {"结果": (("分数",), [(value,)])}, Path(folder))
            self.assertFalse((Path(folder) / "invalid.xlsx").exists())


if __name__ == "__main__":
    unittest.main()

"""从临时 Excel 工作簿验证指标配置及正向化。"""
import importlib.util
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import numpy as np
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("evaluate_methods", ROOT / "results/evaluate_methods.py")
evaluate = importlib.util.module_from_spec(spec)
spec.loader.exec_module(evaluate)


class OrientationTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory(dir=ROOT / "results")
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / "input.xlsx"

    def evaluate(self, indicators, rows, configurations):
        book = Workbook()
        data = book.active
        data.title = "原始数据"
        data.append(["方案", *indicators])
        for i, row in enumerate(rows, 1):
            data.append([f"P{i}", *row])
        sheet = book.create_sheet(evaluate.SETTINGS_SHEET)
        sheet.append(evaluate.SETTINGS_COLUMNS)
        for config in configurations:
            sheet.append(config)
        book.save(self.path)
        book.close()
        _, names, headers, directions, values = evaluate.read_data(self.path, "原始数据")
        return evaluate.preprocess(values, directions, headers, names)

    def test_mixed_types_and_settings_order(self):
        columns = ["GDP", "污染指数", "温度", "湿度"]
        rows = [[100, 20, 25, 50], [150, 15, 20, 35], [200, 10, 35, 70]]
        config = [("湿度", "区间型", None, 40, 60), ("温度", "中间型", 25),
                  ("污染指数", "极小型"), ("GDP", "极大型")]
        result, checks = self.evaluate(columns, rows, config)
        np.testing.assert_allclose(result, [[0, 0, 1, 1], [.5, .5, .5, .5], [1, 1, 0, 0]])
        self.assertEqual(checks["指标类型"].tolist(), ["极大型", "极小型", "中间型", "区间型"])
        self.assertEqual(checks.at[2, "最优值"], 25)
        self.assertEqual((checks.at[3, "区间下限"], checks.at[3, "区间上限"]), (40, 60))
        print("构造数据 [GDP, 污染指数, 温度, 湿度]", rows)
        print("正向化矩阵", result.tolist())

    def test_individual_types_and_constant_cases(self):
        variants = [
            (("指标", "极大型"), [[2], [4]], [[0], [1]]),
            (("指标", "极小型"), [[2], [4]], [[1], [0]]),
            (("指标", "中间型", 25), [[25], [25]], [[1], [1]]),
            (("指标", "区间型", None, 40, 60), [[40], [50], [60]], [[1], [1], [1]]),
            (("指标", "区间型", None, 50, 50), [[40], [50], [60]], [[0], [1], [0]]),
            (("指标", "极大型"), [[5], [5]], [[0], [0]]),
        ]
        for config, rows, expected in variants:
            with self.subTest(config=config):
                result, _ = self.evaluate(["指标"], rows, [config])
                np.testing.assert_allclose(result, expected)

    def test_invalid_configurations(self):
        invalid = [
            ([("指标", "中间型")], "最优值"),
            ([("指标", "中间型", "abc")], "最优值"),
            ([("指标", "区间型", None, 40)], "区间上限"),
            ([("指标", "区间型", None, 60, 40)], "下限不能大于"),
            ([("其他", "极大型")], "配置不匹配"),
            ([("指标", "未知类型")], "指标类型无效"),
            ([("指标", "极大型"), ("指标", "极小型")], "重复配置"),
        ]
        for config, message in invalid:
            with self.subTest(config=config), self.assertRaisesRegex(ValueError, message):
                self.evaluate(["指标"], [[2], [4]], config)

    def test_invalid_data(self):
        for value in (None, "坏值", True, "Inf"):
            with self.subTest(value=value), self.assertRaisesRegex(ValueError, "Excel 第 2 行／指标"):
                self.evaluate(["指标"], [[value], [4]], [("指标", "极大型")])

    def test_legacy_and_constant_entropy(self):
        result, _ = evaluate.preprocess(np.array([[0., 0.], [2., 2.]]),
                                        ["max", "min"], ["收益", "成本"], ["A", "B"])
        np.testing.assert_array_equal(result, [[0, 1], [1, 0]])
        weights, entropy, _ = evaluate.entropy_weights(np.array([[1., 0.], [1., 1.]]))
        np.testing.assert_array_equal(weights, [0, 1])
        self.assertEqual(entropy[0], 1)


if __name__ == "__main__":
    unittest.main()

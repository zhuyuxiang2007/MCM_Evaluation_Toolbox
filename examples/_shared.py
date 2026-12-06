"""水处理站选址的模拟数据和通用展示逻辑。"""
from math import isfinite
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font

SITES = ("北区", "东区", "南区", "西区")
CRITERIA = ("日处理能力（吨）", "建设费用（百万元）", "供水可靠性（%）")
DIRECTIONS = ("max", "min", "max")
DATA = np.array([[125, 60, 96], [150, 75, 98], [110, 48, 94], [140, 55, 97]], dtype=float)
WEIGHTS = np.array([0.4, 0.3, 0.3])
RESULTS = Path(__file__).resolve().parents[1] / "results"


def ranked_rows(labels, scores):
    """按原始规则降序展示，完全相同的分数并列。"""
    order = np.argsort(-scores, kind="stable")
    rank = 0
    previous = None
    for position, idx in enumerate(order, 1):
        score = float(scores[idx])
        if score != previous:
            rank = position
        yield rank, labels[idx], score
        previous = score


def export(filename, sheets, output_dir=RESULTS):
    """保存 Python 已计算的数值及其输入。已有同名示例结果会更新。"""
    output_dir.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, (headers, rows) in sheets.items():
        sheet = workbook.create_sheet(title)
        sheet.append(headers)
        for row in rows:
            values = [value.item() if isinstance(value, np.generic) else value for value in row]
            if any(isinstance(value, float) and not isfinite(value) for value in values):
                raise ValueError(f"工作表 {title} 第 {sheet.max_row + 1} 行包含 NaN 或 Inf")
            sheet.append(values)
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            sheet.column_dimensions[cell.column_letter].width = 27
        sheet.freeze_panes = "B2"
        sheet.auto_filter.ref = sheet.dimensions
    path = output_dir / filename
    workbook.save(path)
    print(path)
    return path


def evaluation_input():
    return ("方案", *CRITERIA), zip(SITES, *DATA.T)


def criteria_input(weights=None):
    if weights is None:
        return ("指标", "方向"), zip(CRITERIA, DIRECTIONS)
    return ("指标", "方向", "权重"), zip(CRITERIA, DIRECTIONS, weights)
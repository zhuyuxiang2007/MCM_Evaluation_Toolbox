"""从 data/ 读取题目数据，在 results/ 导出可复核的组合评价实验。"""
from datetime import datetime, timedelta, timezone
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from scipy.stats import rankdata

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "data.xlsx"
SHEET = "数据（直接读取）"
AHP_FILE = ROOT / "data" / "AHP判断矩阵.xlsx"
INPUT_SHEET = "判断矩阵输入"
SETTINGS_SHEET = "指标设置"
SETTINGS_COLUMNS = ("指标名称", "指标类型", "最优值", "区间下限", "区间上限")
INDICATOR_TYPES = ("极大型", "极小型", "中间型", "区间型")
RHO = 0.5
CR_LIMIT = 0.1
# RI 沿用当前 pyDecision 5.1.8 的 ahp_method 表，索引为矩阵阶数。
RI = (0, 0, 0, 0.58, 0.90, 1.12, 1.24, 1.32, 1.41,
      1.45, 1.49, 1.51, 1.48, 1.56, 1.57, 1.59)
METHODS = ("AHP-GRA", "AHP-TOPSIS", "熵权-GRA", "熵权-TOPSIS")


def read_data(path, sheet_name, direction_map=None):
    """保留原始表值，同时检查列名、唯一方案名和指标数值。"""
    if not path.is_file():
        raise FileNotFoundError(f"缺少原始数据文件 {path}")
    with pd.ExcelFile(path, engine="openpyxl") as book:
        if sheet_name not in book.sheet_names:
            raise ValueError(f"工作表 {sheet_name!r} 不存在，可选 {book.sheet_names}")
        raw = pd.read_excel(book, sheet_name=sheet_name, header=None, keep_default_na=False)
        if direction_map is None:
            direction_map = read_indicator_settings(book)
    if raw.shape[0] < 3 or raw.shape[1] < 2:
        raise ValueError("需要表头、至少两个方案和至少一个指标")
    headers = [str(value).strip() for value in raw.iloc[0]]
    if any(not name for name in headers) or len(set(headers)) != len(headers):
        raise ValueError("表头有空白或重复，请检查首行")
    indicators = headers[1:]
    if set(indicators) != set(direction_map):
        missing = set(indicators) - set(direction_map)
        extra = set(direction_map) - set(indicators)
        raise ValueError(f"指标方向配置不匹配。缺少 {sorted(missing)}，多余 {sorted(extra)}")
    directions = [direction_map[name] for name in indicators]
    raw = raw.iloc[1:].reset_index(drop=True)
    raw.columns = headers
    names = raw.iloc[:, 0].astype("string").str.strip()
    if names.isna().any() or names.eq("").any() or names.duplicated().any():
        raise ValueError("第一列方案标识存在空白或重复")
    values = raw[indicators].apply(pd.to_numeric, errors="coerce").to_numpy(dtype=float)
    invalid = ~np.isfinite(values) | raw[indicators].map(
        lambda value: isinstance(value, (bool, np.bool_))
    ).to_numpy(dtype=bool)
    if invalid.any():
        locations = [f"Excel 第 {i+2} 行／{indicators[j]}" for i, j in np.argwhere(invalid)]
        raise ValueError("发现缺失、非数值或非有限值，请核对 " + "、".join(locations[:20]))
    return raw, names.to_list(), indicators, directions, values


def read_indicator_settings(book):
    """读取指标配置，保留 Excel 行号供参数校验报错。"""
    if SETTINGS_SHEET not in book.sheet_names:
        raise ValueError(f"缺少 {SETTINGS_SHEET!r} 工作表")
    settings = pd.read_excel(book, sheet_name=SETTINGS_SHEET, keep_default_na=False)
    if tuple(settings.columns) != SETTINGS_COLUMNS:
        raise ValueError(f"指标设置表头应为 {'、'.join(SETTINGS_COLUMNS)}")
    configurations = {}
    for row, (name, kind, target, lower, upper) in enumerate(
        settings.itertuples(index=False, name=None), 2
    ):
        if all(value == "" for value in (name, kind, target, lower, upper)):
            continue
        if not isinstance(name, str) or not name.strip():
            raise ValueError(f"指标设置第 {row} 行缺少指标名称")
        name = name.strip()
        if name in configurations:
            raise ValueError(f"指标设置第 {row} 行重复配置指标 {name}")
        location = f"指标设置第 {row} 行／{name}"
        if kind not in INDICATOR_TYPES:
            raise ValueError(f"{location} 的指标类型无效，应为 {'、'.join(INDICATOR_TYPES)}")
        parameters = {
            "中间型": ((target, "最优值"),),
            "区间型": ((lower, "区间下限"), (upper, "区间上限")),
        }.get(kind, ())
        values = tuple(finite_parameter(value, label, location) for value, label in parameters)
        if kind == "区间型" and values[0] > values[1]:
            raise ValueError(f"{location} 的区间下限不能大于区间上限")
        configurations[name] = (kind, *values)
    return configurations


def finite_parameter(value, label, location):
    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{location} 的{label}须填写有限数值") from exc
    if isinstance(value, (bool, np.bool_)) or not np.isfinite(number):
        raise ValueError(f"{location} 的{label}须填写有限数值")
    return number


def maximize(column, low, high):
    return (column - low) / (high - low) if high > low else np.zeros_like(column)


def minimize(column, low, high):
    return (high - column) / (high - low) if high > low else np.zeros_like(column)


def distance_score(distance):
    """以样本最大偏差为尺度。所有距离为零时，所有方案均达到理想条件。"""
    largest = distance.max()
    return 1 - distance / largest if largest > 0 else np.ones_like(distance)


def target_score(column, target):
    return distance_score(np.abs(column - target))


def interval_score(column, lower, upper):
    return distance_score(np.maximum(np.maximum(lower - column, column - upper), 0))


def preprocess(values, directions, indicators, names):
    """返回同形的 [0, 1] 得分和检查表，兼容旧的 max/min 配置。"""
    low = values.min(axis=0)
    high = values.max(axis=0)
    span = high - low
    if not np.isfinite(span).all():
        raise ValueError("极差溢出，请检查原始数量级")
    if len(directions) != len(indicators):
        raise ValueError("指标与配置数量不一致")
    z = np.empty_like(values, dtype=float)
    checks = []
    for j, indicator in enumerate(indicators):
        column = values[:, j]
        spec = directions[j]
        if isinstance(spec, str):
            spec = ({"max": "极大型", "min": "极小型"}.get(spec, spec),)
        kind, *params = spec
        target = lower = upper = None
        with np.errstate(over="raise", invalid="raise"):
            try:
                if kind == "极大型":
                    z[:, j] = maximize(column, low[j], high[j])
                elif kind == "极小型":
                    z[:, j] = minimize(column, low[j], high[j])
                elif kind == "中间型" and len(params) == 1:
                    target = finite_parameter(params[0], "最优值", indicator)
                    z[:, j] = target_score(column, target)
                elif kind == "区间型" and len(params) == 2:
                    lower = finite_parameter(params[0], "区间下限", indicator)
                    upper = finite_parameter(params[1], "区间上限", indicator)
                    if lower > upper:
                        raise ValueError(f"{indicator} 的区间下限不能大于区间上限")
                    z[:, j] = interval_score(column, lower, upper)
                else:
                    raise ValueError(f"{indicator} 的指标类型或参数无效：{spec}")
            except FloatingPointError as exc:
                raise ValueError(f"{indicator} 的正向化发生数值溢出，请检查数量级") from exc
        q1, q3 = np.quantile(column, [0.25, 0.75])
        iqr = q3 - q1
        extreme = ((column < q1 - 1.5 * iqr) | (column > q3 + 1.5 * iqr)) if iqr > 0 else column != q1
        checks.append({
            "指标": indicator, "指标类型": kind, "最优值": target, "区间下限": lower,
            "区间上限": upper, "最小值": low[j], "最大值": high[j],
            "零值数": int(np.count_nonzero(column == 0)),
            "负值数": int(np.count_nonzero(column < 0)), "常数列": bool(span[j] == 0),
            "正向化后无差异": bool(np.ptp(z[:, j]) == 0),
            "IQR疑似异常方案（保留）": "、".join(name for name, flagged in zip(names, extreme) if flagged),
        })
    return z, pd.DataFrame(checks)


def create_ahp_template(path, indicators):
    """只创建新模板。矩阵输入区全部留空，示例写在另一页。"""
    book = Workbook()
    ws = book.active
    ws.title = INPUT_SHEET
    ws.append(["行指标 / 列指标", *indicators])
    for i, name in enumerate(indicators, 2):
        ws.cell(i, 1, name)
        for j in range(2, len(indicators) + 2):
            ws.cell(i, j).fill = PatternFill("solid", fgColor="FFF2CC" if j > i else "E7EDF2")
    guide = book.create_sheet("填写说明与示例")
    for row in [
        ["填写位置", "只填黄色上三角。灰色区留空，程序补对角线 1 和下三角倒数。"],
        ["方向", "每格比较行指标相对列指标的重要性。行更重要填 1～9，列更重要填其倒数。"],
        ["1、3、5、7、9", "依次为同等、略、明显、强烈、极端重要。"],
        ["2、4、6、8", "用于两个相邻判断等级之间。"],
        ["倒数写法", "建议在 Excel 输入 =1/3，或将单元格设为文本后写 1/3。不要输入日期。"],
        ["一致性", "CR 小于 0.10 才采用 AHP 权重。示例区域不参与计算。"],
        [],
        ["仅供理解", "指标甲", "指标乙", "指标丙"],
        ["指标甲", 1, 2, 6], ["指标乙", 0.5, 1, 3], ["指标丙", 1/6, 1/3, 1],
    ]:
        guide.append(row)
    style_workbook(book)
    guide.column_dimensions["B"].width = 72
    save_new_workbook(book, path)


def read_ahp_matrix(path, indicators):
    """将黄色区域的 Saaty 标度读成完整互反方阵，空模板返回 None。"""
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if INPUT_SHEET not in book.sheetnames:
            raise ValueError(f"缺少 {INPUT_SHEET} 工作表")
        rows = list(book[INPUT_SHEET].values)
    finally:
        book.close()
    n = len(indicators)
    if (len(rows) != n + 1 or any(len(row) != n + 1 for row in rows)
            or tuple(rows[0][1:]) != tuple(indicators)
            or [row[0] for row in rows[1:]] != list(indicators)):
        raise ValueError("判断矩阵维度、指标标签或排序与数据表不符，请用对应模板")
    triangle = [(i, j, rows[i+1][j+1]) for i in range(n) for j in range(i+1, n)]
    if any(rows[i+1][j+1] not in (None, "") for i in range(n) for j in range(i+1)):
        raise ValueError("对角线和下三角由程序生成，请清空灰色区域")
    if all(value in (None, "") for _, _, value in triangle):
        if triangle:
            return None
    scale = np.r_[np.arange(1, 10), 1 / np.arange(2, 10)]
    matrix = np.eye(n)
    for i, j, value in triangle:
        cell = f"{indicators[i]} / {indicators[j]}"
        try:
            if value is None or isinstance(value, bool):
                raise ValueError
            # 支持 Excel 数值与文本分数。公式读取 Excel 保存的计算值。
            if isinstance(value, str) and "/" in value:
                a, b = value.strip().split("/")
                value = float(a) / float(b)
            else:
                value = float(value)
            matches = np.flatnonzero(np.isclose(scale, value, rtol=1e-7, atol=0))
            if matches.size == 0:
                raise ValueError
        except (TypeError, ValueError, ZeroDivisionError) as exc:
            raise ValueError(f"{cell} 缺失或不是 1–9 标度及其倒数") from exc
        matrix[i, j] = scale[matches[0]]
        matrix[j, i] = 1 / matrix[i, j]
    return matrix


def ahp(matrix):
    """用主特征向量赋权。CI 衡量主特征值偏离阶数，CR 将其与 RI 比较。"""
    n = matrix.shape[0]
    if (matrix.shape != (n, n) or not 1 <= n < len(RI) or not np.isfinite(matrix).all()
            or (matrix <= 0).any() or not np.allclose(matrix.diagonal(), 1)
            or not np.allclose(matrix * matrix.T, 1)):
        raise ValueError("AHP 需要 RI 支持范围内的正互反方阵")
    eigenvalues, eigenvectors = np.linalg.eig(matrix)
    index = eigenvalues.real.argmax()
    eigenvalue = eigenvalues[index]
    vector = eigenvectors[:, index]
    if abs(eigenvalue.imag) > 1e-10 or np.max(np.abs(vector.imag)) > 1e-10:
        raise ValueError("主特征对出现显著虚部")
    largest = float(eigenvalue.real)
    if largest < n - 1e-9:
        raise ValueError("最大特征值异常")
    ci = max(largest - n, 0) / (n - 1) if n > 1 else 0.0
    ri = RI[n]
    cr = ci / ri if ri else None
    w = vector.real / vector.real.sum()
    validate_weights(w)
    return w, largest, ci, ri, cr


def entropy_weights(z):
    """p 是列内比例。定义 0·ln(0)=0，恒定列赋零差异。"""
    total = z.sum(axis=0)
    p = np.divide(z, total, out=np.zeros_like(z), where=total > 0)
    logs = np.zeros_like(p)
    np.log(p, out=logs, where=p > 0)
    entropy = np.clip(-(p * logs).sum(axis=0) / np.log(z.shape[0]), 0, 1)
    entropy[np.ptp(z, axis=0) == 0] = 1
    divergence = 1 - entropy
    if divergence.sum() <= 1e-12:
        raise ValueError("所有指标均无有效差异，无法计算熵权")
    w = divergence / divergence.sum()
    validate_weights(w)
    return w, entropy, divergence


def validate_weights(w):
    if not np.isfinite(w).all() or (w < 0).any() or not np.isclose(w.sum(), 1):
        raise ValueError("权重必须有限、非负且和为 1")


def gra(z, w, rho):
    """以各列最大值作为参考序列，使用全矩阵最小与最大绝对差。"""
    if not 0 < rho <= 1:
        raise ValueError("GRA 分辨系数须在 (0, 1] 内")
    reference = z.max(axis=0)
    delta = np.abs(reference - z)
    smallest, largest = delta.min(), delta.max()
    coefficients = ((smallest + rho * largest) / (delta + rho * largest)
                    if largest else np.ones_like(delta))
    # 关联度是逐指标加权和，不再除以方案数。
    return coefficients @ w, reference, delta, coefficients


def topsis(z, w):
    """以同一正向矩阵为起点，列向量归一化后再乘权重。"""
    norms = np.linalg.norm(z, axis=0)
    normalized = np.divide(z, norms, out=np.zeros_like(z), where=norms > 0)
    weighted = normalized * w
    positive, negative = weighted.max(axis=0), weighted.min(axis=0)
    d_plus = np.linalg.norm(weighted - positive, axis=1)
    d_minus = np.linalg.norm(weighted - negative, axis=1)
    distance = d_plus + d_minus
    # 两理想点重合时所有方案并列，贴近度原公式无定义。
    scores = np.divide(d_minus, distance, out=np.full_like(distance, 0.5), where=distance > 0)
    return scores, normalized, weighted, positive, negative, d_plus, d_minus


def rank_results(names, scores, **details):
    if (scores.shape != (len(names),) or not np.isfinite(scores).all()
            or (scores < -1e-12).any() or (scores > 1 + 1e-12).any()):
        raise ValueError("得分尺寸或数值异常")
    # 并列名次用于建模解释。展示名次以原始顺序打破完全同分，保证唯一。
    rank = rankdata(-scores, method="min").astype(int)
    unique = rankdata(-scores, method="ordinal")
    if sorted(unique.tolist()) != list(range(1, len(names) + 1)):
        raise ValueError("展示名次不完整")
    return pd.DataFrame({"方案": names, "综合得分": scores, "并列名次": rank,
                         "展示名次": unique, **details})


def evaluate_pair(z, w, names, indicators, prefix, frames):
    g, reference, delta, coefficients = gra(z, w, RHO)
    t, normalized, weighted, positive, negative, dp, dm = topsis(z, w)
    frames[f"{prefix}-GRA"] = rank_results(names, g).sort_values("展示名次")
    frames[f"{prefix}-TOPSIS"] = rank_results(names, t, 正理想距离=dp, 负理想距离=dm).sort_values("展示名次")
    frames[f"{prefix}-理想解"] = pd.DataFrame({
        "指标": indicators, "权重": w, "正理想解": positive, "负理想解": negative,
    })
    frames[f"{prefix}-TOPSIS加权矩阵"] = matrix_frame(names, indicators, weighted)
    if "GRA关联系数" not in frames:
        frames["GRA参考序列"] = pd.DataFrame({"指标": indicators, "参考值": reference})
        frames["GRA绝对差"] = matrix_frame(names, indicators, delta)
        frames["GRA关联系数"] = matrix_frame(names, indicators, coefficients)
        frames["TOPSIS向量标准化"] = matrix_frame(names, indicators, normalized)
    return {f"{prefix}-GRA": g, f"{prefix}-TOPSIS": t}


def matrix_frame(names, indicators, matrix):
    result = pd.DataFrame(matrix, columns=indicators)
    result.insert(0, "方案", names)
    return result


def compare_rankings(names, scores):
    rank_table = pd.DataFrame({"方案": names})
    average_ranks = {}
    for method, values in scores.items():
        rank_table[method] = rankdata(-values, method="min").astype(int)
        average_ranks[method] = rankdata(-values, method="average")
    # Spearman 等于并列平均名次上的 Pearson 相关；全并列时相关无定义。
    correlations = pd.DataFrame(average_ranks).corr().rename_axis("方法").reset_index()
    if len(scores) > 1:
        rank_table["最大名次差"] = rank_table[list(scores)].max(axis=1) - rank_table[list(scores)].min(axis=1)
    return rank_table, correlations


def style_workbook(book):
    for ws in book:
        ws.freeze_panes = "B2"
        for cell in ws[1]:
            cell.font = Font(name="Calibri", bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="233B50")
            ws.column_dimensions[cell.column_letter].width = 24


def save_new_workbook(book, path):
    with path.open("xb") as target:
        book.save(target)


def write_results(frames, out):
    timestamp = datetime.now(timezone(timedelta(hours=8))).strftime("%Y%m%d_%H%M%S_%f")
    path = out / f"评价实验_{timestamp}.xlsx"
    book = Workbook()
    book.remove(book.active)
    for title, frame in frames.items():
        ws = book.create_sheet(title)
        ws.append(list(frame.columns))
        for row in frame.itertuples(index=False, name=None):
            values = [None if pd.isna(value) else value for value in row]
            ws.append(values)
            # 文本按原样保存，防止原始标签或文本被识别为工作簿公式。
            for cell, value in zip(ws[ws.max_row], values):
                if isinstance(value, str):
                    cell.data_type = "s"
        ws.auto_filter.ref = ws.dimensions
    style_workbook(book)
    save_new_workbook(book, path)
    return path


def ahp_experiment(indicators, frames):
    if not AHP_FILE.exists():
        create_ahp_template(AHP_FILE, indicators)
    diagnostics = {"状态": "待填写", "最大特征值": None, "CI": None, "RI": None, "CR": None}
    weights = None
    try:
        matrix = read_ahp_matrix(AHP_FILE, indicators)
        if matrix is None:
            status = f"待填写 {AHP_FILE.name} 的黄色上三角区域"
        else:
            frames["AHP完整判断矩阵"] = matrix_frame(indicators, indicators, matrix)
            candidate, largest, ci, ri, cr = ahp(matrix)
            diagnostics.update({"最大特征值": largest, "CI": ci, "RI": ri, "CR": cr})
            if cr is not None and cr >= CR_LIMIT:
                status = f"一致性未通过，CR={cr:.6f}，请调整判断矩阵"
            else:
                status = "一致性通过" if cr is not None else "低阶矩阵，CR 不适用"
                weights = candidate
    except (ValueError, OSError, np.linalg.LinAlgError) as exc:
        status = f"AHP 暂停：{exc}"
    diagnostics["状态"] = status
    diagnostics["CR阈值（严格小于）"] = CR_LIMIT
    frames["AHP权重及一致性检验"] = pd.DataFrame([diagnostics])
    frames["AHP指标权重"] = pd.DataFrame({
        "指标": indicators, "权重": weights if weights is not None else [None] * len(indicators),
    })
    print(status)
    return weights


def main():
    raw, names, indicators, directions, values = read_data(DATA, SHEET)
    print(f"已读取 {DATA.name} / {SHEET}：{len(names)} 个方案，{len(indicators)} 个指标")
    z, checks = preprocess(values, directions, indicators, names)
    frames = {"原始数据": raw, "数据预处理结果": matrix_frame(names, indicators, z),
              "数据检查": checks}
    print(checks.to_string(index=False))
    subjective = ahp_experiment(indicators, frames)
    objective, h, d = entropy_weights(z)
    frames["熵权法权重"] = pd.DataFrame({"指标": indicators, "信息熵": h, "差异系数": d, "权重": objective})
    scores = {}
    if subjective is not None:
        scores.update(evaluate_pair(z, subjective, names, indicators, "AHP", frames))
    else:
        for method in METHODS[:2]:
            frames[method] = pd.DataFrame({"状态": ["待 AHP 判断矩阵填写且 CR 通过"]})
    scores.update(evaluate_pair(z, objective, names, indicators, "熵权", frames))
    ranks, correlation = compare_rankings(names, scores)
    frames["四种方法排名对照"] = ranks.reindex(columns=["方案", *METHODS, "最大名次差"])
    frames["排名相关性分析"] = correlation.set_index("方法").reindex(index=METHODS, columns=METHODS).rename_axis("方法").reset_index()
    frames["计算说明"] = pd.DataFrame([
        ("输入工作表", SHEET),
        ("共享预处理", "按指标设置处理。极大／极小用极差归一化；中间／区间用 1−距离／最大距离，零距离列得 1。"),
        ("熵权", "按列求占比，零概率项记零，常数列差异系数为零。"),
        ("AHP", "最大特征向量归一化，RI 沿用 pyDecision 5.1.8 表。"),
        ("GRA", f"各列最大值为参考，全矩阵极差求关联系数，分辨系数 {RHO}，灰色关联度直接加权求和。"),
        ("TOPSIS", "共享预处理后按列向量归一化，再加权并计算理想距离。距离和为零时并列记 0.5。"),
        ("排名", "同分共享并列名次；展示名次按输入顺序打破同分。相关性采用并列平均名次。"),
        ("排名最大差", "只在本次已完成的方法之间比较，待算项留空。"),
        ("空白相关系数", "该方法尚未完成，或其名次无变化导致相关无定义。"),
    ], columns=["项目", "说明"])
    path = write_results(frames, ROOT / "results")
    print(f"熵权之和 {objective.sum():.12f}")
    for method, values in scores.items():
        top = "、".join(name for name, value in zip(names, values) if value == values.max())
        print(f"{method}：首位 {top}，得分范围 {values.min():.6f}–{values.max():.6f}")
    print(f"结果保存到 {path}")


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError) as error:
        raise SystemExit(f"运行停止：{error}") from error

"""TOPSIS 向量归一化后，以到两个理想点的距离评价各方案。"""
from pyDecision.algorithm import topsis_method

from _shared import DATA, DIRECTIONS, RESULTS, SITES, WEIGHTS, criteria_input, evaluation_input, export, ranked_rows


def main(output_dir=RESULTS):
    # 权重排在方向之前。min 列由官方函数反向选择正、负理想值。
    scores = topsis_method(DATA, WEIGHTS, DIRECTIONS, graph=False, verbose=False)
    rows = list(ranked_rows(SITES, scores))
    print(rows)
    return export("topsis.xlsx", {
        "评价矩阵": evaluation_input(),
        "指标配置": criteria_input(WEIGHTS),
        "方案排名": (("并列名次", "方案", "相对接近度"), rows),
    }, output_dir)


if __name__ == "__main__":
    main()
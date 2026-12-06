"""GRA 比较按方向归一化后的方案与理想序列的接近程度。"""
from pyDecision.algorithm import gra_method

from _shared import DATA, DIRECTIONS, RESULTS, SITES, WEIGHTS, criteria_input, evaluation_input, export, ranked_rows

EPSILON = 0.5


def main(output_dir=RESULTS):
    # 官方接口先接收方向，再接收权重。保留返回分值的原始尺度。
    scores = gra_method(DATA, DIRECTIONS, WEIGHTS, epsilon=EPSILON, graph=False, verbose=False)
    rows = list(ranked_rows(SITES, scores))
    print(rows)
    return export("gra.xlsx", {
        "评价矩阵": evaluation_input(),
        "指标配置": criteria_input(WEIGHTS),
        "分辨系数": (("epsilon",), [(EPSILON,)]),
        "方案排名": (("并列名次", "方案", "官方灰色关联度"), rows),
    }, output_dir)


if __name__ == "__main__":
    main()
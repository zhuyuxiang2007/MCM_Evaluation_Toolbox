"""以独立的两两判断矩阵估计选址指标权重。"""
import numpy as np
from pyDecision.algorithm import ahp_method

from _shared import CRITERIA, RESULTS, export

# 行指标相对列指标的重要性。方向和原始评价数据不进入这个矩阵。
PAIRWISE = np.array([[1, 2, 2], [1/2, 1, 1], [1/2, 1, 1]], dtype=float)


def main(output_dir=RESULTS):
    weights, cr = ahp_method(PAIRWISE, wd="max_eigen")
    print("指标权重", dict(zip(CRITERIA, weights.tolist())), "CR", cr)
    return export("ahp.xlsx", {
        "判断矩阵": (("行指标", *CRITERIA), zip(CRITERIA, *PAIRWISE.T)),
        "指标权重": (("指标", "权重"), zip(CRITERIA, weights)),
        "一致性": (("方法", "CR"), [("max_eigen", float(cr))]),
    }, output_dir)


if __name__ == "__main__":
    main()
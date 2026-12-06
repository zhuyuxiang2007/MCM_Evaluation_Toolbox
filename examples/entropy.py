"""从模拟方案的指标离散度估计客观权重。"""
from pyDecision.algorithm import entropy_method

from _shared import CRITERIA, DATA, DIRECTIONS, RESULTS, criteria_input, evaluation_input, export


def main(output_dir=RESULTS):
    # 原函数对 min 列使用带微小常数的倒数，直接传入正的原始费用。
    weights = entropy_method(DATA, DIRECTIONS)
    print("指标权重", dict(zip(CRITERIA, weights.tolist())))
    return export("entropy.xlsx", {
        "评价矩阵": evaluation_input(),
        "指标权重": criteria_input(weights),
    }, output_dir)


if __name__ == "__main__":
    main()
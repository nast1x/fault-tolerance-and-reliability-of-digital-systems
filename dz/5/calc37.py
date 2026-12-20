from decimal import Decimal
from itertools import product

# вариант 37
p = [Decimal("0.82"), Decimal("0.91"), Decimal("0.89"),
     Decimal("0.90"), Decimal("0.81")]
q = [1 - v for v in p]


def works(x):
    # S = (x1 ∨ x2) ∧ (x3 ∨ x4) ∧ x5
    x1, x2, x3, x4, x5 = x
    return bool((x1 or x2) and (x3 or x4) and x5)


def state_prob(x):
    r = Decimal(1)
    for xi, pi, qi in zip(x, p, q):
        r *= pi if xi else qi
    return r


def enumeration():
    states = [(x, state_prob(x), works(x)) for x in product((0, 1), repeat=5)]
    pc = sum((pr for _, pr, ok in states if ok), Decimal(0))
    return states, pc


def folding():
    p12 = 1 - q[0] * q[1]
    p34 = 1 - q[2] * q[3]
    return p12, p34, p12 * p34 * p[4]


def fmt(v, n=5):
    return f"{v:.{n}f}".replace(".", ",")


if __name__ == "__main__":
    states, pc1 = enumeration()
    p12, p34, pc2 = folding()
    assert sum((pr for _, pr, _ in states), Decimal(0)) == 1
    assert pc1 == pc2

    print("x1 x2 x3 x4 x5      P(Hj)      система")
    for x, pr, ok in states:
        print(" ".join(map(str, x)), f"{pr:.9f}", "работоспособна" if ok else "отказ")
    print("работоспособных состояний:", sum(ok for _, _, ok in states))
    print("P12 =", fmt(p12), "P34 =", fmt(p34))
    print("Pc (перебор) =", fmt(pc1, 9), "≈", fmt(pc1))
    print("Pc (свёртка) =", fmt(pc2, 9), "≈", fmt(pc2))
    print("ΔP =", fmt(abs(pc1 - pc2)))
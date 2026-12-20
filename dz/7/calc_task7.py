from math import exp, floor, log, log10

LAM = {1: 1.80e-4, 2: 4.00e-4, 3: 5.50e-4, 4: 3.75e-4, 5: 3.20e-4}
T0 = 500.0
K = 0.20
LAM5 = LAM[5]


def p_elem(lam, t):
    return exp(-lam * t)


def p_hot(lam, t):
    p = p_elem(lam, t)
    return 1.0 - (1.0 - p) ** 2


def p_light(lam, t, k):
    if k == 0.0:
        return p_cold(lam, t)
    lam0 = k * lam
    return p_elem(lam, t) * (1.0 + (lam / lam0) * (1.0 - p_elem(lam0, t)))


def p_cold(lam, t):
    return p_elem(lam, t) * (1.0 + lam * t)


def p_tmr(lam, t):
    p = p_elem(lam, t)
    return 3.0 * p ** 2 - 2.0 * p ** 3


def t_single(lam):
    return 1.0 / lam


def t_hot(lam):
    return 1.5 / lam


def t_light(lam, k):
    return 1.0 / lam + 1.0 / (lam * (1.0 + k))


def t_cold(lam):
    return 2.0 / lam


def t_tmr(lam):
    return 5.0 / (6.0 * lam)


def t_cross(lam):
    return log(2.0) / lam


def p_group(a, b):
    return 1.0 - (1.0 - a) * (1.0 - b)


def p_system(p1, p2, p3, p4, p5):
    return p_group(p1, p2) * p_group(p3, p4) * p5


def fmt(x, n=6):
    if x == 0.0:
        return "0"
    d = max(0, n - 1 - int(floor(log10(abs(x)))))
    return f"{x:.{d}f}".replace(".", ",")


def main():
    p = {i: p_elem(lam, T0) for i, lam in LAM.items()}
    q = {i: 1.0 - v for i, v in p.items()}
    p12, p34 = p_group(p[1], p[2]), p_group(p[3], p[4])
    pc0 = p_system(p[1], p[2], p[3], p[4], p[5])
    qc0 = 1.0 - pc0

    print(f"1. Исходная схема, t0 = {T0:.0f} ч")
    for i in range(1, 6):
        print(f"   lambda{i}*t0 = {LAM[i] * T0:.4f}; "
              f"p{i} = {fmt(p[i])}; q{i} = {fmt(q[i])}")
    print(f"   P12 = {fmt(p12)}; P34 = {fmt(p34)}")
    print(f"   Pc = {fmt(pc0)}; Qc = {fmt(qc0)}")
    print(f"   Tср элемента 5 = {fmt(t_single(LAM5))} ч")

    ways = [
        ("а) нагруженный резерв", p_hot(LAM5, T0), t_hot(LAM5)),
        ("б) облегчённый резерв", p_light(LAM5, T0, K), t_light(LAM5, K)),
        ("в) ненагруженный резерв", p_cold(LAM5, T0), t_cold(LAM5)),
        ("г) мажоритарный 2 из 3", p_tmr(LAM5, T0), t_tmr(LAM5)),
    ]

    print("2-4. Резервирование элемента 5")
    result = []
    for name, p_uch, t_sr in ways:
        pc = p_system(p[1], p[2], p[3], p[4], p_uch)
        qc = 1.0 - pc
        gain = qc0 / qc
        result.append((name, p_uch, t_sr, pc, qc, gain))
        print(f"   {name}: Pуч = {fmt(p_uch)}; Tср = {fmt(t_sr)} ч; "
              f"Pc = {fmt(pc)}; Qc = {fmt(qc)}; W = {fmt(gain)}")

    print("5. Способы по возрастанию Pуч")
    for row in sorted(result, key=lambda r: r[1]):
        print(f"   Pуч = {fmt(row[1])} — {row[0]}")
    print(f"   Tср(2 из 3) / Tср(один) = {fmt(t_tmr(LAM5) / t_single(LAM5))}")
    print(f"   Точка пересечения кривых: t = {fmt(t_cross(LAM5))} ч")


if __name__ == "__main__":
    main()
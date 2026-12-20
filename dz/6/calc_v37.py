# -*- coding: utf-8 -*-
"""Задание 6, вариант 37. Статистический анализ наработки до отказа (n = 104).
Группировка (неравные интервалы), оценки f*, P*, lambda* (две версии),
выбор закона по виду зависимостей + CV + сравнение 5 законов по AIC и D,
ММП с доверительными интервалами, вероятностная бумага, критерий К-С
с параметрическим бутстрэпом и поправкой Стефенса."""

from pathlib import Path
import numpy as np
from scipy import optimize, special, stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

OUT = Path(__file__).resolve().parent
plt.rcParams.update({
    "font.family": "serif", "font.serif": ["Times New Roman", "DejaVu Serif"],
    "font.size": 12, "axes.labelsize": 13, "legend.fontsize": 10,
    "figure.dpi": 150, "savefig.dpi": 150,
})

# ---------- 1. Исходные данные ----------
DATA = np.array([
    21.5, 30.5, 34.5, 49.8, 56.1, 60.6, 84.1, 84.6,
    107.2, 117.3, 122.3, 137.1, 154.0, 162.8, 194.6, 226.4,
    231.7, 233.4, 241.0, 292.9, 324.1, 360.8, 414.8, 470.2,
    485.5, 508.1, 589.8, 591.8, 613.8, 664.2, 666.3, 747.8,
    749.6, 882.6, 927.0, 929.2, 1029.3, 1178.9, 1217.3, 1222.1,
    1367.3, 1440.7, 1512.8, 1579.4, 1719.8, 1786.7, 1793.6, 1802.3,
    1881.2, 2029.3, 2122.9, 2148.7, 2223.1, 2357.5, 2425.8, 2532.1,
    2603.6, 2736.1, 2878.5, 3098.0, 3225.9, 3301.0, 3318.8, 3459.1,
    3477.7, 3633.6, 3966.2, 4024.2, 4053.7, 4063.1, 4081.3, 4125.4,
    4175.2, 4308.8, 4956.9, 5261.7, 5346.9, 5751.2, 5829.3, 6150.1,
    6219.0, 6274.1, 7046.4, 7238.5, 7693.6, 8193.9, 8411.3, 8565.8,
    8601.4, 9078.8, 9226.5, 9823.5, 9967.0, 10178.6, 10579.1, 11976.9,
    12019.5, 12083.0, 15463.5, 19292.8, 21503.4, 23674.9, 29675.2, 56055.0,
])
N = DATA.size
LN_SUM = float(np.log(DATA).sum())
T_SUM = float(DATA.sum()); T_MEAN = float(DATA.mean())
T_MIN, T_MAX = float(DATA.min()), float(DATA.max())
SIGMA_S = float(DATA.std(ddof=1)); V_STAR = SIGMA_S / T_MEAN
MEDIAN = float(np.median(DATA))

# ---------- 2. Группировка ----------
K_STURGES = 1.0 + 3.322 * np.log10(N)
H_EQ = (T_MAX - T_MIN) / 8.0
N_FIRST_EQ = int(np.sum(DATA < H_EQ))
EDGES = np.array([0, 250, 500, 1000, 2000, 4000, 8000, 16000, 32000, 64000], float)
H_J = np.diff(EDGES)
N_J = np.histogram(DATA, bins=EDGES)[0]
N_START = N - np.concatenate(([0], np.cumsum(N_J)[:-1]))
N_AVG = N_START - N_J / 2.0
F_STAR = N_J / (N * H_J)
P_STAR = N_START / N
LAM_STAR = N_J / (N_START * H_J)          # классическая (N в начале)
LAM_STAR_AVG = N_J / (N_AVG * H_J)        # уточнённая (N среднее)
NORM_CHECK = float(np.sum(F_STAR * H_J))  # = 1
MIDS = (EDGES[:-1] + EDGES[1:]) / 2.0

# ---------- 3. Функции законов ----------
def w_P(t, b, th):   return np.exp(-(np.asarray(t, float) / th) ** b)
def w_cdf(t, b, th): return 1.0 - w_P(t, b, th)
def w_pdf(t, b, th):
    t = np.asarray(t, float)
    return b / th * (t / th) ** (b - 1.0) * np.exp(-(t / th) ** b)
def w_lam(t, b, th):
    t = np.asarray(t, float)
    return b / th * (t / th) ** (b - 1.0)

def weibull_mle(t):
    t = np.asarray(t, float); lt = np.log(t); m = lt.mean()
    def eq(b):
        w = t ** b
        return float(np.dot(w, lt) / w.sum() - 1.0 / b - m)
    b = optimize.brentq(eq, 0.05, 5.0, xtol=1e-12)
    th = float(np.mean(t ** b) ** (1.0 / b))
    return b, th

def ks_stats(t, cdf):
    ts = np.sort(np.asarray(t, float)); n = ts.size
    F = cdf(ts); i = np.arange(1, n + 1)
    Dp = float(np.max(i / n - F)); Dm = float(np.max(F - (i - 1) / n))
    return max(Dp, Dm), Dp, Dm

# ---------- 4. ММП для пяти законов ----------
FITS = {}
# экспоненциальный
LAM_E = 1.0 / T_MEAN
lnL_E = -N * np.log(T_MEAN) - N
FITS["Экспоненциальный"] = dict(k=1, lnL=lnL_E, par=f"λ={LAM_E:.6e}",
    cdf=lambda t: 1 - np.exp(-LAM_E * t), v=1.0)
# Вейбулл
BETA, THETA = weibull_mle(DATA)
lnL_W = N * np.log(BETA) - N * BETA * np.log(THETA) + (BETA - 1) * LN_SUM - N
G1 = special.gamma(1 + 1 / BETA); G2 = special.gamma(1 + 2 / BETA)
V_W = float(np.sqrt(G2 / G1 ** 2 - 1))
FITS["Вейбулла"] = dict(k=2, lnL=lnL_W, par=f"β={BETA:.4f}; θ={THETA:.1f}",
    cdf=lambda t: w_cdf(t, BETA, THETA), v=V_W)
# Рэлея
SIG2_R = float(np.sum(DATA ** 2) / (2 * N)); SIG_R = np.sqrt(SIG2_R)
lnL_R = LN_SUM - N * np.log(SIG2_R) - N
V_R = float(np.sqrt(4 / np.pi - 1))
FITS["Рэлея"] = dict(k=1, lnL=lnL_R, par=f"σ={SIG_R:.1f}",
    cdf=lambda t: 1 - np.exp(-np.asarray(t, float) ** 2 / (2 * SIG2_R)), v=V_R)
# гамма
S_G = np.log(T_MEAN) - LN_SUM / N
ALPHA_G = optimize.brentq(lambda a: np.log(a) - special.digamma(a) - S_G, 1e-3, 100)
THETA_G = T_MEAN / ALPHA_G
lnL_G = ((ALPHA_G - 1) * LN_SUM - N * ALPHA_G - N * ALPHA_G * np.log(THETA_G)
         - N * special.gammaln(ALPHA_G))
FITS["Гамма"] = dict(k=2, lnL=lnL_G, par=f"α={ALPHA_G:.4f}; θ={THETA_G:.1f}",
    cdf=lambda t: special.gammainc(ALPHA_G, np.asarray(t, float) / THETA_G),
    v=float(1 / np.sqrt(ALPHA_G)))
# нормальный
MU_N = T_MEAN; SIG_N = float(DATA.std(ddof=0))
lnL_N = -N * np.log(SIG_N) - 0.5 * N * np.log(2 * np.pi) - 0.5 * N
NEG_MASS = float(special.ndtr(-MU_N / SIG_N))
FITS["Нормальный"] = dict(k=2, lnL=lnL_N, par=f"μ={MU_N:.1f}; σ={SIG_N:.1f}",
    cdf=lambda t: special.ndtr((np.asarray(t, float) - MU_N) / SIG_N),
    v=float(SIG_N / MU_N))
for nm, f in FITS.items():
    f["AIC"] = 2 * f["k"] - 2 * f["lnL"]
    f["D"] = ks_stats(DATA, f["cdf"])[0]
AIC_MIN = min(f["AIC"] for f in FITS.values())
for f in FITS.values():
    f["dAIC"] = f["AIC"] - AIC_MIN
BEST_AIC = min(FITS, key=lambda nm: FITS[nm]["AIC"])
BEST_D = min(FITS, key=lambda nm: FITS[nm]["D"])
D_AIC_GW = FITS["Гамма"]["AIC"] - FITS["Вейбулла"]["AIC"]
# критерий отношения правдоподобия H0: beta=1 (экспоненциальный)
LR_B1 = 2 * (lnL_W - lnL_E); P_LR_B1 = float(stats.chi2.sf(LR_B1, 1))

# производные показатели Вейбулла
T_SR = THETA * G1
SIGMA_W = THETA * np.sqrt(G2 - G1 ** 2)
CV_W = SIGMA_W / T_SR
T90 = THETA * (-np.log(0.9)) ** (1 / BETA)
P1000 = float(w_P(1000, BETA, THETA)); PYEAR = float(w_P(8760, BETA, THETA))

# ---------- 5. Графический метод ----------
I = np.arange(1, N + 1)
F_MED = (I - 0.3) / (N + 0.4)
X = np.log(DATA); Y = np.log(-np.log(1 - F_MED))
BETA_GR, B0 = np.polyfit(X, Y, 1)
THETA_GR = float(np.exp(-B0 / BETA_GR))
R_PAPER = float(np.corrcoef(X, Y)[0, 1])
DELTA_BETA = abs(BETA - BETA_GR) / BETA * 100
DELTA_THETA = abs(THETA - THETA_GR) / THETA * 100

# ---------- 6. Критерий К-С ----------
D_W, DP_W, DM_W = ks_stats(DATA, FITS["Вейбулла"]["cdf"])
D_E, DP_E, DM_E = ks_stats(DATA, FITS["Экспоненциальный"]["cdf"])
SQRTN_D_W = np.sqrt(N) * D_W
F0_W = w_cdf(DATA, BETA, THETA)
KS_I = I; KS_T = DATA; KS_F0 = F0_W
KS_LEFT = (I - 1) / N; KS_RIGHT = I / N
KS_DP = KS_RIGHT - KS_F0; KS_DM = KS_F0 - KS_LEFT

def bootstrap_exp(n, B, rng, chunk=2000):
    out = np.empty(B); i1 = np.arange(1, n + 1) / n; i0 = np.arange(n) / n
    for s in range(0, B, chunk):
        b = min(chunk, B - s)
        x = rng.exponential(1.0, (b, n)); x.sort(axis=1)
        lam = 1.0 / x.mean(axis=1, keepdims=True)
        F = 1 - np.exp(-x * lam)
        out[s:s + b] = np.maximum((i1 - F).max(axis=1), (F - i0).max(axis=1))
    return out

def bootstrap_weib(n, B, rng, b0, th0):
    Ds = np.empty(B); bs = np.empty(B); ths = np.empty(B)
    for b in range(B):
        x = th0 * rng.weibull(b0, n)
        bb, tt = weibull_mle(x)
        bs[b], ths[b] = bb, tt
        Ds[b] = ks_stats(x, lambda t: w_cdf(t, bb, tt))[0]
    return Ds, bs, ths

B_EXP, B_WEIB = 100000, 10000
RNG = np.random.default_rng(42)
DS_E = bootstrap_exp(N, B_EXP, RNG)
DS_W, BS_W, THS_W = bootstrap_weib(N, B_WEIB, RNG, BETA, THETA)
DCR_E = float(np.quantile(DS_E, 0.95)); DCR_W = float(np.quantile(DS_W, 0.95))
P_E = float((1 + np.sum(DS_E >= D_E)) / (B_EXP + 1))
P_W = float((1 + np.sum(DS_W >= D_W)) / (B_WEIB + 1))
CI_BETA = np.quantile(BS_W, [0.025, 0.975])
CI_THETA = np.quantile(THS_W, [0.025, 0.975])
DCR_CLASSIC = 1.36 / np.sqrt(N)
D_STEPHENS_E = D_E * (np.sqrt(N) + 0.26 + 0.5 / np.sqrt(N))  # крит. 1.094 при α=0.05

# ---------- 7. Графики ----------
TT = np.linspace(1.0, 64000.0, 4000)



def fig_density():
    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.bar(EDGES[:-1], F_STAR, width=H_J, align="edge", color="#cfe2f3",
           edgecolor="navy", lw=1.0, label="Статистическая оценка f*(t)")
    ax.plot(TT, w_pdf(TT, BETA, THETA), "r-", lw=2,
            label=f"Вейбулл (ММП): β={BETA:.2f}, θ={THETA:.0f} ч")
    ax.plot(TT, LAM_E * np.exp(-LAM_E * TT), "g--", lw=1.5,
            label="Экспоненциальный (отвергнут)")
    ax.set_xlim(0, 64000); ax.set_ylim(0, 8.2e-4)
    ax.set_xlabel("Наработка t, ч"); ax.set_ylabel("f*(t), 1/ч")
    ax.grid(alpha=0.3); ax.legend()
    fig.tight_layout(); fig.savefig(OUT / "fig2_density.png"); plt.close(fig)

def fig_p():
    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.step(EDGES, np.append(P_STAR, 0.0), where="post", color="navy", lw=1.8,
            label="Эмпирическая P*(t)")
    ax.plot(TT, w_P(TT, BETA, THETA), "r-", lw=2, label="Вейбулл (ММП)")
    ax.plot(TT, np.exp(-LAM_E * TT), "g--", lw=1.5, label="Экспоненциальный (отвергнут)")
    ax.set_xlim(0, 64000); ax.set_ylim(0, 1.02)
    ax.set_xlabel("Наработка t, ч"); ax.set_ylabel("P*(t)")
    ax.grid(alpha=0.3); ax.legend()
    fig.tight_layout(); fig.savefig(OUT / "fig3_p.png"); plt.close(fig)

def fig_lambda():
    fig, ax = plt.subplots(figsize=(10, 5.5))
    for j in range(H_J.size):
        ax.plot([max(EDGES[j], 20.0), EDGES[j + 1]], [LAM_STAR_AVG[j]] * 2,
                color="navy", lw=2)
        ax.plot([MIDS[j]], [LAM_STAR[j]], "s", color="green", ms=4)
    ax.plot([], [], color="navy", lw=2, label="λ*(t) по N среднему")
    ax.plot([], [], "s", color="green", ms=4, label="λ*(t) по N в начале")
    ax.plot(TT, w_lam(TT, BETA, THETA), "r-", lw=2, label="Вейбулл (ММП)")
    ax.axhline(LAM_E, color="g", ls="--", lw=1.5, label="Экспоненциальный λ=const")
    ax.set_xscale("log"); ax.set_yscale("log"); ax.set_xlim(20, 64000)
    ax.set_xlabel("Наработка t, ч (лог. шкала)")
    ax.set_ylabel("λ*(t), 1/ч (лог. шкала)")
    ax.grid(alpha=0.3, which="both"); ax.legend()
    fig.tight_layout(); fig.savefig(OUT / "fig4_lambda.png"); plt.close(fig)

def fig_paper():
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.scatter(X, Y, c="green", s=25, zorder=5,
               label="Эмпирические точки (медианные ранги)")
    xs = np.sort(X)
    ax.plot(xs, BETA_GR * xs + B0, "r--", lw=2,
            label=f"МНК: β*={BETA_GR:.2f}, θ*={THETA_GR:.0f} ч (r={R_PAPER:.3f})")
    ax.plot(xs, BETA * xs - BETA * np.log(THETA), "b-", lw=1.5,
            label=f"ММП: β={BETA:.2f}, θ={THETA:.0f} ч")
    ax.set_xlabel("x = ln t"); ax.set_ylabel("y = ln[−ln(1 − F*)]")
    ax.grid(alpha=0.3); ax.legend()
    fig.tight_layout(); fig.savefig(OUT / "fig5_paper.png"); plt.close(fig)

def fig_cdf():
    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.step(np.concatenate(([0.0], DATA)), np.concatenate(([0.0], I / N)),
            where="post", color="navy", lw=1.5, label="Эмпирическая F_n(t)")
    ax.plot(TT, w_cdf(TT, BETA, THETA), "r-", lw=2, label="Вейбулл (ММП)")
    ax.plot(TT, 1 - np.exp(-LAM_E * TT), "g--", lw=1.5, label="Экспоненциальный")
    if KS_DP.max() >= KS_DM.max():
        k = int(KS_DP.argmax()); y1, y2 = KS_F0[k], (k + 1) / N
    else:
        k = int(KS_DM.argmax()); y1, y2 = k / N, KS_F0[k]
    ax.annotate("", xy=(DATA[k], y1), xytext=(DATA[k], y2),
                arrowprops=dict(arrowstyle="<->", color="k"))
    ax.text(DATA[k] + 250, (y1 + y2) / 2, f"D_n={D_W:.3f}")
    ax.set_xlim(0, 16000); ax.set_ylim(0, 1.02)
    ax.set_xlabel("Наработка t, ч"); ax.set_ylabel("F(t)")
    ax.grid(alpha=0.3); ax.legend()
    fig.tight_layout(); fig.savefig(OUT / "fig6_cdf.png"); plt.close(fig)

if __name__ == "__main__":
    print(f"n={N}, Σt={T_SUM:.1f}, t̄={T_MEAN:.2f}, v*={V_STAR:.4f}, нормировка={NORM_CHECK:.6f}")
    for nm, f in FITS.items():
        print(f"{nm:18s} {f['par']:24s} lnL={f['lnL']:.2f} AIC={f['AIC']:.2f} "
              f"ΔAIC={f['dAIC']:.2f} D={f['D']:.4f}")
    print(f"Лучший по AIC: {BEST_AIC}; по D: {BEST_D}; ΔAIC(гамма−Вейбулл)={D_AIC_GW:.2f}")
    print(f"Вейбулл ММП: β={BETA:.4f} CI{CI_BETA}, θ={THETA:.1f} CI{CI_THETA}")
    print(f"LR β=1: {LR_B1:.2f}, p={P_LR_B1:.2e}")
    print(f"Бумага: β*={BETA_GR:.4f}, θ*={THETA_GR:.1f}, r={R_PAPER:.4f}")
    print(f"К-С Вейбулл: D={D_W:.5f}, Dкр={DCR_W:.5f}, p={P_W:.3f}, √n·D={SQRTN_D_W:.3f}")
    print(f"К-С экспон.: D={D_E:.5f}, Dкр={DCR_E:.5f}, p={P_E:.5f}, Стефенс D*={D_STEPHENS_E:.3f}")
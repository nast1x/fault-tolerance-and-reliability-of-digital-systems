# -*- coding: utf-8 -*-
"""Генератор отчёта Word: задание 6, вариант 37 (оформление как в лаб. №4).
Формулы — нативные уравнения Word (OMML), строятся внутри файла, без latex2mathml,
lxml и MML2OMML.XSL. Зависимости: numpy, scipy, matplotlib, python-docx.
Запуск: python make_report_v37.py  (рядом calc_v37.py)."""

from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import parse_xml
import calc_v37 as c

HERE = Path(__file__).resolve().parent
SHOW_KS_TABLE = True

# ================= LaTeX -> OMML (без внешних библиотек) =================
MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

_SYM = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ", "upsilon": "υ", "phi": "φ",
    "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "cdot": "⋅", "times": "×", "div": "÷", "pm": "±", "mp": "∓",
    "approx": "≈", "ne": "≠", "neq": "≠", "le": "≤", "leq": "≤",
    "ge": "≥", "geq": "≥", "ll": "≪", "gg": "≫", "propto": "∝", "infty": "∞",
    "partial": "∂", "nabla": "∇", "in": "∈", "cup": "∪", "cap": "∩",
    "to": "→", "rightarrow": "→", "Rightarrow": "⇒", "leftrightarrow": "↔",
    "ldots": "…", "dots": "…", "cdots": "⋯", "prime": "′", "circ": "∘",
    "langle": "⟨", "rangle": "⟩", "vert": "|", "Vert": "‖",
    "quad": "\u2003", "qquad": "\u2003\u2003", ",": "\u2009", ";": "\u2005",
    "!": "", " ": " ", "{": "{", "}": "}", "%": "%", "#": "#", "&": "&",
    "_": "_", "$": "$", "backslash": "\\",
}
_FUNC = {"ln", "log", "lg", "exp", "sin", "cos", "tan", "cot", "sec", "csc",
         "sinh", "cosh", "tanh", "det", "dim", "ker", "deg", "arg", "gcd"}
_LIM = {"max", "min", "sup", "inf", "lim", "limsup", "liminf"}
_NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬",
         "oint": "∮", "bigcup": "⋃", "bigcap": "⋂"}
_ACC = {"hat": "\u0302", "widehat": "\u0302", "bar": "\u0305",
        "overline": "\u0305", "tilde": "\u0303", "widetilde": "\u0303",
        "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308", "check": "\u030c",
        "breve": "\u0306", "acute": "\u0301", "grave": "\u0300"}
_TEXTCMD = {"text", "textrm", "mbox", "mathrm", "operatorname"}


def _esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _run(text, plain=False):
    if text == "":
        return ""
    rpr = "<m:rPr><m:nor/></m:rPr>" if plain else ""
    return ('<m:r>' + rpr + '<m:t xml:space="preserve">' + _esc(text)
            + "</m:t></m:r>")


def _scripts(base, sub, sup):
    base = base or _run("\u200b")
    if sub is not None and sup is not None:
        return (f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub>"
                f"<m:sup>{sup}</m:sup></m:sSubSup>")
    if sub is not None:
        return f"<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>"
    if sup is not None:
        return f"<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>"
    return base


def _lex(s):
    toks, i, n = [], 0, len(s)
    while i < n:
        ch = s[i]
        if ch == "\\":
            j = i + 1
            if j < n and s[j].isalpha():
                k = j
                while k < n and s[k].isalpha():
                    k += 1
                name, i = s[j:k], k
                if name in _TEXTCMD:
                    while i < n and s[i] == " ":
                        i += 1
                    if i < n and s[i] == "{":
                        depth, start, k = 0, i + 1, i
                        while k < n:
                            if s[k] == "{":
                                depth += 1
                            elif s[k] == "}":
                                depth -= 1
                                if depth == 0:
                                    break
                            k += 1
                        toks.append(("text", s[start:k]))
                        i = k + 1
                    else:
                        toks.append(("text", s[i] if i < n else ""))
                        i += 1
                else:
                    toks.append(("cmd", name))
            else:
                toks.append(("cmd", s[j] if j < n else ""))
                i = j + 1
        elif ch in "{}^_":
            toks.append((ch, ch)); i += 1
        elif ch == " ":
            i += 1
        else:
            toks.append(("chr", ch)); i += 1
    return toks


class _P:
    def __init__(self, toks):
        self.t, self.i = toks, 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def take(self):
        tok = self.peek(); self.i += 1; return tok

    # ---- последовательность узлов ----
    def nodes(self, stop=None):
        out = []
        while True:
            kind, val = self.peek()
            if kind is None:
                break
            if stop and kind == stop:
                break
            if kind == "cmd" and val == "right":
                break
            if kind in ("^", "_"):
                self.i += 1
                arg = self.arg()
                if not out:
                    out.append({"plain": None, "xml": "", "sub": None, "sup": None})
                nd = out[-1]
                if nd["plain"] is not None:
                    nd["xml"] = _run(nd["plain"]); nd["plain"] = None
                nd["sub" if kind == "_" else "sup"] = arg
                continue
            k, v = self.atom()
            if k == "txt":
                if out and out[-1]["plain"] is not None \
                        and out[-1]["sub"] is None and out[-1]["sup"] is None:
                    out[-1]["plain"] += v
                else:
                    out.append({"plain": v, "xml": "", "sub": None, "sup": None})
            else:
                out.append({"plain": None, "xml": v, "sub": None, "sup": None})
        return out

    def seq(self, stop=None):
        return _ser(self.nodes(stop))

    # ---- один аргумент ----
    def arg(self):
        k, v = self.atom()
        return _run(v) if k == "txt" else v

    def unit(self):
        kind, _ = self.peek()
        if kind is None or kind == "}" or (kind == "cmd" and _ == "right"):
            return _run(" ")
        k, v = self.atom()
        xml = _run(v) if k == "txt" else v
        sub = sup = None
        while self.peek()[0] in ("^", "_"):
            kk, _v = self.take()
            a = self.arg()
            if kk == "_":
                sub = a
            else:
                sup = a
        return _scripts(xml, sub, sup)

    def delim(self):
        kind, val = self.take()
        if kind == "cmd":
            val = _SYM.get(val, val)
        return "" if val == "." else (val or "")

    def atom(self):
        kind, val = self.take()
        if kind == "{":
            nds = self.nodes(stop="}")
            if self.peek()[0] == "}":
                self.i += 1
            if len(nds) == 1 and nds[0]["plain"] is not None \
                    and nds[0]["sub"] is None and nds[0]["sup"] is None:
                return ("txt", nds[0]["plain"])
            return ("xml", _ser(nds))
        if kind == "text":
            return ("xml", _run(val, True))
        if kind == "chr":
            return ("txt", val)
        if kind == "cmd":
            return self.cmd(val)
        return ("txt", "")

    def cmd(self, name):
        if name in ("frac", "dfrac", "tfrac"):
            a, b = self.arg(), self.arg()
            return ("xml", f"<m:f><m:num>{a}</m:num><m:den>{b}</m:den></m:f>")
        if name == "sqrt":
            a = self.arg()
            return ("xml", '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                           f"<m:deg/><m:e>{a}</m:e></m:rad>")
        if name in _ACC:
            a = self.arg()
            return ("xml", f'<m:acc><m:accPr><m:chr m:val="{_ACC[name]}"/>'
                           f"</m:accPr><m:e>{a}</m:e></m:acc>")
        if name == "left":
            beg = self.delim()
            inner = self.seq()
            end = ""
            if self.peek() == ("cmd", "right"):
                self.i += 1
                end = self.delim()
            return ("xml", '<m:d><m:dPr>'
                    f'<m:begChr m:val="{_esc(beg)}"/>'
                    f'<m:endChr m:val="{_esc(end)}"/>'
                    f"</m:dPr><m:e>{inner}</m:e></m:d>")
        if name in _NARY:
            sub = sup = None
            while self.peek()[0] in ("^", "_"):
                k, _v = self.take()
                a = self.arg()
                if k == "_":
                    sub = a
                else:
                    sup = a
            loc = "subSup" if name in ("int", "iint", "oint") else "undOvr"
            pr = (f'<m:chr m:val="{_NARY[name]}"/><m:limLoc m:val="{loc}"/>'
                  f'<m:subHide m:val="{0 if sub is not None else 1}"/>'
                  f'<m:supHide m:val="{0 if sup is not None else 1}"/>')
            body = self.unit()
            return ("xml", f"<m:nary><m:naryPr>{pr}</m:naryPr>"
                           f"<m:sub>{sub or ''}</m:sub><m:sup>{sup or ''}</m:sup>"
                           f"<m:e>{body}</m:e></m:nary>")
        if name in _LIM:
            if self.peek()[0] == "_":
                self.i += 1
                lim = self.arg()
                return ("xml", f"<m:limLow><m:e>{_run(name, True)}</m:e>"
                               f"<m:lim>{lim}</m:lim></m:limLow>")
            return ("xml", _run(name, True))
        if name in _FUNC:
            return ("xml", _run(name, True))
        if name in _SYM:
            return ("txt", _SYM[name])
        return ("xml", _run(name, True))


def _ser(nds):
    out = []
    for nd in nds:
        base = _run(nd["plain"]) if nd["plain"] is not None else nd["xml"]
        out.append(_scripts(base, nd["sub"], nd["sup"]))
    return "".join(out)


def latex_to_omml(latex):
    inner = _P(_lex(latex)).seq()
    return (f'<m:oMathPara xmlns:m="{MATH_NS}"><m:oMath>{inner}</m:oMath>'
            f"</m:oMathPara>")


# ================= оформление документа =================
SUP = str.maketrans("-0123456789", "⁻⁰¹²³⁴⁵⁶⁷⁸⁹")
def fnum(x, nd=4): return f"{x:.{nd}f}".replace(".", ",")
def sci(x, nd=3):
    m, e = f"{x:.{nd}e}".split("e")
    return m.replace(".", ",") + "·10" + str(int(e)).translate(SUP)
def lnum(x, nd=4): return f"{x:.{nd}f}".replace(".", "{,}")
def lsci(x, nd=4):
    m, e = f"{x:.{nd}e}".split("e")
    return m.replace(".", "{,}") + r" \cdot 10^{" + str(int(e)) + "}"
def pl(n, forms):
    """Согласование существительного с числом: forms=(1, 2-4, 5+)."""
    n = int(round(n)); n100, n10 = n % 100, n % 10
    if 11 <= n100 <= 14: return forms[2]
    if n10 == 1: return forms[0]
    if 2 <= n10 <= 4: return forms[1]
    return forms[2]

doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7)
s.left_margin, s.right_margin = Cm(3), Cm(1.5)
s.top_margin, s.bottom_margin = Cm(2), Cm(2)
st = doc.styles["Normal"]
st.font.name = "Times New Roman"; st.font.size = Pt(14)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
pf = st.paragraph_format
pf.line_spacing = 1.5; pf.space_before = Pt(0); pf.space_after = Pt(0)
pf.first_line_indent = Cm(1.25); pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
cs = doc.styles.add_style("CodeLab", WD_STYLE_TYPE.PARAGRAPH)
cs.font.name = "Courier New"; cs.font.size = Pt(9)
cs.element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")
cs.paragraph_format.line_spacing = 1.0
cs.paragraph_format.space_before = Pt(0); cs.paragraph_format.space_after = Pt(0)
cs.paragraph_format.first_line_indent = Cm(0)
cs.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

def para(t, indent=True):
    p = doc.add_paragraph(t)
    if not indent: p.paragraph_format.first_line_indent = Cm(0)
    return p

def heading(t):
    p = doc.add_paragraph(); p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(12); p.paragraph_format.space_after = Pt(6)
    p.add_run(t).bold = True

def eq(latex):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    try:
        p._p.append(parse_xml(latex_to_omml(latex)))
    except Exception as ex:
        p.add_run(latex)
        print("Формула вставлена текстом:", ex)
    return p

def figure(fn, cap, w=16.0):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run().add_picture(str(c.OUT / fn), width=Cm(w))
    cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.first_line_indent = Cm(0)
    cp.add_run(cap).font.size = Pt(12)

def cell(cl, t, bold=False, size=11):
    cl.text = ""; p = cl.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.line_spacing = 1.0
    r = p.add_run(t); r.bold = bold; r.font.size = Pt(size); r.font.name = "Times New Roman"

# ================= ФОРМУЛЫ =================
para("Основные формулы для статистической оценки показателей надёжности:", indent=False)
para("Число интервалов при группировке наработок (правило Стерджеса):")
eq(r"k = 1 + 3.322\log_{10} n")
para("Статистические оценки плотности распределения, вероятности безотказной работы "
     "и интенсивности отказов на j-м интервале:")
eq(r"f^{*}_{j} = \frac{n_j}{n h_j}")
eq(r"P^{*}_{j} = \frac{N_j}{n}")
eq(r"\lambda^{*}_{j} = \frac{n_j}{N_j h_j}, \quad "
   r"\lambda^{*}_{j,\text{ср}} = \frac{n_j}{N_{\text{ср},j} h_j}, \quad "
   r"N_{\text{ср},j} = N_j - \frac{n_j}{2}")
para("где n_j — число отказов на j-м интервале; h_j — ширина интервала; N_j — число "
     "элементов, исправных к началу интервала; N_ср,j — среднее число исправных на "
     "интервале. Оценка P*_j = N_j/n — это значение ступенчатой функции P*(t) = N(t)/n "
     "на начале j-го интервала (к концу интервала ВБР равна P*_{j+1}); на рисунке 2 "
     "P*(t) изображена постоянной на каждом интервале. Условие нормировки гистограммы "
     "плотности:")
eq(r"\sum_{j} f^{*}_{j} h_j = \sum_{j} \frac{n_j}{n} = 1")
para("Для распределения Вейбулла (θ — параметр масштаба, β — параметр формы):")
eq(r"F(t) = 1 - \exp\left[-\left(\frac{t}{\theta}\right)^{\beta}\right]")
eq(r"P(t) = \exp\left[-\left(\frac{t}{\theta}\right)^{\beta}\right]")
eq(r"f(t) = \frac{\beta}{\theta}\left(\frac{t}{\theta}\right)^{\beta-1}"
   r"\exp\left[-\left(\frac{t}{\theta}\right)^{\beta}\right]")
eq(r"\lambda(t) = \frac{f(t)}{P(t)} = \frac{\beta}{\theta}"
   r"\left(\frac{t}{\theta}\right)^{\beta-1}")
para("Средняя наработка до отказа, среднеквадратичное отклонение, коэффициент "
     "вариации и гамма-процентная наработка:")
eq(r"T_{\text{ср}} = \theta\Gamma\left(1 + \frac{1}{\beta}\right)")
eq(r"\sigma = \theta\sqrt{\Gamma\left(1 + \frac{2}{\beta}\right) - "
   r"\Gamma^{2}\left(1 + \frac{1}{\beta}\right)}, \quad v = \frac{\sigma}{T_{\text{ср}}}")
eq(r"t_{\gamma} = \theta\left(-\ln\gamma\right)^{1/\beta}")
para("Информационный критерий Акаике для сравнения законов (k — число оценённых параметров):")
eq(r"AIC = 2k - 2\ln L")
para("Статистика критерия Колмогорова–Смирнова:")
eq(r"D_n = \sup_{t}\left|F_n(t) - F_0(t)\right|")

# ================= РАСЧЁТ =================
heading("Расчёт:")
heading("1. Исходные данные и группировка наработок")

para(f"Испытания на надёжность однотипных невосстанавливаемых элементов проводились "
     f"до отказа каждого из них. Объём выборки n = {c.N} (полная выборка, без "
     f"цензурирования).")

para(f"Минимальная наработка t_min = {fnum(c.T_MIN,1)} ч, максимальная "
     f"t_max = {fnum(c.T_MAX,1)} ч, медиана = {fnum(c.MEDIAN,1)} ч. Суммарная "
     f"наработка, среднее арифметическое и выборочный коэффициент вариации:")
eq(r"\sum_{i=1}^{n} t_i = " + lnum(c.T_SUM, 1) + r" \text{ ч}")
eq(r"\bar{t} = \frac{1}{n}\sum_{i=1}^{n} t_i = " + lnum(c.T_MEAN, 2) + r" \text{ ч}, \quad "
   r"s = " + lnum(c.SIGMA_S, 1) + r" \text{ ч}, \quad v^{*} = \frac{s}{\bar{t}} = " + lnum(c.V_STAR, 3))
para("По правилу Стерджеса:")
eq(r"k = 1 + 3{,}322\log_{10} " + str(c.N) + r" \approx " + lnum(c.K_STURGES, 2))
para(f"Принимаем k ≈ 8 (правило Стерджеса даёт ориентир {fnum(c.K_STURGES,2)}). Однако "
     f"при равных интервалах (h ≈ {fnum(c.H_EQ,0)} ч) в первый интервал попадает "
     f"{c.N_FIRST_EQ} {pl(c.N_FIRST_EQ, ('наблюдение','наблюдения','наблюдений'))} из "
     f"{c.N} ({c.N_FIRST_EQ/c.N*100:.0f} %), и гистограмма оказывается неинформативной "
     f"из-за тяжёлого правого хвоста выборки. Поэтому использованы 9 интервалов с "
     f"геометрически растущей шириной (удвоение): 250, 250, 500, 1000, 2000, 4000, "
     f"8000, 16000, 32000 ч; границы: 0, 250, 500, 1000, 2000, 4000, 8000, 16000, "
     f"32000, 64000 ч. Число интервалов близко к рекомендации Стерджеса, а удвоение "
     f"ширины необходимо, чтобы последний интервал перекрыл максимальную наработку "
     f"{fnum(c.T_MAX,1)} ч: при равных интервалах шириной 250 ч их потребовалось бы "
     f"более двухсот, и почти все они были бы пустыми. Плотность и интенсивность "
     f"пересчитываются на единицу ширины интервала. Приведены две оценки интенсивности: "
     f"классическая (по числу исправных к началу интервала) и уточнённая (по среднему "
     f"числу исправных, как принято в курсе). Результаты — в таблице 1.")
para("Таблица 1 — Группировка наработок и статистические оценки", indent=False)
hd = ["Интервал, ч", "h_j, ч", "n_j", "N_j", "f*_j, 1/ч", "P*_j",
      "λ*_j (N нач.), 1/ч", "λ*_j (N ср.), 1/ч"]
tb = doc.add_table(rows=1 + c.H_J.size + 1, cols=8); tb.style = "Table Grid"
for j, h in enumerate(hd): cell(tb.rows[0].cells[j], h, True, 10)
for j in range(c.H_J.size):
    r = tb.rows[j + 1].cells
    vals = [f"{int(c.EDGES[j])}–{int(c.EDGES[j+1])}", str(int(c.H_J[j])),
            str(int(c.N_J[j])), str(int(c.N_START[j])), sci(c.F_STAR[j], 3),
            fnum(c.P_STAR[j], 5), sci(c.LAM_STAR[j], 3), sci(c.LAM_STAR_AVG[j], 3)]
    for j2, v in enumerate(vals): cell(r[j2], v, False, 10)
for j, v in enumerate(["Итого", "—", str(c.N), "—", "—", "—", "—", "—"]):
    cell(tb.rows[-1].cells[j], v)
para("Проверка нормировки гистограммы плотности:")
eq(r"\sum_{j} f^{*}_{j} h_j = " + lnum(c.NORM_CHECK, 6))
para("Пример вычисления для первого интервала (n_1 = 19, N_1 = 104, N_ср,1 = 94,5, h_1 = 250 ч):")
eq(r"f^{*}_{1} = \frac{19}{104 \cdot 250} = " + lsci(c.F_STAR[0], 4) + r" \text{ ч}^{-1}")
eq(r"P^{*}_{1} = \frac{104}{104} = 1")
eq(r"\lambda^{*}_{1} = \frac{19}{104 \cdot 250} = " + lsci(c.LAM_STAR[0], 4) +
   r" \text{ ч}^{-1}, \quad \lambda^{*}_{1,\text{ср}} = \frac{19}{94{,}5 \cdot 250} = " +
   lsci(c.LAM_STAR_AVG[0], 4) + r" \text{ ч}^{-1}")
para("Аналогично рассчитываются остальные интервалы (таблица 1).")

heading("2. Статистические оценки f*(t), P*(t), λ*(t)")
figure("fig2_density.png", "Рисунок 1 — Статистическая плотность распределения наработки до отказа")
para("Плотность распределения монотонно убывает с ростом наработки; мода расположена "
     "вблизи нуля.")
figure("fig3_p.png", "Рисунок 2 — Вероятность безотказной работы")
para("Вероятность безотказной работы монотонно уменьшается; наиболее резкий спад "
     "наблюдается на начальных интервалах.")
figure("fig4_lambda.png", "Рисунок 3 — Интервальная оценка интенсивности отказов (логарифмические оси)")
para(f"Обе оценки интенсивности отказов устойчиво убывают: классическая — с "
     f"{sci(c.LAM_STAR[0],3)} до {sci(c.LAM_STAR[-1],3)} ч⁻¹ (в "
     f"{c.LAM_STAR[0]/c.LAM_STAR[-1]:.0f} {pl(c.LAM_STAR[0]/c.LAM_STAR[-1], ('раз','раза','раз'))}), "
     f"уточнённая — с {sci(c.LAM_STAR_AVG[0],3)} до {sci(c.LAM_STAR_AVG[-1],3)} ч⁻¹ (в "
     f"{c.LAM_STAR_AVG[0]/c.LAM_STAR_AVG[-1]:.0f} "
     f"{pl(c.LAM_STAR_AVG[0]/c.LAM_STAR_AVG[-1], ('раз','раза','раз'))}). В логарифмических "
     f"координатах зависимость близка к прямой, что соответствует степенному закону "
     f"λ(t) ∝ t^(β−1) распределения Вейбулла.")

heading("3. Выбор закона распределения")
para(f"Признаки полученных зависимостей: плотность f*(t) убывает, мода при t ≈ 0; "
     f"интенсивность отказов λ*(t) не постоянна и убывает более чем на порядок; "
     f"выборка имеет тяжёлый правый хвост (t_max/t_min ≈ {c.T_MAX/c.T_MIN:.0f}); "
     f"выборочный коэффициент вариации v* = {fnum(c.V_STAR,3)} > 1.")
para("Постоянство λ(t) = λ — признак экспоненциального закона (простейший поток "
     "отказов); здесь он не выполняется. Распределения Рэлея и нормальное имеют "
     "возрастающую интенсивность отказов и моду плотности при t > 0, что противоречит "
     "данным; для нормального закона коэффициент вариации много меньше единицы, а "
     f"при подстановке его параметров {fnum(c.NEG_MASS*100,1)} % вероятностной массы "
     f"лежит в области t < 0, что физически недопустимо для наработки. Экспоненциальный "
     "закон и закон Рэлея — частные случаи распределения Вейбулла при β = 1 и β = 2 "
     "соответственно; оценка β (п. 4) далека от обоих значений. Убывающая интенсивность "
     "характерна для распределения Вейбулла с β < 1 (а также гамма-распределения с "
     "формой α < 1). Для окончательного выбора все пять законов сопоставлены по "
     "логарифму функции правдоподобия, критерию Акаике и статистике Колмогорова–"
     "Смирнова (таблица 2).")
para("Таблица 2 — Сравнение законов распределения (ММП)", indent=False)
PAR_DISP = {
    "Экспоненциальный": f"λ = {sci(c.LAM_E,3)} ч⁻¹",
    "Вейбулла": f"β = {fnum(c.BETA,4)}; θ = {fnum(c.THETA,1)} ч",
    "Рэлея": f"σ = {fnum(c.SIG_R,1)} ч",
    "Гамма": f"α = {fnum(c.ALPHA_G,4)}; θ = {fnum(c.THETA_G,1)} ч",
    "Нормальный": f"μ = {fnum(c.MU_N,1)} ч; σ = {fnum(c.SIG_N,1)} ч",
}
tb2 = doc.add_table(rows=1 + len(c.FITS), cols=7); tb2.style = "Table Grid"
for j, h in enumerate(["Закон", "Параметры ММП", "ln L", "k", "AIC", "ΔAIC", "D"]):
    cell(tb2.rows[0].cells[j], h, True, 10)
for r_i, (nm, f) in enumerate(c.FITS.items(), start=1):
    vals = [nm, PAR_DISP[nm], fnum(f["lnL"], 2), str(f["k"]),
            fnum(f["AIC"], 2), fnum(f["dAIC"], 2), fnum(f["D"], 5)]
    for j, v in enumerate(vals): cell(tb2.rows[r_i].cells[j], v, False, 10)
para("Дополнительно проверена гипотеза β = 1 (экспоненциальный закон) критерием "
     "отношения правдоподобия:")
eq(r"LR = 2\left(\ln L_{\text{Вейбулл}} - \ln L_{\text{эксп}}\right) = " +
   lnum(c.LR_B1, 2) + r" > \chi^{2}_{0{,}95}(1) = 3{,}84")
para(f"p-значение LR ≈ {sci(c.P_LR_B1,2)} < 0,05: параметр формы значимо отличается "
     f"от единицы, экспоненциальная модель отвергается.")
if c.BEST_AIC == "Вейбулла":
    concl = ("Наилучшие значения AIC и статистики D соответствуют распределению "
             "Вейбулла; оно же согласуется с видом зависимостей (степенное убывание "
             "λ*(t), прямая на вероятностной бумаге Вейбулла). Выбираем распределение "
             "Вейбулла с β < 1.")
elif c.D_AIC_GW > -2:
    concl = (f"Гамма-распределение и распределение Вейбулла статистически неразличимы "
             f"по AIC (ΔAIC = {fnum(abs(c.D_AIC_GW),2)} < 2 — обе модели существенно "
             f"поддержаны данными). По виду зависимостей выбираем распределение "
             f"Вейбулла: интенсивность отказов в логарифмических координатах "
             f"ложится на прямую (степенной закон λ(t) ∝ t^(β−1)), а на вероятностной "
             f"бумаге Вейбулла точки линейны (r = {fnum(c.R_PAPER,3)}). Кроме того, "
             f"Вейбулл — стандартная модель периода приработки.")
else:
    concl = (f"По AIC несколько лучше гамма-распределение (ΔAIC = "
             f"{fnum(abs(c.D_AIC_GW),2)}), что отражает известную неоднозначность "
             f"различения гамма и Вейбулла при убывающей интенсивности. По виду "
             f"зависимостей (степенной закон λ*(t), линейность на бумаге Вейбулла, "
             f"r = {fnum(c.R_PAPER,3)}) и как стандартную модель приработки принимаем "
             f"распределение Вейбулла с β < 1; его согласие с данными подтверждено "
             f"критерием Колмогорова–Смирнова (п. 6).")
para(concl)

heading("4. Оценка параметров методом максимального правдоподобия")
para("Функция правдоподобия для полной выборки:")
eq(r"L(\theta,\beta) = \prod_{i=1}^{n}\frac{\beta}{\theta}"
   r"\left(\frac{t_i}{\theta}\right)^{\beta-1}"
   r"\exp\left[-\left(\frac{t_i}{\theta}\right)^{\beta}\right]")
para("Логарифм функции правдоподобия:")
eq(r"\ln L = n\ln\beta - n\beta\ln\theta + (\beta-1)\sum_{i=1}^{n}\ln t_i "
   r"- \theta^{-\beta}\sum_{i=1}^{n} t_i^{\beta}")
para("Из условия ∂lnL/∂θ = 0 получаем оценку параметра масштаба:")
eq(r"\hat{\theta} = \left(\frac{1}{n}\sum_{i=1}^{n} t_i^{\hat{\beta}}\right)^{1/\hat{\beta}}")
para("Подстановка в условие ∂lnL/∂β = 0 даёт уравнение для параметра формы "
     "(решается численно методом Брента):")
eq(r"\frac{\sum_{i=1}^{n} t_i^{\hat{\beta}}\ln t_i}{\sum_{i=1}^{n} t_i^{\hat{\beta}}} "
   r"- \frac{1}{\hat{\beta}} - \frac{1}{n}\sum_{i=1}^{n}\ln t_i = 0")
para("По исходной выборке получено:")
eq(r"\hat{\beta} = " + lnum(c.BETA, 4) + r", \quad \hat{\theta} = " + lnum(c.THETA, 1) + r" \text{ ч}")
para(f"95 % доверительные интервалы (параметрический бутстрэп, {c.B_WEIB} выборок): "
     f"β ∈ [{fnum(c.CI_BETA[0],3)}; {fnum(c.CI_BETA[1],3)}], "
     f"θ ∈ [{fnum(c.CI_THETA[0],0)}; {fnum(c.CI_THETA[1],0)}] ч. Интервал для β "
     f"целиком лежит ниже единицы, что подтверждает убывающую интенсивность отказов.")
para("Средняя наработка до отказа, среднеквадратичное отклонение и коэффициент вариации:")
eq(r"T_{\text{ср}} = \hat{\theta}\Gamma\left(1 + \frac{1}{\hat{\beta}}\right) = " +
   lnum(c.T_SR, 1) + r" \text{ ч}")
eq(r"\sigma = " + lnum(c.SIGMA_W, 1) + r" \text{ ч}, \quad v = " + lnum(c.CV_W, 3))
para("Гамма-процентная наработка до отказа (γ = 90 %, квантиль порядка q = 0,1):")
eq(r"t_{\gamma} = t_{0{,}9} = \hat{\theta}\left(-\ln 0{,}9\right)^{1/\hat{\beta}} = " +
   lnum(c.T90, 1) + r" \text{ ч}")
para(f"Вероятность безотказной работы на характерных интервалах: "
     f"P(1000 ч) = {fnum(c.P1000,4)}; P(8760 ч) = {fnum(c.PYEAR,4)}.")

heading("5. Графический метод (вероятностная бумага Вейбулла)")
para("Линеаризация функции распределения Вейбулла:")
eq(r"y = \ln\left[-\ln(1-F)\right] = \beta\ln t - \beta\ln\theta, \quad x = \ln t")
para("Эмпирические вероятности для вариационного ряда (медианные ранги):")
eq(r"F^{*}_{i} = \frac{i - 0.3}{n + 0.4}, \quad i = 1, \ldots, n")
para("Линейная аппроксимация всех 104 точек методом наименьших квадратов:")
eq(r"y \approx " + lnum(c.B0, 4) + " + " + lnum(c.BETA_GR, 4) + "x")
eq(r"\hat{\beta}_{\text{гр}} = " + lnum(c.BETA_GR, 4) + r", \quad "
   r"\hat{\theta}_{\text{гр}} = \exp\left(-\frac{b_0}{\hat{\beta}_{\text{гр}}}\right) = " +
   lnum(c.THETA_GR, 1) + r" \text{ ч}")
para(f"Коэффициент корреляции точек на вероятностной бумаге r = {fnum(c.R_PAPER,4)} "
     f"— зависимость близка к линейной.")
figure("fig5_paper.png", "Рисунок 4 — Вероятностная бумага распределения Вейбулла")
para(f"Графические оценки близки к оценкам ММП: относительное расхождение по β "
     f"составляет {fnum(c.DELTA_BETA,2)} %, по θ — {fnum(c.DELTA_THETA,2)} %.")

heading("6. Проверка согласия по критерию Колмогорова–Смирнова")
para("Гипотеза H_0: наработка до отказа подчиняется распределению Вейбулла с "
     "найденными параметрами; альтернатива H_1: не подчиняется. Уровень значимости "
     "α = 0,05. Теоретическая функция распределения:")
eq(r"F_0(t) = 1 - \exp\left[-\left(\frac{t}{\hat{\theta}}\right)^{\hat{\beta}}\right]")
para("Статистика вычисляется через две величины:")
eq(r"D^{+} = \max_{i}\left(\frac{i}{n} - F_0(t_{(i)})\right), \quad "
   r"D^{-} = \max_{i}\left(F_0(t_{(i)}) - \frac{i-1}{n}\right)")
eq(r"D_n = \max\left(D^{+}, D^{-}\right)")
para(f"По всем {c.N} наблюдениям получено: D⁺ = {fnum(c.DP_W,5)}, "
     f"D⁻ = {fnum(c.DM_W,5)}, следовательно D_n = {fnum(c.D_W,5)}; "
     f"√n·D_n = {fnum(c.SQRTN_D_W,3)}. Полный расчёт по каждому наблюдению "
     f"приведён в таблице 3.")
para("Поскольку параметры распределения оценены по той же выборке, обычное "
     "распределение статистики Колмогорова–Смирнова с полностью заданным законом "
     "неприменимо без поправки (p-value требует бутстрэп-калибровки). Критическая "
     f"граница получена параметрическим моделированием: сгенерировано {c.B_WEIB} "
     f"выборок объёма {c.N} из распределения Вейбулла с оценёнными параметрами, "
     "в каждой параметры переоценивались методом ММП и вычислялась статистика. "
     "Приближённая 95-процентная критическая граница:")
eq(r"D_{\text{кр}} \approx " + lnum(c.DCR_W, 5))
para(f"Сравнение: D_n = {fnum(c.D_W,5)} < D_кр = {fnum(c.DCR_W,5)}; "
     f"приближённое p-значение p ≈ {fnum(c.P_W,3)} > 0,05. Нулевая гипотеза не "
     f"отвергается: результаты испытаний согласуются с распределением Вейбулла "
     f"на уровне значимости 0,05.")
figure("fig6_cdf.png", "Рисунок 5 — Эмпирическая и теоретические функции распределения")
para("Дополнительная проверка экспоненциальной модели. Оценка ММП её параметра:")
eq(r"\hat{\lambda} = \frac{1}{\bar{t}} = " + lsci(c.LAM_E, 5) + r" \text{ ч}^{-1}")
para(f"Для экспоненциального закона получено D⁺ = {fnum(c.DP_E,5)}, "
     f"D⁻ = {fnum(c.DM_E,5)}, D_n = {fnum(c.D_E,5)}. Критическая граница "
     f"параметрического моделирования ({c.B_EXP} выборок): "
     f"D_кр ≈ {fnum(c.DCR_E,5)}; p ≈ {sci(c.P_E,2)}. Поправка Стефенса: "
     f"D* = D_n(√n + 0,26 + 0,5/√n) = {fnum(c.D_STEPHENS_E,3)} > 1,094 "
     f"(критическое значение при α = 0,05). Так как D_n > D_кр (превышена и "
     f"классическая граница Колмогорова 1,36/√n = {fnum(c.DCR_CLASSIC,4)}) и "
     f"p < 0,05, экспоненциальная модель отвергается.")

if SHOW_KS_TABLE:
    para("Таблица 3 — Расчёт статистики Колмогорова–Смирнова по всем наблюдениям", indent=False)
    tb3 = doc.add_table(rows=1 + c.N, cols=7); tb3.style = "Table Grid"
    for j, h in enumerate(["i", "t_(i), ч", "F_0(t_(i))", "(i−1)/n", "i/n",
                           "D⁻_i", "D⁺_i"]):
        cell(tb3.rows[0].cells[j], h, True, 9)
    for i in range(c.N):
        vals = [str(i + 1), fnum(c.KS_T[i], 1), fnum(c.KS_F0[i], 5),
                fnum(c.KS_LEFT[i], 5), fnum(c.KS_RIGHT[i], 5),
                fnum(c.KS_DM[i], 5), fnum(c.KS_DP[i], 5)]
        for j, v in enumerate(vals): cell(tb3.rows[i + 1].cells[j], v, False, 9)

# ================= ИНТЕРПРЕТАЦИЯ =================
heading("Интерпретация результатов:")
para(f"1. Группировка с равными интервалами неинформативна ({c.N_FIRST_EQ} из "
     f"{c.N} наблюдений в первом интервале), поэтому использованы интервалы с "
     f"удваивающейся шириной и корректным делением на ширину; нормировка "
     f"гистограммы выполнена (Σf*_j·h_j = 1). Оценки f*(t) и λ*(t) убывают: λ* "
     f"снижается с {sci(c.LAM_STAR[0],3)} до {sci(c.LAM_STAR[-1],3)} ч⁻¹. "
     f"Постоянство интенсивности — признак экспоненциального закона (простейший "
     f"поток отказов) — не выполняется: D_n = {fnum(c.D_E,4)} > D_кр ≈ "
     f"{fnum(c.DCR_E,4)}, p < 0,001, экспоненциальная модель отвергается; это "
     f"подтверждено и критерием отношения правдоподобия (LR = {fnum(c.LR_B1,1)}).")
para(f"2. Выбор закона подтверждён сравнением пяти кандидатов по AIC и D "
     f"(таблица 2) и коэффициентом вариации: v* = {fnum(c.V_STAR,3)} > 1 исключает "
     f"нормальный закон и закон Рэлея (v = 0,523) и указывает на модель с убывающей "
     f"интенсивностью. Экспоненциальный (β = 1) и Рэлея (β = 2) — частные случаи "
     f"Вейбулла; оценка β = {fnum(c.BETA,3)} далека от обоих. Убывающая λ(t) "
     f"соответствует периоду приработки (участок I кривой ванны): ранние отказы "
     f"обусловлены скрытыми дефектами изготовления. Согласно лекции, для "
     f"невосстанавливаемого объекта λ(t) — условная характеристика наработки до "
     f"первого отказа (объект «дожил» до момента t), её нельзя путать с параметром "
     f"потока отказов ω(t) восстанавливаемых систем; коэффициент готовности к таким "
     f"элементам неприменим.")
para(f"3. Параметр масштаба θ = {fnum(c.THETA,1)} ч, средняя наработка до отказа "
     f"T_ср = {fnum(c.T_SR,1)} ч, однако коэффициент вариации v = {fnum(c.CV_W,3)} > 1 "
     f"указывает на большой разброс: медиана ({fnum(c.MEDIAN,1)} ч) существенно "
     f"меньше среднего из-за тяжёлого хвоста (наработки до {fnum(c.T_MAX,1)} ч). "
     f"Гамма-процентная наработка t_0,9 = {fnum(c.T90,1)} ч: 90 % элементов "
     f"переживают лишь ~{fnum(c.T90,0)} ч; P(1000 ч) = {fnum(c.P1000,3)}, "
     f"P(8760 ч) = {fnum(c.PYEAR,3)}. Практический вывод: перед вводом в "
     f"эксплуатацию целесообразна приработка (отбраковка ранних отказов) — после "
     f"отсева дефектных элементов остаточная надёжность партии выше; среднюю "
     f"наработку нельзя использовать как гарантированный ресурс.")
para(f"4. Графические оценки (β* = {fnum(c.BETA_GR,3)}, θ* = {fnum(c.THETA_GR,1)} ч) "
     f"близки к оценкам ММП (расхождение {fnum(c.DELTA_BETA,1)} % и "
     f"{fnum(c.DELTA_THETA,1)} %), точки на вероятностной бумаге Вейбулла ложатся "
     f"на прямую (r = {fnum(c.R_PAPER,3)}). Критерий Колмогорова–Смирнова с "
     f"бутстрэп-калибровкой: D_n = {fnum(c.D_W,4)} < D_кр = {fnum(c.DCR_W,4)}, "
     f"p ≈ {fnum(c.P_W,3)} > 0,05 — гипотеза о распределении Вейбулла не "
     f"отвергается. Распределение Вейбулла с β < 1 является приемлемой моделью "
     f"наработки до отказа для рассматриваемой выборки.")

# ================= КОД =================
heading("Код программы для расчёта:")
for line in (HERE / "calc_v37.py").read_text(encoding="utf-8").splitlines():
    doc.add_paragraph(line if line else "", style="CodeLab")

out = HERE / "Отчет_Задание6_Рассказова_Вар37.docx"
doc.save(str(out))
print("Отчёт сохранён:", out)
# -*- coding: utf-8 -*-
"""Отчёт по заданию 7, вариант 37. Формулы — нативные уравнения Word (OMML).
Рядом должен лежать calc_task7.py. Запуск: python build_report.py
"""
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

import calc_task7 as c

HERE = Path(__file__).resolve().parent

MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

SYM = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ", "upsilon": "υ",
    "phi": "φ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "cdot": "⋅", "times": "×", "div": "÷", "pm": "±", "mp": "∓",
    "approx": "≈", "ne": "≠", "neq": "≠", "le": "≤", "leq": "≤",
    "ge": "≥", "geq": "≥", "ll": "≪", "gg": "≫", "propto": "∝",
    "infty": "∞", "partial": "∂", "nabla": "∇", "in": "∈",
    "cup": "∪", "cap": "∩", "vee": "∨", "wedge": "∧",
    "to": "→", "rightarrow": "→", "Rightarrow": "⇒", "leftrightarrow": "↔",
    "ldots": "…", "dots": "…", "cdots": "⋯", "prime": "′", "circ": "∘",
    "langle": "⟨", "rangle": "⟩", "vert": "|", "Vert": "‖",
    "quad": "\u2003", "qquad": "\u2003\u2003",
    ",": "\u2009", ";": "\u2005", "!": "", " ": " ",
    "{": "{", "}": "}", "%": "%", "#": "#", "&": "&", "_": "_", "$": "$",
    "backslash": "\\",
}
_FUNC = {"ln", "log", "lg", "exp", "sin", "cos", "tan", "cot", "sec", "csc",
         "sinh", "cosh", "tanh", "det", "dim", "ker", "deg", "arg", "gcd"}
_LIM = {"max", "min", "sup", "inf", "lim", "limsup", "liminf"}
_NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫",
         "iint": "∬", "oint": "∮", "bigcup": "⋃", "bigcap": "⋂"}
_ACC = {"hat": "\u0302", "widehat": "\u0302", "bar": "\u0305",
        "overline": "\u0305", "tilde": "\u0303", "widetilde": "\u0303",
        "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308",
        "check": "\u030c", "breve": "\u0306", "acute": "\u0301",
        "grave": "\u0300"}
_TEXTCMD = {"text", "textrm", "mbox", "mathrm", "operatorname"}


def _esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _run(text, plain=False):
    if text == "":
        return ""
    rpr = "<m:rPr><m:nor/></m:rPr>" if plain else ""
    return ("<m:r>" + rpr + '<m:t xml:space="preserve">' + _esc(text)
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
            toks.append((ch, ch))
            i += 1
        elif ch == " ":
            i += 1
        else:
            toks.append(("chr", ch))
            i += 1
    return toks


class _P:
    def __init__(self, toks):
        self.t, self.i = toks, 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def take(self):
        tok = self.peek()
        self.i += 1
        return tok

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
                    nd["xml"] = _run(nd["plain"])
                    nd["plain"] = None
                nd["sub" if kind == "_" else "sup"] = arg
                continue
            k, v = self.atom()
            if k == "txt":
                if (out and out[-1]["plain"] is not None
                        and out[-1]["sub"] is None and out[-1]["sup"] is None):
                    out[-1]["plain"] += v
                else:
                    out.append({"plain": v, "xml": "", "sub": None, "sup": None})
            else:
                out.append({"plain": None, "xml": v, "sub": None, "sup": None})
        return out

    def seq(self, stop=None):
        return _ser(self.nodes(stop))

    def arg(self):
        k, v = self.atom()
        return _run(v) if k == "txt" else v

    def atom(self):
        kind, val = self.take()
        if kind == "{":
            nds = self.nodes(stop="}")
            if self.peek()[0] == "}":
                self.i += 1
            if (len(nds) == 1 and nds[0]["plain"] is not None
                    and nds[0]["sub"] is None and nds[0]["sup"] is None):
                return ("txt", nds[0]["plain"])
            return ("xml", _ser(nds))
        if kind == "text":
            return ("xml", _run(val, True))
        if kind == "chr":
            return ("txt", val)
        if kind == "cmd":
            return self.cmd(val)
        return ("txt", "")

    def delim(self):
        kind, val = self.take()
        if kind == "cmd":
            val = SYM.get(val, val)
        return "" if val == "." else (val or "")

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
            return ("xml", "<m:d><m:dPr>"
                           f'<m:begChr m:val="{_esc(beg)}"/>'
                           f'<m:endChr m:val="{_esc(end)}"/>'
                           f"</m:dPr><m:e>{inner}</m:e></m:d>")
        if name in _NARY:
            sub = sup = None
            while self.peek()[0] in ("^", "_"):
                k, _ = self.take()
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
        if name in SYM:
            return ("txt", SYM[name])
        return ("xml", _run(name, True))

    def unit(self):
        kind, val = self.peek()
        if kind is None or kind == "}" or (kind == "cmd" and val == "right"):
            return _run(" ")
        k, v = self.atom()
        xml = _run(v) if k == "txt" else v
        sub = sup = None
        while self.peek()[0] in ("^", "_"):
            kk, _ = self.take()
            a = self.arg()
            if kk == "_":
                sub = a
            else:
                sup = a
        return _scripts(xml, sub, sup)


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


SUP = str.maketrans("-0123456789", "⁻⁰¹²³⁴⁵⁶⁷⁸⁹")


def num(x, n=6):
    return c.fmt(x, n)


def fix(x, nd=4):
    return f"{x:.{nd}f}".replace(".", ",")


def sci(x, nd=2):
    m, e = f"{x:.{nd}e}".split("e")
    return m.replace(".", ",") + "·10" + str(int(e)).translate(SUP)


def L(x, n=6):
    return c.fmt(x, n).replace(",", "{,}")


def Lfix(x, nd=4):
    return f"{x:.{nd}f}".replace(".", "{,}")


def Lsci(x, nd=2):
    m, e = f"{x:.{nd}e}".split("e")
    return m.replace(".", "{,}") + r" \cdot 10^{" + str(int(e)) + "}"


doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7)
s.left_margin, s.right_margin = Cm(3), Cm(1.5)
s.top_margin, s.bottom_margin = Cm(2), Cm(2)

st = doc.styles["Normal"]
st.font.name = "Times New Roman"
st.font.size = Pt(14)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
pf = st.paragraph_format
pf.line_spacing = 1.5
pf.space_before = Pt(0)
pf.space_after = Pt(0)
pf.first_line_indent = Cm(1.25)
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

cs = doc.styles.add_style("CodeLab", WD_STYLE_TYPE.PARAGRAPH)
cs.font.name = "Courier New"
cs.font.size = Pt(9)
cs.element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")
cs.paragraph_format.line_spacing = 1.0
cs.paragraph_format.space_before = Pt(0)
cs.paragraph_format.space_after = Pt(0)
cs.paragraph_format.first_line_indent = Cm(0)
cs.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def para(t, indent=True):
    p = doc.add_paragraph(t)
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    return p


def heading(t):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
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


def cell(cl, t, bold=False, size=10):
    cl.text = ""
    p = cl.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(t)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = "Times New Roman"


def set_widths(table, widths):
    table.autofit = False
    for row in table.rows:
        for cl, w in zip(row.cells, widths):
            cl.width = Cm(w)


p = {i: c.p_elem(lam, c.T0) for i, lam in c.LAM.items()}
q = {i: 1.0 - v for i, v in p.items()}
p12, p34 = c.p_group(p[1], p[2]), c.p_group(p[3], p[4])
pc0 = c.p_system(p[1], p[2], p[3], p[4], p[5])
qc0 = 1.0 - pc0
lam0 = c.K * c.LAM5
t_one = c.t_single(c.LAM5)
t_star = c.t_cross(c.LAM5)

ways = [
    ("а) нагруженный (горячий) резерв", c.p_hot(c.LAM5, c.T0), c.t_hot(c.LAM5)),
    ("б) облегчённый резерв", c.p_light(c.LAM5, c.T0, c.K), c.t_light(c.LAM5, c.K)),
    ("в) ненагруженный (холодный) резерв", c.p_cold(c.LAM5, c.T0), c.t_cold(c.LAM5)),
    ("г) мажоритарное «2 из 3»", c.p_tmr(c.LAM5, c.T0), c.t_tmr(c.LAM5)),
]
rows = []
for name, p_uch, t_sr in ways:
    pc = c.p_system(p[1], p[2], p[3], p[4], p_uch)
    qc = 1.0 - pc
    rows.append((name, p_uch, t_sr, pc, qc, qc0 / qc))

para("Исходные данные (вариант 37). Рассматривается структурная схема надёжности "
     "из пяти элементов: элементы 1 и 2 образуют первую параллельную группу, "
     "элементы 3 и 4 — вторую параллельную группу, обе группы и элемент 5 "
     "соединены последовательно. Отказы элементов независимы, наработка до "
     "отказа каждого элемента распределена по экспоненциальному закону:")
eq(r"p(t) = e^{-\lambda t}, \quad q(t) = 1 - p(t)")
para("Условие работоспособности схемы:")
eq(r"S = (x_1 \vee x_2) \wedge (x_3 \vee x_4) \wedge x_5")
para("где x_i = 1 — элемент исправен, x_i = 0 — отказал. Резервируемый участок "
     "схемы — элемент 5; переключение и мажоритарный орган считаются идеальными. "
     "Интенсивности отказов элементов приведены в таблице 1.", indent=False)

para("Таблица 1 — Интенсивности отказов элементов", indent=False)
tb1 = doc.add_table(rows=2, cols=6)
tb1.style = "Table Grid"
for j, h in enumerate(["Элемент i", "1", "2", "3", "4", "5"]):
    cell(tb1.rows[0].cells[j], h, True)
for j, v in enumerate(["λ_i·10⁴, 1/ч", "1,80", "4,00", "5,50", "3,75", "3,20"]):
    cell(tb1.rows[1].cells[j], v)
set_widths(tb1, [4.5, 2.4, 2.4, 2.4, 2.4, 2.4])

para(f"Расчётная наработка t_0 = {int(c.T0)} ч, коэффициент облегчения резерва "
     f"k = λ_рез/λ_5 = {fix(c.K, 2)}. Для сравнения способов используются "
     "показатели: вероятность безотказной работы участка P_уч(t_0), средняя "
     "наработка до отказа участка T_ср, вероятность безотказной работы системы "
     "P_c(t_0), вероятность отказа системы Q_c = 1 − P_c и выигрыш по "
     "надёжности W — отношение вероятности отказа исходной схемы к вероятности "
     "отказа резервированной. Результаты расчётов приведены с шестью значащими "
     "цифрами.")

heading("Основные формулы для расчёта")
para("Средняя наработка до отказа равна площади под кривой P(t):")
eq(r"T_{ср} = \int_0^{\infty} P(t)\, dt")
para("При последовательном (в смысле надёжности) соединении система "
     "работоспособна, когда работоспособны все элементы:")
eq(r"P_c = \prod_{i=1}^{n} p_i")
para("При параллельном соединении система работоспособна, если работоспособен "
     "хотя бы один элемент:")
eq(r"P_c = 1 - \prod_{i=1}^{n} (1 - p_i)")
para("Структурная функция схемы варианта 37:")
eq(r"P_c = \left(1 - (1-p_1)(1-p_2)\right) \cdot "
   r"\left(1 - (1-p_3)(1-p_4)\right) \cdot p_5")
para("Вероятности безотказной работы резервированного участка при идеальном "
     "переключении:")
para("а) нагруженный (горячий) резерв — оба элемента работают с интенсивностью λ:")
eq(r"P_{уч}^{(а)}(t) = 1 - \left(1 - e^{-\lambda t}\right)^2, \quad "
   r"T_{ср}^{(а)} = \frac{3}{2\lambda}")
para("б) облегчённый резерв — резерв в ожидании имеет интенсивность λ_0 = kλ:")
eq(r"P_{уч}^{(б)}(t) = e^{-\lambda t}\left[1 + \frac{\lambda}{\lambda_0}"
   r"\left(1 - e^{-\lambda_0 t}\right)\right], \quad "
   r"T_{ср}^{(б)} = \frac{1}{\lambda} + \frac{1}{\lambda + \lambda_0}")
para("в) ненагруженный (холодный) резерв — в ожидании отказов нет (λ_0 = 0):")
eq(r"P_{уч}^{(в)}(t) = e^{-\lambda t}(1 + \lambda t), \quad "
   r"T_{ср}^{(в)} = \frac{2}{\lambda}")
para("г) мажоритарное резервирование «2 из 3» с идеальным мажоритарным органом:")
eq(r"P_{уч}^{(г)}(t) = 3p^2 - 2p^3, \quad p = e^{-\lambda t}, \quad "
   r"T_{ср}^{(г)} = \frac{5}{6\lambda}")
para("Выигрыш по надёжности:")
eq(r"W = \frac{Q_c^{(\text{исх})}}{Q_c^{(\text{рез})}} = "
   r"\frac{1 - P_c^{(\text{исх})}}{1 - P_c^{(\text{рез})}}")

heading("1. Расчёт схемы без резервирования")
para(f"Произведения λ_i·t_0 при t_0 = {int(c.T0)} ч:")
for i in range(1, 6):
    eq(rf"\lambda_{{{i}}} t_0 = {Lfix(c.LAM[i] * c.T0, 4)}")
para("Вероятности безотказной работы элементов p_i(t_0):")
for i in range(1, 6):
    eq(rf"p_{{{i}}} = e^{{-\lambda_{{{i}}} t_0}} = {L(p[i])}")
para("Вероятности отказа элементов q_i(t_0) = 1 − p_i:")
for i in range(1, 6):
    eq(rf"q_{{{i}}} = 1 - p_{{{i}}} = {L(q[i])}")
para("Свёртка параллельных групп:")
eq(rf"P_{{12}} = 1 - (1-p_1)(1-p_2) = 1 - {L(q[1])} \cdot {L(q[2])} = {L(p12)}")
eq(rf"P_{{34}} = 1 - (1-p_3)(1-p_4) = 1 - {L(q[3])} \cdot {L(q[4])} = {L(p34)}")
para("Вероятность безотказной работы исходной схемы и вероятность её отказа:")
eq(rf"P_c = P_{{12}} \cdot P_{{34}} \cdot p_5 = {L(p12)} \cdot {L(p34)} "
   rf"\cdot {L(p[5])} = {L(pc0)}")
eq(rf"Q_c = 1 - P_c = {L(qc0)}")
para("Средняя наработка элемента 5 без резервирования:")
eq(rf"T_{{ср}} = \frac{{1}}{{\lambda_5}} = \frac{{1}}{{{Lsci(c.LAM5, 1)}}} "
   rf"= {L(t_one)} \text{{ ч}}")
para(f"Вывод по п. 1. Элемент 5 включён последовательно и не зарезервирован, "
     f"поэтому его отказ выводит систему из строя. Среди последовательных "
     f"звеньев он наименее надёжен: p_5 = {num(p[5])} < P_34 = {num(p34)} < "
     f"P_12 = {num(p12)}, а вероятность безотказной работы схемы "
     f"P_c = {num(pc0)} ниже вероятности любого звена. Следовательно, "
     f"резервирование элемента 5 даёт наибольший прирост P_c.")

heading("2. Резервирование участка (элемент 5): P_уч(t_0) и T_ср")
para("а) Нагруженный (горячий) резерв — дублирование. Резервный элемент с "
     "момента включения работает в том же режиме, что и основной, т. е. оба "
     "элемента имеют интенсивность λ_5. Участок отказывает, когда отказали "
     "оба элемента:")
eq(rf"P_{{уч}}^{{(а)}}(t_0) = 1 - \left(1 - e^{{-\lambda_5 t_0}}\right)^2 "
   rf"= {L(rows[0][1])}")
eq(rf"T_{{ср}}^{{(а)}} = \frac{{3}}{{2\lambda_5}} = {L(rows[0][2])} \text{{ ч}}")
para("б) Облегчённый резерв — дублирование с уменьшенной интенсивностью отказов "
     f"резерва. В режиме ожидания λ_0 = k·λ_5 = {fix(c.K, 2)}·{sci(c.LAM5, 1)} "
     f"= {sci(lam0, 2)} 1/ч; после отказа основного элемента резервный "
     "переходит в основной режим:")
eq(rf"P_{{уч}}^{{(б)}}(t_0) = e^{{-\lambda_5 t_0}}\left[1 + "
   rf"\frac{{\lambda_5}}{{\lambda_0}}\left(1 - e^{{-\lambda_0 t_0}}\right)"
   rf"\right] = {L(rows[1][1])}")
eq(rf"T_{{ср}}^{{(б)}} = \frac{{1}}{{\lambda_5}} + "
   rf"\frac{{1}}{{\lambda_5 + \lambda_0}} = {L(rows[1][2])} \text{{ ч}}")
para("в) Ненагруженный (холодный) резерв — дублирование замещением. В режиме "
     "ожидания резервный элемент не отказывает (λ_0 = 0), переключение "
     "идеально. Наработка участка равна сумме наработок двух элементов, "
     "распределение становится гамма-законом второго порядка:")
eq(rf"P_{{уч}}^{{(в)}}(t_0) = e^{{-\lambda_5 t_0}}(1 + \lambda_5 t_0) "
   rf"= {L(rows[2][1])}")
eq(rf"T_{{ср}}^{{(в)}} = \frac{{2}}{{\lambda_5}} = {L(rows[2][2])} \text{{ ч}}")
para("г) Мажоритарное резервирование «2 из 3». Три одинаковых элемента и "
     "абсолютно надёжный мажоритарный орган. Схема «k из n» при одинаковых "
     "независимых элементах описывается биномиальным законом; для k = 2, n = 3:")
eq(rf"P_{{уч}}^{{(г)}}(t_0) = 3p^2 - 2p^3 = 3 \cdot {L(p[5])}^2 - "
   rf"2 \cdot {L(p[5])}^3 = {L(rows[3][1])}")
eq(rf"T_{{ср}}^{{(г)}} = \frac{{5}}{{6\lambda_5}} = {L(rows[3][2])} \text{{ ч}}")

heading("3–4. Надёжность системы и выигрыш по надёжности")
para("Найденная вероятность безотказной работы участка подставляется вместо "
     "p_5 в структурную функцию схемы. Группы 1–2 и 3–4 не изменяются:")
eq(rf"P_c = P_{{12}} \cdot P_{{34}} \cdot P_{{уч}} = {L(p12)} \cdot "
   rf"{L(p34)} \cdot P_{{уч}}")
para("Вероятность отказа системы Q_c = 1 − P_c, выигрыш по надёжности "
     "W = Q_c(исх.)/Q_c(рез.). Результаты для четырёх способов сведены "
     "в таблицу 2.", indent=False)

para("Таблица 2 — Вероятность безотказной работы системы, вероятность отказа "
     "и выигрыш по надёжности", indent=False)
tb2 = doc.add_table(rows=5, cols=4)
tb2.style = "Table Grid"
for j, h in enumerate(["Способ", "P_c(t_0)", "Q_c(t_0)", "Выигрыш W"]):
    cell(tb2.rows[0].cells[j], h, True)
for idx, (name, p_uch, t_sr, pc, qc, gain) in enumerate(rows, start=1):
    cell(tb2.rows[idx].cells[0], name)
    cell(tb2.rows[idx].cells[1], num(pc))
    cell(tb2.rows[idx].cells[2], num(qc))
    cell(tb2.rows[idx].cells[3], num(gain))
set_widths(tb2, [6.0, 3.5, 3.5, 3.5])

para(f"В исходной схеме P_c = {num(pc0)}. Прирост вероятности безотказной "
     f"работы для лучшего способа (в) составляет {num(rows[2][3] - pc0)}, "
     f"вероятность отказа системы уменьшается в {num(rows[2][5])} раза.")

heading("5. Сравнение способов резервирования")
para(f"Сводные результаты расчёта при t_0 = {int(c.T0)} ч приведены "
     "в таблице 3.", indent=False)
para("Таблица 3 — Сводные результаты расчёта", indent=False)
tb3 = doc.add_table(rows=6, cols=6)
tb3.style = "Table Grid"
for j, h in enumerate(["Способ резервирования участка", "P_уч(t_0)", "T_ср, ч",
                       "P_c(t_0)", "Q_c(t_0)", "W"]):
    cell(tb3.rows[0].cells[j], h, True)
rows3 = rows + [("без резервирования (один элемент)", p[5], t_one, pc0, qc0, 1.0)]
for idx, (name, p_uch, t_sr, pc, qc, gain) in enumerate(rows3, start=1):
    cell(tb3.rows[idx].cells[0], name)
    cell(tb3.rows[idx].cells[1], num(p_uch))
    cell(tb3.rows[idx].cells[2], num(t_sr))
    cell(tb3.rows[idx].cells[3], num(pc))
    cell(tb3.rows[idx].cells[4], num(qc))
    cell(tb3.rows[idx].cells[5], num(gain))
set_widths(tb3, [6.0, 2.1, 2.1, 2.1, 2.1, 2.1])

para("По возрастанию вероятности безотказной работы участка способы "
     f"располагаются в порядке: г) «2 из 3» — {num(rows[3][1])}; "
     f"а) нагруженный резерв — {num(rows[0][1])}; б) облегчённый резерв — "
     f"{num(rows[1][1])}; в) ненагруженный резерв — {num(rows[2][1])}. "
     "Тот же порядок сохраняется для надёжности системы и для выигрыша W, "
     "поскольку P_c = P_12·P_34·P_уч — монотонная функция P_уч.")
para(f"Средняя наработка мажоритарной структуры T_ср^(г) = {num(rows[3][2])} ч "
     f"меньше средней наработки одиночного элемента T_ср = {num(t_one)} ч "
     f"в {num(t_one / rows[3][2])} раза, хотя при t_0 = {int(c.T0)} ч "
     "вероятность безотказной работы структуры выше, чем у одного элемента.")

heading("Почему у структуры «2 из 3» средняя наработка меньше, чем у одиночного элемента")
para("Мажоритарная структура теряет работоспособность в момент второго отказа "
     "из трёх элементов. Математическое ожидание этого момента равно 5/(6λ), "
     "что меньше средней наработки одиночного элемента 1/λ:")
eq(r"\frac{T_{ср}^{(г)}}{T_{ср}^{(\text{один})}} = \frac{5}{6}")
para("Кривые P(t) одиночного элемента и структуры «2 из 3» пересекаются в "
     "точке, определяемой условием:")
eq(r"3p^2 - 2p^3 = p \Rightarrow p = \frac{1}{2}, \quad "
   r"\lambda t = \ln 2 \approx 0{,}693147")
eq(rf"t^{{*}} = \frac{{\ln 2}}{{\lambda_5}} = {L(t_star)} \text{{ ч}}")
para("При t < t* структура надёжнее одиночного элемента, так как первый отказ "
     "маскируется голосованием, при t > t* — менее надёжна. Средняя наработка "
     "равна площади под кривой P(t) на интервале [0, ∞), и проигрыш справа от "
     "точки пересечения перекрывает выигрыш слева. Расчётная наработка "
     f"t_0 = {int(c.T0)} ч существенно меньше t* = {num(t_star)} ч, поэтому на "
     "рабочем интервале мажоритарное резервирование выгодно, несмотря на "
     "меньшую среднюю наработку. Дублирование замедляет спад P(t) на всём "
     "интервале, поэтому средняя наработка дублированных участков больше, "
     "чем у одиночного элемента.")
para(f"Общий вывод: наибольший выигрыш даёт ненагруженный резерв "
     f"(W = {num(rows[2][5])}), далее облегчённый (W = {num(rows[1][5])}), "
     f"нагруженный (W = {num(rows[0][5])}) и мажоритарная структура «2 из 3» "
     f"(W = {num(rows[3][5])}). Ненагруженный резерв требует контроля "
     "исправности резерва и переключателя, мажоритарная структура — трёх "
     "каналов и мажоритарного органа, но не нуждается в переключении. "
     "Все оценки получены в предположении независимости отказов элементов "
     "и идеальных средств переключения.")

heading("Код программы для расчёта")
for line in (HERE / "calc_task7.py").read_text(encoding="utf-8").splitlines():
    doc.add_paragraph(line, style="CodeLab")

out = HERE / "Отчёт_7_вариант37.docx"
doc.save(str(out))
print("Отчёт сохранён:", out)
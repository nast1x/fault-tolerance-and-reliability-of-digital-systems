from pathlib import Path
from math import prod

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

import calc37 as c

OUT = "Отчет_Задание5_Рассказова_Вар37.docx"
SCHEME = next((f for f in ("scheme.png", "scheme.jpg", "scheme.jpeg")
               if Path(f).exists()), None)
CENTER = WD_ALIGN_PARAGRAPH.CENTER
LEFT = WD_ALIGN_PARAGRAPH.LEFT

# формулы — уравнения Word (OMML), в тексте разметка $...$
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
etree.register_namespace("m", M)
BRACKETS = {"(": ")", "[": "]", "{": "}"}


def me(tag, val=None):
    e = etree.Element(f"{{{M}}}{tag}")
    if val is not None:
        e.set(f"{{{M}}}val", val)
    return e


def mt(text):
    r = me("r")
    if any("а" <= ch.lower() <= "я" for ch in text):
        pr = me("rPr")
        pr.append(me("sty", "p"))
        r.append(pr)
    t = me("t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    return r


def fill(node, items):
    for it in items if isinstance(items, (list, tuple)) else [items]:
        node.append(mt(it) if isinstance(it, str) else it)
    return node


def part(parent, tag, content):
    holder = me(tag)
    fill(holder, content)
    parent.append(holder)


def sub(base, s):
    e = me("sSub")
    part(e, "e", base)
    part(e, "sub", s)
    return e


def sup(base, s):
    e = me("sSup")
    part(e, "e", base)
    part(e, "sup", s)
    return e


def subsup(base, sb, sp):
    e = me("sSubSup")
    part(e, "e", base)
    part(e, "sub", sb)
    part(e, "sup", sp)
    return e


def delim(content, beg="(", end=")"):
    e = me("d")
    if (beg, end) != ("(", ")"):
        pr = me("dPr")
        pr.append(me("begChr", beg))
        pr.append(me("endChr", end))
        e.append(pr)
    part(e, "e", content)
    return e


def nary(char, sb, sp, body):
    e = me("nary")
    pr = me("naryPr")
    pr.append(me("chr", char))
    pr.append(me("limLoc", "undOvr"))
    pr.append(me("grow", "1"))
    e.append(pr)
    part(e, "sub", sb)
    part(e, "sup", sp)
    part(e, "e", body)
    return e


def closing(s, i):
    depth = 0
    for j in range(i, len(s)):
        if s[j] == s[i]:
            depth += 1
        elif s[j] == BRACKETS[s[i]]:
            depth -= 1
            if depth == 0:
                return j
    raise ValueError("не закрыта скобка: " + s)


def script(s, i):
    if s[i] != "{":
        return s[i], i + 1
    depth, j = 1, i + 1
    while depth:
        depth += (s[j] == "{") - (s[j] == "}")
        j += 1
    return s[i + 1:j - 1], j


def atoms(s):
    out, i = [], 0
    while i < len(s):
        ch = s[i]
        if ch == " ":
            i += 1
            continue
        if ch in BRACKETS:
            j = closing(s, i)
            node, i = delim(atoms(s[i + 1:j]), ch, BRACKETS[ch]), j + 1
        elif ch.isdigit():
            j = i
            while j < len(s) and (s[j].isdigit() or s[j] in ",."):
                j += 1
            node, i = mt(s[i:j]), j
        else:
            node, i = mt(ch), i + 1
        sb = sp = None
        while i < len(s) and s[i] in "_^":
            kind = s[i]
            txt, i = script(s, i + 1)
            if kind == "_":
                sb = txt
            else:
                sp = txt
        if sb and sp:
            node = subsup(node, atoms(sb), atoms(sp))
        elif sb:
            node = sub(node, atoms(sb))
        elif sp:
            node = sup(node, atoms(sp))
        out.append(node)
    return out


def omath(content):
    om = me("oMath")
    fill(om, atoms(content) if isinstance(content, str) else content)
    return om


def setup(doc):
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(14)
    f = st.paragraph_format
    f.line_spacing = 1.5
    f.space_after = Pt(0)
    f.first_line_indent = Cm(1.25)
    f.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    s = doc.sections[0]
    s.top_margin = s.bottom_margin = Cm(2)
    s.left_margin, s.right_margin = Cm(2.5), Cm(1.5)


def para(doc, s, bold=False, indent=True, align=None):
    p = doc.add_paragraph()
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    if align is not None:
        p.alignment = align
    for i, chunk in enumerate(s.split("$")):
        if not chunk:
            continue
        if i % 2:
            p._p.append(omath(chunk))
        else:
            p.add_run(chunk).bold = bold
    return p


def eq(doc, content):
    p = doc.add_paragraph()
    p.alignment = CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p._p.append(omath(content))
    return p


def math_font(p, pt):
    rpr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(pt * 2)))
    rpr.append(sz)
    p._p.get_or_add_pPr().append(rpr)


def states_table(doc, states):
    cap = para(doc, "Таблица 1 – Состояния системы и их вероятности",
               indent=False, align=LEFT)
    cap.paragraph_format.keep_with_next = True
    t = doc.add_table(rows=1, cols=8)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    widths = [Cm(1.1)] + [Cm(1.2)] * 5 + [Cm(2.9), Cm(3.4)]
    head = ["№", "x_1", "x_2", "x_3", "x_4", "x_5", "P(H_j)", "Система"]
    for i, h in enumerate(head):
        cell = t.rows[0].cells[i]
        if 1 <= i <= 6:
            p = cell.paragraphs[0]
            p._p.append(omath(h))
            math_font(p, 12)
        else:
            cell.text = h
    for j, (x, pr, ok) in enumerate(states, 1):
        row = t.add_row()
        vals = [str(j), *map(str, x), c.fmt(pr),
                "работоспособна" if ok else "отказ"]
        for i, v in enumerate(vals):
            row.cells[i].text = v
    for i, w in enumerate(widths):
        t.columns[i].width = w
    for row in t.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for i, cell in enumerate(row.cells):
            cell.width = widths[i]
            for p in cell.paragraphs:
                p.alignment = CENTER
                f = p.paragraph_format
                f.first_line_indent = Cm(0)
                f.line_spacing = 1.0
                f.space_after = Pt(0)
                for r in p.runs:
                    r.font.name = "Times New Roman"
                    r.font.size = Pt(12)
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def build():
    states, pc1 = c.enumeration()
    p12, p34, pc2 = c.folding()
    ok = [(x, pr) for x, pr, w in states if w]
    ex = c.state_prob((1, 0, 1, 0, 1))
    pser = prod(c.p)
    qc = 1 - pc1

    doc = Document()
    setup(doc)

    para(doc, "Основные формулы для расчёта вероятности безотказной работы системы:", bold=True)
    para(doc, "При последовательном (в смысле надёжности) соединении система работоспособна, когда работоспособны все элементы:")
    eq(doc, atoms("P_c=") + [nary("∏", "i=1", "n", atoms("p_i"))])
    para(doc, "При параллельном соединении система работоспособна, если работоспособен хотя бы один элемент:")
    eq(doc, atoms("P_c=1−") + [nary("∏", "i=1", "n", atoms("(1−p_i)"))])
    para(doc, "Вероятность состояния системы из пяти элементов при независимых отказах:")
    eq(doc, atoms("P(x_1,…,x_5)=") +
       [nary("∏", "i=1", "5", atoms("p_i^{x_i}(1−p_i)^{1−x_i}"))])
    para(doc, "Число состояний системы и вероятность её безотказной работы:")
    eq(doc, "N=2^5=32")
    eq(doc, atoms("P_c=") + [nary("∑", "j=1", "32", atoms("S_jP(H_j)"))])
    para(doc, "где $S_j$ — значение структурной функции в $j$-м состоянии (1 — система работоспособна, 0 — отказ), $P(H_j)$ — вероятность этого состояния.")

    para(doc, "Расчёт:", bold=True)
    para(doc, "Исходные данные (вариант 37). Вероятности безотказной работы элементов:")
    eq(doc, "; ".join(f"p_{i+1}={c.fmt(v,2)}" for i, v in enumerate(c.p)))
    para(doc, "Вероятности отказов элементов $q_i=1−p_i$:")
    eq(doc, "; ".join(f"q_{i+1}={c.fmt(v,2)}" for i, v in enumerate(c.q)))
    para(doc, "Параллельная группа элементов 1 и 2, параллельная группа элементов 3 и 4 и элемент 5 соединены последовательно. Условие работоспособности системы:")
    eq(doc, "S=(x_1∨x_2)∧(x_3∨x_4)∧x_5")
    para(doc, "Здесь $x_i=1$ означает исправное состояние элемента, $x_i=0$ — отказ.")
    if SCHEME:
        p = doc.add_paragraph()
        p.alignment = CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(SCHEME, width=Cm(15))
        para(doc, "Рисунок 1 – Структурная схема надёжности системы (вариант 37)",
             indent=False, align=CENTER)
    else:
        print("Картинка схемы не найдена: сохрани её как scheme.png рядом со скриптом")
    para(doc, "Минимальные пути работоспособности: ${1,3,5}$, ${1,4,5}$, ${2,3,5}$, ${2,4,5}$; минимальные сечения отказов: ${5}$, ${1,2}$, ${3,4}$.")

    para(doc, "Задача 1. Метод перебора состояний.", bold=True)
    para(doc, "Рассматриваются все $N=32$ состояния системы. Для примера возьмём состояние $(1,0,1,0,1)$: исправны элементы 1, 3 и 5 — по одному элементу в каждой параллельной группе и последовательный элемент 5, поэтому система работоспособна. Вероятность этого состояния:")
    eq(doc, "P(1,0,1,0,1)=p_1q_2p_3q_4p_5")
    eq(doc, f"={c.fmt(c.p[0],2)}⋅{c.fmt(c.q[1],2)}⋅{c.fmt(c.p[2],2)}⋅"
            f"{c.fmt(c.q[3],2)}⋅{c.fmt(c.p[4],2)}={c.fmt(ex,9)}≈{c.fmt(ex)}")
    para(doc, "Остальные состояния рассчитаны аналогично; результаты приведены в таблице 1.")
    states_table(doc, states)
    para(doc, f"Из 32 состояний работоспособны {len(ok)}: система работоспособна, "
              f"когда исправен элемент 5 и в каждой параллельной группе цел хотя "
              f"бы один элемент ($3⋅3⋅1={len(ok)}$ состояний):")
    terms = ["P(" + ",".join(map(str, x)) + ")" for x, _ in ok]
    eq(doc, "P_c=" + "+".join(terms[:3]))
    eq(doc, "+" + "+".join(terms[3:6]))
    eq(doc, "+" + "+".join(terms[6:]))
    para(doc, "Суммируя вероятности этих состояний без промежуточного округления:")
    eq(doc, f"P_c={c.fmt(pc1,9)}≈{c.fmt(pc1)}")
    para(doc, "Контроль: сумма вероятностей всех 32 состояний $∑P(H_j)=1$.")

    para(doc, "Задача 2. Метод свёртки.", bold=True)
    para(doc, "Элементы 1 и 2 соединены параллельно:")
    eq(doc, "P_{12}=1−(1−p_1)(1−p_2)")
    eq(doc, f"=1−{c.fmt(c.q[0],2)}⋅{c.fmt(c.q[1],2)}="
            f"1−{c.fmt(c.q[0]*c.q[1],4)}={c.fmt(p12)}")
    para(doc, "Элементы 3 и 4 также соединены параллельно:")
    eq(doc, "P_{34}=1−(1−p_3)(1−p_4)")
    eq(doc, f"=1−{c.fmt(c.q[2],2)}⋅{c.fmt(c.q[3],2)}="
            f"1−{c.fmt(c.q[2]*c.q[3],3)}={c.fmt(p34)}")
    para(doc, "Две полученные группы и элемент 5 соединены последовательно:")
    eq(doc, "P_c=P_{12}P_{34}p_5")
    eq(doc, f"={c.fmt(p12)}⋅{c.fmt(p34)}⋅{c.fmt(c.p[4],2)}="
            f"{c.fmt(p12*p34,7)}⋅{c.fmt(c.p[4],2)}")
    eq(doc, f"={c.fmt(pc2,9)}≈{c.fmt(pc2)}")

    para(doc, "Сравнение результатов:", bold=True)
    eq(doc, "P_c^{(1)}=" + c.fmt(pc1))
    eq(doc, "P_c^{(2)}=" + c.fmt(pc2))
    eq(doc, "ΔP=|P_c^{(1)}−P_c^{(2)}|=" + c.fmt(abs(pc1 - pc2)))
    para(doc, "Значения, полученные двумя способами, совпадают.")

    para(doc, "Интерпретация результатов:", bold=True)
    for s in (
        f"1. Оба метода дали $P_c={c.fmt(pc1)}$ (около {c.fmt(pc1*100,2)} %); "
        f"вероятность отказа системы $Q_c=1−P_c={c.fmt(qc)}$, разность результатов "
        f"$ΔP={c.fmt(abs(pc1-pc2))}$. Из 32 состояний работоспособны {len(ok)} — те, "
        f"где исправен элемент 5 и в каждой из параллельных групп цел хотя бы один элемент.",
        f"2. Элемент 5 не зарезервирован, включён последовательно и имеет наименьшую "
        f"надёжность ($p_5={c.fmt(c.p[4],2)}$), поэтому он ограничивает надёжность "
        f"системы сверху: $P_c={c.fmt(pc1)}<p_5$. Отказ одного элемента 5 выводит "
        f"систему из строя, тогда как отказ параллельной группы требует совместного "
        f"отказа двух элементов; резервирование элемента 5 дало бы наибольший "
        f"прирост $P_c$.",
        f"3. Раздельное резервирование групп существенно повышает безотказность: "
        f"при последовательном соединении всех пяти элементов $P={c.fmt(pser)}$, "
        f"со схемой варианта $P_c={c.fmt(pc1)}$; вероятность отказа снижается "
        f"с {c.fmt(1-pser)} до {c.fmt(qc)}, то есть примерно в {c.fmt((1-pser)/qc,1)} раза.",
        "4. Перебор состояний универсален, но число состояний растёт как $2^n$, "
        "поэтому он выполнен программно; свёртка последовательно-параллельной схемы "
        "потребовала трёх эквивалентных замен. Все оценки получены в предположении "
        "независимости отказов элементов.",
    ):
        para(doc, s)

    para(doc, "Код программы для расчёта:", bold=True)
    for line in Path("calc37.py").read_text(encoding="utf-8").splitlines():
        p = doc.add_paragraph()
        p.alignment = LEFT
        f = p.paragraph_format
        f.first_line_indent = Cm(0)
        f.line_spacing = 1.0
        f.space_after = Pt(0)
        r = p.add_run(line or " ")
        r.font.name = "Consolas"
        r.font.size = Pt(10)

    doc.save(OUT)
    print("Сохранено:", OUT)


if __name__ == "__main__":
    build()
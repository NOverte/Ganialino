# -*- coding: utf-8 -*-
"""Генератор КРАТКОГО документа с ответами на билеты (простым языком)."""
import os
import sys

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from content import TICKETS

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTPUT = os.path.join(
    ROOT, "Ответы_на_билеты_КРАТКО_Менеджмент_в_профессиональной_деятельности.docx")

FONT = "Times New Roman"
ACCENT = RGBColor(0x1B, 0x4D, 0x3E)      # тёмно-зелёный (отличается от полной версии)
ACCENT2 = RGBColor(0x2E, 0x7D, 0x5B)
GREY = RGBColor(0x55, 0x55, 0x55)


# ---------------------------------------------------------------- утилиты
def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_cell_margins(cell, top=50, start=80, bottom=50, end=80):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for tag, val in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        el = OxmlElement(f"w:{tag}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def add_page_number_footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    i = OxmlElement("w:instrText"); i.set(qn("xml:space"), "preserve"); i.text = "PAGE"
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    run._r.append(b); run._r.append(i); run._r.append(e)
    run.font.size = Pt(9.5)
    run.font.name = FONT


def style_document(doc):
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(11.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    pf = st.paragraph_format
    pf.line_spacing = 1.12
    pf.space_after = Pt(3)
    pf.space_before = Pt(0)

    for lvl, size in ((1, 15), (2, 13), (3, 12)):
        hs = doc.styles[f"Heading {lvl}"]
        hs.font.name = FONT
        hs.font.size = Pt(size)
        hs.font.bold = True
        hs.font.color.rgb = ACCENT if lvl == 1 else ACCENT2
        hs.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        hs.paragraph_format.space_before = Pt(12 if lvl == 1 else 8)
        hs.paragraph_format.space_after = Pt(5)
        hs.paragraph_format.keep_with_next = True


def add_runs_with_bold(par, text, size=None, color=None):
    for i, chunk in enumerate(text.split("**")):
        if not chunk:
            continue
        r = par.add_run(chunk)
        r.bold = (i % 2 == 1)
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
    return par


def para(doc, text="", bold=False, size=None, italic=False, align=None,
         space_before=None, space_after=None, indent=None, color=None):
    p = doc.add_paragraph()
    if text:
        if "**" in text:
            add_runs_with_bold(p, text, size=size, color=color)
        else:
            r = p.add_run(text)
            if size:
                r.font.size = Pt(size)
            if color:
                r.font.color.rgb = color
        if bold:
            for r in p.runs:
                r.bold = True
        if italic:
            for r in p.runs:
                r.italic = True
    pf = p.paragraph_format
    if align is not None:
        p.alignment = align
    if space_before is not None:
        pf.space_before = Pt(space_before)
    if space_after is not None:
        pf.space_after = Pt(space_after)
    if indent is not None:
        pf.first_line_indent = Cm(indent)
    return p


_NUM_ID = [200]


def _ensure_numbering(doc):
    numbering = doc.part.numbering_part.element
    marker = "910"
    if numbering.find(qn("w:abstractNum")) is not None:
        for a in numbering.findall(qn("w:abstractNum")):
            if a.get(qn("w:abstractNumId")) == marker:
                return marker

    absn = OxmlElement("w:abstractNum")
    absn.set(qn("w:abstractNumId"), marker)
    nsid = OxmlElement("w:nsid"); nsid.set(qn("w:val"), "2B3C4D5E"); absn.append(nsid)
    mlt = OxmlElement("w:multiLevelType"); mlt.set(qn("w:val"), "singleLevel"); absn.append(mlt)

    lvl = OxmlElement("w:lvl"); lvl.set(qn("w:ilvl"), "0")
    st = OxmlElement("w:start"); st.set(qn("w:val"), "1"); lvl.append(st)
    fmt = OxmlElement("w:numFmt"); fmt.set(qn("w:val"), "decimal"); lvl.append(fmt)
    txt = OxmlElement("w:lvlText"); txt.set(qn("w:val"), "%1."); lvl.append(txt)
    jc = OxmlElement("w:lvlJc"); jc.set(qn("w:val"), "left"); lvl.append(jc)
    ppr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind"); ind.set(qn("w:left"), "567"); ind.set(qn("w:hanging"), "284")
    ppr.append(ind); lvl.append(ppr)
    absn.append(lvl)

    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(absn)
    else:
        numbering.append(absn)
    return marker


def _new_num_id(doc):
    numbering = doc.part.numbering_part.element
    aid = _ensure_numbering(doc)
    _NUM_ID[0] += 1
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(_NUM_ID[0]))
    a = OxmlElement("w:abstractNumId"); a.set(qn("w:val"), aid)
    num.append(a)
    numbering.append(num)
    return str(_NUM_ID[0])


def list_items(doc, items, numbered=False):
    num_id = _new_num_id(doc) if numbered else None
    for it in items:
        p = doc.add_paragraph()
        add_runs_with_bold(p, it)
        pf = p.paragraph_format
        pf.space_after = Pt(1.5)
        pf.line_spacing = 1.1
        if numbered:
            pPr = p._p.get_or_add_pPr()
            numPr = OxmlElement("w:numPr")
            ilvl = OxmlElement("w:ilvl"); ilvl.set(qn("w:val"), "0"); numPr.append(ilvl)
            nid = OxmlElement("w:numId"); nid.set(qn("w:val"), num_id); numPr.append(nid)
            pPr.append(numPr)
        else:
            pf.left_indent = Cm(0.75)
            pf.first_line_indent = Cm(-0.35)
            # маркер-тире
            run0 = p.runs[0]
            pPr = p._p.get_or_add_pPr()
            # используем обычный дефис в тексте
            run0.text = "– " + run0.text


def merge_empty_vertical(table):
    n_cols = len(table.columns)
    for ci in range(n_cols):
        col = table.columns[ci]
        start = None
        for ri, cell in enumerate(col.cells):
            if cell.text.strip() == "":
                if start is None:
                    start = ri
            else:
                if start is not None and ri - start > 1:
                    try:
                        col.cells[start].merge(col.cells[ri - 1])
                    except Exception:
                        pass
                start = None
        if start is not None and len(col.cells) - start > 1:
            try:
                col.cells[start].merge(col.cells[len(col.cells) - 1])
            except Exception:
                pass


def make_table(doc, header, rows, widths=None):
    n_cols = len(header)
    table = doc.add_table(rows=1, cols=n_cols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    hdr = table.rows[0]
    for i, h in enumerate(header):
        cell = hdr.cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r.font.name = FONT
        set_cell_bg(cell, "1B4D3E")
        set_cell_margins(cell)
        p.paragraph_format.space_after = Pt(0)

    trPr = hdr._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)

    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cell = cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            add_runs_with_bold(p, str(val), size=10)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.03
            set_cell_margins(cell)

    merge_empty_vertical(table)

    if widths is None:
        # ширины по умолчанию: первый столбец уже, остальные равные
        if n_cols == 1:
            widths = [17.0]
        elif n_cols == 2:
            widths = [4.4, 12.6]
        elif n_cols == 3:
            widths = [3.9, 6.55, 6.55]
        else:
            widths = [3.4] + [13.6 / (n_cols - 1)] * (n_cols - 1)

    total = sum(widths)
    target = 17.0
    widths = [w * target / total for w in widths]
    for row in table.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)

    tbl = table._tbl
    tblPr = tbl.tblPr
    layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed"); tblPr.append(layout)
    tblW = OxmlElement("w:tblW"); tblW.set(qn("w:w"), str(int(target * 567))); tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 567)))

    para(doc, "", space_after=1)
    return table


def render(doc, blocks):
    for b in blocks:
        kind = b[0]
        if kind == "p":
            para(doc, b[1], align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=0.9, space_after=4)
        elif kind == "b":
            list_items(doc, b[1], numbered=False)
        elif kind == "num":
            list_items(doc, b[1], numbered=True)
        elif kind == "t":
            make_table(doc, b[1], b[2])


# ---------------------------------------------------------------- документ
def build():
    doc = Document()
    style_document(doc)

    sec = doc.sections[0]
    sec.top_margin = Cm(1.8)
    sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(1.5)
    add_page_number_footer(sec)

    # -------------------- титул
    para(doc, "", space_after=30)
    para(doc, "ЗАЧЁТ", bold=True, size=24, align=WD_ALIGN_PARAGRAPH.CENTER, color=ACCENT)
    para(doc, "по курсу", size=12, align=WD_ALIGN_PARAGRAPH.CENTER, color=GREY, space_after=2)
    para(doc, "«МЕНЕДЖМЕНТ В ПРОФЕССИОНАЛЬНОЙ ДЕЯТЕЛЬНОСТИ»",
         bold=True, size=16, align=WD_ALIGN_PARAGRAPH.CENTER, color=ACCENT2, space_after=22)
    para(doc, "ОТВЕТЫ НА БИЛЕТЫ — КРАТКО И ПРОСТЫМИ СЛОВАМИ",
         bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=6)
    para(doc, "12 билетов · 24 вопроса · шпаргалка для быстрого повторения",
         size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER, color=GREY, space_after=50)
    para(doc, "Составлено по материалам лекций и открытым источникам",
         size=11, align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, space_after=2)
    para(doc, "Перечень источников — в конце документа",
         size=11, align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, space_after=2)
    para(doc, "2026 г.", size=11, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=50)

    doc.add_page_break()

    # -------------------- содержание
    doc.add_heading("Содержание", level=1)
    for t in TICKETS:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.space_before = Pt(4)
        r = p.add_run(f"Билет № {t['num']}")
        r.bold = True
        r.font.size = Pt(11)
        r.font.color.rgb = ACCENT2
        for i, q in enumerate(t["q"], start=1):
            pp = doc.add_paragraph()
            pp.paragraph_format.space_after = Pt(0)
            pp.paragraph_format.left_indent = Cm(0.7)
            rr = pp.add_run(f"{i}. {q['q']}")
            rr.font.size = Pt(10.5)
    doc.add_page_break()

    # -------------------- билеты
    for ti, t in enumerate(TICKETS):
        h = doc.add_heading(f"Билет № {t['num']}", level=1)
        h.paragraph_format.space_before = Pt(0 if ti == 0 else 4)

        for qi, q in enumerate(t["q"], start=1):
            doc.add_heading(f"Вопрос {qi}. {q['q']}", level=2)
            render(doc, q["bf"])
            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(3)
            sp.paragraph_format.space_before = Pt(1)
            r = sp.add_run("Источник: " + q["src"] + ".")
            r.italic = True
            r.font.size = Pt(8.5)
            r.font.color.rgb = GREY

        if ti != len(TICKETS) - 1:
            doc.add_page_break()

    # -------------------- справка
    doc.add_page_break()
    doc.add_heading("Справка: откуда взяты ответы", level=1)
    para(doc, "Ответы написаны простыми словами по материалам лекций курса. "
              "Если в лекциях темы не было, использованы открытые источники из интернета.",
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=0.9, space_after=6)

    doc.add_heading("1. Файлы лекций", level=2)
    lect = [
        ["«Менеджмент введение»", "Понятие менеджмента, принципы Файоля, школы, функции и роли менеджера"],
        ["«Менеджмент проф деятельности 28.09»", "Власть, лидерство, стили, организационные структуры"],
        ["«Менеджмент_внеш_и_внутр_ср_орагнизации»", "Организация и её признаки, жизненный цикл, внешняя и внутренняя среда, типы структур"],
        ["«Менеджмент в професиональной деятельности 14.09»", "Организация, миссия, цели, внешняя среда (микро/макро), внутренняя среда"],
        ["«Менеджмент проф деятельности 21.09»", "Планирование: этапы, формы, виды планов, миссия, цели"],
        ["«Менеджмент проф деятельности 05.10»", "Классификация организаций, ООО/АО, унитарные предприятия, матричная структура"],
        ["«Менеджмент проф деятельности 12.10»", "Функции управления, мотивация (Маслоу, Герцберг), контроль, методы управления, стили"],
        ["«Менеджмент проф деятельности 19.10»", "Мотивация и оплата труда, SMART"],
        ["«Менеджмент проф деятельности 26.10»", "Файл пустой — не использовался"],
    ]
    make_table(doc, ["Документ", "Что взято"], lect, [6.0, 11.0])

    doc.add_heading("2. Темы, взятые из интернета", level=2)
    web = [
        ["Билет 1", "«Предприниматель vs менеджер: 10 отличий мышления» — viumvc.ru"],
        ["Билет 2", "«Деловое общение: понятие, виды, формы» — arhcollege.ru; «Конфликты в коллективе» — startexam.ru"],
        ["Билет 2", "«Деловые конфликты: причины и профилактика» — novainfo.ru"],
        ["Билет 2, 9", "«Уровни управления в организации» — milliard-v-bane.ru; «Иерархия руководителей» — spravochnick.ru"],
        ["Билет 5", "«Управленческое решение: понятие и этапы» — sky.pro; «Стадии и этапы принятия решений» — poznayka.org"],
        ["Билет 6", "«Модель Такмана: этапы развития команды» — hr-director.ru; «Управление командой» — mnia.ru"],
        ["Билет 6", "«Контроль как функция менеджмента» — intuit.ru; «Процесс контроля» — econ.wikireading.ru"],
        ["Билет 7", "«Управление по целям (MBO)» — up-pro.ru; «Дерево целей» — bigenc.ru"],
        ["Билет 7", "«Стили лидерства» — sber.pro; «Основные типы лидерства» — skyeng.ru"],
        ["Билет 8", "«Матрица Эйзенхауэра» — trends.rbc.ru; «Тайм-менеджмент» — top-technologies.ru"],
        ["Билет 8", "«Полномочия и делегирование прав» — studfile.net"],
        ["Билет 9", "«Коммуникационный процесс» — jobgrade.ru; учебное пособие КФУ по коммуникационному менеджменту"],
        ["Билет 9", "«Эффективность управления» — elitarium.ru; «Критерии и показатели эффективности менеджмента» — studfile.net"],
        ["Билет 10", "«Корпоративная культура» — ru.wikipedia.org; «Модель организационной культуры Шейна» — bigenc.ru"],
        ["Билет 11", "«Управление проектами: основные этапы» — fd.ru; «Ограничения проекта» — project-management.zis.by"],
        ["Билет 11", "«8 видов рисков в менеджменте» — sky.pro; «Риск-менеджмент» — kaiten.ru"],
        ["Билет 12", "«Способы оценки сотрудников» — azbuha.ru; «Методы оценки персонала» — azbuha.ru"],
        ["Билет 12", "«Миссия и цели предприятия» — elib.belstu.by; «Стратегии малого бизнеса» — vfmgiu.ru"],
    ]
    make_table(doc, ["Билет", "Источник"], web, [2.2, 14.8])

    para(doc, "Полная версия ответов (подробно, с определениями и таблицами) — в отдельном файле "
              "«Ответы_на_билеты_Менеджмент_в_профессиональной_деятельности.docx».",
         italic=True, size=9.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, color=GREY, space_before=4)

    # -------------------- свойства
    pkg_rels = doc.part.package.rels
    for rid, rel in list(pkg_rels.items()):
        if rel.reltype.endswith("/thumbnail"):
            del pkg_rels[rid]

    cp = doc.core_properties
    cp.title = "Ответы на билеты КРАТКО. Зачёт по курсу «Менеджмент в профессиональной деятельности»"
    cp.subject = "Краткие ответы на экзаменационные билеты простыми словами"
    cp.author = ""
    cp.last_modified_by = ""
    cp.keywords = "менеджмент, зачёт, билеты, кратко, шпаргалка"
    cp.comments = "Короткая версия ответов по материалам лекций и открытых источников"
    cp.category = "Учебные материалы"
    import datetime as _dt
    cp.created = _dt.datetime(2026, 12, 14, 10, 0, 0)
    cp.modified = _dt.datetime(2026, 12, 14, 10, 0, 0)
    cp.revision = 1

    doc.save(OUTPUT)
    print("Сохранено:", OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    build()

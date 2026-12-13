# -*- coding: utf-8 -*-
"""
Генератор документа с ответами на билеты зачёта по курсу
«Менеджмент в профессиональной деятельности».
"""
import os
import sys
import io

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from content_a import TICKETS_A
from content_b import TICKETS_B
from content_c import TICKETS_C

TICKETS = TICKETS_A + TICKETS_B + TICKETS_C

OUTPUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                      "Ответы_на_билеты_Менеджмент_в_профессиональной_деятельности.docx")

FONT = "Times New Roman"
ACCENT = RGBColor(0x1F, 0x3A, 0x5F)     # тёмно-синий
ACCENT2 = RGBColor(0x2E, 0x5A, 0x88)
GREY = RGBColor(0x44, 0x44, 0x44)


# ---------------------------------------------------------------- утилиты
def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_cell_margins(cell, top=60, start=90, bottom=60, end=90):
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
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)
    run.font.size = Pt(10)
    run.font.name = FONT


def style_document(doc):
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    pf = st.paragraph_format
    pf.line_spacing = 1.15
    pf.space_after = Pt(4)
    pf.space_before = Pt(0)

    for lvl, size in ((1, 16), (2, 14), (3, 12.5)):
        hs = doc.styles[f"Heading {lvl}"]
        hs.font.name = FONT
        hs.font.size = Pt(size)
        hs.font.bold = True
        hs.font.color.rgb = ACCENT if lvl == 1 else ACCENT2
        hs.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        hs.paragraph_format.space_before = Pt(14 if lvl == 1 else 10)
        hs.paragraph_format.space_after = Pt(6)
        hs.paragraph_format.keep_with_next = True


def add_runs_with_bold(par, text, size=None, color=None):
    """Поддержка **жирного** внутри строки."""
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
         space_before=None, space_after=None, indent=None, color=None, style=None):
    p = doc.add_paragraph(style=style)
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


_NUM_ID = [100]


def _ensure_numbering(doc):
    """Создаём собственный abstractNum для нумерованных списков (отступ 1 см, старт с 1)."""
    numbering = doc.part.numbering_part.element
    marker = "900"  # наш abstractNumId
    if numbering.find(qn("w:abstractNum")) is not None:
        for a in numbering.findall(qn("w:abstractNum")):
            if a.get(qn("w:abstractNumId")) == marker:
                return marker

    absn = OxmlElement("w:abstractNum")
    absn.set(qn("w:abstractNumId"), marker)
    nsid = OxmlElement("w:nsid")
    nsid.set(qn("w:val"), "1A2B3C4D")
    absn.append(nsid)
    mlt = OxmlElement("w:multiLevelType")
    mlt.set(qn("w:val"), "singleLevel")
    absn.append(mlt)

    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    st = OxmlElement("w:start"); st.set(qn("w:val"), "1"); lvl.append(st)
    fmt = OxmlElement("w:numFmt"); fmt.set(qn("w:val"), "decimal"); lvl.append(fmt)
    txt = OxmlElement("w:lvlText"); txt.set(qn("w:val"), "%1."); lvl.append(txt)
    jc = OxmlElement("w:lvlJc"); jc.set(qn("w:val"), "left"); lvl.append(jc)
    ppr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "567")
    ind.set(qn("w:hanging"), "284")
    ppr.append(ind)
    lvl.append(ppr)
    absn.append(lvl)

    # abstractNum должны идти перед num
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(absn)
    else:
        numbering.append(absn)
    return marker


def _new_num_id(doc):
    numbering = doc.part.numbering_part.element
    abstract_id = _ensure_numbering(doc)
    _NUM_ID[0] += 1
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(_NUM_ID[0]))
    abstract = OxmlElement("w:abstractNumId")
    abstract.set(qn("w:val"), abstract_id)
    num.append(abstract)
    numbering.append(num)
    return str(_NUM_ID[0])


def bullet(doc, items, numbered=False):
    style = "List Bullet" if not numbered else "Normal"
    num_id = _new_num_id(doc) if numbered else None
    for it in items:
        p = doc.add_paragraph(style=style)
        add_runs_with_bold(p, it)
        pf = p.paragraph_format
        pf.space_after = Pt(2)
        pf.line_spacing = 1.12
        if numbered:
            pPr = p._p.get_or_add_pPr()
            numPr = OxmlElement("w:numPr")
            ilvl = OxmlElement("w:ilvl")
            ilvl.set(qn("w:val"), "0")
            nid = OxmlElement("w:numId")
            nid.set(qn("w:val"), num_id)
            numPr.append(ilvl)
            numPr.append(nid)
            pPr.append(numPr)
        else:
            pf.left_indent = Cm(0.75)
            pf.first_line_indent = Cm(-0.35)


def make_table(doc, header, rows, widths):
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
        r.font.size = Pt(10.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r.font.name = FONT
        set_cell_bg(cell, "1F3A5F")
        set_cell_margins(cell)
        p.paragraph_format.space_after = Pt(0)

    trPr = hdr._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)

    for ridx, row in enumerate(rows):
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cell = cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            add_runs_with_bold(p, str(val), size=10.5)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            set_cell_margins(cell)

    merge_empty_vertical(table)

    # нормализуем ширины так, чтобы сумма точно совпадала с шириной текста
    total = sum(widths)
    target = 17.0
    widths = [w * target / total for w in widths]
    for row in table.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)

    tbl = table._tbl
    tblPr = tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(target * 567)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 567)))

    para(doc, "", space_after=2)
    return table



def merge_empty_vertical(table):
    """Вертикально объединяем ячейки, если в столбце идут подряд пустые значения."""
    n_cols = len(table.columns)
    for ci in range(n_cols):
        col = table.columns[ci]
        start = None
        for ri, cell in enumerate(col.cells):
            txt = cell.text.strip()
            if txt == "":
                if start is None:
                    start = ri
            else:
                if start is not None and ri - start > 1:
                    try:
                        a = col.cells[start].merge(col.cells[ri - 1])
                        a.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    except Exception:
                        pass
                start = None
        # хвост
        if start is not None and len(col.cells) - start > 1:
            try:
                col.cells[start].merge(col.cells[len(col.cells) - 1])
            except Exception:
                pass


def render_blocks(doc, blocks):
    for b in blocks:
        kind = b[0]
        if kind == "p":
            para(doc, b[1], align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=1.0, space_after=5)
        elif kind == "h3":
            h = doc.add_heading(b[1], level=3)
            h.paragraph_format.space_before = Pt(8)
        elif kind == "ul":
            bullet(doc, b[1], numbered=False)
        elif kind == "ol":
            bullet(doc, b[1], numbered=True)
        elif kind == "table":
            make_table(doc, b[1], b[2], b[3])


# ---------------------------------------------------------------- документ
def build():
    doc = Document()
    style_document(doc)

    sec = doc.sections[0]
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(1.5)
    add_page_number_footer(sec)

    # ---------------- титульный лист
    para(doc, "", space_after=40)
    para(doc, "ЗАЧЁТ", bold=True, size=26, align=WD_ALIGN_PARAGRAPH.CENTER, color=ACCENT)
    para(doc, "по курсу", size=13, align=WD_ALIGN_PARAGRAPH.CENTER, color=GREY, space_after=2)
    para(doc, "«МЕНЕДЖМЕНТ В ПРОФЕССИОНАЛЬНОЙ ДЕЯТЕЛЬНОСТИ»",
         bold=True, size=18, align=WD_ALIGN_PARAGRAPH.CENTER, color=ACCENT2, space_after=24)
    para(doc, "ОТВЕТЫ НА ЭКЗАМЕНАЦИОННЫЕ БИЛЕТЫ",
         bold=True, size=15, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=10, space_after=6)
    para(doc, "12 билетов · 24 вопроса", size=12.5, align=WD_ALIGN_PARAGRAPH.CENTER,
         color=GREY, space_after=60)
    para(doc, "Документ подготовлен по материалам лекций курса", size=11.5,
         align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, space_after=2)
    para(doc, "с дополнением из открытых источников (справка — в конце документа)",
         size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, space_after=2)
    para(doc, "2026 г.", size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=60)

    doc.add_page_break()

    # ---------------- содержание
    doc.add_heading("Содержание", level=1)
    for t in TICKETS:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.space_before = Pt(5)
        r = p.add_run(f"Билет № {t['num']}")
        r.bold = True
        r.font.size = Pt(11.5)
        r.font.color.rgb = ACCENT2
        for i, q in enumerate(t["questions"], start=1):
            pp = doc.add_paragraph()
            pp.paragraph_format.space_after = Pt(1)
            pp.paragraph_format.left_indent = Cm(0.8)
            rr = pp.add_run(f"{i}. {q['q']}")
            rr.font.size = Pt(11)
    doc.add_page_break()

    # ---------------- билеты
    for ti, t in enumerate(TICKETS):
        h = doc.add_heading(f"Билет № {t['num']}", level=1)
        h.paragraph_format.space_before = Pt(0 if ti == 0 else 6)

        for qi, q in enumerate(t["questions"], start=1):
            hq = doc.add_heading(f"Вопрос {qi}. {q['q']}", level=2)
            render_blocks(doc, q["blocks"])
            # источник по вопросу — мелкой строкой
            src_parts = []
            if q["lect"]:
                src_parts.append("материалы лекций — " + "; ".join(
                    x.replace(".docx", "") for x in q["lect"]))
            if q["web"]:
                src_parts.append("дополнительно — открытые источники (перечень в справке в конце документа)")
            if src_parts:
                sp = doc.add_paragraph()
                sp.paragraph_format.space_after = Pt(4)
                sp.paragraph_format.space_before = Pt(2)
                r = sp.add_run("Источники ответа: " + "; ".join(src_parts) + ".")
                r.italic = True
                r.font.size = Pt(9)
                r.font.color.rgb = GREY

        if ti != len(TICKETS) - 1:
            doc.add_page_break()

    # ---------------- справка об источниках
    doc.add_page_break()
    doc.add_heading("Справка об использованных источниках", level=1)

    para(doc, "Ответы подготовлены на основе материалов курса «Менеджмент в профессиональной деятельности» "
              "с дополнением сведениями из открытых источников там, где материал лекций не раскрывал вопрос полностью. "
              "Ниже приведён перечень документов и источников по каждому билету.",
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=1.0, space_after=8)

    doc.add_heading("1. Материалы лекций курса (папка «Лекции»)", level=2)
    lect_rows = [
        ["1", "Менеджмент введение.docx", "Понятие менеджмента, виды управления, принципы Файоля, история школ, функции и роли менеджера"],
        ["2", "Менеджмент проф деятельности 28.09.docx", "Власть и лидерство, типы лидеров, теории X и Y, организационные структуры"],
        ["3", "Менеджмент_внеш_и_внутр_ср_орагнизации.docx", "Организация и её признаки, классификация, жизненный цикл, внешняя и внутренняя среда, типы структур с плюсами и минусами"],
        ["4", "Менеджмент в професиональной деятельности 14.09.docx", "Организация, признаки, миссия, цели, типология, внешняя среда (микро- и макросреда), внутренняя среда"],
        ["5", "Менеджмент проф деятельности 21.09.docx", "Планирование: этапы, задачи, формы, виды планов, стратегическое и тактическое планирование, миссия, цели"],
        ["6", "Менеджмент проф деятельности 05.10.docx", "Организация как объект управления, классификация организаций, ООО и АО, унитарные предприятия, кооперативы, матричная структура"],
        ["7", "Менеджмент проф деятельности 12.10.docx", "Функции управления, мотивация (содержательные и процессуальные теории, Маслоу, Герцберг), контроль и его виды, методы управления, стили руководства"],
        ["8", "Менеджмент проф деятельности 19.10.docx", "Мотивация и оплата труда, типы трудовой мотивации, SMART"],
        ["9", "Менеджмент проф деятельности 26.10.docx", "Файл не содержит текста (пустой документ) — не использовался"],
    ]
    make_table(doc, ["№", "Документ", "Что использовано"], lect_rows, [1.0, 6.2, 9.4])

    doc.add_heading("2. Дополнительные открытые источники", level=2)
    para(doc, "Использованы для вопросов, по которым в лекциях не было достаточного материала "
              "(деловое общение и конфликты, управленческие решения, команда и делегирование, "
              "коммуникации, оценка эффективности, корпоративная культура, управление проектами, риски, "
              "оценка персонала, стратегический менеджмент, тайм-менеджмент, уровни управления).",
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=1.0, space_after=6)

    # собираем уникальные веб-источники по билетам
    web_rows = []
    for t in TICKETS:
        for qi, q in enumerate(t["questions"], start=1):
            if q["web"]:
                for title, url in q["web"]:
                    web_rows.append([f"Билет {t['num']}, в. {qi}", title, url])
    make_table(doc, ["Билет", "Публикация", "Адрес"], web_rows, [2.0, 7.4, 7.2])

    doc.add_heading("3. Соответствие «вопрос — источник»", level=2)
    map_rows = []
    for t in TICKETS:
        for qi, q in enumerate(t["questions"], start=1):
            lec = "Лекции: " + ", ".join(
                x.replace(".docx", "") for x in q["lect"]) if q["lect"] else "—"
            if q["lect"] and q["web"]:
                basis = "Лекции + интернет"
            elif q["lect"]:
                basis = "Только лекции"
            else:
                basis = "Только интернет"
            map_rows.append([f"Билет {t['num']}, в. {qi}", q["q"], lec, basis])
    make_table(doc, ["Билет, вопрос", "Формулировка вопроса", "Использованные материалы лекций", "Основа"],
               map_rows, [2.3, 6.6, 5.3, 2.2])

    para(doc, "", space_after=6)
    para(doc, "Примечание. Содержание ответов изложено по существу вопроса и при необходимости "
              "дополнено общепринятыми в менеджменте определениями и классификациями. "
              "Ссылки на открытые источники приведены для проверки и углублённого изучения материала.",
         italic=True, size=10, align=WD_ALIGN_PARAGRAPH.JUSTIFY, color=GREY)

    # убираем унаследованную от шаблона миниатюру (показывает чужую первую страницу)
    pkg_rels = doc.part.package.rels
    for rid, rel in list(pkg_rels.items()):
        if rel.reltype.endswith("/thumbnail"):
            del pkg_rels[rid]

    cp = doc.core_properties
    cp.title = "Ответы на билеты. Зачёт по курсу «Менеджмент в профессиональной деятельности»"
    cp.subject = "Менеджмент в профессиональной деятельности — ответы на экзаменационные билеты"
    cp.author = ""
    cp.last_modified_by = ""
    cp.keywords = "менеджмент, зачёт, билеты, ответы, лекции"
    cp.comments = "Подготовлено по материалам лекций с дополнением из открытых источников"
    cp.category = "Учебные материалы"
    import datetime as _dt
    cp.created = _dt.datetime(2026, 12, 13, 10, 0, 0)
    cp.modified = _dt.datetime(2026, 12, 13, 10, 0, 0)
    cp.revision = 1

    doc.save(OUTPUT)
    print("Сохранено:", OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    build()

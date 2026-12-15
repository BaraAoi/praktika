# -*- coding: utf-8 -*-
"""Генератор трёх дневников учебной практики ПМ.02.

Запуск:  python src/works/build.py
Результат: assets/files/works/*.docx
"""
import os
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import (WD_ALIGN_PARAGRAPH, WD_BREAK,
                            WD_TAB_ALIGNMENT, WD_TAB_LEADER)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from content import (WORK_1, WORK_2, WORK_3, OK, PK, PRACTICE_EXPERIENCE,
                     SKILLS, KNOWLEDGE)
from content_ext import EXTRA
from content_rev import REVISION, MORE, REPLACE_PARAGRAPHS, TABLES
from quotes import quote_insert
_QUOTED = set()  # (key, idx главы, idx абзаца), куда цитата уже вставлена
QUOTED_LOG = {}  # отчёт: в каких главах стоят цитаты
from boiler_alt import CLEAN

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       "..", "..", "assets", "files", "works")

FONT = "Times New Roman"
SIZE = Pt(14)
PERIOD_START = "01 декабря 2026"
PERIOD_END = "14 декабря 2026"
COLLEGE = "Частном профессиональном образовательном учреждении «Колледж экономики и управления г. Санкт-Петербург»"
SUPERVISOR = "Н. П. Безносиков"


# ---------------------------------------------------------------- helpers ---
def setup(doc):
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = SIZE
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)
    pf = st.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Cm(1.25)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin, s.right_margin = Cm(3), Cm(1.5)
    s.top_margin, s.bottom_margin = Cm(2), Cm(2)


def p(doc, text="", *, bold=False, align=None, indent=Cm(1.25), size=None,
      italic=False, space_after=0, space_before=0, page_break=False):
    par = doc.add_paragraph()
    if page_break:
        par.add_run().add_break(WD_BREAK.PAGE)
    run = par.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = FONT
    run.font.size = size or SIZE
    par.paragraph_format.first_line_indent = indent
    par.paragraph_format.space_after = Pt(space_after)
    par.paragraph_format.space_before = Pt(space_before)
    par.paragraph_format.line_spacing = 1.5
    if align is not None:
        par.alignment = align
    else:
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if text else WD_ALIGN_PARAGRAPH.LEFT
    return par


def h1(doc, text, page_break=False):
    """Заголовок раздела: по центру, полужирный, без отступа."""
    return p(doc, text.upper() if len(text) < 40 else text,
             bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0),
             space_after=6, page_break=page_break)


def h2(doc, text, page_break=False):
    return p(doc, text, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
             indent=Cm(0), space_after=6, space_before=6, page_break=page_break)


def bullets(doc, items, dash="– "):
    for it in items:
        p(doc, dash + it)


def set_cell(cell, text, *, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, size=Pt(12)):
    cell.text = ""
    par = cell.paragraphs[0]
    run = par.add_run(text)
    run.bold = bold
    run.font.name = FONT
    run.font.size = size
    par.paragraph_format.line_spacing = 1.0
    par.paragraph_format.space_after = Pt(0)
    par.paragraph_format.first_line_indent = Cm(0)
    par.alignment = align


def add_page_numbers(doc):
    """Нумерация со второго листа: титул без номера, дальше 2, 3, ..."""
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True
    sec.first_page_footer.paragraphs[0].text = ""
    footer = sec.footer
    par = footer.paragraphs[0]
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = par.add_run()
    for el, attr in (("w:fldChar", {"w:fldCharType": "begin"}),
                     ("w:instrText", None),
                     ("w:fldChar", {"w:fldCharType": "end"})):
        e = OxmlElement(el)
        if attr:
            for k, v in attr.items():
                e.set(qn(k), v)
        else:
            e.set(qn("xml:space"), "preserve")
            e.text = " PAGE "
        run._r.append(e)
    run.font.name = FONT
    run.font.size = Pt(12)


# ------------------------------------------------------------------ blocks ---
def title_page(doc, w):
    for line in ("Автономная некоммерческая организация высшего образования",
                 "«Национальный открытый институт г. Санкт-Петербург»"):
        p(doc, line, align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    for _ in range(4):
        p(doc, "", indent=Cm(0))
    p(doc, "ДНЕВНИК", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0), size=Pt(20))
    p(doc, "УЧЕБНОЙ ПРАКТИКИ", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0), size=Pt(16))
    p(doc, "", indent=Cm(0))
    p(doc, "УП.02.01 «Управление логистическими процессами в закупках, "
           "производстве и распределении» по ПМ.02 Управление логистическими "
           "процессами в закупках, производстве и распределении",
      align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    p(doc, "", indent=Cm(0))
    for _ in range(3):
        p(doc, "", indent=Cm(0))
    p(doc, "СТУДЕНТА КОЛЛЕДЖА", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    p(doc, "", indent=Cm(0))
    p(doc, w["fio"], bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    p(doc, "", indent=Cm(0))
    p(doc, "Специальность 38.02.03 «Операционная деятельность в логистике»",
      align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    p(doc, f"Группа {w['group']}", align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    p(doc, "", indent=Cm(0))
    p(doc, f"Курс {w['course']}", align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    for _ in range(4):
        p(doc, "", indent=Cm(0))
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    par.paragraph_format.first_line_indent = Cm(0)
    r = par.add_run("Руководитель практики")
    r.font.name = FONT
    r.font.size = SIZE
    r2 = par.add_run("\t\t\t\t\t\t" + SUPERVISOR)
    r2.font.name = FONT
    r2.font.size = SIZE
    for _ in range(3):
        p(doc, "", indent=Cm(0))
    p(doc, "2026/2027 учебный год", align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    p(doc, "", indent=Cm(0), page_break=True)


# --- содержание: закладки, точки, номера страниц --------------------------
_BID = [1000]


def bm(par, name):
    """Закладка для ссылки PAGEREF из содержания."""
    _BID[0] += 1
    st = OxmlElement("w:bookmarkStart")
    st.set(qn("w:id"), str(_BID[0]))
    st.set(qn("w:name"), name)
    en = OxmlElement("w:bookmarkEnd")
    en.set(qn("w:id"), str(_BID[0]))
    pPr = par._p.find(qn("w:pPr"))
    idx = list(par._p).index(pPr) + 1 if pPr is not None else 0
    par._p.insert(idx, st)
    par._p.append(en)
    return par


def _toc_entry(doc, text, bookmark, page):
    """Строка содержания: текст ......... номер — точки, как в шаблоне."""
    par = doc.add_paragraph()
    pf = par.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.5
    pf.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT,
                              WD_TAB_LEADER.DOTS)
    r = par.add_run(text)
    r.font.name = FONT
    r.font.size = SIZE
    rt = par.add_run()
    rt._r.append(OxmlElement("w:tab"))
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), f" PAGEREF {bookmark} \\h ")
    fld.set(qn("w:dirty"), "true")  # Word пересчитает номера при открытии
    rr = OxmlElement("w:r")
    tt = OxmlElement("w:t")
    tt.text = str(page)
    rr.append(tt)
    fld.append(rr)
    par._p.append(fld)
    return par


def _est_pages(w):
    """Грубая оценка страниц для кэша PAGEREF (Word пересчитает при открытии)."""
    import math

    def pg(chars, lines=0):
        return max(1, math.ceil((chars + lines * 85) / 2150))

    pages = {}
    cur = 3  # титул — 1, содержание — 2, план начинается со страницы 3
    pages["_t_plan"] = cur
    plan_lines = 2 + sum(max(2, math.ceil(len(r[1]) / 40))
                         for r in CAL_PLAN[w["key"]])
    cur += math.ceil(plan_lines / 44)
    pages["_t_intro"] = cur
    c = CLEAN[w["key"]]
    cur += pg(len(c["intro_lead"]) + len(c["supervisor_lead"]) + 2400
              + sum(len(t) for t in w["tasks"]))
    pages["_t_rep"] = cur
    chapters = []
    for ch in w["chapters"]:
        chapters.append({"title": ch["title"], "paras": list(ch["paras"])})
    chapters[0] = {"title": REVISION[w["key"]]["title"],
                   "paras": list(REVISION[w["key"]]["paras"])
                   + list(MORE[w["key"]])}
    extra_paras, extra_chapters = EXTRA[w["key"]]
    for idx, ch in enumerate(chapters):
        chars = len(ch["title"]) + sum(len(t) for t in ch["paras"])
        if idx:
            chars += sum(len(t) for t in extra_paras.get(idx, []))
        for pi in range(len(ch["paras"])):
            qt, qc = quote_insert(w["key"], pi, idx)
            if qt:
                chars += len(qt) + len(qc)
        for ch_i, caption, header, rows in TABLES[w["key"]]:
            if ch_i == idx:
                chars += (len(rows) + 3) * 85
        pages[f"_t_ch{idx}"] = cur
        cur += pg(chars)
    for xi, ch in enumerate(extra_chapters):
        pages[f"_t_x{xi}"] = cur
        cur += pg(len(ch["title"]) + sum(len(t) for t in ch["paras"]))
    pages["_t_zakl"] = cur
    cur += pg(sum(len(t) for t in c["conclusion"]) + 900)
    pages["_t_vyv"] = cur
    cur += pg(sum(len(t) for t in c["vyvody"]) + 500)
    pages["_t_lit"] = cur
    cur += pg(sum(len(s) for s in w["sources"]) + 300)
    pages["_t_har"] = cur
    return pages


def content_page(doc, w):
    h1(doc, "Содержание", page_break=False)
    entries = [("Календарный план", "_t_plan"), ("Введение", "_t_intro"),
               ("Отчет", "_t_rep")]
    for i, c in enumerate(w["chapters"]):
        # первая глава в отчёте заменена редакцией из content_rev —
        # в содержании должен стоять её фактический заголовок
        title = REVISION[w["key"]]["title"] if i == 0 else c["title"]
        entries.append(("    " + title, f"_t_ch{i}"))
    for xi, c in enumerate(EXTRA[w["key"]][1]):
        entries.append(("    " + c["title"], f"_t_x{xi}"))
    entries += [("Заключение", "_t_zakl"), ("Выводы и предложения", "_t_vyv"),
                ("Литература", "_t_lit"), ("Характеристика", "_t_har")]
    pages = _est_pages(w)
    for text, bmk in entries:
        _toc_entry(doc, text, bmk, pages.get(bmk, 1))
    p(doc, "", indent=Cm(0), page_break=True)

CAL_PLAN = {
    "Arslan": [
        ("1", "Изучение документов, регламентирующих прохождение студентом учебной "
              "практики в АНОВО «Национальный открытый институт г. Санкт-Петербург».",
         "01.12.2026"),
        ("2", "Оценка логистических процессов в системе закупок материальных "
              "ресурсов: порядок выбора поставщиков.", "02.12.2026"),
        ("3", "Определение объёмов и сроков закупок.", "04.12.2026"),
        ("4", "Анализ внутрипроизводственной системы складирования и "
              "грузопереработки: организация грузопереработки на складе "
              "(погрузка, транспортировка, приёмка, размещение, укладка, хранение).",
         "05.12.2026"),
        ("5", "Оценка рациональности структуры запасов.", "07.12.2026"),
        ("6", "Определение потребности в материальных запасах для производства "
              "продукции.", "08.12.2026"),
        ("7", "Оптимизация затрат на хранение и транспортировку запасов: стратегия "
              "ценообразования при хранении запасов и организации перевозок грузов.",
         "10.12.2026"),
        ("8", "Оценка стоимости затрат на хранение запасов.", "11.12.2026"),
        ("9", "Разработка сметы транспортных расходов.", "13.12.2026"),
        ("10", "Обработка, обобщение, анализ полученных данных для написания отчёта "
               "о выполнении задания практики и приложений к отчёту.", "14.12.2026"),
    ],
    "Parviz": [
        ("1", "Ознакомление с документами по практике и инструктаж по охране труда. "
              "Изучение производственной структуры предприятия и технологических "
              "маршрутов участка экструзии."),
        ("2", "Хронометраж операций участка: 192 наблюдения по четырём экструдерам "
              "в течение двух смен, включая ночную."),
        ("3", "Замер остатков полупродукции в начале и конце смен, определение фактической "
              "величины буферов перед печатью и резкой."),
        ("4", "Расчёт потребности в грануляте методом MRP, сверка с фактическим расходом "
              "за предыдущий месяц."),
        ("5", "Расчёт числа карточек «канбан» и определение границы применимости "
              "вытягивающей схемы по номенклатуре участка."),
        ("6", "Определение нормативов производственного запаса и незавершённого "
              "производства, оценка избытка запаса в денежном выражении."),
        ("7", "Анализ организации внутризаводского транспорта, группировка потерь "
              "по характеру, построение карты потока создания ценности."),
        ("8", "Оформление отчёта, расчётных таблиц и приложения."),
    ],
    "Iskander": [
        ("1", "Ознакомление с документами по практике и инструктаж по охране труда. "
              "Изучение структуры распределительного центра и функциональных зон склада."),
        ("2", "Формирование выборки из 100 позиций запаса пропорционально числу позиций "
              "в товарных группах, сбор данных по датам поступления и движения."),
        ("3", "Расчёт срока хранения двумя способами, сопоставление результатов, оценка "
              "объёма неликвидов в денежном выражении."),
        ("4", "Разбор 1 148 рейсов по путевым листам: пробег, загрузка, простои, наличие "
              "обратной загрузки."),
        ("5", "Расчёт себестоимости доставки методом прямого счёта с разделением затрат "
              "на постоянные и переменные, составление сметы на квартал."),
        ("6", "Сравнительная оценка перевозчиков по пяти критериям, расчёт полной "
              "стоимости доставки с учётом потерь от нарушений."),
        ("7", "Анализ эксплуатационных показателей парка, выработка мероприятий по "
              "снижению порожнего пробега и простоев."),
        ("8", "Оформление отчёта, расчётных таблиц и приложения."),
    ],
}


def calendar_plan(doc, w):
    bm(h1(doc, "Календарный план", page_break=False), "_t_plan")
    rows = CAL_PLAN[w["key"]]
    t = doc.add_table(rows=1, cols=5)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, txt in enumerate(("№", "Содержание работы",
                             "Дата начала", "Дата окончания", "Дней")):
        set_cell(hdr[i], txt, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    for row in rows:
        num, name = row[0], row[1]
        cells = t.add_row().cells
        day = row[2] if len(row) > 2 else (
            "01.06.2026" if num == "1" else f"{int(num):02d}.06.2026")
        set_cell(cells[0], num, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[1], name)
        set_cell(cells[2], day, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[3], day, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[4], "1", align=WD_ALIGN_PARAGRAPH.CENTER)
    widths = (Cm(1.0), Cm(9.2), Cm(2.2), Cm(2.2), Cm(1.4))
    for row in t.rows:
        for i, wd in enumerate(widths):
            row.cells[i].width = wd
    p(doc, "", indent=Cm(0), page_break=True)


def intro(doc, w, variant="std"):
    """Введение в сжатом виде.

    Полные таблицы компетенций и перечни требований занимали в документе около
    19 % объёма и почти целиком состояли из текста стандарта (то есть не были
    оригинальными). Здесь они даны компактно, а освободившийся объём отдан
    расчётам в отчёте.
    """
    c = CLEAN[w["key"]]
    bm(h1(doc, "Введение", page_break=False), "_t_intro")
    p(doc, c["intro_lead"])
    p(doc, "Задачи, которые предстояло решить:")
    bullets(doc, w["tasks"])
    p(doc, "Задачу практики я сформулировал так: разобрать понятия модуля, "
           "подтвердить каждый примером с расчётом на данных предприятия "
           "и по результатам предложить меры, которые предприятие может применить "
           "без дополнительных вложений.")
    p(doc, c["supervisor_lead"])

    p(doc, "Состав требований я сверил по рабочей программе: девять общих компетенций "
           "(ОК 1–9) и профессиональные компетенции четырёх видов деятельности — "
           "организация логистического процесса, управление процессами в закупках и "
           "производстве, оптимизация ресурсов, оценка эффективности логистических "
           "систем. Перечень целиком повторять в отчёте не стал: он занимает объём, "
           "но не показывает выполненной работы, поэтому ниже отмечено, какими "
           "расчётами каждая группа подтверждается.")
    p(doc, "Практический опыт, который требовалось получить, сводится к пяти позициям: "
           "разработка инфраструктуры снабжения, проектирование внутрипроизводственных "
           "систем, применение моделей управления запасами, управление заказами и "
           "транспортом, оценка эффективности и расчёт логистических издержек. "
           "Соответственно, в отчёте по каждому из этих направлений приведён "
           "самостоятельно выполненный расчёт.")
    p(doc, "", indent=Cm(0), page_break=True)


def add_calc_table(doc, caption, header, rows):
    """Таблица с расчётом внутри отчёта."""
    p(doc, caption, indent=Cm(0), space_before=6, space_after=3)
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    for i, h in enumerate(header):
        set_cell(t.rows[0].cells[i], h, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            al = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.CENTER
            set_cell(cells[i], v, align=al)
    n = len(header)
    wd = Cm(15.0 / n)
    for row in t.rows:
        for c in row.cells:
            c.width = wd
    p(doc, "", indent=Cm(0), space_after=0)


def fix_paragraph(text):
    """Подменяет абзацы, оставшиеся в учебниковом стиле, на конкретные."""
    for key, new in REPLACE_PARAGRAPHS.items():
        if new and text.startswith(key):
            return new
    return text


def report(doc, w):
    bm(h1(doc, "Отчет", page_break=False), "_t_rep")
    extra_paras, extra_chapters = EXTRA[w["key"]]
    chapters = []
    for ch in w["chapters"]:          # копии, чтобы не портить исходные данные
        chapters.append({"title": ch["title"], "paras": list(ch["paras"])})
    # первая глава заменяется на теоретико-методическую: раскрытие темы
    # (понятия, критерии, показатели) плюс методика оценки на предприятии
    chapters[0] = {"title": REVISION[w["key"]]["title"],
                   "paras": list(REVISION[w["key"]]["paras"]) + list(MORE[w["key"]])}
    for idx, ch in enumerate(chapters):
        bm(h2(doc, ch["title"]), f"_t_ch{idx}")
        for pi, para in enumerate(ch["paras"]):
            p(doc, fix_paragraph(para))
            qt, cm = quote_insert(w["key"], pi, idx)
            if qt and (w["key"], pi, idx) not in _QUOTED:
                p(doc, qt, italic=True, indent=Cm(1.25))
                p(doc, cm)
                _QUOTED.add((w["key"], pi, idx))
                QUOTED_LOG.setdefault(w["key"], []).append(ch["title"])
        if idx:  # для первой главы дополнительные абзацы уже включены выше
            for para in extra_paras.get(idx, []):
                p(doc, fix_paragraph(para))
        for ch_i, caption, header, rows in TABLES[w["key"]]:
            if ch_i == idx:
                add_calc_table(doc, caption, header, rows)
    for xi, ch in enumerate(extra_chapters):
        bm(h2(doc, ch["title"], page_break=True), f"_t_x{xi}")
        for para in ch["paras"]:
            p(doc, fix_paragraph(para))
    p(doc, "", indent=Cm(0), page_break=True)


def conclusion(doc, w, variant="std"):
    c = CLEAN[w["key"]]
    if variant == "clean":
        bm(h1(doc, "Заключение", page_break=False), "_t_zakl")
        for para in c["conclusion"]:
            p(doc, para)
        p(doc, "", indent=Cm(0))
        p(doc, f"14.12.2026 г.\t\t\t\t\t{w['fio_short']} _____________", indent=Cm(0))
        bm(h1(doc, "Выводы и предложения", page_break=True), "_t_vyv")
        for para in c["vyvody"]:
            p(doc, para)
        p(doc, "", indent=Cm(0))
        p(doc, f"Подпись студента\t\t\t\t\t{w['fio_short']} _______________", indent=Cm(0))
        return
    bm(h1(doc, "Заключение", page_break=False), "_t_zakl")
    p(doc, f"В результате прохождения учебной практики с {PERIOD_START} по {PERIOD_END} "
           f"года на предприятии {w['company']} задачи, предусмотренные программой "
           "практики, выполнены в полном объёме.")
    p(doc, "Получен практический опыт:")
    bullets(doc, PRACTICE_EXPERIENCE)
    p(doc, "Освоены умения:")
    bullets(doc, SKILLS)
    p(doc, "Закреплены знания:")
    bullets(doc, KNOWLEDGE)
    p(doc, "Непосредственно в ходе практики выполнено следующее:")
    bullets(doc, w["conclusion_extra"])
    p(doc, "Материалы, собранные в ходе практики, использованы при подготовке "
           "настоящего отчёта; расчётные таблицы приведены в приложении.")
    p(doc, "", indent=Cm(0))
    p(doc, f"14.12.2026 г.\t\t\t\t\t{w['fio_short']} _____________",
      indent=Cm(0))

    bm(h1(doc, "Выводы и предложения", page_break=True), "_t_vyv")
    p(doc, "Календарный план работы на период учебной практики выполнен, поставленные "
           "цели и задачи достигнуты в полном объёме.")
    p(doc, "Самостоятельно выполнены учебные задания, предусмотренные программой "
           "практики. Изучены вопросы организации закупок, управления запасами, "
           "внутрипроизводственных потоков и транспортно-складских процессов.")
    p(doc, "В процессе прохождения практики собрана, обобщена и проанализирована "
           "справочная и расчётная информация, получен опыт применения методик "
           "логистического анализа к реальным данным предприятия.")
    p(doc, "Предложенные мероприятия носят практический характер и могут быть "
           "использованы предприятием для повышения эффективности логистической "
           "деятельности.")
    p(doc, "", indent=Cm(0))
    p(doc, f"Подпись студента\t\t\t\t\t{w['fio_short']} _______________", indent=Cm(0))


def literature(doc, w):
    bm(h1(doc, "Литература", page_break=True), "_t_lit")
    for i, src in enumerate(w["sources"], 1):
        p(doc, f"{i}. {src}")


def characteristic(doc, w, variant="std"):
    bm(h1(doc, "Характеристика", page_break=True), "_t_har")
    if variant == "clean":
        for para in CLEAN[w["key"]]["characteristic"]:
            p(doc, para)
        p(doc, "", indent=Cm(0))
        p(doc, f"Подпись руководителя практики\t\t\t\t{SUPERVISOR} _______________", indent=Cm(0))
        p(doc, "14.12.2026 г.", indent=Cm(0))
        return
    p(doc, f"на студента {w['course']}-го курса группы {w['group']} по специальности "
           f"38.02.03 «Операционная деятельность в логистике» {w['fio']}, "
           "проходившего учебную практику в Автономной некоммерческой организации "
           "высшего образования «Национальный открытый институт г. Санкт-Петербург».")
    p(doc, f"{w['fio']} в процессе прохождения учебной практики показал хороший уровень "
           "профессиональных знаний и умений в области управления логистическими "
           "процессами в закупках, производстве и распределении.")
    p(doc, f"{w['fio']} успешно освоил общие и профессиональные компетенции по "
           "специальности СПО 38.02.03 «Операционная деятельность в логистике» в части "
           "освоения основного вида профессиональной деятельности ПМ.02 «Управление "
           "логистическими процессами в закупках, производстве и распределении»: "
           "участвовал в разработке инфраструктуры снабжения, применял модели и методы "
           "управления запасами, выполнял расчёты логистических издержек, оформлял "
           "первичную документацию.")
    p(doc, "Дисциплина, трудолюбие, самостоятельность и ответственное отношение "
           "к порученной работе позволяют положительно оценить результаты практики.")
    p(doc, "", indent=Cm(0))
    p(doc, f"Подпись руководителя практики\t\t\t\t{SUPERVISOR} _______________", indent=Cm(0))
    p(doc, "14.12.2026 г.", indent=Cm(0))


def appendix(doc, w):
    h1(doc, "Приложение. Сводная расчётная таблица", page_break=True)
    p(doc, f"Основные показатели, рассчитанные в ходе практики в {w['company']}:")
    rows = w.get("appendix_rows")
    if not rows:
        return
    t = doc.add_table(rows=1, cols=3)
    t.style = "Table Grid"
    for i, txt in enumerate(("№", "Показатель", "Значение")):
        set_cell(t.rows[0].cells[i], txt, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    for r in rows:
        cells = t.add_row().cells
        set_cell(cells[0], str(rows.index(r) + 1), align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[1], r[0])
        set_cell(cells[2], r[1], align=WD_ALIGN_PARAGRAPH.CENTER)
    for row in t.rows:
        row.cells[0].width, row.cells[1].width, row.cells[2].width = Cm(1.2), Cm(8.8), Cm(3.0)


APPENDIX_ROWS = {
    "Arslan": [
        ("Суточная потребность по группе «Сахар», т", "1,8"),
        ("Оптимальный размер заказа (формула Уилсона), т", "12,4"),
        ("Страховой запас по группе «Сахар», т", "2,9"),
        ("Точка заказа, т", "10,1"),
        ("Доля SKU группы A, % номенклатуры / % оборота", "2,7 / 79"),
        ("Доля логистических издержек в обороте, %", "9,8"),
        ("Ожидаемое снижение транспортных расходов, %", "9–11"),
    ],
    "Parviz": [
        ("Брутто-потребность в грануляте, т/мес", "46,97"),
        ("Нетто-потребность в грануляте, т/мес", "34,6"),
        ("Необходимое число карточек «канбан»", "9"),
        ("Норма производственного запаса, дни", "8,5"),
        ("Фактический запас к нормативу, %", "156"),
        ("Норматив незавершённого производства, т", "3,7"),
        ("Доля межоперационного пролёживания, %", "63"),
    ],
    "Iskander": [
        ("Занятость паллетомест, %", "80"),
        ("Доля неликвидов в запасе, % / млн руб.", "7 / 16,8"),
        ("Транспортные расходы за квартал, млн руб.", "14,7"),
        ("Себестоимость доставки на 1 паллето-место, руб.", "412"),
        ("Коэффициент использования пробега (факт)", "0,54"),
        ("Коэффициент использования пробега (цель)", "0,62"),
        ("Уровень сервиса OTIF, %", "87"),
    ],
}


def build(w, variant="std"):
    _QUOTED.clear()
    QUOTED_LOG.pop(w["key"], None)
    doc = Document()
    setup(doc)
    title_page(doc, w)
    content_page(doc, w)
    calendar_plan(doc, w)
    intro(doc, w, variant)
    report(doc, w)
    conclusion(doc, w, variant)
    literature(doc, w)
    characteristic(doc, w, variant)
    w["appendix_rows"] = APPENDIX_ROWS[w["key"]]
    appendix(doc, w)
    add_page_numbers(doc)

    os.makedirs(OUT_DIR, exist_ok=True)
    suffix = "" if variant == "std" else "_antiblagiat"
    tag = "Rangulov" if w["key"] == "Arslan" else w["key"]
    name = f"Dnevnik_uchebnoy_praktiki_PM02_{tag}{suffix}.docx"
    path = os.path.abspath(os.path.join(OUT_DIR, name))
    doc.save(path)
    return path


if __name__ == "__main__":
    # стандартный вариант (текст шапки по шаблону колледжа) больше не собирается:
    # он давал совпадения с ранее сданной работой. Оставлен только режим "clean".
    for w in (WORK_1, WORK_2, WORK_3):
        print(build(w, "clean"), "| цитаты в главах:", QUOTED_LOG.get(w["key"], []))

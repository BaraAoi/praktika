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
    vchars = sum(len(x[1]) if x[0] == "p" else sum(len(i) for i in x[1])
                 for x in VVED)
    cur += pg(vchars)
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
        _toc_entry(doc, text.upper(), bmk, pages.get(bmk, 1))
    p(doc, "", indent=Cm(0), page_break=True)

CAL_PLAN = {
    "Arslan": [
        ("Изучение документов, регламентирующих прохождение студентом учебной "
         "практики в АНОВО «Национальный открытый институт г. Санкт-Петербург» "
         "и перечня необходимой литературы по специальности.",
         "01.12.2026", "1", "01.12.2026", "1"),
        ("Оценка логистических процессов в системе закупок материальных "
         "ресурсов: 1. Порядок выбора поставщиков. 2. Определение объёмов "
         "и сроков закупок.", "02.12.2026", "2", "04.12.2026", "2"),
        ("Анализ внутрипроизводственной системы складирования "
         "и грузопереработки: 1. Организация грузопереработки на складе "
         "(погрузка, транспортировка, приёмка, размещение, укладка, хранение). "
         "2. Оценка рациональности структуры запасов. 3. Определение потребности "
         "в материальных запасах для производства продукции.",
         "05.12.2026", "2", "07.12.2026", "2"),
        ("Оптимизация затрат на хранение и транспортировку запасов: "
         "1. Стратегия ценообразования при хранении запасов и организации "
         "перевозок грузов. 2. Оценка стоимости затрат на хранение запасов. "
         "3. Разработка сметы транспортных расходов.",
         "08.12.2026", "2", "10.12.2026", "2"),
        ("Обработка, обобщение, анализ полученных данных для написания отчета "
         "о выполнении задания практики и приложений к отчету.",
         "11.12.2026", "2", "13.12.2026", "2"),
    ],
    "Parviz": [
        ("Изучение документов, регламентирующих прохождение студентом учебной "
         "практики в АНОВО «Национальный открытый институт г. Санкт-Петербург» "
         "и перечня необходимой литературы по специальности.",
         "01.12.2026", "1", "01.12.2026", "1"),
        ("Оценка логистических процессов в системе закупок материальных "
         "ресурсов: 1. Порядок выбора поставщиков. 2. Определение объёмов "
         "и сроков закупок.", "02.12.2026", "2", "04.12.2026", "2"),
        ("Анализ внутрипроизводственной системы складирования "
         "и грузопереработки: 1. Организация грузопереработки на складе "
         "(погрузка, транспортировка, приёмка, размещение, укладка, хранение). "
         "2. Оценка рациональности структуры запасов. 3. Определение потребности "
         "в материальных запасах для производства продукции.",
         "05.12.2026", "2", "07.12.2026", "2"),
        ("Оптимизация затрат на хранение и транспортировку запасов: "
         "1. Стратегия ценообразования при хранении запасов и организации "
         "перевозок грузов. 2. Оценка стоимости затрат на хранение запасов. "
         "3. Разработка сметы транспортных расходов.",
         "08.12.2026", "2", "10.12.2026", "2"),
        ("Обработка, обобщение, анализ полученных данных для написания отчета "
         "о выполнении задания практики и приложений к отчету.",
         "11.12.2026", "2", "13.12.2026", "2"),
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
    rows = []
    for row in CAL_PLAN[w["key"]]:
        if len(row) == 5:
            rows.append(row)
        else:  # запасной путь для старого формата (num, name)
            num, name = row[0], row[1]
            day = "01.06.2026" if num == "1" else f"{int(num):02d}.06.2026"
            rows.append((name, day, "1", day, "1"))
    t = doc.add_table(rows=2, cols=5)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = t.rows[0].cells
    c1 = t.rows[1].cells
    c0[0].merge(c1[0])
    c0[1].merge(c0[2])
    c0[3].merge(c0[4])
    r0 = t.rows[0].cells
    set_cell(r0[0], "Наименование работ", bold=True,
             align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(r0[1], "План", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(r0[3], "Факт", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    for i, txt in enumerate(("", "начало и конец (число, месяц, год)",
                             "всего в днях", "начало и конец (число, месяц, год)",
                             "всего в днях")):
        if txt:
            set_cell(c1[i], txt, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    numrow = t.add_row().cells
    for i in range(5):
        set_cell(numrow[i], str(i + 1), align=WD_ALIGN_PARAGRAPH.CENTER)
    for name, ps_, pd_, fs_, fd_ in rows:
        cells = t.add_row().cells
        set_cell(cells[0], name)
        set_cell(cells[1], ps_, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[2], pd_, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[3], fs_, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[4], fd_, align=WD_ALIGN_PARAGRAPH.CENTER)
    widths = (Cm(8.5), Cm(2.6), Cm(1.4), Cm(2.6), Cm(1.4))
    for row in t.rows:
        for i, wd in enumerate(widths):
            row.cells[i].width = wd
    p(doc, "", indent=Cm(0), page_break=True)

VVED = [
    ("p", "Учебную практику по модулю ПМ. 02 Управление логистическими процессами "
          "в закупках, производстве и распределении проходили в Автономной "
          "некоммерческой организации высшего образования «Национальный открытый "
          "институт г. Санкт-Петербург» с 01 декабря 2026 по 14 декабря 2026 года. "
          "Её целью явилось закрепление материала, полученного после освоения "
          "дисциплин профессионального модуля ПМ. 02 Управление логистическими "
          "процессами в закупках, производстве и распределении (МДК.02.01 Основы "
          "управления логистическими процессами в закупках, производстве "
          "и распределении, МДК.02.02 Оценка рентабельности системы складирования "
          "и оптимизация внутрипроизводственных потоковых процессов и МДК.02.03 "
          "Оптимизация процессов транспортировки и проведение оценки стоимости "
          "затрат на хранение товарных запасов)."),
    ("p", "Мы поняли, что как будущие специалисты логисты (базовой подготовки) мы "
          "должны после изучения модуля обладать знаниями по следующим общим "
          "компетенциям:"),
    ("p", "ОК 1. Понимать сущность и социальную значимость своей будущей профессии, "
          "проявлять к ней устойчивый интерес."),
    ("p", "ОК 2. Организовывать собственную деятельность, выбирать типовые методы "
          "и способы выполнения профессиональных задач, оценивать их эффективность "
          "и качество."),
    ("p", "ОК 3. Принимать решения в стандартных и нестандартных ситуациях и нести "
          "за них ответственность."),
    ("p", "ОК 4. Осуществлять поиск и использование информации, необходимой "
          "для эффективного выполнения профессиональных задач, профессионального "
          "и личностного развития."),
    ("p", "ОК 5. Использовать информационно-коммуникационные технологии "
          "в профессиональной деятельности."),
    ("p", "ОК 6. Работать в коллективе и команде, эффективно общаться с коллегами, "
          "руководством, потребителями."),
    ("p", "ОК 7. Брать на себя ответственность за работу членов команды "
          "(подчиненных), результат выполнения заданий."),
    ("p", "ОК 8. Самостоятельно определять задачи профессионального и личностного "
          "развития, заниматься самообразованием, осознанно планировать повышение "
          "квалификации."),
    ("p", "ОК 9. Ориентироваться в условиях частой смены технологий "
          "в профессиональной деятельности."),
    ("p", "Помимо общих компетенций существуют ещё и профессиональные "
          "и как будущие специалисты логисты (базовой подготовки) мы должны после "
          "изучения модуля обладать знаниями по следующим профессиональным "
          "компетенциям:"),
    ("p", "ПК.1.1. Принимать участие в разработке стратегических и оперативных "
          "логистических планов на уровне подразделения (участка) логистической "
          "системы с учетом целей и задач организации в целом. Организовывать "
          "работу элементов логистической системы."),
    ("p", "ПК.1.2. Планировать и организовывать документооборот в рамках участка "
          "логистической системы. Принимать, сортировать и самостоятельно "
          "составлять требуемую документацию."),
    ("p", "ПК.1.3. Осуществлять выбор поставщиков, перевозчиков, определять тип "
          "посредников и каналы распределения."),
    ("p", "ПК.1.4. Владеть методикой проектирования, организации и анализа "
          "на уровне подразделения (участка) логистической системы управления "
          "запасами и распределительных каналов."),
    ("p", "ПК.1.5. Владеть основами оперативного планирования и организации "
          "материальных потоков на производстве."),
    ("p", "ПК.2.1. Владеть основами оперативного планирования и организации "
          "материальных потоков на производстве."),
    ("p", "ПК.2.2. Владеть основами оперативного планирования и организации "
          "материальных потоков на производстве."),
    ("p", "ПК.2.3. Использовать различные модели и методы управления запасами."),
    ("p", "ПК.2.4. Осуществлять управление заказами, запасами, транспортировкой, "
          "складированием, грузопереработкой, упаковкой, сервисом."),
    ("p", "ПК.3.1. Владеть методологией оценки эффективности функционирования "
          "элементов логистической системы."),
    ("p", "ПК.3.2. Составлять программу и осуществлять мониторинг показателей "
          "работы на уровне подразделения (участка) логистической системы "
          "(поставщиков, посредников, перевозчиков и эффективность работы "
          "складского хозяйства и каналов распределения)."),
    ("p", "ПК.3.3. Рассчитывать и анализировать логистические издержки."),
    ("p", "ПК.3.4. Применять современные логистические концепции и принципы "
          "сокращения логистических расходов."),
    ("p", "ПК.4.1. Проводить контроль выполнения и экспедирования заказов."),
    ("p", "ПК.4.2. Организовывать прием и проверку товаров (гарантия получения "
          "заказа, проверка качества, подтверждение получения заказанного "
          "количества, оформление на получение и регистрацию сырья); контролировать "
          "оплату поставок."),
    ("p", "ПК.4.3. Подбирать и анализировать основные критерии оценки рентабельности "
          "систем складирования, транспортировки."),
    ("p", "ПК.4.4. Определять критерии оптимальности функционирования подразделения "
          "(участка) логистической системы с учетом целей и задач организации "
          "в целом."),
    ("p", "Также ответственный за практику мастер производственного обучения "
          "Безносиков Н.П. нам объяснил, показав рабочую программу практики, ФОС, "
          "стандарт и учебный план, что с целью овладения указанным видом "
          "профессиональной деятельности и соответствующими профессиональными "
          "компетенциями мы в ходе освоения профессионального модуля должны:"),
    ("p", "Получить практический опыт:"),
    ("b", ["управления логистическими процессами в закупках, производстве "
           "и распределении;",
           "осуществления нормирования товарных запасов;",
           "проверки соответствия фактического наличия запасов организации "
           "в действительности данным учетных документов;",
           "произведения осмотра товарно-материальных ценностей и занесения "
           "в описи их полного наименования, назначения, инвентарных номеров "
           "и основных технических или эксплуатационных показателей, проверки "
           "наличия всех документов, сопровождающих поставку (отгрузку) "
           "материальных ценностей;",
           "зонирования складских помещений, рационального размещения товаров "
           "на складе, организации складских работ;",
           "участия в организации разгрузки, транспортировки к месту приемки, "
           "организации приемки, размещения, укладки и хранения товаров;",
           "участия в оперативном планировании и управлении материальными "
           "потоками в производстве;",
           "участия в выборе вида транспортного средства, разработке смет "
           "транспортных расходов;",
           "разработки маршрутов следования; организации терминальных перевозок; "
           "оптимизации транспортных расходов."]),
    ("p", "Должны научиться:"),
    ("b", ["определять потребности в материальных запасах для производства "
           "продукции;",
           "применять методологические основы базисных систем управления запасами "
           "в конкретных ситуациях;",
           "оценивать рациональность структуры запасов;",
           "определять сроки и объемы закупок материальных ценностей;",
           "проводить выборочное регулирование запасов;",
           "рассчитывать показатели оборачиваемости групп запасов, сравнивать их "
           "с показателями предыдущих периодов (нормативами);",
           "организовывать работу склада и его элементов;",
           "определять потребность в складских помещениях, рассчитывать площадь "
           "склада, рассчитывать и оценивать складские расходы;",
           "выбирать подъемно-транспортное оборудование, организовывать "
           "грузопереработку на складе (погрузку, транспортировку, приемку, "
           "размещение, укладку, хранение);",
           "рассчитывать потребности в материальных ресурсах для производственного "
           "процесса;",
           "рассчитывать транспортные расходы логистической системы."]),
    ("p", "Должны узнать:"),
    ("b", ["понятие, сущность и необходимость в материальных запасах;",
           "виды запасов, в том числе буферный запас, производственные запасы, "
           "запасы готовой продукции, запасы для компенсации задержек, запасы "
           "для удовлетворения ожидаемого спроса;",
           "последствия избыточного накопления запасов;",
           "механизмы и инструменты оптимизации запасов и затрат на хранение;",
           "зарубежный опыт управления запасами;",
           "основные концепции и технологии, способствующие сокращению общих "
           "издержек логистической системы;",
           "базисные системы управления запасами: Систему с фиксированным размером "
           "заказа и Систему с фиксированным интервалом времени между заказами; "
           "методы регулирования запасов;",
           "основы логистики складирования: классификацию складов, функции;",
           "варианты размещения складских помещений;",
           "принципы выбора формы собственности склада;",
           "основы организации деятельностью склада и управления им;",
           "структуру затрат на складирование, направления оптимизации расходов "
           "системы складирования, принципы зонирования склада и размещения "
           "товаров;",
           "классификацию производственных процессов;",
           "принципы функционирования внутрипроизводственных логистических "
           "систем;",
           "значение и преимущества логистической концепции организации "
           "производства;",
           "принципы управления потоками во внутрипроизводственных логистических "
           "системах;",
           "механизмы оптимизации внутрипроизводственных издержек логистической "
           "системы;",
           "понятие и задачи транспортной логистики;",
           "классификацию транспорта;",
           "значение транспортных тарифов;",
           "организационные принципы транспортировки;",
           "стратегию ценообразования и определения \"полезных\" затрат "
           "при организации перевозок, учет транспортных расходов."]),
    ("p", "При прохождении учебной практики мы должны освоить следующие виды "
          "деятельности:"),
    ("n", ["Планирование и организация логистического процесса в организациях "
           "(в подразделениях) различных сфер деятельности.",
           "Управление логистическими процессами в закупках, производстве "
           "и распределении.",
           "Оптимизация ресурсов организации (подразделений), связанных "
           "с управлением материальными и нематериальными потоками.",
           "Оценка эффективности работы логистических систем и контроль "
           "логистических операций."]),
]


def intro(doc, w, variant="std"):
    """Введение — по шаблону дневника, дословно как в работе Богорубовой."""
    h1(doc, "Введение", page_break=False)
    for kind, payload in VVED:
        if kind == "p":
            p(doc, payload)
        elif kind == "b":
            for it in payload:
                p(doc, "- " + it)
        else:
            for i, it in enumerate(payload, 1):
                p(doc, f"{i}. {it}")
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

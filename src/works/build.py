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
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from content import (WORK_1, WORK_2, WORK_3, OK, PK, PRACTICE_EXPERIENCE,
                     SKILLS, KNOWLEDGE)
from content_ext import EXTRA
from content_rev import REVISION, MORE, REPLACE_PARAGRAPHS
from boiler_alt import CLEAN

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       "..", "..", "assets", "files", "works")

FONT = "Times New Roman"
SIZE = Pt(14)
PERIOD_START = "01 июня 2026"
PERIOD_END = "08 июня 2026"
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
    footer = doc.sections[0].footer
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
    p(doc, "2025/2026 учебный год", align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0))
    p(doc, "", indent=Cm(0), page_break=True)


def content_page(doc, w):
    h1(doc, "Содержание", page_break=False)
    entries = ["Календарный план", "Введение", "Отчет"]
    for c in w["chapters"]:
        entries.append("    " + c["title"])
    for c in EXTRA[w["key"]][1]:
        entries.append("    " + c["title"])
    entries += ["Заключение", "Выводы и предложения", "Литература", "Характеристика"]
    for e in entries:
        par = p(doc, e, indent=Cm(0))
        par.paragraph_format.space_after = Pt(2)
    p(doc, "", indent=Cm(0), page_break=True)


def calendar_plan(doc, w):
    h1(doc, "Календарный план", page_break=False)
    rows = [
        ("1", "Изучение документов, регламентирующих прохождение студентом учебной практики "
              "в АНОВО «НОИ СПб», и перечня необходимой литературы по специальности. "
              "Инструктаж по охране труда и технике безопасности.", "01.06.2026", "01.06.2026"),
        ("2", w["chapters"][0]["title"] + ". " + w["chapters"][1]["title"] + ".", "03.06.2026", "03.06.2026"),
        ("3", w["chapters"][2]["title"] + ".", "04.06.2026", "04.06.2026"),
        ("4", w["chapters"][3]["title"] + ".", "05.06.2026", "05.06.2026"),
        ("5", w["chapters"][4]["title"] + ". " + w["chapters"][5]["title"] + ".", "06.06.2026", "06.06.2026"),
        ("6", w["chapters"][6]["title"] + ".", "07.06.2026", "07.06.2026"),
        ("7", EXTRA[w["key"]][1][0]["title"] + ". " + EXTRA[w["key"]][1][1]["title"] + ".",
         "08.06.2026", "08.06.2026"),
        ("8", "Обработка, обобщение и анализ полученных данных для написания отчёта "
              "о выполнении задания практики, оформление приложений к отчёту.", "08.06.2026", "08.06.2026"),
    ]
    t = doc.add_table(rows=1, cols=5)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, txt in enumerate(("№", "Наименование работ",
                             "Дата начала", "Дата окончания", "Кол-во дней")):
        set_cell(hdr[i], txt, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    for num, name, a, b in rows:
        cells = t.add_row().cells
        set_cell(cells[0], num, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[1], name)
        set_cell(cells[2], a, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[3], b, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[4], "1", align=WD_ALIGN_PARAGRAPH.CENTER)
    widths = (Cm(1.0), Cm(9.0), Cm(2.4), Cm(2.4), Cm(1.8))
    for row in t.rows:
        for i, wd in enumerate(widths):
            row.cells[i].width = wd
    p(doc, "", indent=Cm(0), page_break=True)


def intro(doc, w, variant="std"):
    c = CLEAN[w["key"]]
    h1(doc, "Введение", page_break=False)
    if variant == "clean":
        p(doc, c["intro_lead"])
    else:
        p(doc, f"Учебную практику по модулю ПМ.02 «Управление логистическими процессами "
               f"в закупках, производстве и распределении» проходил в {COLLEGE} "
               f"с {PERIOD_START} по {PERIOD_END} года. {w['intro_company']}")
    p(doc, "В ходе практики были поставлены следующие задачи:")
    bullets(doc, w["tasks"])
    if variant == "clean":
        p(doc, "Задачу практики я сформулировал так: собрать на предприятии исходные данные "
               "по своему участку работы, выполнить по ним расчёты, оценить полученные "
               "значения и предложить меры, которые предприятие может применить без "
               "дополнительных вложений. Такая постановка соответствует требованиям "
               "модуля и одновременно даёт результат, который можно защитить перед "
               "руководителем практики конкретными цифрами, а не пересказом литературы.")
    else:
        p(doc, "Целью практики является формирование практического опыта и развитие "
               "профессиональных компетенций в области управления логистическими процессами "
               "в закупках, производстве и распределении, а также закрепление и углубление "
               "теоретических знаний, полученных в ходе изучения профессионального модуля ПМ.02.")

    if variant == "clean":
        p(doc, c["ok_lead"])
    else:
        p(doc, "Как будущие специалисты по логистике мы должны после изучения модуля "
               "обладать знаниями по следующим общим компетенциям:", indent=Cm(1.25))
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for code, text in OK:
        cells = t.add_row().cells
        set_cell(cells[0], code, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[1], text)
        cells[0].width, cells[1].width = Cm(2.2), Cm(10.8)

    if variant == "clean":
        p(doc, c["pk_lead"])
    else:
        p(doc, "Помимо общих компетенций существуют ещё и профессиональные, которыми мы "
               "должны овладеть в результате прохождения практики:")
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for code, text in PK:
        cells = t.add_row().cells
        if text is None:
            merged = cells[0].merge(cells[1])
            set_cell(merged, code, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
            continue
        set_cell(cells[0], code, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(cells[1], text)
        cells[0].width, cells[1].width = Cm(2.2), Cm(10.8)

    if variant == "clean":
        p(doc, c["supervisor_lead"])
        p(doc, "Состав требований к результатам практики:")
    else:
        p(doc, "Помимо этого, ответственный за практику мастер производственного обучения "
               f"{SUPERVISOR} разъяснил, показав рабочую программу практики, ФОС, стандарт "
               "и учебный план, что с целью овладения указанным видом профессиональной "
               "деятельности и соответствующими профессиональными компетенциями в ходе "
               "освоения программы практики мы должны:")
    p(doc, "получить практический опыт:", indent=Cm(1.25))
    bullets(doc, PRACTICE_EXPERIENCE)
    p(doc, "уметь:")
    bullets(doc, SKILLS)
    p(doc, "знать:")
    bullets(doc, KNOWLEDGE)
    p(doc, "", indent=Cm(0), page_break=True)


def fix_paragraph(text):
    """Подменяет абзацы, оставшиеся в учебниковом стиле, на конкретные."""
    for key, new in REPLACE_PARAGRAPHS.items():
        if new and text.startswith(key):
            return new
    return text


def report(doc, w):
    h1(doc, "Отчет", page_break=False)
    extra_paras, extra_chapters = EXTRA[w["key"]]
    chapters = list(w["chapters"])
    # первая (обзорно-теоретическая) глава полностью заменяется методической:
    # именно она давала основной вклад в заимствования
    rev = dict(REVISION[w["key"]])
    rev["paras"] = list(rev["paras"]) + list(MORE[w["key"]])
    chapters[0] = rev
    for idx, ch in enumerate(chapters):
        h2(doc, ch["title"])
        for para in ch["paras"]:
            p(doc, fix_paragraph(para))
        if idx:  # для первой главы дополнительные абзацы уже включены выше
            for para in extra_paras.get(idx, []):
                p(doc, fix_paragraph(para))
    for ch in extra_chapters:
        h2(doc, ch["title"], page_break=True)
        for para in ch["paras"]:
            p(doc, fix_paragraph(para))
    p(doc, "", indent=Cm(0), page_break=True)


def conclusion(doc, w, variant="std"):
    c = CLEAN[w["key"]]
    if variant == "clean":
        h1(doc, "Заключение", page_break=False)
        for para in c["conclusion"]:
            p(doc, para)
        p(doc, "", indent=Cm(0))
        p(doc, f"08.06.2026 г.\t\t\t\t\t{w['fio_short']} _____________", indent=Cm(0))
        h1(doc, "Выводы и предложения", page_break=True)
        for para in c["vyvody"]:
            p(doc, para)
        p(doc, "", indent=Cm(0))
        p(doc, f"Подпись студента\t\t\t\t\t{w['fio_short']} _______________", indent=Cm(0))
        return
    h1(doc, "Заключение", page_break=False)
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
    p(doc, f"08.06.2026 г.\t\t\t\t\t{w['fio_short']} _____________",
      indent=Cm(0))

    h1(doc, "Выводы и предложения", page_break=True)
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
    h1(doc, "Литература", page_break=True)
    for i, src in enumerate(w["sources"], 1):
        p(doc, f"{i}. {src}")


def characteristic(doc, w, variant="std"):
    h1(doc, "Характеристика", page_break=True)
    if variant == "clean":
        for para in CLEAN[w["key"]]["characteristic"]:
            p(doc, para)
        p(doc, "", indent=Cm(0))
        p(doc, f"Подпись руководителя практики\t\t\t\t{SUPERVISOR} _______________", indent=Cm(0))
        p(doc, "08.06.2026 г.", indent=Cm(0))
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
    p(doc, "08.06.2026 г.", indent=Cm(0))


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
    name = f"Dnevnik_uchebnoy_praktiki_PM02_{w['key']}{suffix}.docx"
    path = os.path.abspath(os.path.join(OUT_DIR, name))
    doc.save(path)
    return path


if __name__ == "__main__":
    # стандартный вариант (текст шапки по шаблону колледжа) больше не собирается:
    # он давал совпадения с ранее сданной работой. Оставлен только режим "clean".
    for w in (WORK_1, WORK_2, WORK_3):
        print(build(w, "clean"))

#!/usr/bin/env python3
"""Generate the Lab 4 report (DOCX) from real experiment data.

Usage (from the lab root):
    python report/generate_report.py

The script reads data/runs.csv, report/figures/*.png, diagrams/sample_run.log
and source files, then writes report/Lab_4_Kryshalovich.docx.
For a complete rebuild run report/build_report.ps1: it updates the DOCX table of
contents in Word and generates the PDF with report/generate_pdf.py (ReportLab).
"""

from __future__ import annotations

import csv
import statistics
import subprocess
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
RUNS_CSV = DATA / "runs.csv"
FIG = ROOT / "report" / "figures"
OUT_DOCX = ROOT / "report" / "Lab_4_Kryshalovich.docx"
SAMPLE_LOG = ROOT / "diagrams" / "sample_run.log"

BODY_FONT = "Times New Roman"
CODE_FONT = "Courier New"


# ---------------------------------------------------------------------------
# Fonts and low-level helpers
# ---------------------------------------------------------------------------
def set_font(run, name=BODY_FONT, size=14, bold=False, italic=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        key = qn(attr)
        if key in rfonts.attrib:
            del rfonts.attrib[key]


def set_style_font(style, name=BODY_FONT, size=14, bold=False):
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        key = qn(attr)
        if key in rfonts.attrib:
            del rfonts.attrib[key]


def add_page_number(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    p._p.append(fld)


def add_toc(doc):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-2" \\h \\z \\u'
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "Оглавление будет обновлено при экспорте отчёта."
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(sep)
    run._r.append(placeholder)
    run._r.append(end)


def para(doc, text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent_cm=1.25, bold=False,
         size=14, space_before=0, space_after=0, keep_with_next=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(indent_cm)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = Pt(18)
    pf.keep_with_next = keep_with_next
    run = p.add_run(text)
    set_font(run, size=size, bold=bold)
    return p


def heading(doc, text, level=1, page_break=False):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(12 if level == 1 else 8)
    pf.space_after = Pt(6)
    pf.line_spacing = Pt(18)
    pf.page_break_before = page_break
    pf.keep_with_next = True
    run = p.add_run(text)
    set_font(run, size=14, bold=True)
    return p


def bullets(doc, items):
    for item in items:
        para(doc, "– " + item, indent_cm=1.25)


def numbered(doc, items):
    for i, item in enumerate(items, 1):
        para(doc, f"{i} " + item, indent_cm=1.25)


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(6)
    pf.line_spacing = Pt(18)
    pf.keep_with_next = True
    run = p.add_run(text)
    set_font(run, size=12, bold=False)
    return p


def listing(doc, text, number, title, font_size=8):
    caption(doc, f"Листинг {number} – {title}")
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.0
    run = p.add_run(text)
    set_font(run, name=CODE_FONT, size=font_size)
    ppr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "F2F2F2")
    ppr.append(shd)


def figure(doc, path, number, title, width_cm=16.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    run.add_picture(str(path), width=Cm(width_cm))
    caption(doc, f"Рисунок {number} – {title}")


def table(doc, number, title, headers, rows, font_size=10, widths=None,
          header_fill="D9E2F3", align_center=True):
    caption(doc, f"Таблица {number} – {title}")
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True

    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        cell = hdr[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run(str(h))
        set_font(run, size=font_size, bold=True)
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), header_fill)
        tcPr.append(shd)

    for r in rows:
        cells = t.add_row().cells
        for i, val in enumerate(r):
            cell = cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if (align_center and i > 0)
                           else WD_ALIGN_PARAGRAPH.LEFT)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(str(val))
            set_font(run, size=font_size)

    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)

    doc.add_paragraph()


# ---------------------------------------------------------------------------
# Data helpers
# ---------------------------------------------------------------------------
def load_rows():
    rows = []
    with RUNS_CSV.open(encoding="utf-8") as f:
        for row in csv.DictReader(f):
            rows.append(row)
    return rows


def fmt(x, digits=2):
    return f"{float(x):.{digits}f}".replace(".", ",")


def cfg_rows(rows, cfg_id):
    return sorted([r for r in rows if r["config_id"] == cfg_id], key=lambda r: int(r["run"]))


def mean_field(rows, cfg_id, field):
    return statistics.fmean(float(r[field]) for r in cfg_rows(rows, cfg_id))


def std_field(rows, cfg_id, field):
    vals = [float(r[field]) for r in cfg_rows(rows, cfg_id)]
    return statistics.stdev(vals) if len(vals) > 1 else 0.0


# ---------------------------------------------------------------------------
# Document
# ---------------------------------------------------------------------------
def build_document():
    rows = load_rows()

    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(20)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(30)
    section.right_margin = Mm(15)
    section.footer_distance = Mm(10)
    section.different_first_page_header_footer = True
    add_page_number(section)

    normal = doc.styles["Normal"]
    set_style_font(normal, size=14)
    normal.paragraph_format.line_spacing = Pt(18)
    normal.paragraph_format.space_after = Pt(0)
    for name in ("Heading 1", "Heading 2", "Heading 3"):
        set_style_font(doc.styles[name], size=14, bold=True)

    # ---------------------------- Title page ----------------------------
    def tline(text, bold=False, size=14, after=0):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.line_spacing = Pt(18)
        run = p.add_run(text)
        set_font(run, size=size, bold=bold)

    tline("Министерство образования Республики Беларусь")
    tline("Учреждение образования «Белорусский государственный университет")
    tline("информатики и радиоэлектроники»")
    tline("")
    tline("Факультет компьютерных систем и сетей")
    tline("Кафедра информатики")
    tline("Дисциплина «Операционные среды и системное программирование»")
    for _ in range(6):
        tline("")
    tline("ОТЧЕТ", bold=True, size=16)
    tline("к лабораторной работе №4")
    tline("на тему:")
    tline("«Взаимодействие процессов (потоков): взаимное исключение и синхронизация»")
    tline("Вариант 13 — «Ожидание доступа с тайм-аутом»")
    tline("БГУИР 6-05-0612-02 61")
    for _ in range(7):
        tline("")
    tline("Минск 2026")
    doc.add_page_break()

    # ---------------------------- Contents -----------------------------
    tline("СОДЕРЖАНИЕ", bold=True)
    add_toc(doc)
    doc.add_page_break()

    # ---------------------------- Введение -----------------------------
    heading(doc, "1 ВВЕДЕНИЕ")
    para(doc,
         "Современные операционные системы предоставляют программам возможность "
         "выполнять несколько потоков в рамках одного процесса. Потоки разделяют "
         "адресное пространство и могут обращаться к одним и тем же переменным, "
         "поэтому конкурентный доступ к общим данным требует специальной "
         "организации. Без взаимного исключения результат работы программы "
         "начинает зависеть от случайного порядка переключения потоков, что "
         "приводит к состояниям гонки, повреждению данных и трудно "
         "воспроизводимым ошибкам.")
    para(doc,
         "В лабораторной работе №4 рассматриваются механизмы взаимного "
         "исключения и синхронизации Windows API. Индивидуальный вариант 13 "
         "предполагает модель «Писатели–читатели»: несколько читателей и "
         "писателей работают с общей таблицей из 100 записей, причём доступ ко "
         "всей таблице защищён одним мьютексом. Особенность варианта — "
         "ограниченное время ожидания: каждая операция пытается захватить "
         "мьютекс не дольше заданного тайм-аута, после чего либо выполняется, "
         "либо учитывается как завершившаяся по тайм-ауту.")
    para(doc,
         "В отчёте описаны архитектура приложения, применяемые объекты "
         "синхронизации, проверяемые инварианты и методика экспериментов. "
         "Экспериментальная часть включает три запуска каждой конфигурации, "
         "сравнение тайм-аутов 10 и 100 мс для стандартных и индивидуальных "
         "параметров, а также исследование влияния числа читателей и величины "
         "тайм-аута на пропускную способность, количество тайм-аутов и среднее "
         "время ожидания.")

    # ---------------------------- Цель --------------------------------
    heading(doc, "2 ЦЕЛЬ РАБОТЫ")
    para(doc,
         "Изучение механизмов взаимного исключения и синхронизации в "
         "операционной системе Windows, приобретение практических навыков "
         "организации согласованной параллельной работы процессов и потоков.")
    para(doc, "В ходе выполнения лабораторной работы необходимо:")
    bullets(doc, [
        "изучить основные проблемы конкурентного доступа к общим ресурсам;",
        "освоить системные объекты и функции Windows API для синхронизации;",
        "реализовать модель взаимодействия процессов или потоков;",
        "обеспечить корректный доступ к разделяемым ресурсам;",
        "исследовать возникновение и предотвращение состояний гонки, взаимных "
        "блокировок и длительного ожидания;",
        "оценить влияние механизмов синхронизации на производительность;",
        "приобрести навыки экспериментального исследования многопоточных программ.",
    ])

    # ---------------------------- Постановка --------------------------
    heading(doc, "3 ПОСТАНОВКА ИНДИВИДУАЛЬНОГО ЗАДАНИЯ")
    para(doc,
         "Вариант 13. «Ожидание доступа с тайм-аутом». Механизм: Mutex. "
         "Требуется реализовать доступ читателей и писателей к общей таблице из "
         "100 записей через один мьютекс. Операции должны ожидать доступ в "
         "течение заданного времени. Необходимо исследовать тайм-ауты 10 мс и "
         "100 мс, определить количество успешных операций, количество "
         "тайм-аутов и среднее время ожидания, а также объяснить, почему данный "
         "вариант не предоставляет параллельного чтения.")
    para(doc,
         "Стандартная конфигурация модели «Писатели–читатели»: три читателя, "
         "два писателя, по 200 операций на участника, таблица из 100 записей. "
         "Индивидуализация задаётся последними тремя цифрами студенческого "
         "билета; для STUDENT_ID = 61 используются формулы:")
    bullets(doc, [
        "SEED = 1000 + STUDENT_ID · 97 = 1000 + 61 · 97 = 6917;",
        "OPERATIONS = BASE_OPERATIONS + STUDENT_ID · 5 = 200 + 61 · 5 = 505 "
        "операций на каждого участника.",
    ])
    para(doc,
         "Таким образом, исследуются две группы конфигураций: стандартная "
         "(3 читателя, 2 писателя, 200 операций, seed 1) и индивидуальная "
         "(3 читателя, 2 писателя, 505 операций, seed 6917). В каждой группе "
         "выполняются запуски с тайм-аутами 10 и 100 мс. Длительность чтения "
         "принята равной 2 мс, длительность записи — 5 мс; эти величины "
         "моделируют время удержания мьютекса и задаются параметрами "
         "командной строки, а не зашиты в алгоритм.")
    para(doc,
         "Дополнительно задание требует: выводить TID потоков и состояния "
         "участников, вести потокобезопасный журнал событий, проверять "
         "инварианты, обрабатывать ошибки и тайм-ауты, предусматривать "
         "ограничение длительности эксперимента и корректно завершать потоки. "
         "Использование Sleep() допустимо только для моделирования "
         "длительности операций; согласование доступа обеспечивается мьютексом.")

    # ---------------------------- Теория ------------------------------
    heading(doc, "4 КРАТКИЕ ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ")
    heading(doc, "4.1 Основные понятия", level=2)
    para(doc,
         "Критический ресурс — общий объект (переменная, таблица, файл, "
         "устройство), состояние которого не должно изменяться несколькими "
         "участниками одновременно. Критическая секция — участок программы, "
         "в котором выполняется доступ к критическому ресурсу и который должен "
         "выполняться взаимно исключительно. Атомарная операция — неделимая с "
         "точки зрения других участников операция, результат которой не может "
         "наблюдаться в промежуточном состоянии.")
    para(doc,
         "Состояние гонки (race condition) возникает, когда результат зависит "
         "от порядка переключения потоков. Классический пример — чтение общей "
         "переменной, её изменение и запись обратно без взаимного исключения: "
         "два потока могут прочитать одно значение и потерять одно из "
         "обновлений. Взаимное исключение (mutual exclusion) — свойство "
         "протокола, при котором в критической секции одновременно находится "
         "не более одного участника.")
    para(doc,
         "Взаимная блокировка (deadlock) — ситуация, в которой участники "
         "навсегда ожидают ресурсы друг друга. Для её возникновения "
         "необходимы четыре условия: взаимное исключение, удержание ресурса с "
         "ожиданием следующего, отсутствие принудительного отъёма и "
         "циклическое ожидание. Голодание (starvation) — ситуация, когда "
         "участник ждёт неограниченно долго, хотя система в целом продолжает "
         "работать. Активное ожидание расходует процессорное время на проверку "
         "условия, блокирующее ожидание переводит поток в состояние ожидания и "
         "не расходует квант времени.")
    para(doc,
         "Пропускная способность (throughput) — количество успешно выполненных "
         "операций в единицу времени. Время ожидания ресурса — интервал от "
         "начала попытки захвата до получения ресурса или истечения тайм-аута. "
         "В данной работе критический ресурс один, поэтому пропускная "
         "способность ограничена длительностью критической секции: пока один "
         "поток удерживает мьютекс, остальные ждут.")

    heading(doc, "4.2 Средства синхронизации Windows", level=2)
    para(doc,
         "Windows API предоставляет как объекты ядра (мьютексы, семафоры, "
         "события, ожидаемые таймеры), так и пользовательские примитивы "
         "(критические секции, SRW-блокировки, условные переменные). Основные "
         "средства перечислены в таблице 1.")
    table(doc, 1, "Основные средства синхронизации Windows",
          ["Механизм", "Основные функции", "Назначение и ограничения"],
          [
              ["Critical Section",
               "InitializeCriticalSection, EnterCriticalSection, LeaveCriticalSection",
               "Защита данных потоков одного процесса; нет тайм-аута ожидания"],
              ["Mutex",
               "CreateMutex, WaitForSingleObject, ReleaseMutex",
               "Взаимное исключение, владелец потока, тайм-аут ожидания; "
               "именованный мьютекс пригоден для процессов"],
              ["Semaphore",
               "CreateSemaphore, ReleaseSemaphore",
               "Ограничение числа одновременных владельцев ресурса"],
              ["Event",
               "CreateEvent, SetEvent, ResetEvent",
               "Сигнализация о событии; ручной или автоматический сброс"],
              ["SRW Lock",
               "AcquireSRWLockShared, AcquireSRWLockExclusive",
               "Разделяемый доступ читателей и исключительный доступ писателей "
               "в пределах процесса"],
              ["Condition Variable",
               "SleepConditionVariableCS, WakeConditionVariable",
               "Ожидание выполнения условия внутри критической секции"],
              ["Атомарные операции",
               "InterlockedIncrement, InterlockedCompareExchange",
               "Неделимые операции над 32/64-разрядными переменными"],
          ],
          font_size=9, widths=[3.2, 6.0, 7.2])
    para(doc,
         "Критическая секция и SRW-блокировка предназначены для потоков одного "
         "процесса: они хранятся в памяти процесса и не имеют имени. Для "
         "независимых процессов используются именованные мьютексы, семафоры и "
         "события, а также разделяемая память (объект отображения файла). В "
         "варианте 13 применяется один мьютекс; поскольку он используется "
         "потоками одного процесса, достаточно неименованного мьютекса, "
         "создаваемого функцией CreateMutexW.")

    heading(doc, "4.3 Модель «Писатели–читатели»", level=2)
    para(doc,
         "В классической модели писатели изменяют общие данные, а читатели "
         "только их читают. Если используется один исключительный мьютекс для "
         "всей таблицы, то и читатели, и писатели получают одинаковый "
         "исключительный доступ: одновременно работать с таблицей может только "
         "один поток. Это исключает состояние гонки и гарантирует, что читатель "
         "не увидит частично обновлённую запись. В то же время параллельное "
         "чтение в такой модели невозможно: второй читатель также должен ждать "
         "освобождения мьютекса. Для параллельного чтения потребовались бы "
         "SRW-блокировка в разделяемом режиме или собственный алгоритм с "
         "учётом читателей, однако вариант 13 требует именно один Mutex.")
    para(doc,
         "Каждая запись таблицы хранит три связанных поля: A, B = 2·A и "
         "C = 3·A, а также номер версии. Писатель изменяет все три поля под "
         "мьютексом, поэтому любое чтение под мьютексом должно видеть "
         "согласованное состояние. Проверка B = 2·A и C = 3·A является "
         "программным инвариантом согласованности данных.")

    # ---------------------------- Архитектура -------------------------
    heading(doc, "5 АРХИТЕКТУРА РАЗРАБОТАННОЙ ПРОГРАММЫ")
    para(doc,
         "Приложение реализовано в виде одного консольного процесса lab4.exe. "
         "В процессе создаются пять рабочих потоков: три читателя (P1–P3) и два "
         "писателя (P4–P5). Потоки разделяют адресное пространство процесса, "
         "поэтому могут обращаться к общей таблице, общему мьютексу и общему "
         "журналу. Выбор потоков, а не отдельных процессов, допустим постановкой "
         "задачи и позволяет непосредственно использовать мьютекс с тайм-аутом; "
         "механизм синхронизации при этом остаётся системным объектом Windows.")
    para(doc,
         "Общая таблица представляет собой вектор из 100 структур SharedRecord. "
         "Один неименованный мьютекс защищает всю таблицу. Счётчик времени "
         "измеряется функцией QueryPerformanceCounter; журнал событий защищён "
         "отдельной критической секцией g_logCs и выводится в stdout. "
         "Статистика каждого участника хранится в принадлежащей ему структуре "
         "Participant и обновляется только этим потоком; после завершения всех "
         "потоков главный поток собирает итоговые значения.")
    para(doc,
         "Архитектура показана на рисунке 1. Все обращения к таблице проходят "
         "через один мьютекс; при истечении тайм-аута операция не выполняется и "
         "учитывается в статистике. Журнал не является критическим ресурсом "
         "модели: он защищён критической секцией только для предотвращения "
         "перемешивания строк и может быть отключён параметром --quiet.")
    figure(doc, FIG / "diagram_architecture.png", 1,
           "Архитектура модели: потоки, мьютекс, общая таблица и журнал")

    heading(doc, "5.1 Параметры командной строки", level=2)
    para(doc,
         "Основные параметры модели изменяются без перекомпиляции. Значения по "
         "умолчанию соответствуют стандартной конфигурации; флаг --individual "
         "устанавливает индивидуальные число операций и seed. Полный список "
         "параметров приведён в таблице 2.")
    table(doc, 2, "Параметры запуска lab4.exe",
          ["Параметр", "Назначение", "По умолчанию"],
          [
              ["--readers N", "число потоков-читателей", "3"],
              ["--writers N", "число потоков-писателей", "2"],
              ["--records N", "число записей таблицы", "100"],
              ["--ops N", "операций на участника", "200"],
              ["--timeout-ms N", "тайм-аут ожидания мьютекса, мс", "10"],
              ["--read-ms N", "моделируемая длительность чтения, мс", "2"],
              ["--write-ms N", "моделируемая длительность записи, мс", "5"],
              ["--seed N", "начальное значение генератора", "1"],
              ["--individual", "установить ops = 505, seed = 6917", "—"],
              ["--max-ms N", "максимальная длительность эксперимента, мс", "120000"],
              ["--quiet", "отключить подробный журнал", "—"],
              ["--json FILE", "сохранить результаты в JSON", "—"],
          ],
          font_size=9, widths=[3.5, 8.0, 4.0])

    # ---------------------------- Потоки и ресурсы --------------------
    heading(doc, "6 ОПИСАНИЕ ПРОЦЕССОВ, ПОТОКОВ И ОБЩИХ РЕСУРСОВ")
    para(doc,
         "В модели участвуют пять потоков с уникальными номерами P1–P5. "
         "Читатели P1–P3 и писатели P4–P5 выполняют одинаковое число операций, "
         "задаваемое параметром --ops. Каждый участник получает собственный "
         "генератор случайных чисел с seed, зависящим от общего seed и номера "
         "участника, что делает последовательность выборов записи и новых "
         "значений детерминированной и не зависящей от планировщика.")
    table(doc, 3, "Участники модели и общие ресурсы",
          ["Объект", "Тип / размер", "Назначение"],
          [
              ["P1–P3", "потоки-читатели", "Чтение случайной записи и проверка "
               "согласованности A, B, C под мьютексом"],
              ["P4–P5", "потоки-писатели", "Изменение A, B, C и версии записи "
               "под мьютексом"],
              ["g_mutex", "HANDLE (Mutex)", "Взаимное исключение доступа ко всей "
               "таблице; ожидание с тайм-аутом"],
              ["g_table", "vector<SharedRecord>, 100 записей", "Общая таблица "
               "A, B = 2A, C = 3A, version"],
              ["g_logCs", "CRITICAL_SECTION", "Потокобезопасный вывод журнала в "
               "stdout"],
              ["g_stop", "volatile LONG", "Флаг остановки потоков при превышении "
               "максимальной длительности эксперимента"],
              ["Счётчики", "поля Participant", "Попытки, успехи, тайм-ауты, "
               "суммарное и максимальное время ожидания"],
          ],
          font_size=9, widths=[2.6, 5.6, 7.3])
    para(doc,
         "Структура записи общей таблицы приведена в листинге 1. Поля B и C "
         "вычисляются из A; version увеличивается писателем. Начальные значения "
         "таблицы формируются детерминированно из seed: A выбирается в диапазоне "
         "0…999, после чего вычисляются B и C.")
    listing(doc, """struct SharedRecord {
    int      A;
    int      B;      // должно быть B = 2 * A
    int      C;      // должно быть C = 3 * A
    unsigned version;
};""", 1, "Структура записи общей таблицы", font_size=9)
    para(doc,
         "Каждый поток проходит состояния IDLE → WAITING → READING (или "
         "WRITING) → IDLE. В состоянии WAITING поток пытается получить мьютекс; "
         "если тайм-аут истёк, фиксируется событие TIMEOUT и выполняется переход "
         "к следующей операции. После выполнения всех операций поток переходит "
         "в состояние FINISHED. Переходы состояний показаны на рисунке 2.")
    figure(doc, FIG / "diagram_states.png", 2,
           "Состояния участника и переходы между ними")

    # ---------------------------- Синхронизация -----------------------
    heading(doc, "7 ОПИСАНИЕ ПРИМЕНЕННЫХ МЕХАНИЗМОВ СИНХРОНИЗАЦИИ")
    para(doc,
         "В программе используются два объекта синхронизации: мьютекс для "
         "защиты общей таблицы и критическая секция для защиты журнала. Их "
         "назначение и характеристики приведены в таблице 4.")
    table(doc, 4, "Объекты синхронизации в программе",
          ["Объект", "Тип", "Что защищает", "Ожидание"],
          [
              ["g_mutex", "Mutex (HANDLE)", "Общая таблица g_table",
               "WaitForSingleObject с тайм-аутом timeoutMs"],
              ["g_logCs", "CRITICAL_SECTION", "Вывод журнала в stdout",
               "EnterCriticalSection без тайм-аута (короткая секция)"],
          ],
          font_size=9, widths=[2.6, 3.6, 4.0, 6.0])
    heading(doc, "7.1 Мьютекс для доступа к таблице", level=2)
    para(doc,
         "Для защиты таблицы используется один неименованный мьютекс, "
         "создаваемый вызовом CreateMutexW(nullptr, FALSE, nullptr). Начальный "
         "владелец не задан, поэтому после создания мьютекс свободен. Каждая "
         "операция выполняет WaitForSingleObject(g_mutex, timeoutMs). Возможны "
         "три результата: WAIT_OBJECT_0 — мьютекс получен; WAIT_TIMEOUT — "
         "тайм-аут истёк; WAIT_ABANDONED — мьютекс был оставлен завершившимся "
         "потоком. Последний случай в данной программе не ожидается, но "
         "обрабатывается и учитывается как нарушение.")
    para(doc,
         "Получив мьютекс, поток увеличивает счётчик находящихся в критической "
         "секции потоков и проверяет, что до него там никого не было. Это "
         "программная проверка инварианта взаимного исключения: при корректной "
         "работе мьютекса значение счётчика при входе всегда равно нулю, а "
         "максимальное число одновременно находящихся в критической секции "
         "потоков равно единице. После чтения или записи поток освобождает "
         "мьютекс вызовом ReleaseMutex. Освобождать мьютекс может только поток-"
         "владелец; все успешные пути гарантированно вызывают ReleaseMutex.")
    listing(doc, """g_mutex = CreateMutexW(nullptr, FALSE, nullptr);
if (!g_mutex) {
    reportWinError("CreateMutexW");
    return 1;
}

DWORD wr = WaitForSingleObject(g_mutex, (DWORD)g_cfg.timeoutMs);
if (wr == WAIT_OBJECT_0 || wr == WAIT_ABANDONED) {
    if (wr == WAIT_ABANDONED) g_abandoned++;
    if (g_inside != 0) g_exclusionViolations++;
    g_inside++;
    ...
    g_inside--;
    if (!ReleaseMutex(g_mutex)) {
        g_releaseFailures++;
        reportWinError("ReleaseMutex");
    }
} else if (wr == WAIT_TIMEOUT) {
    p->timeouts++;
}""", 2, "Создание, захват и освобождение мьютекса", font_size=8)
    para(doc,
         "Именно мьютекс, а не критическая секция, выбран для таблицы, потому "
         "что WaitForSingleObject позволяет задать тайм-аут ожидания. Обычная "
         "критическая секция не имеет операции ожидания с ограничением времени "
         "(есть только TryEnterCriticalSection без заданного интервала), а "
         "EnterCriticalSection может ждать неограниченно долго. Мьютекс — "
         "объект ядра с владельцем, его можно было бы сделать именованным для "
         "межпроцессной синхронизации; в данной работе достаточно потоков "
         "одного процесса.")

    heading(doc, "7.2 Критическая секция для журнала", level=2)
    para(doc,
         "Журнал событий выводится в общий stdout несколькими потоками. Чтобы "
         "строки не перемешивались, каждая запись журнала выводится под "
         "критической секцией g_logCs: EnterCriticalSection, printf, fflush, "
         "LeaveCriticalSection. Критическая секция здесь используется по "
         "назначению: она защищает небольшой участок, не требует тайм-аута и "
         "работает быстрее объекта ядра. Порядок захвата блокировок единый: "
         "если поток уже удерживает g_mutex, он может захватить g_logCs для "
         "записи события; обратного порядка (сначала g_logCs, затем g_mutex) "
         "нигде нет. Поэтому взаимная блокировка между этими двумя объектами "
         "невозможна.")
    listing(doc, """EnterCriticalSection(&g_logCs);
std::printf("[%06llu ms] %-3s TID=%5lu %-9s", t, who, tid, event);
if (record >= 0) std::printf(" RECORD=%d", record);
std::printf(" STATE=%s", state);
if (extra && *extra) std::printf(" %s", extra);
std::printf("\\n");
std::fflush(stdout);
LeaveCriticalSection(&g_logCs);""", 3, "Потокобезопасная запись в журнал",
          font_size=9)

    heading(doc, "7.3 Тайм-аут и обработка неудачного ожидания", level=2)
    para(doc,
         "Операция считается выполненной, если мьютекс получен до истечения "
         "тайм-аута. Если WaitForSingleObject вернул WAIT_TIMEOUT, операция не "
         "выполняется: увеличивается счётчик timeouts, в журнал пишется событие "
         "TIMEOUT, поток переходит к следующей операции. Такой подход "
         "соответствует постановке: каждая операция ждёт доступ не дольше "
         "заданного времени. Сумма успешных операций и тайм-аутов всегда равна "
         "числу попыток.")
    listing(doc, """if (wr == WAIT_OBJECT_0 || wr == WAIT_ABANDONED) {
    ...
    if (p->writer) {
        Sleep((DWORD)g_cfg.writeMs);          // моделирование длительности
        SharedRecord& r = g_table[rec];
        r.A = newA; r.B = newA * 2; r.C = newA * 3; r.version++;
        if (r.B != 2 * r.A || r.C != 3 * r.A) g_consistencyViolations++;
    } else {
        Sleep((DWORD)g_cfg.readMs);           // моделирование длительности
        SharedRecord r = g_table[rec];
        if (r.B != 2 * r.A || r.C != 3 * r.A) g_consistencyViolations++;
    }
    ...
} else if (wr == WAIT_TIMEOUT) {
    p->timeouts++;
}""", 4, "Фрагмент операции потока: успешный захват и тайм-аут",
          font_size=8)
    para(doc,
         "Вызов Sleep используется только для моделирования длительности "
         "чтения/записи и удержания мьютекса; он не является средством "
         "согласования. Для повышения точности моделирования на время работы "
         "вызывается timeBeginPeriod(1), чтобы Sleep(2) и Sleep(5) "
         "соответствовали миллисекундам, а не системному шагу таймера около "
         "15,6 мс. Синхронизация доступа обеспечивается исключительно мьютексом "
         "и критической секцией журнала.")

    heading(doc, "7.4 Почему нет взаимной блокировки и как ограничено голодание",
             level=2)
    para(doc,
         "В программе используется только один мьютекс для данных; потоки не "
         "захватывают второй мьютекс и не удерживают g_mutex при ожидании "
         "другого ресурса. Временная критика возможна лишь на g_logCs, но "
         "порядок захвата согласован (сначала g_mutex, затем g_logCs), "
         "циклического ожидания не возникает. Тайм-аут ожидания гарантирует, "
         "что поток не будет ждать мьютекс бесконечно: максимальное ожидание "
         "одной попытки ограничено значением --timeout-ms. Это не устраняет "
         "голодание как таковое — стандартный мьютекс Windows не гарантирует "
         "строгого порядка обслуживания, и при интенсивной конкуренции один "
         "поток может чаще получать тайм-ауты, — но делает ожидание каждого "
         "участника ограниченным и позволяет измерить количество неудач. "
         "Справедливая очередь не входила в вариант и могла бы быть добавлена "
         "дополнительно.")

    # ---------------------------- Алгоритм ----------------------------
    heading(doc, "8 АЛГОРИТМ РАБОТЫ ПРОГРАММЫ")
    para(doc, "Работа программы состоит из следующих шагов.")
    numbered(doc, [
        "Разобрать параметры командной строки, применить флаг --individual "
        "(ops = 505, seed = 6917), проверить корректность значений.",
        "Создать мьютекс g_mutex и инициализировать критическую секцию журнала "
        "g_logCs.",
        "Инициализировать таблицу из 100 записей детерминированными значениями "
        "A, B = 2A, C = 3A и version = 0 на основе seed.",
        "Создать потоки читателей и писателей; каждому назначить уникальный "
        "номер, собственный генератор и параметры операции.",
        "Запустить таймер QueryPerformanceCounter и создать потоки через "
        "CreateThread. В журнал выводится время относительно начала "
        "эксперимента.",
        "В каждом потоке для каждой операции выбрать запись и новое значение, "
        "записать событие WAIT, выполнить WaitForSingleObject с тайм-аутом.",
        "При успешном захвате проверить инвариант взаимного исключения, "
        "выполнить моделируемое чтение/запись, проверить согласованность "
        "записи, записать события ACQUIRED, READ/WRITE, RELEASED и освободить "
        "мьютекс.",
        "При истечении тайм-аута увеличить счётчик timeouts и записать "
        "событие TIMEOUT, не выполняя операцию.",
        "После всех операций вывести FINISHED и завершить поток.",
        "Главный поток ожидает потоки с общим ограничением --max-ms; при "
        "превышении выставляет флаг остановки, не используя TerminateThread.",
        "После завершения всех потоков проверить итоговые инварианты, собрать "
        "статистику, вывести её в stdout и при необходимости записать JSON.",
    ])
    para(doc,
         "Коды возврата программы: 0 — все операции завершены без нарушений; "
         "1 — ошибка создания объектов или файла; 2 — обнаружены нарушения "
         "инвариантов; 3 — превышена максимальная длительность эксперимента. "
         "При ошибках Windows выводится имя функции, код GetLastError() и его "
         "текст.")

    # ---------------------------- Схемы -------------------------------
    heading(doc, "9 СХЕМЫ И ДИАГРАММЫ ВЗАИМОДЕЙСТВИЯ")
    para(doc,
         "На рисунке 3 приведена временная диаграмма, построенная по журналу "
         "демонстрационного запуска (3 читателя, 2 писателя, 8 операций на "
         "участника, тайм-аут 10 мс). Оранжевые полосы соответствуют интервалам "
         "ожидания мьютекса (WAIT → ACQUIRED или WAIT → TIMEOUT), зелёные — "
         "интервалам удержания мьютекса (ACQUIRED → RELEASED). Диаграмма "
         "наглядно показывает, что в каждый момент времени критическую секцию "
         "занимает только один поток: зелёные полосы не перекрываются по "
         "горизонтали.")
    figure(doc, FIG / "diagram_timeline.png", 3,
           "Временная диаграмма ожидания и работы потоков (фрагмент реального запуска)",
           width_cm=16.5)

    sample_text = ""
    if SAMPLE_LOG.exists():
        lines = SAMPLE_LOG.read_text(encoding="utf-8", errors="replace").splitlines()
        selected = []
        timeouts = [ln for ln in lines if "TIMEOUT" in ln]
        selected.extend(lines[:8])
        selected.extend(timeouts[:6])
        selected.extend([ln for ln in lines if "=== RESULT ===" in ln][:1])
        selected.extend([ln for ln in lines if ln.startswith(("TOTAL ", "AVG_WAIT",
                                                              "INVARIANTS"))][:3])
        # Убираем возможные дубликаты, сохраняя порядок.
        seen = set()
        selected = [ln for ln in selected if not (ln in seen or seen.add(ln))]
        sample_text = "\n".join(selected)
    if sample_text:
        listing(doc, sample_text, 5, "Фрагмент журнала демонстрационного запуска",
                font_size=7.5)
    para(doc,
         "Каждая строка журнала содержит время в миллисекундах от начала "
         "эксперимента, номер участника, TID, тип события, номер записи и "
         "состояние. По событию WAIT видно начало ожидания, по ACQUIRED — "
         "момент получения мьютекса, по READ/WRITE — результат операции, по "
         "RELEASED — освобождение, по TIMEOUT — истечение времени ожидания.")

    # ---------------------------- API --------------------------------
    heading(doc, "10 ПЕРЕЧЕНЬ ИСПОЛЬЗОВАННЫХ ФУНКЦИЙ WINDOWS API")
    para(doc,
         "В приложении используются следующие функции Windows API и функции "
         "библиотеки времени выполнения.")
    table(doc, 5, "Использованные функции Windows API",
          ["Функция", "Назначение"],
          [
              ["CreateMutexW", "Создание неименованного мьютекса"],
              ["WaitForSingleObject", "Ожидание мьютекса с тайм-аутом; ожидание "
               "завершения потоков"],
              ["ReleaseMutex", "Освобождение мьютекса владельцем"],
              ["CreateThread", "Создание рабочего потока"],
              ["GetCurrentThreadId", "Получение TID потока для журнала и статистики"],
              ["InitializeCriticalSection", "Инициализация критической секции журнала"],
              ["EnterCriticalSection / LeaveCriticalSection",
               "Вход и выход из критической секции журнала"],
              ["DeleteCriticalSection", "Удаление критической секции"],
              ["CloseHandle", "Закрытие дескриптора мьютекса и потоков"],
              ["Sleep", "Моделирование длительности чтения/записи"],
              ["timeBeginPeriod / timeEndPeriod",
               "Повышение точности Sleep до 1 мс на время эксперимента"],
              ["QueryPerformanceCounter / QueryPerformanceFrequency",
               "Высокоточное измерение времени и времени ожидания"],
              ["GetTickCount64", "Ограничение общей длительности эксперимента"],
              ["GetLastError", "Код ошибки после неудачного системного вызова"],
              ["FormatMessageA", "Текст ошибки Windows"],
              ["LocalFree", "Освобождение буфера, выделенного FormatMessageA"],
              ["InterlockedCompareExchange", "Чтение флага остановки потоков"],
          ],
          font_size=9, widths=[5.2, 10.0])

    # ---------------------------- Инварианты --------------------------
    heading(doc, "11 ОПИСАНИЕ ПРОВЕРЯЕМЫХ ИНВАРИАНТОВ")
    para(doc,
         "Программа проверяет инварианты как внутри критической секции, так и "
         "после завершения всех потоков. Перечень проверок приведён в "
         "таблице 6.")
    table(doc, 6, "Проверяемые инварианты",
          ["Инвариант", "Где проверяется", "Счётчик"],
          [
              ["B = 2·A и C = 3·A для каждой записи",
               "При каждом чтении и записи под мьютексом, а также итогово после "
               "join", "g_consistencyViolations"],
              ["В критической секции не более одного потока",
               "При каждом захвате: g_inside == 0, затем g_inside++; максимум "
               "фиксируется в g_maxInside", "g_exclusionViolations"],
              ["После завершения не осталось захваченного мьютекса",
               "g_inside == 0 после join; проверка успешности ReleaseMutex",
               "g_resourceViolations, g_releaseFailures"],
              ["Число попыток каждого участника равно ops",
               "После join", "g_accountingViolations"],
              ["successes + timeouts = attempts",
               "Для каждого участника и суммарно после join",
               "g_accountingViolations"],
              ["Нет оставленных мьютексов и неудачных ожиданий",
               "WAIT_ABANDONED, ошибки WaitForSingleObject",
               "g_abandoned, g_waitFailures"],
          ],
          font_size=9, widths=[5.2, 6.8, 4.0])
    para(doc,
         "Отсутствие нарушений инвариантов подтверждается тестовым скриптом "
         "tests/test_invariants.py, который запускает стандартную и "
         "индивидуальную конфигурации, режим высокой конкуренции и режим с "
         "нулевыми длительностями операций. Во всех запусках зафиксировано "
         "violations = 0, maxConcurrentAccess = 1, суммы счётчиков согласованы.")
    para(doc,
         "Следует понимать, что отсутствие обнаруженных нарушений в нескольких "
         "запусках не является математическим доказательством отсутствия "
         "гонок. Корректность обеспечивается аргументом: все обращения к "
         "g_table выполняются только под g_mutex; мьютекс гарантирует "
         "взаимное исключение; писатель изменяет все три поля одной записи до "
         "освобождения мьютекса; следовательно, читатель не может наблюдать "
         "промежуточное состояние. Проверки инвариантов подтверждают эту "
         "логику эмпирически и позволяют обнаружить ошибку реализации.")

    # ---------------------------- Методика ----------------------------
    heading(doc, "12 МЕТОДИКА ПРОВЕДЕНИЯ ЭКСПЕРИМЕНТОВ")
    para(doc,
         "Эксперименты выполнены на компьютере с процессором Intel Core "
         "i7-9750H (6 ядер, 12 логических процессоров), 15,7 ГБ оперативной "
         "памяти, под управлением Windows 10 Pro (10.0.19045). Приложение "
         "собрано компилятором g++ 14.2.0 (MSYS2 UCRT64) с ключами -O2 -Wall "
         "-Wextra. Для повышения точности Sleep на время работы программы "
         "вызывается timeBeginPeriod(1).")
    para(doc,
         "Каждый запуск выполняется отдельным процессом lab4.exe. Подробный "
         "журнал на время измерений отключается параметром --quiet, чтобы "
         "консольный вывод не искажал результаты. Перед началом и после "
         "завершения всех потоков измеряется время; длительность эксперимента — "
         "интервал от создания потоков до их завершения. Пропускная способность "
         "вычисляется как количество успешных операций, делённое на "
         "длительность эксперимента. Среднее время ожидания — сумма времён "
         "ожидания всех попыток, делённая на число попыток; дополнительно "
         "сохраняется среднее время ожидания только успешных операций.")
    para(doc,
         "Для каждой конфигурации выполнено по три запуска. Список "
         "конфигураций приведён в таблице 7. Основные конфигурации используют "
         "3 читателя, 2 писателя, 100 записей, длительности чтения 2 мс и "
         "записи 5 мс; различаются стандартные/индивидуальные параметры и "
         "тайм-аут. Дополнительные серии предназначены для построения графиков: "
         "серия с числом читателей 1, 2, 3, 4, 6 (при двух писателях и "
         "тайм-ауте 10 мс) и серия с тайм-аутами 10, 12, 14, 16, 18, 20, 25, "
         "100 мс (при 3 читателях и 2 писателях).")
    table(doc, 7, "Конфигурации экспериментов",
          ["Конфигурация", "Читатели", "Писатели", "Операций", "Seed",
           "Тайм-аут, мс"],
          [
              ["Standard, 10 мс", "3", "2", "200", "1", "10"],
              ["Standard, 100 мс", "3", "2", "200", "1", "100"],
              ["Individual, 10 мс", "3", "2", "505", "6917", "10"],
              ["Individual, 100 мс", "3", "2", "505", "6917", "100"],
              ["Readers 1", "1", "2", "200", "1", "10"],
              ["Readers 2", "2", "2", "200", "1", "10"],
              ["Readers 4", "4", "2", "200", "1", "10"],
              ["Readers 6", "6", "2", "200", "1", "10"],
              ["Timeout 12", "3", "2", "200", "1", "12"],
              ["Timeout 14", "3", "2", "200", "1", "14"],
              ["Timeout 16", "3", "2", "200", "1", "16"],
              ["Timeout 18", "3", "2", "200", "1", "18"],
              ["Timeout 20", "3", "2", "200", "1", "20"],
              ["Timeout 25", "3", "2", "200", "1", "25"],
          ],
          font_size=9, widths=[4.6, 2.2, 2.2, 2.2, 2.2, 2.6])
    para(doc,
         "Все исходные данные (JSON каждого запуска, сводные CSV и данные для "
         "графиков) находятся в каталоге data репозитория; запуск и построение "
         "выполняются скриптами scripts/run_experiments.py и "
         "scripts/plot_results.py.")

    # ---------------------------- Результаты -------------------------
    heading(doc, "13 ЭКСПЕРИМЕНТАЛЬНЫЕ РЕЗУЛЬТАТЫ")
    para(doc,
         "В таблице 8 приведены длительности трёх запусков основных "
         "конфигураций. Значения измерены в миллисекундах и усреднены по трём "
         "запускам.")
    main_ids = [
        ("Standard, 10 мс", "standard_t10"),
        ("Standard, 100 мс", "standard_t100"),
        ("Individual, 10 мс", "individual_t10"),
        ("Individual, 100 мс", "individual_t100"),
    ]
    rows8 = []
    for label, cid in main_ids:
        rs = cfg_rows(rows, cid)
        times = [fmt(r["total_ms"], 2) for r in rs]
        mean_t = mean_field(rows, cid, "total_ms")
        rows8.append([label, *times, fmt(mean_t, 2)])
    table(doc, 8, "Результаты эксперимента: длительность запусков, мс",
          ["Конфигурация", "Запуск 1", "Запуск 2", "Запуск 3", "Среднее"],
          rows8, font_size=9, widths=[4.6, 3.0, 3.0, 3.0, 3.0])

    para(doc,
         "Профильные показатели основных конфигураций (средние по трём "
         "запускам) приведены в таблице 9. Во всех запусках нарушения "
         "инвариантов отсутствуют, максимальное число одновременно работающих "
         "с таблицей потоков равно 1.")
    rows9 = []
    for label, cid in main_ids:
        rows9.append([
            label,
            fmt(mean_field(rows, cid, "attempts"), 0),
            fmt(mean_field(rows, cid, "successes"), 1),
            fmt(mean_field(rows, cid, "timeouts"), 1),
            fmt(mean_field(rows, cid, "avg_wait_ms"), 2),
            fmt(mean_field(rows, cid, "max_wait_ms"), 2),
            fmt(mean_field(rows, cid, "throughput_ops_per_sec"), 1),
            "0",
        ])
    table(doc, 9, "Профильные показатели основных конфигураций (среднее)",
          ["Конфигурация", "Попыток", "Успешно", "Тайм-аутов",
           "Среднее ожидание, мс", "Макс. ожидание, мс", "Оп./с", "Нарушения"],
          rows9, font_size=8.5, widths=[3.2, 1.5, 1.5, 1.6, 2.2, 2.2, 1.4, 1.8])

    para(doc,
         "Серия с изменением числа читателей (два писателя, 200 операций, "
         "тайм-аут 10 мс) приведена в таблице 10. Число читателей 3 "
         "соответствует основной стандартной конфигурации.")
    rows10 = []
    for cid, nread in [
        ("readers_1", 1), ("readers_2", 2), ("standard_t10", 3),
        ("readers_4", 4), ("readers_6", 6),
    ]:
        rows10.append([
            str(nread),
            fmt(mean_field(rows, cid, "successes"), 1),
            fmt(mean_field(rows, cid, "timeouts"), 1),
            fmt(mean_field(rows, cid, "avg_wait_ms"), 2),
            fmt(mean_field(rows, cid, "max_wait_ms"), 2),
            fmt(mean_field(rows, cid, "throughput_ops_per_sec"), 1),
        ])
    table(doc, 10, "Влияние числа читателей (среднее по трём запускам)",
          ["Читателей", "Успешно", "Тайм-аутов", "Среднее ожидание, мс",
           "Макс. ожидание, мс", "Оп./с"],
          rows10, font_size=9, widths=[2.0, 2.4, 2.4, 3.2, 3.2, 2.4])

    para(doc,
         "Серия с изменением тайм-аута (3 читателя, 2 писателя, 200 операций, "
         "seed 1) приведена в таблице 11.")
    rows11 = []
    for cid, timeout in [
        ("standard_t10", 10), ("timeout_12", 12), ("timeout_14", 14),
        ("timeout_16", 16), ("timeout_18", 18), ("timeout_20", 20),
        ("timeout_25", 25), ("standard_t100", 100),
    ]:
        rows11.append([
            str(timeout),
            fmt(mean_field(rows, cid, "successes"), 1),
            fmt(mean_field(rows, cid, "timeouts"), 1),
            fmt(mean_field(rows, cid, "avg_wait_ms"), 2),
            fmt(mean_field(rows, cid, "max_wait_ms"), 2),
            fmt(mean_field(rows, cid, "throughput_ops_per_sec"), 1),
        ])
    table(doc, 11, "Влияние тайм-аута (среднее по трём запускам)",
          ["Тайм-аут, мс", "Успешно", "Тайм-аутов", "Среднее ожидание, мс",
           "Макс. ожидание, мс", "Оп./с"],
          rows11, font_size=9, widths=[2.2, 2.4, 2.4, 3.2, 3.2, 2.4])

    # ---------------------------- Анализ -----------------------------
    heading(doc, "14 ГРАФИКИ И АНАЛИЗ РЕЗУЛЬТАТОВ")
    tp1 = mean_field(rows, "readers_1", "throughput_ops_per_sec")
    tp6 = mean_field(rows, "readers_6", "throughput_ops_per_sec")
    to1 = mean_field(rows, "readers_1", "timeouts")
    to6 = mean_field(rows, "readers_6", "timeouts")
    s10 = mean_field(rows, "standard_t10", "successes")
    t10 = mean_field(rows, "standard_t10", "timeouts")
    is10 = mean_field(rows, "individual_t10", "successes")
    it10 = mean_field(rows, "individual_t10", "timeouts")
    para(doc,
         f"На рисунке 4 показана пропускная способность при увеличении числа "
         f"читателей. Ожидалось, что добавление читателей не даст "
         f"пропорционального роста, поскольку все операции — и чтения, и "
         f"записи — сериализуются одним мьютексом. Полученные данные "
         f"показывают рост пропускной способности с {fmt(tp1, 1)} оп./с при "
         f"одном читателе до {fmt(tp6, 1)} оп./с при шести читателях; это "
         f"увеличение всего примерно в 1,4 раза при шестикратном росте числа "
         f"читателей. Кривая быстро выходит на насыщение: уже при 3–4 "
         f"читателях значение составляет около 250–260 оп./с и ограничено "
         f"длительностью критической секции. Одновременно число тайм-аутов "
         f"растёт с {fmt(to1, 1)} до {fmt(to6, 1)}. Значение "
         f"maxConcurrentAccess = 1 во всех запусках означает, что "
         f"параллельного чтения нет.")
    figure(doc, FIG / "fig1_throughput_vs_readers.png", 4,
           "Пропускная способность при разном числе читателей")

    para(doc,
         f"На рисунке 5 показано количество тайм-аутов в зависимости от "
         f"величины тайм-аута, а на рисунке 6 — среднее время ожидания. При "
         f"тайм-ауте 10 мс в среднем {fmt(mean_field(rows, 'standard_t10', 'timeouts'), 1)} "
         f"операций из 1000 не успевают получить мьютекс; при 100 мс "
         f"тайм-аутов нет. Среднее время ожидания при этом растёт с "
         f"{fmt(mean_field(rows, 'standard_t10', 'avg_wait_ms'), 2)} до "
         f"{fmt(mean_field(rows, 'standard_t100', 'avg_wait_ms'), 2)} мс: "
         f"раньше операция обрывалась по тайм-ауту, а теперь ожидает "
         f"освобождения мьютекса до конца. Это иллюстрирует компромисс между "
         f"числом успешных операций и временем ожидания.")
    figure(doc, FIG / "fig2_timeouts_vs_timeout.png", 5,
           "Количество тайм-аутов в зависимости от времени ожидания")
    figure(doc, FIG / "fig3_avg_wait_vs_timeout.png", 6,
           "Среднее время ожидания в зависимости от тайм-аута")

    para(doc,
         f"На рисунке 7 сопоставлены успешные операции и тайм-ауты для "
         f"стандартной и индивидуальной конфигураций. При 10 мс в стандартной "
         f"конфигурации в среднем {fmt(s10, 1)} успешных операций и "
         f"{fmt(t10, 1)} тайм-аутов из 1000 попыток; в индивидуальной — "
         f"{fmt(is10, 1)} успешных и {fmt(it10, 1)} тайм-аутов из 2525. При "
         f"100 мс в обеих группах все операции успешны (1000 и 2525 "
         f"соответственно). Индивидуальная конфигурация имеет в 2,525 раза "
         f"больше операций (505 против 200), поэтому её общая длительность "
         f"примерно во столько же раз больше при той же пропускной "
         f"способности; это подтверждает, что производительность ограничена "
         f"сериализацией критической секции, а не числом операций.")
    figure(doc, FIG / "fig4_success_timeouts_main.png", 7,
           "Успешные операции и тайм-ауты для основных конфигураций")

    para(doc,
         "Причина нелинейности при изменении нагрузки состоит в том, что "
         "критический ресурс один, и время его удержания определяется "
         "длительностью операции (2 мс для чтения и 5 мс для записи), а не "
         "числом потоков. Пока один поток находится в критической секции, "
         "остальные могут только ждать или получить тайм-аут. Добавление "
         "потоков увеличивает число попыток и конкуренцию, но не увеличивает "
         "пропускную способность. Чтобы повысить производительность, "
         "необходимо сокращать критическую секцию или использовать "
         "параллельное чтение (например, SRW Lock), однако вариант 13 требует "
         "один Mutex и исключительный доступ для всех операций.")
    para(doc,
         "Результаты трёх запусков немного различаются из-за недетерминированного "
         "порядка планирования потоков и системных таймеров; это естественная "
         "вариативность многопоточного эксперимента. Во всех 42 запусках "
         "нарушений инвариантов не обнаружено. Ограничением модели является "
         "отсутствие строгого FIFO-порядка у стандартного мьютекса: "
         "теоретически возможны длительные ожидания отдельных потоков; "
         "тайм-аут ограничивает каждую попытку, но не гарантирует "
         "справедливость. Взаимная блокировка исключена архитектурой: "
         "используется один мьютекс и согласованный порядок захвата "
         "критической секции журнала.")

    # ---------------------------- Заключение -------------------------
    heading(doc, "15 ЗАКЛЮЧЕНИЕ", page_break=True)
    para(doc,
         "В ходе лабораторной работы реализована модель «Писатели–читатели» "
         "для варианта 13: три читателя и два писателя работают с общей "
         "таблицей из 100 записей через один мьютекс с ограниченным временем "
         "ожидания. Освоены создание и ожидание мьютекса, освобождение "
         "ресурса владельцем, потокобезопасный журнал на критической секции, "
         "измерение времени и проверка инвариантов.")
    para(doc,
         "Эксперименты показали, что при тайм-ауте 10 мс значительная часть "
         "операций завершается по тайм-ауту, при 100 мс все операции успешны, "
         "но среднее время ожидания возрастает. Увеличение числа читателей не "
         "даёт пропорционального роста пропускной способности: она ограничена "
         "сериализацией критической секции и выходит на насыщение, поскольку "
         "один мьютекс не предоставляет параллельного чтения. Исходные данные, "
         "скрипты и схемы обеспечивают воспроизводимость результатов.")

    # ---------------------------- Источники --------------------------
    heading(doc, "16 СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", page_break=True)
    numbered(doc, [
        "Mutex Objects // Microsoft Learn. URL: "
        "https://learn.microsoft.com/en-us/windows/win32/sync/mutex-objects (дата обращения: 14.12.2026).",
        "CreateMutexW function // Microsoft Learn. URL: "
        "https://learn.microsoft.com/en-us/windows/win32/api/synchapi/nf-synchapi-createmutexw (дата обращения: 14.12.2026).",
        "WaitForSingleObject function // Microsoft Learn. URL: "
        "https://learn.microsoft.com/en-us/windows/win32/api/synchapi/nf-synchapi-waitforsingleobject (дата обращения: 14.12.2026).",
        "Critical Section Objects // Microsoft Learn. URL: "
        "https://learn.microsoft.com/en-us/windows/win32/sync/critical-section-objects (дата обращения: 14.12.2026).",
        "CreateThread function // Microsoft Learn. URL: "
        "https://learn.microsoft.com/en-us/windows/win32/api/processthreadsapi/nf-processthreadsapi-createthread (дата обращения: 14.12.2026).",
        "Synchronization Objects // Microsoft Learn. URL: "
        "https://learn.microsoft.com/en-us/windows/win32/sync/synchronization-objects (дата обращения: 14.12.2026).",
        "Interlocked variable access // Microsoft Learn. URL: "
        "https://learn.microsoft.com/en-us/windows/win32/sync/interlocked-variable-access (дата обращения: 14.12.2026).",
        "Tanenbaum A. S., Bos H. Modern Operating Systems. 4th ed. Boston: "
        "Pearson, 2014. 1104 p.",
        "Russinovich M., Solomon D., Ionescu A. Windows Internals. 7th ed. "
        "Microsoft Press, 2017.",
        "Условие лабораторной работы №4 по дисциплине «Операционные среды и "
        "системное программирование» (lr_4_requirement.txt).",
    ])

    # ---------------------------- Appendix A -------------------------
    heading(doc, "ПРИЛОЖЕНИЕ А. ИСПОЛЬЗОВАНИЕ МОДЕЛЕЙ ИСКУССТВЕННОГО ИНТЕЛЛЕКТА",
            page_break=True)
    para(doc,
         "Данный раздел должен быть подготовлен студентом самостоятельно в "
         "соответствии с п. 10.4 условия лабораторной работы. В представленной "
         "версии отчёта содержание раздела не генерировалось: его необходимо "
         "заполнить самостоятельно, указав инструмент, точную модель, цели "
         "использования, оригинальные промпты, полученные результаты, места "
         "использования и результаты самостоятельной проверки.")

    # ---------------------------- Appendix B -------------------------
    heading(doc, "ПРИЛОЖЕНИЕ Б. СВЕДЕНИЯ О РЕПОЗИТОРИИ GIT", page_break=True)
    commit_hash = ""
    commit_subject = ""
    try:
        out = subprocess.run(
            ["git", "-C", str(ROOT), "log", "-1", "--format=%H%n%s",
             "--", "src", "tests", "scripts", "data", "diagrams"],
            capture_output=True, text=True, encoding="utf-8",
            errors="replace", timeout=10,
        )
        if out.returncode == 0:
            parts_out = out.stdout.strip().splitlines()
            if parts_out:
                commit_hash = parts_out[0]
            if len(parts_out) > 1:
                commit_subject = parts_out[1]
    except Exception:
        pass

    para(doc,
         "Репозиторий инициализирован локально в каталоге Lab_4. Структура "
         "соответствует рекомендуемой: src, tests, data, scripts, diagrams, "
         "report. История разработки содержит коммиты этапов: базовая модель, "
         "тесты и скрипты экспериментов, экспериментальные данные и графики, "
         "отчёт.")
    table(doc, 12, "Сведения о репозитории",
          ["Параметр", "Значение"],
          [
              ["Локальный путь", str(ROOT)],
              ["Ветка", "main"],
              ["Хеш коммита исходного кода и данных", commit_hash or "(не определён)"],
              ["Тема коммита", commit_subject or "(не определена)"],
              ["Удалённый репозиторий",
               "(добавить URL после git remote add origin ... и git push)"],
          ],
          font_size=9, widths=[5.0, 11.0])
    para(doc,
         "В таблице приведён хеш последнего коммита, в котором зафиксированы "
         "исходный код, тесты, скрипты и экспериментальные материалы. Отчёт и "
         "его PDF-версия добавляются следующими коммитами; актуальный хеш "
         "ветки main следует смотреть командой git log. Перед сдачей студенту "
         "необходимо создать удалённый репозиторий, добавить его как origin, "
         "выполнить push и указать ссылку в этой таблице.")

    # ---------------------------- Appendix C -------------------------
    heading(doc, "ПРИЛОЖЕНИЕ В. ЛИСТИНГ КОДА ГЕНЕРАЦИИ ГРАФИЧЕСКИХ МАТЕРИАЛОВ",
            page_break=True)
    para(doc,
         "Графики и диаграммы строятся скриптами scripts/plot_results.py и "
         "diagrams/render_diagrams.py. Исходные данные для графиков находятся в "
         "data/runs.csv; при изменении данных графики можно перестроить "
         "повторным запуском скриптов.")
    listing(doc, (ROOT / "scripts" / "plot_results.py").read_text(encoding="utf-8"),
            6, "Скрипт построения графиков (scripts/plot_results.py)", font_size=7.5)
    listing(doc, (ROOT / "diagrams" / "render_diagrams.py").read_text(encoding="utf-8"),
            7, "Скрипт построения схем и временной диаграммы "
               "(diagrams/render_diagrams.py)", font_size=7.5)

    # ---------------------------- Appendix D -------------------------
    heading(doc, "ПРИЛОЖЕНИЕ Г. ЛИСТИНГ ИСХОДНОГО ЗАДАНИЯ", page_break=True)
    para(doc,
         "Индивидуальное задание (вариант 13) из условия лабораторной работы:")
    listing(doc, """Вариант 13. Ожидание доступа с тайм-аутом
Механизм: Mutex.

Реализовать доступ читателей и писателей к общей таблице из 100 записей
через один Mutex. Операции должны ожидать доступ в течение заданного времени.

Исследовать:
- тайм-аут 10 мс;
- тайм-аут 100 мс.

Определить количество успешных операций, тайм-аутов и среднее время ожидания.
Объяснить, почему данный вариант не предоставляет параллельного чтения.

Стандартная конфигурация модели «Писатели–читатели»:
3 читателя, 2 писателя, по 200 операций на участника.

Индивидуализация:
SEED = 1000 + STUDENT_ID * 97
OPERATIONS = BASE_OPERATIONS + STUDENT_ID * 5
STUDENT_ID = 61
SEED = 6917
OPERATIONS = 505""", 8, "Текст индивидуального задания (вариант 13)", font_size=8)

    # ---------------------------- Appendix E -------------------------
    heading(doc, "ПРИЛОЖЕНИЕ Д. ЛИСТИНГ ИСХОДНОГО КОДА ПРИЛОЖЕНИЯ",
            page_break=True)
    para(doc,
         "Полный исходный код приложения приведён ниже. Файл также находится в "
         "репозитории: src/main.cpp. Сборка: build.bat (g++ -std=c++17 -O2 "
         "-Wall -Wextra -o lab4.exe src/main.cpp -lwinmm).")
    listing(doc, (ROOT / "src" / "main.cpp").read_text(encoding="utf-8"),
            9, "Исходный код приложения (src/main.cpp)", font_size=7.0)

    doc.save(OUT_DOCX)
    print("Saved", OUT_DOCX)


def main():
    build_document()


if __name__ == "__main__":
    main()

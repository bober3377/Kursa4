from __future__ import annotations

import csv
from datetime import date, timedelta
from io import BytesIO, StringIO

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from variant_profiles import VARIANT_PROFILES, VariantProfile, get_variant_profile


PRACTICE_NUMBERS = (1, 2, 3, 5, 6, 7, 8, 9)
PRACTICES_WITH_VARIANTS = frozenset((1, 3, 5, 6, 7, 8, 9))

NAVY = "17365D"
TEAL = "087E8B"
PALE = "EAF2F8"
SLATE_BG = "F8FAFC"
WHITE = "FFFFFF"
TEXT = "304153"
GREEN = "D9EAD3"
GREEN_TEXT = "1E6B34"
RED = "F4CCCC"
RED_TEXT = "9C0006"
AMBER = "FFF2CC"
THIN_BLUE = Side(style="thin", color="CBD7E4")


def _profile(variant: int) -> VariantProfile:
    return get_variant_profile(variant)


def _set_cell_shading(cell, color: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), color)
    properties.append(shading)


def _style_docx(document: Document) -> None:
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(TEXT)
    normal.paragraph_format.space_after = Pt(5)
    for name, size in (("Title", 22), ("Heading 1", 15), ("Heading 2", 12)):
        style = document.styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(NAVY)
    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header_run = header.add_run("ЭЛЕКТРОННЫЙ УЧЕБНИК · ИНФОРМАЦИОННЫЕ ТЕХНОЛОГИИ")
    header_run.font.size = Pt(8)
    header_run.font.color.rgb = RGBColor.from_string(TEAL)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("Практическая работа · Страница ").font.size = Pt(8)
    _page_field(footer)


def _page_field(paragraph) -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instruction, separate, result, end):
        run._r.append(element)


def _add_docx_table(document: Document, headers: list[str], rows: list[list[str]]):
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for index, value in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = value
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        _set_cell_shading(cell, NAVY)
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(255, 255, 255)
    for row_index, values in enumerate(rows):
        cells = table.add_row().cells
        for index, value in enumerate(values):
            cells[index].text = value
            cells[index].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if row_index % 2 == 0:
                _set_cell_shading(cells[index], PALE)
    return table


def _docx_intro(
    document: Document, number: int, variant: int | None, title: str, subtitle: str | None = None
) -> None:
    eyebrow = document.add_paragraph()
    eyebrow.alignment = WD_ALIGN_PARAGRAPH.CENTER
    variant_label = f" · ВАРИАНТ {variant:02d}" if variant is not None else ""
    run = eyebrow.add_run(f"ПРАКТИЧЕСКОЕ ЗАНЯТИЕ №{number}{variant_label}")
    run.bold = True
    run.font.color.rgb = RGBColor.from_string(TEAL)
    heading = document.add_heading(title, 0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if subtitle:
        sub = document.add_paragraph(subtitle)
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    student = document.add_paragraph("Студент: ______________________________    Группа: ______________")
    student.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _add_toc_field(paragraph) -> None:
    run = paragraph.add_run()
    for tag, text in (
        ("begin", None),
        ("instruction", ' TOC \\o "1-3" \\h \\z \\u '),
        ("separate", None),
        ("text", "В Microsoft Word нажмите правой кнопкой и выберите «Обновить поле»."),
        ("end", None),
    ):
        if tag == "instruction":
            element = OxmlElement("w:instrText")
            element.set(qn("xml:space"), "preserve")
            element.text = text
        elif tag == "text":
            element = OxmlElement("w:t")
            element.text = text
        else:
            element = OxmlElement("w:fldChar")
            element.set(qn("w:fldCharType"), tag)
        run._r.append(element)


def _add_answer_lines(document: Document, count: int = 2) -> None:
    for _ in range(count):
        p = document.add_paragraph("________________________________________________________________________")
        p.paragraph_format.space_after = Pt(5)


def _build_word_1(variant: int) -> bytes:
    p = _profile(variant)
    document = Document()
    _style_docx(document)
    _docx_intro(
        document,
        1,
        variant,
        "Техническое задание на разработку ПО",
        f"Проект «{p.software_name}» · {p.domain}",
    )

    document.add_heading(f"Условия вашего варианта · {p.software_name}", 1)
    document.add_paragraph(
        f"Сценарий: {p.workflow}. Правило: {p.rule}. "
        f"Проверка результата: {p.acceptance}."
    )
    _add_docx_table(
        document,
        ["Параметр проекта", "Значение по варианту"],
        [
            ["Заказчик", p.client],
            ["Продукт и область", f"«{p.software_name}» ({p.product_area})"],
            ["Целевые пользователи", p.users],
            ["Платформа внедрения", p.platform],
            ["Ключевая операция", p.key_feature],
        ],
    )

    document.add_heading("Часть 1. Краткий образец оформления", 1)
    document.add_paragraph(
        "Пример показывает стиль изложения разделов ТЗ на базе учебной системы учёта инвентаря."
    )
    document.add_heading("1.1. Пример требований и приёмки", 2)
    document.add_paragraph(
        "Система «УчётПро» предназначена для кладовщиков. Основной сценарий — выдача комплекта "
        "по инвентарному номеру. Бизнес-правило: один инвентарный номер нельзя выдать дважды "
        "без отметки возврата. Критерий приёмки: при попытке повторной выдачи отображается ошибка."
    )
    document.add_heading("Автоматическое оглавление (образец поля)", 2)
    _add_toc_field(document.add_paragraph())

    document.add_page_break()
    document.add_heading(f"Часть 2. Техническое задание для «{p.software_name}»", 1)
    document.add_paragraph(
        f"Разработайте техническое задание для продукта «{p.software_name}» "
        f"по заказу «{p.client}» для пользователей «{p.users}». "
        f"Основная функция: {p.key_feature}. Рабочий сценарий: {p.workflow}."
    )
    document.add_paragraph(f"Обязательное бизнес-правило: {p.rule}.")
    document.add_paragraph(f"Критерий приёмки: {p.acceptance}.")
    document.add_paragraph(
        "Оформите документ по стандарту: используйте стили заголовков (Heading 1, Heading 2), "
        "заполните таблицы модулей и контрольных тестов, затем обновите оглавление."
    )

    document.add_heading("1. Общие сведения и назначение", 2)
    document.add_paragraph(
        f"Опишите цель создания системы «{p.software_name}», платформу ({p.platform}) "
        f"и ожидаемый эффект для заказчика ({p.client})."
    )
    _add_answer_lines(document, 2)

    document.add_heading("2. Функциональные модули системы", 2)
    document.add_paragraph("Детализируйте состав данных, роли и действия пользователя по каждому модулю:")
    _add_docx_table(
        document,
        ["Модуль системы", "Входные данные и роли", "Ожидаемый результат и ограничения"],
        [[module, "\n", "\n"] for module in p.modules],
    )

    document.add_heading("3. Бизнес-логика и нефункциональные требования", 2)
    document.add_paragraph(f"Раскройте реализацию правила: «{p.rule}».")
    for req in p.non_functional:
        document.add_paragraph(f"• {req}")
    _add_answer_lines(document, 2)

    document.add_heading("4. План приёмочного тестирования", 2)
    _add_docx_table(
        document,
        ["№ кейса", "Проверяемое условие", "Входные данные", "Ожидаемый результат"],
        [
            ["ТК-01", "Основной успешный сценарий", f"Корректные данные для «{p.key_feature}»", p.acceptance],
            ["ТК-02", f"Нарушение правила: {p.rule}", "\n", "\n"],
            ["ТК-03", "Граничный / ошибочный ввод", "\n", "\n"],
        ],
    )

    document.add_heading("Оглавление работы", 2)
    _add_toc_field(document.add_paragraph())
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def _build_word_2(variant: int | None) -> bytes:
    p = _profile(variant) if variant is not None else None
    document = Document()
    _style_docx(document)
    _docx_intro(
        document,
        2,
        variant,
        "Руководство пользователя",
        f"По проекту «{p.software_name}»" if p else "По вашему проекту из практической работы №1",
    )

    document.add_heading("Часть 1. Образец выполнения", 1)
    document.add_paragraph("Пример: руководство к системе записи в учебную библиотеку.")
    document.add_heading("Вход в систему и поиск книги", 2)
    document.add_paragraph(
        "1. Откройте приложение и введите логин/пароль.\n"
        "2. Перейдите в каталог, введите название или ISBN.\n"
        "3. Проверьте доступность экземпляра и нажмите «Забронировать»."
    )
    _add_docx_table(
        document,
        ["Схема алгоритма", "Аннотированный снимок экрана"],
        [[
            "Вставьте блок-схему операции «Поиск и бронь» (Начало -> Ввод -> Проверка наличия -> Бронь -> Конец).",
            "Вставьте скриншот интерфейса; выделите рамкой поле поиска, фильтр и кнопку подтверждения.",
        ]],
    )

    document.add_page_break()
    document.add_heading("Часть 2. Задание для самостоятельной работы", 1)
    if p is None:
        document.add_paragraph(
            "Подготовьте руководство для программного продукта из вашего ТЗ "
            "по практической работе №1. Используйте указанные там назначение, "
            "роли пользователей, модули и основной сценарий."
        )
        scenario_hint = "Опишите пошаговый сценарий, указанный в вашем ТЗ."
    else:
        document.add_paragraph(
            f"Подготовьте руководство пользователя для системы «{p.software_name}», "
            f"предназначенной для пользователей «{p.users}». Основная функция: {p.key_feature}."
        )
        scenario_hint = f"Дайте пошаговую инструкцию по операции «{p.key_feature}» ({p.workflow})."

    for heading, prompt in [
        ("1. Назначение программы и системные требования", "Укажите назначение, платформу и требования к рабочему месту."),
        ("2. Начало работы и авторизация", "Опишите запуск приложения, вход по ролям и главное окно."),
        ("3. Пошаговое выполнение основного сценария", scenario_hint),
    ]:
        document.add_heading(heading, 2)
        document.add_paragraph(prompt)
        _add_answer_lines(document, 2)

    document.add_heading("4. Роли пользователей и права доступа", 2)
    _add_docx_table(
        document,
        ["Роль в системе", "Доступные разделы", "Ограничения"],
        [["\n", "\n", "\n"], ["\n", "\n", "\n"]],
    )

    document.add_heading("5. Диагностика типичных ошибок", 2)
    _add_docx_table(
        document,
        ["Код / сообщение ошибки", "Причина возникновения", "Действия пользователя"],
        [["\n", "\n", "\n"], ["\n", "\n", "\n"]],
    )

    document.add_heading("6. Схема алгоритма и аннотированные скриншоты", 2)
    document.add_paragraph(
        "Вставьте блок-схему основного сценария (draw.io / Word SmartArt) и не менее двух "
        "подписанных снимков экрана с выносками ключевых элементов управления."
    )
    _add_answer_lines(document, 3)
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def _build_word_3(variant: int) -> bytes:
    p = _profile(variant)
    amount = 180_000 + variant * 14_500 + (variant % 4) * 7_500
    contractor_amount = amount + 25_000 + (variant % 5) * 6_500
    old_sla_hours = 2 + (variant % 4) * 2
    new_sla_hours = old_sla_hours + 4 + (variant % 3) * 2
    warranty_months = 6 + (variant % 3) * 6
    advance_percent = 20 + (variant % 4) * 10
    penalty_customer = f"{0.2 + (variant % 3) * 0.1:.1f}% в день (макс. 15%)"
    penalty_contractor = f"{0.05 + (variant % 2) * 0.05:.2f}% в день (макс. 5%)"

    document = Document()
    _style_docx(document)
    _docx_intro(
        document,
        3,
        variant,
        "Сравнение редакций договора и протокол разногласий",
        f"Заказчик: {p.client} · Продукт: «{p.software_name}»",
    )

    document.add_heading("Часть 1. Образец выполнения", 1)
    document.add_paragraph("Пример согласования спорного условия в договоре разработки ПО:")
    _add_docx_table(
        document,
        ["Условие", "Редакция заказчика", "Редакция исполнителя", "Компромисс в протоколе"],
        [[
            "Срок работ",
            "30 календарных дней",
            "40 календарных дней",
            "Фиксируется 35 календарных дней при условии передачи исходных данных в день старта.",
        ]],
    )

    document.add_page_break()
    document.add_heading("Часть 2. Задание для самостоятельной работы", 1)
    document.add_paragraph(
        f"Заказчик «{p.client}» и исполнитель согласовывают договор на разработку продукта "
        f"«{p.software_name}» ({p.product_area}) для пользователей «{p.users}». "
        f"Модель договора: {p.contract_model}. "
        f"Основные модули: {', '.join(p.modules)}."
    )
    document.add_paragraph(
        f"Обязательно учтите ключевую операцию «{p.key_feature}», бизнес-правило «{p.rule}» "
        f"и критерий приёмки: {p.acceptance}."
    )

    document.add_heading("Таблица сравнения редакций договора", 2)
    disputes = [
        [
            "1. Стоимость и схема оплаты",
            f"{amount:,} руб., аванс {advance_percent}%, остаток после финального акта".replace(",", " "),
            f"{contractor_amount:,} руб., {p.contract_model}".replace(",", " "),
        ],
        [
            f"2. {p.extra_dispute_topic}",
            p.extra_dispute_customer,
            p.extra_dispute_contractor,
        ],
        [
            "3. Гарантия, SLA и ответственность",
            f"Гарантия {warranty_months} мес., реакция {old_sla_hours} ч, неустойка {penalty_customer}",
            f"Гарантия {max(3, warranty_months - 3)} мес., реакция {new_sla_hours} ч, неустойка {penalty_contractor}",
        ],
        [
            "4. Приёмка ключевого функционала",
            f"Полное соответствие сценарию «{p.workflow}» и передача исходников до оплаты",
            f"Приёмка по критерию «{p.acceptance}»; передача прав после 100% оплаты",
        ],
    ]
    _add_docx_table(
        document,
        ["Пункт договора", "Редакция заказчика", "Редакция исполнителя"],
        disputes,
    )

    document.add_heading("Протокол разногласий (заполняется студентом)", 2)
    _add_docx_table(
        document,
        ["Пункт договора", "Согласованная редакция", "Обоснование компромисса / защита рисков"],
        [
            ["1. Стоимость и оплата", "\n\n", "\n\n"],
            [f"2. {p.extra_dispute_topic}", "\n\n", "\n\n"],
            ["3. Гарантия и SLA", "\n\n", "\n\n"],
            ["4. Приёмка и права", "\n\n", "\n\n"],
        ],
    )
    document.add_paragraph(
        "Сохраните файл Word. Сформулируйте юридически и технически взвешенный компромисс по всем 4 пунктам."
    )
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def _style_workbook(workbook: Workbook) -> None:
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"


def _add_xlsx_instructions(sheet, number: int, variant: int, title: str, instruction: str) -> None:
    sheet.title = "Инструкция"
    sheet.append([f"ПРАКТИЧЕСКОЕ ЗАНЯТИЕ №{number} · ВАРИАНТ {variant:02d}"])
    sheet.append([title])
    sheet.append(["Студент: __________________________", "Группа: __________________"])
    sheet.append([instruction])
    sheet.freeze_panes = "A4"
    sheet.column_dimensions["A"].width = 42
    sheet.column_dimensions["B"].width = 40
    sheet.row_dimensions[1].height = 30
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(bold=True, color=WHITE, size=14)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.font = Font(color=TEXT, size=11)
    sheet["A2"].font = Font(bold=True, color=NAVY, size=16)
    sheet["A4"].alignment = Alignment(wrap_text=True, vertical="top")
    sheet.row_dimensions[4].height = max(100, min(260, 34 + len(instruction) * 0.34))


def _add_table_sheet(workbook: Workbook, name: str, title: str, headers: list[str], rows: list[list]):
    sheet = workbook.create_sheet(name)
    sheet.append([title])
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    sheet.freeze_panes = "A3"
    sheet["A1"].font = Font(bold=True, color=NAVY, size=13)
    sheet.row_dimensions[1].height = 24
    for cell in sheet[2]:
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(bold=True, color=WHITE)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for row in sheet.iter_rows(min_row=3):
        for cell in row:
            cell.border = Border(bottom=THIN_BLUE)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    return sheet


def _add_example_sheet(workbook: Workbook, number: int, title: str, headings: list[str], rows: list[list]):
    sheet = workbook.create_sheet("Пример")
    sheet.append([f"ЗАНЯТИЕ №{number} · ПРИМЕР"])
    sheet.append([title])
    sheet.append(headings)
    for row in rows:
        sheet.append(row)
    sheet.freeze_panes = "A4"
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(bold=True, color=WHITE, size=14)
    for cell in sheet[3]:
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.font = Font(bold=True, color=WHITE)
    for column in range(1, len(headings) + 1):
        sheet.column_dimensions[get_column_letter(column)].width = 24
    for row in sheet.iter_rows(min_row=4):
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    return sheet


def _build_xlsx_5(variant: int) -> bytes:
    p = _profile(variant)
    roles = list(p.budget_roles)
    estimated_cost = sum(hours * hourly_rate for _, _, hours, hourly_rate in roles)
    total_with_overhead = estimated_cost * (1 + p.overhead_rate)
    # Часть вариантов имеет плотный лимит (нужно оценивать, какие доп. опции помещаются), часть — с запасом
    margin_factor = 1.04 if variant % 3 == 0 else (1.12 if variant % 3 == 1 else 0.98)
    budget_limit = round(total_with_overhead * margin_factor / 1000) * 1000

    wb = Workbook()
    _style_workbook(wb)
    _add_xlsx_instructions(
        wb.active,
        5,
        variant,
        f"Расчёт бюджета проекта «{p.software_name}»",
        f"Заказчик: {p.client}. Проект: {p.product_area}. "
        "На листе «Мой вариант» проведите экономический расчёт:\n"
        "1. Проверьте расчёт базовых этапов и накладных расходов (строки 3–8).\n"
        "2. В ячейке E11 напишите формулу резерва/перерасхода (=E10-E8), в E12 — формулу "
        "статуса через IF (=IF(E8<=E10;\"В рамках лимита\";\"Превышение\")).\n"
        "3. В блоке дополнительных модулей (строки 15–16) рассчитайте стоимость опций и выберите, "
        "какие опции укладываются в остаток бюджета.",
    )
    _add_example_sheet(
        wb,
        5,
        "Пример расчёта проекта «Сайт кафе»",
        ["Роль", "Часы", "Цена часа", "Стоимость"],
        [
            ["Аналитик", 10, 1600, "=B4*C4"],
            ["Разработчик", 24, 1400, "=B5*C5"],
            ["Тестировщик", 12, 1200, "=B6*C6"],
            ["Итого", "=SUM(B4:B6)", "", "=SUM(D4:D6)"],
            ["Накладные расходы", 0.15, "", "=D7*B8"],
            ["Общий бюджет", "", "", "=D7+D8"],
        ],
    )
    sheet = _add_table_sheet(
        wb,
        "Мой вариант",
        f"Вариант {variant:02d}: «{p.software_name}» · {p.client}",
        [
            "Роль",
            "Результат работ",
            "Трудозатраты, ч",
            "Цена нормо-часа, руб.",
            "Стоимость, руб.",
        ],
        [[role, deliverable, hours, hourly_rate, None] for role, deliverable, hours, hourly_rate in roles],
    )
    total_row = 3 + len(roles)  # row 6
    sheet.cell(total_row, 1, "Итого (базовые этапы)")
    sheet.cell(total_row, 3, f"=SUM(C3:C{total_row - 1})")
    sheet.cell(total_row, 5, f"=SUM(E3:E{total_row - 1})")
    sheet.cell(total_row + 1, 1, p.overhead_label)
    sheet.cell(total_row + 1, 2, p.overhead_rate)
    sheet.cell(total_row + 1, 5, f"=E{total_row}*B{total_row + 1}")
    sheet.cell(total_row + 2, 1, "ИТОГОВЫЙ БЮДЖЕТ")
    sheet.cell(total_row + 2, 5, f"=E{total_row}+E{total_row + 1}")
    for row in range(3, total_row):
        sheet.cell(row, 5, f"=C{row}*D{row}")

    # Блок лимита и самостоятельного анализа опций
    sheet.cell(10, 1, "Лимит бюджета заказчика")
    sheet.cell(10, 2, f"Платформа: {p.platform}")
    sheet.cell(10, 5, budget_limit)

    sheet.cell(11, 1, "Остаток / перерасход бюджета")
    sheet.cell(11, 2, "Задайте формулу: Лимит (E10) - Итоговый бюджет (E8)")
    sheet.cell(11, 5, "")

    sheet.cell(12, 1, "Статус бюджета")
    sheet.cell(12, 2, "Задайте формулу через ЕСЛИ / IF по ячейке E11")
    sheet.cell(12, 5, "")

    sheet.cell(14, 1, "Дополнительные модули (задание)")
    sheet.cell(14, 2, "Описание опции")
    sheet.cell(14, 3, "Часы")
    sheet.cell(14, 4, "Ставка, руб.")
    sheet.cell(14, 5, "Стоимость (формула)")
    for col in range(1, 6):
        sheet.cell(14, col).fill = PatternFill("solid", fgColor=TEAL)
        sheet.cell(14, col).font = Font(bold=True, color=WHITE)

    for offset, (addon_name, addon_hours, addon_rate) in enumerate(p.optional_addons, start=15):
        sheet.cell(offset, 1, f"Опция {offset - 14}")
        sheet.cell(offset, 2, addon_name)
        sheet.cell(offset, 3, addon_hours)
        sheet.cell(offset, 4, addon_rate)
        sheet.cell(offset, 5, "")

    sheet.cell(17, 1, "Бюджет с выбранными опциями")
    sheet.cell(17, 2, "Рассчитайте: базовый бюджет + сумма опций с учётом накладных")
    sheet.cell(17, 5, "")

    sheet.column_dimensions["A"].width = 30
    sheet.column_dimensions["B"].width = 56
    sheet.column_dimensions["C"].width = 18
    sheet.column_dimensions["D"].width = 24
    sheet.column_dimensions["E"].width = 24
    for row in range(3, 18):
        sheet.row_dimensions[row].height = 34
    for row in (3, 4, 5, 6, 7, 8, 10, 11, 15, 16, 17):
        sheet.cell(row, 4).number_format = '#,##0.00 "₽"'
        sheet.cell(row, 5).number_format = '#,##0.00 "₽"'
    sheet.cell(total_row + 1, 2).number_format = "0%"
    for col in range(1, 6):
        sheet.cell(8, col).fill = PatternFill("solid", fgColor=PALE)
        sheet.cell(8, col).font = Font(bold=True, color=NAVY)
    for row in (11, 12, 15, 16, 17):
        sheet.cell(row, 5).fill = PatternFill("solid", fgColor=AMBER)
    return _save_workbook(wb)


def _raw_logs(variant: int) -> list[list]:
    p = _profile(variant)
    systems = list(p.modules) + ["Авторизация"]
    severities = ["INFO", "WARNING", "ERROR", "CRITICAL"]
    messages = list(p.log_events)
    row_count = 19 + (variant - 1) % 7
    duplicate_index = 4 + (variant - 1) % 7
    second_duplicate = 11 + (variant * 2) % 6 if variant % 2 == 0 else -1
    slash_date_index = 2 + variant % (row_count - 2)
    dot_date_index = 1 + (variant * 3) % (row_count - 2)
    if dot_date_index == slash_date_index:
        dot_date_index = (slash_date_index % row_count) + 1

    rows = []
    for index in range(1, row_count + 1):
        event = (index + variant) % 4
        if index == duplicate_index:
            identifier = index - 1
        elif index == second_duplicate:
            identifier = index - 2
        else:
            identifier = index

        level = severities[(index + variant) % len(severities)]
        if index % 5 == 0:
            level = " CRITICAL "
        elif (index + variant) % 7 == 0:
            level = " critical"
        elif (index + variant) % 6 == 0:
            level = "Error "

        day = 1 + (index + variant * 2) % 27
        hour = 8 + (index + variant) % 12
        minute = (index * 7 + variant * 3) % 60
        if index == slash_date_index:
            timestamp = f"2026/{p.log_month:02d}/{day:02d} {hour:02d}:{minute:02d}"
        elif index == dot_date_index:
            timestamp = f"{day:02d}.{p.log_month:02d}.2026 {hour:02d}:{minute:02d}"
        else:
            timestamp = f"2026-{p.log_month:02d}-{day:02d} {hour:02d}:{minute:02d}"

        log_id = f"LOG-{variant:02d}-{identifier:03d}"
        if (index + variant) % 3 == 0:
            log_id = f" {log_id}  "
        message = messages[(index + event) % len(messages)]
        if (index + variant) % 2 == 0:
            message = f"  {message} "
        rows.append([
            log_id,
            timestamp,
            f" {level} ",
            systems[(index + variant) % len(systems)],
            message,
        ])
    return rows


def _build_xlsx_6(variant: int) -> bytes:
    p = _profile(variant)
    raw_rows = _raw_logs(variant)
    row_count = len(raw_rows)
    duplicate_index = 4 + (variant - 1) % 7
    wb = Workbook()
    _style_workbook(wb)
    _add_xlsx_instructions(
        wb.active,
        6,
        variant,
        f"Очистка журнала ошибок «{p.software_name}»",
        f"Система: «{p.software_name}» ({p.client}). На листе «Сырые данные» размещена выгрузка "
        f"из {row_count} записей за {p.log_month:02d}.2026.\n"
        "Перенесите данные на лист «Мой вариант» (или импортируйте CSV), очистите лишние пробелы "
        "функцией TRIM/СЖПРОБЕЛЫ, приведите уровень события к верхнему регистру (UPPER/ПРОПИСН), "
        f"удалите дубликат(ы) ID (включая запись №{duplicate_index}), унифицируйте даты в единый формат "
        "ДД.ММ.ГГГГ ЧЧ:ММ и проверьте автоматическую подсветку строк CRITICAL.",
    )
    _add_example_sheet(
        wb,
        6,
        "Пример очистки записи лога",
        ["ID", "Дата и время", "Уровень", "Модуль", "Сообщение"],
        [
            [" LOG-01-004  ", "2026/03/04 10:15", " critical ", p.modules[0], f"  {p.log_events[0]} "],
            ["LOG-01-004", "04.03.2026 10:15", "CRITICAL", p.modules[0], p.log_events[0]],
        ],
    )
    sheet = _add_table_sheet(
        wb,
        "Сырые данные",
        f"Вариант {variant:02d} · выгрузка «{p.software_name}»",
        ["ID", "Временная метка", "Уровень", "Модуль", "Сообщение"],
        raw_rows,
    )
    for col, width in {"A": 20, "B": 24, "C": 18, "D": 26, "E": 38}.items():
        sheet.column_dimensions[col].width = width
    for row in range(3, sheet.max_row + 1):
        sheet.row_dimensions[row].height = 30

    result = _add_table_sheet(
        wb,
        "Мой вариант",
        f"Вариант {variant:02d} · очищенный журнал «{p.software_name}»",
        ["ID", "Дата и время", "Уровень", "Модуль", "Сообщение"],
        [[None, None, None, None, None] for _ in range(row_count)],
    )
    for col, width in {"A": 20, "B": 24, "C": 18, "D": 26, "E": 38, "G": 28, "H": 16}.items():
        result.column_dimensions[col].width = width
    for row in range(3, result.max_row + 1):
        result.row_dimensions[row].height = 30

    last_data_row = 2 + row_count
    result.conditional_formatting.add(
        f"A3:E{last_data_row}",
        FormulaRule(
            formula=['$C3="CRITICAL"'],
            fill=PatternFill("solid", fgColor=RED),
            font=Font(color=RED_TEXT, bold=True),
        ),
    )
    result["G2"] = "Контрольная метрика"
    result["H2"] = "Значение"
    for cell in (result["G2"], result["H2"]):
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.font = Font(bold=True, color=WHITE)
    metrics = [
        ("Исходных строк", f"=COUNTA('Сырые данные'!A3:A{last_data_row})"),
        ("Строк после очистки", f"=COUNTA(A3:A{last_data_row})"),
        ("Событий CRITICAL", f'=COUNTIF(C3:C{last_data_row},"CRITICAL")'),
        ("Событий ERROR", f'=COUNTIF(C3:C{last_data_row},"ERROR")'),
    ]
    for idx, (label, formula) in enumerate(metrics, start=3):
        result.cell(idx, 7, label)
        result.cell(idx, 8, formula)
        result.cell(idx, 7).border = Border(bottom=THIN_BLUE)
        result.cell(idx, 8).border = Border(bottom=THIN_BLUE)
    return _save_workbook(wb)


def _gantt_phases(p: VariantProfile) -> list[tuple[str, int, str, int, str, str]]:
    v = p.variant
    m1, m2, m3, m4 = p.modules
    if p.gantt_pattern == 0:
        # Параллельное проектирование и разработка модулей
        return [
            (f"ТЗ и сценарий «{p.key_feature}»", 3 + v % 2, "Аналитик", 0, "—", "В работе"),
            (f"Проектирование БД и API ({m1})", 4 + v % 3, "Архитектор", 3 + v % 2, f"ТЗ и сценарий «{p.key_feature}»", "Запланировано"),
            (f"Прототип экрана ({m2})", 3 + v % 3, "UX-дизайнер", 3 + v % 2, f"ТЗ и сценарий «{p.key_feature}»", "Запланировано"),
            (f"Разработка: {m3}", 6 + v % 3, "Разработчик", 7 + v % 3, f"Проектирование БД и API ({m1})", "Не начато"),
            (f"Контроль правила: {p.rule[:34]}...", 4 + v % 2, "Тестировщик", 11 + v % 3, f"Разработка: {m3}", "Не начато"),
            (f"Интеграция: {m4}", 3 + v % 3, "Разработчик", 13 + v % 3, f"Прототип экрана ({m2})", "Не начато"),
            (f"Приёмка ({p.client})", 2 + v % 2, "DevOps / QA", 17 + v % 3, f"Интеграция: {m4}", "Веха"),
        ]
    if p.gantt_pattern == 1:
        # Ускоренный спринтовый поток с перекрывающимся тестированием
        return [
            (f"Анализ требований «{p.software_name}»", 2 + v % 3, "Бизнес-аналитик", 0, "—", "Выполнено"),
            (f"Архитектура: {m1} и {m2}", 4 + v % 2, "Архитектор", 2 + v % 3, f"Анализ требований «{p.software_name}»", "В работе"),
            (f"Реализация: {p.key_feature}", 5 + v % 4, "Разработчик", 6 + v % 3, f"Архитектура: {m1} и {m2}", "Запланировано"),
            (f"Модуль логики ({m3})", 4 + v % 3, "Backend-разработчик", 8 + v % 3, f"Архитектура: {m1} и {m2}", "Не начато"),
            (f"Модуль отчётности ({m4})", 3 + v % 3, "Frontend-разработчик", 11 + v % 3, f"Реализация: {p.key_feature}", "Не начато"),
            (f"Проверка: {p.acceptance[:32]}...", 4 + v % 2, "QA-инженер", 13 + v % 3, f"Модуль логики ({m3})", "Не начато"),
            ("Релиз и передача заказчику", 2 + v % 2, "Руководитель", 18 + v % 3, f"Проверка: {p.acceptance[:32]}...", "Веха"),
        ]
    # Классический каскадный график с миграцией и обучением
    return [
        (f"Обследование процессов ({p.client})", 3 + v % 3, "Аналитик", 0, "—", "В работе"),
        (f"Проектирование модулей {m1} / {m2}", 3 + v % 3, "Архитектор", 3 + v % 3, f"Обследование процессов ({p.client})", "Запланировано"),
        (f"Разработка ядра: {p.key_feature}", 6 + v % 3, "Разработчик", 6 + v % 4, f"Проектирование модулей {m1} / {m2}", "Не начато"),
        (f"Правило и защита ({m3})", 4 + v % 3, "Разработчик ИБ", 10 + v % 3, f"Разработка ядра: {p.key_feature}", "Не начато"),
        (f"Уведомления и экспорт ({m4})", 3 + v % 2, "Разработчик", 12 + v % 3, f"Разработка ядра: {p.key_feature}", "Не начато"),
        (f"Приёмочные тесты ({p.users})", 4 + v % 2, "QA-инженер", 15 + v % 3, f"Правило и защита ({m3})", "Не начато"),
        ("Внедрение и обучение", 2 + v % 2, "DevOps / Тренер", 19 + v % 3, f"Приёмочные тесты ({p.users})", "Веха"),
    ]


def _build_xlsx_7(variant: int) -> bytes:
    p = _profile(variant)
    start = date(2026, p.log_month, 2 + (variant % 8))
    phases = _gantt_phases(p)

    wb = Workbook()
    _style_workbook(wb)
    _add_xlsx_instructions(
        wb.active,
        7,
        variant,
        f"Диаграмма Ганта проекта «{p.software_name}»",
        f"Заказчик: {p.client}. Сценарий: «{p.workflow}». Критерий готовности: {p.acceptance}.\n"
        "На листе «Мой вариант» представлен календарный план из 7 этапов с параллельными задачами.\n"
        "1. Проверьте формулы окончания (=Начало+Длительность-1) и скорректируйте даты зависимых "
        "этапов так, чтобы ни одна зависимость не начиналась раньше предшественника.\n"
        "2. Продлите условное форматирование полос на весь календарь (H4:AG10) и выделите критическую веху.",
    )
    _add_example_sheet(
        wb,
        7,
        "Пример плана работ",
        ["Этап", "Начало", "Длительность, дн.", "Окончание"],
        [
            ["Требования", date(2026, 3, 2), 3, "=B4+C4-1"],
            ["Проектирование", date(2026, 3, 5), 4, "=B5+C5-1"],
        ],
    )
    example = wb["Пример"]
    for coord in ("B4", "D4", "B5", "D5"):
        example[coord].number_format = "dd.mm.yyyy"

    sheet = wb.create_sheet("Мой вариант")
    sheet.append([f"Вариант {variant:02d} · проект «{p.software_name}» ({p.client})"])
    sheet["A1"].font = Font(bold=True, color=NAVY, size=13)
    horizon_days = 26
    for day in range(horizon_days):
        col = 8 + day
        sheet.cell(3, col, start + timedelta(days=day))
        sheet.cell(3, col).number_format = "dd.mm"
        sheet.cell(3, col).alignment = Alignment(horizontal="center", vertical="center")
        sheet.cell(2, col, "План")
        sheet.cell(2, col).fill = PatternFill("solid", fgColor=NAVY)
        sheet.cell(2, col).font = Font(bold=True, color=WHITE)

    headers = ["Этап", "Ответственный", "Начало", "Длительность, дн.", "Окончание", "Предшественник", "Статус"]
    for column, header in enumerate(headers, 1):
        sheet.cell(2, column, header)
        sheet.cell(2, column).fill = PatternFill("solid", fgColor=NAVY)
        sheet.cell(2, column).font = Font(bold=True, color=WHITE)

    for row_index, (phase, duration, owner, offset, predecessor, status) in enumerate(phases, 4):
        sheet.row_dimensions[row_index].height = 38
        sheet.cell(row_index, 1, phase)
        sheet.cell(row_index, 2, owner)
        sheet.cell(row_index, 3, start + timedelta(days=offset))
        sheet.cell(row_index, 4, duration)
        sheet.cell(row_index, 5, f"=C{row_index}+D{row_index}-1")
        sheet.cell(row_index, 6, predecessor)
        sheet.cell(row_index, 7, status)
        sheet.cell(row_index, 3).number_format = "dd.mm.yyyy"
        sheet.cell(row_index, 5).number_format = "dd.mm.yyyy"
        for col in range(1, 8):
            sheet.cell(row_index, col).border = Border(bottom=THIN_BLUE)
            sheet.cell(row_index, col).alignment = Alignment(vertical="center", wrap_text=True)

    sheet["A3"] = "Календарь"
    last_col_letter = get_column_letter(7 + horizon_days)
    sheet.conditional_formatting.add(
        f"H4:{last_col_letter}10",
        FormulaRule(
            formula=["AND(H$3>=$C4,H$3<=$E4)"],
            fill=PatternFill("solid", fgColor=TEAL),
        ),
    )
    sheet.freeze_panes = "H4"
    for col, width in {
        "A": 34, "B": 20, "C": 14, "D": 16, "E": 14, "F": 32, "G": 15,
    }.items():
        sheet.column_dimensions[col].width = width
    for column in range(8, 8 + horizon_days):
        sheet.column_dimensions[get_column_letter(column)].width = 8
    return _save_workbook(wb)


def _bug_data(variant: int) -> list[list]:
    p = _profile(variant)
    statuses_pool = ["Закрыта", "Закрыта", "В работе", "Закрыта", "Открыта", "На проверке"]
    priorities = ["Низкий", "Средний", "Высокий", "Критический"]
    sprint_base = (variant % 3) + 1
    sprints = [f"Спринт {sprint_base + idx}" for idx in range(4)]
    devs = p.team_developers
    templates = p.bug_templates
    modules = p.modules

    rows = []
    for index in range(1, 31):
        mod = modules[(index + variant) % len(modules)]
        tpl = templates[(index * 5 + variant) % len(templates)]
        description = tpl.format(mod=mod)
        priority = priorities[(index * 3 + variant) % len(priorities)]
        status = statuses_pool[(index * 2 + variant) % len(statuses_pool)]
        opened = date(2026, p.log_month, 1) + timedelta(days=(index * 2 + variant * 3) % 48)
        if status == "Закрыта":
            base_days = {"Критический": 1, "Высокий": 3, "Средний": 5, "Низкий": 7}[priority]
            fix_days = base_days + (index + variant) % 5
        else:
            fix_days = None
        developer = devs[(index + variant + index // 5) % len(devs)]
        rows.append([
            f"BUG-{variant:02d}-{index:03d}",
            description,
            developer,
            priority,
            sprints[(index + variant) % len(sprints)],
            status,
            opened,
            fix_days,
        ])
    return rows


def _build_xlsx_8(variant: int) -> bytes:
    p = _profile(variant)
    priorities = ["Низкий", "Средний", "Высокий", "Критический"]
    focus_priority = priorities[(variant - 1) % len(priorities)]
    sprint_base = (variant % 3) + 1
    focus_sprint = sprint_base + (variant - 1) % 4
    wb = Workbook()
    _style_workbook(wb)
    _add_xlsx_instructions(
        wb.active,
        8,
        variant,
        f"Анализ баг-трекера «{p.software_name}»",
        f"Продукт: «{p.software_name}» ({p.client}). Команда: {', '.join(p.team_developers)}.\n"
        "На листе «Данные» приведена выгрузка 30 дефектов по модулям проекта.\n"
        "1. Постройте сводную таблицу (PivotTable): строки — Разработчик, фильтры — Статус и Приоритет, "
        "значения — Количество ID и Среднее по «Дней до закрытия».\n"
        f"2. Отдельно отфильтруйте приоритет «{focus_priority}» в «Спринт {focus_sprint}» и "
        f"сформулируйте аналитический вывод по стабильности модулей ({', '.join(p.modules)}) и правилу: {p.rule}.",
    )
    _add_example_sheet(
        wb,
        8,
        "Пример анализа задач",
        ["Разработчик", "Закрыто задач", "Среднее исправление, дней"],
        [
            [p.team_developers[0], 7, 4.2],
            [p.team_developers[1], 9, 3.6],
            [p.team_developers[2], 6, 2.8],
        ],
    )
    data = _add_table_sheet(
        wb,
        "Данные",
        f"Вариант {variant:02d} · баг-трекер «{p.software_name}»",
        ["ID", "Описание", "Разработчик", "Приоритет", "Спринт", "Статус", "Дата открытия", "Дней до закрытия"],
        _bug_data(variant),
    )
    for column, width in {
        "A": 17, "B": 56, "C": 16, "D": 16, "E": 14, "F": 16, "G": 16, "H": 19,
    }.items():
        data.column_dimensions[column].width = width
    for row in range(3, data.max_row + 1):
        data.cell(row, 7).number_format = "dd.mm.yyyy"
        data.row_dimensions[row].height = 30
    table = Table(displayName=f"BugTrackerV{variant:02d}", ref=f"A2:H{data.max_row}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    data.add_table(table)
    return _save_workbook(wb)


def _build_xlsx_9(variant: int) -> bytes:
    p = _profile(variant)
    capacities, rates = p.solver_profile
    m1, m2, m3, m4 = p.modules
    v = variant
    tasks = [
        (f"Сценарий: {p.workflow[:36]}...", 16 + v % 7, "Junior"),
        (f"Модуль «{m1}» и «{m2}»", 28 + (v * 2) % 11, "Junior"),
        (f"Логика правила ({m3})", 24 + v % 9, "Middle"),
        (f"Интеграция и отчёты ({m4})", 18 + (v * 3) % 8, "Middle"),
        (f"Надёжность и защита ({p.platform[:22]})", 14 + v % 6, "Senior"),
        (f"Приёмка критерия: {p.acceptance[:32]}...", 16 + (v * 2) % 7, "Senior"),
    ]
    wb = Workbook()
    _style_workbook(wb)
    _add_xlsx_instructions(
        wb.active,
        9,
        variant,
        f"Оптимизация ресурсов «{p.software_name}»",
        f"Проект: «{p.software_name}» ({p.client}). Необходимо распределить 6 задач между "
        "специалистами Junior, Middle и Senior с минимальными затратами.\n"
        "Используйте надстройку Excel «Поиск решения» (Solver):\n"
        "• Целевая ячейка: H9 — минимум.\n"
        "• Изменяемые ячейки: D3:F8 (красные ячейки оставьте 0 — квалификация ниже допустимой).\n"
        "• Ограничения: G3:G8 = B3:B8; D9:F9 <= D10:F10; D3:F8 >= 0 (при желании целые).",
    )
    _add_example_sheet(
        wb,
        9,
        "Пример распределения задач",
        ["Задача", "Часы", "Junior, ч", "Middle, ч", "Senior, ч", "Стоимость"],
        [
            ["Макет", 8, 8, 0, 0, "=C4*900+D4*1500+E4*2200"],
            ["Ревью", 6, 0, 2, 4, "=C5*900+D5*1500+E5*2200"],
            ["Итого", "=SUM(B4:B5)", "=SUM(C4:C5)", "=SUM(D4:D5)", "=SUM(E4:E5)", "=SUM(F4:F5)"],
        ],
    )
    example = wb["Пример"]
    for cell in example[3]:
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.font = Font(bold=True, color=WHITE)

    capacity = _add_table_sheet(
        wb,
        "Ресурсы",
        f"Вариант {variant:02d} · ресурсы «{p.software_name}»",
        ["Квалификация", "Доступно часов", "Стоимость часа, руб."],
        [
            ["Junior", capacities[0], rates[0]],
            ["Middle", capacities[1], rates[1]],
            ["Senior", capacities[2], rates[2]],
        ],
    )
    capacity.column_dimensions["A"].width = 24
    capacity.column_dimensions["B"].width = 22
    capacity.column_dimensions["C"].width = 27
    for row in (3, 4, 5):
        capacity.cell(row, 3).number_format = '#,##0 "₽"'

    sheet = _add_table_sheet(
        wb,
        "Мой вариант",
        f"Вариант {variant:02d} · «{p.software_name}» ({p.client})",
        ["Задача", "Трудоёмкость, ч", "Мин. квалификация", "Junior, ч", "Middle, ч", "Senior, ч", "Распределено", "Стоимость, руб."],
        [[name, hours, level, 0, 0, 0, None, None] for name, hours, level in tasks],
    )
    for row in range(3, 3 + len(tasks)):
        sheet.row_dimensions[row].height = 42
        sheet.cell(row, 7, f"=SUM(D{row}:F{row})")
        sheet.cell(row, 8, f"=D{row}*Ресурсы!$C$3+E{row}*Ресурсы!$C$4+F{row}*Ресурсы!$C$5")
        sheet.cell(row, 8).number_format = '#,##0 "₽"'
        minimum = sheet.cell(row, 3).value
        if minimum == "Middle":
            sheet.cell(row, 4).fill = PatternFill("solid", fgColor=RED)
        elif minimum == "Senior":
            sheet.cell(row, 4).fill = PatternFill("solid", fgColor=RED)
            sheet.cell(row, 5).fill = PatternFill("solid", fgColor=RED)

    total = 3 + len(tasks)  # row 9
    sheet.cell(total, 1, "ИТОГО")
    sheet.cell(total, 2, f"=SUM(B3:B{total - 1})")
    for col in range(4, 9):
        letter = get_column_letter(col)
        sheet.cell(total, col, f"=SUM({letter}3:{letter}{total - 1})")
    sheet.cell(total, 8).number_format = '#,##0 "₽"'
    for col in range(1, 9):
        sheet.cell(total, col).fill = PatternFill("solid", fgColor=PALE)
        sheet.cell(total, col).font = Font(bold=True, color=NAVY)

    sheet.append(["", "", "Максимум по квалификации:", "=Ресурсы!B3", "=Ресурсы!B4", "=Ресурсы!B5", "", ""])
    sheet["A12"] = "Solver: целевая ячейка H9 — минимум; изменяемые D3:F8."
    sheet["A13"] = "Ограничения: G3:G8 = B3:B8; D9:F9 <= D10:F10; переменные >= 0."
    sheet["A14"] = "Проверка ограничений:"
    sheet["B14"] = '=IF(AND(G3=B3,G4=B4,G5=B5,G6=B6,G7=B7,G8=B8,D9<=D10,E9<=E10,F9<=F10),"Условия выполнены","Требуется Поиск решения")'

    for col, width in {
        "A": 36, "B": 18, "C": 23, "D": 15, "E": 15, "F": 15, "G": 17, "H": 21,
    }.items():
        sheet.column_dimensions[col].width = width
    sheet.freeze_panes = "D3"
    return _save_workbook(wb)


def _save_workbook(workbook: Workbook) -> bytes:
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def get_variant_summary(practice_number: int, variant: int) -> dict[str, str]:
    p = _profile(variant)
    details_by_practice = {
        1: f"ТЗ для «{p.software_name}» ({p.client}) · модули: {', '.join(p.modules[:2])}…",
        3: f"Договор с {p.client} · спор: {p.extra_dispute_topic}",
        5: f"Бюджет «{p.software_name}» · {p.budget_roles[0][0]}, {p.budget_roles[1][0]} (накл. {p.overhead_rate:.0%})",
        6: f"Логи «{p.software_name}» за {p.log_month:02d}.2026 · {19 + (variant - 1) % 7} строк",
        7: f"Гант «{p.software_name}» · модель плана #{p.gantt_pattern + 1}, старт {p.log_month:02d}.2026",
        8: f"Баг-трекер «{p.software_name}» · команда: {', '.join(p.team_developers[:3])}…",
        9: f"Оптимизация «{p.software_name}» · лимит ч: {p.solver_profile[0][0]}/{p.solver_profile[0][1]}/{p.solver_profile[0][2]}",
    }
    return {
        "variant": f"{variant:02d}",
        "software": p.software_name,
        "domain": p.domain,
        "client": p.client,
        "summary": details_by_practice.get(practice_number, f"{p.software_name} · {p.product_area}"),
        "workflow": p.workflow,
    }


def get_all_variant_summaries(practice_number: int) -> list[dict[str, str]]:
    return [get_variant_summary(practice_number, profile.variant) for profile in VARIANT_PROFILES]


def build_practice_file(
    practice_number: int, variant: int | None
) -> tuple[str, bytes]:
    if practice_number not in PRACTICE_NUMBERS:
        raise ValueError("Для этого занятия шаблон не предусмотрен.")
    if variant is None and practice_number != 2:
        raise ValueError("Для этого занятия необходимо указать номер варианта.")
    if variant is not None:
        _profile(variant)
    if practice_number == 2:
        return ".docx", _build_word_2(variant)
    if variant is None:
        raise ValueError("Для этого занятия необходимо указать номер варианта.")
    if practice_number == 1:
        return ".docx", _build_word_1(variant)
    if practice_number == 3:
        return ".docx", _build_word_3(variant)
    builders = {
        5: _build_xlsx_5,
        6: _build_xlsx_6,
        7: _build_xlsx_7,
        8: _build_xlsx_8,
        9: _build_xlsx_9,
    }
    return ".xlsx", builders[practice_number](variant)


def build_practice_csv(variant: int) -> bytes:
    _profile(variant)
    output = StringIO(newline="")
    writer = csv.writer(output, delimiter=";")
    writer.writerow(["ID", "Временная метка", "Уровень", "Модуль", "Сообщение"])
    writer.writerows(_raw_logs(variant))
    return output.getvalue().encode("utf-8-sig")

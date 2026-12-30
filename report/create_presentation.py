# -*- coding: utf-8 -*-
# Скрипт для задания 3. Собираю презентацию по отчёту report.md

from pathlib import Path

import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "presentation.pptx"
CHART = ROOT / "_growth_chart.png"

# один шрифт на все слайды, как просили в задании
FONT = "Calibri"
NAVY = RGBColor(0x1B, 0x3A, 0x4B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x55, 0x55, 0x55)
ROW_ALT = RGBColor(0xE8, 0xF1, 0xF4)


def set_run_font(run, size, bold=False, color=DARK):
    # ставлю Calibri и для обычного текста, и для кириллицы
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
    if ea is None:
        ea = OxmlElement("a:ea")
        rpr.append(ea)
    ea.set("typeface", FONT)
    cs = rpr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}cs")
    if cs is None:
        cs = OxmlElement("a:cs")
        rpr.append(cs)
    cs.set("typeface", FONT)


def add_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_title_bar(slide, text):
    # сверху делаю тёмную полоску с названием слайда
    shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(1.15))
    shape.fill.solid()
    shape.fill.fore_color.rgb = NAVY
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = "  " + text
    set_run_font(run, 28, bold=True, color=WHITE)


def add_footer(slide, page, total=11):
    box = slide.shapes.add_textbox(Inches(0.5), Inches(7.15), Inches(12.3), Inches(0.3))
    p = box.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = f"Практическая работа  |  30.12.2026  |  {page}/{total}"
    set_run_font(run, 12, color=MUTED)


def add_bullets(slide, items, top=1.5, size=22):
    # на слайде не больше 6 строк, поэтому список короткий
    box = slide.shapes.add_textbox(Inches(0.7), Inches(top), Inches(12.0), Inches(5.3))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(12)
        p.level = 0
        run = p.add_run()
        run.text = "•  " + item
        set_run_font(run, size, color=DARK)


def set_cell(cell, text, bold=False, fill=None, color=DARK, size=14, center=False):
    cell.text = ""
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    set_run_font(run, size, bold=bold, color=color)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE


def make_chart():
    # диаграмма нужна по заданию: хотя бы одна таблица или график
    labels = ["Яндекс\nвыручка +16%", "VK\nвыручка +15%", "Сбер\nприбыль +17%"]
    values = [16, 15, 17]
    colors = ["#1F7A8C", "#FC3F1D", "#21A038"]
    fig, ax = plt.subplots(figsize=(10.2, 4.2), dpi=140)
    bars = ax.bar(labels, values, color=colors, width=0.55)
    ax.set_ylim(0, 22)
    ax.set_ylabel("Рост год к году, %", fontname=FONT, fontsize=12)
    ax.set_title("Динамика за 9 месяцев 2026 года", fontname=FONT, fontsize=14)
    for bar, val in zip(bars, values):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            val + 0.4,
            f"{val}%",
            ha="center",
            va="bottom",
            fontname=FONT,
            fontsize=12,
        )
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(CHART, bbox_inches="tight")
    plt.close(fig)


def build():
    make_chart()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # слайд 1: титульный
    s = prs.slides.add_slide(blank)
    add_bg(s, NAVY)
    box = s.shapes.add_textbox(Inches(0.9), Inches(2.0), Inches(11.5), Inches(3.4))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "Практическая работа: Яндекс, Сбер и VK"
    set_run_font(run, 34, bold=True, color=WHITE)
    p = tf.add_paragraph()
    run = p.add_run()
    run.text = "Сравнение трёх компаний по открытым данным"
    set_run_font(run, 22, color=RGBColor(0xC9, 0xE4, 0xEA))
    p = tf.add_paragraph()
    run = p.add_run()
    run.text = "Задание выполнил студент  ·  30 декабря 2026"
    set_run_font(run, 16, color=RGBColor(0xA8, 0xC5, 0xCC))

    # слайд 2: цель и метод
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Цель и метод")
    add_bullets(
        s,
        [
            "Цель: собрать проверяемые сведения о трёх компаниях.",
            "Тему я выбрал сам: Яндекс, Сбер и VK.",
            "Искал цифры на официальных страницах и в раскрытии отчётности.",
            "В таблицу ставил только то, что есть в источнике.",
            "Сравнивал итоги 2025 года и 9 месяцев 2026 года.",
        ],
    )
    add_footer(s, 2)

    # слайд 3: Яндекс
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Яндекс")
    add_bullets(
        s,
        [
            "Частная IT-компания, с 2004 года больше 90 сервисов.",
            "Основные направления: поиск, городские сервисы, Плюс.",
            "Выручка 2025: 1 441,1 млрд руб., рост 32%.",
            "Выручка за 9 мес. 2026: 1 169,6 млрд руб., рост 16%.",
            "Поиск: 110 млн MAU; Плюс: 51,9 млн подписчиков.",
            "Источник: yandex.ru/company/news, данные на 29.10.2026.",
        ],
    )
    add_footer(s, 3)

    # слайд 4: Сбер
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Сбер")
    add_bullets(
        s,
        [
            "Крупный банк, плюс свои цифровые сервисы и GigaChat.",
            "Чистая прибыль МСФО 2025: 1 705,9 млрд руб.",
            "ROE за 2025 год: 22,7%.",
            "Прибыль МСФО за 9 мес. 2026: 1 529,9 млрд руб., рост 17%.",
            "Розничные клиенты на конец 2025: 110,7 млн.",
            "Источники: релиз МСФО 2025 и Интерфакс от 28.10.2026.",
        ],
    )
    add_footer(s, 4)

    # слайд 5: VK
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "VK")
    add_bullets(
        s,
        [
            "Компания развивает ВКонтакте, Дзен, MAX, VK Видео и VK Tech.",
            "Выручка 2025: 160,0 млрд руб., рост 8%.",
            "Выручка за 9 мес. 2026: 128,0 млрд руб., рост 15%.",
            "EBITDA за 9 мес. 2026: 20,2 млрд руб., рост 30%.",
            "ВКонтакте в 3 кв. 2026: MAU 93,2 млн, DAU 64,2 млн.",
            "Источник: vk.company, релизы от 19.03.2026 и 28.10.2026.",
        ],
    )
    add_footer(s, 5)

    # слайд 6: диаграмма
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Динамика за 9 месяцев 2026")
    s.shapes.add_picture(str(CHART), Inches(1.4), Inches(1.45), Inches(10.5), Inches(4.5))
    note = s.shapes.add_textbox(Inches(0.7), Inches(6.15), Inches(12.0), Inches(0.8))
    p = note.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = "У Яндекса и VK смотрю рост выручки, у Сбера — рост чистой прибыли МСФО."
    set_run_font(run, 14, color=MUTED)
    add_footer(s, 6)

    # слайд 7: сравнительная таблица
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Сравнительная таблица")
    rows, cols = 5, 4
    table_shape = s.shapes.add_table(rows, cols, Inches(0.5), Inches(1.5), Inches(12.3), Inches(4.6))
    table = table_shape.table
    table.columns[0].width = Inches(3.1)
    table.columns[1].width = Inches(3.1)
    table.columns[2].width = Inches(3.1)
    table.columns[3].width = Inches(3.0)
    headers = ["Показатель", "Яндекс", "Сбер", "VK"]
    data = [
        ["Масштаб 2025", "Выручка 1 441 млрд руб.", "Прибыль МСФО 1 706 млрд руб.", "Выручка 160 млрд руб."],
        ["9 мес. 2026", "Выручка 1 170 млрд руб.", "Прибыль МСФО 1 530 млрд руб.", "Выручка 128 млрд руб."],
        ["Рост 9 мес. 2026", "+16% выручка", "+17% чистая прибыль", "+15% выручка"],
        ["Аудитория", "Поиск 110 млн MAU", "110,7 млн розн. клиентов", "ВК 93,2 млн MAU"],
    ]
    for j, h in enumerate(headers):
        set_cell(table.cell(0, j), h, bold=True, fill=NAVY, color=WHITE, size=14, center=True)
    for i, row in enumerate(data, start=1):
        fill = ROW_ALT if i % 2 == 0 else WHITE
        for j, val in enumerate(row):
            set_cell(table.cell(i, j), val, bold=(j == 0), fill=fill, size=13, center=(j > 0))
    add_footer(s, 7)

    # слайд 8: как я сравнивал компании
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Как читать сравнение")
    add_bullets(
        s,
        [
            "Выручку Яндекса и VK можно сравнивать между собой.",
            "У Сбера важнее прибыль и операционный доход, это банк.",
            "Операционный доход Сбера за 9 мес. 2026: 3 489,6 млрд руб.",
            "Клиенты банка, MAU поиска и MAU соцсети — разные цифры.",
            "Поэтому я сравниваю рост и роль ИИ, а не только размер.",
        ],
    )
    add_footer(s, 8)

    # слайд 9: выводы
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Выводы")
    add_bullets(
        s,
        [
            "Все три компании выросли в 2026 году примерно на 15–17%.",
            "По выручке Яндекс крупнее VK.",
            "У VK EBITDA растёт быстрее выручки: +30% за 9 месяцев.",
            "У Сбера большая розничная база: 110,7 млн клиентов.",
            "ИИ уже есть в продуктах всех трёх компаний.",
        ],
    )
    add_footer(s, 9)

    # слайд 10: источники
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Источники")
    add_bullets(
        s,
        [
            "Яндекс о компании: https://ir.yandex.ru/about",
            "Яндекс, итоги 2025: https://yandex.ru/company/news/17-02-2026",
            "Яндекс, 3 кв. 2026: https://yandex.ru/company/news/29-10-2026-01",
            "Сбер, МСФО 2025: страница IFRS results FY Q4 2025 на sberbank.com",
            "Сбер, 9 мес. 2026: https://www.interfax.ru/business/1125404",
        ],
        size=18,
    )
    add_footer(s, 10)

    # слайд 11: остальные источники
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Источники и дата обращения")
    add_bullets(
        s,
        [
            "VK, итоги 2025: https://vk.company/ru/investors/info/12255/",
            "VK, 9 мес. 2026: https://vk.company/ru/investors/info/12477/",
            "Презентация Яндекса 3Q26: IR-презентация на yastatic.net",
            "Дата обращения ко всем источникам: 30 декабря 2026.",
            "Цифру без источника в отчёт я не включал.",
        ],
        size=18,
    )
    add_footer(s, 11)

    prs.save(OUT)
    print("Презентация сохранена:", OUT)
    print("Слайдов:", len(prs.slides))


if __name__ == "__main__":
    build()

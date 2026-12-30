# -*- coding: utf-8 -*-
"""Создание presentation.pptx по материалам report.md."""

from pathlib import Path

import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import nsmap
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "presentation.pptx"
CHART = ROOT / "_growth_chart.png"

FONT = "Calibri"
NAVY = RGBColor(0x1B, 0x3A, 0x4B)
TEAL = RGBColor(0x1F, 0x7A, 0x8C)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x55, 0x55, 0x55)
ROW_ALT = RGBColor(0xE8, 0xF1, 0xF4)


def set_run_font(run, size, bold=False, color=DARK):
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
    shape = slide.shapes.add_shape(
        1, Inches(0), Inches(0), Inches(13.333), Inches(1.15)
    )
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
    run.text = f"Яндекс · Сбер · VK  |  30.12.2026  |  {page}/{total}"
    set_run_font(run, 12, color=MUTED)


def add_bullets(slide, items, top=1.5, size=22):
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

    # 1. Title
    s = prs.slides.add_slide(blank)
    add_bg(s, NAVY)
    box = s.shapes.add_textbox(Inches(0.9), Inches(2.1), Inches(11.5), Inches(3.2))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "Три технологические компании России"
    set_run_font(run, 36, bold=True, color=WHITE)
    p = tf.add_paragraph()
    run = p.add_run()
    run.text = "Яндекс, Сбер и VK: профиль, ключевые цифры и сравнение"
    set_run_font(run, 22, color=RGBColor(0xC9, 0xE4, 0xEA))
    p = tf.add_paragraph()
    run = p.add_run()
    run.text = "Практическое задание OpenCode  ·  30 декабря 2026"
    set_run_font(run, 16, color=RGBColor(0xA8, 0xC5, 0xCC))

    # 2. Goal and method
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Цель и метод")
    add_bullets(
        s,
        [
            "Цель: собрать проверяемые сведения о трёх компаниях.",
            "Объекты: Яндекс, Сбер, VK — тема практики без списка преподавателя.",
            "Метод: открытый веб-поиск по официальным релизам и раскрытию.",
            "Формат: таблица с источником и датой данных, без выдуманных цифр.",
            "Период сравнения: итоги 2025 года и 9 месяцев 2026 года.",
        ],
    )
    add_footer(s, 2)

    # 3. Yandex
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Яндекс")
    add_bullets(
        s,
        [
            "Частная IT-компания, с 2004 года запущено более 90 сервисов.",
            "Направления: поиск и ИИ, городские сервисы, Плюс, B2B-тех.",
            "Выручка 2025: 1 441,1 млрд руб., рост 32% год к году.",
            "Выручка 9 мес. 2026: 1 169,6 млрд руб., рост 16%.",
            "Поиск: 110 млн MAU; Плюс: 51,9 млн подписчиков (3 кв. 2026).",
            "Источник: yandex.ru/company/news, данные на 29.10.2026.",
        ],
    )
    add_footer(s, 3)

    # 4. Sber
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Сбер")
    add_bullets(
        s,
        [
            "Крупнейший банк России, Центральной и Восточной Европы.",
            "Экосистема: СберБанк Онлайн, СберПрайм, GigaChat и прикладной ИИ.",
            "Чистая прибыль МСФО 2025: 1 705,9 млрд руб., ROE 22,7%.",
            "Чистая прибыль МСФО 9 мес. 2026: 1 529,9 млрд руб., рост 17%.",
            "Розничные клиенты на конец 2025: 110,7 млн; корпоративные: 3,5 млн.",
            "Источники: релиз МСФО 2025 и Интерфакс от 28.10.2026.",
        ],
    )
    add_footer(s, 4)

    # 5. VK
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "VK")
    add_bullets(
        s,
        [
            "Технологическая компания: ВКонтакте, Дзен, MAX, VK Видео, VK Tech.",
            "Выручка 2025: 160,0 млрд руб., рост 8%; EBITDA 22,6 млрд руб.",
            "Выручка 9 мес. 2026: 128,0 млрд руб., рост 15%.",
            "EBITDA 9 мес. 2026: 20,2 млрд руб., рост 30%, рентабельность 16%.",
            "ВКонтакте, 3 кв. 2026: MAU 93,2 млн, DAU 64,2 млн в России.",
            "Источник: vk.company, релизы от 19.03.2026 и 28.10.2026.",
        ],
    )
    add_footer(s, 5)

    # 6. Chart
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Динамика за 9 месяцев 2026")
    s.shapes.add_picture(str(CHART), Inches(1.4), Inches(1.45), Inches(10.5), Inches(4.5))
    note = s.shapes.add_textbox(Inches(0.7), Inches(6.15), Inches(12.0), Inches(0.8))
    p = note.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = "У Яндекса и VK сравнивается рост выручки, у Сбера — рост чистой прибыли МСФО."
    set_run_font(run, 14, color=MUTED)
    add_footer(s, 6)

    # 7. Comparison table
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

    # 8. Scale note
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Как читать сравнение")
    add_bullets(
        s,
        [
            "Выручка Яндекса и VK сопоставима как доход технологической группы.",
            "У Сбера основной масштаб отражает банковская прибыль и операционный доход.",
            "Операционный доход Сбера за 9 мес. 2026: 3 489,6 млрд руб.",
            "Аудиторные метрики разные: клиенты банка, MAU поиска и MAU соцсети.",
            "Поэтому в выводах сравниваются динамика и роль ИИ, а не «кто больше».",
        ],
    )
    add_footer(s, 8)

    # 9. Conclusions
    s = prs.slides.add_slide(blank)
    add_bg(s, WHITE)
    add_title_bar(s, "Выводы")
    add_bullets(
        s,
        [
            "Все три компании показали рост в 2026 году: около 15–17% за 9 месяцев.",
            "Яндекс остаётся самой крупной из двух технологических групп по выручке.",
            "VK быстрее наращивает EBITDA, чем выручку: +30% за 9 месяцев 2026.",
            "Сбер сочетает банковский масштаб с массовой розничной базой 110,7 млн.",
            "ИИ у всех трёх уже встроен в продукты: Алиса, GigaChat, рекомендации VK.",
        ],
    )
    add_footer(s, 9)

    # 10. Sources 1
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

    # 11. Sources 2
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
            "Если цифры не было в открытом источнике, она не включалась в отчёт.",
        ],
        size=18,
    )
    add_footer(s, 11)

    prs.save(OUT)
    print("saved", OUT, "slides", len(prs.slides))


if __name__ == "__main__":
    build()

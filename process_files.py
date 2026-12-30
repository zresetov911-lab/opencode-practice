# -*- coding: utf-8 -*-
# Скрипт для задания 2. Я обрабатываю фото, таблицы и PDF в папке practice.

import csv
import shutil
from collections import defaultdict
from pathlib import Path

from PIL import Image
import pdfplumber

# папка, где лежит этот файл
ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
TABLES = ROOT / "tables"
DOCS = ROOT / "docs"
ORIGINAL = DATA / "original"
RESIZED = DATA / "resized"

# из имени файла понимаю, какой это месяц
MONTH_BY_FILE = {
    "sales_2026-01.csv": "январь",
    "sales_2026-02.csv": "февраль",
    "sales_2026-03.csv": "март",
}

# саммари я писал сам после чтения статей, здесь они просто хранятся
SUMMARIES = {
    "ai_agent_work.txt": (
        "В статье рассказывается про open-source агента Goose: он умеет открывать файлы, "
        "править код и запускать команды. Автор показывает настройку модели и пример, где "
        "Goose пишет тесты и исправляет ошибки, но не все тесты в итоге проходят. Я понял так: "
        "агент помогает с рутиной, но результат всё равно нужно проверять руками."
    ),
    "ai_roi_business.txt": (
        "Автор пишет, что купить подписку на ИИ ещё не значит внедрить его в работу компании. "
        "Чтобы посчитать пользу, сначала нужно замерить время и ошибки до внедрения, а потом "
        "сравнить с результатом после. Если задача редкая или процесс сам по себе хаотичный, "
        "экономии может почти не быть."
    ),
    "language_models_architecture.txt": (
        "В статье коротко разбираются несколько архитектур нейросетей: трансформер, GAN, "
        "ResNet, капсульные сети, KAN и графовые сети. Для каждой схемы автор объясняет, "
        "из каких частей она состоит и зачем эти части нужны. Мне этот текст полезен как "
        "обзор, а не как готовая инструкция по обучению модели."
    ),
}


def process_photos():
    # создаю папки, если их ещё нет
    ORIGINAL.mkdir(parents=True, exist_ok=True)
    RESIZED.mkdir(parents=True, exist_ok=True)

    # если фото уже перенесены, повторно ничего не двигаю
    already_done = list(ORIGINAL.glob("photo_*.jpg"))
    if already_done:
        print("Фото уже обработаны, этот шаг пропускаю")
        return {"count": len(already_done), "skipped": True}

    # беру только картинки из data и сортирую по имени, как просили в задании
    sources = sorted(
        p for p in DATA.iterdir() if p.is_file() and p.suffix.lower() in {".jpg", ".jpeg", ".png"}
    )
    mapping = []
    for i, src in enumerate(sources, start=1):
        new_name = f"photo_{i:03d}.jpg"
        original_path = ORIGINAL / new_name
        # сначала переношу исходник под новым именем
        shutil.move(str(src), str(original_path))

        with Image.open(original_path) as im:
            im = im.convert("RGB")
            w, h = im.size
            # ширину делаю 1280, высоту считаю пропорционально
            if w != 1280:
                new_h = max(1, round(h * 1280 / w))
                im = im.resize((1280, new_h), Image.Resampling.LANCZOS)
            resized_path = RESIZED / new_name
            im.save(resized_path, format="JPEG", quality=90, optimize=True)
            mapping.append(
                {
                    "source": src.name,
                    "renamed": new_name,
                    "original_size": (w, h),
                    "resized_size": Image.open(resized_path).size,
                }
            )
    return {"count": len(mapping), "files": mapping, "skipped": False}


def process_tables():
    rows = []
    fieldnames = None
    monthly = defaultdict(float)  # сюда складываю доход по месяцам
    monthly_qty = defaultdict(int)  # сюда количество проданных штук

    for filename, month in MONTH_BY_FILE.items():
        path = TABLES / filename
        with path.open(encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            if fieldnames is None:
                # к исходным колонкам добавляю Месяц
                fieldnames = list(reader.fieldnames) + ["Месяц"]
            for row in reader:
                row["Месяц"] = month
                rows.append(row)
                monthly[month] += float(row["Сумма_руб"].replace(" ", "").replace(",", "."))
                monthly_qty[month] += int(row["Кол-во"])

    # сохраняю общую таблицу
    all_path = TABLES / "all_sales.csv"
    with all_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    # отдельно пишу итог по месяцам
    summary_path = TABLES / "summary.csv"
    order = ["январь", "февраль", "март"]
    with summary_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Месяц", "Кол-во_продаж", "Доход_руб"])
        total = 0.0
        total_qty = 0
        for month in order:
            writer.writerow([month, monthly_qty[month], f"{monthly[month]:.0f}"])
            total += monthly[month]
            total_qty += monthly_qty[month]
        writer.writerow(["итого", total_qty, f"{total:.0f}"])

    return {
        "rows": len(rows),
        "monthly": dict(monthly),
        "all_sales": str(all_path),
        "summary": str(summary_path),
    }


def extract_article_text(raw):
    # из PDF Хабра в текст попадает шапка и подвал сайта, их я отрезаю
    lines = raw.splitlines()
    start = 0
    for i, line in enumerate(lines):
        if (
            line.strip()
            in {
                "Goose: AI-агент в работе",
                "ROI от внедрения ИИ: как считать и чего",
                "Детальный разбор архитектуры современных",
            }
            or line.startswith("Goose:")
            or line.startswith("ROI от внедрения")
            or line.startswith("Детальный разбор")
        ):
            start = i
            break
    end = len(lines)
    for i, line in enumerate(lines):
        if line.startswith("Теги:") or line.startswith("ЕЖЕДНЕВНЫЙ ХАБР"):
            end = i
            break
    body = "\n".join(lines[start:end]).strip()
    return body


def process_docs():
    processed = []
    for pdf in sorted(DOCS.glob("*.pdf")):
        # читаю все страницы PDF и склеиваю текст
        with pdfplumber.open(pdf) as doc:
            raw = "\n".join((page.extract_text() or "") for page in doc.pages)
            pages = len(doc.pages)
        txt_name = pdf.with_suffix(".txt").name
        body = extract_article_text(raw)
        summary = SUMMARIES[txt_name]
        out = DOCS / txt_name
        # в конец файла дописываю саммари из трёх предложений
        content = (
            f"Источник: {pdf.name}\n"
            f"Извлечено страниц: {pages}\n\n"
            f"{body}\n\n"
            f"---\n"
            f"Саммари (3 предложения):\n"
            f"{summary}\n"
        )
        out.write_text(content, encoding="utf-8")
        processed.append(txt_name)
    return {"count": len(processed), "files": processed}


def main():
    photos = process_photos()
    tables = process_tables()
    docs = process_docs()

    # короткий отчёт, чтобы было видно, что обработалось
    print("Обработано фото:", photos["count"])
    if not photos.get("skipped"):
        for item in photos["files"]:
            print(
                f"  {item['source']} -> {item['renamed']} "
                f"{item['original_size']} -> {item['resized_size']}"
            )
    print("Строк в общей таблице:", tables["rows"])
    print("Доход по месяцам:", tables["monthly"])
    print("Сделаны текстовые файлы:", docs["files"])


if __name__ == "__main__":
    main()

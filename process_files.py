# -*- coding: utf-8 -*-
"""Пакетная обработка папки practice/: фото, CSV и PDF."""

from __future__ import annotations

import csv
import os
import shutil
from collections import defaultdict
from pathlib import Path

from PIL import Image
import pdfplumber

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
TABLES = ROOT / "tables"
DOCS = ROOT / "docs"
ORIGINAL = DATA / "original"
RESIZED = DATA / "resized"

MONTH_BY_FILE = {
    "sales_2026-01.csv": "январь",
    "sales_2026-02.csv": "февраль",
    "sales_2026-03.csv": "март",
}

SUMMARIES = {
    "ai_agent_work.txt": (
        "Статья описывает open-source AI-агента Goose, который управляет файлами, "
        "редактирует код и запускает команды по цепочке инструментов. Автор показывает "
        "настройку модели, расширений и сессии, а затем демонстрацию, где агент пишет "
        "pytest-тесты, ставит недостающие пакеты и исправляет ошибки. Вывод: Goose полезен "
        "для рутины разработки, но качество зависит от модели, а на практике встречаются "
        "сбои OpenRouter, лимиты запросов и задачи, на которых агент останавливается."
    ),
    "ai_roi_business.txt": (
        "Автор объясняет, что внедрение ИИ — это встраивание системы в ежедневные процессы "
        "компании, а не покупка подписки на чат. ROI предлагается считать от зафиксированной "
        "базы «до»: время на задачу, ошибки и затраты на лицензии, обучение и сопровождение. "
        "Статья показывает кейсы экономии времени и зоны, где эффект нулевой: редкие задачи, "
        "неописанный процесс, отсутствие обучения и подмена денежных метрик удобством."
    ),
    "language_models_architecture.txt": (
        "Статья разбирает архитектуры нейросетей: трансформер с вниманием, GAN из генератора "
        "и дискриминатора, ResNet с остаточными связями, капсульные сети, KAN и графовые сети. "
        "Для каждой схемы описаны ключевые блоки и то, какую проблему классических моделей "
        "она закрывает. Материал учебный: кроме объяснений даны отсылки к примерам реализации на Python."
    ),
}


def process_photos() -> dict:
    ORIGINAL.mkdir(parents=True, exist_ok=True)
    RESIZED.mkdir(parents=True, exist_ok=True)

    sources = sorted(
        p for p in DATA.iterdir() if p.is_file() and p.suffix.lower() in {".jpg", ".jpeg", ".png"}
    )
    mapping = []
    for i, src in enumerate(sources, start=1):
        new_name = f"photo_{i:03d}.jpg"
        original_path = ORIGINAL / new_name
        shutil.move(str(src), str(original_path))

        with Image.open(original_path) as im:
            im = im.convert("RGB")
            w, h = im.size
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
    return {"count": len(mapping), "files": mapping}


def process_tables() -> dict:
    rows = []
    fieldnames = None
    monthly = defaultdict(float)
    monthly_qty = defaultdict(int)

    for filename, month in MONTH_BY_FILE.items():
        path = TABLES / filename
        with path.open(encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            if fieldnames is None:
                fieldnames = list(reader.fieldnames) + ["Месяц"]
            for row in reader:
                row["Месяц"] = month
                rows.append(row)
                monthly[month] += float(row["Сумма_руб"].replace(" ", "").replace(",", "."))
                monthly_qty[month] += int(row["Кол-во"])

    all_path = TABLES / "all_sales.csv"
    with all_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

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


def extract_article_text(raw: str) -> str:
    """Оставляет текст статьи, отсекая шапку и подвал страницы Хабра."""
    lines = raw.splitlines()
    start = 0
    for i, line in enumerate(lines):
        if line.strip() in {
            "Goose: AI-агент в работе",
            "ROI от внедрения ИИ: как считать и чего",
            "Детальный разбор архитектуры современных",
        } or line.startswith("Goose:") or line.startswith("ROI от внедрения") or line.startswith(
            "Детальный разбор"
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


def process_docs() -> dict:
    processed = []
    for pdf in sorted(DOCS.glob("*.pdf")):
        with pdfplumber.open(pdf) as doc:
            raw = "\n".join((page.extract_text() or "") for page in doc.pages)
        txt_name = pdf.with_suffix(".txt").name
        body = extract_article_text(raw)
        summary = SUMMARIES[txt_name]
        out = DOCS / txt_name
        content = (
            f"Источник: {pdf.name}\n"
            f"Извлечено страниц: см. исходный PDF\n\n"
            f"{body}\n\n"
            f"---\n"
            f"Саммари (3 предложения):\n"
            f"{summary}\n"
        )
        out.write_text(content, encoding="utf-8")
        processed.append(txt_name)
    return {"count": len(processed), "files": processed}


def main() -> None:
    photos = process_photos()
    tables = process_tables()
    docs = process_docs()
    print("PHOTOS", photos["count"])
    for item in photos["files"]:
        print(
            f"  {item['source']} -> {item['renamed']} "
            f"{item['original_size']} -> {item['resized_size']}"
        )
    print("TABLE ROWS", tables["rows"])
    print("MONTHLY", tables["monthly"])
    print("DOCS", docs["files"])


if __name__ == "__main__":
    main()

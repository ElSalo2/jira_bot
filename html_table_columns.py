#!/usr/bin/env python3
"""
Достаёт из сохранённой HTML-страницы (или фрагмента с таблицей) столбцы
«Стрим», «Название», «Ссылка» и пишет CSV + Excel.

Как пользоваться:
  1. Откройте страницу с таблицей в браузере.
  2. Ctrl+S → «Веб-страница, полностью» или «только HTML» в папку проекта, например page.html
     (либо скопируйте HTML таблицы в файл.)
  3. Запуск:
     python html_table_columns.py page.html -o stream_export

  Если ссылки относительные, задайте базовый URL страницы:
     python html_table_columns.py page.html -o out --base-url "https://confluence.gloria-jeans.ru"

  Учитывается опечатка «Навание» вместо «Название» и повторная строка заголовков.
"""

from __future__ import annotations

import argparse
import csv
import os
import sys
from pathlib import Path
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from openpyxl import Workbook


REQUIRED_HEADERS = ("Стрим", "Название", "Ссылка")

# Нормализованные подписи заголовков (учитываем опечатки в исходной таблице).
HEADER_KEYS: dict[str, frozenset[str]] = {
    "Стрим": frozenset({"стрим"}),
    "Название": frozenset({"название", "навание"}),
    "Ссылка": frozenset({"ссылка"}),
}


def norm_label(s: str) -> str:
    return " ".join(s.split()).strip().casefold()


def cell_text(cell) -> str:
    return " ".join(cell.get_text(separator=" ", strip=True).split())


def link_from_cell(cell, base_url: str | None) -> str:
    a = cell.find("a", href=True)
    if not a:
        return cell_text(cell)
    href = (a.get("href") or "").strip()
    if not href:
        return cell_text(cell)
    if base_url and not href.lower().startswith(
        ("http://", "https://", "mailto:", "data:", "//")
    ):
        href = urljoin(base_url.rstrip("/") + "/", href)
    return href


def read_html(path: str) -> str:
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "utf-8", "cp1251"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def find_header_indices(tr) -> dict[str, int] | None:
    cells = tr.find_all(["th", "td"])
    if not cells:
        return None
    texts = [norm_label(cell_text(c)) for c in cells]
    idx: dict[str, int] = {}
    for canon, variants in HEADER_KEYS.items():
        j = next((i for i, t in enumerate(texts) if t in variants), None)
        if j is None:
            return None
        idx[canon] = j
    return idx


def row_looks_like_header_repeat(cells, col_idx: dict[str, int]) -> bool:
    if max(col_idx.values()) >= len(cells):
        return False
    s = norm_label(cell_text(cells[col_idx["Стрим"]]))
    n = norm_label(cell_text(cells[col_idx["Название"]]))
    l = norm_label(cell_text(cells[col_idx["Ссылка"]]))
    return s in HEADER_KEYS["Стрим"] and n in HEADER_KEYS["Название"] and l in HEADER_KEYS["Ссылка"]


def extract_rows(table, base_url: str | None) -> list[list[str]]:
    rows_el = table.find_all("tr")
    header_row_idx: int | None = None
    col_idx: dict[str, int] | None = None
    for i, tr in enumerate(rows_el[:20]):
        m = find_header_indices(tr)
        if m is not None:
            header_row_idx = i
            col_idx = m
            break
    if col_idx is None:
        return []

    out: list[list[str]] = [list(REQUIRED_HEADERS)]
    for tr in rows_el[header_row_idx + 1 :]:
        cells = tr.find_all(["td", "th"])
        if not cells:
            continue
        ix_s = col_idx["Стрим"]
        ix_n = col_idx["Название"]
        ix_l = col_idx["Ссылка"]
        if max(ix_s, ix_n, ix_l) >= len(cells):
            continue
        if row_looks_like_header_repeat(cells, col_idx):
            continue
        stream = cell_text(cells[ix_s])
        title = cell_text(cells[ix_n])
        link = link_from_cell(cells[ix_l], base_url)
        if not stream and not title and not link:
            continue
        out.append([stream, title, link])
    return out


def pick_table(soup: BeautifulSoup, table_index: int) -> tuple:
    matching: list = []
    for t in soup.find_all("table"):
        rows_el = t.find_all("tr")
        for tr in rows_el[:15]:
            if find_header_indices(tr) is not None:
                matching.append(t)
                break
    if not matching:
        return None, 0
    if table_index < 0 or table_index >= len(matching):
        raise SystemExit(
            f"Найдено таблиц с нужными заголовками: {len(matching)}, "
            f"запрошен индекс {table_index}."
        )
    return matching[table_index], len(matching)


def write_csv(path: str, rows: list[list[str]]) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(rows)


def write_xlsx(path: str, rows: list[list[str]]) -> None:
    wb = Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)


def output_paths(stem: str) -> tuple[str, str]:
    name = stem.strip()
    if not name:
        raise SystemExit("Задайте имя через -o.")
    low = name.lower()
    if low.endswith(".csv"):
        stem = name[:-4]
    elif low.endswith(".xlsx"):
        stem = os.path.splitext(name)[0]
    return f"{stem}.csv", f"{stem}.xlsx"


def ensure_parent(path: str) -> None:
    p = os.path.dirname(os.path.abspath(path))
    if p:
        os.makedirs(p, exist_ok=True)


def main() -> None:
    ap = argparse.ArgumentParser(
        description="HTML (сохранённая страница) → столбцы Стрим, Название, Ссылка → CSV и xlsx"
    )
    ap.add_argument(
        "html_file",
        help="Путь к сохранённому .html / .htm",
    )
    ap.add_argument(
        "-o",
        "--output",
        default="stream_export",
        help="Базовое имя: создаются .csv и .xlsx",
    )
    ap.add_argument(
        "--base-url",
        default=None,
        help="Базовый URL страницы для относительных ссылок (без хвоста страницы)",
    )
    ap.add_argument(
        "--table-index",
        type=int,
        default=0,
        help="Если подходящих таблиц несколько — номер (0 — первая)",
    )
    args = ap.parse_args()

    if not Path(args.html_file).is_file():
        raise SystemExit(f"Файл не найден: {args.html_file}")

    soup = BeautifulSoup(read_html(args.html_file), "html.parser")
    table, n_match = pick_table(soup, args.table_index)
    if table is None:
        raise SystemExit(
            "Не найдена таблица с заголовками «Стрим», «Название», «Ссылка» "
            "в первых строках. Сохраните страницу целиком или проверьте разметку."
        )
    rows = extract_rows(table, args.base_url)
    if len(rows) < 2:
        raise SystemExit(
            "Заголовки найдены, но нет ни одной строки данных (или все пустые)."
        )

    csv_path, xlsx_path = output_paths(args.output)
    ensure_parent(csv_path)
    write_csv(csv_path, rows)
    write_xlsx(xlsx_path, rows)
    print(
        f"Таблиц с такими заголовками: {n_match}. Взята #{args.table_index}.\n"
        f"Строк данных: {len(rows) - 1}\n"
        f"  CSV:   {os.path.abspath(csv_path)}\n"
        f"  Excel: {os.path.abspath(xlsx_path)}"
    )


if __name__ == "__main__":
    try:
        main()
    except BrokenPipeError:
        sys.exit(0)

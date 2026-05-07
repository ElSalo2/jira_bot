#!/usr/bin/env python3
"""
Скачивает страницу Confluence по REST API и сохраняет выбранную HTML-таблицу в CSV и Excel (.xlsx).

Переменные окружения (можно вместо аргументов; удобно хранить в файле .env рядом со скриптом):
  Скопируйте .env.example -> .env и заполните значения (файл .env в git не добавляйте).
  CONFLUENCE_BASE_URL — например https://your.atlassian.net/wiki или https://confluence.company.com
  CONFLUENCE_PAGE_ID  — числовой ID страницы
  CONFLUENCE_PAGE_URL — полная ссылка на страницу (из неё берутся base URL и pageId)
  CONFLUENCE_EMAIL    — email Atlassian (Cloud)
  CONFLUENCE_API_TOKEN — API token (Cloud)
  CONFLUENCE_USERNAME / CONFLUENCE_PASSWORD — для некоторых Data Center (basic)

Пример:
  set CONFLUENCE_BASE_URL=https://acme.atlassian.net/wiki
  set CONFLUENCE_PAGE_ID=123456
  set CONFLUENCE_EMAIL=you@company.com
  set CONFLUENCE_API_TOKEN=xxxx
  python confluence_table_to_csv.py -o table
  (создастся table.csv и table.xlsx)

  Data Center / Server (корпоративный Confluence, без /wiki в пути API):
  set CONFLUENCE_BASE_URL=https://confluence.company.com
  или одной ссылкой:
  python confluence_table_to_csv.py --page-url "https://..." -o confluence_table

  С .env (без --login):
  python confluence_table_to_csv.py -o page_130146712_table
"""

from __future__ import annotations

import argparse
import csv
import getpass
import os
import sys
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook


def load_env_file() -> None:
    try:
        from dotenv import load_dotenv
    except ImportError:
        return
    env_path = Path(__file__).resolve().parent / ".env"
    if env_path.is_file():
        load_dotenv(env_path)


def cell_text(cell) -> str:
    return " ".join(cell.get_text(separator=" ", strip=True).split())


def table_to_rows(table) -> list[list[str]]:
    rows: list[list[str]] = []
    for tr in table.find_all("tr"):
        cells = tr.find_all(["th", "td"])
        if not cells:
            continue
        rows.append([cell_text(c) for c in cells])
    return rows


def pick_table(soup: BeautifulSoup, index: int):
    tables = soup.find_all("table")
    if not tables:
        return None
    if index < 0 or index >= len(tables):
        raise SystemExit(
            f"На странице найдено таблиц: {len(tables)}, запрошен индекс {index}."
        )
    return tables[index]


def fetch_storage_html(
    session: requests.Session,
    base_url: str,
    page_id: str,
) -> str:
    url = f"{base_url.rstrip('/')}/rest/api/content/{page_id}"
    try:
        r = session.get(
            url,
            params={"expand": "body.storage"},
            timeout=60,
        )
    except (requests.ConnectionError, requests.Timeout) as e:
        raise SystemExit(
            "Не удалось подключиться к Confluence. Подключите VPN / корпоративную сеть "
            f"и проверьте адрес в CONFLUENCE_PAGE_URL или CONFLUENCE_BASE_URL.\n{e}"
        ) from e
    try:
        r.raise_for_status()
    except requests.HTTPError as e:
        detail = ""
        try:
            detail = r.json().get("message", r.text[:500])
        except Exception:
            detail = r.text[:500]
        raise SystemExit(f"Confluence API: {e} — {detail}") from e
    data: dict[str, Any] = r.json()
    try:
        return data["body"]["storage"]["value"]
    except KeyError as e:
        raise SystemExit(f"Неожиданный ответ API (нет body.storage): {data!r}") from e


def write_csv(path: str, rows: list[list[str]]) -> None:
    if not rows:
        raise SystemExit("Таблица пуста — нечего записывать.")
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerows(rows)


def write_xlsx(path: str, rows: list[list[str]]) -> None:
    if not rows:
        raise SystemExit("Таблица пуста — нечего записывать.")
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    wb.save(path)


def resolve_output_paths(output: str) -> tuple[str, str]:
    """По аргументу -o получаем пути к .csv и .xlsx (одно и то же имя без расширения)."""
    name = output.strip()
    if not name:
        raise SystemExit("Параметр --output не может быть пустым.")
    lower = name.lower()
    if lower.endswith(".csv"):
        stem = name[:-4]
    elif lower.endswith(".xlsx") or lower.endswith(".xls"):
        stem = os.path.splitext(name)[0]
    else:
        stem = name
    return f"{stem}.csv", f"{stem}.xlsx"


def ensure_parent_dir(path: str) -> None:
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)


def parse_page_url(page_url: str) -> tuple[str, str]:
    """
    Из URL страницы получаем базовый origin и ID.
    Поддержка: ...?pageId=130146712 и .../pages/130146712/Заголовок
    """
    u = page_url.strip()
    parsed = urlparse(u)
    if not parsed.scheme or not parsed.netloc:
        raise SystemExit(
            "Некорректный --page-url: нужен полный URL, например "
            "https://confluence.example.com/pages/viewpage.action?pageId=123"
        )
    base = f"{parsed.scheme}://{parsed.netloc}"

    qs = parse_qs(parsed.query)
    page_ids = qs.get("pageId", [])
    if page_ids:
        return base, page_ids[0]

    parts = [p for p in parsed.path.split("/") if p]
    if "pages" in parts:
        i = parts.index("pages")
        if i + 1 < len(parts) and parts[i + 1].isdigit():
            return base, parts[i + 1]

    raise SystemExit(
        "В URL не найден pageId (ожидается ?pageId=... или сегмент /pages/<id>/...)."
    )


def resolve_target(
    base_url: str | None,
    page_id: str | None,
    page_url: str | None,
) -> tuple[str, str]:
    if page_url:
        auto_base, auto_id = parse_page_url(page_url)
        base_url = base_url or auto_base
        page_id = page_id or auto_id
    if not base_url or not page_id:
        raise SystemExit(
            "Укажите страницу: --page-url \"...\" или пару --base-url и --page-id "
            "(или переменные CONFLUENCE_PAGE_URL / CONFLUENCE_BASE_URL + CONFLUENCE_PAGE_ID)."
        )
    return base_url.rstrip("/"), str(page_id)


def build_session(*, interactive: bool = False) -> requests.Session:
    s = requests.Session()
    s.headers.setdefault("Accept", "application/json")

    email = os.environ.get("CONFLUENCE_EMAIL")
    token = os.environ.get("CONFLUENCE_API_TOKEN")
    user = os.environ.get("CONFLUENCE_USERNAME")
    password = os.environ.get("CONFLUENCE_PASSWORD")

    if interactive:
        print(
            "Вход в Confluence: ввод с клавиатуры, пароль не отображается. "
            "Учётные данные не сохраняются в файл."
        )
        cloud = input("Atlassian Cloud? [y/N]: ").strip().lower() in (
            "y",
            "yes",
            "д",
            "да",
        )
        if cloud:
            user = password = None
            hint = f" [{email}]" if email else ""
            typed = input(f"Email Atlassian{hint}: ").strip()
            if typed:
                email = typed
            typed_tok = getpass.getpass("API token: ").strip()
            if typed_tok:
                token = typed_tok
        else:
            email = token = None
            hint = f" [{user}]" if user else ""
            typed = input(f"Логин{hint}: ").strip()
            if typed:
                user = typed
            typed_pw = getpass.getpass("Пароль: ")
            if typed_pw:
                password = typed_pw

    if email and token:
        s.auth = (email, token)
    elif user and password:
        s.auth = (user, password)
    else:
        raise SystemExit(
            "Нужна аутентификация.\n"
            "  Переменные: CONFLUENCE_EMAIL + CONFLUENCE_API_TOKEN (Cloud) "
            "или CONFLUENCE_USERNAME + CONFLUENCE_PASSWORD (Server/Data Center).\n"
            "  Либо укажите --login для ввода в консоли."
        )
    return s


def main() -> None:
    load_env_file()
    p = argparse.ArgumentParser(
        description="Confluence: таблица страницы → CSV и Excel (.xlsx)"
    )
    p.add_argument(
        "--base-url",
        default=os.environ.get("CONFLUENCE_BASE_URL"),
        help="Базовый URL (с /wiki для Cloud)",
    )
    p.add_argument(
        "--page-id",
        default=os.environ.get("CONFLUENCE_PAGE_ID"),
        help="ID страницы",
    )
    p.add_argument(
        "--page-url",
        default=os.environ.get("CONFLUENCE_PAGE_URL"),
        help="Полная ссылка на страницу (viewpage.action или /pages/<id>/...)",
    )
    p.add_argument(
        "-o",
        "--output",
        default="confluence_table",
        help="Базовое имя файлов: создаются <имя>.csv и <имя>.xlsx (можно указать .csv/.xlsx)",
    )
    p.add_argument(
        "--table-index",
        type=int,
        default=0,
        help="Номер таблицы на странице (0 — первая)",
    )
    p.add_argument(
        "--login",
        "-l",
        action="store_true",
        help="Запросить учётные данные в консоли (Cloud или Server/Data Center)",
    )
    args = p.parse_args()

    base_url, page_id = resolve_target(
        args.base_url, args.page_id, args.page_url
    )

    session = build_session(interactive=args.login)
    html = fetch_storage_html(session, base_url, page_id)
    soup = BeautifulSoup(html, "html.parser")
    table = pick_table(soup, args.table_index)
    if table is None:
        raise SystemExit("На странице нет HTML-таблиц (<table>).")

    rows = table_to_rows(table)
    csv_path, xlsx_path = resolve_output_paths(args.output)
    ensure_parent_dir(csv_path)
    write_csv(csv_path, rows)
    write_xlsx(xlsx_path, rows)
    print(
        f"Записано строк: {len(rows)}\n"
        f"  CSV:   {os.path.abspath(csv_path)}\n"
        f"  Excel: {os.path.abspath(xlsx_path)}"
    )


if __name__ == "__main__":
    try:
        main()
    except BrokenPipeError:
        sys.exit(0)

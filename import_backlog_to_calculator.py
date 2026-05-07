# -*- coding: utf-8 -*-
# =============================================================================
# Импорт задач из CSV в веб-калькулятор (вкладка «Идеи»)
# https://roadmap-impact-calculator.vercel.app/
#
# ---------- ЧТО УСТАНОВИТЬ (один раз) ----------
#
#   python -m pip install playwright pandas
#   python -m playwright install chromium
#
#   Почему не просто «playwright …»? На Windows исполняемый файл часто лежит
#   в папке Scripts, которая не добавлена в PATH. Команда «python -m …»
#   всегда использует тот Python, через который вы ставили пакеты.
#
# ---------- ИНСТРУКЦИЯ ДЛЯ НОВИЧКА (запуск) ----------
#
#   1) Установите зависимости командой выше.
#   2) Создайте в той же папке, где лежит этот скрипт, файл backlog.csv
#      (можно в Excel: «Сохранить как» → CSV UTF-8).
#   3) В первой строке CSV должны быть заголовки колонок (см. формат ниже).
#   4) Откройте терминал (PowerShell), перейдите в папку со скриптом:
#        cd путь\к\jira_bot
#   5) Запуск:
#        python import_backlog_to_calculator.py
#   6) Откроется окно Chromium — не закрывайте его до завершения скрипта.
#   7) В консоли появится отчёт: сколько строк в файле, сколько дубликатов
#      пропущено, сколько добавлено, список новых названий.
#
# ---------- ФОРМАТ backlog.csv ----------
#
#   Кодировка: UTF-8 (или UTF-8 с BOM — скрипт понимает оба варианта).
#   Разделитель: запятая (стандартный CSV).
#
#   Обязательные колонки (имена можно в разумных вариантах — см. код):
#     • «Название» — заголовок идеи в калькуляторе.
#     • «Ссылка» — URL задачи в Jira; попадёт в описание как «Jira: …».
#   Опционально:
#     • «Impact» — число (влияние); если колонки нет или ячейка пустая — ставится 1.
#
#   Пример начала файла:
#     Название,Ссылка,Impact
#     Улучшить корзину,https://jira.example.com/browse/DEV-100,2
#     Поиск по ШК,https://jira.example.com/browse/DEV-101
#
# ---------- ЕСЛИ ПОСЛЕ ОБНОВЛЕНИЯ САЙТА НИЧЕГО НЕ НАХОДИТСЯ ----------
#
#   Откройте раздел «НАСТРОЙКИ СЕЛЕКТОРОВ» ниже и поправьте константы.
#   Подобрать селекторы поможет запись действий в браузере:
#     python -m playwright codegen https://roadmap-impact-calculator.vercel.app/
#
# =============================================================================

from __future__ import annotations

import re
import sys
import time
from pathlib import Path

import pandas as pd
from playwright.sync_api import Page
from playwright.sync_api import TimeoutError as PlaywrightTimeout
from playwright.sync_api import sync_playwright


# ---------------------------------------------------------------------------
# НАСТРОЙКИ СЕЛЕКТОРОВ И ПОВЕДЕНИЯ
# При смене вёрстки сайта правьте в первую очередь этот блок.
# ---------------------------------------------------------------------------

# Адрес калькулятора
APP_URL = "https://roadmap-impact-calculator.vercel.app/"

# Имя CSV рядом со скриптом
CSV_FILENAME = "backlog.csv"

# Паузы (секунды) — дополнительно к встроенным ожиданиям Playwright
PAUSE_AFTER_CLICK_SEC = 0.35
PAUSE_AFTER_NAV_SEC = 0.8

# Максимальное время ожидания элемента (мс)
DEFAULT_TIMEOUT_MS = 25_000

# Видимый браузер + небольшое замедление для наглядности (мс между шагами)
HEADLESS = False  # требование: не headless — оставляем False
BROWSER_SLOW_MO_MS = 80

# Вкладка «Идеи»: подпись на кнопке/вкладке (регулярка для get_by_role("tab"))
TAB_IDEAS_NAME_REGEX = r"идеи|ideas"

# Кнопка «Добавить идею»
BTN_ADD_IDEA_NAME_REGEX = r"добавить.*идею|add.*idea|^добавить$|^add$"

# Кнопка отправки формы
BTN_SAVE_NAME_REGEX = r"сохранить|добавить|save|submit"

# Поля формы — списки CSS (пробуются по порядку внутри диалога или страницы)
INPUT_TITLE_CSS_SELECTORS = [
    'input[name="title"]',
    'input[placeholder*="Название" i]',
    'input[placeholder*="Title" i]',
    'input[placeholder*="название" i]',
    'form input[type="text"]',
]

TEXTAREA_DESCRIPTION_CSS_SELECTORS = [
    'textarea[name="description"]',
    'textarea[name="details"]',
    'textarea[placeholder*="Описание" i]',
    'textarea[placeholder*="Description" i]',
    'form textarea',
]

INPUT_IMPACT_CSS_SELECTORS = [
    'input[name="impact"]',
    'input[inputmode="numeric"]',
    'input[type="number"]',
    'input[placeholder*="Impact" i]',
    'input[placeholder*="Влияние" i]',
]

# Универсальный сбор заголовков уже существующих идей:
# перебираем селекторы; первая стратегия, давшая видимые непустые тексты, побеждает.
# Если идей нет — ни один селектор не даст подходящего набора → пустое множество.
EXISTING_IDEA_TITLE_CSS_SELECTORS = [
    '[role="tabpanel"] h3',
    '[role="tabpanel"] h2',
    '[role="tabpanel"] [class*="title"]',
    '[role="tabpanel"] article h3',
    '[role="tabpanel"] .card-title',
    '[role="tabpanel"] [data-testid*="title" i]',
    '[role="tabpanel"] li h3',
    '[role="tabpanel"] li h4',
]

# Окно формы (если приложение использует модалку)
DIALOG_SELECTOR = '[role="dialog"]'

# После переключения на вкладку «Идеи» ждём появления панели вкладки (tabpanel)
TABPANEL_WAIT_SELECTOR = '[role="tabpanel"]'


# =============================================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# =============================================================================


def _form_root(page: Page):
    """
    Возвращает локатор корня формы добавления.
    Если открыт диалог [role=dialog] — ищем поля в нём, иначе — на всей странице.
    Это снижает риск заполнить чужой input (например, поле поиска в шапке).
    """
    d = page.locator(DIALOG_SELECTOR)
    try:
        if d.count() > 0 and d.first.is_visible(timeout=2_000):
            return d.first
    except Exception:
        pass
    return page


def _norm_title(s: str) -> str:
    """Сравнение названий без учёта регистра и лишних пробелов."""
    return " ".join(str(s).split()).casefold()


def _pause(sec: float) -> None:
    """Короткая пауза — страница и анимации успевают отработать."""
    time.sleep(sec)


def load_backlog_rows(csv_path: Path) -> tuple[list[dict], int, int]:
    """
    Читает backlog.csv.

    Возвращает:
      rows — список записей {title, link, impact} для импорта;
      total_rows_in_file — сколько строк данных в таблице pandas (без заголовка);
      skipped_fully_empty — сколько строк полностью пустых (нет ни названия, ни ссылки).
    """
    df = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig")
    df.columns = [str(c).strip() for c in df.columns]
    total_rows_in_file = len(df)

    col_title = _find_column(df.columns, ("Название", "название", "title", "Title"))
    col_link = _find_column(
        df.columns, ("Ссылка", "ссылка", "link", "Link", "URL", "url")
    )
    col_impact = _find_column(
        df.columns, ("Impact", "impact", "Влияние", "влияние"), required=False
    )

    rows: list[dict] = []
    skipped_fully_empty = 0

    for _, row in df.iterrows():
        title = (row.get(col_title) if col_title else None) or ""
        link = (row.get(col_link) if col_link else None) or ""
        title = str(title).strip()
        link = str(link).strip()

        # Строка совсем без данных — не считаем её «дубликатом», просто пропускаем
        if not title and not link:
            skipped_fully_empty += 1
            continue

        impact_val: float = 1.0
        if col_impact and pd.notna(row.get(col_impact)) and str(row[col_impact]).strip():
            try:
                impact_val = float(str(row[col_impact]).strip().replace(",", "."))
            except ValueError:
                impact_val = 1.0

        rows.append({"title": title, "link": link, "impact": impact_val})

    return rows, total_rows_in_file, skipped_fully_empty


def _find_column(
    columns: list[str], candidates: tuple[str, ...], *, required: bool = True
) -> str | None:
    """Находит фактическое имя колонки в CSV по списку допустимых подписей."""
    col_set = {c.strip(): c for c in columns}
    for cand in candidates:
        if cand in col_set:
            return col_set[cand]
    lower_map = {_norm_title(c): c for c in columns}
    for cand in candidates:
        k = _norm_title(cand)
        if k in lower_map:
            return lower_map[k]
    if required:
        raise SystemExit(
            f"В CSV нет колонки из списка {candidates}. "
            f"Обнаружены колонки: {list(columns)}"
        )
    return None


def click_ideas_tab(page: Page) -> None:
    """Клик по вкладке «Идеи» / «Ideas» (роль tab в доступной разметке)."""
    tab = page.get_by_role("tab", name=re.compile(TAB_IDEAS_NAME_REGEX, re.I))
    tab.first.click(timeout=DEFAULT_TIMEOUT_MS)
    _pause(PAUSE_AFTER_CLICK_SEC)


def wait_ideas_tab_ready(page: Page) -> None:
    """
    Ждём появления панели вкладки, где отображается список идей.
    Если идей ещё нет, панель всё равно обычно есть (просто пустой блок).
    """
    try:
        page.locator(TABPANEL_WAIT_SELECTOR).first.wait_for(
            state="visible", timeout=DEFAULT_TIMEOUT_MS
        )
    except PlaywrightTimeout:
        # Не падаем сразу — возможно другая разметка; дальше collect попытается собрать заголовки
        pass
    _pause(PAUSE_AFTER_NAV_SEC)


def collect_existing_idea_titles(page: Page) -> set[str]:
    """
    Собирает нормализованные названия идей, уже отображённых на вкладке.

    Алгоритм:
      1) Перебираем EXISTING_IDEA_TITLE_CSS_SELECTORS по порядку.
      2) Для каждого селектора считаем элементы; берём только видимые.
      3) Первый селектор, давший непустое множество текстов, считаем верным и выходим.
      4) Если ни один не подошёл — возвращаем пустое множество (0 идей или другая вёрстка).
    """
    existing: set[str] = set()

    for css in EXISTING_IDEA_TITLE_CSS_SELECTORS:
        loc = page.locator(css)
        try:
            count = loc.count()
        except Exception:
            continue
        if count == 0:
            continue

        batch: set[str] = set()
        for i in range(count):
            el = loc.nth(i)
            try:
                if not el.is_visible(timeout=500):
                    continue
            except Exception:
                continue
            try:
                raw = el.inner_text(timeout=3_000)
            except PlaywrightTimeout:
                continue
            t = (raw or "").strip()
            if len(t) < 2:
                continue
            batch.add(_norm_title(t))

        if batch:
            existing = batch
            break

    return existing


def _first_visible_fill(root, selectors: list[str], value: str) -> None:
    """В первое видимое поле из списка селекторов вписываем value."""
    for sel in selectors:
        loc = root.locator(sel)
        n = loc.count()
        for i in range(n):
            el = loc.nth(i)
            try:
                if el.is_visible(timeout=500):
                    el.fill(str(value), timeout=DEFAULT_TIMEOUT_MS)
                    return
            except Exception:
                continue
    raise RuntimeError(
        f"Не найдено подходящее поле ввода. Селекторы: {selectors}"
    )


def click_add_idea(page: Page) -> None:
    """Открыть форму новой идеи."""
    btn = page.get_by_role("button", name=re.compile(BTN_ADD_IDEA_NAME_REGEX, re.I))
    btn.first.click(timeout=DEFAULT_TIMEOUT_MS)
    _pause(PAUSE_AFTER_CLICK_SEC)


def submit_idea_form(page: Page) -> None:
    """
    Отправка формы и ожидание закрытия модалки (если она была).
    Так мы считаем, что сохранение отработало до перехода к следующей строке CSV.
    """
    save = page.get_by_role("button", name=re.compile(BTN_SAVE_NAME_REGEX, re.I))
    save.first.click(timeout=DEFAULT_TIMEOUT_MS)

    dialog = page.locator(DIALOG_SELECTOR)
    try:
        if dialog.count() > 0 and dialog.first.is_visible():
            dialog.first.wait_for(state="hidden", timeout=DEFAULT_TIMEOUT_MS)
    except PlaywrightTimeout:
        _pause(1.0)
    except Exception:
        _pause(1.0)
    _pause(PAUSE_AFTER_CLICK_SEC)


def add_one_idea(page: Page, title: str, link: str, impact: float) -> None:
    """Полный цикл добавления одной идеи по данным из строки CSV."""
    click_add_idea(page)

    # Даём форме появиться, затем определяем область ввода (диалог или страница)
    root = _form_root(page)

    # Описание: ссылка Jira в фиксированном формате
    description = f"Jira: {link}" if link else "Jira: —"

    # Сначала пробуем привязку по <label> (если есть), иначе — CSS из констант
    try:
        root.get_by_label(re.compile(r"название|title", re.I)).first.fill(
            title, timeout=5_000
        )
    except Exception:
        _first_visible_fill(root, INPUT_TITLE_CSS_SELECTORS, title)

    try:
        root.get_by_label(re.compile(r"описание|description", re.I)).first.fill(
            description, timeout=5_000
        )
    except Exception:
        _first_visible_fill(root, TEXTAREA_DESCRIPTION_CSS_SELECTORS, description)

    impact_str = str(int(impact)) if impact == int(impact) else str(impact)
    try:
        root.get_by_label(re.compile(r"impact|влияние", re.I)).first.fill(
            impact_str, timeout=5_000
        )
    except Exception:
        _first_visible_fill(root, INPUT_IMPACT_CSS_SELECTORS, impact_str)

    submit_idea_form(page)


def main() -> None:
    script_dir = Path(__file__).resolve().parent
    csv_path = script_dir / CSV_FILENAME

    if not csv_path.is_file():
        print(
            f"Ошибка: нет файла «{CSV_FILENAME}» в папке:\n  {script_dir}\n"
            f"Создайте CSV с колонками «Название» и «Ссылка» (см. комментарий в начале скрипта).",
            file=sys.stderr,
        )
        sys.exit(1)

    rows, total_rows_in_file, skipped_fully_empty = load_backlog_rows(csv_path)
    to_process = len(rows)

    if to_process == 0:
        print("В CSV нет ни одной непустой строки (нет названия и ссылки).")
        return

    # Счётчики для отчёта
    skipped_duplicate = 0  # уже есть на странице (по нормализованному названию)
    skipped_no_title = 0   # в CSV есть ссылка, но пустое имя — пропускаем добавление
    added = 0
    added_titles: list[str] = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS, slow_mo=BROWSER_SLOW_MO_MS)
        context = browser.new_context(
            viewport={"width": 1400, "height": 900},
            locale="ru-RU",
        )
        page = context.new_page()
        try:
            # Загружаем калькулятор
            page.goto(APP_URL, wait_until="domcontentloaded", timeout=DEFAULT_TIMEOUT_MS)
            _pause(PAUSE_AFTER_NAV_SEC)

            # Переходим на вкладку с идеями и ждём готовности области списка
            click_ideas_tab(page)
            wait_ideas_tab_ready(page)

            # Множество уже существующих идей (может быть пустым)
            existing_norm = collect_existing_idea_titles(page)

            for rec in rows:
                title = rec["title"]
                link = rec["link"]
                impact = float(rec["impact"])
                key = _norm_title(title)

                if not title:
                    print(f"Пропуск: пустое «Название» (ссылка: {link!r})")
                    skipped_no_title += 1
                    continue

                if key in existing_norm:
                    skipped_duplicate += 1
                    continue

                try:
                    add_one_idea(page, title, link, impact)
                except Exception as e:
                    print(
                        f"\nОшибка при добавлении «{title}»: {e}\n"
                        "Проверьте константы селекторов в начале файла или выполните:\n"
                        f"  python -m playwright codegen {APP_URL}\n",
                        file=sys.stderr,
                    )
                    shot = script_dir / "import_backlog_error.png"
                    page.screenshot(path=str(shot))
                    print(f"Скриншот: {shot}", file=sys.stderr)
                    raise

                # Обновляем локальный набор, чтобы не дублировать внутри одного запуска
                existing_norm.add(key)
                added += 1
                added_titles.append(title)

        finally:
            context.close()
            browser.close()

    # --- Итоговый отчёт в консоль (п. 6 ТЗ) ---
    print("--- Готово ---")
    print(f"Всего строк в CSV (строк данных в файле, без строки заголовков): {total_rows_in_file}")
    print(f"Строк к импорту (есть название и/или ссылка): {to_process}")
    if skipped_fully_empty:
        print(f"Пропущено полностью пустых строк в файле: {skipped_fully_empty}")
    # «Уже существовало» = дубликаты по названию на сайте
    print(f"Уже существовало на странице (пропущено как дубликат): {skipped_duplicate}")
    if skipped_no_title:
        print(f"Пропущено из-за пустого названия (только ссылка): {skipped_no_title}")
    print(f"Добавлено новых идей: {added}")
    if added_titles:
        print("Список добавленных названий:")
        for t in added_titles:
            print(f"  • {t}")


if __name__ == "__main__":
    main()

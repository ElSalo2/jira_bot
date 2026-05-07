# -*- coding: utf-8 -*-
# =============================================================================
# Интерактивное добавление идей из backlog.csv в калькулятор (вкладка «Идеи»).
# URL: https://roadmap-impact-calculator.vercel.app/
#
# УСТАНОВКА (один раз):
#
#   python -m pip install playwright pandas openpyxl
#   python -m playwright install chromium
#
#   Модуль re входит в стандартную библиотеку Python — отдельно не ставится.
#   Если команда «playwright» не находится в PATH, используйте только форму:
#   python -m playwright install chromium
#
# ЗАПУСК:
#   1. Положите рядом backlog.csv (первая строка — заголовки). Обязательна колонка
#      «название»; «ссылка» — опционально. Пустая или отсутствующая «ссылка»: поле
#      «Какую проблему решаем» не заполняется.
#   2. В терминале:  cd папка_со_скриптом
#                   python import_backlog_interactive.py
#   3) Дождитесь открытия браузера. При отсутствии jira_cookies.json сначала
#      откроется Jira для однократного входа (сессия сохранится в файл).
#
# КОМАНДЫ В КОНСОЛИ (после приглашения):
#   заполни идею 63        — добавить одну идею (63-я строка данных; заголовок не считается)
#   заполни идеи 10-12     — подряд строки 10, 11, 12
#   описание 2             — подтянуть описание из Jira → колонки «описание» в backlog.csv и backlog.xlsx
#   описание 2-4           — то же для строк 2–4
#   проверка описаний      — Jira ↔ CSV: при расхождении обновить «описание» в CSV и пересохранить Excel
#   исправь идею 2         — открыть сохранённую идею по названию из строки 2, обновить «Какую проблему решаем»
#   исправь идеи 2-4       — то же для строк 2–4 подряд
#   выход                  — или: exit  — закрыть браузер и выйти
#
# Индексация: строка 1 = первая строка с данными под заголовком CSV.
# =============================================================================

from __future__ import annotations

import json
import re
import sys
import time
from pathlib import Path

import pandas as pd
from playwright.sync_api import BrowserContext, Locator, Page, sync_playwright
from playwright.sync_api import TimeoutError as PlaywrightTimeout

# ---------------------------------------------------------------------------
# НАСТРОЙКИ (при смене вёрстки сайта поправьте здесь)
# ---------------------------------------------------------------------------

APP_URL = "https://roadmap-impact-calculator.vercel.app/"
CSV_FILENAME = "backlog.csv"
# Тот же backlog в Excel (обновляется вместе с CSV при команде «описание»)
EXCEL_FILENAME = "backlog.xlsx"

# Вкладка с идеями (полное имя или часть — регулярное выражение)
TAB_IDEAS_NAME_REGEX = r"Идеи \(pre-backlog\)|идеи.*pre-backlog|идеи|ideas"

# Кнопка «Добавить идею»
BTN_ADD_IDEA_REGEX = r"добавить.*идею|add.*idea"

# Кнопка сохранения формы («Сохранить идею», «Сохранить», …)
BTN_SAVE_REGEX = r"сохранить.*идею|сохранить|добавить|save|submit"

# Поле «Задача» (название из CSV)
INPUT_TASK_CSS = [
    'input[name="title"]',
    'input[placeholder*="Задача" i]',
    'input[placeholder*="Task" i]',
]

# Поле «Какую проблему решаем» (ссылка из CSV — только если ячейка непустая)
TEXTAREA_PROBLEM_CSS = [
    'textarea[name="description"]',
    'textarea[placeholder*="проблему" i]',
    'textarea[placeholder*="problem" i]',
    'textarea[placeholder*="описание" i]',
]

# Сколько ждать появления добавленной идеи в списке «Сохранённые идеи» (мс)
WAIT_SAVED_IDEA_IN_LIST_MS = 10_000

# Узлы карточек в списке сохранённых (для wait_for_function и fallback-локаторов)
SAVED_CARD_SELECTOR_JS = '.card, [class*="idea-item"], [role="tabpanel"] h3, [role="tabpanel"] h4'

# Карточки «Сохранённые идеи» — поиск по названию (команда «исправь идею»)
SAVED_IDEA_CARD_CSS_LIST = [
    ".card",
    '[class*="idea-card"]',
    '[class*="idea-item"]',
]
# Кнопка «Редактировать» на карточке (CSS-запас к role=name)
BTN_EDIT_IN_CARD_CSS = [
    'button:has-text("Редактировать")',
    'a:has-text("Редактировать")',
    '[role="button"]:has-text("Редактировать")',
]
BTN_EDIT_NAME_REGEX = r"редактир"

# Пауза после успешного сохранения правки перед следующей строкой
DELAY_AFTER_FIX_SAVE = 0.75

DIALOG_SELECTOR = '[role="dialog"]'

# Паузы (секунды) между шагами, чтобы интерфейс успевал отрисоваться
DELAY_AFTER_CLICK = 0.4
DELAY_AFTER_NAV = 0.7
DELAY_BETWEEN_IDEAS = 0.5

# Таймаут ожидания элементов (мс)
TIMEOUT_MS = 25_000

# Видимый браузер
HEADLESS = False
SLOW_MO_MS = 50

# --- Jira (команда «описание»): cookies и разбор ссылки/ключа ---
COOKIES_FILE = Path(__file__).resolve().parent / "jira_cookies.json"
JIRA_ORIGIN = "https://jira.gloria-jeans.ru"
JIRA_BROWSE_PREFIX = f"{JIRA_ORIGIN}/browse/"
JIRA_REQUEST_PAUSE_SEC = 1.5
# Блок описания на странице задачи (подмените при смене вёрстки Jira)
JIRA_DESCRIPTION_SELECTOR_PRIMARY = (
    'div[data-testid="issue-field-description"] '
    'div[data-testid="ak-editor-content-area"]'
)
JIRA_DESCRIPTION_SELECTORS_FALLBACK = [
    JIRA_DESCRIPTION_SELECTOR_PRIMARY,
    "#descriptionmodule .wiki-content",
    '[data-testid="issue.views.field.rich-text"]',
    "#descriptionmodule",
    ".issue-body-content .wiki-content",
]
CMD_ONE = re.compile(
    r"^\s*заполни\s+идею\s+(\d+)\s*$",
    re.IGNORECASE | re.UNICODE,
)
CMD_RANGE = re.compile(
    r"^\s*заполни\s+идеи\s+(\d+)\s*[-–—]\s*(\d+)\s*$",
    re.IGNORECASE | re.UNICODE,
)
CMD_EXIT = re.compile(
    r"^\s*(выход|exit|quit)\s*$",
    re.IGNORECASE,
)
# Описание из Jira для строк CSV
CMD_DESC_ONE = re.compile(
    r"^\s*описание\s+(\d+)\s*$",
    re.IGNORECASE | re.UNICODE,
)
CMD_DESC_RANGE = re.compile(
    r"^\s*описание\s+(\d+)\s*[-–—]\s*(\d+)\s*$",
    re.IGNORECASE | re.UNICODE,
)
CMD_CHECK_DESCRIPTIONS = re.compile(
    r"^\s*(проверка|проверить|проверь)\s+описаний\s*$",
    re.IGNORECASE | re.UNICODE,
)
CMD_FIX_ONE = re.compile(
    r"^\s*исправь\s+идею\s+(\d+)\s*$",
    re.IGNORECASE | re.UNICODE,
)
CMD_FIX_RANGE = re.compile(
    r"^\s*исправь\s+идеи\s+(\d+)\s*[-–—]\s*(\d+)\s*$",
    re.IGNORECASE | re.UNICODE,
)

_ISSUE_KEY_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*-\d+$")


def _cell_str(row: pd.Series, col: str) -> str:
    if col not in row.index:
        return ""
    v = row[col]
    if pd.isna(v):
        return ""
    return str(v).strip()


def _norm_desc_for_compare(text: str) -> str:
    """Один пробел между словами — чтобы сравнивать с переносами строк."""
    return " ".join((text or "").split())


def _pause(sec: float) -> None:
    """Короткая задержка между действиями в браузере."""
    time.sleep(sec)


def load_csv(path: Path) -> pd.DataFrame:
    """
    Загружает CSV: UTF-8/UTF-8-sig, имена колонок — к нижнему регистру.

    Обязательна только колонка «название».
    Колонка «ссылка» может отсутствовать: тогда поле «Какую проблему решаем» не заполняется.
    """
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str)
    df.columns = [str(c).strip().casefold() for c in df.columns]

    if "название" not in df.columns:
        raise SystemExit(
            f"В {CSV_FILENAME} нет колонки «название». Есть: {list(df.columns)}"
        )
    return df


def get_data_row(df: pd.DataFrame, one_based_index: int) -> tuple[str, str]:
    """
    one_based_index — номер строки данных (1 = первая строка после заголовка).
    Возвращает (название, ссылка). Если колонки «ссылка» нет — ссылка пустая.
    """
    if one_based_index < 1:
        raise IndexError(f"Номер строки должен быть ≥ 1, получено: {one_based_index}")
    if one_based_index > len(df):
        raise IndexError(
            f"Строка {one_based_index} за пределами CSV (всего строк данных: {len(df)})"
        )
    row = df.iloc[one_based_index - 1]
    title = "" if pd.isna(row["название"]) else str(row["название"]).strip()
    if "ссылка" in df.columns:
        link = "" if pd.isna(row["ссылка"]) else str(row["ссылка"]).strip()
    else:
        link = ""
    return title, link


def get_edit_row(df: pd.DataFrame, one_based_index: int) -> tuple[str, str, str]:
    """(название, описание, ссылка) для команды «исправь идею». Колонка «описание» может отсутствовать."""
    title, link = get_data_row(df, one_based_index)
    if "описание" in df.columns:
        raw = df.iloc[one_based_index - 1]["описание"]
        opis = "" if pd.isna(raw) else str(raw).strip()
    else:
        opis = ""
    return title, opis, link


def build_problem_field_text(opisanie: str, link: str) -> str:
    """
    Текст для «Какую проблему решаем»: описание и ссылка через двойной перенос.
    Если оба пусты — пустая строка (поле очистим).
    """
    parts: list[str] = []
    o = (opisanie or "").strip()
    l = (link or "").strip()
    if o:
        parts.append(o)
    if l:
        parts.append(l)
    return "\n\n".join(parts)


def _screenshot_error(page: Page, screenshot_dir: Path, prefix: str) -> None:
    shot = screenshot_dir / f"{prefix}_{int(time.time())}.png"
    try:
        page.screenshot(path=str(shot))
        print(f"Скриншот: {shot}", file=sys.stderr)
    except Exception as e:
        print(f"Не удалось сделать скриншот: {e}", file=sys.stderr)


def _saved_ideas_root(page: Page) -> Locator:
    """Область списка идей: активная вкладка, иначе страница."""
    tab = page.locator('[role="tabpanel"]').first
    try:
        tab.wait_for(state="visible", timeout=5_000)
        return tab
    except Exception:
        return page.locator("body")


def _card_blob_matches_title(blob: str, title: str) -> bool:
    t = (title or "").strip()
    if not t:
        return False
    lines = [ln.strip() for ln in blob.split("\n") if ln.strip()]
    if lines and lines[0] == t:
        return True
    if t in blob:
        return True
    return False


def _find_saved_idea_card_by_title(page: Page, title: str) -> Locator | None:
    """Первая видимая карточка в списке, где заголовок или текст совпадает с названием из CSV."""
    title = (title or "").strip()
    if not title:
        return None
    root = _saved_ideas_root(page)

    for sel in SAVED_IDEA_CARD_CSS_LIST:
        cards = root.locator(sel)
        try:
            n = cards.count()
        except Exception:
            continue
        for i in range(n):
            c = cards.nth(i)
            try:
                if not c.is_visible(timeout=600):
                    continue
                blob = (c.inner_text(timeout=5_000) or "").strip()
                if _card_blob_matches_title(blob, title):
                    return c
            except Exception:
                continue

    # Fallback: заголовок внутри вкладки (не обязательно .card)
    try:
        heading = root.locator("h3, h4, h2").filter(has_text=re.compile(re.escape(title[:200]), re.I))
        if heading.count() > 0:
            el = heading.first
            if el.is_visible(timeout=2_000):
                card = el.locator(
                    "xpath=ancestor-or-self::*[contains(@class,'card') or contains(@class,'Card')][1]"
                )
                if card.count() > 0:
                    return card.first
                return el
    except Exception:
        pass
    return None


def _click_edit_on_card(page: Page, card: Locator, title: str) -> bool:
    """Кнопка «Редактировать»; при неудаче — клик по заголовку с текстом названия."""
    try:
        btn = card.get_by_role("button", name=re.compile(BTN_EDIT_NAME_REGEX, re.I))
        if btn.count() > 0 and btn.first.is_visible(timeout=2_000):
            btn.first.click(timeout=TIMEOUT_MS)
            _pause(DELAY_AFTER_CLICK)
            return True
    except Exception:
        pass
    for sel in BTN_EDIT_IN_CARD_CSS:
        try:
            loc = card.locator(sel)
            if loc.count() > 0 and loc.first.is_visible(timeout=800):
                loc.first.click(timeout=TIMEOUT_MS)
                _pause(DELAY_AFTER_CLICK)
                return True
        except Exception:
            continue
    try:
        ht = card.locator("h3, h4, h2").filter(
            has_text=re.compile(re.escape((title or "")[:240]), re.I)
        )
        if ht.count() > 0 and ht.first.is_visible(timeout=1_500):
            ht.first.click(timeout=TIMEOUT_MS)
            _pause(DELAY_AFTER_CLICK)
            return True
    except Exception:
        pass
    try:
        tloc = card.get_by_text(title, exact=True)
        if tloc.count() > 0 and tloc.first.is_visible(timeout=1_500):
            tloc.first.click(timeout=TIMEOUT_MS)
            _pause(DELAY_AFTER_CLICK)
            return True
    except Exception:
        pass
    return False


def maybe_prompt_jira_login(context: BrowserContext, page: Page) -> None:
    """
    Если jira_cookies.json ещё нет — открываем Jira, ждём ручной вход,
    сохраняем storage state для следующих запусков.
    """
    if COOKIES_FILE.is_file():
        return
    print(
        "\nНе найден файл jira_cookies.json — нужен вход в Jira.\n"
        f"Откроется {JIRA_ORIGIN} — авторизуйтесь в браузере.\n"
    )
    page.goto(JIRA_ORIGIN + "/", wait_until="domcontentloaded", timeout=TIMEOUT_MS)
    try:
        input("Когда войдёте в Jira, нажмите Enter здесь… ")
    except EOFError:
        print("Пропуск сохранения сессии (EOF).")
        return
    context.storage_state(path=str(COOKIES_FILE))
    print(f"Сессия Jira сохранена: {COOKIES_FILE}\n")


def normalize_jira_url(raw: str) -> str | None:
    """Полный URL или ключ PROJ-123 → URL страницы задачи."""
    s = (raw or "").strip()
    if not s:
        return None
    if s.lower().startswith("http://") or s.lower().startswith("https://"):
        return s
    if _ISSUE_KEY_RE.fullmatch(s):
        return f"{JIRA_BROWSE_PREFIX}{s}"
    return None


def ensure_opisanie_column(df: pd.DataFrame) -> None:
    """Колонка «описание» в нижнем регистре (как остальные заголовки)."""
    if "описание" not in df.columns:
        df["описание"] = ""


def save_backlog_df(df: pd.DataFrame, csv_path: Path) -> None:
    """Сохраняет backlog в CSV (UTF-8 с BOM) и в Excel (.xlsx) рядом."""
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    xlsx_path = csv_path.parent / EXCEL_FILENAME
    try:
        df.to_excel(xlsx_path, index=False, engine="openpyxl")
    except ImportError:
        print(
            "Установите openpyxl, чтобы сохранять Excel:  python -m pip install openpyxl",
            file=sys.stderr,
        )


def extract_jira_description(page: Page) -> str:
    """Текст описания с сохранением переносов (inner_text)."""
    for sel in JIRA_DESCRIPTION_SELECTORS_FALLBACK:
        loc = page.locator(sel)
        if loc.count() == 0:
            continue
        el = loc.first
        try:
            el.wait_for(state="visible", timeout=15_000)
            txt = el.inner_text()
            if txt is not None and str(txt).strip():
                return str(txt).strip()
        except Exception:
            continue
    return ""


def run_fetch_descriptions(
    page: Page,
    _context: BrowserContext,
    df: pd.DataFrame,
    csv_path: Path,
    row_numbers: list[int],
) -> None:
    """
    Для каждой строки (1-based): открыть Jira, снять описание, записать в «описание»,
    сохранить backlog.csv и backlog.xlsx (имя Excel — EXCEL_FILENAME).
    В конце возврат на калькулятор.
    """
    if "ссылка" not in df.columns:
        print("В CSV нет колонки «ссылка» — команда «описание» недоступна.")
        return

    ensure_opisanie_column(df)
    col_desc = df.columns.get_loc("описание")

    total = len(row_numbers)
    ok = 0
    skipped = 0
    errors = 0

    for n in row_numbers:
        print(f"Обработка строки {n}…")
        if n < 1 or n > len(df):
            print(f"  Ошибка: строка {n} вне диапазона 1…{len(df)}")
            errors += 1
            continue

        raw_link = df.iloc[n - 1]["ссылка"]
        link = "" if pd.isna(raw_link) else str(raw_link).strip()
        if not link:
            print("  Нет ссылки — пропуск")
            skipped += 1
            _pause(JIRA_REQUEST_PAUSE_SEC)
            continue

        url = normalize_jira_url(link)
        if not url:
            print(f"  Не удалось разобрать ссылку/ключ: {link!r} — пропуск")
            skipped += 1
            _pause(JIRA_REQUEST_PAUSE_SEC)
            continue

        try:
            page.goto(url, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
            _pause(JIRA_REQUEST_PAUSE_SEC)
            text = extract_jira_description(page)
            if not text:
                print("  Предупреждение: блок описания не найден — записана пустая строка")
            else:
                print("  Описание получено")
                ok += 1
            df.iat[n - 1, col_desc] = text
            save_backlog_df(df, csv_path)
        except Exception as e:
            print(f"  Ошибка: {e}", file=sys.stderr)
            errors += 1

        _pause(JIRA_REQUEST_PAUSE_SEC)

    print(
        f"\n--- Итого «описание» ---\n"
        f"Запрошено строк: {total}\n"
        f"Успешно с непустым описанием: {ok}\n"
        f"Пропущено (нет ссылки / не разобрали): {skipped}\n"
        f"Ошибок: {errors}\n"
    )

    page.goto(APP_URL, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
    _pause(DELAY_AFTER_NAV)
    ensure_ideas_tab(page)


def run_check_descriptions(
    page: Page,
    _context: BrowserContext,
    csv_path: Path,
) -> None:
    """
    Для строк с разбираемой ссылкой на Jira:
    1) открыть задачу, извлечь описание;
    2) сравнить с колонкой «описание» в CSV — при отличии записать в CSV текст из Jira;
    3) в конце сохранить backlog.csv и backlog.xlsx (колонка «описание» в Excel создаётся при отсутствии).

    В Excel описания совпадают с CSV, т.к. файл перезаписывается из актуального DataFrame.

    Перечитывает CSV с диска в начале; результат сохраняется на диск.
    """
    df = load_csv(csv_path)
    xlsx_path = csv_path.parent / EXCEL_FILENAME

    if "ссылка" not in df.columns:
        print("В CSV нет колонки «ссылка» — проверка недоступна.")
        page.goto(APP_URL, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
        _pause(DELAY_AFTER_NAV)
        ensure_ideas_tab(page)
        return

    ensure_opisanie_column(df)
    col_desc = df.columns.get_loc("описание")

    had_xlsx = xlsx_path.is_file()
    if not had_xlsx:
        print(
            f"Файл {EXCEL_FILENAME} не найден — после проверки будет создан из данных CSV.\n"
        )

    print("Проверка описаний по Jira (откроются страницы задач)…")

    skipped_no_url = 0
    check_errors = 0
    checked = 0
    synced_from_jira = 0
    unchanged = 0

    n_rows = len(df)
    for n in range(1, n_rows + 1):
        raw_link = df.iloc[n - 1]["ссылка"]
        link = "" if pd.isna(raw_link) else str(raw_link).strip()
        if not link:
            continue
        url = normalize_jira_url(link)
        if not url:
            skipped_no_url += 1
            continue

        csv_desc = _cell_str(df.iloc[n - 1], "описание")

        try:
            page.goto(url, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
            _pause(JIRA_REQUEST_PAUSE_SEC)
            jira_text = extract_jira_description(page)
        except Exception as e:
            print(f"  Строка {n}: ошибка при открытии Jira: {e}", file=sys.stderr)
            check_errors += 1
            continue

        checked += 1
        new_desc = (jira_text or "").strip()

        if _norm_desc_for_compare(csv_desc) != _norm_desc_for_compare(new_desc):
            df.iat[n - 1, col_desc] = new_desc
            synced_from_jira += 1
        else:
            unchanged += 1

        if checked and checked % 15 == 0:
            print(f"  … обработано строк с Jira: {checked}/{n_rows} (по файлу)")

    try:
        save_backlog_df(df, csv_path)
    except Exception as e:
        print(f"Ошибка сохранения CSV/Excel: {e}", file=sys.stderr)

    print("\n--- Итог проверки описаний ---\n")
    print(f"Строк с Jira-ссылкой проверено по вебу: {checked}")
    print(f"Синхронизировано с Jira (CSV и {EXCEL_FILENAME}): {synced_from_jira}")
    print(f"Без изменений (совпадает с Jira): {unchanged}")
    print(f"Пропущено (в «ссылке» нет распознанного URL/ключа Jira): {skipped_no_url}")
    print(f"Ошибок загрузки страницы Jira: {check_errors}")
    if had_xlsx:
        print(f"Файл {EXCEL_FILENAME} обновлён из актуального CSV.\n")
    else:
        print(f"Создан файл {EXCEL_FILENAME} с колонкой «описание» (и остальными из CSV).\n")

    page.goto(APP_URL, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
    _pause(DELAY_AFTER_NAV)
    ensure_ideas_tab(page)


def ensure_ideas_tab(page: Page) -> None:
    """Активирует вкладку «Идеи (pre-backlog)», если она ещё не выбрана."""
    tab = page.get_by_role("tab", name=re.compile(TAB_IDEAS_NAME_REGEX, re.I))
    tab.first.click(timeout=TIMEOUT_MS)
    _pause(DELAY_AFTER_CLICK)


def _form_root(page: Page):
    """Область формы: открытый диалог или вся страница."""
    dlg = page.locator(DIALOG_SELECTOR)
    try:
        if dlg.count() > 0 and dlg.first.is_visible(timeout=1_500):
            return dlg.first
    except Exception:
        pass
    return page


def _fill_first_visible(root, selectors: list[str], value: str) -> None:
    """Вписывает value в первое видимое поле из списка CSS-селекторов."""
    for sel in selectors:
        loc = root.locator(sel)
        for i in range(loc.count()):
            el = loc.nth(i)
            try:
                if el.is_visible(timeout=400):
                    el.fill(value, timeout=TIMEOUT_MS)
                    return
            except Exception:
                continue
    raise RuntimeError(f"Поле не найдено. Пробовали селекторы: {selectors}")


def fill_task_and_problem(page: Page, task: str, problem_text: str | None) -> None:
    """
    Заполняет «Задача» (название).

    Поле «Какую проблему решаем» заполняется только если problem_text непустой
    (есть непустая ссылка из CSV). Иначе шаг полностью пропускается.
    """
    root = _form_root(page)

    try:
        root.get_by_label(re.compile(r"задач", re.I)).first.fill(task, timeout=5_000)
    except Exception:
        _fill_first_visible(root, INPUT_TASK_CSS, task)

    link_value = (problem_text or "").strip()
    if not link_value:
        return

    try:
        root.get_by_label(re.compile(r"проблем|решаем", re.I)).first.fill(
            link_value, timeout=5_000
        )
    except Exception:
        _fill_first_visible(root, TEXTAREA_PROBLEM_CSS, link_value)


def click_add_idea(page: Page) -> None:
    """Нажимает «Добавить идею»."""
    page.get_by_role("button", name=re.compile(BTN_ADD_IDEA_REGEX, re.I)).first.click(
        timeout=TIMEOUT_MS
    )
    _pause(DELAY_AFTER_CLICK)


def _wait_save_button_actionable(save_btn: Locator, page: Page, timeout_ms: int) -> None:
    """
    Ждём, пока кнопка сохранения видима и не в состоянии disabled
    (часто форма включает кнопку только после валидного ввода).
    """
    save_btn.wait_for(state="visible", timeout=timeout_ms)
    deadline = time.time() + timeout_ms / 1000
    while time.time() < deadline:
        try:
            if save_btn.is_enabled():
                return
        except Exception:
            pass
        page.wait_for_timeout(100)
    # Playwright сам ждёт actionability при click; если так и не enabled — клик всё равно пробуем ниже


def _resolve_save_button(page: Page) -> Locator:
    """
    Надёжный поиск кнопки отправки формы:
    1) role=button с доступным именem «Сохранить идею»;
    2) button:has-text('Сохранить идею');
    3) любая видимая кнопка с «Сохранить», но не «Отмена»;
    4) запасной regex BTN_SAVE_REGEX.
    Сначала ищем внутри открытого диалога, затем на всей странице.
    """
    scopes: list = []
    dlg = page.locator(DIALOG_SELECTOR)
    if dlg.count() > 0:
        try:
            if dlg.first.is_visible(timeout=1_000):
                scopes.append(dlg.first)
        except Exception:
            pass
    scopes.append(page)

    for root in scopes:
        # 1) Точное имя по ARIA (предпочтительно)
        loc = root.get_by_role("button", name="Сохранить идею")
        if loc.count() > 0:
            return loc.first

        # 2) CSS :has-text (на случай другой разметки имени кнопки)
        loc = root.locator('button:has-text("Сохранить идею")')
        if loc.count() > 0:
            return loc.first

        # 3) Любая «Сохранить…», но не «Отмена»
        loc = root.locator("button").filter(has_text=re.compile(r"сохранить", re.I))
        n = loc.count()
        for i in range(n):
            cand = loc.nth(i)
            try:
                if not cand.is_visible(timeout=400):
                    continue
                label = (cand.inner_text(timeout=1_000) or "").lower()
                if "отмена" in label:
                    continue
                return cand
            except Exception:
                continue

        # 4) Запасной вариант из настроек
        loc = root.get_by_role("button", name=re.compile(BTN_SAVE_REGEX, re.I))
        if loc.count() > 0:
            return loc.first

    raise RuntimeError(
        "Не найдена кнопка «Сохранить идею» / «Сохранить». "
        "Проверьте, открыта ли форма добавления, или обновите селекторы в скрипте."
    )


def click_save_idea(page: Page) -> None:
    """
    Нажимает «Сохранить идею»: сначала находим кнопку устойчивым способом,
    ждём видимости и enabled, затем кликаем.
    """
    save_btn = _resolve_save_button(page)
    _wait_save_button_actionable(save_btn, page, TIMEOUT_MS)
    save_btn.click(timeout=TIMEOUT_MS)
    _pause(DELAY_AFTER_CLICK)


def confirm_idea_in_saved_list(
    page: Page, idea_title: str, screenshot_dir: Path
) -> None:
    """
    Убеждаемся, что только что сохранённая идея появилась в списке «Сохранённые идеи».

    Это надёжнее, чем ждать только закрытие модального окна: проверяем видимый DOM
    в панели вкладки (и типичные карточки). При успехе — сразу выходим из функции.

    Если за WAIT_SAVED_IDEA_IN_LIST_MS название не найдено — предупреждение в консоль,
    скриншот в файл; исключение не бросаем, выполнение сценария продолжается.
    """
    idea_title = (idea_title or "").strip()
    if not idea_title:
        return

    # Селекторы для querySelectorAll передаём в JS как строку (JSON — безопасное экранирование).
    selectors_literal = json.dumps(SAVED_CARD_SELECTOR_JS)

    found = False
    try:
        page.wait_for_function(
            f"""(title) => {{
                const root = document.querySelector('[role="tabpanel"]') || document.body;
                let nodes = [];
                try {{
                    nodes = root.querySelectorAll({selectors_literal});
                }} catch (e) {{
                    nodes = [];
                }}
                for (const el of nodes) {{
                    if (!el.offsetParent) continue;
                    const t = el.innerText || '';
                    if (t.includes(title)) return true;
                }}
                const blob = root.innerText || '';
                return blob.includes(title);
            }}""",
            arg=idea_title,
            timeout=WAIT_SAVED_IDEA_IN_LIST_MS,
        )
        found = True
    except PlaywrightTimeout:
        found = False
    except Exception:
        found = False

    if not found:
        snippet = idea_title if len(idea_title) <= 80 else idea_title[:77] + "..."
        print(
            f"ПРЕДУПРЕЖДЕНИЕ: за {WAIT_SAVED_IDEA_IN_LIST_MS // 1000} с в списке «Сохранённые идеи» "
            f"не отображается название: {snippet!r}",
            file=sys.stderr,
        )
        shot = screenshot_dir / f"saved_list_miss_{int(time.time())}.png"
        try:
            page.screenshot(path=str(shot))
            print(f"Скриншот: {shot}", file=sys.stderr)
        except Exception as se:
            print(f"Не удалось сделать скриншот: {se}", file=sys.stderr)

    _pause(DELAY_AFTER_CLICK)


def fill_problem_field_only(page: Page, problem_text: str) -> None:
    """Только «Какую проблему решаем» / описание (форма добавления или редактирования)."""
    root = _form_root(page)
    try:
        root.get_by_label(re.compile(r"проблем|решаем", re.I)).first.fill(
            problem_text, timeout=5_000
        )
        return
    except Exception:
        pass
    _fill_first_visible(root, TEXTAREA_PROBLEM_CSS, problem_text)


def _wait_edit_dialog_closed(page: Page, timeout_ms: int) -> None:
    dlg = page.locator(DIALOG_SELECTOR)
    try:
        if dlg.count() > 0 and dlg.first.is_visible(timeout=1_000):
            dlg.first.wait_for(state="hidden", timeout=timeout_ms)
    except PlaywrightTimeout:
        pass
    except Exception:
        pass


def fix_single_idea_from_csv_row(
    page: Page,
    df: pd.DataFrame,
    line_no: int,
    screenshot_dir: Path,
) -> str:
    """
    Редактирует одну идею по строке CSV. Возвращает: 'ok' | 'not_found' | 'error'.
    """
    try:
        title, opis, link = get_edit_row(df, line_no)
    except IndexError as e:
        print(f"Строка {line_no}: {e}", file=sys.stderr)
        return "error"

    if not title:
        print(f"Строка {line_no}: пустое «название» — пропуск", file=sys.stderr)
        return "error"

    ensure_ideas_tab(page)
    combined = build_problem_field_text(opis, link)

    try:
        card = _find_saved_idea_card_by_title(page, title)
        if card is None:
            print(
                f"Строка {line_no}: идея не найдена в «Сохранённые идеи»: {title[:100]!r}…"
                if len(title) > 100
                else f"Строка {line_no}: идея не найдена в «Сохранённые идеи»: {title!r}"
            )
            _screenshot_error(page, screenshot_dir, f"fix_not_found_{line_no}")
            return "not_found"

        card.scroll_into_view_if_needed(timeout=5_000)
        if not _click_edit_on_card(page, card, title):
            print(
                f"Строка {line_no}: не найдена кнопка «Редактировать» или заголовок карточки.",
                file=sys.stderr,
            )
            _screenshot_error(page, screenshot_dir, f"fix_no_edit_{line_no}")
            return "error"

        dlg = page.locator(DIALOG_SELECTOR)
        try:
            if dlg.count() > 0:
                dlg.first.wait_for(state="visible", timeout=TIMEOUT_MS)
        except Exception:
            pass

        fill_problem_field_only(page, combined)
        click_save_idea(page)

        _wait_edit_dialog_closed(page, WAIT_SAVED_IDEA_IN_LIST_MS)
        confirm_idea_in_saved_list(page, title, screenshot_dir)

        print(f"Исправлена идея из строки {line_no}: {title}")
        _pause(DELAY_AFTER_FIX_SAVE)
        return "ok"
    except Exception as e:
        print(f"Строка {line_no}: ошибка: {e}", file=sys.stderr)
        _screenshot_error(page, screenshot_dir, f"fix_err_{line_no}")
        return "error"


def run_fix_ideas(
    page: Page,
    csv_path: Path,
    screenshot_dir: Path,
    row_numbers: list[int],
) -> None:
    """Серия правок по номерам строк CSV; статистика в конце."""
    df = load_csv(csv_path)
    ensure_opisanie_column(df)

    ok = not_found = err = 0
    for line_no in row_numbers:
        if line_no < 1 or line_no > len(df):
            print(
                f"Строка {line_no} вне диапазона 1…{len(df)} — пропуск",
                file=sys.stderr,
            )
            err += 1
            continue
        r = fix_single_idea_from_csv_row(page, df, line_no, screenshot_dir)
        if r == "ok":
            ok += 1
        elif r == "not_found":
            not_found += 1
        else:
            err += 1

    total = len(row_numbers)
    print(
        f"\n--- Итог «исправь идею» ---\n"
        f"Запрошено строк: {total}\n"
        f"Успешно изменено: {ok}\n"
        f"Не найдено в списке: {not_found}\n"
        f"Ошибок / пропусков: {err}\n"
    )


def add_single_idea(
    page: Page, line_no: int, title: str, link: str, screenshot_dir: Path
) -> None:
    """
    Полный цикл для одной строки CSV: вкладка → добавить → поля → сохранить.
    line_no — номер для сообщения пользователю (1-based).
    """
    ensure_ideas_tab(page)
    click_add_idea(page)
    fill_task_and_problem(page, title, link)
    click_save_idea(page)
    confirm_idea_in_saved_list(page, title, screenshot_dir)
    print(f"Добавлена идея из строки {line_no}: {title}")


def parse_command(
    line: str,
) -> tuple[str, list[int]] | tuple[str, None] | None:
    """
    Разбор строки ввода.
    Возвращает ('one', [n]) | ('range', [a,b]) | ('desc_one', [n]) | ('desc_range', [a,b])
    | ('fix_one', [n]) | ('fix_range', [a,b])
    | ('check_desc', None) | ('exit', None) | None.
    """
    s = line.strip()
    if not s:
        return None
    m = CMD_EXIT.match(s)
    if m:
        return ("exit", None)
    m = CMD_CHECK_DESCRIPTIONS.match(s)
    if m:
        return ("check_desc", None)
    m = CMD_FIX_ONE.match(s)
    if m:
        return ("fix_one", [int(m.group(1))])
    m = CMD_FIX_RANGE.match(s)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        if a > b:
            a, b = b, a
        return ("fix_range", [a, b])
    m = CMD_ONE.match(s)
    if m:
        return ("one", [int(m.group(1))])
    m = CMD_RANGE.match(s)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        if a > b:
            a, b = b, a
        return ("range", [a, b])
    m = CMD_DESC_ONE.match(s)
    if m:
        return ("desc_one", [int(m.group(1))])
    m = CMD_DESC_RANGE.match(s)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        if a > b:
            a, b = b, a
        return ("desc_range", [a, b])
    return None


def repl_loop(
    page: Page,
    context: BrowserContext,
    df: pd.DataFrame,
    screenshot_dir: Path,
    csv_path: Path,
) -> None:
    """
    Основной цикл: ждём input(), выполняем команду или печатаем подсказку.
    """
    print()
    print(
        "Команды:  заполни идею N  |  заполни идеи A-B  |  описание N  |  описание A-B  |  "
        "исправь идею N  |  исправь идеи A-B  |  "
        "проверка описаний  |  выход"
    )
    print(f"Строк данных в CSV: {len(df)} (нумерация с 1).")

    while True:
        try:
            line = input("> ").strip()
        except EOFError:
            print("\nНет ввода (EOF). Выход.")
            break

        parsed = parse_command(line)
        if parsed is None:
            if line:
                print(
                    "Неизвестная команда. Примеры: «заполни идею 5», «описание 3», "
                    "«исправь идею 2», «проверка описаний», «выход»"
                )
            continue

        kind, args = parsed
        if kind == "exit":
            print("Завершение работы.")
            break

        if kind == "check_desc":
            run_check_descriptions(page, context, csv_path)
            continue

        if kind == "fix_one":
            run_fix_ideas(page, csv_path, screenshot_dir, [args[0]])
            continue

        if kind == "fix_range":
            a, b = args[0], args[1]
            run_fix_ideas(page, csv_path, screenshot_dir, list(range(a, b + 1)))
            continue

        if kind == "desc_one":
            run_fetch_descriptions(page, context, df, csv_path, [args[0]])
            continue

        if kind == "desc_range":
            a, b = args[0], args[1]
            run_fetch_descriptions(page, context, df, csv_path, list(range(a, b + 1)))
            continue

        if kind == "one":
            n = args[0]
            try:
                title, link = get_data_row(df, n)
            except IndexError as e:
                print(f"Ошибка: {e}")
                continue
            try:
                add_single_idea(page, n, title, link, screenshot_dir)
            except Exception as e:
                print(f"Ошибка при добавлении: {e}", file=sys.stderr)
            continue

        if kind == "range":
            a, b = args[0], args[1]
            for n in range(a, b + 1):
                try:
                    title, link = get_data_row(df, n)
                except IndexError as e:
                    print(f"Ошибка: {e}")
                    continue
                try:
                    add_single_idea(page, n, title, link, screenshot_dir)
                    _pause(DELAY_BETWEEN_IDEAS)
                except Exception as e:
                    print(f"Ошибка при строке {n}: {e}", file=sys.stderr)
            continue


def main() -> None:
    script_dir = Path(__file__).resolve().parent
    csv_path = script_dir / CSV_FILENAME

    if not csv_path.is_file():
        print(f"Нет файла {csv_path}", file=sys.stderr)
        sys.exit(1)

    df = load_csv(csv_path)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS, slow_mo=SLOW_MO_MS)
        ctx_kwargs: dict = {
            "viewport": {"width": 1400, "height": 900},
            "locale": "ru-RU",
        }
        if COOKIES_FILE.is_file():
            ctx_kwargs["storage_state"] = str(COOKIES_FILE)
        context = browser.new_context(**ctx_kwargs)
        page = context.new_page()
        try:
            maybe_prompt_jira_login(context, page)
            page.goto(APP_URL, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
            _pause(DELAY_AFTER_NAV)
            ensure_ideas_tab(page)
            repl_loop(page, context, df, script_dir, csv_path)
        finally:
            context.close()
            browser.close()


if __name__ == "__main__":
    main()

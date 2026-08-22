
# PROJECT_SPEC.md — Полная спецификация проекта

## 1. Название проекта

- **Название:** UPTRADE Email Generator (Генератор писем поставщикам)
- **Версия документа:** 1.0
- **Дата:** 21.08.2026
- **Описание:** Десктопное Python-приложение с графическим интерфейсом (tkinter), которое формирует персонализированные HTML-письма для поставщиков на основе выгрузки заказов из ERP-системы и справочника распределения поставщиков по менеджерам. Результат — HTML-страница с готовыми письмами (для копирования в Outlook) и Excel-отчёт для архива.

---

## 2. Итоговая постановка задачи

### 2.1 Какую проблему решает скрипт

Отдел сопровождения поставок компании UPTRADE ежедневно формирует рассылку поставщикам, заказы которых находятся в статусе «Подтверждён» (и аналогичных промежуточных статусах). Ранее это делалось вручную: аналитик фильтровал выгрузку из ERP, группировал заказы по поставщикам, сопоставлял поставщиков с менеджерами, формировал текст письма и таблицу заказов для каждого поставщика отдельно. Процесс занимал значительное время и был подвержен ошибкам.

Скрипт автоматизирует весь процесс: загрузка файлов → сопоставление → фильтрация → группировка → формирование писем → вывод в HTML и Excel.

### 2.2 Входные данные

1. **Файл заказов** (обязательный) — выгрузка из ERP-системы в формате `.xlsx` или `.csv`. Содержит все заказы за период с детализацией по строкам. Пример имени файла: `20260818_103802.xlsx`. Объём: до 55 000+ строк, 43 столбца.

2. **Файл распределения менеджеров** (опциональный) — справочник в формате `.xlsx` или `.csv`, связывающий ИНН поставщика с именем менеджера отдела сопровождения. Пример имени файла: `Распределение менеджеров.xlsx`.

### 2.3 Результат

1. **HTML-файл** — основной результат. Открывается в браузере (Chrome/Edge). Содержит по одному блоку на каждого поставщика с готовым текстом письма и таблицей заказов. Кнопки «Скопировать письмо» и «Скопировать тему» копируют содержимое в буфер обмена с HTML-форматированием, совместимым с Microsoft Outlook.

2. **Excel-файл** — дополнительный результат для архива и контроля. Содержит 4 листа: Сводка, Поставщики, Заказы, Письма.

Оба файла сохраняются в автоматически созданную папку рядом с файлом заказов.

### 2.4 Кто запускает скрипт

Аналитик отдела сопровождения поставок. Не программист. Работает на Windows. Запускает скрипт двойным кликом или через командную строку.

### 2.5 Ограничения и требования

- Работает локально, без интернета.
- Данные не покидают компьютер пользователя.
- Интерфейс на русском языке.
- Совместимость с Windows 10/11.
- Python 3.10+ (тестировалось на 3.14).
- Библиотеки: pandas, openpyxl, tkinter (встроен в Python).
- Файл заказов может содержать 55 000+ строк — скрипт должен обрабатывать их за приемлемое время (до 30 секунд).
- HTML-письмо при вставке в Outlook должно сохранять форматирование таблицы (границы, цвета, шрифты).

---

## 3. Текущее состояние проекта

### 3.1 Что уже реализовано и работает

| Функция | Статус |
|---|---|
| Графический интерфейс (4 вкладки) | ✅ Работает |
| Загрузка файла заказов (xlsx/csv) | ✅ Работает |
| Загрузка файла менеджеров (xlsx/csv) | ✅ Работает |
| Автоматическое распознавание колонок по ключевым словам | ✅ Работает |
| Сопоставление поставщиков с менеджерами по ИНН | ✅ Работает |
| Протокол ошибок сопоставления (дубли ИНН, отсутствующие поставщики) | ✅ Работает |
| Скачивание протокола ошибок в txt | ✅ Работает |
| Фильтрация по менеджеру (все / конкретный / без менеджера) | ✅ Работает |
| Фильтрация по статусам (чекбоксы, динамически из данных) | ✅ Работает |
| Статусы по умолчанию: Подтвержден, На комплектации, Скомплектован | ✅ Работает |
| Предпросмотр (количество поставщиков, заказов, писем) | ✅ Работает |
| Генерация HTML-отчёта | ✅ Работает |
| Генерация Excel-отчёта (4 листа) | ✅ Работает |
| Сортировка поставщиков по убыванию количества заказов | ✅ Работает |
| Сортировка заказов внутри письма по плановой дате (возрастание) | ✅ Работает |
| Таблица письма: 13 колонок (как в примере) | ✅ Работает |
| Логика 4 столбцов дат (прямая поставка vs РЦ) | ✅ Работает |
| Копирование письма в буфер с HTML-форматированием (Clipboard API) | ✅ Работает |
| Копирование темы письма | ✅ Работает |
| Поиск по поставщикам в HTML | ✅ Работает |
| Сворачивание/разворачивание блоков поставщиков | ✅ Работает |
| Автооткрытие HTML после генерации | ✅ Работает |
| Защита от падения при раннем вызове log() | ✅ Работает |
| Обработка ошибок с показом traceback в диалоге | ✅ Работает |

### 3.2 Что не работает или не завершено

| Функция | Статус |
|---|---|
| Колонка «Холдинг» в таблице | ⚠️ Всегда «—» (нет источника данных) |
| Колонка «Контактное лицо» в карточке поставщика | ⚠️ Всегда «—» (нет поля в выгрузке) |
| Email поставщика в карточке | ⚠️ Берётся из email менеджера (fallback) или «—» |
| Автоматическая отправка писем (SMTP) | ❌ Не реализовано |
| Интеграция с API Uptrade | ❌ Не реализовано |
| Юнит-тесты | ❌ Не написаны |
| requirements.txt | ❌ Не создан |
| Упаковка в .exe (PyInstaller) | ❌ Не сделано |

### 3.3 Что требует доработки

- Источник данных для колонки «Холдинг» (нужен справочник «Заказчик → Холдинг» или поле в выгрузке).
- Контактные лица поставщиков (нужен справочник или парсинг из комментариев).
- Возможность загрузки нескольких файлов заказов одновременно.
- Настройка текста письма через интерфейс (без редактирования кода).

---

## 4. Полная структура проекта

### Назначение файлов

| Файл | Обязательный | Описание |
|---|---|---|
| `email_generator.py` | ✅ Да | Единственный исполняемый файл. Содержит весь код: GUI, логику, генерацию HTML и Excel. |
| Файл заказов (xlsx/csv) | ✅ Да (при запуске) | Выгрузка из ERP. Пользователь выбирает через диалог. |
| Файл менеджеров (xlsx/csv) | ❌ Нет | Справочник ИНН → Менеджер. Если не загружен, все заказы попадают в группу «(без менеджера)». |
| `requirements.txt` | ❌ Нет (пока) | См. раздел 6. |

---

## 5. Полный финальный код

### 5.1 Файл: `email_generator.py`

```python
# -*- coding: utf-8 -*-
"""
UPTRADE Email Generator v1.0
Генератор писем поставщикам для отдела сопровождения поставок.
Единственный файл приложения. Запуск: python email_generator.py
"""
import os, sys, datetime, re, traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

try:
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'pandas', 'openpyxl'])
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

# ============================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================

def esc(s):
    """Экранирование HTML-спецсимволов."""
    return (str(s).replace('&', '&amp;').replace('<', '&lt;')
            .replace('>', '&gt;').replace('"', '&quot;'))


def find_col(cols, keys, exclude=()):
    """
    Поиск колонки по ключевым словам (все должны присутствовать в нижнем регистре).
    cols — список имён колонок.
    keys — список подстрок, которые ВСЕ должны быть в имени колонки.
    exclude — список подстрок, которые НЕ должны быть в имени колонки.
    Возвращает первое совпадение или None.
    """
    for c in cols:
        cl = str(c).lower()
        if all(k in cl for k in keys) and not any(e in cl for e in exclude):
            return c
    return None


def to_num(s):
    """Приведение к числовому типу с заменой ошибок на 0."""
    return pd.to_numeric(s, errors='coerce').fillna(0.0)


def fnum(x):
    """Безопасное приведение к float."""
    try:
        return float(x)
    except Exception:
        return 0.0


def fmt_sum(x):
    """Форматирование суммы: 1 234 567,89 (пробелы-разделители, запятая-десятичная)."""
    try:
        return f"{float(x):,.2f}".replace(',', ' ').replace('.', ',')
    except Exception:
        return str(x)


def fmt_date(x):
    """Форматирование даты: ДД.ММ.ГГГГ. Пустые значения → '—'."""
    try:
        if pd.isna(x):
            return '—'
        return pd.to_datetime(x).strftime('%d.%m.%Y')
    except Exception:
        return str(x) if not pd.isna(x) else '—'


def safe_str(x):
    """Безопасное приведение к строке: NaN → пустая строка."""
    return '' if pd.isna(x) else str(x).strip()


def clean_inn(x):
    """Очистка ИНН: только цифры."""
    return re.sub(r'\D', '', safe_str(x))


def to_dt(v):
    """
    Универсальный парсер даты.
    Поддерживает: datetime, pd.Timestamp, строку ISO, числовой Excel serial.
    Возвращает pd.Timestamp или pd.NaT.
    """
    if v is None:
        return pd.NaT
    if isinstance(v, (datetime.datetime, pd.Timestamp)):
        return pd.Timestamp(v)
    try:
        f = float(v)
        if 20000 < f < 80000:
            return pd.Timestamp('1899-12-30') + pd.Timedelta(days=f)
    except Exception:
        pass
    return pd.to_datetime(v, errors='coerce')


# ============================================================
# ТАБЛИЦА ПИСЬМА — ОПРЕДЕЛЕНИЕ КОЛОНОК
# ============================================================

# Порядок колонок в таблице письма (и в Excel-листе «Заказы»).
# Каждая пара: (заголовок для отображения, внутренний ключ).
TABLE_HEADERS = [
    ('Холдинг', 'holding'),
    ('ИНН Заказчика', 'inn_customer'),
    ('Название заказчика', 'customer'),
    ('ИНН Поставщика', 'inn_supplier'),
    ('Название Поставщика', 'supplier'),
    ('Номер заказа', 'num_order'),
    ('Тип поставки', 'delivery_type'),
    ('Сумма с НДС', 'sum'),
    ('Статус заказа', 'status'),
    ('Согласованная Дата поставки', 'agreed_direct'),
    ('Плановая Дата Поставки до заказчи', 'plan_cust'),
    ('Согласованная Дата поставки до РЦ', 'agreed_rc'),
    ('Плановая дата поставки до РЦ', 'plan_rc'),
]


def is_direct(r, cols_map):
    """
    Определение типа поставки.
    Возвращает True, если «Прямая поставка», False — если через РЦ.
    """
    col = cols_map.get('delivery_type')
    return safe_str(r.get(col)).strip().lower() == 'прямая поставка' if col else False


def row_plan_date(r, cols_map):
    """
    Плановая дата для сортировки заказов внутри письма.
    Для прямой поставки — «Плановая Дата Поставки до заказчи».
    Для РЦ — «Плановая дата поставки до РЦ».
    Если нужная дата пуста — берётся вторая непустая.
    Если обе пусты — pd.NaT (заказ уходит в конец таблицы).
    """
    direct = is_direct(r, cols_map)
    first = 'plan_cust' if direct else 'plan_rc'
    second = 'plan_rc' if direct else 'plan_cust'
    for key in (first, second):
        col = cols_map.get(key)
        if col:
            d = to_dt(r.get(col))
            if not pd.isna(d):
                return d
    return pd.NaT


def cell_text(r, key, cols_map):
    """
    Формирование текста ячейки таблицы для одной строки заказа.
    
    Ключевая бизнес-логика для 4 столбцов дат:
    - Если тип поставки = «Прямая поставка»:
      → «Согласованная Дата поставки» и «Плановая Дата Поставки до заказчи» показывают реальные значения.
      → «Согласованная Дата поставки до РЦ» и «Плановая дата поставки до РЦ» показывают «—».
    - Если тип поставки ≠ «Прямая поставка» (т.е. через РЦ):
      → «Согласованная Дата поставки до РЦ» и «Плановая дата поставки до РЦ» показывают реальные значения.
      → «Согласованная Дата поставки» и «Плановая Дата Поставки до заказчи» показывают «—».
    """
    if key in ('agreed_direct', 'plan_cust', 'agreed_rc', 'plan_rc'):
        direct = is_direct(r, cols_map)
        if key in ('agreed_direct', 'plan_cust') and not direct:
            return '—'
        if key in ('agreed_rc', 'plan_rc') and direct:
            return '—'
        col = cols_map.get(key)
        return fmt_date(r.get(col)) if col else '—'
    col = cols_map.get(key)
    if not col:
        return '—'
    val = r.get(col)
    if key == 'sum':
        return fmt_sum(val)
    s = safe_str(val)
    return s if s else '—'

# ============================================================
# CSS-СТИЛИ ДЛЯ HTML-ОТЧЁТА
# ============================================================

CSS_STYLES = """
body { font-family: 'Segoe UI', Tahoma, sans-serif; margin: 0; padding: 0; background: #f5f6fa; color: #2c3e50; }
.header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 20px 30px; position: sticky; top: 0; z-index: 100; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
.header h1 { margin: 0 0 15px 0; font-size: 22px; }
.header-controls { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; }
.btn { padding: 8px 16px; border: none; border-radius: 6px; cursor: pointer; font-size: 14px; font-weight: 500; transition: all 0.2s; }
.btn-primary { background: white; color: #667eea; }
.btn-primary:hover { background: #f0f0f0; }
.btn-copy { background: #3498db; color: white; }
.btn-copy:hover { background: #2980b9; }
.btn-small { padding: 5px 10px; font-size: 12px; }
.search-box { padding: 8px 14px; border: none; border-radius: 6px; width: 250px; font-size: 14px; }
.summary { background: white; margin: 20px 30px; padding: 20px; border-radius: 10px; box-shadow: 0 2px 5px rgba(0,0,0,0.05); }
.summary h2 { margin-top: 0; color: #2c3e50; font-size: 18px; }
.summary-stats { display: flex; gap: 30px; flex-wrap: wrap; }
.stat { background: #f8f9fa; padding: 12px 20px; border-radius: 8px; border-left: 4px solid #667eea; }
.stat-label { font-size: 12px; color: #7f8c8d; text-transform: uppercase; }
.stat-value { font-size: 24px; font-weight: bold; color: #2c3e50; }
.supplier-card { background: white; margin: 20px 30px; border-radius: 10px; box-shadow: 0 2px 8px rgba(0,0,0,0.08); overflow: hidden; }
.supplier-header { background: #34495e; color: white; padding: 15px 20px; cursor: pointer; display: flex; justify-content: space-between; align-items: center; }
.supplier-header:hover { background: #2c3e50; }
.supplier-header h3 { margin: 0; font-size: 16px; }
.toggle-icon { font-size: 20px; transition: transform 0.3s; }
.collapsed .toggle-icon { transform: rotate(-90deg); }
.collapsed .supplier-body { display: none; }
.supplier-body { padding: 20px; }
.supplier-info { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 15px; margin-bottom: 20px; padding-bottom: 15px; border-bottom: 1px solid #ecf0f1; }
.info-item .label { font-size: 12px; color: #7f8c8d; text-transform: uppercase; margin-bottom: 4px; }
.info-item .value { font-size: 14px; color: #2c3e50; font-weight: 500; }
.subject-line { background: #fff3cd; padding: 10px 15px; border-left: 4px solid #f39c12; margin-bottom: 15px; font-family: monospace; font-size: 14px; }
.email-actions { display: flex; gap: 10px; margin: 15px 0; }
.email-preview { background: #fafbfc; padding: 20px; border-radius: 8px; border: 1px solid #e1e4e8; overflow-x: auto; }
.status-toast { position: fixed; bottom: 30px; right: 30px; background: #27ae60; color: white; padding: 15px 25px; border-radius: 8px; box-shadow: 0 4px 15px rgba(0,0,0,0.2); opacity: 0; transition: opacity 0.3s; z-index: 1000; }
.status-toast.show { opacity: 1; }
.hidden-source { position: absolute; left: -9999px; top: -9999px; }
"""

# ============================================================
# JAVASCRIPT ДЛЯ HTML-ОТЧЁТА
# ============================================================
# Функции: сворачивание/разворачивание карточек, поиск, копирование в буфер обмена.
# Копирование использует Clipboard API с MIME-типами text/html + text/plain
# для совместимости с Microsoft Outlook (таблица вставляется с форматированием).

JS_SCRIPT = """
function toggleCard(id) { document.getElementById('card-' + id).classList.toggle('collapsed'); }
function searchSuppliers() {
    const q = document.getElementById('search-input').value.toLowerCase();
    document.querySelectorAll('.supplier-card').forEach(card => {
        card.style.display = card.innerText.toLowerCase().includes(q) ? '' : 'none';
    });
}
function expandAll() { document.querySelectorAll('.supplier-card').forEach(c => c.classList.remove('collapsed')); }
function collapseAll() { document.querySelectorAll('.supplier-card').forEach(c => c.classList.add('collapsed')); }
async function copyEmail(id) {
    const htmlEl = document.getElementById('email-html-' + id);
    const textEl = document.getElementById('email-text-' + id);
    if (!htmlEl) { showStatus('Элемент не найден', true); return; }
    const html = htmlEl.innerHTML;
    const text = textEl ? textEl.innerText : htmlEl.innerText;
    try {
        if (navigator.clipboard && window.ClipboardItem) {
            await navigator.clipboard.write([new ClipboardItem({
                'text/html': new Blob([html], {type: 'text/html'}),
                'text/plain': new Blob([text], {type: 'text/plain'})
            })]);
            showStatus('✓ Письмо скопировано с HTML-форматированием для Outlook');
        } else { throw new Error('Clipboard API недоступен'); }
    } catch (err) {
        try {
            const range = document.createRange();
            range.selectNodeContents(htmlEl);
            const sel = window.getSelection();
            sel.removeAllRanges(); sel.addRange(range);
            document.execCommand('copy');
            sel.removeAllRanges();
            showStatus('✓ Скопировано (упрощённый режим)');
        } catch (e) { showStatus('Ошибка копирования: ' + e.message, true); }
    }
}
async function copySubject(id) {
    const el = document.getElementById('email-subject-' + id);
    const text = el ? el.innerText.replace('Тема: ', '') : '';
    try { await navigator.clipboard.writeText(text); showStatus('✓ Тема скопирована'); }
    catch (e) {
        const ta = document.createElement('textarea');
        ta.value = text; document.body.appendChild(ta);
        ta.select(); document.execCommand('copy'); document.body.removeChild(ta);
        showStatus('✓ Тема скопирована');
    }
}
function showStatus(msg, isError) {
    let t = document.getElementById('status-toast');
    if (!t) { t = document.createElement('div'); t.id = 'status-toast'; t.className = 'status-toast'; document.body.appendChild(t); }
    t.textContent = msg;
    t.style.background = isError ? '#e74c3c' : '#27ae60';
    t.classList.add('show');
    clearTimeout(window._toastTimer);
    window._toastTimer = setTimeout(() => t.classList.remove('show'), 3000);
}
"""

# ============================================================
# СТИЛИ ЯЧЕЕК ТАБЛИЦЫ (inline для совместимости с Outlook)
# ============================================================

TH_STYLE = 'background-color:#1f7a1f;color:white;padding:8px 6px;text-align:center;border:1px solid #145214;font-family:Arial,sans-serif;font-size:11px;font-weight:bold;'
TD_STYLE = 'padding:6px;border:1px solid #9cc39c;font-family:Arial,sans-serif;font-size:11px;color:#2c3e50;'

# ============================================================
# ФУНКЦИИ ГЕНЕРАЦИИ HTML
# ============================================================

def build_table_html(orders_df, cols_map):
    """
    Строит HTML-таблицу заказов с inline-стилями.
    orders_df — DataFrame с заказами одного поставщика (уже отсортированный по дате).
    cols_map — словарь соответствия внутренних ключей реальным именам колонок.
    """
    th = ''.join(f'<th style="{TH_STYLE}">{esc(h)}</th>' for h, _ in TABLE_HEADERS)
    rows = []
    for _, r in orders_df.iterrows():
        tds = ''.join(f'<td style="{TD_STYLE}">{esc(cell_text(r, key, cols_map))}</td>' for _, key in TABLE_HEADERS)
        rows.append(f'<tr>{tds}</tr>')
    return (f'<table style="border-collapse:collapse;width:100%;margin-top:15px;">'
            f'<thead><tr>{th}</tr></thead><tbody>{"".join(rows)}</tbody></table>')


def build_email_html(supplier_info, orders_df, cols_map):
    """
    Формирует полный HTML-текст письма для одного поставщика.
    Содержит приветствие, основной текст и таблицу заказов.
    НЕ содержит подпись «С уважением» (убрана по требованию заказчика).
    """
    contact = safe_str(supplier_info.get('contact')) or 'Уважаемые коллеги'
    table = build_table_html(orders_df, cols_map)
    return f'''<div style="font-family:Arial,sans-serif;font-size:14px;color:#2c3e50;line-height:1.6;">
<p>Добрый день, {esc(contact)}!</p>
<p>Просьба проверить плановую дату поставки и статус на актуальность, а также уточнить, будет ли заказ отгружен в срок?</p>
<p>Если заказ уже отгружен, пожалуйста, переведите его в статус «В пути» и пришлите УПД в Контур.Диадок.</p>
<p>Если есть понимание, что заказ не успевает в согласованный срок, пожалуйста, обновите дату планируемой поставки на актуальную.</p>
{table}
</div>'''


def build_email_plain(supplier_info, orders_df, cols_map):
    """
    Формирует текстовую (plain text) версию письма.
    Используется для Excel-листа «Письма» и как fallback при копировании.
    НЕ содержит подпись «С уважением» (убрана по требованию заказчика).
    """
    contact = safe_str(supplier_info.get('contact')) or 'Уважаемые коллеги'
    lines = [f'Добрый день, {contact}!', '',
             'Просьба проверить плановую дату поставки и статус на актуальность, а также уточнить, будет ли заказ отгружен в срок?',
             '', 'Если заказ уже отгружен, пожалуйста, переведите его в статус «В пути» и пришлите УПД в Контур.Диадок.',
             '', 'Если есть понимание, что заказ не успевает в согласованный срок, пожалуйста, обновите дату планируемой поставки на актуальную.',
             '', 'ЗАКАЗЫ (по возрастанию плановой даты поставки):', '']
    for _, r in orders_df.iterrows():
        lines.append(f'  • Заказ №{cell_text(r, "num_order", cols_map)} | Заказчик: {cell_text(r, "customer", cols_map)} | '
                     f'{cell_text(r, "sum", cols_map)} руб. | статус: {cell_text(r, "status", cols_map)} | '
                     f'план до заказчика: {cell_text(r, "plan_cust", cols_map)} | план до РЦ: {cell_text(r, "plan_rc", cols_map)}')
    return '\n'.join(lines)


def generate_html_report(manager_name, suppliers_data, output_path):
    """
    Генерирует полный HTML-файл отчёта.
    
    Параметры:
      manager_name — имя менеджера (для заголовка).
      suppliers_data — список словарей, каждый содержит:
        supplier, inn, contact, email, orders_df, subject, cols_map.
      output_path — путь для сохранения HTML-файла.
    
    Структура HTML:
      - Шапка (sticky): заголовок, поиск, кнопки развернуть/свернуть.
      - Сводка: количество поставщиков, заказов, писем, дата.
      - Карточки поставщиков (по одной на поставщика):
        - Заголовок карточки: название поставщика + кол-во заказов.
        - Информация: ИНН, контактное лицо, email, менеджер.
        - Тема письма.
        - Кнопки: «Скопировать письмо», «Скопировать тему».
        - Превью письма (HTML с таблицей).
        - Скрытый plain text (для fallback-копирования).
    """
    total_orders = sum(len(s['orders_df']) for s in suppliers_data)
    cards = []
    for i, s in enumerate(suppliers_data):
        email_html = build_email_html(s, s['orders_df'], s['cols_map'])
        email_plain = build_email_plain(s, s['orders_df'], s['cols_map'])
        cards.append(f'''
<div class="supplier-card" id="card-{i}">
    <div class="supplier-header" onclick="toggleCard({i})">
        <h3>📦 {esc(s['supplier'])} <span style="font-weight:normal;opacity:0.8;font-size:13px;"> — {len(s['orders_df'])} заказ(ов)</span></h3>
        <span class="toggle-icon">▼</span>
    </div>
    <div class="supplier-body">
        <div class="supplier-info">
            <div class="info-item"><div class="label">ИНН</div><div class="value">{esc(safe_str(s.get('inn')))}</div></div>
            <div class="info-item"><div class="label">Контактное лицо</div><div class="value">{esc(safe_str(s.get('contact')) or '—')}</div></div>
            <div class="info-item"><div class="label">Email</div><div class="value">{esc(safe_str(s.get('email')) or '—')}</div></div>
            <div class="info-item"><div class="label">Менеджер</div><div class="value">{esc(manager_name)}</div></div>
        </div>
        <div class="subject-line" id="email-subject-{i}"><b>Тема:</b> {esc(s['subject'])}</div>
        <div class="email-actions">
            <button class="btn btn-copy" onclick="copyEmail({i})">📋 Скопировать письмо</button>
            <button class="btn btn-copy btn-small" onclick="copySubject({i})">📋 Скопировать тему</button>
        </div>
        <div class="email-preview" id="email-html-{i}">{email_html}</div>
        <div class="hidden-source" id="email-text-{i}">{esc(email_plain)}</div>
    </div>
</div>''')
    html = f'''<!DOCTYPE html>
<html lang="ru"><head><meta charset="UTF-8"><title>Письма поставщикам — {esc(manager_name)}</title>
<style>{CSS_STYLES}</style></head><body>
<div class="header">
    <h1>📨 Рассылка поставщикам — {esc(manager_name)}</h1>
    <div class="header-controls">
        <input type="text" class="search-box" id="search-input" placeholder="🔍 Поиск по поставщику..." oninput="searchSuppliers()">
        <button class="btn btn-primary" onclick="expandAll()">▼ Развернуть все</button>
        <button class="btn btn-primary" onclick="collapseAll()">▲ Свернуть все</button>
    </div>
</div>
<div class="summary">
    <h2>Сводка по менеджеру</h2>
    <div class="summary-stats">
        <div class="stat"><div class="stat-label">Поставщиков</div><div class="stat-value">{len(suppliers_data)}</div></div>
        <div class="stat"><div class="stat-label">Заказов</div><div class="stat-value">{total_orders}</div></div>
        <div class="stat"><div class="stat-label">Писем</div><div class="stat-value">{len(suppliers_data)}</div></div>
        <div class="stat"><div class="stat-label">Дата формирования</div><div class="stat-value" style="font-size:16px;">{datetime.datetime.now():%d.%m.%Y %H:%M}</div></div>
    </div>
</div>
{''.join(cards)}
<div id="status-toast" class="status-toast"></div>
<script>{JS_SCRIPT}</script>
</body></html>'''
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html)
    return output_path


# ============================================================
# ФУНКЦИЯ ГЕНЕРАЦИИ EXCEL
# ============================================================

def generate_excel_report(manager_name, suppliers_data, output_path):
    """
    Генерирует Excel-файл с 4 листами:
    
    Лист 1 «Сводка»: Менеджер, Кол-во поставщиков, Кол-во заказов, Кол-во писем, Дата.
    Лист 2 «Поставщики»: Менеджер, ИНН, Поставщик, Контакт, Email, Кол-во заказов, Сумма, Статус.
    Лист 3 «Заказы»: детализация каждого заказа (те же колонки, что в таблице письма).
    Лист 4 «Письма»: Менеджер, Поставщик, Email, Тема, Текст письма (plain), Кол-во заказов.
    
    Все данные в листах 2–4 отсортированы так же, как в HTML (по убыванию кол-ва заказов,
    внутри — по возрастанию плановой даты).
    """
    wb = Workbook()
    header_fill = PatternFill('solid', fgColor='667EEA')
    header_font = Font(bold=True, color='FFFFFF')
    wrap_align = Alignment(wrap_text=True, vertical='top')

    def style_header(ws):
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')

    # --- Лист 1: Сводка ---
    ws1 = wb.active
    ws1.title = 'Сводка'
    ws1.append(['Менеджер', 'Количество поставщиков', 'Количество заказов', 'Количество писем', 'Дата формирования'])
    style_header(ws1)
    total_orders = sum(len(s['orders_df']) for s in suppliers_data)
    ws1.append([manager_name, len(suppliers_data), total_orders, len(suppliers_data),
                datetime.datetime.now().strftime('%d.%m.%Y %H:%M')])
    for c in ws1.columns:
        ws1.column_dimensions[c[0].column_letter].width = 25

    # --- Лист 2: Поставщики ---
    ws2 = wb.create_sheet('Поставщики')
    ws2.append(['Менеджер', 'ИНН поставщика', 'Поставщик', 'Контактное лицо', 'Email',
                'Количество заказов', 'Сумма заказов', 'Статус формирования'])
    style_header(ws2)
    for s in suppliers_data:
        sm = fnum(s['orders_df'][s['cols_map']['sum']].astype(float).sum()) if s['cols_map'].get('sum') else 0.0
        ws2.append([manager_name, safe_str(s.get('inn')), s['supplier'], safe_str(s.get('contact')),
                    safe_str(s.get('email')), len(s['orders_df']), round(sm, 2), 'Сформировано'])
    for c in ws2.columns:
        ws2.column_dimensions[c[0].column_letter].width = 25

    # --- Лист 3: Заказы ---
    ws3 = wb.create_sheet('Заказы')
    ws3.append(['Менеджер', 'ИНН поставщика', 'Поставщик', 'ИНН Заказчика', 'Название заказчика',
                'Номер заказа', 'Тип поставки', 'Сумма с НДС', 'Статус заказа',
                'Согласованная Дата поставки', 'Плановая Дата Поставки до заказчи',
                'Согласованная Дата поставки до РЦ', 'Плановая дата поставки до РЦ'])
    style_header(ws3)
    for s in suppliers_data:
        cm = s['cols_map']
        for _, r in s['orders_df'].iterrows():
            ws3.append([manager_name, safe_str(s.get('inn')), s['supplier'],
                        cell_text(r, 'inn_customer', cm), cell_text(r, 'customer', cm),
                        cell_text(r, 'num_order', cm), cell_text(r, 'delivery_type', cm),
                        fnum(r.get(cm.get('sum'))), cell_text(r, 'status', cm),
                        cell_text(r, 'agreed_direct', cm), cell_text(r, 'plan_cust', cm),
                        cell_text(r, 'agreed_rc', cm), cell_text(r, 'plan_rc', cm)])
    for c in ws3.columns:
        ws3.column_dimensions[c[0].column_letter].width = 20

    # --- Лист 4: Письма ---
    ws4 = wb.create_sheet('Письма')
    ws4.append(['Менеджер', 'Поставщик', 'Email', 'Тема письма', 'Текст письма', 'Количество заказов'])
    style_header(ws4)
    for s in suppliers_data:
        ws4.append([manager_name, s['supplier'], safe_str(s.get('email')), s['subject'],
                    build_email_plain(s, s['orders_df'], s['cols_map']), len(s['orders_df'])])
        ws4.cell(row=ws4.max_row, column=5).alignment = wrap_align
    for col, w in zip('ABCDEF', (20, 30, 30, 45, 90, 15)):
        ws4.column_dimensions[col].width = w

    wb.save(output_path)
    return output_path

# ============================================================
# СПИСОК СТАТУСОВ (порядок отображения и значения по умолчанию)
# ============================================================

# Предопределённый порядок отображения статусов в интерфейсе.
# Статусы, отсутствующие в этом списке, но присутствующие в данных,
# добавляются в конец в алфавитном порядке.
STATUS_ORDER = [
    'Подтвержден', 'На комплектации', 'Скомплектован',
    'В работе у поставщика', 'Частично отгружен', 'В пути',
    'Частично принят на РЦ', 'Принят на РЦ', 'Отгружен с РЦ',
    'Частично доставлен', 'На складе заказчика', 'Частично получен',
    'Разделен по датам поставки', 'Получен', 'Отменен'
]

# Статусы, отмеченные галочкой по умолчанию при загрузке файла.
DEFAULT_CHECKED = {'Подтвержден', 'На комплектации', 'Скомплектован'}


# ============================================================
# ГЛАВНЫЙ КЛАСС ПРИЛОЖЕНИЯ (GUI)
# ============================================================

class App:
    """
    Главное окно приложения.
    Содержит 4 вкладки:
      1. Загрузка файлов
      2. Выбор менеджера и статусов
      3. Генерация отчётов
      4. Лог
    """

    def __init__(self, root):
        self.root = root
        root.title('UPTRADE: Генератор писем поставщикам')
        root.geometry('1200x800')
        # Состояние приложения
        self.orders_df = None       # DataFrame файла заказов
        self.managers_df = None     # DataFrame файла менеджеров
        self.orders_path = None     # Путь к файлу заказов
        self.merged_df = None       # DataFrame после сопоставления с менеджерами
        self.cols_map = {}          # Словарь: внутренний ключ → реальное имя колонки
        self.errors_text = ''       # Текст протокола ошибок
        self.output_dir = None      # Папка с результатами
        self.build_ui()

    # --------------------------------------------------------
    # ПОСТРОЕНИЕ ИНТЕРФЕЙСА
    # --------------------------------------------------------

    def build_ui(self):
        nb = ttk.Notebook(self.root)
        nb.pack(fill='both', expand=True, padx=10, pady=10)

        # === Вкладка 1: Загрузка файлов ===
        tab1 = ttk.Frame(nb, padding=15)
        nb.add(tab1, text=' 1. Загрузка файлов ')

        ttk.Label(tab1, text='ШАГ 1: Файл заказов', font=('Segoe UI', 12, 'bold')).pack(anchor='w', pady=(0, 5))
        f1 = ttk.Frame(tab1); f1.pack(fill='x', pady=5)
        self.orders_var = tk.StringVar(value='Файл не выбран')
        ttk.Entry(f1, textvariable=self.orders_var, width=80).pack(side='left', padx=(0, 5))
        ttk.Button(f1, text='Выбрать XLSX/CSV', command=self.load_orders).pack(side='left')
        self.orders_info = ttk.Label(tab1, text='', foreground='gray')
        self.orders_info.pack(anchor='w', pady=(0, 15))

        ttk.Separator(tab1, orient='horizontal').pack(fill='x', pady=10)

        ttk.Label(tab1, text='ШАГ 2: Распределение менеджеров (опционально)',
                  font=('Segoe UI', 12, 'bold')).pack(anchor='w', pady=(0, 5))
        ttk.Label(tab1,
                  text='Структура: ИНН поставщика | Название поставщика | Менеджер/Отдел | Email менеджера',
                  foreground='gray').pack(anchor='w')
        f2 = ttk.Frame(tab1); f2.pack(fill='x', pady=5)
        self.managers_var = tk.StringVar(value='Файл не выбран')
        ttk.Entry(f2, textvariable=self.managers_var, width=80).pack(side='left', padx=(0, 5))
        ttk.Button(f2, text='Выбрать XLSX/CSV', command=self.load_managers).pack(side='left')
        self.managers_info = ttk.Label(tab1, text='', foreground='gray')
        self.managers_info.pack(anchor='w', pady=(0, 15))

        ttk.Button(tab1, text='🔗 СОПОСТАВИТЬ И ПОКАЗАТЬ ОШИБКИ',
                   command=self.validate_and_match).pack(pady=10)
        self.errors_box = scrolledtext.ScrolledText(tab1, height=10, font=('Consolas', 9))
        self.errors_box.pack(fill='both', expand=True, pady=5)
        ttk.Button(tab1, text='💾 Скачать протокол ошибок',
                   command=self.download_errors).pack(pady=5)

        # === Вкладка 2: Выбор менеджера и статусов ===
        tab2 = ttk.Frame(nb, padding=15)
        nb.add(tab2, text=' 2. Выбор менеджера и статусов ')

        ttk.Label(tab2, text='Менеджер:', font=('Segoe UI', 11, 'bold')).pack(anchor='w')
        f3 = ttk.Frame(tab2); f3.pack(fill='x', pady=5)
        self.manager_var = tk.StringVar()
        self.manager_combo = ttk.Combobox(f3, textvariable=self.manager_var, width=50, state='readonly')
        self.manager_combo.pack(side='left', padx=(0, 10))
        ttk.Button(f3, text='Обновить список', command=self.refresh_managers).pack(side='left')

        ttk.Label(tab2, text='Статусы заказов для включения в письма (только отмеченные):',
                  font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(15, 5))
        self.status_vars = {}
        self.sf = ttk.Frame(tab2)
        self.sf.pack(fill='x')
        # ВАЖНО: rebuild_status_checkboxes() вызывается здесь, ДО создания log_box.
        # Метод log() защищён проверкой hasattr — см. раздел «Обработка ошибок».
        self.rebuild_status_checkboxes()

        ttk.Button(tab2, text='📊 ПОКАЗАТЬ ПРЕДПРОСМОТР', command=self.preview).pack(pady=15)
        self.preview_info = ttk.Label(tab2, text='', font=('Segoe UI', 10))
        self.preview_info.pack(anchor='w')

        # === Вкладка 3: Генерация отчётов ===
        tab3 = ttk.Frame(nb, padding=15)
        nb.add(tab3, text=' 3. Генерация отчётов ')

        ttk.Label(tab3, text='Генерация HTML и Excel',
                  font=('Segoe UI', 14, 'bold')).pack(anchor='w', pady=(0, 10))
        ttk.Label(tab3,
                  text='HTML-отчёт откроется в браузере с возможностью копирования писем в Outlook.\n'
                       'Excel-отчёт сохранится рядом для архива.',
                  foreground='gray').pack(anchor='w')
        bf = ttk.Frame(tab3); bf.pack(fill='x', pady=15)
        ttk.Button(bf, text='🌐 СГЕНЕРИРОВАТЬ HTML + EXCEL',
                   command=self.generate_reports).pack(side='left', padx=(0, 10))
        ttk.Button(bf, text='📂 Открыть папку с отчётами',
                   command=self.open_output_folder).pack(side='left')
        self.gen_log = scrolledtext.ScrolledText(tab3, height=20, font=('Consolas', 9))
        self.gen_log.pack(fill='both', expand=True, pady=10)

        # === Вкладка 4: Лог ===
        tab4 = ttk.Frame(nb, padding=15)
        nb.add(tab4, text=' Лог ')
        self.log_box = scrolledtext.ScrolledText(tab4, font=('Consolas', 9))
        self.log_box.pack(fill='both', expand=True)

        # После создания log_box — повторный вызов для записи стартовых сообщений в лог
        self.rebuild_status_checkboxes()

    # --------------------------------------------------------
    # ЛОГИРОВАНИЕ
    # --------------------------------------------------------

    def log(self, msg):
        """
        Запись сообщения во вкладку «Лог».
        ЗАЩИТА: если log_box ещё не создан (ранний вызов из build_ui),
        метод молча возвращается без ошибки.
        """
        if not hasattr(self, 'log_box'):
            return
        self.log_box.insert('end', f'[{datetime.datetime.now():%H:%M:%S}] {msg}\n')
        self.log_box.see('end')
        self.root.update_idletasks()

    # --------------------------------------------------------
    # ДИНАМИЧЕСКОЕ ПОСТРОЕНИЕ ЧЕКБОКСОВ СТАТУСОВ
    # --------------------------------------------------------

    def rebuild_status_checkboxes(self):
        """
        Перестраивает чекбоксы статусов на вкладке 2.
        Если файл заказов загружен — берёт уникальные статусы из данных.
        Иначе — использует предопределённый список STATUS_ORDER.
        Статусы из DEFAULT_CHECKED отмечаются галочкой по умолчанию.
        """
        for w in self.sf.winfo_children():
            w.destroy()
        self.status_vars = {}

        unique = []
        if self.orders_df is not None and self.cols_map.get('status'):
            unique = [str(s) for s in self.orders_df[self.cols_map['status']].unique()
                      if safe_str(s) and str(s) != 'nan']

        # Формируем упорядоченный список: сначала известные в нужном порядке, потом остальные
        statuses = [s for s in STATUS_ORDER if s in unique] if unique else list(STATUS_ORDER)
        statuses += sorted([s for s in unique if s not in STATUS_ORDER])

        for i, st in enumerate(statuses):
            var = tk.BooleanVar(value=(st in DEFAULT_CHECKED))
            ttk.Checkbutton(self.sf, text=st, variable=var).grid(
                row=i // 2, column=i % 2, sticky='w', padx=5, pady=2)
            self.status_vars[st] = var

        self.log(f'Статусы в фильтре: {", ".join(statuses)}')
        self.log(f'Отмечены по умолчанию: {", ".join(sorted(DEFAULT_CHECKED))}')

    # --------------------------------------------------------
    # ЧТЕНИЕ ФАЙЛОВ
    # --------------------------------------------------------

    def _read_file(self, p):
        """
        Читает xlsx или csv. Для csv перебирает кодировки: utf-8-sig, utf-8, cp1251.
        """
        ext = os.path.splitext(p)[1].lower()
        if ext == '.csv':
            for enc in ('utf-8-sig', 'utf-8', 'cp1251'):
                try:
                    return pd.read_csv(p, encoding=enc)
                except Exception:
                    continue
            raise ValueError('Не удалось распознать кодировку CSV')
        return pd.read_excel(p)

    def load_orders(self):
        """Загрузка файла заказов через диалог выбора файла."""
        p = filedialog.askopenfilename(
            title='Выберите файл заказов',
            filetypes=[('Excel/CSV', '*.xlsx *.xls *.csv'), ('Все', '*.*')])
        if not p:
            return
        try:
            df = self._read_file(p)
            self.orders_df = df
            self.orders_path = p
            self.orders_var.set(os.path.basename(p))
            self.orders_info.config(
                text=f'✓ Загружено: {len(df)} строк, {len(df.columns)} столбцов', foreground='green')
            self.log(f'Загружен файл заказов: {p} ({len(df)} строк)')
            self.detect_columns()
            self.rebuild_status_checkboxes()
        except Exception as e:
            messagebox.showerror('Ошибка', f'Не удалось загрузить файл:\n{e}')

    def detect_columns(self):
        """
        Автоматическое распознавание колонок файла заказов по ключевым словам.
        Результат — словарь self.cols_map: внутренний ключ → реальное имя колонки.

        Правила распознавания (find_col):
          - Все ключевые слова должны присутствовать в имени колонки (нижний регистр).
          - Слова из exclude НЕ должны присутствовать.
          - Возвращается первое совпадение в порядке колонок файла.
        """
        cols = list(self.orders_df.columns)
        self.cols_map = {
            'num_order':     find_col(cols, ['номер', 'заказ'], ['поставк']),
            'inn_customer':  find_col(cols, ['инн', 'заказчик']),
            'customer':      find_col(cols, ['название', 'заказчик']),
            'inn_supplier':  find_col(cols, ['инн', 'поставщик']),
            'supplier':      find_col(cols, ['название', 'поставщик']),
            'delivery_type': find_col(cols, ['тип', 'поставки']),
            'sum':           find_col(cols, ['сумма', 'ндс'], ['частичн', 'получен']),
            'status':        find_col(cols, ['статус', 'заказ']),
            'agreed_direct': find_col(cols, ['согласованн', 'поставки'], ['рц']),
            'agreed_rc':     find_col(cols, ['согласованн', 'дата', 'поставки', 'рц']),
            'plan_rc':       find_col(cols, ['планов', 'дата', 'рц']),
            'plan_cust':     find_col(cols, ['планов', 'заказчи']),
            'date_confirmed':find_col(cols, ['дата', 'подтвержд']),
            'holding':       find_col(cols, ['холдинг']),
            'contact':       find_col(cols, ['контакт', 'поставщик']) or find_col(cols, ['менеджер', 'поставщик']),
            'email_supplier':find_col(cols, ['email', 'поставщик']) or find_col(cols, ['почт', 'поставщик']),
        }
        self.log('Распознанные колонки:')
        for k, v in self.cols_map.items():
            self.log(f'  {k}: {v or "— не найдено"}')

    def load_managers(self):
        """Загрузка файла распределения менеджеров через диалог выбора файла."""
        p = filedialog.askopenfilename(
            title='Выберите файл распределения менеджеров',
            filetypes=[('Excel/CSV', '*.xlsx *.xls *.csv'), ('Все', '*.*')])
        if not p:
            return
        try:
            df = self._read_file(p)
            cols = list(df.columns)
            inn_col   = find_col(cols, ['инн', 'поставщик']) or find_col(cols, ['инн'])
            name_col  = find_col(cols, ['название', 'поставщик']) or find_col(cols, ['поставщик'])
            mgr_col   = (find_col(cols, ['менеджер'], ['поставщик'])
                         or find_col(cols, ['отдел', 'сопровожд'])
                         or find_col(cols, ['сопровожд'])
                         or find_col(cols, ['менеджер']))
            email_col = (find_col(cols, ['email', 'менеджер'])
                         or find_col(cols, ['почт', 'менеджер'])
                         or find_col(cols, ['email'])
                         or find_col(cols, ['почт']))

            if not inn_col:
                messagebox.showerror('Ошибка структуры',
                    f'Не найдена колонка ИНН поставщика.\nНайдено: {cols}')
                return
            if not mgr_col:
                messagebox.showerror('Ошибка структуры',
                    f'Не найдена колонка Менеджер (или Отдел сопровождения).\nНайдено: {cols}')
                return

            df['_inn']     = df[inn_col].apply(clean_inn)
            df['_manager'] = df[mgr_col].astype(str).str.strip()
            df['_name']    = df[name_col].astype(str).str.strip() if name_col else ''
            df['_email']   = df[email_col].astype(str).str.strip() if email_col else ''

            self.managers_df = df[['_inn', '_name', '_manager', '_email']].dropna(subset=['_inn']).copy()
            self.managers_var.set(os.path.basename(p))
            self.managers_info.config(
                text=f'✓ Загружено: {len(self.managers_df)} записей | Email: {"✓" if email_col else "⚠ не найден"}',
                foreground='green')
            self.log(f'Файл менеджеров: ИНН={inn_col}, Название={name_col}, '
                     f'Менеджер={mgr_col}, Email={email_col or "нет"}')
        except Exception as e:
            messagebox.showerror('Ошибка', f'Не удалось загрузить файл:\n{e}')

    # --------------------------------------------------------
    # СОПОСТАВЛЕНИЕ И ВАЛИДАЦИЯ
    # --------------------------------------------------------

    def validate_and_match(self):
        """
        Сопоставляет поставщиков из файла заказов с менеджерами по ИНН.
        Формирует протокол ошибок:
          - дубликаты ИНН в файле менеджеров;
          - поставщики без менеджера;
          - менеджеры без заказов в файле.
        Создаёт self.merged_df — копию orders_df с добавленными колонками _manager и _mgr_email.
        """
        if self.orders_df is None:
            messagebox.showwarning('Внимание', 'Сначала загрузите файл заказов.')
            return

        self.errors_box.delete('1.0', 'end')
        errors = []

        if self.managers_df is not None:
            # Проверка дубликатов ИНН
            dup = self.managers_df[
                self.managers_df['_inn'].duplicated(keep=False) & (self.managers_df['_inn'] != '')]
            if len(dup):
                errors.append(f'⚠ Дубликаты ИНН в файле менеджеров: {len(dup)} строк')
                for inn in dup['_inn'].unique()[:10]:
                    mgrs = self.managers_df[self.managers_df['_inn'] == inn]['_manager'].tolist()
                    errors.append(f'   ИНН {inn}: {mgrs}')

            orders_inn_col = self.cols_map.get('inn_supplier')
            if not orders_inn_col:
                errors.append('❌ В файле заказов не найдена колонка ИНН поставщика')
            else:
                self.orders_df['_inn_clean'] = self.orders_df[orders_inn_col].apply(clean_inn)

                # Строим словарь ИНН → менеджер
                mgr_dict = {}
                for _, r in self.managers_df.iterrows():
                    if r['_inn'] and r['_inn'] not in mgr_dict:
                        mgr_dict[r['_inn']] = {
                            'manager': r['_manager'],
                            'email': r['_email'],
                            'name': r['_name']
                        }

                matched = 0
                unmatched = set()
                for inn in self.orders_df['_inn_clean'].unique():
                    if inn in mgr_dict:
                        matched += 1
                    elif inn:
                        unmatched.add(inn)

                # Создаём merged_df
                self.merged_df = self.orders_df.copy()
                self.merged_df['_manager'] = self.merged_df['_inn_clean'].map(
                    lambda x: mgr_dict.get(x, {}).get('manager', ''))
                self.merged_df['_mgr_email'] = self.merged_df['_inn_clean'].map(
                    lambda x: mgr_dict.get(x, {}).get('email', ''))

                errors.insert(0, f'✓ Сопоставлено поставщиков: {matched}')
                errors.insert(1, f'⚠ Без менеджера: {len(unmatched)} поставщиков')

                if unmatched:
                    errors.append('\nПоставщики без менеджера (первые 20):')
                    sc = self.cols_map.get('supplier')
                    for inn in list(unmatched)[:20]:
                        nm = self.orders_df[self.orders_df['_inn_clean'] == inn][sc].iloc[0] if sc else ''
                        errors.append(f'   ИНН {inn}: {nm}')

                # Менеджеры без заказов
                used = set(self.orders_df['_inn_clean'].unique())
                unused = [r for _, r in self.managers_df.iterrows()
                          if r['_inn'] and r['_inn'] not in used]
                if unused:
                    errors.append(
                        f'\n⚠ Поставщики из файла менеджеров, отсутствующие в заказах ({len(unused)}):')
                    for r in unused[:20]:
                        errors.append(f'   {r["_manager"]} — {r["_name"]} (ИНН {r["_inn"]})')
        else:
            # Файл менеджеров не загружен
            self.merged_df = self.orders_df.copy()
            self.merged_df['_manager'] = '(без менеджера)'
            self.merged_df['_mgr_email'] = ''
            errors.append('ℹ Файл менеджеров не загружен — все заказы в группе "(без менеджера)"')

        self.errors_text = '\n'.join(errors)
        self.errors_box.insert('1.0', self.errors_text)
        self.log('Сопоставление завершено')
        self.refresh_managers()

    def download_errors(self):
        """Сохраняет протокол ошибок в txt-файл."""
        if not self.errors_text:
            messagebox.showinfo('Информация', 'Сначала выполните сопоставление.')
            return
        p = filedialog.asksaveasfilename(
            defaultextension='.txt', initialfile='протокол_ошибок.txt',
            filetypes=[('Text', '*.txt'), ('Все', '*.*')])
        if p:
            with open(p, 'w', encoding='utf-8') as f:
                f.write(self.errors_text)
            messagebox.showinfo('Готово', f'Сохранено: {p}')

    # --------------------------------------------------------
    # ВЫБОР МЕНЕДЖЕРА
    # --------------------------------------------------------

    def refresh_managers(self):
        """Обновляет выпадающий список менеджеров на основе merged_df."""
        if self.merged_df is None:
            messagebox.showwarning('Внимание', 'Сначала выполните сопоставление.')
            return
        managers = (['(ВСЕ МЕНЕДЖЕРЫ)']
                    + sorted([m for m in self.merged_df['_manager'].unique() if m])
                    + ['(БЕЗ МЕНЕДЖЕРА)'])
        self.manager_combo['values'] = managers
        if managers:
            self.manager_combo.current(0)

    # --------------------------------------------------------
    # ФИЛЬТРАЦИЯ
    # --------------------------------------------------------

    def _selected_statuses(self):
        """Возвращает список статусов, отмеченных галочкой."""
        return [s for s, v in self.status_vars.items() if v.get()]

    def get_filtered_df(self):
        """
        Фильтрует merged_df по выбранному менеджеру и отмеченным статусам.
        Возвращает отфильтрованный DataFrame.
        """
        df = self.merged_df.copy()
        manager = self.manager_var.get()

        if manager == '(БЕЗ МЕНЕДЖЕРА)':
            df = df[(df['_manager'] == '') | df['_manager'].isna()]
        elif manager != '(ВСЕ МЕНЕДЖЕРЫ)':
            df = df[df['_manager'] == manager]

        selected = self._selected_statuses()
        status_col = self.cols_map.get('status')
        if status_col and selected:
            df = df[df[status_col].astype(str).isin(selected)]

        return df

    def preview(self):
        """Показывает предпросмотр: количество поставщиков, заказов, писем."""
        if self.merged_df is None:
            messagebox.showwarning('Внимание', 'Сначала выполните сопоставление.')
            return
        if not self._selected_statuses():
            messagebox.showwarning('Внимание',
                'Не отмечен ни один статус — в письма ничего не попадёт.')
            return

        df = self.get_filtered_df()
        sc = self.cols_map.get('supplier')
        sup = df[sc].nunique() if sc else 0
        self.preview_info.config(
            text=f'Менеджер: {self.manager_var.get()}\n'
                 f'Поставщиков: {sup}\nЗаказов: {len(df)}\n'
                 f'Писем будет сформировано: {sup}',
            foreground='green')
        self.log(f'Предпросмотр: {sup} поставщиков, {len(df)} заказов')

    # --------------------------------------------------------
    # ГЕНЕРАЦИЯ ОТЧЁТОВ
    # --------------------------------------------------------

    def generate_reports(self):
        """
        Основной метод генерации.
        1. Фильтрует данные.
        2. Группирует по поставщикам.
        3. Сортирует поставщиков по убыванию кол-ва заказов.
        4. Сортирует заказы внутри каждого поставщика по плановой дате (возрастание).
        5. Генерирует HTML и Excel.
        6. Автооткрывает HTML в браузере.
        """
        if self.merged_df is None:
            messagebox.showwarning('Внимание',
                'Сначала загрузите файлы и выполните сопоставление.')
            return
        if not self._selected_statuses():
            messagebox.showwarning('Внимание',
                'Не отмечен ни один статус — в письма ничего не попадёт.')
            return

        df = self.get_filtered_df()
        if len(df) == 0:
            messagebox.showwarning('Внимание', 'Нет заказов с отмеченными статусами.')
            return

        self.gen_log.delete('1.0', 'end')
        self.gen_log.insert('end',
            f'Фильтр: {self.manager_var.get()}\n'
            f'Статусы: {", ".join(self._selected_statuses())}\n'
            f'Найдено заказов: {len(df)}\n\n')

        # Определяем папку вывода
        base = os.path.dirname(self.orders_path) or '.'
        ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        manager_safe = re.sub(r'[\\/*?:"<>|]', '_', self.manager_var.get()) or 'all'
        self.output_dir = os.path.join(base, f'Рассылка_{manager_safe}_{ts}')
        os.makedirs(self.output_dir, exist_ok=True)

        sc = self.cols_map.get('supplier')
        ic = self.cols_map.get('inn_supplier')

        # Группировка по поставщикам
        suppliers_data = []
        for sup_name, group in df.groupby(sc):
            first = group.iloc[0]
            suppliers_data.append({
                'supplier': str(sup_name),
                'inn': safe_str(first.get(ic)) if ic else '',
                'contact': (safe_str(first.get(self.cols_map.get('contact')))
                            if self.cols_map.get('contact') else ''),
                'email': ((safe_str(first.get(self.cols_map.get('email_supplier')))
                           if self.cols_map.get('email_supplier') else '')
                          or safe_str(first.get('_mgr_email'))),
                'orders_df': group,
                'subject': f'UPTRADE. Заказы в статусе "Подтвержден" ({sup_name})',
                'cols_map': self.cols_map
            })

        # Сортировка поставщиков: по убыванию количества заказов
        suppliers_data.sort(key=lambda s: len(s['orders_df']), reverse=True)

        # Сортировка заказов ВНУТРИ каждого письма: по возрастанию плановой даты
        for s in suppliers_data:
            ods = s['orders_df'].copy()
            ods['_sort_date'] = ods.apply(
                lambda r: row_plan_date(r, s['cols_map']), axis=1)
            s['orders_df'] = ods.sort_values(
                '_sort_date', na_position='last').drop(columns=['_sort_date'])

        self.gen_log.insert('end',
            f'Поставщиков для рассылки: {len(suppliers_data)}\n\n')

        # Генерация HTML
        html_path = os.path.join(self.output_dir, f'Письма_{manager_safe}.html')
        try:
            generate_html_report(self.manager_var.get(), suppliers_data, html_path)
            self.gen_log.insert('end', f'✓ HTML: {html_path}\n')
        except Exception as e:
            self.gen_log.insert('end',
                f'❌ Ошибка HTML: {e}\n{traceback.format_exc()}\n')

        # Генерация Excel
        xlsx_path = os.path.join(self.output_dir, f'Отчёт_{manager_safe}.xlsx')
        try:
            generate_excel_report(self.manager_var.get(), suppliers_data, xlsx_path)
            self.gen_log.insert('end', f'✓ Excel: {xlsx_path}\n')
        except Exception as e:
            self.gen_log.insert('end', f'❌ Ошибка Excel: {e}\n')

        self.gen_log.insert('end', f'\n✅ ГОТОВО! Папка: {self.output_dir}\n')

        # Автооткрытие HTML
        try:
            if os.name == 'nt':
                os.startfile(html_path)
        except Exception as e:
            self.gen_log.insert('end', f'(не удалось автооткрыть: {e})\n')

        messagebox.showinfo('Готово', f'Отчёты сформированы:\n{self.output_dir}')

    def open_output_folder(self):
        """Открывает папку с результатами в проводнике."""
        if self.output_dir and os.path.exists(self.output_dir):
            try:
                if os.name == 'nt':
                    os.startfile(self.output_dir)
            except Exception as e:
                messagebox.showerror('Ошибка', str(e))
        else:
            messagebox.showinfo('Информация', 'Папка с отчётами ещё не создана.')


# ============================================================
# ТОЧКА ВХОДА
# ============================================================

if __name__ == '__main__':
    try:
        root = tk.Tk()
        App(root)
        root.mainloop()
    except Exception:
        err = traceback.format_exc()
        try:
            import tkinter.messagebox as mb
            mb.showerror('Критическая ошибка', err)
        except Exception:
            print(err)
            input('Enter...')
## 6. Зависимости и окружение

### 6.1 Версия Python
- **Минимальная:** Python 3.10
- **Тестировалось на:** Python 3.14 (Windows)
- **Рекомендуемая:** Python 3.12+

### 6.2 Внешние библиотеки

| Библиотека | Версия | Назначение | Обязательная |
|---|---|---|---|
| pandas | ≥ 2.0 | Чтение Excel/CSV, фильтрация, группировка, сортировка DataFrame | ✅ Да |
| openpyxl | ≥ 3.1 | Запись Excel-файлов (.xlsx), стилизация ячеек | ✅ Да |
| tkinter | встроенная | Графический интерфейс (GUI) | ✅ Да (встроена в Python) |

### 6.3 requirements.txt

```text
# C:\Автоматищация\requirements.txt
pandas>=2.0
openpyxl>=3.1

6.4 Виртуальное окружение (рекомендуется, но не обязательно)

# Создание виртуального окружения
python -m venv venv

# Активация (Windows)
venv\Scripts\activate

# Установка зависимостей
pip install -r requirements.txt

Если виртуальное окружение не используется, скрипт автоматически установит pandas и openpyxl через pip при первом запуске (блок try/except ImportError в начале файла).

6.5 Системные зависимости
ОС: Windows 10/11 (тестировалось). Теоретически работает на Linux/macOS (tkinter кроссплатформенный), но os.startfile() для автооткрытия файлов работает только на Windows.
Браузер: Google Chrome или Microsoft Edge (для открытия HTML-отчёта и работы Clipboard API).
Microsoft Outlook: для вставки скопированных писем с сохранением форматирования.

7. Установка и запуск

7.1 Пошаговая установка

Установить Python 3.10+ с сайта python.org. При установке обязательно поставить галочку «Add Python to PATH».
Скопировать файл email_generator.py в рабочую папку (например, C:\Автоматищация\).
(Опционально) Создать requirements.txt и выполнить pip install -r requirements.txt.
Подготовить входные файлы (см. раздел 9).

7.2 Команды для запуска

# Из командной строки
cd C:\Автоматищация
python email_generator.py

# Или двойным кликом по файлу email_generator.py в проводнике Windows

7.3 Аргументы командной строки

Скрипт не принимает аргументы командной строки. Все параметры задаются через графический интерфейс.

7.4 Ожидаемый вывод
Открывается окно tkinter с 4 вкладками.
После генерации создаётся папка Рассылка_<менеджер>_<timestamp> рядом с файлом заказов.
Внутри папки: Письма_<менеджер>.html и Отчёт_<менеджер>.xlsx.
HTML-файл автоматически открывается в браузере по умолчанию.

7.5 Коды возврата

0 — нормальное завершение (закрытие окна).
Ненулевой — только при критической ошибке до создания окна (например, отсутствие Python/tkinter).
8. Конфигурация
8.1 Конфигурационные файлы
Отсутствуют. Все настройки захардкожены в коде как константы:
# Предопределённый порядок статусов
STATUS_ORDER = ['Подтвержден', 'На комплектации', 'Скомплектован', ...]

# Статусы по умолчанию (отмечены галочкой)
DEFAULT_CHECKED = {'Подтвержден', 'На комплектации', 'Скомплектован'}

# Текст письма (захардкожен в build_email_html / build_email_plain)
# Тема письма (захардкожен в generate_reports)

# Предопределённый порядок статусов
STATUS_ORDER = ['Подтвержден', 'На комплектации', 'Скомплектован', ...]

# Статусы по умолчанию (отмечены галочкой)
DEFAULT_CHECKED = {'Подтвержден', 'На комплектации', 'Скомплектован'}

# Текст письма (захардкожен в build_email_html / build_email_plain)
# Тема письма (захардкожен в generate_reports)
8.2 Переменные окружения
Не используются.
8.3 Секреты, токены, ключи
Отсутствуют. Приложение работает полностью локально, без сетевых запросов.
8.4 Значения по умолчанию

Параметр
Значение по умолчанию
Где изменить
Статусы по умолчанию
Подтвержден, На комплектации, Скомплектован
Константа DEFAULT_CHECKED
Размер окна
1200×800
root.geometry('1200x800')
Кодировка CSV
utf-8-sig → utf-8 → cp1251
Метод _read_file()
Формат даты
ДД.ММ.ГГГГ
Функция fmt_date()
Формат суммы
1 234 567,89
Функция fmt_sum()
9. Входные данные
9.1 Файл заказов (обязательный)
Формат: .xlsx или .csv
Кодировка CSV: utf-8-sig, utf-8 или cp1251 (перебираются автоматически)
Объём: до 55 000+ строк, 43 столбца
Обязательные поля (распознаются автоматически по ключевым словам):
Внутренний ключ
Ключевые слова для поиска
Пример реального имени колонки
num_order
«номер» + «заказ», без «поставк»
Номер заказа
inn_customer
«инн» + «заказчик»
ИНН Заказчика
customer
«название» + «заказчик»
Название заказчика
inn_supplier
«инн» + «поставщик»
ИНН Поставщика
supplier
«название» + «поставщик»
Название Поставщика
delivery_type
«тип» + «поставки»
Тип поставки
sum
«сумма» + «ндс», без «частичн» и «получен»
Сумма с НДС
status
«статус» + «заказ»
Статус заказа
agreed_direct
«согласованн» + «поставки», без «рц»
Согласованная Дата поставки
agreed_rc
«согласованн» + «дата» + «поставки» + «рц»
Согласованная Дата поставки до РЦ
plan_rc
«планов» + «дата» + «рц»
Плановая дата поставки до РЦ
plan_cust
«планов» + «заказчи»
Плановая Дата Поставки до заказчи
Внутренний ключ
Ключевые слова
Примечание
holding
«холдинг»
Если отсутствует — в таблице «—»
contact
«контакт» + «поставщик» или «менеджер» + «поставщик»
Если отсутствует — «Уважаемые коллеги»
email_supplier
«email» + «поставщик» или «почт» + «поставщик»
Если отсутствует — берётся email менеджера
date_confirmed
«дата» + «подтвержд»
Не используется в текущей версии фильтрации
Полный список колонок в файле заказов (43 колонки):
Номер заказа, ИНН Заказчика, Название заказчика, ИНН Поставщика, Название Поставщика, Дата Заказа, Схема подключения, Тип поставки, Номер заказа на поставку, Сумма с НДС, Сумма с НДС частичной поставки, Сумма с НДС полученного, Статус заказа, Допоставка, Дата последнего обновления, Дата В работе у поставщика, Дата Согласования сроков, Дата Отменен, Дата Подтвержден, Дата Частично отгружен, Дата В пути, Дата Частично принят на РЦ, Дата Принят на РЦ, Дата Частично доставлен, Дата На складе заказчика, Дата Частично получен, Дата Получен, Согласованная Дата поставки, Согласованная Дата поставки до РЦ, Плановая дата поставки до РЦ, Плановая Дата Поставки до заказчи, Дата довоза частичной поставки, Дата доставки на РЦ от поставщика, Дата доставки от поставщика, Номер поставки, Номер УПД, Номер ТТН, УПД МП, Адрес доставки, Комментарий к заказу, Комментарии при согласовании, Причины сдвига сроков поставки, Причины недопоставки товара.
Известные значения поля «Тип поставки»:
Прямая поставка — прямая доставка от поставщика к заказчику
РЦ Екатеринбург, РЦ Красноярск, РЦ Новосибирск, РЦ Иркутск, РЦ Таксимо, РЦ Набережные Челны, РЦ Алдан — доставка через распределительный центр
Известные значения поля «Статус заказа» (14 штук):
Отменен, Разделен по датам поставки, Получен, На складе заказчика, Принят на РЦ, Отгружен с РЦ, Подтвержден, В пути, Частично отгружен, Скомплектован, На комплектации, Частично получен, Частично доставлен, Частично принят на РЦ.
Поведение при некорректных данных:
Если файл не найден — диалог ошибки.
Если кодировка CSV не распознана — ValueError.
Если обязательная колонка не найдена — соответствующий ключ в cols_map = None, ячейки таблицы показывают «—».
9.2 Файл распределения менеджеров (опциональный)
Формат: .xlsx или .csv
Обязательные поля:
Ключевые слова
Пример реального имени
«инн» + «поставщик» или просто «инн»
ИНН Поставщика
«менеджер» (без «поставщик») или «отдел» + «сопровожд» или «сопровожд»
Отдел сопровождения
Необязательные поля:
Ключевые слова
Пример
«название» + «поставщик» или «поставщик»
Название Поставщика
«email» + «менеджер» или «почт» + «менеджер» или «email» или «почт»
(отсутствует в текущем файле)
Реальная структура файла Распределение менеджеров.xlsx:
3 колонки: ИНН Поставщика, Название Поставщика, Отдел сопровождения.
Колонка Email отсутствует — поэтому email в карточках поставщиков всегда «—».
Ключ сопоставления: ИНН Поставщика (очищенный от нецифровых символов).
Поведение при отсутствии файла: все заказы попадают в группу «(без менеджера)».
10. Выходные данные
10.1 HTML-файл (основной результат)
Имя: Письма_<менеджер_без_спецсимволов>.html
Расположение: <папка_файла_заказов>/Рассылка_<менеджер>_<YYYYMMDD_HHMMSS>/
Кодировка: UTF-8
Структура:
Шапка (sticky): заголовок, поле поиска, кнопки «Развернуть все» / «Свернуть все».
Блок сводки: количество поставщиков, заказов, писем, дата формирования.
Карточки поставщиков (по одной на поставщика), отсортированные по убыванию количества заказов.
Каждая карточка содержит: ИНН, контактное лицо, email, менеджер, тема письма, кнопки копирования, превью письма с таблицей заказов (отсортированных по возрастанию плановой даты).
10.2 Excel-файл (дополнительный результат)
Имя: Отчёт_<менеджер_без_спецсимволов>.xlsx
Расположение: та же папка, что и HTML.
Листы:
Сводка — 1 строка: менеджер, кол-во поставщиков, кол-во заказов, кол-во писем, дата.
Поставщики — по строке на поставщика: менеджер, ИНН, название, контакт, email, кол-во заказов, сумма, статус.
Заказы — по строке на заказ: те же 13 колонок, что в таблице письма.
Письма — по строке на поставщика: менеджер, поставщик, email, тема, полный текст письма (plain text), кол-во заказов.
10.3 Вывод в консоль / GUI
Вкладка «Лог» в интерфейсе: timestamp + сообщения о загрузке, распознавании колонок, сопоставлении, генерации.
Вкладка «Генерация отчётов»: прогресс генерации, пути к созданным файлам, ошибки.
Диалоговые окна: предупреждения и ошибки (messagebox).
10.4 Поведение при ошибке
Ошибка чтения файла → messagebox.showerror.
Ошибка генерации HTML/Excel → traceback в gen_log, генерация продолжается для второго файла.
Критическая ошибка (до создания окна) → traceback в диалоге или в консоли.
11. Основная логика и алгоритм
11.1 Пошаговый алгоритм работы
1. Пользователь запускает скрипт → открывается GUI.
2. Пользователь загружает файл заказов → pandas.read_excel/csv → DataFrame.
3. Автоматическое распознавание колонок (find_col по ключевым словам).
4. Динамическое построение чекбоксов статусов из уникальных значений в данных.
5. (Опционально) Пользователь загружает файл менеджеров → pandas.read_excel/csv → DataFrame.
6. Пользователь нажимает «СОПОСТАВИТЬ И ПОКАЗАТЬ ОШИБКИ»:
   a. Очищается ИНН (только цифры).
   b. Строится словарь ИНН → {manager, email, name}.
   c. Для каждой строки заказов определяется менеджер.
   d. Формируется протокол ошибок (дубли ИНН, поставщики без менеджера, менеджеры без заказов).
   e. Создаётся merged_df с колонками _manager и _mgr_email.
   f. Обновляется выпадающий список менеджеров.
7. Пользователь выбирает менеджера и отмечает статусы.
8. Пользователь нажимает «ПОКАЗАТЬ ПРЕДПРОСМОТР» → фильтрация merged_df → подсчёт поставщиков/заказов.
9. Пользователь нажимает «СГЕНЕРИРОВАТЬ HTML + EXCEL»:
   a. Фильтрация по менеджеру и статусам.
   b. Группировка по поставщику (df.groupby).
   c. Сортировка поставщиков по убыванию кол-ва заказов.
   d. Для каждого поставщика: сортировка заказов по плановой дате (возрастание).
   e. Генерация HTML (generate_html_report).
   f. Генерация Excel (generate_excel_report).
   g. Автооткрытие HTML в браузере (os.startfile).
11.2 Алгоритм распознавания колонок (find_col)
Для каждой колонки в файле:
  Привести имя к нижнему регистру.
  Если ВСЕ ключевые слова присутствуют И ни одно exclude-слово не присутствует:
    Вернуть эту колонку.
Вернуть None.
11.3 Алгоритм определения типа поставки и дат
is_direct(row):
  Если «Тип поставки» == «прямая поставка» (case-insensitive) → True
  Иначе → False

Для каждой строки в таблице:
  Если is_direct:
    agreed_direct → реальное значение из «Согласованная Дата поставки»
    plan_cust → реальное значение из «Плановая Дата Поставки до заказчи»
    agreed_rc → «—»
    plan_rc → «—»
  Иначе (РЦ):
    agreed_direct → «—»
    plan_cust → «—»
    agreed_rc → реальное значение из «Согласованная Дата поставки до РЦ»
    plan_rc → реальное значение из «Плановая дата поставки до РЦ»
11.4 Алгоритм сортировки заказов внутри письма
Для каждого заказа вычислить row_plan_date:
  Если is_direct → взять «Плановая Дата Поставки до заказчи»
  Иначе → взять «Плановая дата поставки до РЦ»
  Если пусто → попробовать вторую дату
  Если обе пусты → pd.NaT

Сортировать по row_plan_date по возрастанию, NaT в конец (na_position='last').
11.5 Алгоритм копирования в буфер обмена (JavaScript)
copyEmail(id):
  Получить innerHTML элемента email-html-{id} (HTML с inline-стилями).
  Получить innerText элемента email-text-{id} (plain text fallback).
  Попытка 1: Clipboard API
    navigator.clipboard.write([ClipboardItem({
      'text/html': Blob(html),
      'text/plain': Blob(text)
    })])
  Попытка 2 (fallback): execCommand
    Выделить содержимое htmlEl через Range.
    document.execCommand('copy').
12. Архитектура и модули
12.1 Структура (один файл)
email_generator.py
├── Вспомогательные функции (модульный уровень)
│   ├── esc()              — экранирование HTML
│   ├── find_col()         — поиск колонки по ключевым словам
│   ├── to_num()           — приведение к числу
│   ├── fnum()             — безопасный float
│   ├── fmt_sum()          — форматирование суммы
│   ├── fmt_date()         — форматирование даты
│   ├── safe_str()         — безопасная строка
│   ├── clean_inn()        — очистка ИНН
│   └── to_dt()            — универсальный парсер дат
├── Константы
│   ├── TABLE_HEADERS      — определение колонок таблицы
│   ├── CSS_STYLES         — CSS для HTML-отчёта
│   ├── JS_SCRIPT          — JavaScript для HTML-отчёта
│   ├── TH_STYLE/TD_STYLE  — inline-стили ячеек
│   ├── STATUS_ORDER       — порядок статусов
│   └── DEFAULT_CHECKED    — статусы по умолчанию
├── Функции бизнес-логики
│   ├── is_direct()        — определение типа поставки
│   ├── row_plan_date()    — плановая дата для сортировки
│   ├── cell_text()        — текст ячейки с логикой дат
│   ├── build_table_html() — HTML-таблица заказов
│   ├── build_email_html() — HTML-текст письма
│   ├── build_email_plain()— plain text письма
│   ├── generate_html_report() — генерация HTML-файла
│   └── generate_excel_report()— генерация Excel-файла
├── Класс App (GUI)
│   ├── __init__()         — инициализация состояния
│   ├── build_ui()         — построение интерфейса (4 вкладки)
│   ├── log()              — запись в лог (с защитой)
│   ├── rebuild_status_checkboxes() — динамические чекбоксы
│   ├── _read_file()       — чтение xlsx/csv
│   ├── load_orders()      — загрузка файла заказов
│   ├── detect_columns()   — распознавание колонок
│   ├── load_managers()    — загрузка файла менеджеров
│   ├── validate_and_match() — сопоставление и валидация
│   ├── download_errors()  — скачивание протокола ошибок
│   ├── refresh_managers() — обновление списка менеджеров
│   ├── _selected_statuses() — выбранные статусы
│   ├── get_filtered_df()  — фильтрация данных
│   ├── preview()          — предпросмотр
│   ├── generate_reports() — генерация отчётов
│   └── open_output_folder() — открытие папки результатов
└── Точка входа
    └── if __name__ == '__main__' — создание Tk, App, mainloop

12.2 Публичные vs вспомогательные функции
Все функции на модульном уровне являются вспомогательными (internal). Публичный API отсутствует — приложение запускается как standalone GUI.

12.3 Точка входа
if __name__ == '__main__':
    root = tk.Tk()
    App(root)
    root.mainloop()
13. Обработка ошибок
13.1 Ожидаемые ошибки и обработка
Ошибка
Где возникает
Обработка
Файл не найден
_read_file()
messagebox.showerror
Кодировка CSV не распознана
_read_file()
ValueError → messagebox.showerror
pandas/openpyxl не установлены
импорт
Автоматическая установка через pip
Колонка не найдена
detect_columns()
Ключ = None, ячейки = «—»
Файл менеджеров без ИНН/Менеджера
load_managers()
messagebox.showerror с указанием найденных колонок
Нет отмеченных статусов
preview(), generate_reports()
messagebox.showwarning
Нет заказов после фильтрации
generate_reports()
messagebox.showwarning
Ошибка генерации HTML
generate_reports()
Traceback в gen_log, генерация Excel продолжается
Ошибка генерации Excel
generate_reports()
Traceback в gen_log
os.startfile не сработал
generate_reports()
Сообщение в gen_log, не критично
Критическая ошибка до GUI
__main__
traceback в диалоге или консоли
log() вызван до создания log_box
build_ui() → rebuild_status_checkboxes()
hasattr проверка, молча возвращается
13.2 Логирование
Уровень: информационный (все события) + ошибки.
Формат: [HH:MM:SS] сообщение
Куда пишется: вкладка «Лог» в GUI (ScrolledText).
Файловый лог: отсутствует (можно добавить как доработку).
14. Тесты
14.1 Текущее состояние
Тесты отсутствуют. Проект разрабатывался итеративно через интерактивную отладку с пользователем.
14.2 Минимальный набор тестов для проверки корректности
# test_email_generator.py
import pytest
import pandas as pd
from email_generator import (
    find_col, clean_inn, fmt_sum, fmt_date, safe_str,
    is_direct, row_plan_date, cell_text, esc, to_dt
)

# --- find_col ---
def test_find_col_basic():
    cols = ['Номер заказа', 'ИНН Заказчика', 'Сумма с НДС']
    assert find_col(cols, ['номер', 'заказ']) == 'Номер заказа'
    assert find_col(cols, ['инн', 'заказчик']) == 'ИНН Заказчика'
    assert find_col(cols, ['сумма', 'ндс']) == 'Сумма с НДС'

def test_find_col_exclude():
    cols = ['Сумма с НДС', 'Сумма с НДС полученного']
    assert find_col(cols, ['сумма', 'ндс'], ['получен']) == 'Сумма с НДС'

def test_find_col_not_found():
    assert find_col(['A', 'B'], ['xyz']) is None

# --- clean_inn ---
def test_clean_inn():
    assert clean_inn('7722753969') == '7722753969'
    assert clean_inn(' 77 22 75 39 69 ') == '7722753969'
    assert clean_inn(None) == ''
    assert clean_inn(float('nan')) == ''

# --- fmt_sum ---
def test_fmt_sum():
    assert fmt_sum(1234567.89) == '1 234 567,89'
    assert fmt_sum(0) == '0,00'

# --- fmt_date ---
def test_fmt_date():
    assert fmt_date('2026-08-12 00:00:00') == '12.08.2026'
    assert fmt_date(None) == '—'
    assert fmt_date(float('nan')) == '—'

# --- is_direct ---
def test_is_direct():
    row = {'Тип поставки': 'Прямая поставка'}
    cols_map = {'delivery_type': 'Тип поставки'}
    assert is_direct(row, cols_map) == True

def test_is_direct_rc():
    row = {'Тип поставки': 'РЦ Екатеринбург'}
    cols_map = {'delivery_type': 'Тип поставки'}
    assert is_direct(row, cols_map) == False

# --- cell_text (логика дат) ---
def test_cell_text_direct_dates():
    row = {
        'Тип поставки': 'Прямая поставка',
        'Согласованная Дата поставки': '2026-05-10',
        'Плановая Дата Поставки до заказчи': '2026-05-10',
        'Согласованная Дата поставки до РЦ': '2026-05-15',
        'Плановая дата поставки до РЦ': '2026-05-15',
    }
    cols_map = {
        'delivery_type': 'Тип поставки',
        'agreed_direct': 'Согласованная Дата поставки',
        'plan_cust': 'Плановая Дата Поставки до заказчи',
        'agreed_rc': 'Согласованная Дата поставки до РЦ',
        'plan_rc': 'Плановая дата поставки до РЦ',
    }
    assert cell_text(row, 'agreed_direct', cols_map) == '10.05.2026'
    assert cell_text(row, 'plan_cust', cols_map) == '10.05.2026'
    assert cell_text(row, 'agreed_rc', cols_map) == '—'
    assert cell_text(row, 'plan_rc', cols_map) == '—'

def test_cell_text_rc_dates():
    row = {
        'Тип поставки': 'РЦ Алдан',
        'Согласованная Дата поставки': '2026-05-10',
        'Плановая Дата Поставки до заказчи': '2026-05-10',
        'Согласованная Дата поставки до РЦ': '2026-05-25',
        'Плановая дата поставки до РЦ': '2026-05-25',
    }
    cols_map = {
        'delivery_type': 'Тип поставки',
        'agreed_direct': 'Согласованная Дата поставки',
        'plan_cust': 'Плановая Дата Поставки до заказчи',
        'agreed_rc': 'Согласованная Дата поставки до РЦ',
        'plan_rc': 'Плановая дата поставки до РЦ',
    }
    assert cell_text(row, 'agreed_direct', cols_map) == '—'
    assert cell_text(row, 'plan_cust', cols_map) == '—'
    assert cell_text(row, 'agreed_rc', cols_map) == '25.05.2026'
    assert cell_text(row, 'plan_rc', cols_map) == '25.05.2026'

# --- esc ---
def test_esc():
    assert esc('<script>') == '&lt;script&gt;'
    assert esc('ООО "Тест"') == 'ООО &quot;Тест&quot;'
14.3 Как запустить тесты

pip install pytest
pytest test_email_generator.py -v

14.4 Сценарии, которые стоит покрыть дополнительно
Интеграционный тест: загрузка реального файла → генерация HTML → проверка наличия всех поставщиков.
Тест сортировки: заказы с разными датами → проверка порядка.
Тест сопоставления: файл заказов + файл менеджеров → проверка merged_df.
Тест пустых данных: файл без заказов → корректное предупреждение.
15. Примеры использования
15.1 Минимальный пример (ежедневная рассылка)
Запустить python email_generator.py.
Вкладка 1 → «Выбрать XLSX/CSV» → выбрать файл заказов.
Вкладка 1 → «Выбрать XLSX/CSV» → выбрать Распределение менеджеров.xlsx.
Нажать «🔗 СОПОСТАВИТЬ И ПОКАЗАТЬ ОШИБКИ».
Вкладка 2 → выбрать менеджера (например, «Кашкин Тимофей»).
Статусы: оставить по умолчанию (Подтвержден, На комплектации, Скомплектован).
Нажать «📊 ПОКАЗАТЬ ПРЕДПРОСМОТР» → убедиться в количестве.
Вкладка 3 → нажать «🌐 СГЕНЕРИРОВАТЬ HTML + EXCEL».
HTML откроется в браузере → найти нужного поставщика → «📋 Скопировать письмо» → вставить в Outlook.
15.2 Пример входных данных
Файл заказов (фрагмент):

| Номер заказа | ИНН Заказчика | Название заказчика | ИНН Поставщика | Название Поставщика | Тип поставки | Сумма с НДС | Статус заказа | Согласованная Дата поставки | Плановая Дата Поставки до заказчи | Согласованная Дата поставки до РЦ | Плановая дата поставки до РЦ |
| 560526001837 | 4205049090 | КРУ Бачатский угольный разрез | 2465283556 | ООО "Тета-сервис" | Прямая поставка | 71699,92 | Подтвержден | 10.05.2026 | 10.05.2026 | | |
| 251226000294 | 1402046085 | АО ПОЛЮС АЛДАН | 7224082436 | ООО МК «ЮНИОН» | РЦ Алдан | 124855,78 | Подтвержден | | | 25.05.2026 | 25.05.2026 |
| 009726000177 | 0313003232 | ООО "ГОК "КЕДРОВСКИЙ" | 2465283556 | ООО "Тета-сервис" | РЦ Новосибирск | 27906,28 | Подтвержден | | | 01.06.2026 | 01.06.2026 |

Файл менеджеров (фрагмент):

| ИНН Поставщика | Название Поставщика | Отдел сопровождения |
| 2465283556 | ООО "Тета-сервис" | Любутов Дмитрий |
| 7224082436 | ООО МК «ЮНИОН» | Любутов Дмитрий |
| 7722753969 | ООО "ВсеИнструменты.ру" | Горявина Наталья |

15.3 Пример выходных данных
HTML-карточка поставщика (упрощённо):

<div class="supplier-card" id="card-0">
  <div class="supplier-header">📦 ООО "Тета-сервис" — 2 заказ(ов)</div>
  <div class="supplier-body">
    <div class="subject-line">Тема: UPTRADE. Заказы в статусе "Подтвержден" (ООО "Тета-сервис")</div>
    <div class="email-preview">
      <p>Добрый день, Уважаемые коллеги!</p>
      <p>Просьба проверить плановую дату поставки...</p>
      <table>
        <tr><th>Холдинг</th><th>ИНН Заказчика</th>...<th>Плановая дата поставки до РЦ</th></tr>
        <tr><td>—</td><td>4205049090</td><td>КРУ Бачатский...</td><td>2465283556</td><td>ООО "Тета-сервис"</td><td>560526001837</td><td>Прямая поставка</td><td>71 699,92</td><td>Подтвержден</td><td>10.05.2026</td><td>10.05.2026</td><td>—</td><td>—</td></tr>
        <tr><td>—</td><td>0313003232</td><td>ООО "ГОК..."</td><td>2465283556</td><td>ООО "Тета-сервис"</td><td>009726000177</td><td>РЦ Новосибирск</td><td>27 906,28</td><td>Подтвержден</td><td>—</td><td>—</td><td>01.06.2026</td><td>01.06.2026</td></tr>
      </table>
    </div>
  </div>
</div>

16. Принятые проектные решения
16.1 Почему выбраны именно такие библиотеки
Решение
Обоснование
pandas
Стандарт де-факто для работы с табличными данными в Python. Группировка, фильтрация, сортировка — в 1 строку кода.
openpyxl
Единственная библиотека для записи .xlsx с поддержкой стилей.
tkinter
Встроен в Python, не требует установки. Достаточно для простого GUI с вкладками.
Один файл
Максимальная простота развёртывания для нетехнического пользователя. Один файл → один python file.py.
16.2 Почему такая структура
Один файл — пользователь не программист. Ему проще заменить один файл, чем разбираться в пакетах и импортах.
Всё в одном классе App — состояние GUI и бизнес-логика связаны. Для данного масштаба (1 файл, ~700 строк) это приемлемо.
Функции бизнес-логики на модульном уровне — можно тестировать отдельно от GUI.
16.3 Альтернативы, которые рассматривались
Альтернатива
Почему не выбрана
PyQt5/PySide6
Тяжёлая зависимость, сложнее установить.
Flask/FastAPI (веб-интерфейс)
Требует браузера + сервера, сложнее для пользователя.
openpyxl для чтения
Медленнее pandas на больших файлах (55K строк).
xlrd
Не поддерживает .xlsx в новых версиях.
PyInstaller (.exe)
Пока не требуется, но возможно в будущем.
16.4 Компромиссы
Нет юнит-тестов — проект разрабатывался итеративно с пользователем. Тесты добавлены в спецификации как рекомендация.
Нет конфигурационного файла — текст письма и список статусов захардкожены. Для текущего масштаба (1 отдел, 5 менеджеров) это приемлемо.
Нет логирования в файл — только GUI-лог. Для ежедневного использования достаточно.
Email поставщика берётся из email менеджера — в файле менеджеров нет колонки email поставщика. Это известное ограничение.
16.5 Договорённости из переписки
Таблица письма должна содержать ровно 13 колонок в порядке из скриншота-примера.
Подпись «С уважением, Отдел сопровождения поставок UPTRADE» убрана из HTML-письма (но осталась в plain text для Excel — это баг, см. раздел 17).
Кнопки «Печать» и «Скопировать все письма» убраны из HTML.
Сортировка поставщиков — по убыванию количества заказов.
Сортировка заказов внутри письма — по возрастанию плановой даты.
Статусы по умолчанию: Подтвержден, На комплектации, Скомплектован.
Список статусов строится динамически из данных.
Файл менеджеров использует колонку «Отдел сопровождения» вместо «Менеджер».
17. Известные проблемы и ограничения
17.1 Известные баги
№
Описание
Приоритет
Статус
1
Plain text письма (Excel-лист «Письма») всё ещё содержит подпись «С уважением...», хотя HTML-версия — нет.
Низкий
Открыт
2
Колонка «Холдинг» всегда «—» — нет источника данных.
Средний
Открыт (нужен справочник)
3
Колонка «Контактное лицо» всегда «—» — нет поля в выгрузке.
Средний
Открыт (нужен справочник)
4
Email поставщика в карточке всегда «—» — в файле менеджеров нет email.
Низкий
Открыт
5
Папка называется C:\Автоматищация (опечатка в имени папки на диске пользователя).
Косметический
Не исправлять (имя на диске)
17.2 Ограничения по производительности
55 000 строк обрабатываются за ~10–30 секунд (зависит от машины).
Генерация HTML для 200+ поставщиков может занять 5–10 секунд.
apply(lambda r: row_plan_date(...), axis=1) — построчная операция, медленнее векторизованных. Для 55K строк приемлемо.
17.3 Ограничения по данным
Файл заказов должен содержать колонки с русскоязычными названиями (поиск по ключевым словам).
ИНН должен быть числовым или приводимым к числовому (очищается от нецифр).
Даты должны быть в формате, распознаваемом pd.to_datetime или Excel serial (20000–80000).
17.4 Что может сломаться
Если ERP изменит названия колонок — find_col не найдёт их. Нужно обновить ключевые слова.
Если появится новый формат даты — to_dt не распознает. Нужно добавить парсер.
Если браузер не поддерживает Clipboard API — fallback на execCommand (работает в Chrome/Edge).
Если Python установлен без tkinter (редко на Windows, возможно на Linux) — скрипт не запустится.
17.5 Что пока не поддерживается
Автоматическая отправка писем (SMTP).
Интеграция с API Uptrade.
Настройка текста письма через GUI.
Множественные файлы заказов одновременно.
Английский язык интерфейса.
Сохранение настроек между запусками.
18. Требования к будущей реализации с нуля
18.1 Обязательно реализовать
GUI с 4 вкладками (tkinter).
Загрузка xlsx/csv файлов заказов и менеджеров.
Автоматическое распознавание колонок по ключевым словам.
Сопоставление поставщиков с менеджерами по ИНН.
Протокол ошибок сопоставления.
Фильтрация по менеджеру и статусам.
Динамические чекбоксы статусов из данных.
Статусы по умолчанию: Подтвержден, На комплектации, Скомплектован.
Группировка по поставщикам, один поставщик = одно письмо.
Сортировка поставщиков по убыванию кол-ва заказов.
Сортировка заказов по возрастанию плановой даты.
Таблица письма: 13 колонок в точном порядке.
Логика 4 столбцов дат (прямая vs РЦ).
Генерация HTML с inline-стилями для Outlook.
Копирование в буфер с HTML-форматированием (Clipboard API + fallback).
Генерация Excel с 4 листами.
Автооткрытие HTML после генерации.
Защита log() от вызова до создания log_box.
Обработка критических ошибок в __main__.
18.2 Желательно реализовать
Юнит-тесты (см. раздел 14).
requirements.txt.
Справочник «Заказчик → Холдинг».
Справочник «Поставщик → Контактное лицо».
Email поставщика в файле менеджеров.
Убрать подпись из plain text (баг #1).
Логирование в файл.
Сохранение последних настроек.
18.3 Не нужно реализовывать
SMTP-отправка писем.
Веб-интерфейс.
Интеграция с API Uptrade.
Многоязычность.
Упаковка в .exe (пока не запрошено).
18.4 Критерии готовности
Скрипт запускается без ошибок на чистой машине с Python 3.10+.
Загружается файл заказов (55K строк) без падений.
Загружается файл менеджеров, сопоставление работает.
HTML генерируется, открывается в браузере.
Кнопка «Скопировать письмо» копирует HTML с форматированием.
Вставка в Outlook сохраняет таблицу с границами и цветами.
Excel генерируется с 4 листами.
Все 20 пунктов чеклиста (раздел 20) пройдены.
18.5 Критерии приёмки
Пользователь (аналитик отдела сопровождения) может самостоятельно выполнить полный цикл: загрузка → сопоставление → генерация → копирование → вставка в Outlook — без обращения к разработчику.
19. Инструкция для нового ассистента
19.1 С чего начать
Прочитать этот документ целиком.
Создать файл email_generator.py и последовательно реализовать блоки в порядке из раздела 12.
Начать с вспомогательных функций (они не зависят от GUI и легко тестируются).
Затем константы (TABLE_HEADERS, CSS, JS, STATUS_ORDER).
Затем функции бизнес-логики (build_table_html, build_email_html, generate_*).
Затем класс App (GUI).
Затем точку входа.
19.2 Порядок создания модулей/файлов

1. email_generator.py — единственный файл, создавать целиком.
2. requirements.txt — 2 строки.
3. test_email_generator.py — тесты (опционально, но рекомендуется).

19.3 Что проверить после реализации
python email_generator.py — окно открывается без ошибок.
Загрузить тестовый файл заказов — колонки распознаны (вкладка «Лог»).
Загрузить файл менеджеров — сопоставление прошло, протокол ошибок отображается.
Выбрать менеджера, отметить статусы — предпросмотр показывает корректные числа.
Сгенерировать отчёты — HTML и Excel созданы, HTML открылся в браузере.
В HTML: поставщики отсортированы по убыванию заказов, заказы внутри — по возрастанию даты.
Таблица содержит 13 колонок, даты корректны (прямая vs РЦ).
«Скопировать письмо» → вставить в Outlook → таблица с форматированием.
Excel: 4 листа, данные совпадают с HTML.
19.4 Команды для проверки

# Запуск
python email_generator.py

# Тесты (если созданы)
pytest test_email_generator.py -v

# Проверка синтаксиса
python -m py_compile email_generator.py

19.5 Вопросы, которые нельзя игнорировать
Колонка «Холдинг» — откуда брать данные? Без ответа колонка будет «—».
Контактные лица поставщиков — откуда брать? Без ответа будет «Уважаемые коллеги».
Email поставщиков — добавить колонку в файл менеджеров? Без этого email в карточках пустой.
Подпись в plain text — убрать или оставить? Сейчас inconsistently: убрана из HTML, есть в plain text.
Новые статусы — если в ERP появятся новые статусы, скрипт подхватит их автоматически (динамические чекбоксы), но нужно ли добавлять их в DEFAULT_CHECKED?
20. Контрольный чеклист
№
Пункт
Статус
1
Python 3.10+ установлен, python --version работает
☐
2
pip install pandas openpyxl выполняется без ошибок
☐
3
python email_generator.py открывает окно без ошибок
☐
4
Окно содержит 4 вкладки с правильными названиями
☐
5
Загрузка файла заказов (xlsx) работает
☐
6
Загрузка файла заказов (csv, cp1251) работает
☐
7
Колонки распознаются автоматически (видно в Логе)
☐
8
Чекбоксы статусов строятся динамически из данных
☐
9
По умолчанию отмечены: Подтвержден, На комплектации, Скомплектован
☐
10
Загрузка файла менеджеров работает
☐
11
Сопоставление по ИНН работает
☐
12
Протокол ошибок отображается (дубли, без менеджера, без заказов)
☐
13
Скачивание протокола ошибок в txt работает
☐
14
Выпадающий список менеджеров обновляется после сопоставления
☐
15
Предпросмотр показывает корректные числа
☐
16
Генерация HTML создаёт файл и открывает в браузере
☐
17
Генерация Excel создаёт файл с 4 листами
☐
18
Поставщики в HTML отсортированы по убыванию кол-ва заказов
☐
19
Заказы внутри письма отсортированы по возрастанию плановой даты
☐
20
Таблица содержит 13 колонок в правильном порядке
☐
21
Прямая поставка: даты в колонках 10-11, прочерки в 12-13
☐
22
РЦ поставка: прочерки в колонках 10-11, даты в 12-13
☐
23
Кнопка «Скопировать письмо» копирует HTML в буфер
☐
24
Вставка в Outlook сохраняет форматирование таблицы
☐
25
Кнопка «Скопировать тему» работает
☐
26
Поиск по поставщикам в HTML работает
☐
27
Сворачивание/разворачивание карточек работает
☐
28
Кнопки «Печать» и «Скопировать все» отсутствуют
☐
29
Подпись «С уважением» отсутствует в HTML-письме
☐
30
log() не падает при раннем вызове (hasattr защита)
☐
31
Критическая ошибка показывает traceback в диалоге
☐
32
Файл заказов 55K строк обрабатывается за < 60 секунд
☐
21. Открытые вопросы и недостающая информация
№
Вопрос
Почему важно
Значение по умолчанию
1
Откуда брать данные для колонки «Холдинг»?
Без этого колонка всегда «—», таблица неполная по сравнению с образцом.
«—» (пусто). Если появится справочник «Заказчик → Холдинг» — добавить как третий входной файл или колонку в файле заказов.
2
Откуда брать контактные лица поставщиков?
Без этого все письма начинаются с «Уважаемые коллеги» вместо персонального обращения.
«Уважаемые коллеги». Если появится справочник «Поставщик → Контакт» — добавить аналогично.
3
Добавить ли колонку Email поставщика в файл менеджеров?
Без этого email в карточках поставщиков всегда «—».
Пусто. Рекомендуется добавить 4-ю колонку в Распределение менеджеров.xlsx.
4
Убрать ли подпись из plain text (Excel-лист «Письма»)?
Сейчас inconsistently: HTML без подписи, plain text с подписью.
Оставить как есть до явного указания.
5
Нужно ли сохранять настройки между запусками (последний менеджер, статусы)?
Удобство для ежедневного использования.
Не сохранять. Каждый запуск — чистый старт.
6
Нужна ли упаковка в .exe (PyInstaller)?
Упростит развёртывание для пользователей без Python.
Не требуется сейчас. Добавить по запросу.
7
Какой максимальный объём файла заказов ожидается в будущем?
Влияет на выбор архитектуры (chunked reading, оптимизация).
Текущий предел ~55K строк. Если > 200K — потребуется оптимизация apply().
8
Нужен ли английский язык интерфейса?
Масштабируемость на другие офисы.
Только русский.
9
Файл менеджеров: колонка называется «Отдел сопровождения», а не «Менеджер». Это навсегда?
Влияет на find_col ключевые слова.
Да, текущее название «Отдел сопровождения» поддерживается.
10
Нужно ли логирование в файл (не только GUI)?
Для отладки проблем у пользователей.
Нет. Добавить по запросу.
Конец документа PROJECT_SPEC.md
Версия 1.0 | 21.08.2026


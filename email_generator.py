# -*- coding: utf-8 -*-
"""
UPTRADE Email Generator v1.0
Генератор писем поставщикам для отдела сопровождения поставок.
Единственный файл приложения. Запуск: python email_generator.py
"""
import os
import sys
import datetime
import re
import traceback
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
.collapsed .supplier-body { display: none; }
.collapsed .toggle-icon { transform: rotate(-90deg); }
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
    """
    total_orders = sum(len(s['orders_df']) for s in suppliers_data)
    cards = []
    for i, s in enumerate(suppliers_data):
        email_html = build_email_html(s, s['orders_df'], s['cols_map'])
        email_plain = build_email_plain(s, s['orders_df'], s['cols_map'])
        cards.append(f'''
<div class="supplier-card" id="card-{i}">
    <div class="supplier-header" onclick="toggleCard({i})">
        <h3>📦 {esc(s['supplier'])} <span style="font-weight:normal;opacity:0.8;font-size:13px;"> — {len(s["orders_df"])} заказ(ов)</span></h3>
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
    Лист 1 «Сводка», Лист 2 «Поставщики», Лист 3 «Заказы», Лист 4 «Письма».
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

STATUS_ORDER = [
    'Подтвержден', 'На комплектации', 'Скомплектован',
    'В работе у поставщика', 'Частично отгружен', 'В пути',
    'Частично принят на РЦ', 'Принят на РЦ', 'Отгружен с РЦ',
    'Частично доставлен', 'На складе заказчика', 'Частично получен',
    'Разделен по датам поставки', 'Получен', 'Отменен'
]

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
        Формирует протокол ошибок.
        """
        if self.orders_df is None:
            messagebox.showwarning('Внимание', 'Сначала загрузите файл заказов.')
            return

        self.errors_box.delete('1.0', 'end')
        errors = []

        if self.managers_df is not None:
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

                used = set(self.orders_df['_inn_clean'].unique())
                unused = [r for _, r in self.managers_df.iterrows()
                          if r['_inn'] and r['_inn'] not in used]
                if unused:
                    errors.append(
                        f'\n⚠ Поставщики из файла менеджеров, отсутствующие в заказах ({len(unused)}):')
                    for r in unused[:20]:
                        errors.append(f'   {r["_manager"]} — {r["_name"]} (ИНН {r["_inn"]})')
        else:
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

        base = os.path.dirname(self.orders_path) or '.'
        ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        manager_safe = re.sub(r'[\\/*?:"<>|]', '_', self.manager_var.get()) or 'all'
        self.output_dir = os.path.join(base, f'Рассылка_{manager_safe}_{ts}')
        os.makedirs(self.output_dir, exist_ok=True)

        sc = self.cols_map.get('supplier')
        ic = self.cols_map.get('inn_supplier')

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

        suppliers_data.sort(key=lambda s: len(s['orders_df']), reverse=True)

        for s in suppliers_data:
            ods = s['orders_df'].copy()
            ods['_sort_date'] = ods.apply(
                lambda r: row_plan_date(r, s['cols_map']), axis=1)
            s['orders_df'] = ods.sort_values(
                '_sort_date', na_position='last').drop(columns=['_sort_date'])

        self.gen_log.insert('end',
            f'Поставщиков для рассылки: {len(suppliers_data)}\n\n')

        html_path = os.path.join(self.output_dir, f'Письма_{manager_safe}.html')
        try:
            generate_html_report(self.manager_var.get(), suppliers_data, html_path)
            self.gen_log.insert('end', f'✓ HTML: {html_path}\n')
        except Exception as e:
            self.gen_log.insert('end',
                f'❌ Ошибка HTML: {e}\n{traceback.format_exc()}\n')

        xlsx_path = os.path.join(self.output_dir, f'Отчёт_{manager_safe}.xlsx')
        try:
            generate_excel_report(self.manager_var.get(), suppliers_data, xlsx_path)
            self.gen_log.insert('end', f'✓ Excel: {xlsx_path}\n')
        except Exception as e:
            self.gen_log.insert('end', f'❌ Ошибка Excel: {e}\n')

        self.gen_log.insert('end', f'\n✅ ГОТОВО! Папка: {self.output_dir}\n')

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

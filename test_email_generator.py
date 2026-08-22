# -*- coding: utf-8 -*-
"""
Тесты для email_generator.py
Минимальный набор тестов из раздела 14 спецификации.
Запуск: pytest test_email_generator.py -v
"""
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


# --- to_dt ---
def test_to_dt():
    assert pd.isna(to_dt(None))
    assert pd.isna(to_dt(float('nan')))
    assert to_dt('2026-08-12') == pd.Timestamp('2026-08-12')
    # Excel serial date (45000 = 2023-03-15)
    assert to_dt(45000) == pd.Timestamp('2023-03-15')

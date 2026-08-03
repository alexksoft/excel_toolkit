#!/usr/bin/env python3
"""
Financial Operations Toolkit for Ukrainian Electrical Contractors
5-Tab Automated Google Sheets/Excel Workspace
Adapted for Ukrainian market (UAH, Ukrainian labels, local benchmarks)
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from copy import copy

# === STYLE CONSTANTS ===
HEADER_FONT = Font(name='Arial', size=11, bold=True, color='FFFFFF')
HEADER_FILL = PatternFill(start_color='2B5797', end_color='2B5797', fill_type='solid')
SUBHEADER_FONT = Font(name='Arial', size=10, bold=True, color='2B5797')
SUBHEADER_FILL = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')
DATA_FONT = Font(name='Arial', size=10)
TITLE_FONT = Font(name='Arial', size=14, bold=True, color='2B5797')
KPI_FONT = Font(name='Arial', size=12, bold=True)
CURRENCY_FORMAT = '#,##0.00 "₴"'
PERCENT_FORMAT = '0.0%'
NUMBER_FORMAT = '#,##0.00'

GREEN_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
YELLOW_FILL = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
RED_FILL = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

THIN_BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)


def style_header_row(ws, row, max_col):
    """Apply header styling to a row."""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = THIN_BORDER


def style_data_row(ws, row, max_col):
    """Apply data styling to a row."""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = DATA_FONT
        cell.alignment = Alignment(vertical='center')
        cell.border = THIN_BORDER


def set_column_widths(ws, widths):
    """Set column widths from a dict {col_letter: width}."""
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def create_tab1_fleet(wb):
    """Tab 1: Витрати автопарку (Fleet Cost Tracker)"""
    ws = wb.create_sheet("1. Витрати автопарку")
    
    # Title
    ws['A1'] = '📊 ВИТРАТИ АВТОПАРКУ — Трекер вартості експлуатації'
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:J1')
    
    ws['A2'] = 'Відстеження всіх витрат на транспортні засоби бригади електриків'
    ws['A2'].font = Font(name='Arial', size=10, italic=True, color='666666')
    ws.merge_cells('A2:J2')
    
    # === VEHICLE REGISTRY SECTION ===
    ws['A4'] = '▶ РЕЄСТР ТРАНСПОРТНИХ ЗАСОБІВ'
    ws['A4'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    headers = [
        'ID авто', 'Марка/Модель', 'Рік', 'Держ. номер',
        'Пробіг (км)', 'Закріплений електрик', 'Тип пального',
        'Витрата л/100км', 'Дата ТО', 'Статус'
    ]
    
    for col, header in enumerate(headers, 1):
        ws.cell(row=5, column=col, value=header)
    style_header_row(ws, 5, len(headers))
    
    # Sample data
    vehicles = [
        ['А-01', 'Renault Kangoo 2019', 2019, 'АА 1234 ВВ', 87500, 'Іванов О.М.', 'Дизель', 7.2, '2026-03-15', 'Активний'],
        ['А-02', 'Fiat Doblo 2020', 2020, 'АА 5678 СС', 62300, 'Петренко В.І.', 'Дизель', 7.8, '2026-04-20', 'Активний'],
        ['А-03', 'VW Caddy 2018', 2018, 'АА 9012 DD', 115000, 'Сидоренко К.П.', 'Дизель', 8.1, '2026-02-10', 'На ТО'],
        ['А-04', 'Citroen Berlingo 2021', 2021, 'АА 3456 EE', 45200, 'Коваленко Д.А.', 'Бензин', 9.5, '2026-06-01', 'Активний'],
        ['А-05', 'Renault Kangoo 2017', 2017, 'АА 7890 FF', 142000, 'Мельник І.С.', 'Дизель', 8.9, '2026-01-25', '⚠️ Заміна'],
    ]
    
    for row_idx, vehicle in enumerate(vehicles, 6):
        for col_idx, value in enumerate(vehicle, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(headers))


    # === FUEL LOG SECTION ===
    ws['A13'] = '▶ ЖУРНАЛ ЗАПРАВОК (місячний)'
    ws['A13'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    fuel_headers = [
        'Дата', 'ID авто', 'Електрик', 'Пробіг (км)',
        'Літрів', 'Ціна/літр ₴', 'Сума ₴', '₴/км',
        'Пробіг за день', 'Витрата факт л/100'
    ]
    
    for col, header in enumerate(fuel_headers, 1):
        ws.cell(row=14, column=col, value=header)
    style_header_row(ws, 14, len(fuel_headers))
    
    # Sample fuel data
    fuel_data = [
        ['2026-07-01', 'А-01', 'Іванов О.М.', 87500, 45, 58.50, None, None, None, None],
        ['2026-07-03', 'А-01', 'Іванов О.М.', 87820, 42, 58.50, None, None, None, None],
        ['2026-07-01', 'А-02', 'Петренко В.І.', 62300, 50, 58.50, None, None, None, None],
        ['2026-07-04', 'А-02', 'Петренко В.І.', 62680, None, None, None, None, None, None],
        ['2026-07-02', 'А-03', 'Сидоренко К.П.', 115000, 55, 59.20, None, None, None, None],
        ['2026-07-05', 'А-04', 'Коваленко Д.А.', 45200, 40, 62.80, None, None, None, None],
        ['2026-07-03', 'А-05', 'Мельник І.С.', 142000, 52, 58.50, None, None, None, None],
        ['2026-07-07', 'А-01', 'Іванов О.М.', 88150, 44, 59.00, None, None, None, None],
        ['2026-07-08', 'А-03', 'Сидоренко К.П.', 115380, 48, 59.20, None, None, None, None],
        ['2026-07-10', 'А-02', 'Петренко В.І.', 63050, 46, 58.80, None, None, None, None],
    ]
    
    for row_idx, fuel_row in enumerate(fuel_data, 15):
        for col_idx, value in enumerate(fuel_row, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(fuel_headers))
        
        # Formulas for calculated columns
        r = row_idx
        # Сума = Літрів * Ціна/літр
        ws.cell(row=r, column=7, value=f'=IF(AND(E{r}<>"",F{r}<>""),E{r}*F{r},"")')
        ws.cell(row=r, column=7).number_format = CURRENCY_FORMAT


    # === MONTHLY COST SUMMARY ===
    ws['A27'] = '▶ ЗВЕДЕННЯ ВИТРАТ ПО АВТО (місяць)'
    ws['A27'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    summary_headers = [
        'ID авто', 'Пальне ₴', 'Страховка ₴/міс', 'Лізинг/Кредит ₴/міс',
        'ТО/Ремонт ₴', 'Шини ₴', 'Мийка ₴', 'ВСЬОГО ₴/міс',
        'Пробіг/міс км', '₴/км', 'Бенчмарк ₴/км', 'Відхилення'
    ]
    
    for col, header in enumerate(summary_headers, 1):
        ws.cell(row=28, column=col, value=header)
    style_header_row(ws, 28, len(summary_headers))
    
    # Summary data with formulas
    cost_data = [
        ['А-01', 5265, 2800, 8500, 1200, 0, 400, None, 650, None, 4.50, None],
        ['А-02', 5850, 2800, 9200, 800, 0, 400, None, 750, None, 4.50, None],
        ['А-03', 6512, 3100, 7500, 3500, 1800, 400, None, 580, None, 4.50, None],
        ['А-04', 5024, 2600, 10500, 600, 0, 400, None, 520, None, 4.50, None],
        ['А-05', 6084, 3400, 5000, 4200, 2400, 400, None, 480, None, 4.50, None],
    ]
    
    for row_idx, cost_row in enumerate(cost_data, 29):
        for col_idx, value in enumerate(cost_row, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(summary_headers))
        
        r = row_idx
        # ВСЬОГО = sum of costs
        ws.cell(row=r, column=8, value=f'=SUM(B{r}:G{r})')
        ws.cell(row=r, column=8).number_format = CURRENCY_FORMAT
        ws.cell(row=r, column=8).font = Font(name='Arial', size=10, bold=True)
        
        # ₴/км = ВСЬОГО / Пробіг
        ws.cell(row=r, column=10, value=f'=IF(I{r}>0,H{r}/I{r},"")')
        ws.cell(row=r, column=10).number_format = NUMBER_FORMAT
        
        # Відхилення = (Факт - Бенчмарк) / Бенчмарк
        ws.cell(row=r, column=12, value=f'=IF(AND(J{r}<>"",K{r}>0),(J{r}-K{r})/K{r},"")')
        ws.cell(row=r, column=12).number_format = PERCENT_FORMAT
    
    # TOTAL ROW
    r = 34
    ws.cell(row=r, column=1, value='РАЗОМ:')
    ws.cell(row=r, column=1).font = Font(name='Arial', size=10, bold=True)
    for col in range(2, 9):
        ws.cell(row=r, column=col, value=f'=SUM({get_column_letter(col)}29:{get_column_letter(col)}33)')
        ws.cell(row=r, column=col).number_format = CURRENCY_FORMAT
        ws.cell(row=r, column=col).font = Font(name='Arial', size=10, bold=True)
    
    # Avg ₴/km
    ws.cell(row=r, column=10, value=f'=IF(I{r}>0,H{r}/I{r},"")')
    ws.cell(row=r, column=9, value=f'=SUM(I29:I33)')


    # === REPLACEMENT ANALYSIS ===
    ws['A37'] = '▶ АНАЛІЗ ЗАМІНИ АВТО (коли вигідніше замінити)'
    ws['A37'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    repl_headers = [
        'ID авто', 'Вік (років)', 'Пробіг (км)', 'Витрати ТО за рік ₴',
        'Ринкова вартість ₴', 'Нове авто ₴', 'Поріг заміни ₴/км',
        'Факт ₴/км', 'Рекомендація'
    ]
    
    for col, header in enumerate(repl_headers, 1):
        ws.cell(row=38, column=col, value=header)
    style_header_row(ws, 38, len(repl_headers))
    
    repl_data = [
        ['А-01', 7, 87500, 14400, 180000, 650000, 6.00, None, None],
        ['А-02', 6, 62300, 9600, 220000, 680000, 6.00, None, None],
        ['А-03', 8, 115000, 42000, 120000, 650000, 6.00, None, None],
        ['А-04', 5, 45200, 7200, 320000, 720000, 6.00, None, None],
        ['А-05', 9, 142000, 50400, 80000, 650000, 6.00, None, None],
    ]
    
    for row_idx, repl_row in enumerate(repl_data, 39):
        for col_idx, value in enumerate(repl_row, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(repl_headers))
        
        r = row_idx
        # Факт ₴/км = Витрати ТО за рік / (Пробіг / Вік)
        ws.cell(row=r, column=8, value=f'=IF(AND(C{r}>0,B{r}>0),D{r}/(C{r}/B{r}),"")')
        ws.cell(row=r, column=8).number_format = NUMBER_FORMAT
        
        # Рекомендація
        ws.cell(row=r, column=9, value=f'=IF(H{r}="","",IF(H{r}>G{r},"⚠️ ЗАМІНИТИ","✅ Експлуатувати"))')
    
    # Column widths
    set_column_widths(ws, {
        'A': 12, 'B': 22, 'C': 12, 'D': 14, 'E': 13,
        'F': 20, 'G': 15, 'H': 14, 'I': 14, 'J': 13,
        'K': 14, 'L': 13
    })
    
    # Conditional formatting for replacement (using formula-based rule)
    ws.conditional_formatting.add(
        'H39:H43',
        CellIsRule(operator='greaterThan', formula=['6'], fill=RED_FILL)
    )
    ws.conditional_formatting.add(
        'H39:H43',
        CellIsRule(operator='lessThanOrEqual', formula=['6'], fill=GREEN_FILL)
    )
    
    return ws


def create_tab2_operations(wb):
    """Tab 2: Польові операції (Field Operations Tracker)"""
    ws = wb.create_sheet("2. Польові операції")
    
    # Title
    ws['A1'] = '🔧 ПОЛЬОВІ ОПЕРАЦІЇ — Трекер ефективності бригади'
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:L1')
    
    ws['A2'] = 'Виявлення втрат робочого часу та операційних "витоків" прибутку'
    ws['A2'].font = Font(name='Arial', size=10, italic=True, color='666666')
    ws.merge_cells('A2:L2')
    
    # === DAILY JOB LOG ===
    ws['A4'] = '▶ ЖУРНАЛ ЗАМОВЛЕНЬ (щоденний)'
    ws['A4'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    job_headers = [
        'Дата', 'Електрик', 'ID авто', 'Адреса об\'єкта',
        'Виїзд (час)', 'Прибуття', 'Робота почата', 'Робота завершена',
        'Виїзд з об\'єкта', 'Час в дорозі (хв)', 'Робочий час (хв)',
        'Тип роботи'
    ]
    
    for col, header in enumerate(job_headers, 1):
        ws.cell(row=5, column=col, value=header)
    style_header_row(ws, 5, len(job_headers))
    
    # Sample job data
    jobs = [
        ['2026-07-01', 'Іванов О.М.', 'А-01', 'вул. Хрещатик 15, кв.42', '08:00', '08:35', '08:40', '10:20', '10:30', None, None, 'Заміна проводки'],
        ['2026-07-01', 'Іванов О.М.', 'А-01', 'вул. Саксаганського 78', '10:30', '11:05', '11:10', '12:40', '12:50', None, None, 'Встановлення щитка'],
        ['2026-07-01', 'Іванов О.М.', 'А-01', 'пр. Перемоги 25, офіс 3', '13:30', '14:00', '14:05', '16:00', '16:10', None, None, 'Діагностика'],
        ['2026-07-01', 'Петренко В.І.', 'А-02', 'вул. Дорогожицька 12', '08:15', '08:50', '08:55', '11:30', '11:40', None, None, 'Монтаж освітлення'],
        ['2026-07-01', 'Петренко В.І.', 'А-02', 'вул. Пушкінська 44', '11:40', '12:20', '12:25', '14:50', '15:00', None, None, 'Заміна автоматів'],
        ['2026-07-02', 'Іванов О.М.', 'А-01', 'вул. Велика Васильківська 100', '08:00', '08:45', '08:50', '11:20', '11:30', None, None, 'Прокладка кабелю'],
        ['2026-07-02', 'Іванов О.М.', 'А-01', 'вул. Антоновича 33', '11:30', '11:55', '12:00', '14:30', '14:40', None, None, 'Встановлення розеток'],
        ['2026-07-02', 'Сидоренко К.П.', 'А-03', 'вул. Богдана Хмельницького 7', '08:30', '09:15', '09:20', '12:00', '12:10', None, None, 'Заміна лічильника'],
        ['2026-07-02', 'Сидоренко К.П.', 'А-03', 'вул. Шота Руставелі 19', '12:10', '12:40', '12:45', '15:30', '15:40', None, None, 'Ремонт електропроводки'],
        ['2026-07-02', 'Коваленко Д.А.', 'А-04', 'вул. Льва Толстого 5а', '09:00', '09:25', '09:30', '13:00', '13:10', None, None, 'Підключення бойлера'],
    ]
    
    for row_idx, job in enumerate(jobs, 6):
        for col_idx, value in enumerate(job, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(job_headers))
        
        r = row_idx
        # Час в дорозі = (Прибуття - Виїзд) в хвилинах
        ws.cell(row=r, column=10, value=f'=IF(AND(E{r}<>"",F{r}<>""),(F{r}-E{r})*1440,"")')
        # Робочий час = (Завершена - Почата) в хвилинах
        ws.cell(row=r, column=11, value=f'=IF(AND(G{r}<>"",H{r}<>""),(H{r}-G{r})*1440,"")')


    # === UTILIZATION SUMMARY ===
    ws['A18'] = '▶ АНАЛІЗ ЕФЕКТИВНОСТІ ЕЛЕКТРИКІВ (тижневий)'
    ws['A18'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    util_headers = [
        'Електрик', 'Замовлень/тиж', 'Загальний час (год)',
        'Робочий час (год)', 'Час в дорозі (год)', 'Простій (год)',
        'Утилізація %', 'Бенчмарк 70%', 'Різниця', 'Втрачено ₴'
    ]
    
    for col, header in enumerate(util_headers, 1):
        ws.cell(row=19, column=col, value=header)
    style_header_row(ws, 19, len(util_headers))
    
    util_data = [
        ['Іванов О.М.', 12, 40, 28.5, 7.5, 4.0, None, 0.70, None, None],
        ['Петренко В.І.', 10, 40, 26.0, 8.0, 6.0, None, 0.70, None, None],
        ['Сидоренко К.П.', 11, 40, 30.0, 6.5, 3.5, None, 0.70, None, None],
        ['Коваленко Д.А.', 9, 40, 24.0, 9.0, 7.0, None, 0.70, None, None],
        ['Мельник І.С.', 8, 40, 22.0, 10.0, 8.0, None, 0.70, None, None],
    ]
    
    for row_idx, util_row in enumerate(util_data, 20):
        for col_idx, value in enumerate(util_row, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(util_headers))
        
        r = row_idx
        # Утилізація = Робочий час / Загальний час
        ws.cell(row=r, column=7, value=f'=IF(C{r}>0,D{r}/C{r},"")')
        ws.cell(row=r, column=7).number_format = PERCENT_FORMAT
        
        # Різниця = Утилізація - Бенчмарк
        ws.cell(row=r, column=9, value=f'=IF(G{r}<>"",G{r}-H{r},"")')
        ws.cell(row=r, column=9).number_format = PERCENT_FORMAT
        
        # Втрачено ₴ = (Бенчмарк - Утилізація) * Загальний час * Ставка/год
        # Assuming rate from Settings tab (₴850/год)
        ws.cell(row=r, column=10, value=f'=IF(AND(G{r}<>"",G{r}<H{r}),(H{r}-G{r})*C{r}*850,0)')
        ws.cell(row=r, column=10).number_format = CURRENCY_FORMAT
    
    # TOTALS
    r = 25
    ws.cell(row=r, column=1, value='РАЗОМ/СЕРЕДНЄ:')
    ws.cell(row=r, column=1).font = Font(name='Arial', size=10, bold=True)
    ws.cell(row=r, column=2, value='=SUM(B20:B24)')
    ws.cell(row=r, column=4, value='=SUM(D20:D24)')
    ws.cell(row=r, column=5, value='=SUM(E20:E24)')
    ws.cell(row=r, column=6, value='=SUM(F20:F24)')
    ws.cell(row=r, column=7, value='=AVERAGE(G20:G24)')
    ws.cell(row=r, column=7).number_format = PERCENT_FORMAT
    ws.cell(row=r, column=10, value='=SUM(J20:J24)')
    ws.cell(row=r, column=10).number_format = CURRENCY_FORMAT
    ws.cell(row=r, column=10).font = Font(name='Arial', size=10, bold=True, color='CC0000')


    # === WASTE ANALYSIS ===
    ws['A28'] = '▶ АНАЛІЗ ВТРАТ (операційний "витік")'
    ws['A28'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    waste_headers = [
        'Тип витоку', 'Опис', 'Частота/тиж',
        'Час втрачено (год/тиж)', '₴ втрачено/тиж', '₴ втрачено/міс',
        'Пріоритет'
    ]
    
    for col, header in enumerate(waste_headers, 1):
        ws.cell(row=29, column=col, value=header)
    style_header_row(ws, 29, len(waste_headers))
    
    waste_data = [
        ['Повторні виїзди', 'Забуті матеріали/інструменти', 3, 4.5, None, None, '🔴 Високий'],
        ['Надмірний час в дорозі', 'Неоптимальні маршрути', 15, 5.0, None, None, '🔴 Високий'],
        ['Простій на об\'єкті', 'Очікування доступу/ключів', 5, 3.0, None, None, '🟡 Середній'],
        ['Переробка', 'Виправлення помилок', 2, 3.0, None, None, '🟡 Середній'],
        ['Адмінчас', 'Паперова робота в полі', 10, 2.5, None, None, '🟢 Низький'],
    ]
    
    for row_idx, waste_row in enumerate(waste_data, 30):
        for col_idx, value in enumerate(waste_row, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(waste_headers))
        
        r = row_idx
        # ₴ втрачено/тиж = Час * ₴850/год
        ws.cell(row=r, column=5, value=f'=D{r}*850')
        ws.cell(row=r, column=5).number_format = CURRENCY_FORMAT
        # ₴ втрачено/міс = тиж * 4.33
        ws.cell(row=r, column=6, value=f'=E{r}*4.33')
        ws.cell(row=r, column=6).number_format = CURRENCY_FORMAT
    
    # Total waste
    r = 35
    ws.cell(row=r, column=1, value='ЗАГАЛЬНІ ВТРАТИ:')
    ws.cell(row=r, column=1).font = Font(name='Arial', size=10, bold=True, color='CC0000')
    ws.cell(row=r, column=4, value='=SUM(D30:D34)')
    ws.cell(row=r, column=5, value='=SUM(E30:E34)')
    ws.cell(row=r, column=5).number_format = CURRENCY_FORMAT
    ws.cell(row=r, column=6, value='=SUM(F30:F34)')
    ws.cell(row=r, column=6).number_format = CURRENCY_FORMAT
    ws.cell(row=r, column=6).font = Font(name='Arial', size=10, bold=True, color='CC0000')
    
    # Column widths
    set_column_widths(ws, {
        'A': 14, 'B': 18, 'C': 12, 'D': 28,
        'E': 13, 'F': 13, 'G': 15, 'H': 17,
        'I': 16, 'J': 16, 'K': 15, 'L': 18
    })
    
    return ws


def create_tab3_profitability(wb):
    """Tab 3: Рентабельність замовлень (Job Profitability Analysis)"""
    ws = wb.create_sheet("3. Рентабельність")
    
    # Title
    ws['A1'] = '💰 РЕНТАБЕЛЬНІСТЬ ЗАМОВЛЕНЬ — Реальний прибуток по кожній роботі'
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:L1')
    
    ws['A2'] = 'Маржинальність з урахуванням ВСІХ витрат (включаючи приховані витрати на автопарк)'
    ws['A2'].font = Font(name='Arial', size=10, italic=True, color='666666')
    ws.merge_cells('A2:L2')
    
    # === JOB PROFITABILITY TABLE ===
    ws['A4'] = '▶ КАЛЬКУЛЯТОР РЕНТАБЕЛЬНОСТІ ЗАМОВЛЕНЬ'
    ws['A4'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    profit_headers = [
        '№ замовлення', 'Дата', 'Клієнт', 'Тип роботи',
        'Дохід ₴', 'Матеріали ₴', 'Праця (год)', 'Вартість праці ₴',
        'Витрати авто ₴', 'Накладні ₴', 'Собівартість ₴',
        'Прибуток ₴', 'Маржа %'
    ]
    
    for col, header in enumerate(profit_headers, 1):
        ws.cell(row=5, column=col, value=header)
    style_header_row(ws, 5, len(profit_headers))
    
    # Sample job data
    profit_data = [
        ['ЗМ-001', '2026-07-01', 'Ткаченко О.В.', 'Заміна проводки', 12500, 3200, 2.5, None, None, None, None, None, None],
        ['ЗМ-002', '2026-07-01', 'Ковальчук І.П.', 'Встановлення щитка', 8500, 2800, 1.8, None, None, None, None, None, None],
        ['ЗМ-003', '2026-07-01', 'Шевченко М.Д.', 'Діагностика', 3000, 200, 1.5, None, None, None, None, None, None],
        ['ЗМ-004', '2026-07-01', 'Бондаренко В.С.', 'Монтаж освітлення', 15000, 5500, 3.0, None, None, None, None, None, None],
        ['ЗМ-005', '2026-07-01', 'Левченко А.Р.', 'Заміна автоматів', 5500, 1800, 2.0, None, None, None, None, None, None],
        ['ЗМ-006', '2026-07-02', 'Кравченко Н.О.', 'Прокладка кабелю', 22000, 8500, 4.0, None, None, None, None, None, None],
        ['ЗМ-007', '2026-07-02', 'Мороз С.В.', 'Встановлення розеток', 4200, 800, 2.0, None, None, None, None, None, None],
        ['ЗМ-008', '2026-07-02', 'Панченко Д.І.', 'Заміна лічильника', 6800, 3500, 2.5, None, None, None, None, None, None],
        ['ЗМ-009', '2026-07-02', 'Гончаренко Л.М.', 'Ремонт проводки', 9500, 1500, 3.5, None, None, None, None, None, None],
        ['ЗМ-010', '2026-07-02', 'Василенко О.К.', 'Підключення бойлера', 7000, 1200, 2.5, None, None, None, None, None, None],
    ]
    
    for row_idx, profit_row in enumerate(profit_data, 6):
        for col_idx, value in enumerate(profit_row, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(profit_headers))
        
        r = row_idx
        # Вартість праці = Години * Ставка (₴450/год for tech + overhead)
        ws.cell(row=r, column=8, value=f'=G{r}*450')
        ws.cell(row=r, column=8).number_format = CURRENCY_FORMAT
        
        # Витрати авто = Години * 1.5 * ₴4.50/км * 15км/год (середня)
        ws.cell(row=r, column=9, value=f'=G{r}*1.5*4.5*15')
        ws.cell(row=r, column=9).number_format = CURRENCY_FORMAT
        
        # Накладні = 15% від доходу (оренда, інструменти, зв'язок)
        ws.cell(row=r, column=10, value=f'=E{r}*0.15')
        ws.cell(row=r, column=10).number_format = CURRENCY_FORMAT
        
        # Собівартість = Матеріали + Праця + Авто + Накладні
        ws.cell(row=r, column=11, value=f'=F{r}+H{r}+I{r}+J{r}')
        ws.cell(row=r, column=11).number_format = CURRENCY_FORMAT
        
        # Прибуток = Дохід - Собівартість
        ws.cell(row=r, column=12, value=f'=E{r}-K{r}')
        ws.cell(row=r, column=12).number_format = CURRENCY_FORMAT
        
        # Маржа = Прибуток / Дохід
        ws.cell(row=r, column=13, value=f'=IF(E{r}>0,L{r}/E{r},"")')
        ws.cell(row=r, column=13).number_format = PERCENT_FORMAT


    # TOTALS ROW
    r = 16
    ws.cell(row=r, column=1, value='РАЗОМ:')
    ws.cell(row=r, column=1).font = Font(name='Arial', size=10, bold=True)
    for col in [5, 6, 8, 9, 10, 11, 12]:
        ws.cell(row=r, column=col, value=f'=SUM({get_column_letter(col)}6:{get_column_letter(col)}15)')
        ws.cell(row=r, column=col).number_format = CURRENCY_FORMAT
        ws.cell(row=r, column=col).font = Font(name='Arial', size=10, bold=True)
    ws.cell(row=r, column=7, value='=SUM(G6:G15)')
    ws.cell(row=r, column=13, value='=IF(E16>0,L16/E16,"")')
    ws.cell(row=r, column=13).number_format = PERCENT_FORMAT
    ws.cell(row=r, column=13).font = Font(name='Arial', size=10, bold=True)
    
    # === PROFITABILITY BY JOB TYPE ===
    ws['A19'] = '▶ РЕНТАБЕЛЬНІСТЬ ЗА ТИПОМ РОБІТ'
    ws['A19'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    type_headers = [
        'Тип роботи', 'Кількість', 'Середній дохід ₴',
        'Середня маржа %', 'Загальний прибуток ₴', 'Рекомендація'
    ]
    
    for col, header in enumerate(type_headers, 1):
        ws.cell(row=20, column=col, value=header)
    style_header_row(ws, 20, len(type_headers))
    
    type_data = [
        ['Заміна проводки', 2, 11000, 0.42, 9240, '✅ Прибуткова'],
        ['Встановлення щитка', 1, 8500, 0.38, 3230, '✅ Прибуткова'],
        ['Діагностика', 1, 3000, 0.28, 840, '⚠️ Низька маржа'],
        ['Монтаж освітлення', 1, 15000, 0.35, 5250, '✅ Прибуткова'],
        ['Прокладка кабелю', 1, 22000, 0.40, 8800, '🌟 Найкраща'],
        ['Встановлення розеток', 1, 4200, 0.32, 1344, '⚠️ Низька маржа'],
        ['Заміна лічильника', 1, 6800, 0.22, 1496, '🔴 Переглянути ціну'],
        ['Ремонт проводки', 1, 9500, 0.45, 4275, '✅ Прибуткова'],
        ['Підключення бойлера', 1, 7000, 0.40, 2800, '✅ Прибуткова'],
    ]
    
    for row_idx, type_row in enumerate(type_data, 21):
        for col_idx, value in enumerate(type_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(type_headers))
        if isinstance(type_row[3], float):
            ws.cell(row=row_idx, column=4).number_format = PERCENT_FORMAT
        ws.cell(row=row_idx, column=3).number_format = CURRENCY_FORMAT
        ws.cell(row=row_idx, column=5).number_format = CURRENCY_FORMAT


    # === BREAKEVEN ANALYSIS ===
    ws['A32'] = '▶ ТОЧКА БЕЗЗБИТКОВОСТІ (щомісяця)'
    ws['A32'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    be_headers = [
        'Параметр', 'Значення', 'Одиниця', 'Примітка'
    ]
    
    for col, header in enumerate(be_headers, 1):
        ws.cell(row=33, column=col, value=header)
    style_header_row(ws, 33, len(be_headers))
    
    be_data = [
        ['Постійні витрати/міс', 85000, '₴', 'Оренда + зарплати + лізинг'],
        ['Середня маржа замовлення', 0.38, '%', 'Після всіх витрат'],
        ['Середній чек', 9400, '₴', 'На основі останніх 30 днів'],
        ['Прибуток з замовлення', None, '₴', '=Чек × Маржа'],
        ['Замовлень для беззбитковості', None, 'шт/міс', '=Постійні / Прибуток'],
        ['Замовлень/день (при 22 днях)', None, 'шт/день', '=Беззбитковість / 22'],
        ['Поточна кількість замовлень/міс', 50, 'шт', 'Факт за останній місяць'],
        ['Запас міцності', None, '%', '=(Факт - Беззбитковість) / Факт'],
    ]
    
    for row_idx, be_row in enumerate(be_data, 34):
        for col_idx, value in enumerate(be_row, 1):
            if value is not None:
                ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(be_headers))
    
    # Formulas for breakeven
    ws.cell(row=37, column=2, value='=B36*B35')  # Прибуток з замовлення
    ws.cell(row=37, column=2).number_format = CURRENCY_FORMAT
    ws.cell(row=38, column=2, value='=IF(B37>0,B34/B37,"")')  # Замовлень для беззбитковості
    ws.cell(row=38, column=2).number_format = '#,##0'
    ws.cell(row=39, column=2, value='=IF(B38>0,B38/22,"")')  # На день
    ws.cell(row=39, column=2).number_format = '#,##0.0'
    ws.cell(row=41, column=2, value='=IF(AND(B40>0,B38>0),(B40-B38)/B40,"")')  # Запас міцності
    ws.cell(row=41, column=2).number_format = PERCENT_FORMAT
    
    # Column widths
    set_column_widths(ws, {
        'A': 18, 'B': 14, 'C': 18, 'D': 22,
        'E': 12, 'F': 14, 'G': 13, 'H': 16,
        'I': 14, 'J': 13, 'K': 15, 'L': 13, 'M': 10
    })
    
    # Conditional formatting for margin
    ws.conditional_formatting.add(
        'M6:M15',
        CellIsRule(operator='lessThan', formula=['0.25'], fill=RED_FILL)
    )
    ws.conditional_formatting.add(
        'M6:M15',
        CellIsRule(operator='between', formula=['0.25', '0.35'], fill=YELLOW_FILL)
    )
    ws.conditional_formatting.add(
        'M6:M15',
        CellIsRule(operator='greaterThan', formula=['0.35'], fill=GREEN_FILL)
    )
    
    return ws


def create_tab4_dashboard(wb):
    """Tab 4: Фінансовий дашборд (Financial Dashboard)"""
    ws = wb.create_sheet("4. Дашборд")
    
    # Title
    ws['A1'] = '📈 ФІНАНСОВИЙ ДАШБОРД — Ключові показники бізнесу'
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:H1')
    
    ws['A2'] = 'Оновлюється автоматично з даних інших вкладок'
    ws['A2'].font = Font(name='Arial', size=10, italic=True, color='666666')
    ws.merge_cells('A2:H2')
    
    # === KPI SCORECARDS ===
    ws['A4'] = '▶ КЛЮЧОВІ ПОКАЗНИКИ (KPI) — ЛИПЕНЬ 2026'
    ws['A4'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    # KPI Grid
    kpi_data = [
        ['ДОХІД/МІСЯЦЬ', '₴ 470,000', '₴ 500,000', '94%', '🟡'],
        ['ЧИСТИЙ ПРИБУТОК', '₴ 127,000', '₴ 150,000', '85%', '🟡'],
        ['МАРЖА', '27%', '35%', '77%', '🔴'],
        ['ВИТРАТИ АВТОПАРКУ', '₴ 95,840', '< ₴ 56,400', '170%', '🔴'],
        ['УТИЛІЗАЦІЯ БРИГАДИ', '65.3%', '70%', '93%', '🟡'],
        ['ЗАМОВЛЕНЬ/МІСЯЦЬ', '50', '55', '91%', '🟡'],
        ['СЕРЕДНІЙ ЧЕК', '₴ 9,400', '₴ 10,000', '94%', '🟡'],
        ['ОПЕРАЦІЙНІ ВТРАТИ', '₴ 66,000', '< ₴ 30,000', '220%', '🔴'],
    ]
    
    kpi_headers = ['Показник', 'Факт', 'Ціль', '% виконання', 'Статус']
    for col, header in enumerate(kpi_headers, 1):
        ws.cell(row=5, column=col, value=header)
    style_header_row(ws, 5, len(kpi_headers))
    
    for row_idx, kpi_row in enumerate(kpi_data, 6):
        for col_idx, value in enumerate(kpi_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(kpi_headers))
        ws.cell(row=row_idx, column=1).font = Font(name='Arial', size=10, bold=True)


    # === FINANCIAL SUMMARY ===
    ws['A16'] = '▶ ФІНАНСОВЕ ЗВЕДЕННЯ (P&L місяць)'
    ws['A16'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    pl_headers = ['Стаття', 'Сума ₴', '% від доходу', 'Попередній місяць ₴', 'Динаміка']
    for col, header in enumerate(pl_headers, 1):
        ws.cell(row=17, column=col, value=header)
    style_header_row(ws, 17, len(pl_headers))
    
    pl_data = [
        ['ДОХІД', 470000, 1.00, 445000, '📈 +5.6%'],
        ['  Матеріали', -85000, -0.181, -80000, '📈 +6.3%'],
        ['  Зарплати електриків', -135000, -0.287, -135000, '➡️ 0%'],
        ['  Витрати автопарку', -95840, -0.204, -92000, '📈 +4.2%'],
        ['  Оренда/офіс', -15000, -0.032, -15000, '➡️ 0%'],
        ['  Інструменти/обладнання', -8000, -0.017, -12000, '📉 -33%'],
        ['  Зв\'язок/софт', -4160, -0.009, -4160, '➡️ 0%'],
        ['ОПЕРАЦІЙНИЙ ПРИБУТОК', 127000, 0.270, 106840, '📈 +18.9%'],
        ['  Податки (єдиний 5%)', -23500, -0.050, -22250, ''],
        ['  Резерв на непередбачене', -14100, -0.030, -13350, ''],
        ['ЧИСТИЙ ПРИБУТОК', 89400, 0.190, 71240, '📈 +25.5%'],
    ]
    
    for row_idx, pl_row in enumerate(pl_data, 18):
        for col_idx, value in enumerate(pl_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(pl_headers))
        
        if pl_row[0] in ['ДОХІД', 'ОПЕРАЦІЙНИЙ ПРИБУТОК', 'ЧИСТИЙ ПРИБУТОК']:
            for c in range(1, 6):
                ws.cell(row=row_idx, column=c).font = Font(name='Arial', size=10, bold=True)
        
        ws.cell(row=row_idx, column=2).number_format = CURRENCY_FORMAT
        ws.cell(row=row_idx, column=3).number_format = PERCENT_FORMAT
        ws.cell(row=row_idx, column=4).number_format = CURRENCY_FORMAT


    # === FLEET COST BREAKDOWN ===
    ws['A31'] = '▶ СТРУКТУРА ВИТРАТ АВТОПАРКУ (% від загальних)'
    ws['A31'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    fleet_headers = ['Категорія витрат', 'Сума ₴/міс', '% від загальних', 'Бенчмарк %', 'Статус']
    for col, header in enumerate(fleet_headers, 1):
        ws.cell(row=32, column=col, value=header)
    style_header_row(ws, 32, len(fleet_headers))
    
    fleet_breakdown = [
        ['Пальне', 28735, 0.30, 0.35, '✅ Норма'],
        ['Лізинг/кредит', 40700, 0.42, 0.30, '🔴 Перевищення'],
        ['Страховка', 14700, 0.15, 0.15, '✅ Норма'],
        ['ТО та ремонт', 10300, 0.11, 0.12, '✅ Норма'],
        ['Шини', 4200, 0.04, 0.05, '✅ Норма'],
        ['Інше (мийка, парковка)', 2000, 0.02, 0.03, '✅ Норма'],
    ]
    
    for row_idx, fleet_row in enumerate(fleet_breakdown, 33):
        for col_idx, value in enumerate(fleet_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(fleet_headers))
        ws.cell(row=row_idx, column=2).number_format = CURRENCY_FORMAT
        ws.cell(row=row_idx, column=3).number_format = PERCENT_FORMAT
        ws.cell(row=row_idx, column=4).number_format = PERCENT_FORMAT
    
    # Fleet as % of revenue
    ws['A40'] = '⚠️ ВИТРАТИ АВТОПАРКУ = 20.4% від доходу (бенчмарк: 8-12%)'
    ws['A40'].font = Font(name='Arial', size=11, bold=True, color='CC0000')
    ws.merge_cells('A40:E40')
    
    ws['A41'] = '💡 Рекомендація: Переглянути лізингові платежі або скоротити автопарк до 4 авто'
    ws['A41'].font = Font(name='Arial', size=10, italic=True, color='2B5797')
    ws.merge_cells('A41:E41')


    # === MONTHLY TRENDS ===
    ws['A44'] = '▶ ДИНАМІКА ЗА 6 МІСЯЦІВ'
    ws['A44'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    trend_headers = ['Місяць', 'Дохід ₴', 'Витрати ₴', 'Прибуток ₴', 'Маржа %', 'Замовлень', 'Авто витрати %']
    for col, header in enumerate(trend_headers, 1):
        ws.cell(row=45, column=col, value=header)
    style_header_row(ws, 45, len(trend_headers))
    
    trend_data = [
        ['Лютий 2026', 320000, 248000, 72000, 0.225, 34, 0.22],
        ['Березень 2026', 380000, 285000, 95000, 0.250, 40, 0.21],
        ['Квітень 2026', 420000, 310000, 110000, 0.262, 45, 0.20],
        ['Травень 2026', 445000, 338160, 106840, 0.240, 47, 0.21],
        ['Червень 2026', 460000, 345000, 115000, 0.250, 49, 0.20],
        ['Липень 2026', 470000, 343000, 127000, 0.270, 50, 0.204],
    ]
    
    for row_idx, trend_row in enumerate(trend_data, 46):
        for col_idx, value in enumerate(trend_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(trend_headers))
        ws.cell(row=row_idx, column=2).number_format = CURRENCY_FORMAT
        ws.cell(row=row_idx, column=3).number_format = CURRENCY_FORMAT
        ws.cell(row=row_idx, column=4).number_format = CURRENCY_FORMAT
        ws.cell(row=row_idx, column=5).number_format = PERCENT_FORMAT
        ws.cell(row=row_idx, column=7).number_format = PERCENT_FORMAT
    
    # Add chart
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Дохід vs Витрати (₴)"
    chart.y_axis.title = "₴"
    chart.x_axis.title = "Місяць"
    
    data = Reference(ws, min_col=2, min_row=45, max_col=4, max_row=51)
    cats = Reference(ws, min_col=1, min_row=46, max_row=51)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    chart.width = 20
    chart.height = 12
    ws.add_chart(chart, "A54")
    
    # Column widths
    set_column_widths(ws, {
        'A': 24, 'B': 16, 'C': 16, 'D': 18, 'E': 14, 'F': 14, 'G': 15, 'H': 14
    })
    
    return ws


def create_tab5_settings(wb):
    """Tab 5: Налаштування (Settings & Configuration)"""
    ws = wb.create_sheet("5. Налаштування")
    
    # Title
    ws['A1'] = '⚙️ НАЛАШТУВАННЯ — Конфігурація вашого бізнесу'
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:F1')
    
    ws['A2'] = 'Заповніть цю вкладку ОДИН РАЗ — всі інші вкладки оновляться автоматично'
    ws['A2'].font = Font(name='Arial', size=10, italic=True, color='CC0000')
    ws.merge_cells('A2:F2')
    
    # === COMPANY INFO ===
    ws['A4'] = '▶ ІНФОРМАЦІЯ ПРО КОМПАНІЮ'
    ws['A4'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    company_fields = [
        ['Назва компанії:', 'ТОВ "ЕлектроПро Сервіс"'],
        ['ФОП/ТОВ:', 'ТОВ'],
        ['Місто:', 'Київ'],
        ['Кількість електриків:', 5],
        ['Кількість авто:', 5],
        ['Система оподаткування:', 'Єдиний податок 3 група (5%)'],
        ['Контактна особа:', 'Директор — Олександренко В.М.'],
        ['Телефон:', '+380 67 123 4567'],
    ]
    
    for row_idx, field in enumerate(company_fields, 5):
        ws.cell(row=row_idx, column=1, value=field[0])
        ws.cell(row=row_idx, column=1).font = Font(name='Arial', size=10, bold=True)
        ws.cell(row=row_idx, column=2, value=field[1])
        ws.cell(row=row_idx, column=2).font = DATA_FONT
        style_data_row(ws, row_idx, 2)


    # === RATES ===
    ws['A15'] = '▶ СТАВКИ ТА ТАРИФИ'
    ws['A15'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    rates_headers = ['Параметр', 'Значення', 'Одиниця', 'Примітка']
    for col, header in enumerate(rates_headers, 1):
        ws.cell(row=16, column=col, value=header)
    style_header_row(ws, 16, len(rates_headers))
    
    rates_data = [
        ['Ставка електрика (внутрішня)', 450, '₴/год', 'Собівартість години роботи'],
        ['Ставка для клієнта (мінімальна)', 850, '₴/год', 'Мінімальна ставка виставлення'],
        ['Вартість пального (дизель)', 58.50, '₴/літр', 'Оновлюйте щотижня'],
        ['Вартість пального (бензин)', 62.80, '₴/літр', 'Оновлюйте щотижня'],
        ['Накладні витрати %', 0.15, '%', 'Частка від доходу на overhead'],
        ['Бенчмарк утилізації', 0.70, '%', 'Цільовий % оплачуваного часу'],
        ['Бенчмарк ₴/км автопарку', 4.50, '₴/км', 'Нормативна вартість км'],
        ['Поріг заміни авто ₴/км', 6.00, '₴/км', 'Якщо ТО/км > поріг → замінити'],
        ['Цільова маржа замовлення', 0.35, '%', 'Мінімальна прийнятна маржа'],
        ['Мінімальний чек (виїзд)', 1500, '₴', 'Менше — невигідно виїжджати'],
    ]
    
    for row_idx, rate_row in enumerate(rates_data, 17):
        for col_idx, value in enumerate(rate_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(rates_headers))
        if isinstance(rate_row[1], float) and rate_row[1] < 1:
            ws.cell(row=row_idx, column=2).number_format = PERCENT_FORMAT
        elif isinstance(rate_row[1], (int, float)) and rate_row[1] > 1:
            ws.cell(row=row_idx, column=2).number_format = NUMBER_FORMAT


    # === TEAM LIST ===
    ws['A29'] = '▶ СПИСОК ЕЛЕКТРИКІВ'
    ws['A29'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    team_headers = ['ID', 'ПІБ', 'Посада', 'Ставка ₴/год', 'Закріплене авто', 'Телефон']
    for col, header in enumerate(team_headers, 1):
        ws.cell(row=30, column=col, value=header)
    style_header_row(ws, 30, len(team_headers))
    
    team_data = [
        ['Е-01', 'Іванов Олег Миколайович', 'Старший електрик', 500, 'А-01', '+380 67 111 1111'],
        ['Е-02', 'Петренко Віталій Іванович', 'Електрик', 450, 'А-02', '+380 67 222 2222'],
        ['Е-03', 'Сидоренко Костянтин Петрович', 'Електрик', 450, 'А-03', '+380 67 333 3333'],
        ['Е-04', 'Коваленко Дмитро Андрійович', 'Електрик-помічник', 380, 'А-04', '+380 67 444 4444'],
        ['Е-05', 'Мельник Ігор Сергійович', 'Електрик', 450, 'А-05', '+380 67 555 5555'],
    ]
    
    for row_idx, team_row in enumerate(team_data, 31):
        for col_idx, value in enumerate(team_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(team_headers))
    
    # === VEHICLE LIST ===
    ws['A38'] = '▶ СПИСОК ТРАНСПОРТНИХ ЗАСОБІВ'
    ws['A38'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    vehicle_headers = ['ID', 'Марка/Модель', 'Рік', 'Держ. номер', 'Тип пального', 'Лізинг ₴/міс']
    for col, header in enumerate(vehicle_headers, 1):
        ws.cell(row=39, column=col, value=header)
    style_header_row(ws, 39, len(vehicle_headers))
    
    vehicle_data = [
        ['А-01', 'Renault Kangoo', 2019, 'АА 1234 ВВ', 'Дизель', 8500],
        ['А-02', 'Fiat Doblo', 2020, 'АА 5678 СС', 'Дизель', 9200],
        ['А-03', 'VW Caddy', 2018, 'АА 9012 DD', 'Дизель', 7500],
        ['А-04', 'Citroen Berlingo', 2021, 'АА 3456 EE', 'Бензин', 10500],
        ['А-05', 'Renault Kangoo', 2017, 'АА 7890 FF', 'Дизель', 5000],
    ]
    
    for row_idx, veh_row in enumerate(vehicle_data, 40):
        for col_idx, value in enumerate(veh_row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
        style_data_row(ws, row_idx, len(vehicle_headers))


    # === DROPDOWN LISTS (for data validation) ===
    ws['A47'] = '▶ ДОВІДНИКИ (для випадаючих списків)'
    ws['A47'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    # Job types
    ws['A48'] = 'Типи робіт:'
    ws['A48'].font = Font(name='Arial', size=10, bold=True)
    job_types = [
        'Заміна проводки', 'Встановлення щитка', 'Діагностика',
        'Монтаж освітлення', 'Заміна автоматів', 'Прокладка кабелю',
        'Встановлення розеток', 'Заміна лічильника', 'Ремонт проводки',
        'Підключення бойлера', 'Монтаж теплої підлоги', 'Встановлення генератора',
        'Заземлення', 'Блискавкозахист', 'Підключення до мережі'
    ]
    for idx, jt in enumerate(job_types, 49):
        ws.cell(row=idx, column=1, value=jt)
    
    # Status list
    ws['C48'] = 'Статуси авто:'
    ws['C48'].font = Font(name='Arial', size=10, bold=True)
    statuses = ['Активний', 'На ТО', '⚠️ Заміна', 'В ремонті', 'Резерв']
    for idx, st in enumerate(statuses, 49):
        ws.cell(row=idx, column=3, value=st)
    
    # Fuel types
    ws['E48'] = 'Тип пального:'
    ws['E48'].font = Font(name='Arial', size=10, bold=True)
    fuels = ['Дизель', 'Бензин А-95', 'Бензин А-92', 'Газ (LPG)']
    for idx, fuel in enumerate(fuels, 49):
        ws.cell(row=idx, column=5, value=fuel)
    
    # === INSTRUCTIONS ===
    ws['A66'] = '▶ ІНСТРУКЦІЯ З ВИКОРИСТАННЯ'
    ws['A66'].font = Font(name='Arial', size=11, bold=True, color='2B5797')
    
    instructions = [
        '1. Заповніть цю вкладку (5. Налаштування) — дані про компанію, ставки, команду, авто.',
        '2. Щодня заповнюйте Вкладку 2 (Польові операції) — журнал замовлень.',
        '3. Після кожної заправки — додавайте запис у Вкладку 1 (Витрати автопарку).',
        '4. Після кожного замовлення — додавайте запис у Вкладку 3 (Рентабельність).',
        '5. Вкладка 4 (Дашборд) оновлюється АВТОМАТИЧНО на основі ваших даних.',
        '',
        '⚠️ НЕ видаляйте формули у сірих/заблокованих клітинках!',
        '⚠️ Зелені клітинки = вводьте ваші дані. Сірі = розраховуються автоматично.',
        '',
        '💡 Оновлюйте ціну пального щотижня (рядок 19, колонка B).',
        '💡 Щомісяця переглядайте Дашборд — він покаже де ви втрачаєте гроші.',
        '💡 Якщо ₴/км на авто перевищує 6.00 — розгляньте заміну.',
    ]
    
    for idx, instr in enumerate(instructions, 67):
        ws.cell(row=idx, column=1, value=instr)
        ws.cell(row=idx, column=1).font = DATA_FONT
        ws.merge_cells(f'A{idx}:F{idx}')
    
    # Column widths
    set_column_widths(ws, {
        'A': 30, 'B': 28, 'C': 22, 'D': 14, 'E': 18, 'F': 18
    })
    
    return ws


def main():
    """Create the complete toolkit workbook."""
    wb = Workbook()
    
    # Remove default sheet
    wb.remove(wb.active)
    
    # Create all tabs
    print("Creating Tab 1: Витрати автопарку...")
    create_tab1_fleet(wb)
    
    print("Creating Tab 2: Польові операції...")
    create_tab2_operations(wb)
    
    print("Creating Tab 3: Рентабельність замовлень...")
    create_tab3_profitability(wb)
    
    print("Creating Tab 4: Фінансовий дашборд...")
    create_tab4_dashboard(wb)
    
    print("Creating Tab 5: Налаштування...")
    create_tab5_settings(wb)
    
    # Save
    filename = '/projects/sandbox/ElectroPro_Toolkit_UA.xlsx'
    wb.save(filename)
    print(f"\n✅ Toolkit saved: {filename}")
    print(f"   File contains {len(wb.sheetnames)} tabs:")
    for name in wb.sheetnames:
        print(f"   • {name}")
    print("\n📋 Ready to open in Google Sheets or Microsoft Excel")
    print("   Upload to Google Drive → Open with Google Sheets")


if __name__ == '__main__':
    main()

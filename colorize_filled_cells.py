#!/usr/bin/env python3
"""
Раскраска заполненных ячеек в зелёный цвет
Все ячейки с данными (не пустые) будут зелёными
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from datetime import datetime
import os

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("РАСКРАСКА ЗАПОЛНЕННЫХ ЯЧЕЕК В ЗЕЛЁНЫЙ")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

print(f"\n1. Загрузка файла {EXCEL_FILE}...")

# 2. Загрузка данных
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")
print(f"   Колонок: {len(df.columns)}")

# 3. Открытие workbook для форматирования
wb = load_workbook(EXCEL_FILE)
ws = wb.active

print("\n2. Применение раскраски...")

# Определение цветов
green_fill = PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid')  # Светло-зелёный
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')  # Синий для заголовка
black_font = Font(color='000000')
white_font = Font(color='FFFFFF', bold=True, size=11)

# Колонки с финансовыми данными (будем красить их ячейки если заполнены)
financial_columns = [
    'Основные средства (1150)',
    'Оборотные активы (1200)',
    'Долгосрочные обязательства (1400)',
    'Краткосрочные обязательства (1500)',
    'Прибыль от продаж (2200)'
]

# Найти индексы этих колонок
financial_col_indices = []
for col_name in financial_columns:
    if col_name in df.columns:
        col_idx = df.columns.get_loc(col_name) + 1  # +1 для Excel (начинается с 1)
        financial_col_indices.append(col_idx)

print(f"   Найдено финансовых колонок: {len(financial_col_indices)}")

# 4. Раскраска ячеек
filled_cells_count = 0

# Проходим по всем строкам данных (пропускаем заголовок)
for row_idx in range(2, len(df) + 2):  # +2: row 1 = header, начинаем со 2
    # Проходим по всем финансовым колонкам
    for col_idx in financial_col_indices:
        cell = ws.cell(row=row_idx, column=col_idx)

        # Если ячейка не пустая - красим в зелёный
        if cell.value is not None and str(cell.value).strip() not in ['', 'nan', 'NaN', 'None']:
            cell.fill = green_fill
            cell.font = black_font
            filled_cells_count += 1

print(f"   ✅ Раскрашено заполненных ячеек: {filled_cells_count}")

# 5. Форматирование заголовка
print("\n3. Форматирование заголовка...")
for col_idx in range(1, len(df.columns) + 1):
    cell = ws.cell(row=1, column=col_idx)
    cell.fill = header_fill
    cell.font = white_font

# 6. Автоширина колонок
print("\n4. Настройка ширины колонок...")
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter

    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass

    adjusted_width = min(max_length + 2, 50)  # Максимум 50 символов
    ws.column_dimensions[column_letter].width = adjusted_width

# 7. Создание backup
print("\n5. Сохранение...")
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_green_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохранение
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 8. Статистика
print("\n" + "=" * 80)
print("СТАТИСТИКА")
print("=" * 80)

# Подсчёт заполненных значений по колонкам
print(f"\n📊 Заполненность финансовых показателей:")
for col_name in financial_columns:
    if col_name in df.columns:
        filled = df[col_name].notna().sum()
        total = len(df)
        percent = (filled / total * 100) if total > 0 else 0
        print(f"   {col_name}")
        print(f"      Заполнено: {filled}/{total} ({percent:.1f}%)")

print(f"\n✅ Всего раскрашено ячеек: {filled_cells_count}")

print("\n" + "=" * 80)
print("ГОТОВО!")
print("=" * 80)
print("\n🎨 Цветовая схема:")
print("   🟢 Зелёный - ячейки с данными (автоматическими или ручными)")
print("   ⬜ Белый - пустые ячейки")
print("   🔵 Синий - заголовок таблицы")
print("\n📦 Backup сохранён на случай, если нужно будет вернуться назад")
print("=" * 80)

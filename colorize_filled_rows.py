#!/usr/bin/env python3
"""
Раскраска целых строк в зелёный цвет
Если в строке есть хотя бы одно финансовое значение - вся строка зелёная
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from datetime import datetime
import os

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("РАСКРАСКА СТРОК С ДАННЫМИ В ЗЕЛЁНЫЙ")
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

# Колонки с финансовыми данными
financial_columns = [
    'Основные средства (1150)',
    'Оборотные активы (1200)',
    'Долгосрочные обязательства (1400)',
    'Краткосрочные обязательства (1500)',
    'Прибыль от продаж (2200)'
]

print(f"   Проверяем заполненность финансовых колонок...")

# 4. Раскраска строк
green_rows_count = 0
white_rows_count = 0

# Проходим по всем строкам данных
for idx, row in df.iterrows():
    excel_row = idx + 2  # +2: row 1 = header, df index starts at 0

    # Проверяем, есть ли хотя бы одно заполненное финансовое значение
    has_data = False
    for col_name in financial_columns:
        if col_name in df.columns:
            value = row[col_name]
            if pd.notna(value) and str(value).strip() not in ['', 'nan', 'NaN', 'None']:
                has_data = True
                break

    # Если есть данные - красим всю строку в зелёный
    if has_data:
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.fill = green_fill
            cell.font = black_font
        green_rows_count += 1
    else:
        # Если нет данных - оставляем белой (на случай если была раскрашена ранее)
        white_rows_count += 1

print(f"   ✅ Зелёных строк (с данными): {green_rows_count}")
print(f"   ⬜ Белых строк (без данных): {white_rows_count}")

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
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_rows_green_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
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

print(f"\n📊 Строки:")
print(f"   Всего компаний: {len(df)}")
print(f"   🟢 С финансовыми данными: {green_rows_count} ({green_rows_count/len(df)*100:.1f}%)")
print(f"   ⬜ Без финансовых данных: {white_rows_count} ({white_rows_count/len(df)*100:.1f}%)")

# Подсчёт заполненности по колонкам
print(f"\n📈 Заполненность финансовых показателей:")
for col_name in financial_columns:
    if col_name in df.columns:
        filled = df[col_name].notna().sum()
        total = len(df)
        percent = (filled / total * 100) if total > 0 else 0
        print(f"   {col_name}")
        print(f"      {filled}/{total} ({percent:.1f}%)")

print("\n" + "=" * 80)
print("ГОТОВО!")
print("=" * 80)
print("\n🎨 Цветовая схема:")
print("   🟢 Зелёный - строки с финансовыми данными (целиком)")
print("   ⬜ Белый - строки без финансовых данных")
print("   🔵 Синий - заголовок таблицы")
print("\n💡 Критерий: строка зелёная, если заполнено хотя бы одно из 5 финансовых полей")
print(f"\n📦 Backup: {backup_file}")
print("=" * 80)

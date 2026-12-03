#!/usr/bin/env python3
"""
Замена разделителя в колонке PRICE с запятой на точку
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
import shutil
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ЗАМЕНА РАЗДЕЛИТЕЛЯ В КОЛОНКЕ PRICE")
print("=" * 80)

# 1. Создание backup
backup_file = EXCEL_FILE.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
shutil.copy2(EXCEL_FILE, backup_file)
print(f"\n📦 Создан backup: {backup_file}")

# 2. Загрузка данных
print(f"\n1. Загрузка файла {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 3. Замена разделителя в колонке PRICE
if 'PRICE' in df.columns:
    print("\n2. Замена разделителя с ',' на '.' в колонке PRICE...")

    # Подсчет изменений
    changed_count = 0

    for idx in df.index:
        if pd.notna(df.loc[idx, 'PRICE']):
            original = str(df.loc[idx, 'PRICE'])
            if ',' in original:
                # Заменяем запятую на точку
                new_value = original.replace(',', '.')
                try:
                    # Проверяем, что это число
                    float(new_value)
                    df.loc[idx, 'PRICE'] = float(new_value)
                    changed_count += 1
                except ValueError:
                    print(f"   ⚠️  Строка {idx}: не удалось преобразовать '{original}' в число")

    print(f"   ✅ Изменено значений: {changed_count}")
else:
    print("\n❌ Колонка PRICE не найдена!")
    exit(1)

# 4. Загрузка workbook для сохранения с форматированием
print("\n3. Сохранение с сохранением форматирования...")
wb = load_workbook(EXCEL_FILE)
ws = wb.active

# Найти колонку PRICE
price_col = None
for idx, col in enumerate(df.columns, start=1):
    if col == 'PRICE':
        price_col = idx
        break

if price_col:
    # Обновить значения в колонке PRICE
    for row_idx in range(2, len(df) + 2):  # +2: строка 1 - заголовок, начинаем со 2
        cell = ws.cell(row=row_idx, column=price_col)
        price_value = df.iloc[row_idx - 2]['PRICE']
        if pd.notna(price_value):
            # Проверяем что значение не пустая строка
            str_val = str(price_value).strip()
            if str_val and str_val != ' ':
                try:
                    cell.value = float(str_val)
                except ValueError:
                    # Пропускаем если не можем преобразовать
                    pass

# 5. Сохранение
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print(f"📊 Изменено значений PRICE: {changed_count}")
print("=" * 80)

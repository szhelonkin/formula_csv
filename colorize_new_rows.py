#!/usr/bin/env python3
"""
Раскраска новых строк в таблице голубым цветом
Новые строки = те, которые есть в ./rep но не были в старой версии financial_data_ocr.csv
"""

import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from datetime import datetime

REP_DIR = "./rep"
FINANCIAL_FILE = "./data/financial_data_ocr.csv"
EXCEL_FILE = "./data/final_table.xlsx"
NEW_SECIDS_FILE = "./data/new_secids_for_coloring.txt"

print("=" * 80)
print("РАСКРАСКА НОВЫХ СТРОК")
print("=" * 80)

# 1. Определяем новые SECID
print("\n1. Определение новых компаний...")

# Получаем все PDF
all_pdfs = set()
if os.path.exists(REP_DIR):
    all_pdfs = {f.replace('.pdf', '') for f in os.listdir(REP_DIR) if f.endswith('.pdf')}
    print(f"   Всего PDF в ./rep: {len(all_pdfs)}")

# Читаем список новых из файла, если он существует
new_secids = set()
if os.path.exists(NEW_SECIDS_FILE):
    with open(NEW_SECIDS_FILE, 'r') as f:
        new_secids = set(line.strip() for line in f if line.strip())
    print(f"   Новых компаний из списка: {len(new_secids)}")
else:
    # Если файла нет, попросим указать вручную
    print("\n   ❌ Файл со списком новых компаний не найден")
    print(f"   Создайте файл {NEW_SECIDS_FILE} со списком SECID (по одному на строку)")
    print("   Или введите SECID новых компаний (через запятую):")
    user_input = input("   > ")
    if user_input.strip():
        new_secids = set(s.strip() for s in user_input.split(','))
        # Сохраняем для будущего использования
        with open(NEW_SECIDS_FILE, 'w') as f:
            for secid in new_secids:
                f.write(f"{secid}\n")
    else:
        print("   ❌ Список пуст, выход")
        exit(1)

if len(new_secids) == 0:
    print("\n✅ Нет новых компаний для раскраски")
    exit(0)

print(f"\n   Будет раскрашено: {len(new_secids)} строк")
print("   Первые 10:", ", ".join(list(new_secids)[:10]))

# 2. Раскраска Excel
print("\n2. Раскраска таблицы...")

if not os.path.exists(EXCEL_FILE):
    print(f"   ❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# Загружаем Excel
wb = load_workbook(EXCEL_FILE)
ws = wb.active
df = pd.read_excel(EXCEL_FILE)

# Цвет для новых строк - яркий голубой
new_row_color = PatternFill(start_color='87CEEB', end_color='87CEEB', fill_type='solid')  # SkyBlue
black_font = Font(color='000000')

# Красим новые строки
colored_count = 0
for idx, row in df.iterrows():
    secid = row['SECID']
    if secid in new_secids:
        # Красим всю строку
        excel_row = idx + 2  # +2: row 1 = header, df index starts at 0
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.fill = new_row_color
            cell.font = black_font
        colored_count += 1

print(f"   ✅ Раскрашено строк: {colored_count}")

# 3. Сохранение
print("\n3. Сохранение...")

# Backup
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_blue_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 4. Итоги
print("\n" + "=" * 80)
print("ГОТОВО!")
print("=" * 80)
print(f"\n✅ Раскрашено голубым цветом: {colored_count} строк")
print("\n📊 Цветовая схема:")
print("   🔵 Голубой (SkyBlue) - новые компании")
print("   🟢 Зеленый - успешная загрузка/полные данные")
print("   🟡 Желтый - частичные данные")
print("   🔴 Розовый - ошибки/не найдено")
print("\n" + "=" * 80)

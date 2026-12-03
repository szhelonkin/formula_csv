#!/usr/bin/env python3
"""
Обработка только новых отчетов и их раскраска другим цветом
1. Находит новые PDF файлы (которых нет в financial_data_ocr.csv)
2. Извлекает из них финансовые данные
3. Обновляет таблицу
4. Красит новые строки голубым цветом
"""

import os
import sys
import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

# Пути
REP_DIR = "./rep"
FINANCIAL_FILE = "./data/financial_data_ocr.csv"
EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ОБРАБОТКА НОВЫХ ОТЧЕТОВ")
print("=" * 80)

# 1. Находим новые PDF файлы
print("\n1. Поиск новых PDF файлов...")

# Получаем список всех PDF в ./rep
all_pdfs = set()
if os.path.exists(REP_DIR):
    all_pdfs = {f.replace('.pdf', '') for f in os.listdir(REP_DIR) if f.endswith('.pdf')}
    print(f"   Найдено PDF файлов в ./rep: {len(all_pdfs)}")
else:
    print(f"   ❌ Папка {REP_DIR} не найдена!")
    exit(1)

# Получаем список уже обработанных SECID
processed_secids = set()
if os.path.exists(FINANCIAL_FILE):
    financial_df = pd.read_csv(FINANCIAL_FILE)
    processed_secids = set(financial_df['SECID'].values)
    print(f"   Уже обработано компаний: {len(processed_secids)}")
else:
    print(f"   Файл {FINANCIAL_FILE} не найден, будут обработаны все PDF")

# Находим новые
new_secids = all_pdfs - processed_secids
print(f"\n   🆕 Новых компаний для обработки: {len(new_secids)}")

if len(new_secids) == 0:
    print("\n✅ Нет новых файлов для обработки!")
    exit(0)

print(f"\n   Список новых компаний (первые 20):")
for secid in list(new_secids)[:20]:
    print(f"      - {secid}")
if len(new_secids) > 20:
    print(f"      ... и еще {len(new_secids) - 20}")

# Сохраняем список новых для последующей раскраски
new_secids_list = list(new_secids)

# 2. Запускаем извлечение данных
print("\n2. Извлечение финансовых данных (это может занять время)...")
print("   " + "-" * 76)
print("   Запустите: python3 extract_financial_data_ocr.py")
print("   " + "-" * 76)
print("\n   После завершения извлечения данных, запустите:")
print("   python3 update_table_smart.py")
print("   а затем снова этот скрипт для раскраски")

# Проверяем, были ли обработаны новые данные
if os.path.exists(FINANCIAL_FILE):
    current_financial_df = pd.read_csv(FINANCIAL_FILE)
    current_processed = set(current_financial_df['SECID'].values)
    newly_processed = new_secids & current_processed

    if len(newly_processed) > 0:
        print(f"\n   ✅ Обнаружено обработанных файлов: {len(newly_processed)}")
        print("   Переходим к обновлению таблицы и раскраске...")
        new_secids = newly_processed
    else:
        print(f"\n   ℹ️  Новые файлы еще не обработаны")
        print("   Запустите сначала: python3 extract_financial_data_ocr.py")
        exit(0)

# 5. Раскрашиваем новые строки голубым цветом
print("\n5. Раскраска новых строк голубым цветом...")

if not os.path.exists(EXCEL_FILE):
    print(f"   ❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# Загружаем Excel
wb = load_workbook(EXCEL_FILE)
ws = wb.active
df = pd.read_excel(EXCEL_FILE)

# Цвет для новых строк - светло-голубой
new_row_color = PatternFill(start_color='ADD8E6', end_color='ADD8E6', fill_type='solid')  # Голубой
black_font = Font(color='000000')

# Находим индексы новых строк
colored_count = 0
for idx, row in df.iterrows():
    secid = row['SECID']
    if secid in new_secids:
        # Красим всю строку в голубой
        excel_row = idx + 2  # +2 потому что row 1 = header, индексация с 0
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.fill = new_row_color
            cell.font = black_font
        colored_count += 1

print(f"   ✅ Раскрашено новых строк: {colored_count}")

# Сохраняем
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_new_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 6. Итоговая статистика
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)
print(f"\n✅ Обработано новых компаний: {len(new_secids)}")
print(f"✅ Раскрашено голубым цветом: {colored_count} строк")
print(f"\n📊 Цветовая схема:")
print("   🔵 Голубой - новые компании, обработанные в этом запуске")
print("   🟢 Зеленый - старые компании с успешной загрузкой")
print("   🟡 Желтый - частичные данные")
print("\n" + "=" * 80)
print("✅ ГОТОВО! Откройте файл в Excel для просмотра")
print("=" * 80)

# Удаляем временный файл
if os.path.exists(temp_list_file):
    os.remove(temp_list_file)

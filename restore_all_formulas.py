#!/usr/bin/env python3
"""
Восстановление ВСЕХ формул в таблице
Используйте этот скрипт после любых изменений через Python/pandas
"""

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ВОССТАНОВЛЕНИЕ ВСЕХ ФОРМУЛ В ТАБЛИЦЕ")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Загрузка workbook
print(f"\n1. Загрузка файла {EXCEL_FILE}...")
wb = load_workbook(EXCEL_FILE)
ws = wb.active

print(f"   ✅ Загружено строк: {ws.max_row - 1}")

# 3. Находим индексы колонок
print(f"\n2. Поиск необходимых колонок...")

headers = [cell.value for cell in ws[1]]

required_cols = {
    'ISSUESIZE': None,
    'PRICE': None,
    'Капитализация': None,
    'Капитал': None,
    'Эффективность капитала': None,
    'Долгосрочные обязательства (1400)': None,
    'Краткосрочные обязательства (1500)': None,
    'Прибыль от продаж (2200)': None
}

missing_cols = []
for col_name in required_cols.keys():
    if col_name in headers:
        required_cols[col_name] = headers.index(col_name) + 1
        letter = get_column_letter(required_cols[col_name])
        print(f"   ✅ {col_name}: колонка {letter}")
    else:
        print(f"   ⚠️  {col_name}: не найдена")
        missing_cols.append(col_name)

if missing_cols:
    print(f"\n   ℹ️  Некоторые колонки отсутствуют, будут пропущены")

# Получаем буквы колонок
issuesize_letter = get_column_letter(required_cols['ISSUESIZE'])
price_letter = get_column_letter(required_cols['PRICE'])
capitalization_letter = get_column_letter(required_cols['Капитализация'])
capital_letter = get_column_letter(required_cols['Капитал']) if required_cols['Капитал'] else None
efficiency_letter = get_column_letter(required_cols['Эффективность капитала']) if required_cols['Эффективность капитала'] else None
long_term_letter = get_column_letter(required_cols['Долгосрочные обязательства (1400)'])
short_term_letter = get_column_letter(required_cols['Краткосрочные обязательства (1500)'])
profit_letter = get_column_letter(required_cols['Прибыль от продаж (2200)'])

# 4. Создаем backup
print(f"\n3. Создание backup...")
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_restore_all_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Backup: {backup_file}")

# 5. Восстанавливаем формулы
print(f"\n4. Восстановление формул...")

total_formulas = 0

# 5.1. Капитализация = ISSUESIZE × PRICE
print(f"\n   📊 Капитализация ({capitalization_letter}):")
cap_count = 0
for row_idx in range(2, ws.max_row + 1):
    formula = f"={issuesize_letter}{row_idx}*{price_letter}{row_idx}"
    cell = ws[f"{capitalization_letter}{row_idx}"]
    cell.value = formula
    cell.number_format = '# ### ### ### ##0'
    cap_count += 1
    total_formulas += 1

print(f"      Формула: ={issuesize_letter}ROW*{price_letter}ROW")
print(f"      ✅ Добавлено: {cap_count} формул")

# 5.2. Капитал = Капитализация + 1000×ДолгОбяз + 1000×КраткОбяз
if capital_letter:
    print(f"\n   💰 Капитал ({capital_letter}):")
    capital_count = 0
    for row_idx in range(2, ws.max_row + 1):
        formula = f"={capitalization_letter}{row_idx}+1000*{long_term_letter}{row_idx}+1000*{short_term_letter}{row_idx}"
        cell = ws[f"{capital_letter}{row_idx}"]
        cell.value = formula
        cell.number_format = '# ### ### ### ##0'
        capital_count += 1
        total_formulas += 1

    print(f"      Формула: ={capitalization_letter}ROW+1000*{long_term_letter}ROW+1000*{short_term_letter}ROW")
    print(f"      ✅ Добавлено: {capital_count} формул")

# 5.3. Эффективность капитала = Прибыль×1000 / Капитал
if efficiency_letter and capital_letter:
    print(f"\n   📈 Эффективность капитала ({efficiency_letter}):")
    eff_count = 0
    for row_idx in range(2, ws.max_row + 1):
        formula = f"={profit_letter}{row_idx}*1000/{capital_letter}{row_idx}"
        cell = ws[f"{efficiency_letter}{row_idx}"]
        cell.value = formula
        cell.number_format = '0.0000'
        eff_count += 1
        total_formulas += 1

    print(f"      Формула: ={profit_letter}ROW*1000/{capital_letter}ROW")
    print(f"      ✅ Добавлено: {eff_count} формул")

# 6. Сохранение
print(f"\n5. Сохранение файла...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 7. Проверка
print(f"\n6. Проверка формул (строка 2)...")

wb_check = load_workbook(EXCEL_FILE)
ws_check = wb_check.active

cap_cell = ws_check[f"{capitalization_letter}2"]
print(f"   Капитализация: {cap_cell.value}")

if capital_letter:
    capital_cell = ws_check[f"{capital_letter}2"]
    print(f"   Капитал: {capital_cell.value}")

if efficiency_letter:
    eff_cell = ws_check[f"{efficiency_letter}2"]
    print(f"   Эффективность: {eff_cell.value}")

# 8. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n✅ Восстановлено {total_formulas} формул:")

print(f"\n   1. Капитализация ({capitalization_letter}):")
print(f"      {issuesize_letter} × {price_letter}")
print(f"      = ISSUESIZE × PRICE")

if capital_letter:
    print(f"\n   2. Капитал ({capital_letter}):")
    print(f"      {capitalization_letter} + 1000×{long_term_letter} + 1000×{short_term_letter}")
    print(f"      = Капитализация + Обязательства")

if efficiency_letter:
    print(f"\n   3. Эффективность капитала ({efficiency_letter}):")
    print(f"      {profit_letter}×1000 / {capital_letter}")
    print(f"      = Прибыль / Капитал")

print(f"\n🔗 Цепочка пересчета:")
if efficiency_letter and capital_letter:
    print(f"   PRICE → Капитализация → Капитал → Эффективность")
elif capital_letter:
    print(f"   PRICE → Капитализация → Капитал")
else:
    print(f"   PRICE → Капитализация")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n💡 ВСЕ формулы восстановлены!")
print(f"\n📝 Сохраните этот скрипт - запускайте его после:")
print(f"   - Обновления данных через Python")
print(f"   - Добавления новых колонок")
print(f"   - Любых изменений, которые могут стереть формулы")
print(f"\n📦 Backup: {backup_file}")
print("=" * 80)

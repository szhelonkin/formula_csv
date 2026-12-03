#!/usr/bin/env python3
"""
Восстановление формул в колонках Капитализация и Капитал
Обе колонки должны содержать формулы Excel
"""

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ВОССТАНОВЛЕНИЕ ФОРМУЛ В КАПИТАЛИЗАЦИИ И КАПИТАЛЕ")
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
    'Долгосрочные обязательства (1400)': None,
    'Краткосрочные обязательства (1500)': None
}

for col_name in required_cols.keys():
    if col_name in headers:
        required_cols[col_name] = headers.index(col_name) + 1
        letter = get_column_letter(required_cols[col_name])
        print(f"   ✅ {col_name}: колонка {letter}")
    else:
        print(f"   ❌ {col_name}: НЕ НАЙДЕНА!")
        exit(1)

# Получаем буквы колонок
issuesize_letter = get_column_letter(required_cols['ISSUESIZE'])
price_letter = get_column_letter(required_cols['PRICE'])
capitalization_letter = get_column_letter(required_cols['Капитализация'])
capital_letter = get_column_letter(required_cols['Капитал'])
long_term_letter = get_column_letter(required_cols['Долгосрочные обязательства (1400)'])
short_term_letter = get_column_letter(required_cols['Краткосрочные обязательства (1500)'])

# 4. Создаем backup
print(f"\n3. Создание backup...")
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_restore_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Backup: {backup_file}")

# 5. Восстанавливаем формулу в Капитализация
print(f"\n4. Восстановление формулы в колонке 'Капитализация'...")

cap_formula_count = 0
for row_idx in range(2, ws.max_row + 1):
    # Формула: =ISSUESIZE * PRICE
    formula = f"={issuesize_letter}{row_idx}*{price_letter}{row_idx}"

    cell = ws[f"{capitalization_letter}{row_idx}"]
    cell.value = formula
    cell.number_format = '# ### ### ### ##0'
    cap_formula_count += 1

print(f"   ✅ Добавлено формул в 'Капитализация': {cap_formula_count}")
print(f"   Формула: ={issuesize_letter}ROW*{price_letter}ROW")

# 6. Проверяем/восстанавливаем формулу в Капитал
print(f"\n5. Проверка формулы в колонке 'Капитал'...")

capital_formula_count = 0
for row_idx in range(2, ws.max_row + 1):
    # Формула: =Капитализация + 1000*ДолгосрОбяз + 1000*КраткосрОбяз
    formula = f"={capitalization_letter}{row_idx}+1000*{long_term_letter}{row_idx}+1000*{short_term_letter}{row_idx}"

    cell = ws[f"{capital_letter}{row_idx}"]
    cell.value = formula
    cell.number_format = '# ### ### ### ##0'
    capital_formula_count += 1

print(f"   ✅ Добавлено формул в 'Капитал': {capital_formula_count}")
print(f"   Формула: ={capitalization_letter}ROW+1000*{long_term_letter}ROW+1000*{short_term_letter}ROW")

# 7. Сохранение
print(f"\n6. Сохранение файла...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 8. Проверка
print(f"\n7. Проверка формул...")

wb_check = load_workbook(EXCEL_FILE)
ws_check = wb_check.active

print(f"\n   Строка 2:")
cap_cell = ws_check[f"{capitalization_letter}2"]
capital_cell = ws_check[f"{capital_letter}2"]

print(f"   Капитализация: {cap_cell.value}")
print(f"   Капитал: {capital_cell.value}")

# 9. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n✅ Восстановлены формулы:")
print(f"\n   1. Капитализация ({capitalization_letter}):")
print(f"      Формула: {issuesize_letter}×{price_letter}")
print(f"      = ISSUESIZE × PRICE")
print(f"      Формул: {cap_formula_count}")

print(f"\n   2. Капитал ({capital_letter}):")
print(f"      Формула: {capitalization_letter}+1000×{long_term_letter}+1000×{short_term_letter}")
print(f"      = Капитализация + 1000×ДолгОбяз + 1000×КраткОбяз")
print(f"      Формул: {capital_formula_count}")

print(f"\n🔗 Связь формул:")
print(f"   PRICE изменяется → Капитализация пересчитывается → Капитал пересчитывается")

print(f"\n📊 Формат чисел: # ### ### ### ##0 (пробел разделяет разряды)")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n💡 Обе колонки теперь содержат формулы Excel")
print(f"   При изменении цены автоматически пересчитаются:")
print(f"   1. Капитализация")
print(f"   2. Капитал")
print(f"\n📦 Backup: {backup_file}")
print("=" * 80)

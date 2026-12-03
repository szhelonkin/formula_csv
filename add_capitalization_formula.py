#!/usr/bin/env python3
"""
Добавление колонки "Капитализация" с ФОРМУЛОЙ Excel
Формула будет автоматически пересчитываться при изменении цены
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ КОЛОНКИ 'КАПИТАЛИЗАЦИЯ' С ФОРМУЛОЙ")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Загрузка таблицы
print(f"\n1. Загрузка таблицы из {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 3. Проверка наличия необходимых колонок
print(f"\n2. Проверка необходимых колонок...")

if 'ISSUESIZE' not in df.columns:
    print(f"   ❌ Колонка ISSUESIZE не найдена!")
    exit(1)

if 'PRICE' not in df.columns:
    print(f"   ❌ Колонка PRICE не найдена!")
    exit(1)

print(f"   ✅ ISSUESIZE: найдена")
print(f"   ✅ PRICE: найдена")

# 4. Подготовка: если колонка Капитализация уже есть - удаляем
if 'Капитализация' in df.columns:
    print(f"\n   ℹ️  Колонка 'Капитализация' уже существует, будет перезаписана")
    df = df.drop(columns=['Капитализация'])

# Добавляем пустую колонку (заполним формулами через openpyxl)
df['Капитализация'] = None

# 5. Перемещаем колонку после PRICE
print(f"\n3. Перестановка колонок...")

cols = df.columns.tolist()
price_idx = cols.index('PRICE')

# Убираем Капитализация
cols.remove('Капитализация')

# Вставляем после PRICE
cols.insert(price_idx + 1, 'Капитализация')

# Переставляем
df = df[cols]

print(f"   ✅ Колонка 'Капитализация' размещена после 'PRICE'")

# 6. Сохраняем DataFrame в Excel
print(f"\n4. Сохранение структуры...")

# Создаем backup
backup_file = './data/backup/final_table_before_formula_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохраняем
df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')

# 7. Добавляем формулы через openpyxl
print(f"\n5. Добавление формул Excel...")

wb = load_workbook(EXCEL_FILE)
ws = wb.active

# Находим индексы колонок
headers = [cell.value for cell in ws[1]]
issuesize_col_idx = headers.index('ISSUESIZE') + 1  # +1 для Excel (начинается с 1)
price_col_idx = headers.index('PRICE') + 1
cap_col_idx = headers.index('Капитализация') + 1

# Получаем буквы колонок
issuesize_col_letter = get_column_letter(issuesize_col_idx)
price_col_letter = get_column_letter(price_col_idx)
cap_col_letter = get_column_letter(cap_col_idx)

print(f"   Колонки:")
print(f"      ISSUESIZE: {issuesize_col_letter}")
print(f"      PRICE: {price_col_letter}")
print(f"      Капитализация: {cap_col_letter}")

# Добавляем формулы для каждой строки (начиная со строки 2, т.к. строка 1 - заголовок)
formula_count = 0
for row_idx in range(2, len(df) + 2):  # +2 потому что строка 1 = заголовок
    # Формула: =ISSUESIZE_COL * PRICE_COL
    # Например: =E2*F2
    formula = f"={issuesize_col_letter}{row_idx}*{price_col_letter}{row_idx}"

    cell = ws[f"{cap_col_letter}{row_idx}"]
    cell.value = formula
    formula_count += 1

print(f"   ✅ Добавлено формул: {formula_count}")

# 8. Форматирование чисел
print(f"\n6. Форматирование чисел...")

# Формат для капитализации: разделитель тысяч, 2 знака после запятой
for row_idx in range(2, len(df) + 2):
    cell = ws[f"{cap_col_letter}{row_idx}"]
    cell.number_format = '#,##0.00'

print(f"   ✅ Применен формат чисел с разделителем тысяч")

# 9. Сохранение с формулами
print(f"\n7. Сохранение файла с формулами...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 10. Проверка - читаем обратно и показываем примеры
print(f"\n8. Проверка формул...")

# Загружаем заново для проверки
wb_check = load_workbook(EXCEL_FILE, data_only=True)  # data_only=True чтобы получить значения
ws_check = wb_check.active

print(f"\n   Примеры вычисленных значений:")
print(f"   {'SECID':<10} {'ISSUESIZE':>15} × {'PRICE':>10} = {'Капитализация':>18}")
print(f"   {'-'*10} {'-'*15}   {'-'*10}   {'-'*18}")

for row_idx in range(2, min(12, len(df) + 2)):  # Первые 10 строк
    secid = ws_check[f"A{row_idx}"].value
    issuesize = ws_check[f"{issuesize_col_letter}{row_idx}"].value
    price = ws_check[f"{price_col_letter}{row_idx}"].value
    cap = ws_check[f"{cap_col_letter}{row_idx}"].value

    if issuesize and price and cap:
        print(f"   {secid:<10} {issuesize:>15,.0f} × {price:>10.2f} = {cap:>18,.2f}")

# 11. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Добавлена колонка: Капитализация")
print(f"   ✅ С ФОРМУЛАМИ Excel (не статические значения!)")
print(f"   Формула: ={issuesize_col_letter}ROW*{price_col_letter}ROW")
print(f"\n   Добавлено формул: {formula_count}")

print(f"\n💡 Как это работает:")
print(f"   1. Откройте файл в Excel")
print(f"   2. Измените цену (PRICE) любой компании")
print(f"   3. Капитализация пересчитается АВТОМАТИЧЕСКИ!")

print(f"\n⚠️  ВАЖНО:")
print(f"   При работе с Python (pandas) формулы НЕ пересчитываются")
print(f"   Формулы работают только в Excel/LibreOffice")
print(f"   Если обновляете таблицу через Python - используйте скрипт add_capitalization.py")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n📦 Backup: {backup_file}")
print(f"📄 Откройте {EXCEL_FILE} в Excel и попробуйте изменить цену!")
print("=" * 80)

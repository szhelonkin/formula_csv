#!/usr/bin/env python3
"""
Добавление колонки "Капитал" с формулой Excel
Формула: Капитализация + 1000×Долгосрочные обязательства (1400) + 1000×Краткосрочные обязательства (1500)

Капитал = общая стоимость компании с учетом долгов
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ КОЛОНКИ 'КАПИТАЛ' С ФОРМУЛОЙ")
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

required_cols = {
    'Капитализация': False,
    'Долгосрочные обязательства (1400)': False,
    'Краткосрочные обязательства (1500)': False
}

for col in required_cols.keys():
    if col in df.columns:
        required_cols[col] = True
        print(f"   ✅ {col}: найдена")
    else:
        print(f"   ❌ {col}: НЕ НАЙДЕНА!")
        exit(1)

# 4. Подготовка: если колонка Капитал уже есть - удаляем
if 'Капитал' in df.columns:
    print(f"\n   ℹ️  Колонка 'Капитал' уже существует, будет перезаписана")
    df = df.drop(columns=['Капитал'])

# Добавляем пустую колонку (заполним формулами через openpyxl)
df['Капитал'] = None

# 5. Перемещаем колонку после Капитализация
print(f"\n3. Перестановка колонок...")

cols = df.columns.tolist()
cap_idx = cols.index('Капитализация')

# Убираем Капитал
cols.remove('Капитал')

# Вставляем после Капитализация
cols.insert(cap_idx + 1, 'Капитал')

# Переставляем
df = df[cols]

print(f"   ✅ Колонка 'Капитал' размещена после 'Капитализация'")

# 6. Сохраняем DataFrame в Excel
print(f"\n4. Сохранение структуры...")

# Создаем backup
backup_file = './data/backup/final_table_before_capital_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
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
capitalization_col_idx = headers.index('Капитализация') + 1
long_term_col_idx = headers.index('Долгосрочные обязательства (1400)') + 1
short_term_col_idx = headers.index('Краткосрочные обязательства (1500)') + 1
capital_col_idx = headers.index('Капитал') + 1

# Получаем буквы колонок
cap_letter = get_column_letter(capitalization_col_idx)
long_letter = get_column_letter(long_term_col_idx)
short_letter = get_column_letter(short_term_col_idx)
capital_letter = get_column_letter(capital_col_idx)

print(f"   Колонки:")
print(f"      Капитализация: {cap_letter}")
print(f"      Долгосрочные обязательства (1400): {long_letter}")
print(f"      Краткосрочные обязательства (1500): {short_letter}")
print(f"      Капитал: {capital_letter}")

# Добавляем формулы для каждой строки
print(f"\n   Формула: Капитал = Капитализация + 1000×Долгоср.обяз. + 1000×Краткоср.обяз.")

formula_count = 0
for row_idx in range(2, len(df) + 2):
    # Формула: =G2+1000*J2+1000*K2
    # G = Капитализация
    # J = Долгосрочные обязательства (1400)
    # K = Краткосрочные обязательства (1500)
    formula = f"={cap_letter}{row_idx}+1000*{long_letter}{row_idx}+1000*{short_letter}{row_idx}"

    cell = ws[f"{capital_letter}{row_idx}"]
    cell.value = formula
    formula_count += 1

print(f"   ✅ Добавлено формул: {formula_count}")

# 8. Форматирование чисел - такой же как у других колонок
print(f"\n6. Форматирование чисел...")

number_format = '# ### ### ### ##0'

for row_idx in range(2, len(df) + 2):
    cell = ws[f"{capital_letter}{row_idx}"]
    cell.number_format = number_format

print(f"   ✅ Применен формат: {number_format}")

# 9. Сохранение с формулами
print(f"\n7. Сохранение файла с формулами...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 10. Проверка - показываем формулу
print(f"\n8. Проверка формул...")

wb_check = load_workbook(EXCEL_FILE)
ws_check = wb_check.active

print(f"\n   Пример формулы (строка 2):")
formula_cell = ws_check[f"{capital_letter}2"]
print(f"   {formula_cell.value}")

print(f"\n   Расшифровка:")
print(f"   Капитал = {cap_letter}2 + 1000×{long_letter}2 + 1000×{short_letter}2")
print(f"   Капитал = Капитализация + 1000×Долгоср.обяз + 1000×Краткоср.обяз")

# 11. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Добавлена колонка: Капитал")
print(f"   ✅ С ФОРМУЛАМИ Excel (автоматический пересчет!)")
print(f"   Формула: Капитализация + 1000×ДО + 1000×КО")

print(f"\n   Где:")
print(f"      ДО = Долгосрочные обязательства (1400)")
print(f"      КО = Краткосрочные обязательства (1500)")

print(f"\n💡 Что показывает 'Капитал':")
print(f"   Общая стоимость компании с учетом долгов")
print(f"   (аналог Enterprise Value)")

print(f"\n📝 Примечание:")
print(f"   Умножение на 1000 потому что обязательства в балансе")
print(f"   указаны в тысячах рублей, а капитализация - в рублях")

print(f"\n   Добавлено формул: {formula_count}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n💡 Формулы будут автоматически пересчитываться при изменении:")
print(f"   - Цены (PRICE)")
print(f"   - Финансовых показателей")
print(f"\n📦 Backup: {backup_file}")
print(f"📄 Откройте {EXCEL_FILE} в Excel!")
print("=" * 80)

#!/usr/bin/env python3
"""
Добавление колонки "Эффективность капитала" с формулой Excel
Формула: Прибыль от продаж (2200) × 1000 / Капитал

Показывает сколько прибыли приносит каждый рубль капитала
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ КОЛОНКИ 'ЭФФЕКТИВНОСТЬ КАПИТАЛА' С ФОРМУЛОЙ")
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
    'Капитал': False,
    'Прибыль от продаж (2200)': False
}

for col in required_cols.keys():
    if col in df.columns:
        required_cols[col] = True
        print(f"   ✅ {col}: найдена")
    else:
        print(f"   ❌ {col}: НЕ НАЙДЕНА!")
        exit(1)

# 4. Подготовка: если колонка уже есть - удаляем
if 'Эффективность капитала' in df.columns:
    print(f"\n   ℹ️  Колонка 'Эффективность капитала' уже существует, будет перезаписана")
    df = df.drop(columns=['Эффективность капитала'])

# Добавляем пустую колонку
df['Эффективность капитала'] = None

# 5. Перемещаем колонку после Капитал
print(f"\n3. Перестановка колонок...")

cols = df.columns.tolist()
capital_idx = cols.index('Капитал')

# Убираем Эффективность капитала
cols.remove('Эффективность капитала')

# Вставляем после Капитал
cols.insert(capital_idx + 1, 'Эффективность капитала')

# Переставляем
df = df[cols]

print(f"   ✅ Колонка 'Эффективность капитала' размещена после 'Капитал'")

# 6. Сохраняем DataFrame в Excel
print(f"\n4. Сохранение структуры...")

# Создаем backup
backup_file = './data/backup/final_table_before_efficiency_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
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
capital_col_idx = headers.index('Капитал') + 1
profit_col_idx = headers.index('Прибыль от продаж (2200)') + 1
efficiency_col_idx = headers.index('Эффективность капитала') + 1

# Получаем буквы колонок
capital_letter = get_column_letter(capital_col_idx)
profit_letter = get_column_letter(profit_col_idx)
efficiency_letter = get_column_letter(efficiency_col_idx)

print(f"   Колонки:")
print(f"      Капитал: {capital_letter}")
print(f"      Прибыль от продаж (2200): {profit_letter}")
print(f"      Эффективность капитала: {efficiency_letter}")

# Добавляем формулы для каждой строки
print(f"\n   Формула: Эффективность = Прибыль×1000 / Капитал")

formula_count = 0
for row_idx in range(2, len(df) + 2):
    # Формула: =M2*1000/H2
    # M = Прибыль от продаж (2200)
    # H = Капитал
    # Умножаем на 1000, т.к. прибыль в тысячах рублей
    formula = f"={profit_letter}{row_idx}*1000/{capital_letter}{row_idx}"

    cell = ws[f"{efficiency_letter}{row_idx}"]
    cell.value = formula
    formula_count += 1

print(f"   ✅ Добавлено формул: {formula_count}")

# 8. Форматирование чисел - с 4 знаками после запятой для процентов
print(f"\n6. Форматирование чисел...")

# Формат: 0.0000 (4 знака после запятой)
# Это будет показывать долю (например, 0.1234 = 12.34%)
number_format = '0.0000'

for row_idx in range(2, len(df) + 2):
    cell = ws[f"{efficiency_letter}{row_idx}"]
    cell.number_format = number_format

print(f"   ✅ Применен формат: {number_format}")
print(f"   (4 знака после запятой для точности)")

# 9. Сохранение с формулами
print(f"\n7. Сохранение файла с формулами...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 10. Проверка - показываем формулу
print(f"\n8. Проверка формул...")

wb_check = load_workbook(EXCEL_FILE)
ws_check = wb_check.active

print(f"\n   Пример формулы (строка 2):")
formula_cell = ws_check[f"{efficiency_letter}2"]
print(f"   {formula_cell.value}")

print(f"\n   Расшифровка:")
print(f"   Эффективность = {profit_letter}2×1000 / {capital_letter}2")
print(f"   Эффективность = Прибыль×1000 / Капитал")

# 11. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Добавлена колонка: Эффективность капитала")
print(f"   ✅ С ФОРМУЛАМИ Excel (автоматический пересчет!)")
print(f"   Формула: Прибыль×1000 / Капитал")

print(f"\n💡 Что показывает 'Эффективность капитала':")
print(f"   Сколько рублей прибыли приносит каждый рубль капитала")
print(f"   Аналог показателя ROC (Return on Capital)")

print(f"\n📈 Интерпретация значений:")
print(f"   0.1000 = 10% (10 копеек прибыли на 1 рубль капитала)")
print(f"   0.2000 = 20% (20 копеек прибыли на 1 рубль капитала)")
print(f"   1.0000 = 100% (1 рубль прибыли на 1 рубль капитала)")
print(f"   Отрицательное значение = убыток")

print(f"\n📝 Примечание:")
print(f"   Умножение на 1000 потому что прибыль в балансе")
print(f"   указана в тысячах рублей, а капитал - в рублях")

print(f"\n   Добавлено формул: {formula_count}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n💡 Формулы будут автоматически пересчитываться при изменении:")
print(f"   - Цены (→ Капитализация → Капитал → Эффективность)")
print(f"   - Прибыли от продаж")
print(f"   - Обязательств")
print(f"\n📦 Backup: {backup_file}")
print(f"📄 Откройте {EXCEL_FILE} в Excel!")
print("=" * 80)

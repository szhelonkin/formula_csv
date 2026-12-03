#!/usr/bin/env python3
"""
Добавление колонки "Рабочий капитал" с формулой Excel
И ВОССТАНОВЛЕНИЕ всех остальных формул, чтобы не потерять их!

Формула: Основные средства (1150)×1000 + Оборотные активы (1200)×1000
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ КОЛОНКИ 'РАБОЧИЙ КАПИТАЛ' + ВОССТАНОВЛЕНИЕ ФОРМУЛ")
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

required_for_new = {
    'Основные средства (1150)': False,
    'Оборотные активы (1200)': False
}

for col in required_for_new.keys():
    if col in df.columns:
        required_for_new[col] = True
        print(f"   ✅ {col}: найдена")
    else:
        print(f"   ❌ {col}: НЕ НАЙДЕНА!")
        exit(1)

# 4. Подготовка: если колонка уже есть - удаляем
if 'Рабочий капитал' in df.columns:
    print(f"\n   ℹ️  Колонка 'Рабочий капитал' уже существует, будет перезаписана")
    df = df.drop(columns=['Рабочий капитал'])

# Добавляем пустую колонку
df['Рабочий капитал'] = None

# 5. Перемещаем колонку после Эффективность капитала (или после Капитал, если Эффективности нет)
print(f"\n3. Перестановка колонок...")

cols = df.columns.tolist()

# Ищем позицию для вставки
if 'Эффективность капитала' in cols:
    insert_after = 'Эффективность капитала'
elif 'Капитал' in cols:
    insert_after = 'Капитал'
else:
    insert_after = 'Капитализация'

insert_idx = cols.index(insert_after)

# Убираем Рабочий капитал
cols.remove('Рабочий капитал')

# Вставляем после выбранной колонки
cols.insert(insert_idx + 1, 'Рабочий капитал')

# Переставляем
df = df[cols]

print(f"   ✅ Колонка 'Рабочий капитал' размещена после '{insert_after}'")

# 6. Сохраняем DataFrame в Excel
print(f"\n4. Сохранение структуры...")

# Создаем backup
backup_file = './data/backup/final_table_before_working_cap_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохраняем
df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')

# 7. Работа с формулами через openpyxl
print(f"\n5. Добавление формул через openpyxl...")

wb = load_workbook(EXCEL_FILE)
ws = wb.active

# Находим ВСЕ необходимые колонки
headers = [cell.value for cell in ws[1]]

all_cols = {
    'ISSUESIZE': None,
    'PRICE': None,
    'Капитализация': None,
    'Капитал': None,
    'Эффективность капитала': None,
    'Рабочий капитал': None,
    'Основные средства (1150)': None,
    'Оборотные активы (1200)': None,
    'Долгосрочные обязательства (1400)': None,
    'Краткосрочные обязательства (1500)': None,
    'Прибыль от продаж (2200)': None
}

for col_name in all_cols.keys():
    if col_name in headers:
        all_cols[col_name] = headers.index(col_name) + 1
        letter = get_column_letter(all_cols[col_name])
        print(f"   ✅ {col_name}: {letter}")

# Получаем буквы колонок
issuesize_letter = get_column_letter(all_cols['ISSUESIZE'])
price_letter = get_column_letter(all_cols['PRICE'])
cap_letter = get_column_letter(all_cols['Капитализация'])
capital_letter = get_column_letter(all_cols['Капитал']) if all_cols['Капитал'] else None
eff_letter = get_column_letter(all_cols['Эффективность капитала']) if all_cols['Эффективность капитала'] else None
working_cap_letter = get_column_letter(all_cols['Рабочий капитал'])
fixed_assets_letter = get_column_letter(all_cols['Основные средства (1150)'])
current_assets_letter = get_column_letter(all_cols['Оборотные активы (1200)'])
long_term_letter = get_column_letter(all_cols['Долгосрочные обязательства (1400)'])
short_term_letter = get_column_letter(all_cols['Краткосрочные обязательства (1500)'])
profit_letter = get_column_letter(all_cols['Прибыль от продаж (2200)'])

# 8. ВОССТАНАВЛИВАЕМ ВСЕ ФОРМУЛЫ + добавляем новую
print(f"\n6. Восстановление и добавление формул...")

total_formulas = 0

# 8.1. Капитализация
print(f"\n   📊 Капитализация ({cap_letter}):")
for row_idx in range(2, len(df) + 2):
    formula = f"={issuesize_letter}{row_idx}*{price_letter}{row_idx}"
    ws[f"{cap_letter}{row_idx}"].value = formula
    ws[f"{cap_letter}{row_idx}"].number_format = '# ### ### ### ##0'
    total_formulas += 1
print(f"      ✅ {len(df)} формул")

# 8.2. Капитал
if capital_letter:
    print(f"\n   💰 Капитал ({capital_letter}):")
    for row_idx in range(2, len(df) + 2):
        formula = f"={cap_letter}{row_idx}+1000*{long_term_letter}{row_idx}+1000*{short_term_letter}{row_idx}"
        ws[f"{capital_letter}{row_idx}"].value = formula
        ws[f"{capital_letter}{row_idx}"].number_format = '# ### ### ### ##0'
        total_formulas += 1
    print(f"      ✅ {len(df)} формул")

# 8.3. Эффективность капитала
if eff_letter and capital_letter:
    print(f"\n   📈 Эффективность капитала ({eff_letter}):")
    for row_idx in range(2, len(df) + 2):
        formula = f"={profit_letter}{row_idx}*1000/{capital_letter}{row_idx}"
        ws[f"{eff_letter}{row_idx}"].value = formula
        ws[f"{eff_letter}{row_idx}"].number_format = '0.0000'
        total_formulas += 1
    print(f"      ✅ {len(df)} формул")

# 8.4. Рабочий капитал (НОВАЯ КОЛОНКА)
print(f"\n   🏭 Рабочий капитал ({working_cap_letter}) - НОВАЯ:")
for row_idx in range(2, len(df) + 2):
    # Формула: Основные средства×1000 + Оборотные активы×1000
    formula = f"={fixed_assets_letter}{row_idx}*1000+{current_assets_letter}{row_idx}*1000"
    ws[f"{working_cap_letter}{row_idx}"].value = formula
    ws[f"{working_cap_letter}{row_idx}"].number_format = '# ### ### ### ##0'
    total_formulas += 1

print(f"      Формула: ={fixed_assets_letter}ROW*1000+{current_assets_letter}ROW*1000")
print(f"      ✅ {len(df)} формул")

# 9. Сохранение
print(f"\n7. Сохранение файла...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 10. Проверка
print(f"\n8. Проверка формул (строка 2)...")

wb_check = load_workbook(EXCEL_FILE)
ws_check = wb_check.active

print(f"   Капитализация: {ws_check[f'{cap_letter}2'].value}")
if capital_letter:
    print(f"   Капитал: {ws_check[f'{capital_letter}2'].value}")
if eff_letter:
    print(f"   Эффективность: {ws_check[f'{eff_letter}2'].value}")
print(f"   Рабочий капитал: {ws_check[f'{working_cap_letter}2'].value}")

# 11. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n✅ Всего формул в таблице: {total_formulas}")

print(f"\n📊 Формулы:")
print(f"   1. Капитализация = ISSUESIZE × PRICE")
if capital_letter:
    print(f"   2. Капитал = Капитализация + Обязательства")
if eff_letter:
    print(f"   3. Эффективность = Прибыль / Капитал")
print(f"   4. Рабочий капитал = ОсновСредства×1000 + ОборотныеАктивы×1000 (НОВАЯ)")

print(f"\n💡 Что показывает 'Рабочий капитал':")
print(f"   Общая стоимость активов компании")
print(f"   = Основные средства + Оборотные активы")
print(f"   (материальная база для работы)")

print(f"\n📝 Примечание:")
print(f"   Умножение на 1000 - пересчет из тыс. руб. в рубли")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n🎉 Все формулы сохранены и работают!")
print(f"📦 Backup: {backup_file}")
print("=" * 80)

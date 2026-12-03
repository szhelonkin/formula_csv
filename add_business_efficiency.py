#!/usr/bin/env python3
"""
Добавление колонки "Эффективность бизнеса" с формулой Excel
И ВОССТАНОВЛЕНИЕ всех остальных формул!

Формула: Прибыль от продаж (2200)×1000 / Рабочий капитал
Показывает сколько прибыли приносит каждый рубль активов
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ 'ЭФФЕКТИВНОСТЬ БИЗНЕСА' + ВОССТАНОВЛЕНИЕ ФОРМУЛ")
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
    'Рабочий капитал': False,
    'Прибыль от продаж (2200)': False
}

for col in required_for_new.keys():
    if col in df.columns:
        required_for_new[col] = True
        print(f"   ✅ {col}: найдена")
    else:
        print(f"   ❌ {col}: НЕ НАЙДЕНА!")
        exit(1)

# 4. Подготовка: если колонка уже есть - удаляем
if 'Эффективность бизнеса' in df.columns:
    print(f"\n   ℹ️  Колонка 'Эффективность бизнеса' уже существует, будет перезаписана")
    df = df.drop(columns=['Эффективность бизнеса'])

# Добавляем пустую колонку
df['Эффективность бизнеса'] = None

# 5. Перемещаем колонку после Рабочий капитал
print(f"\n3. Перестановка колонок...")

cols = df.columns.tolist()
working_cap_idx = cols.index('Рабочий капитал')

# Убираем Эффективность бизнеса
cols.remove('Эффективность бизнеса')

# Вставляем после Рабочий капитал
cols.insert(working_cap_idx + 1, 'Эффективность бизнеса')

# Переставляем
df = df[cols]

print(f"   ✅ Колонка 'Эффективность бизнеса' размещена после 'Рабочий капитал'")

# 6. Сохраняем DataFrame в Excel
print(f"\n4. Сохранение структуры...")

# Создаем backup
backup_file = './data/backup/final_table_before_business_eff_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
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
    'Эффективность бизнеса': None,
    'Основные средства (1150)': None,
    'Оборотные активы (1200)': None,
    'Долгосрочные обязательства (1400)': None,
    'Краткосрочные обязательства (1500)': None,
    'Прибыль от продаж (2200)': None
}

for col_name in all_cols.keys():
    if col_name in headers:
        all_cols[col_name] = headers.index(col_name) + 1

# Получаем буквы колонок
issuesize_letter = get_column_letter(all_cols['ISSUESIZE'])
price_letter = get_column_letter(all_cols['PRICE'])
cap_letter = get_column_letter(all_cols['Капитализация'])
capital_letter = get_column_letter(all_cols['Капитал']) if all_cols['Капитал'] else None
eff_cap_letter = get_column_letter(all_cols['Эффективность капитала']) if all_cols['Эффективность капитала'] else None
working_cap_letter = get_column_letter(all_cols['Рабочий капитал'])
business_eff_letter = get_column_letter(all_cols['Эффективность бизнеса'])
fixed_assets_letter = get_column_letter(all_cols['Основные средства (1150)'])
current_assets_letter = get_column_letter(all_cols['Оборотные активы (1200)'])
long_term_letter = get_column_letter(all_cols['Долгосрочные обязательства (1400)'])
short_term_letter = get_column_letter(all_cols['Краткосрочные обязательства (1500)'])
profit_letter = get_column_letter(all_cols['Прибыль от продаж (2200)'])

print(f"   Найдены все необходимые колонки")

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
if eff_cap_letter and capital_letter:
    print(f"\n   📈 Эффективность капитала ({eff_cap_letter}):")
    for row_idx in range(2, len(df) + 2):
        formula = f"={profit_letter}{row_idx}*1000/{capital_letter}{row_idx}"
        ws[f"{eff_cap_letter}{row_idx}"].value = formula
        ws[f"{eff_cap_letter}{row_idx}"].number_format = '0.0000'
        total_formulas += 1
    print(f"      ✅ {len(df)} формул")

# 8.4. Рабочий капитал
print(f"\n   🏭 Рабочий капитал ({working_cap_letter}):")
for row_idx in range(2, len(df) + 2):
    formula = f"={fixed_assets_letter}{row_idx}*1000+{current_assets_letter}{row_idx}*1000"
    ws[f"{working_cap_letter}{row_idx}"].value = formula
    ws[f"{working_cap_letter}{row_idx}"].number_format = '# ### ### ### ##0'
    total_formulas += 1
print(f"      ✅ {len(df)} формул")

# 8.5. Эффективность бизнеса (НОВАЯ КОЛОНКА)
print(f"\n   💼 Эффективность бизнеса ({business_eff_letter}) - НОВАЯ:")
for row_idx in range(2, len(df) + 2):
    # Формула: Прибыль×1000 / Рабочий капитал
    formula = f"={profit_letter}{row_idx}*1000/{working_cap_letter}{row_idx}"
    ws[f"{business_eff_letter}{row_idx}"].value = formula
    ws[f"{business_eff_letter}{row_idx}"].number_format = '0.0000'
    total_formulas += 1

print(f"      Формула: ={profit_letter}ROW*1000/{working_cap_letter}ROW")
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
if eff_cap_letter:
    print(f"   Эффективность капитала: {ws_check[f'{eff_cap_letter}2'].value}")
print(f"   Рабочий капитал: {ws_check[f'{working_cap_letter}2'].value}")
print(f"   Эффективность бизнеса: {ws_check[f'{business_eff_letter}2'].value}")

# 11. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n✅ Всего формул в таблице: {total_formulas}")

print(f"\n📊 Все формулы:")
print(f"   1. Капитализация = ISSUESIZE × PRICE")
if capital_letter:
    print(f"   2. Капитал = Капитализация + Обязательства")
if eff_cap_letter:
    print(f"   3. Эффективность капитала = Прибыль / Капитал")
print(f"   4. Рабочий капитал = ОсновСредства + ОборотныеАктивы")
print(f"   5. Эффективность бизнеса = Прибыль / Рабочий капитал (НОВАЯ)")

print(f"\n💡 Что показывает 'Эффективность бизнеса':")
print(f"   Рентабельность активов (ROA)")
print(f"   Сколько прибыли приносит каждый рубль активов компании")

print(f"\n📈 Интерпретация:")
print(f"   0.1000 = 10% (10 коп. прибыли на 1 руб. активов)")
print(f"   0.2000 = 20% (20 коп. прибыли на 1 руб. активов)")
print(f"   Чем выше - тем эффективнее используются активы")

print(f"\n🔗 Связь показателей:")
print(f"   Эффективность капитала = Прибыль / (Капитализация + Долги)")
print(f"   Эффективность бизнеса = Прибыль / (Основные + Оборотные активы)")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n🎉 Все 5 колонок с формулами работают!")
print(f"📦 Backup: {backup_file}")
print("=" * 80)

#!/usr/bin/env python3
"""
Вычисление всех расчетных колонок и добавление рейтинга эффективности бизнеса
Вычисляет значения из формул, сортирует по убыванию эффективности, проставляет рейтинги
"""

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ВЫЧИСЛЕНИЕ ПОКАЗАТЕЛЕЙ И ДОБАВЛЕНИЕ РЕЙТИНГА")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Создаем backup
print(f"\n1. Создание backup...")
backup_file = f'./data/backup/final_table_before_calc_rating_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Backup: {backup_file}")

# 3. Загрузка данных
print(f"\n2. Загрузка данных из {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE, engine='openpyxl')
print(f"   Загружено строк: {len(df)}")

# 4. Вычисление всех расчетных показателей
print(f"\n3. Вычисление расчетных показателей...")

# Преобразуем числовые колонки
numeric_cols = ['ISSUESIZE', 'PRICE', 'Основные средства (1150)', 'Оборотные активы (1200)',
                'Долгосрочные обязательства (1400)', 'Краткосрочные обязательства (1500)',
                'Прибыль от продаж (2200)']

for col in numeric_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors='coerce')

# Капитализация = ISSUESIZE × PRICE
df['Капитализация_calc'] = df['ISSUESIZE'] * df['PRICE']
print(f"   ✅ Капитализация вычислена")

# Капитал = Капитализация + 1000×Долгоср + 1000×Краткоср
df['Капитал_calc'] = (df['Капитализация_calc'] +
                       1000 * df['Долгосрочные обязательства (1400)'].fillna(0) +
                       1000 * df['Краткосрочные обязательства (1500)'].fillna(0))
print(f"   ✅ Капитал вычислен")

# Рабочий капитал = Основные средства×1000 + Оборотные активы×1000
df['Рабочий капитал_calc'] = (df['Основные средства (1150)'].fillna(0) * 1000 +
                                df['Оборотные активы (1200)'].fillna(0) * 1000)
print(f"   ✅ Рабочий капитал вычислен")

# Эффективность капитала = Прибыль×1000 / Капитал
df['Эффективность капитала_calc'] = np.where(
    df['Капитал_calc'] != 0,
    df['Прибыль от продаж (2200)'] * 1000 / df['Капитал_calc'],
    np.nan
)
print(f"   ✅ Эффективность капитала вычислена")

# Эффективность бизнеса = Прибыль×1000 / Рабочий капитал
df['Эффективность бизнеса_calc'] = np.where(
    df['Рабочий капитал_calc'] != 0,
    df['Прибыль от продаж (2200)'] * 1000 / df['Рабочий капитал_calc'],
    np.nan
)
print(f"   ✅ Эффективность бизнеса вычислена")

# 5. Анализ данных
print(f"\n4. Анализ эффективности бизнеса...")
has_eff = df['Эффективность бизнеса_calc'].notna()
print(f"   Строк с эффективностью: {has_eff.sum()}")
print(f"   Строк без эффективности: {(~has_eff).sum()}")

# 6. Сортировка
print(f"\n5. Сортировка по убыванию эффективности бизнеса...")

# Разделяем DataFrame
df_with_eff = df[df['Эффективность бизнеса_calc'].notna()].copy()
df_without_eff = df[df['Эффективность бизнеса_calc'].isna()].copy()

# Сортируем по убыванию
df_with_eff = df_with_eff.sort_values('Эффективность бизнеса_calc', ascending=False)

# Объединяем
df_sorted = pd.concat([df_with_eff, df_without_eff], ignore_index=True)

print(f"   ✅ Сортировка выполнена")

# 7. Добавление рейтинга
print(f"\n6. Добавление рейтингов...")

# Проверяем есть ли уже колонка рейтинга
if 'Рейтинг ЭБ' not in df_sorted.columns:
    df_sorted['Рейтинг ЭБ'] = None

# Проставляем рейтинги
if len(df_with_eff) > 0:
    df_sorted.loc[:len(df_with_eff)-1, 'Рейтинг ЭБ'] = range(1, len(df_with_eff) + 1)
    print(f"   ✅ Проставлено рейтингов: {len(df_with_eff)}")
else:
    print(f"   ⚠️  Нет строк с эффективностью для проставления рейтингов")

# 8. Перестановка колонок
print(f"\n7. Перестановка колонок...")

# Удаляем временные вычисленные колонки из финального DataFrame
# Сохраняем их значения в основные колонки
df_sorted['Капитализация'] = df_sorted['Капитализация_calc']
df_sorted['Капитал'] = df_sorted['Капитал_calc']
df_sorted['Рабочий капитал'] = df_sorted['Рабочий капитал_calc']
df_sorted['Эффективность капитала'] = df_sorted['Эффективность капитала_calc']
df_sorted['Эффективность бизнеса'] = df_sorted['Эффективность бизнеса_calc']

# Удаляем временные колонки
df_sorted = df_sorted.drop(columns=['Капитализация_calc', 'Капитал_calc', 'Рабочий капитал_calc',
                                     'Эффективность капитала_calc', 'Эффективность бизнеса_calc'])

# Располагаем Рейтинг ЭБ после Эффективность бизнеса
cols = df_sorted.columns.tolist()
if 'Эффективность бизнеса' in cols and 'Рейтинг ЭБ' in cols:
    eff_idx = cols.index('Эффективность бизнеса')
    cols.remove('Рейтинг ЭБ')
    cols.insert(eff_idx + 1, 'Рейтинг ЭБ')
    df_sorted = df_sorted[cols]

print(f"   ✅ Колонка 'Рейтинг ЭБ' размещена после 'Эффективность бизнеса'")

# 9. Сохранение данных
print(f"\n8. Сохранение данных...")
df_sorted.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Данные сохранены")

# 10. Восстановление ФОРМУЛ через openpyxl
print(f"\n9. Восстановление формул Excel...")

wb = load_workbook(EXCEL_FILE)
ws = wb.active

# Получаем заголовки
headers = [cell.value for cell in ws[1]]

# Находим колонки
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

# Буквы колонок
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

total_formulas = 0

# Капитализация
for row_idx in range(2, ws.max_row + 1):
    formula = f"={issuesize_letter}{row_idx}*{price_letter}{row_idx}"
    ws[f"{cap_letter}{row_idx}"].value = formula
    ws[f"{cap_letter}{row_idx}"].number_format = '# ### ### ### ##0'
    total_formulas += 1

# Капитал
if capital_letter:
    for row_idx in range(2, ws.max_row + 1):
        formula = f"={cap_letter}{row_idx}+1000*{long_term_letter}{row_idx}+1000*{short_term_letter}{row_idx}"
        ws[f"{capital_letter}{row_idx}"].value = formula
        ws[f"{capital_letter}{row_idx}"].number_format = '# ### ### ### ##0'
        total_formulas += 1

# Эффективность капитала
if eff_cap_letter and capital_letter:
    for row_idx in range(2, ws.max_row + 1):
        formula = f"={profit_letter}{row_idx}*1000/{capital_letter}{row_idx}"
        ws[f"{eff_cap_letter}{row_idx}"].value = formula
        ws[f"{eff_cap_letter}{row_idx}"].number_format = '0.0000'
        total_formulas += 1

# Рабочий капитал
for row_idx in range(2, ws.max_row + 1):
    formula = f"={fixed_assets_letter}{row_idx}*1000+{current_assets_letter}{row_idx}*1000"
    ws[f"{working_cap_letter}{row_idx}"].value = formula
    ws[f"{working_cap_letter}{row_idx}"].number_format = '# ### ### ### ##0'
    total_formulas += 1

# Эффективность бизнеса
for row_idx in range(2, ws.max_row + 1):
    formula = f"={profit_letter}{row_idx}*1000/{working_cap_letter}{row_idx}"
    ws[f"{business_eff_letter}{row_idx}"].value = formula
    ws[f"{business_eff_letter}{row_idx}"].number_format = '0.0000'
    total_formulas += 1

print(f"   ✅ Восстановлено формул: {total_formulas}")

# 11. Сохранение
print(f"\n10. Сохранение файла с формулами...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 12. Проверка топ-5
print(f"\n11. Проверка результата (топ-5)...")

print(f"\n   Топ-5 по эффективности бизнеса:")
print(f"   {'Рейтинг':<10} {'SECID':<15} {'Эффективность':<20}")
print(f"   {'-'*50}")

for idx in range(min(5, len(df_sorted))):
    if 'Рейтинг ЭБ' in df_sorted.columns and 'SECID' in df_sorted.columns:
        rating = df_sorted.iloc[idx]['Рейтинг ЭБ']
        secid = df_sorted.iloc[idx]['SECID']
        # Используем вычисленное значение для проверки
        business_eff = df_sorted.iloc[idx]['Эффективность бизнеса']

        rating_str = str(int(rating)) if pd.notna(rating) else 'N/A'
        eff_str = f"{business_eff:.4f}" if pd.notna(business_eff) else 'N/A'

        print(f"   {rating_str:<10} {secid:<15} {eff_str:<20}")

# 13. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

if 'Рейтинг ЭБ' in headers:
    rating_idx = headers.index('Рейтинг ЭБ') + 1
    rating_letter = get_column_letter(rating_idx)
    print(f"\n✅ Добавлена колонка: Рейтинг ЭБ ({rating_letter})")
else:
    print(f"\n✅ Добавлена колонка: Рейтинг ЭБ")

print(f"   Размещена после 'Эффективность бизнеса'")

print(f"\n📊 Сортировка:")
print(f"   Все строки упорядочены по убыванию эффективности бизнеса")
print(f"   Компании с данными: {len(df_with_eff)} (рейтинг 1-{len(df_with_eff)})")
print(f"   Компании без данных: {len(df_without_eff)} (в конце таблицы)")

print(f"\n🏆 Рейтинг:")
print(f"   1 = самая высокая эффективность бизнеса")
if len(df_with_eff) > 0:
    print(f"   {len(df_with_eff)} = самая низкая эффективность")

print(f"\n✅ Всего формул восстановлено: {total_formulas}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n📦 Backup: {backup_file}")
print(f"📄 Откройте {EXCEL_FILE} в Excel для автопересчета формул!")
print("=" * 80)

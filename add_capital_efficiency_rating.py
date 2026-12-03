#!/usr/bin/env python3
"""
Добавление колонки "Рейтинг ЭК" (Рейтинг Эффективности Капитала)
Сортировка по убыванию эффективности капитала и проставление рейтинга 1, 2, 3...
"""

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ РЕЙТИНГА ЭФФЕКТИВНОСТИ КАПИТАЛА")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Создаем backup
print(f"\n1. Создание backup...")
backup_file = f'./data/backup/final_table_before_cap_eff_rating_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Backup: {backup_file}")

# 3. Загрузка данных
print(f"\n2. Загрузка данных из {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE, engine='openpyxl')
print(f"   Загружено строк: {len(df)}")

# 4. Вычисление всех необходимых показателей
print(f"\n3. Вычисление показателей...")

# Преобразуем числовые колонки
numeric_cols = ['ISSUESIZE', 'PRICE', 'Основные средства (1150)', 'Оборотные активы (1200)',
                'Долгосрочные обязательства (1400)', 'Краткосрочные обязательства (1500)',
                'Прибыль от продаж (2200)']

for col in numeric_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors='coerce')

# Вычисляем Капитализацию
df['Капитализация_calc'] = df['ISSUESIZE'] * df['PRICE']
print(f"   ✅ Капитализация вычислена")

# Вычисляем Капитал
df['Капитал_calc'] = (df['Капитализация_calc'] +
                       1000 * df['Долгосрочные обязательства (1400)'].fillna(0) +
                       1000 * df['Краткосрочные обязательства (1500)'].fillna(0))
print(f"   ✅ Капитал вычислен")

# Вычисляем Эффективность капитала
df['Эффективность капитала_calc'] = np.where(
    df['Капитал_calc'] != 0,
    df['Прибыль от продаж (2200)'] * 1000 / df['Капитал_calc'],
    np.nan
)
print(f"   ✅ Эффективность капитала вычислена")

# Обновляем основные колонки вычисленными значениями
df['Капитализация'] = df['Капитализация_calc']
df['Капитал'] = df['Капитал_calc']
df['Эффективность капитала'] = df['Эффективность капитала_calc']

# Удаляем временные колонки
df = df.drop(columns=['Капитализация_calc', 'Капитал_calc', 'Эффективность капитала_calc'])

has_eff = df['Эффективность капитала'].notna()
print(f"   Строк с эффективностью капитала: {has_eff.sum()}")
print(f"   Строк без эффективности: {(~has_eff).sum()}")

# 5. Проверка текущей сортировки
print(f"\n4. Проверка текущей сортировки...")
print(f"   ℹ️  Текущая сортировка: по Эффективности бизнеса")
print(f"   Нужно отсортировать по: Эффективности капитала")

# 6. Создание рейтинга БЕЗ изменения порядка строк
print(f"\n5. Создание рейтинга эффективности капитала...")

# Создаем временную колонку для ранжирования
# rank(ascending=False) даст 1 самому большому значению
df['Рейтинг ЭК'] = df['Эффективность капитала'].rank(ascending=False, method='min', na_option='keep')

# Преобразуем в целые числа (NaN останутся как NaN)
df['Рейтинг ЭК'] = df['Рейтинг ЭК'].astype('Int64')  # Int64 поддерживает NaN

rating_count = df['Рейтинг ЭК'].notna().sum()
print(f"   ✅ Проставлено рейтингов: {rating_count}")

# 7. Перестановка колонок - размещаем Рейтинг ЭК после Эффективность капитала
print(f"\n6. Перестановка колонок...")

cols = df.columns.tolist()
if 'Эффективность капитала' in cols and 'Рейтинг ЭК' in cols:
    eff_cap_idx = cols.index('Эффективность капитала')
    cols.remove('Рейтинг ЭК')
    cols.insert(eff_cap_idx + 1, 'Рейтинг ЭК')
    df = df[cols]

print(f"   ✅ Колонка 'Рейтинг ЭК' размещена после 'Эффективность капитала'")

# 8. Сохранение данных
print(f"\n7. Сохранение данных...")
df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Данные сохранены")

# 9. Восстановление ФОРМУЛ через openpyxl
print(f"\n8. Восстановление формул Excel...")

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

# 10. Сохранение
print(f"\n9. Сохранение файла с формулами...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 11. Проверка топ-5 по эффективности капитала
print(f"\n10. Проверка результата (топ-5 по эффективности капитала)...")

# Сортируем для показа топ-5
df_sorted = df.sort_values('Эффективность капитала', ascending=False, na_position='last')

print(f"\n   Топ-5 по эффективности капитала:")
print(f"   {'Рейтинг ЭК':<12} {'SECID':<15} {'Эфф. капитала':<20}")
print(f"   {'-'*52}")

for idx in range(min(5, len(df_sorted))):
    if 'Рейтинг ЭК' in df_sorted.columns and 'SECID' in df_sorted.columns:
        rating = df_sorted.iloc[idx]['Рейтинг ЭК']
        secid = df_sorted.iloc[idx]['SECID']
        cap_eff = df_sorted.iloc[idx]['Эффективность капитала']

        rating_str = str(int(rating)) if pd.notna(rating) else 'N/A'
        eff_str = f"{cap_eff:.4f}" if pd.notna(cap_eff) else 'N/A'

        print(f"   {rating_str:<12} {secid:<15} {eff_str:<20}")

# 12. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

if 'Рейтинг ЭК' in headers:
    rating_idx = headers.index('Рейтинг ЭК') + 1
    rating_letter = get_column_letter(rating_idx)
    print(f"\n✅ Добавлена колонка: Рейтинг ЭК ({rating_letter})")
else:
    print(f"\n✅ Добавлена колонка: Рейтинг ЭК")

print(f"   Размещена после 'Эффективность капитала'")

print(f"\n📊 Рейтинг:")
print(f"   Компаний с рейтингом: {rating_count}")
print(f"   Рейтинги проставлены на основе эффективности капитала")
print(f"   1 = самая высокая эффективность капитала")
if rating_count > 0:
    print(f"   {rating_count} = самая низкая эффективность капитала")

print(f"\n⚠️  Важно:")
print(f"   Порядок строк НЕ изменен (остался по Эффективности бизнеса)")
print(f"   Рейтинг ЭК показывает позицию по Эффективности капитала")
print(f"   Рейтинг ЭБ показывает позицию по Эффективности бизнеса")

print(f"\n✅ Всего формул восстановлено: {total_formulas}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n📦 Backup: {backup_file}")
print(f"📄 Откройте {EXCEL_FILE} в Excel!")
print("=" * 80)

#!/usr/bin/env python3
"""
Добавление колонки "Рейтинг эффективности бизнеса"
Упорядочивание по убыванию эффективности бизнеса и проставление рейтинга 1, 2, 3...
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ РЕЙТИНГА ЭФФЕКТИВНОСТИ БИЗНЕСА")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Создаем backup
print(f"\n1. Создание backup...")
backup_file = './data/backup/final_table_before_rating_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Backup: {backup_file}")

# 3. Загрузка через pandas для получения вычисленных значений
print(f"\n2. Загрузка данных...")
df = pd.read_excel(EXCEL_FILE, engine='openpyxl')
print(f"   Загружено строк: {len(df)}")

# 4. Проверка наличия колонки "Эффективность бизнеса"
if 'Эффективность бизнеса' not in df.columns:
    print(f"\n❌ Колонка 'Эффективность бизнеса' не найдена!")
    exit(1)

print(f"   ✅ Колонка 'Эффективность бизнеса' найдена")

# 5. Считываем значения эффективности
print(f"\n3. Анализ эффективности бизнеса...")

# Добавляем индекс для отслеживания исходного порядка
df['original_index'] = range(len(df))

# Проверяем сколько строк имеют значения эффективности
has_eff = df['Эффективность бизнеса'].notna()
print(f"   Строк с эффективностью: {has_eff.sum()}")
print(f"   Строк без эффективности: {(~has_eff).sum()}")

# 6. Сортировка по эффективности бизнеса (по убыванию)
print(f"\n4. Сортировка по убыванию эффективности бизнеса...")

# Разделяем DataFrame на строки с эффективностью и без
df_with_eff = df[df['Эффективность бизнеса'].notna()].copy()
df_without_eff = df[df['Эффективность бизнеса'].isna()].copy()

# Сортируем строки с эффективностью по убыванию
df_with_eff = df_with_eff.sort_values('Эффективность бизнеса', ascending=False)

# Объединяем: сначала с эффективностью, потом без
df_sorted = pd.concat([df_with_eff, df_without_eff], ignore_index=True)

print(f"   ✅ Сортировка выполнена")

# 7. Добавляем колонку "Рейтинг ЭБ"
print(f"\n5. Добавление колонки 'Рейтинг ЭБ'...")

# Добавляем колонку рейтинга
df_sorted['Рейтинг ЭБ'] = None

# Проставляем рейтинги для строк с эффективностью
df_sorted.loc[:len(df_with_eff)-1, 'Рейтинг ЭБ'] = range(1, len(df_with_eff) + 1)

# Удаляем временный индекс
df_sorted = df_sorted.drop(columns=['original_index'])

print(f"   ✅ Колонка 'Рейтинг ЭБ' добавлена")
print(f"   Рейтингов проставлено: {len(df_with_eff)}")

# 8. Перемещаем колонку "Рейтинг ЭБ" после "Эффективность бизнеса"
print(f"\n6. Перестановка колонок...")

cols = df_sorted.columns.tolist()
eff_idx = cols.index('Эффективность бизнеса')

# Убираем Рейтинг ЭБ
cols.remove('Рейтинг ЭБ')

# Вставляем после Эффективность бизнеса
cols.insert(eff_idx + 1, 'Рейтинг ЭБ')

# Переставляем
df_sorted = df_sorted[cols]

print(f"   ✅ Колонка 'Рейтинг ЭБ' размещена после 'Эффективность бизнеса'")

# 9. Сохраняем отсортированный DataFrame
print(f"\n7. Сохранение отсортированных данных...")
df_sorted.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Данные сохранены")

# 10. Восстанавливаем ВСЕ формулы через openpyxl
print(f"\n8. Восстановление формул...")

# Загружаем через openpyxl
wb = load_workbook(EXCEL_FILE)
ws = wb.active

# Обновляем заголовки
headers = [cell.value for cell in ws[1]]

# Находим все необходимые колонки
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
print(f"\n9. Сохранение файла с формулами...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 12. Проверка
print(f"\n10. Проверка результата (топ-5)...")

# Проверяем через pandas (чтобы увидеть значения рейтингов)
df_check = pd.read_excel(EXCEL_FILE, engine='openpyxl')

print(f"\n   Топ-5 по эффективности бизнеса:")
print(f"   {'Рейтинг':<10} {'SECID':<15} {'Эффективность':<20}")
print(f"   {'-'*50}")

# Получаем индекс колонки рейтинга
rating_letter = None
if 'Рейтинг ЭБ' in headers:
    rating_idx = headers.index('Рейтинг ЭБ') + 1
    rating_letter = get_column_letter(rating_idx)

for idx in range(min(5, len(df_check))):
    if 'Рейтинг ЭБ' in df_check.columns and 'SECID' in df_check.columns and 'Эффективность бизнеса' in df_check.columns:
        rating = df_check.iloc[idx]['Рейтинг ЭБ']
        secid = df_check.iloc[idx]['SECID']
        business_eff = df_check.iloc[idx]['Эффективность бизнеса']

        rating_str = str(int(rating)) if pd.notna(rating) else 'N/A'
        eff_str = f"{business_eff:.4f}" if pd.notna(business_eff) else 'N/A'

        print(f"   {rating_str:<10} {secid:<15} {eff_str:<20}")

# 13. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n✅ Добавлена колонка: Рейтинг ЭБ ({rating_letter})")
print(f"   Размещена после 'Эффективность бизнеса'")

print(f"\n📊 Сортировка:")
print(f"   Все строки упорядочены по убыванию эффективности бизнеса")
print(f"   Компании с данными: {len(df_with_eff)} (рейтинг 1-{len(df_with_eff)})")
print(f"   Компании без данных: {len(df_without_eff)} (в конце таблицы)")

print(f"\n🏆 Рейтинг:")
print(f"   1 = самая высокая эффективность бизнеса")
if len(df_with_eff) > 0:
    print(f"   {len(df_with_eff)} = самая низкая эффективность")

print(f"\n✅ Всего формул сохранено: {total_formulas}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n📦 Backup: {backup_file}")
print(f"📄 Откройте {EXCEL_FILE} в Excel!")
print("=" * 80)

#!/usr/bin/env python3
"""
Добавление колонки "Рейтинг" - суммы Рейтинга ЭК и Рейтинга ЭБ
Сортировка по возрастанию итогового рейтинга (меньше = лучше)
"""

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ ИТОГОВОГО РЕЙТИНГА")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Создаем backup
print(f"\n1. Создание backup...")
backup_file = f'./data/backup/final_table_before_total_rating_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Backup: {backup_file}")

# 3. Загрузка данных
print(f"\n2. Загрузка данных из {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE, engine='openpyxl')
print(f"   Загружено строк: {len(df)}")

# 4. Проверка наличия колонок рейтингов
print(f"\n3. Проверка колонок рейтингов...")

if 'Рейтинг ЭК' not in df.columns:
    print(f"   ❌ Колонка 'Рейтинг ЭК' не найдена!")
    exit(1)

if 'Рейтинг ЭБ' not in df.columns:
    print(f"   ❌ Колонка 'Рейтинг ЭБ' не найдена!")
    exit(1)

print(f"   ✅ Рейтинг ЭК найден")
print(f"   ✅ Рейтинг ЭБ найден")

# 5. Вычисление итогового рейтинга
print(f"\n4. Вычисление итогового рейтинга...")

# Преобразуем в числа (на случай если они не числа)
df['Рейтинг ЭК'] = pd.to_numeric(df['Рейтинг ЭК'], errors='coerce')
df['Рейтинг ЭБ'] = pd.to_numeric(df['Рейтинг ЭБ'], errors='coerce')

# Считаем итоговый рейтинг только там, где есть оба рейтинга
df['Рейтинг'] = df['Рейтинг ЭК'] + df['Рейтинг ЭБ']

# Считаем статистику
has_rating = df['Рейтинг'].notna()
print(f"   ✅ Итоговый рейтинг вычислен")
print(f"   Строк с итоговым рейтингом: {has_rating.sum()}")
print(f"   Строк без рейтинга: {(~has_rating).sum()}")

# 6. Сортировка по итоговому рейтингу (по возрастанию - меньше = лучше)
print(f"\n5. Сортировка по итоговому рейтингу (по возрастанию)...")

# Разделяем на строки с рейтингом и без
df_with_rating = df[df['Рейтинг'].notna()].copy()
df_without_rating = df[df['Рейтинг'].isna()].copy()

# Сортируем по возрастанию (меньше = лучше)
df_with_rating = df_with_rating.sort_values('Рейтинг', ascending=True)

# Объединяем
df_sorted = pd.concat([df_with_rating, df_without_rating], ignore_index=True)

print(f"   ✅ Сортировка выполнена")
print(f"   Компании с рейтингом отсортированы по возрастанию")
print(f"   Компании без рейтинга - в конце таблицы")

# 7. Перемещаем колонку "Рейтинг" в начало (после основных колонок)
print(f"\n6. Перестановка колонок...")

cols = df_sorted.columns.tolist()

# Убираем Рейтинг из текущей позиции
if 'Рейтинг' in cols:
    cols.remove('Рейтинг')

# Вставляем после PRICE (чтобы рейтинг был в начале, но после основных идентификаторов)
if 'PRICE' in cols:
    price_idx = cols.index('PRICE')
    cols.insert(price_idx + 1, 'Рейтинг')
else:
    # Если PRICE нет, вставляем в начало
    cols.insert(0, 'Рейтинг')

# Переставляем
df_sorted = df_sorted[cols]

print(f"   ✅ Колонка 'Рейтинг' размещена после 'PRICE'")

# 8. Сохранение данных
print(f"\n7. Сохранение данных...")
df_sorted.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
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

# 10. Добавляем формулу для итогового рейтинга
print(f"\n9. Добавление формулы для итогового рейтинга...")

# Находим колонки рейтингов
rating_ek_idx = headers.index('Рейтинг ЭК') + 1 if 'Рейтинг ЭК' in headers else None
rating_eb_idx = headers.index('Рейтинг ЭБ') + 1 if 'Рейтинг ЭБ' in headers else None
rating_idx = headers.index('Рейтинг') + 1 if 'Рейтинг' in headers else None

if rating_ek_idx and rating_eb_idx and rating_idx:
    rating_ek_letter = get_column_letter(rating_ek_idx)
    rating_eb_letter = get_column_letter(rating_eb_idx)
    rating_letter = get_column_letter(rating_idx)

    # Добавляем формулу для итогового рейтинга
    for row_idx in range(2, ws.max_row + 1):
        formula = f"={rating_ek_letter}{row_idx}+{rating_eb_letter}{row_idx}"
        ws[f"{rating_letter}{row_idx}"].value = formula
        ws[f"{rating_letter}{row_idx}"].number_format = '0'
        total_formulas += 1

    print(f"   ✅ Добавлено формул для итогового рейтинга: {ws.max_row - 1}")
    print(f"   Формула: Рейтинг = Рейтинг ЭК + Рейтинг ЭБ")

# 11. Сохранение
print(f"\n10. Сохранение файла с формулами...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 12. Проверка топ-10
print(f"\n11. Проверка результата (топ-10)...")

print(f"\n   Топ-10 компаний по итоговому рейтингу:")
print(f"   {'Рейтинг':<10} {'SECID':<12} {'Рейтинг ЭК':<12} {'Рейтинг ЭБ':<12} {'Эфф. Кап.':<12} {'Эфф. Биз.':<12}")
print(f"   {'-'*80}")

for idx in range(min(10, len(df_sorted))):
    rating = df_sorted.iloc[idx]['Рейтинг']
    secid = df_sorted.iloc[idx]['SECID']
    rating_ek = df_sorted.iloc[idx]['Рейтинг ЭК']
    rating_eb = df_sorted.iloc[idx]['Рейтинг ЭБ']

    # Эффективности могут быть NaN если были вычислены
    eff_cap = df_sorted.iloc[idx]['Эффективность капитала'] if 'Эффективность капитала' in df_sorted.columns else None
    eff_biz = df_sorted.iloc[idx]['Эффективность бизнеса'] if 'Эффективность бизнеса' in df_sorted.columns else None

    rating_str = str(int(rating)) if pd.notna(rating) else 'N/A'
    rating_ek_str = str(int(rating_ek)) if pd.notna(rating_ek) else 'N/A'
    rating_eb_str = str(int(rating_eb)) if pd.notna(rating_eb) else 'N/A'
    eff_cap_str = f"{eff_cap:.4f}" if pd.notna(eff_cap) else 'N/A'
    eff_biz_str = f"{eff_biz:.4f}" if pd.notna(eff_biz) else 'N/A'

    print(f"   {rating_str:<10} {secid:<12} {rating_ek_str:<12} {rating_eb_str:<12} {eff_cap_str:<12} {eff_biz_str:<12}")

# 13. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

if 'Рейтинг' in headers:
    rating_idx = headers.index('Рейтинг') + 1
    rating_letter = get_column_letter(rating_idx)
    print(f"\n✅ Добавлена колонка: Рейтинг ({rating_letter})")
else:
    print(f"\n✅ Добавлена колонка: Рейтинг")

print(f"   Размещена после 'PRICE'")

print(f"\n📊 Итоговый рейтинг:")
print(f"   Формула: Рейтинг = Рейтинг ЭК + Рейтинг ЭБ")
print(f"   Компаний с рейтингом: {len(df_with_rating)}")
print(f"   Компаний без рейтинга: {len(df_without_rating)}")

print(f"\n📈 Сортировка:")
print(f"   Строки упорядочены по возрастанию итогового рейтинга")
print(f"   ⭐ Меньше рейтинг = ЛУЧШЕ компания")
print(f"   Лучшие компании - в начале таблицы")

print(f"\n💡 Интерпретация:")
print(f"   Итоговый рейтинг учитывает:")
print(f"   - Эффективность капитала (ROC)")
print(f"   - Эффективность бизнеса (ROA)")
print(f"   Чем меньше сумма рейтингов, тем лучше компания по обоим показателям")

print(f"\n✅ Всего формул восстановлено: {total_formulas}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n📦 Backup: {backup_file}")
print(f"📄 Откройте {EXCEL_FILE} в Excel!")
print(f"\n🏆 Лучшие компании теперь в начале таблицы!")
print("=" * 80)

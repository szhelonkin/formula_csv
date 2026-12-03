#!/usr/bin/env python3
"""
Форматирование финансовых показателей с разделителем тысяч (пробел)
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
import shutil
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

# Колонки с финансовыми показателями и числовыми данными
FINANCIAL_COLUMNS = [
    'Основные средства (1150)',
    'Оборотные активы (1200)',
    'Долгосрочные обязательства (1400)',
    'Краткосрочные обязательства (1500)',
    'Прибыль от продаж (2200)',
    'ISSUESIZE'  # Количество акций в обращении
]

print("=" * 80)
print("ФОРМАТИРОВАНИЕ ФИНАНСОВЫХ ПОКАЗАТЕЛЕЙ")
print("=" * 80)

# 1. Создание backup
backup_file = EXCEL_FILE.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
shutil.copy2(EXCEL_FILE, backup_file)
print(f"\n📦 Создан backup: {backup_file}")

# 2. Загрузка workbook
print(f"\n1. Загрузка файла {EXCEL_FILE}...")
wb = load_workbook(EXCEL_FILE)
ws = wb.active

# 3. Загрузка данных в pandas для анализа
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 4. Найти колонки финансовых показателей
print("\n2. Поиск колонок финансовых показателей...")
financial_col_indices = {}

for idx, col in enumerate(df.columns, start=1):
    if col in FINANCIAL_COLUMNS:
        financial_col_indices[col] = idx
        print(f"   ✓ {col}: колонка {idx}")

if not financial_col_indices:
    print("\n❌ Финансовые колонки не найдены!")
    exit(1)

print(f"\n   Найдено колонок: {len(financial_col_indices)}")

# 5. Применение числового формата с разделителем тысяч
print("\n3. Применение формата с разделителем тысяч (пробел)...")

formatted_count = 0

for col_name, col_idx in financial_col_indices.items():
    for row_idx in range(2, len(df) + 2):  # +2: строка 1 - заголовок, начинаем со 2
        cell = ws.cell(row=row_idx, column=col_idx)

        # Получаем значение
        value = df.iloc[row_idx - 2][col_name]

        if pd.notna(value):
            try:
                # Преобразуем в число
                num_value = float(value)

                # Сохраняем как число (не текст)
                cell.value = num_value

                # Применяем формат с разделителем тысяч (пробел)
                # У нас есть числа до 88 триллионов!
                # Нужен формат с 5 группами по 3 цифры (квадриллионы, триллионы, миллиарды, миллионы, тысячи)
                # Формат: # ### ### ### ### ##0
                cell.number_format = '# ### ### ### ### ##0'

                formatted_count += 1
            except (ValueError, TypeError):
                pass

print(f"   ✅ Отформатировано ячеек: {formatted_count}")

# 6. Сохранение
print("\n4. Сохранение файла...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print(f"📊 Отформатировано ячеек с финансовыми показателями: {formatted_count}")
print("\nПримеры форматирования:")
print("  1234567890 → 1 234 567 890")
print("  500000 → 500 000")
print("  1500 → 1 500")
print("=" * 80)

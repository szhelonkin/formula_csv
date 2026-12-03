#!/usr/bin/env python3
"""
Преобразование текстовых значений в числа
Убирает апостроф ' перед числами в финансовых колонках
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
import shutil
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

# Колонки с числовыми данными
NUMERIC_COLUMNS = [
    'ISSUESIZE',
    'Основные средства (1150)',
    'Оборотные активы (1200)',
    'Долгосрочные обязательства (1400)',
    'Краткосрочные обязательства (1500)',
    'Прибыль от продаж (2200)'
]

print("=" * 80)
print("ПРЕОБРАЗОВАНИЕ ТЕКСТОВЫХ ЗНАЧЕНИЙ В ЧИСЛА")
print("=" * 80)

# 1. Создание backup
backup_file = EXCEL_FILE.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
shutil.copy2(EXCEL_FILE, backup_file)
print(f"\n📦 Создан backup: {backup_file}")

# 2. Загрузка workbook
print(f"\n1. Загрузка файла {EXCEL_FILE}...")
wb = load_workbook(EXCEL_FILE)
ws = wb.active

# 3. Загрузка данных в pandas
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 4. Найти колонки
print("\n2. Поиск числовых колонок...")
numeric_col_indices = {}

for idx, col in enumerate(df.columns, start=1):
    if col in NUMERIC_COLUMNS:
        numeric_col_indices[col] = idx
        print(f"   ✓ {col}: колонка {idx}")

if not numeric_col_indices:
    print("\n❌ Числовые колонки не найдены!")
    exit(1)

print(f"\n   Найдено колонок: {len(numeric_col_indices)}")

# 5. Преобразование текста в числа
print("\n3. Преобразование текстовых значений в числа...")

converted_count = 0
text_count = 0

for col_name, col_idx in numeric_col_indices.items():
    for row_idx in range(2, len(df) + 2):  # +2: строка 1 - заголовок, начинаем со 2
        cell = ws.cell(row=row_idx, column=col_idx)

        # Проверяем тип значения
        if cell.value is not None:
            # Если это строка, пытаемся преобразовать в число
            if isinstance(cell.value, str):
                text_count += 1
                try:
                    # Убираем пробелы и запятые
                    clean_value = cell.value.replace(' ', '').replace(',', '.')
                    num_value = float(clean_value)

                    # Записываем как число (без апострофа)
                    cell.value = num_value

                    # Применяем числовой формат с разделителем тысяч
                    cell.number_format = '# ### ### ### ### ##0'

                    converted_count += 1
                except (ValueError, AttributeError):
                    print(f"   ⚠️  Строка {row_idx}, колонка {col_name}: не удалось преобразовать '{cell.value}'")

            # Если уже число, просто применяем формат
            elif isinstance(cell.value, (int, float)):
                cell.number_format = '# ### ### ### ### ##0'

print(f"   ✅ Найдено текстовых значений: {text_count}")
print(f"   ✅ Преобразовано в числа: {converted_count}")

# 6. Сохранение
print("\n4. Сохранение файла...")
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print(f"📊 Преобразовано текстовых значений в числа: {converted_count}")
print("\nТеперь все числовые колонки содержат числа, а не текст!")
print("=" * 80)

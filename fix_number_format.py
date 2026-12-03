#!/usr/bin/env python3
"""
Исправление формата чисел - правильное разделение всех разрядов
Использует формат: # ### ### ### ##0
"""

from openpyxl import load_workbook
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ИСПРАВЛЕНИЕ ФОРМАТА ЧИСЕЛ - ВСЕ РАЗРЯДЫ")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Загрузка workbook
print(f"\n1. Загрузка файла {EXCEL_FILE}...")
wb = load_workbook(EXCEL_FILE)
ws = wb.active

print(f"   ✅ Загружено строк: {ws.max_row - 1}")
print(f"   ✅ Загружено колонок: {ws.max_column}")

# 3. Определяем колонки для форматирования
print(f"\n2. Определение числовых колонок...")

headers = [cell.value for cell in ws[1]]

number_columns = [
    'ISSUESIZE',
    'PRICE',
    'Капитализация',
    'Основные средства (1150)',
    'Оборотные активы (1200)',
    'Долгосрочные обязательства (1400)',
    'Краткосрочные обязательства (1500)',
    'Прибыль от продаж (2200)'
]

columns_to_format = {}
for col_name in number_columns:
    if col_name in headers:
        col_idx = headers.index(col_name) + 1
        columns_to_format[col_name] = col_idx

print(f"   Найдено колонок: {len(columns_to_format)}")

# 4. Применяем НОВЫЙ формат
print(f"\n3. Применение нового формата чисел...")

# Правильный формат для разделения всех разрядов пробелами
# Формат работает так: каждая группа ### отделяет 3 цифры
# # ### ### ### ##0 покрывает числа до триллионов
#
# Примеры:
# 123 → 123
# 1234 → 1 234
# 1234567 → 1 234 567
# 1234567890 → 1 234 567 890
# 1234567890123 → 1 234 567 890 123

number_format = '# ### ### ### ##0'

print(f"   Новый формат: \"{number_format}\"")
print(f"   Этот формат разделяет:")
print(f"      123 → 123")
print(f"      1234 → 1 234")
print(f"      1234567 → 1 234 567")
print(f"      1234567890 → 1 234 567 890")
print(f"      1234567890123 → 1 234 567 890 123")

formatted_cells = 0

for col_name, col_idx in columns_to_format.items():
    for row_idx in range(2, ws.max_row + 1):
        cell = ws.cell(row=row_idx, column=col_idx)

        if cell.value is not None:
            cell.number_format = number_format
            formatted_cells += 1

print(f"\n   ✅ Отформатировано ячеек: {formatted_cells}")

# 5. Сохранение
print(f"\n4. Сохранение...")

backup_file = EXCEL_FILE.replace('.xlsx', f'_before_fix_format_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 6. Проверка
print(f"\n5. Проверка примененного формата...")

for col_name, col_idx in list(columns_to_format.items())[:3]:
    cell = ws.cell(row=2, column=col_idx)
    print(f"   {col_name}: формат = \"{cell.number_format}\"")

# 7. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Новый формат: # ### ### ### ##0")
print(f"\n🔢 Примеры отображения:")
print(f"   123 → 123")
print(f"   1 234 → 1 234 (тысячи)")
print(f"   1 234 567 → 1 234 567 (миллионы)")
print(f"   1 234 567 890 → 1 234 567 890 (миллиарды)")
print(f"   6 844 465 667 620 → 6 844 465 667 620 (триллионы)")

print(f"\n📈 Отформатировано: {formatted_cells} ячеек")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n💡 Откройте файл в Excel - теперь все разряды разделены пробелами!")
print(f"📦 Backup: {backup_file}")
print("=" * 80)

#!/usr/bin/env python3
"""
Форматирование числовых колонок:
- Без копеек (целые числа)
- Разделитель тысяч - пробел
Применяется к финансовым показателям, цене, капитализации и т.д.
"""

from openpyxl import load_workbook
from openpyxl.styles import numbers
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ФОРМАТИРОВАНИЕ ЧИСЕЛ В ТАБЛИЦЕ")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Загрузка workbook
print(f"\n1. Загрузка файла {EXCEL_FILE}...")
wb = load_workbook(EXCEL_FILE)
ws = wb.active

print(f"   ✅ Загружено строк: {ws.max_row - 1}")  # -1 для заголовка
print(f"   ✅ Загружено колонок: {ws.max_column}")

# 3. Определяем колонки для форматирования
print(f"\n2. Определение числовых колонок...")

# Получаем заголовки
headers = [cell.value for cell in ws[1]]

# Колонки, которые нужно отформатировать (целые числа с пробелом)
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

# Находим индексы этих колонок
columns_to_format = {}
for col_name in number_columns:
    if col_name in headers:
        col_idx = headers.index(col_name) + 1  # +1 для Excel
        columns_to_format[col_name] = col_idx

print(f"   Найдено колонок для форматирования: {len(columns_to_format)}")
for col_name, col_idx in columns_to_format.items():
    print(f"      {col_name} (колонка {col_idx})")

# 4. Применяем формат
print(f"\n3. Применение формата чисел...")

# Формат: # ##0 (целое число с пробелом как разделителем тысяч)
# В Excel формат с пробелом записывается как: # ##0
number_format = '# ##0'

formatted_cells = 0

for col_name, col_idx in columns_to_format.items():
    # Применяем формат ко всем ячейкам в колонке (кроме заголовка)
    for row_idx in range(2, ws.max_row + 1):
        cell = ws.cell(row=row_idx, column=col_idx)

        # Применяем формат только если ячейка не пустая
        if cell.value is not None:
            cell.number_format = number_format
            formatted_cells += 1

print(f"   ✅ Отформатировано ячеек: {formatted_cells}")

# 5. Показываем примеры
print(f"\n4. Примеры отформатированных значений:")

# Берем несколько примеров
print(f"\n   Формат: целое число, разделитель тысяч - пробел")
print(f"   Примеры:")
print(f"      1234567 → 1 234 567")
print(f"      123456.789 → 123 457 (округление до целого)")
print(f"      999999999 → 999 999 999")

# 6. Сохранение
print(f"\n5. Сохранение...")

# Создаем backup
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_format_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохраняем
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 7. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Отформатированные колонки ({len(columns_to_format)}):")
for col_name in columns_to_format.keys():
    print(f"   ✅ {col_name}")

print(f"\n🔢 Формат чисел:")
print(f"   Без копеек (целые числа)")
print(f"   Разделитель тысяч: пробел")
print(f"   Пример: 1 234 567")

print(f"\n📈 Всего отформатировано: {formatted_cells} ячеек")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n💡 Откройте файл в Excel и увидите красиво отформатированные числа!")
print(f"📦 Backup: {backup_file}")
print("=" * 80)

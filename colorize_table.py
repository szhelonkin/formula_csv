#!/usr/bin/env python3
"""
Цветовое форматирование таблицы final_table.xlsx
Раскрашивает строки по статусам загрузки и парсинга
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
import os

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ЦВЕТОВОЕ ФОРМАТИРОВАНИЕ ТАБЛИЦЫ")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

print(f"\n1. Загрузка файла {EXCEL_FILE}...")

# 2. Загрузка данных
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 3. Открытие workbook для форматирования
wb = load_workbook(EXCEL_FILE)
ws = wb.active

print("\n2. Применение цветового форматирования...")

# Определение цветов
colors = {
    # Статусы загрузки (download_status)
    'success': PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid'),  # Светло-зеленый
    'not_found': PatternFill(start_color='FFE4E1', end_color='FFE4E1', fill_type='solid'),  # Светло-розовый
    'company_not_found': PatternFill(start_color='FFA07A', end_color='FFA07A', fill_type='solid'),  # Светло-лососевый

    # Статусы парсинга (parsing_status)
    'complete': PatternFill(start_color='98FB98', end_color='98FB98', fill_type='solid'),  # Бледно-зеленый (чуть светлее)
    'partial_data': PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid'),  # Золотой
    'no_data_found': PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid'),  # Светло-серый
}

# Обычный черный шрифт для всех цветов
black_font = Font(color='000000')

# Найти колонки статусов
download_status_col = None
parsing_status_col = None

for idx, col in enumerate(df.columns, start=1):
    if col == 'download_status':
        download_status_col = idx
    elif col == 'parsing_status':
        parsing_status_col = idx

print(f"   Колонка download_status: {download_status_col}")
print(f"   Колонка parsing_status: {parsing_status_col}")

# 4. Раскраска строк
success_count = 0
not_found_count = 0
complete_count = 0
partial_count = 0

for row_idx in range(2, len(df) + 2):  # +2 потому что строка 1 - заголовок, начинаем со 2
    # Получаем значения статусов
    download_status = df.iloc[row_idx - 2]['download_status'] if 'download_status' in df.columns else None
    parsing_status = df.iloc[row_idx - 2]['parsing_status'] if 'parsing_status' in df.columns else None

    # Приоритет: если отчет успешно загружен, красим в светло-зеленый
    if pd.notna(download_status) and download_status == 'success':
        # Светло-зеленый для всей строки
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = colors['success']
            cell.font = black_font
        success_count += 1

    # Если данные полностью распознаны (но не было загрузки)
    elif pd.notna(parsing_status) and parsing_status == 'complete':
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = colors['complete']
        complete_count += 1

    # Частичные данные
    elif pd.notna(parsing_status) and parsing_status == 'partial_data':
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = colors['partial_data']
        partial_count += 1

    # Нет отчета
    elif pd.notna(download_status) and download_status == 'not_found':
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = colors['not_found']
        not_found_count += 1

    # Компания не найдена
    elif pd.notna(download_status) and download_status == 'company_not_found':
        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = colors['company_not_found']

print(f"\n   ✅ Раскрашено строк:")
print(f"      🟢 Светло-зеленый (загружено успешно): {success_count}")
print(f"      🟩 Бледно-зеленый (данные полные): {complete_count}")
print(f"      🟡 Желтый (частичные данные): {partial_count}")
print(f"      ⚪ Светло-розовый (нет отчета): {not_found_count}")

# 5. Форматирование заголовка
print("\n3. Форматирование заголовка...")
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')  # Синий
header_font = Font(color='FFFFFF', bold=True, size=11)

for col_idx in range(1, len(df.columns) + 1):
    cell = ws.cell(row=1, column=col_idx)
    cell.fill = header_fill
    cell.font = header_font

# 6. Автоширина колонок
print("\n4. Настройка ширины колонок...")
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter

    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass

    adjusted_width = min(max_length + 2, 50)  # Максимум 50 символов
    ws.column_dimensions[column_letter].width = adjusted_width

# 7. Создание backup
print("\n5. Сохранение...")
backup_file = EXCEL_FILE.replace('.xlsx', '_before_colorize.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохранение
wb.save(EXCEL_FILE)
print(f"   ✅ Файл сохранен: {EXCEL_FILE}")

# 8. Легенда
print("\n" + "=" * 80)
print("ЛЕГЕНДА ЦВЕТОВ")
print("=" * 80)
print("\n🟢 Светло-зеленый")
print("   download_status = success")
print("   → Отчет успешно загружен и обработан")

print("\n🟩 Бледно-зеленый")
print("   parsing_status = complete")
print("   → Все 5 финансовых показателей извлечены")

print("\n🟡 Желтый")
print("   parsing_status = partial_data")
print("   → Извлечены 1-4 показателя из 5")

print("\n⚪ Светло-розовый")
print("   download_status = not_found")
print("   → Нет отчета за 2025 год")

print("\n🟠 Светло-лососевый")
print("   download_status = company_not_found")
print("   → Компания не найдена по ИНН")

print("\n" + "=" * 80)
print("✅ ГОТОВО! Откройте файл в Excel для просмотра")
print("=" * 80)

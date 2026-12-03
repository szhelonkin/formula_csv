#!/usr/bin/env python3
"""
Безопасное добавление ТОЛЬКО новых данных в таблицу
Не трогает существующие строки, не перезаписывает ручные правки
Добавляет только те компании, которых еще нет в таблице
"""

import pandas as pd
import os
from datetime import datetime

# Пути к файлам
EXCEL_FILE = "./data/final_table.xlsx"
STOCKS_FILE = "./data/stocks.csv"
FINANCIAL_FILE = "./data/financial_data_ocr.csv"
DOWNLOAD_LOG_FILE = "./data/download_log.csv"
NEW_SECIDS_FILE = "./data/new_secids_for_coloring.txt"

print("=" * 80)
print("БЕЗОПАСНОЕ ДОБАВЛЕНИЕ ТОЛЬКО НОВЫХ ДАННЫХ")
print("=" * 80)

# 1. Проверка наличия файлов
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Загрузка существующей таблицы
print(f"\n1. Загрузка существующей таблицы из {EXCEL_FILE}...")
existing_df = pd.read_excel(EXCEL_FILE)
print(f"   Текущих строк: {len(existing_df)}")

# Получаем список SECID, которые уже есть в таблице
existing_secids = set(existing_df['SECID'].values)
print(f"   Существующих SECID: {len(existing_secids)}")

# 3. Загрузка списка новых компаний
print(f"\n2. Загрузка списка новых компаний...")
new_secids = set()
if os.path.exists(NEW_SECIDS_FILE):
    with open(NEW_SECIDS_FILE, 'r') as f:
        new_secids = set(line.strip() for line in f if line.strip())
    print(f"   Новых компаний из списка: {len(new_secids)}")
else:
    print(f"   ⚠️  Файл {NEW_SECIDS_FILE} не найден")
    print("   Будут добавлены все компании из financial_data_ocr.csv, которых нет в таблице")

# 4. Загрузка данных для новых компаний
print(f"\n3. Загрузка данных для новых компаний...")

# Stocks data
stocks = pd.read_csv(STOCKS_FILE, sep=';', skiprows=2, encoding='utf-8')
stocks_cols = stocks[['SECID', 'INN', 'NAME', 'IS_QUALIFIED_INVESTORS', 'ISSUESIZE', 'PRICE']].copy()

# Financial data
if not os.path.exists(FINANCIAL_FILE):
    print(f"   ❌ Файл {FINANCIAL_FILE} не найден!")
    exit(1)

financial = pd.read_csv(FINANCIAL_FILE, encoding='utf-8')
financial.rename(columns={
    'fixed_assets': 'Основные средства (1150)',
    'current_assets': 'Оборотные активы (1200)',
    'long_term_liabilities': 'Долгосрочные обязательства (1400)',
    'short_term_liabilities': 'Краткосрочные обязательства (1500)',
    'profit_from_sales': 'Прибыль от продаж (2200)',
    'status': 'parsing_status'
}, inplace=True)

# Download status
if os.path.exists(DOWNLOAD_LOG_FILE):
    download_log = pd.read_csv(DOWNLOAD_LOG_FILE, encoding='utf-8')
    download_status = download_log[['SECID', 'STATUS']].copy()
    download_status.rename(columns={'STATUS': 'download_status'}, inplace=True)
else:
    download_status = pd.DataFrame(columns=['SECID', 'download_status'])

# Объединение данных
fresh_df = stocks_cols.merge(financial, on='SECID', how='left')
fresh_df = fresh_df.merge(download_status, on='SECID', how='left')

print(f"   Загружено данных: {len(fresh_df)} компаний")

# 5. Определяем, какие компании добавлять
print(f"\n4. Определение новых компаний для добавления...")

# Если есть список новых - используем его
if len(new_secids) > 0:
    # Добавляем только те, которых НЕТ в таблице И которые есть в списке новых
    to_add_secids = new_secids - existing_secids
else:
    # Добавляем все, которых нет в таблице
    all_fresh_secids = set(fresh_df['SECID'].values)
    to_add_secids = all_fresh_secids - existing_secids

print(f"   Компаний для добавления: {len(to_add_secids)}")

if len(to_add_secids) == 0:
    print("\n✅ Нет новых компаний для добавления!")
    print("   Все компании уже есть в таблице")
    exit(0)

print(f"\n   Список новых компаний (первые 20):")
for secid in list(to_add_secids)[:20]:
    print(f"      - {secid}")
if len(to_add_secids) > 20:
    print(f"      ... и еще {len(to_add_secids) - 20}")

# 6. Фильтруем данные для добавления
print(f"\n5. Подготовка новых строк...")
new_rows_df = fresh_df[fresh_df['SECID'].isin(to_add_secids)].copy()

# Добавляем служебные колонки
current_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
new_rows_df['manual_edit'] = False
new_rows_df['last_updated'] = current_time

# Убеждаемся, что все колонки из существующей таблицы есть в новых строках
for col in existing_df.columns:
    if col not in new_rows_df.columns:
        new_rows_df[col] = None

# Сортируем колонки в том же порядке, что и в существующей таблице
new_rows_df = new_rows_df[existing_df.columns]

print(f"   Подготовлено новых строк: {len(new_rows_df)}")

# 7. Добавляем новые строки
print(f"\n6. Добавление новых строк в таблицу...")
updated_df = pd.concat([existing_df, new_rows_df], ignore_index=True)

print(f"   Было строк: {len(existing_df)}")
print(f"   Добавлено: {len(new_rows_df)}")
print(f"   Стало строк: {len(updated_df)}")

# 8. Создаем backup
print(f"\n7. Сохранение...")
backup_file = EXCEL_FILE.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохраняем обновленную таблицу
updated_df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Таблица сохранена: {EXCEL_FILE}")

# 9. Статистика
print("\n" + "=" * 80)
print("СТАТИСТИКА")
print("=" * 80)

print(f"\n📊 Всего компаний в таблице: {len(updated_df)}")
print(f"   ✅ Добавлено новых: {len(new_rows_df)}")
print(f"   🔒 Сохранено существующих (без изменений): {len(existing_df)}")

# Статистика по новым данным
if 'parsing_status' in new_rows_df.columns:
    print(f"\n📈 Статистика по НОВЫМ данным:")
    parsing_counts = new_rows_df['parsing_status'].value_counts()
    for status, count in parsing_counts.items():
        print(f"   {status}: {count}")

# Список добавленных компаний
if len(new_rows_df) <= 30:
    print(f"\n📝 Добавленные компании:")
    print("   " + ", ".join(new_rows_df['SECID'].tolist()))
else:
    print(f"\n📝 Добавленные компании (первые 30):")
    print("   " + ", ".join(new_rows_df['SECID'].tolist()[:30]))
    print(f"   ... и еще {len(new_rows_df) - 30}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print("\n💡 Ваши ручные правки в существующих строках сохранены")
print("   Были добавлены только НОВЫЕ компании")
print(f"\n📦 Backup предыдущей версии: {backup_file}")
print("=" * 80)

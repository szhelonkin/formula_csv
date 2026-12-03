#!/usr/bin/env python3
"""
Обновление только колонки PRICE из файла rates.csv
Не трогает остальные данные в таблице
"""

import pandas as pd
import os
from datetime import datetime

# Пути к файлам
EXCEL_FILE = "./data/final_table.xlsx"
RATES_FILE = "./data/rates .csv"  # Обратите внимание на пробел в имени

print("=" * 80)
print("ОБНОВЛЕНИЕ ЦЕН ИЗ RATES.CSV")
print("=" * 80)

# 1. Проверка наличия файлов
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

if not os.path.exists(RATES_FILE):
    print(f"\n❌ Файл {RATES_FILE} не найден!")
    exit(1)

# 2. Загрузка таблицы
print(f"\n1. Загрузка таблицы из {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 3. Загрузка цен из rates.csv
print(f"\n2. Загрузка цен из {RATES_FILE}...")
# Пробуем разные кодировки
try:
    rates_df = pd.read_csv(RATES_FILE, sep=';', skiprows=2, encoding='utf-8')
except UnicodeDecodeError:
    try:
        rates_df = pd.read_csv(RATES_FILE, sep=';', skiprows=2, encoding='cp1251')
        print("   ℹ️  Используется кодировка cp1251")
    except UnicodeDecodeError:
        rates_df = pd.read_csv(RATES_FILE, sep=';', skiprows=2, encoding='latin1')
        print("   ℹ️  Используется кодировка latin1")

# Проверяем наличие нужных колонок
if 'SECID' not in rates_df.columns:
    print(f"   ❌ Колонка SECID не найдена в rates.csv!")
    print(f"   Доступные колонки: {', '.join(rates_df.columns[:10])}...")
    exit(1)

if 'PRICE' not in rates_df.columns:
    print(f"   ❌ Колонка PRICE не найдена в rates.csv!")
    print(f"   Доступные колонки: {', '.join(rates_df.columns[:10])}...")
    exit(1)

# Берем только SECID и PRICE
prices_df = rates_df[['SECID', 'PRICE']].copy()

# Убираем пустые значения
prices_df = prices_df.dropna(subset=['SECID', 'PRICE'])

print(f"   Загружено цен: {len(prices_df)}")
print(f"   Пример первых цен:")
for idx, row in prices_df.head(5).iterrows():
    print(f"      {row['SECID']}: {row['PRICE']}")

# 4. Обновление цен в таблице
print(f"\n3. Обновление цен в таблице...")

# Проверяем, есть ли колонка PRICE в таблице
if 'PRICE' not in df.columns:
    print(f"   ⚠️  Колонка PRICE отсутствует в таблице, создаём её...")
    df['PRICE'] = None

updated_count = 0
added_count = 0
unchanged_count = 0

for idx, price_row in prices_df.iterrows():
    secid = price_row['SECID']
    new_price = price_row['PRICE']

    # Ищем строку в таблице
    mask = df['SECID'] == secid

    if mask.any():
        # Компания найдена
        table_idx = df[mask].index[0]
        old_price = df.loc[table_idx, 'PRICE']

        # Обновляем только если цена изменилась
        if pd.isna(old_price) or old_price != new_price:
            df.loc[table_idx, 'PRICE'] = new_price
            updated_count += 1
        else:
            unchanged_count += 1
    else:
        # Компании нет в таблице
        added_count += 1

print(f"   ✅ Обновлено цен: {updated_count}")
print(f"   ➕ Компаний не найдено в таблице: {added_count}")
print(f"   ⏸️  Без изменений: {unchanged_count}")

if added_count > 0:
    # Показываем компании, которые есть в rates но нет в таблице
    table_secids = set(df['SECID'].values)
    rates_secids = set(prices_df['SECID'].values)
    missing = rates_secids - table_secids

    print(f"\n   ℹ️  Компании из rates.csv, которых нет в таблице (первые 10):")
    for secid in list(missing)[:10]:
        price = prices_df[prices_df['SECID'] == secid]['PRICE'].values[0]
        print(f"      {secid}: {price}")
    if len(missing) > 10:
        print(f"      ... и еще {len(missing) - 10}")

# 5. Сохранение
print(f"\n4. Сохранение...")

# Создаем backup
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_prices_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохраняем обновленную таблицу
df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Таблица сохранена: {EXCEL_FILE}")

# 6. Статистика
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Всего компаний в таблице: {len(df)}")
print(f"   ✅ Обновлено цен: {updated_count}")
print(f"   ⏸️  Без изменений: {unchanged_count}")
print(f"   ➕ Не найдено в таблице: {added_count}")

# Проверка заполненности колонки PRICE
filled_prices = df['PRICE'].notna().sum()
print(f"\n📈 Заполненность колонки PRICE:")
print(f"   {filled_prices}/{len(df)} ({filled_prices/len(df)*100:.1f}%)")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print("\n💡 Обновлена только колонка PRICE")
print("   Все остальные данные остались без изменений")
print(f"\n📦 Backup: {backup_file}")
print("=" * 80)

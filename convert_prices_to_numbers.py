#!/usr/bin/env python3
"""
Конвертация колонки PRICE из строк в числа
Преобразует формат "123,45" в число 123.45
"""

import pandas as pd
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("КОНВЕРТАЦИЯ ЦЕН В ЧИСЛОВОЙ ФОРМАТ")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Загрузка таблицы
print(f"\n1. Загрузка таблицы из {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 3. Проверка колонки PRICE
if 'PRICE' not in df.columns:
    print(f"\n❌ Колонка PRICE не найдена в таблице!")
    exit(1)

print(f"\n2. Анализ колонки PRICE...")

# Проверяем текущий тип данных
print(f"   Текущий тип данных: {df['PRICE'].dtype}")

# Примеры значений
print(f"\n   Примеры текущих значений:")
sample_prices = df['PRICE'].dropna().head(10)
for idx, price in sample_prices.items():
    secid = df.loc[idx, 'SECID']
    print(f"      {secid}: {price} (тип: {type(price).__name__})")

# 4. Конвертация цен
print(f"\n3. Конвертация цен в числовой формат...")

def convert_price(value):
    """Конвертирует цену из строки в число"""
    if pd.isna(value):
        return None

    # Если уже число - возвращаем как есть
    if isinstance(value, (int, float)):
        return float(value)

    # Если строка - конвертируем
    if isinstance(value, str):
        # Убираем пробелы
        value = value.strip()

        if value == '' or value.lower() in ['nan', 'none']:
            return None

        # Заменяем запятую на точку (европейский формат -> американский)
        value = value.replace(',', '.')

        try:
            return float(value)
        except ValueError:
            print(f"      ⚠️  Не удалось конвертировать: '{value}'")
            return None

    return None

# Применяем конвертацию
original_prices = df['PRICE'].copy()
df['PRICE'] = df['PRICE'].apply(convert_price)

# Подсчет результатов
converted_count = 0
already_number_count = 0
null_count = 0

for idx in range(len(df)):
    old_val = original_prices.iloc[idx]
    new_val = df.loc[idx, 'PRICE']

    if pd.isna(old_val):
        null_count += 1
    elif isinstance(old_val, str):
        converted_count += 1
    else:
        already_number_count += 1

print(f"   ✅ Конвертировано из строк: {converted_count}")
print(f"   ℹ️  Уже были числами: {already_number_count}")
print(f"   ⬜ Пустые значения: {null_count}")

# 5. Показываем результат
print(f"\n4. Результат конвертации:")
print(f"   Новый тип данных: {df['PRICE'].dtype}")

print(f"\n   Примеры конвертированных значений:")
for idx, price in df['PRICE'].dropna().head(10).items():
    secid = df.loc[idx, 'SECID']
    old_price = original_prices.iloc[idx]
    print(f"      {secid}: {old_price} → {price} (тип: {type(price).__name__})")

# Статистика по ценам
price_stats = df['PRICE'].describe()
print(f"\n   📊 Статистика цен:")
print(f"      Минимум: {price_stats['min']:.2f}")
print(f"      Максимум: {price_stats['max']:.2f}")
print(f"      Среднее: {price_stats['mean']:.2f}")
print(f"      Медиана: {price_stats['50%']:.2f}")

# 6. Сохранение
print(f"\n5. Сохранение...")

# Создаем backup
backup_file = EXCEL_FILE.replace('.xlsx', f'_before_price_convert_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохраняем
df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Таблица сохранена: {EXCEL_FILE}")

# 7. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Всего компаний: {len(df)}")
print(f"   ✅ Конвертировано цен: {converted_count}")
print(f"   ℹ️  Уже были числами: {already_number_count}")
print(f"   ⬜ Без цены: {null_count}")

filled_prices = df['PRICE'].notna().sum()
print(f"\n📈 Заполненность PRICE: {filled_prices}/{len(df)} ({filled_prices/len(df)*100:.1f}%)")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print("\n💡 Все цены теперь в числовом формате")
print("   Можно использовать для расчетов и сортировки")
print(f"\n📦 Backup: {backup_file}")
print("=" * 80)

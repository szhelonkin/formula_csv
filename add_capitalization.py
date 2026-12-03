#!/usr/bin/env python3
"""
Добавление колонки "Капитализация" в таблицу
Формула: Капитализация = ISSUESIZE × PRICE
"""

import pandas as pd
import os
from datetime import datetime

EXCEL_FILE = "./data/final_table.xlsx"

print("=" * 80)
print("ДОБАВЛЕНИЕ КОЛОНКИ 'КАПИТАЛИЗАЦИЯ'")
print("=" * 80)

# 1. Проверка файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    exit(1)

# 2. Загрузка таблицы
print(f"\n1. Загрузка таблицы из {EXCEL_FILE}...")
df = pd.read_excel(EXCEL_FILE)
print(f"   Загружено строк: {len(df)}")

# 3. Проверка наличия необходимых колонок
print(f"\n2. Проверка необходимых колонок...")

if 'ISSUESIZE' not in df.columns:
    print(f"   ❌ Колонка ISSUESIZE не найдена!")
    exit(1)

if 'PRICE' not in df.columns:
    print(f"   ❌ Колонка PRICE не найдена!")
    exit(1)

print(f"   ✅ ISSUESIZE: найдена")
print(f"   ✅ PRICE: найдена")

# Проверка типов данных
print(f"\n   Типы данных:")
print(f"      ISSUESIZE: {df['ISSUESIZE'].dtype}")
print(f"      PRICE: {df['PRICE'].dtype}")

# 4. Конвертация ISSUESIZE в числовой формат (если нужно)
print(f"\n3. Подготовка данных...")

# Если ISSUESIZE строка, конвертируем
if df['ISSUESIZE'].dtype == 'object':
    print(f"   Конвертация ISSUESIZE в числовой формат...")

    def convert_issuesize(value):
        if pd.isna(value):
            return None
        if isinstance(value, (int, float)):
            return float(value)
        if isinstance(value, str):
            # Убираем пробелы и заменяем запятую на точку
            value = value.strip().replace(',', '.')
            try:
                return float(value)
            except ValueError:
                return None
        return None

    df['ISSUESIZE'] = df['ISSUESIZE'].apply(convert_issuesize)
    print(f"   ✅ ISSUESIZE конвертирован в {df['ISSUESIZE'].dtype}")

# 5. Расчет капитализации
print(f"\n4. Расчет капитализации...")

# Добавляем колонку
df['Капитализация'] = df['ISSUESIZE'] * df['PRICE']

# Подсчет результатов
calculated_count = df['Капитализация'].notna().sum()
null_count = df['Капитализация'].isna().sum()

print(f"   ✅ Рассчитано значений: {calculated_count}")
print(f"   ⬜ Пустых значений: {null_count}")

# 6. Показываем примеры
print(f"\n5. Примеры расчетов:")
print(f"\n   {'SECID':<10} {'ISSUESIZE':>15} × {'PRICE':>10} = {'Капитализация':>18}")
print(f"   {'-'*10} {'-'*15}   {'-'*10}   {'-'*18}")

for idx in df[df['Капитализация'].notna()].head(10).index:
    secid = df.loc[idx, 'SECID']
    issuesize = df.loc[idx, 'ISSUESIZE']
    price = df.loc[idx, 'PRICE']
    cap = df.loc[idx, 'Капитализация']

    print(f"   {secid:<10} {issuesize:>15,.0f} × {price:>10.2f} = {cap:>18,.2f}")

# Статистика капитализации
print(f"\n6. Статистика капитализации:")

cap_stats = df['Капитализация'].describe()
print(f"\n   📊 Основные показатели:")
print(f"      Минимум: {cap_stats['min']:,.2f}")
print(f"      Максимум: {cap_stats['max']:,.2f}")
print(f"      Среднее: {cap_stats['mean']:,.2f}")
print(f"      Медиана: {cap_stats['50%']:,.2f}")

# Топ-10 компаний по капитализации
print(f"\n   🏆 Топ-10 компаний по капитализации:")
top10 = df.nlargest(10, 'Капитализация')[['SECID', 'NAME', 'Капитализация']]
for idx, row in top10.iterrows():
    print(f"      {row['SECID']:<10} {row['Капитализация']:>18,.2f}  {row['NAME'][:40]}")

# 7. Перемещаем колонку после PRICE
print(f"\n7. Перестановка колонок...")

# Находим позицию PRICE
cols = df.columns.tolist()
price_idx = cols.index('PRICE')

# Убираем Капитализация из конца
cols.remove('Капитализация')

# Вставляем после PRICE
cols.insert(price_idx + 1, 'Капитализация')

# Переставляем
df = df[cols]

print(f"   ✅ Колонка 'Капитализация' размещена после 'PRICE'")

# 8. Сохранение
print(f"\n8. Сохранение...")

# Создаем backup
backup_file = './data/backup/final_table_before_cap_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
import shutil
shutil.copy2(EXCEL_FILE, backup_file)
print(f"   📦 Создан backup: {backup_file}")

# Сохраняем
df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Таблица сохранена: {EXCEL_FILE}")

# 9. Итоги
print("\n" + "=" * 80)
print("ИТОГИ")
print("=" * 80)

print(f"\n📊 Добавлена колонка: Капитализация")
print(f"   Формула: ISSUESIZE × PRICE")
print(f"\n   Рассчитано: {calculated_count}/{len(df)} ({calculated_count/len(df)*100:.1f}%)")
print(f"   Пустых: {null_count}/{len(df)} ({null_count/len(df)*100:.1f}%)")

print(f"\n💰 Общая капитализация всех компаний:")
total_cap = df['Капитализация'].sum()
print(f"   {total_cap:,.2f} руб.")
print(f"   {total_cap/1_000_000_000:,.2f} млрд руб.")
print(f"   {total_cap/1_000_000_000_000:,.2f} трлн руб.")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print(f"\n📦 Backup: {backup_file}")
print("=" * 80)

#!/usr/bin/env python3
"""
Умное обновление таблицы с сохранением ручных правок
Обновляет только автоматические колонки (финансовые показатели, статусы)
Сохраняет ручные изменения пользователя
"""

import pandas as pd
import os
from datetime import datetime

# Пути к файлам
EXCEL_FILE = "./data/final_table.xlsx"
STOCKS_FILE = "./data/stocks.csv"
FINANCIAL_FILE = "./data/financial_data_ocr.csv"
DOWNLOAD_LOG_FILE = "./data/download_log.csv"

# Колонки, которые можно изменять вручную (не будут перезаписываться)
MANUAL_COLUMNS = [
    'SECID',
    'INN',
    'NAME',
    'IS_QUALIFIED_INVESTORS',
    'ISSUESIZE',
    'PRICE'
]

# Колонки, которые обновляются автоматически
AUTO_COLUMNS = [
    'Основные средства (1150)',
    'Оборотные активы (1200)',
    'Долгосрочные обязательства (1400)',
    'Краткосрочные обязательства (1500)',
    'Прибыль от продаж (2200)',
    'parsing_status',
    'download_status'
]

print("=" * 80)
print("УМНОЕ ОБНОВЛЕНИЕ ТАБЛИЦЫ")
print("=" * 80)

# 1. Проверка наличия Excel файла
if not os.path.exists(EXCEL_FILE):
    print(f"\n❌ Файл {EXCEL_FILE} не найден!")
    print("   Сначала создайте его из final_table.csv")
    exit(1)

# 2. Загрузка существующей таблицы с ручными правками
print(f"\n1. Загрузка вашей таблицы из {EXCEL_FILE}...")
try:
    existing_df = pd.read_excel(EXCEL_FILE)
    print(f"   Загружено строк: {len(existing_df)}")

    # Проверка наличия служебных колонок
    if 'manual_edit' not in existing_df.columns:
        print("   Добавляем колонку 'manual_edit' (флаг ручных правок)")
        existing_df['manual_edit'] = False

    if 'last_updated' not in existing_df.columns:
        print("   Добавляем колонку 'last_updated' (дата обновления)")
        existing_df['last_updated'] = None

except Exception as e:
    print(f"   ❌ Ошибка чтения Excel файла: {e}")
    exit(1)

# 3. Загрузка свежих автоматических данных
print("\n2. Загрузка свежих данных...")

# Stocks data
stocks = pd.read_csv(STOCKS_FILE, sep=';', skiprows=2, encoding='utf-8')
stocks_cols = stocks[['SECID', 'INN', 'NAME', 'IS_QUALIFIED_INVESTORS', 'ISSUESIZE', 'PRICE']].copy()

# Financial data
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

# Объединение свежих данных
fresh_df = stocks_cols.merge(financial, on='SECID', how='left')
fresh_df = fresh_df.merge(download_status, on='SECID', how='left')

print(f"   Загружено свежих данных: {len(fresh_df)} компаний")

# 4. Умное слияние
print("\n3. Умное слияние данных...")
print("   Правила обновления:")
print("   - Строки с manual_edit=True: обновляются только AUTO_COLUMNS")
print("   - Строки с manual_edit=False: обновляются все колонки")
print("   - Новые компании: добавляются целиком")

updated_df = existing_df.copy()
updates_count = 0
new_count = 0
manual_preserved = 0

current_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

for idx, fresh_row in fresh_df.iterrows():
    secid = fresh_row['SECID']

    # Ищем строку в существующей таблице
    existing_mask = updated_df['SECID'] == secid

    if existing_mask.any():
        # Компания уже есть в таблице
        existing_idx = updated_df[existing_mask].index[0]
        manual_edit = updated_df.loc[existing_idx, 'manual_edit']

        if manual_edit:
            # Обновляем только автоматические колонки
            for col in AUTO_COLUMNS:
                if col in fresh_row.index:
                    old_value = updated_df.loc[existing_idx, col]
                    new_value = fresh_row[col]

                    # Обновляем если значение изменилось
                    if pd.isna(old_value) and pd.notna(new_value):
                        updated_df.loc[existing_idx, col] = new_value
                        updated_df.loc[existing_idx, 'last_updated'] = current_time
                        updates_count += 1
                    elif pd.notna(old_value) and pd.notna(new_value) and old_value != new_value:
                        updated_df.loc[existing_idx, col] = new_value
                        updated_df.loc[existing_idx, 'last_updated'] = current_time
                        updates_count += 1

            manual_preserved += 1
        else:
            # Обновляем все колонки кроме служебных
            for col in fresh_row.index:
                if col in updated_df.columns and col not in ['manual_edit', 'last_updated']:
                    old_value = updated_df.loc[existing_idx, col]
                    new_value = fresh_row[col]

                    if pd.isna(old_value) and pd.notna(new_value):
                        updated_df.loc[existing_idx, col] = new_value
                        updated_df.loc[existing_idx, 'last_updated'] = current_time
                        updates_count += 1
                    elif pd.notna(old_value) and pd.notna(new_value) and old_value != new_value:
                        updated_df.loc[existing_idx, col] = new_value
                        updated_df.loc[existing_idx, 'last_updated'] = current_time
                        updates_count += 1
    else:
        # Новая компания - добавляем целиком
        new_row = fresh_row.to_dict()
        new_row['manual_edit'] = False
        new_row['last_updated'] = current_time

        # Добавляем недостающие колонки
        for col in updated_df.columns:
            if col not in new_row:
                new_row[col] = None

        updated_df = pd.concat([updated_df, pd.DataFrame([new_row])], ignore_index=True)
        new_count += 1

print(f"\n   ✅ Обновлено значений: {updates_count}")
print(f"   ✅ Добавлено новых компаний: {new_count}")
print(f"   🔒 Сохранено ручных правок: {manual_preserved} компаний")

# 5. Сохранение обновленной таблицы
print("\n4. Сохранение обновленной таблицы...")

# Создаем backup старой версии
backup_file = EXCEL_FILE.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
if os.path.exists(EXCEL_FILE):
    import shutil
    shutil.copy2(EXCEL_FILE, backup_file)
    print(f"   📦 Создан backup: {backup_file}")

# Сохраняем обновленную версию
updated_df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
print(f"   ✅ Таблица обновлена: {EXCEL_FILE}")

# 6. Статистика
print("\n" + "=" * 80)
print("СТАТИСТИКА ОБНОВЛЕНИЯ")
print("=" * 80)

print(f"\nВсего компаний в таблице: {len(updated_df)}")
print(f"  Новых компаний добавлено: {new_count}")
print(f"  Компаний с ручными правками: {manual_preserved}")
print(f"  Обновлено значений: {updates_count}")

# Статистика по финансовым данным
if 'parsing_status' in updated_df.columns:
    print("\nСтатус парсинга:")
    parsing_counts = updated_df['parsing_status'].value_counts()
    for status, count in parsing_counts.items():
        print(f"  {status}: {count}")

# Последние обновления
recently_updated = updated_df[updated_df['last_updated'] == current_time]
if len(recently_updated) > 0:
    print(f"\nОбновлено в этом запуске: {len(recently_updated)} компаний")
    if len(recently_updated) <= 10:
        print("  " + ", ".join(recently_updated['SECID'].tolist()))
    else:
        print("  " + ", ".join(recently_updated['SECID'].tolist()[:10]) + f" ... и еще {len(recently_updated)-10}")

print("\n" + "=" * 80)
print("✅ ГОТОВО!")
print("=" * 80)
print("\nКак пометить строку как 'ручная правка':")
print("1. Откройте файл в Excel")
print("2. Найдите колонку 'manual_edit'")
print("3. Поставьте TRUE для строк, которые вы правили вручную")
print("4. После этого автообновление будет трогать только финансовые показатели")
print("\nBackup предыдущей версии сохранен на всякий случай")
print("=" * 80)

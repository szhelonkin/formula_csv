#!/usr/bin/env python3
"""
Создание итоговой таблицы для работы в Excel/Google Sheets
Объединяет данные из stocks.csv, financial_data_ocr.csv и download_log.csv
"""

import pandas as pd
import os

# Пути к файлам
STOCKS_FILE = "./data/stocks.csv"
FINANCIAL_FILE = "./data/financial_data_ocr.csv"
DOWNLOAD_LOG_FILE = "./data/download_log.csv"
OUTPUT_FILE = "./data/final_table.csv"

print("=" * 80)
print("СОЗДАНИЕ ИТОГОВОЙ ТАБЛИЦЫ")
print("=" * 80)

# 1. Загрузка данных из stocks.csv
print("\n1. Загрузка данных компаний из stocks.csv...")
stocks = pd.read_csv(STOCKS_FILE, sep=';', skiprows=2, encoding='utf-8')
print(f"   Загружено компаний: {len(stocks)}")

# Выбираем нужные колонки из stocks
stocks_cols = stocks[['SECID', 'INN', 'NAME', 'IS_QUALIFIED_INVESTORS', 'ISSUESIZE', 'PRICE']].copy()
print(f"   Колонки из stocks: {list(stocks_cols.columns)}")

# 2. Загрузка финансовых данных
print("\n2. Загрузка финансовых показателей из financial_data_ocr.csv...")
financial = pd.read_csv(FINANCIAL_FILE, encoding='utf-8')
print(f"   Загружено записей: {len(financial)}")
print(f"   Колонки: {list(financial.columns)}")

# 3. Загрузка статусов загрузки
print("\n3. Загрузка статусов загрузки из download_log.csv...")
if os.path.exists(DOWNLOAD_LOG_FILE):
    download_log = pd.read_csv(DOWNLOAD_LOG_FILE, encoding='utf-8')
    print(f"   Загружено записей: {len(download_log)}")

    # Выбираем только SECID и STATUS
    download_status = download_log[['SECID', 'STATUS']].copy()
    download_status.rename(columns={'STATUS': 'download_status'}, inplace=True)
else:
    print("   ⚠️  Файл download_log.csv не найден, пропускаем")
    download_status = pd.DataFrame(columns=['SECID', 'download_status'])

# 4. Объединение данных
print("\n4. Объединение всех данных...")

# Сначала объединяем stocks с financial данными
result = stocks_cols.merge(financial, on='SECID', how='left')
print(f"   После объединения с financial: {len(result)} строк")

# Затем добавляем статус загрузки
result = result.merge(download_status, on='SECID', how='left')
print(f"   После объединения с download_status: {len(result)} строк")

# 5. Переименование колонок для удобства
print("\n5. Финальная обработка...")
result.rename(columns={
    'status': 'parsing_status',
    'fixed_assets': 'Основные средства (1150)',
    'current_assets': 'Оборотные активы (1200)',
    'long_term_liabilities': 'Долгосрочные обязательства (1400)',
    'short_term_liabilities': 'Краткосрочные обязательства (1500)',
    'profit_from_sales': 'Прибыль от продаж (2200)'
}, inplace=True)

# Упорядочивание колонок
column_order = [
    'SECID',
    'INN',
    'NAME',
    'IS_QUALIFIED_INVESTORS',
    'ISSUESIZE',
    'PRICE',
    'Основные средства (1150)',
    'Оборотные активы (1200)',
    'Долгосрочные обязательства (1400)',
    'Краткосрочные обязательства (1500)',
    'Прибыль от продаж (2200)',
    'parsing_status',
    'download_status'
]

result = result[column_order]

# 6. Сохранение результата
print("\n6. Сохранение результата...")
result.to_csv(OUTPUT_FILE, index=False, encoding='utf-8')
print(f"   ✅ Файл сохранен: {OUTPUT_FILE}")

# 7. Статистика
print("\n" + "=" * 80)
print("СТАТИСТИКА")
print("=" * 80)

print(f"\nВсего компаний: {len(result)}")

# Статистика по parsing_status
print("\nСтатус парсинга финансовых данных:")
if 'parsing_status' in result.columns:
    parsing_counts = result['parsing_status'].value_counts()
    for status, count in parsing_counts.items():
        pct = count / len(result) * 100
        print(f"  {status}: {count} ({pct:.1f}%)")

# Статистика по download_status
print("\nСтатус загрузки отчетов:")
if 'download_status' in result.columns:
    download_counts = result['download_status'].value_counts()
    for status, count in download_counts.items():
        pct = count / len(result) * 100
        print(f"  {status}: {count} ({pct:.1f}%)")

# Статистика по полноте данных
print("\nПолнота финансовых показателей:")
complete = result['parsing_status'] == 'complete'
partial = result['parsing_status'] == 'partial_data'
no_data = result['parsing_status'].isin(['no_data_found', 'scanned_pdf_ocr_failed'])

print(f"  Все 5 показателей: {complete.sum()} ({complete.sum()/len(result)*100:.1f}%)")
print(f"  Частичные данные: {partial.sum()} ({partial.sum()/len(result)*100:.1f}%)")
print(f"  Нет данных: {no_data.sum()} ({no_data.sum()/len(result)*100:.1f}%)")

# Компании с полными данными
if complete.sum() > 0:
    print(f"\nКомпании с полными данными ({complete.sum()}):")
    complete_companies = result[complete]['SECID'].tolist()
    print("  " + ", ".join(complete_companies[:20]))
    if len(complete_companies) > 20:
        print(f"  ... и еще {len(complete_companies) - 20}")

print("\n" + "=" * 80)
print(f"✅ Готово! Откройте файл: {OUTPUT_FILE}")
print("=" * 80)

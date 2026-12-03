#!/usr/bin/env python3
"""
Проверка новых отчётов - только для компаний с not_found
"""

import os
import sys
import pandas as pd

# Добавляем основной скрипт
sys.path.insert(0, os.path.dirname(__file__))
from download_reports import (
    setup_driver, download_report, add_log_entry, save_log, init_log
)

LOG_FILE = "./data/download_log.csv"
STOCKS_FILE = "./data/stocks.csv"

# Количество компаний для проверки
CHECK_LIMIT = 10

def main():
    print(f"\n{'#'*60}")
    print(f"# ПРОВЕРКА НОВЫХ ОТЧЁТОВ")
    print(f"# Проверим первые {CHECK_LIMIT} компаний с not_found")
    print(f"{'#'*60}\n")

    # Загрузка stocks
    stocks_df = pd.read_csv(STOCKS_FILE, sep=';', skiprows=2, encoding='utf-8')
    stocks_df = stocks_df[['SECID', 'INN']].copy()
    stocks_df = stocks_df.dropna(subset=['INN'])
    stocks_df['INN'] = stocks_df['INN'].astype(str).str.replace('.0', '', regex=False)

    # Загрузка лога
    log_df = init_log()

    # Найти компании с not_found
    not_found_companies = log_df[log_df['STATUS'] == 'not_found']['SECID'].tolist()

    print(f"Всего компаний с not_found: {len(not_found_companies)}")
    print(f"Проверим первые {CHECK_LIMIT}...")

    # Берём первые N компаний
    to_check = not_found_companies[:CHECK_LIMIT]

    # Фильтруем stocks для этих компаний
    check_df = stocks_df[stocks_df['SECID'].isin(to_check)]

    print(f"\nБудем проверять:")
    for idx, row in check_df.iterrows():
        print(f"  - {row['SECID']} (INN: {row['INN']})")

    # Setup browser
    print("\nНастройка браузера...")
    driver = setup_driver()

    try:
        new_found = 0
        still_not_found = 0

        for idx, row in check_df.iterrows():
            secid = row['SECID']
            inn = row['INN']

            print(f"\n{'='*60}")
            print(f"Проверка: {secid}")
            print(f"{'='*60}")

            # Download report
            status, file_path, error_msg = download_report(driver, secid, inn)

            # Update log
            log_df = add_log_entry(log_df, secid, inn, status, file_path, error_msg)
            save_log(log_df)

            if status == 'success':
                new_found += 1
            else:
                still_not_found += 1

        print(f"\n{'='*60}")
        print("РЕЗУЛЬТАТ ПРОВЕРКИ")
        print(f"{'='*60}")
        print(f"Проверено: {len(check_df)}")
        print(f"✅ Новых отчётов найдено: {new_found}")
        print(f"❌ По-прежнему not_found: {still_not_found}")
        print(f"{'='*60}\n")

    finally:
        print("\nЗакрытие браузера...")
        driver.quit()

if __name__ == "__main__":
    main()

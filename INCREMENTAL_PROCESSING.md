# Инкрементальная обработка отчётов

Система оптимизирована для работы с новыми данными - пропускает уже обработанные файлы.

## Как это работает

### 1. Скачивание (download_reports.py)

**Пропускает:** Компании со статусом `success` (176 шт)
**Обрабатывает заново:** Все остальные (269 шт)
- `not_found` (252) - может отчёт появился
- `company_not_found` (17) - может компания появилась

При повторной попытке:
- Старая запись в логе **обновляется**
- Новых дубликатов не создаётся

**Запуск:**
```bash
./manage.sh download
# или
./venv/bin/python download_reports.py
```

### 2. Извлечение PDF (extract_reports_v2.py)

**Пропускает:** Архивы со статусами `success`, `merged`, `empty`
**Обрабатывает заново:** Архивы с ошибками

**Лог:** `./data/extract_log.csv`

**Запуск:**
```bash
./manage.sh extract
# или
./venv/bin/python extract_reports_v2.py
```

### 3. Распознавание данных (extract_financial_data_ocr.py)

**Пропускает:** Все PDF, которые уже есть в `financial_data_ocr.csv`
**Обрабатывает заново:** Только новые PDF

**Выход:** `./data/financial_data_ocr.csv`

**Запуск:**
```bash
./manage.sh parse
# или
./venv/bin/python extract_financial_data_ocr.py
```

### 4. Обновление таблицы (update_table_smart.py)

**Сохраняет:** Ручные правки (колонка `manual_edit = TRUE`)
**Обновляет:** Только финансовые показатели и статусы

**Запуск:**
```bash
./venv/bin/python update_table_smart.py
```

## Типичный рабочий процесс

### Проверка новых отчётов раз в неделю/месяц

```bash
# 1. Попытка скачать новые отчёты (проверит только not_found компании)
./manage.sh download

# 2. Извлечь PDF из новых архивов
./manage.sh extract

# 3. Распознать финансовые данные из новых PDF
./manage.sh parse

# 4. Обновить таблицу (сохранит ваши правки!)
./venv/bin/python update_table_smart.py

# 5. Применить форматирование
./venv/bin/python format_financial_numbers.py
./venv/bin/python colorize_table.py
./venv/bin/python fix_price_decimal.py
```

## Статистика

Посмотреть текущую статистику:

```bash
# Статус скачивания
./venv/bin/python -c "
import pandas as pd
log = pd.read_csv('./data/download_log.csv')
print('Статус скачивания:')
print(log['STATUS'].value_counts())
"

# Статус распознавания
./venv/bin/python -c "
import pandas as pd
df = pd.read_csv('./data/financial_data_ocr.csv')
print('Статус распознавания:')
print(df['status'].value_counts())
"
```

## Преимущества

1. ✅ **Быстро** - обрабатываются только новые данные
2. ✅ **Безопасно** - ручные правки сохраняются
3. ✅ **Умно** - автоматически пропускает уже обработанное
4. ✅ **Надёжно** - можно прервать и продолжить позже
5. ✅ **Повторяемо** - не создаёт дубликатов

## Backup

Все скрипты создают автоматические backup перед изменением данных:
- `final_table_backup_YYYYMMDD_HHMMSS.xlsx`

Backup'ы хранятся в `./data/`

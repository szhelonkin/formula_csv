# Папка автоматических backup

В этой папке хранятся автоматические снимки файла `final_table.xlsx`, создаваемые перед каждым изменением таблицы.

## Формат имен файлов

```
final_table_before_<операция>_<дата>_<время>.xlsx
```

Примеры:
- `final_table_before_total_rating_20260414_095156.xlsx`
- `final_table_before_calc_rating_20260414_093406.xlsx`
- `final_table_before_cap_eff_rating_20260414_094603.xlsx`

## Типы backup

| Операция | Описание |
|----------|----------|
| `calc_rating` | Вычисление показателей + рейтинг эффективности бизнеса |
| `cap_eff_rating` | Добавление рейтинга эффективности капитала |
| `total_rating` | Расчет итогового рейтинга + сортировка |
| `business_eff` | Добавление колонки Эффективность бизнеса |
| `working_cap` | Добавление колонки Рабочий капитал |
| `efficiency` | Добавление колонки Эффективность капитала |
| `capital` | Добавление колонки Капитал |
| `prices` | Обновление цен из rates.csv |

## Восстановление из backup

Если нужно откатить изменения:

```bash
# Выберите нужный backup файл
cp ./data/backup/final_table_before_<операция>_<дата>_<время>.xlsx ./data/final_table.xlsx
```

Например:
```bash
cp ./data/backup/final_table_before_total_rating_20260414_095156.xlsx ./data/final_table.xlsx
```

## Очистка старых backup

Чтобы удалить старые backup файлы и освободить место:

```bash
# Удалить все backup старше 30 дней
find ./data/backup -name "*.xlsx" -mtime +30 -delete

# Или удалить все кроме последних 10
ls -t ./data/backup/*.xlsx | tail -n +11 | xargs rm -f
```

## .gitignore

Все `.xlsx` файлы в этой папке автоматически игнорируются git, чтобы не загромождать репозиторий.

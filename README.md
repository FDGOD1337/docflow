# DocFlow

Автоматическая генерация документов Word по шаблону и CSV-таблице. Демонстрационный проект для портфолио, не оплаченный клиентский заказ. Все демонстрационные данные вымышлены.

## Возможности

- Создание отдельного DOCX для каждой строки CSV.
- Подстановка полей вида `{{client}}` в абзацы, таблицы и колонтитулы.
- Сохранение оформления текста при подстановке.
- Проверка обязательных полей, идентификаторов и существующих выходных файлов.

## Установка и запуск

Python 3.10+.

```bash
python -m pip install -r requirements.txt
python build_demo.py
```

Команда создаёт шаблон, CSV и 100 демонстрационных актов в папке `demo/output`. Запускайте её в чистой копии проекта: уже существующая папка demo не перезаписывается.

Для собственных данных:

```bash
python app.py template.docx data.csv new_output
```

CSV должен содержать столбец `id` с уникальными идентификаторами. Остальные столбцы соответствуют маркерам шаблона.

## Тестирование

```bash
python -m unittest -v
```

Локальная проверка: 4/4 тестов и генерация 100 документов. Тесты проверяют подстановку, сохранение жирного начертания, таблицы, повторяющиеся ID, отсутствующие поля и защиту от перезаписи. CI настроен для Windows и Linux; удалённый результат ещё не подтверждён.

## Ограничения

CSV в UTF-8. Каждый маркер должен находиться в одном фрагменте форматирования Word. Не поддерживаются сложные поля Word, PDF и сканированные документы. Для кроссплатформенной совместимости используйте ID, различающиеся не только регистром. Готовые бинарные документы не хранятся в репозитории: их воспроизводит скрипт демонстрации.

---

## English

DocFlow generates Word documents from a DOCX template and CSV data. This is a portfolio demonstration, not a paid client project; all sample data is synthetic.

### Features

- One DOCX per CSV row.
- Placeholder substitution in paragraphs, tables, headers and footers.
- Preservation of run formatting.
- Validation of required fields and identifiers; prevention of overwriting existing output files.

### Usage

Python 3.10+.

```bash
python -m pip install -r requirements.txt
python build_demo.py
python -m unittest -v
```

The demo script creates a template, CSV and 100 example documents in `demo/output`. Run it in a clean checkout: an existing demo directory is not overwritten.

For custom inputs:

```bash
python app.py template.docx data.csv new_output
```

The CSV needs a unique `id` column and columns matching template placeholders. Each placeholder must remain within a single Word formatting run. Complex Word fields, PDFs and scans are not supported. Use identifiers distinct even when compared case-insensitively. Four local tests and the 100-document demo passed. Linux and Windows CI is configured but its result has not yet been verified.

# DocFlow · акты из шаблона Word

**[Скачать DocFlow.exe для Windows x64](https://github.com/FDGOD1337/docflow/releases/latest/download/DocFlow.exe)** · [Релиз и SHA-256](https://github.com/FDGOD1337/docflow/releases/latest)

Перетащите шаблон DOCX и таблицу CSV в соответствующие поля. Проверьте имена документов и текст первого акта. Выберите папку для результатов и нажмите «Создать документы».

Для пробного запуска нажмите **«Проверить на примере»** и выберите папку. Программа создаст внутри неё отдельную папку с тестовыми файлами. Сначала откроется предпросмотр. Для записи результата нажмите основную кнопку слева.

![Светлая тема](docs/light.png)

[Тёмная тема](docs/dark.png) · [Интерфейс на PySide6](desktop.py) · [Библиотеки Qt](QT-NOTICES.txt)

## Настройки и справка

**Масштаб интерфейса** можно выбрать на верхней панели или в разделе «Основные». Доступны девять значений от 75 до 200%. Программа запоминает выбор отдельно от системного масштаба Windows. На небольшом экране появляется прокрутка.

В главном окне удерживайте `Ctrl` и прокрутите колесо мыши либо нажмите `Ctrl` и клавишу плюса или минуса. Сочетание `Ctrl+0` возвращает 100% без сброса других настроек.

Откройте [настройки](docs/settings.png) кнопкой с шестерёнкой или сочетанием `Ctrl+,`. Клавиша `F1` открывает встроенную справку, `F5` обновляет предпросмотр.

Выберите системную, светлую или тёмную тему. Можно отключить запоминание размера и положения окна и изменить высоту строк в таблице. Параметры сохраняются локально. Сброс нужно подтвердить кнопкой «Сохранить». Рабочие данные при этом сохраняются.

В разделе «Документы» можно скрыть текст первого документа. Имена файлов останутся видны, а содержимое готовых документов не изменится.

Нажмите `Ctrl+O` для выбора исходных данных или `Ctrl+Shift+O`, чтобы открыть результат. В настройках можно отключить автоматический предпросмотр, включить звуковой сигнал и открытие папки после обработки. Запоминание последних папок изначально выключено. При отключении сохранённые пути удаляются.

## Запуск окна из исходников

Для запуска окна из исходников на Python 3.12 выполните команды в папке проекта.

```powershell
python -m pip install -r requirements-desktop.txt
python desktop.py
```

<details>
<summary>Сборка из исходников и проверка версии</summary>

В виртуальном окружении Windows с Python 3.12 выполните команды из корня проекта.

```powershell
python -m pip install "pyinstaller>=6.16,<7" -r requirements-desktop.txt
python -m unittest -v
python windows_version.py
python -m PyInstaller --clean --noconfirm --onefile --windowed --noupx --add-data "examples/template.docx:examples" --add-data "examples/data.csv:examples" --add-data "VERSION:." --add-data "QT-NOTICES.txt:." --icon assets/app.ico --add-data "assets/app.ico:assets" --version-file build/version.txt --name DocFlow --collect-data docx desktop.py
Start-Process -Wait -PassThru .\dist\DocFlow.exe -ArgumentList '--self-test'
```

Собранный файл находится в папке dist. Успешная самопроверка возвращает код 0. При изменении VERSION в main [GitHub Actions](.github/workflows/windows.yml) собирает и проверяет EXE перед публикацией. Для сверки с SHA256SUMS.txt выполните в папке загрузки `Get-FileHash .\DocFlow.exe -Algorithm SHA256`.

Начиная с версии 1.1.0 можно проверить, что загруженный EXE собран в этом репозитории. Выполните в папке загрузки команду [GitHub CLI](https://cli.github.com/).

```powershell
gh attestation verify .\DocFlow.exe --repo FDGOD1337/docflow --signer-workflow FDGOD1337/docflow/.github/workflows/windows.yml
```

Имя автора и номер версии видны в свойствах файла. У сборки нет сертификата Windows Authenticode.

</details>

Заполняет шаблон по строкам CSV и сохраняет каждый акт в отдельном файле. В примере ниже можно сравнить исходный документ с результатом без установки Python.

[Шаблон DOCX](examples/template.docx?raw=true) · [Три строки данных](examples/data.csv) · [Готовый акт](examples/DEMO-001.docx?raw=true) · [Тесты](test_app.py)

| В шаблоне | В первом акте |
| --- | --- |
| `{{id}}` | DEMO-001 |
| `{{client}}` | Демонстрационный клиент 001 |
| `{{amount}}` | 2600 |

У каждого акта свой идентификатор. Если два идентификатора совпадут даже с разным регистром букв, генерация остановится до выгрузки. Все данные в примере вымышлены.

## Возможности

- Создание отдельного DOCX для каждой строки CSV.
- Подстановка маркеров вида `{{client}}` в абзацы, таблицы (в том числе вложенные) и колонтитулы.
- Замена текста в XML без удаления встроенных изображений; поддержка маркеров, разделённых на несколько фрагментов форматирования. Вставленный текст наследует оформление начала маркера.
- Проверка обязательных полей, структуры CSV, имён файлов и дубликатов без учёта регистра.
- Подготовка всей партии во временной папке до записи результатов. Существующие файлы не перезаписываются.

## Запуск

Python 3.10+.

```bash
python -m pip install -r requirements.txt
python build_demo.py
python -m unittest -v
```

Демонстрация создаёт шаблон, CSV и 100 актов в папке `demo/output`. Запускайте в чистой копии проекта.

Для проверки на трёх строках выполните команду.

```bash
python app.py examples/template.docx examples/data.csv sample-output
```

Для своих файлов:

```bash
python app.py template.docx data.csv new_output
```

CSV должен иметь уникальные заголовки и столбец `id`; идентификаторы — латинские буквы, цифры, дефис или подчёркивание, до 120 символов, без зарезервированных имён Windows. Остальные столбцы соответствуют маркерам шаблона.

## Проверка и ограничения

9/9 локальных тестов пройдено, включая повторные и разделённые маркеры, картинки, вложенные таблицы, колонтитулы и ошибочные данные. Повторно создано 100 документов на демонстрационных данных. CI настроен для Windows и Linux.

CSV в UTF-8, значения без управляющих символов (включая переводы строк и табуляцию). Маркер не должен пересекать перенос строки, изображение или другой нетекстовый элемент. Сложные поля Word, элементы управления содержимым, примечания, PDF и сканы не поддерживаются. Для сложных шаблонов нужна индивидуальная проверка. Не заявляется транзакционная устойчивость к выключению питания или одновременному изменению выходной папки другими программами.

---

## English

DocFlow generates Word documents from a DOCX template and CSV data. The included example uses synthetic data.

Supports placeholders across formatting runs, nested tables, headers and footers, while preserving inline drawings and unrelated text formatting. Replacement text inherits the formatting of the first part of the marker. Validates CSV structure and identifiers; stages the batch before exporting without overwriting existing files.

```bash
python -m pip install -r requirements.txt
python build_demo.py
python -m unittest -v
python app.py template.docx data.csv new_output
```

Nine local tests passed and the 100-document demo was repeated. Requires Python 3.10+, UTF-8 CSV with unique headers and an `id` column. Identifiers must be safe and unique even case-insensitively. Values cannot contain control characters. Markers must not cross non-text elements. Complex Word fields, content controls, comments, PDFs and scans are not supported. Concurrent external writes and crash recovery are outside the scope.

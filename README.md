# DocFlow · акты из шаблона Word

Превращает строки CSV в отдельные акты Word. Номера, имена и суммы попадают в абзацы и таблицы исходного шаблона. Перед записью всей партии программа проверяет, свободны ли имена файлов.

**[Скачать DocFlow.exe для Windows x64](https://github.com/FDGOD1337/docflow/releases/latest/download/DocFlow.exe)** · [Релиз и SHA-256](https://github.com/FDGOD1337/docflow/releases/latest) · [![Tests](https://github.com/FDGOD1337/docflow/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/FDGOD1337/docflow/actions/workflows/tests.yml)

[Шаблон Word](examples/template.docx?raw=true) · [Исходные данные](examples/data.csv) · [Готовый акт](examples/DEMO-001.docx?raw=true) · [Подстановка полей](app.py) · [Тесты](test_app.py)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/dark.png">
  <img src="docs/light.png" alt="Предпросмотр первого акта и список документов для выгрузки" width="850">
</picture>

## Первые шаги

Для знакомства нажмите **«Проверить на примере»** и выберите папку. Программа создаст отдельную папку с демонстрационными данными и покажет результат до записи.

Перетащите шаблон DOCX и таблицу CSV в соответствующие поля. Проверьте имена документов и текст первого акта. Выберите папку для результатов и нажмите «Создать документы».

<details>
<summary>Настройки, темы и горячие клавиши</summary>

[Светлая тема](docs/light.png) · [Тёмная тема](docs/dark.png) · [Окно на PySide6](desktop.py) · [Библиотеки Qt](QT-NOTICES.txt)

**Масштаб интерфейса** можно выбрать на верхней панели или в разделе «Основные». Доступны девять значений от 75 до 200%. Программа запоминает выбор отдельно от системного масштаба Windows. На небольшом экране появляется прокрутка.

В главном окне удерживайте `Ctrl` и прокрутите колесо мыши либо нажмите `Ctrl` и клавишу плюса или минуса. Сочетание `Ctrl+0` возвращает 100% без сброса других настроек.

Откройте [настройки](docs/settings.png) кнопкой с шестерёнкой или сочетанием `Ctrl+,`. Клавиша `F1` открывает встроенную справку, `F5` обновляет предпросмотр.

Выберите системную, светлую или тёмную тему. Можно отключить запоминание размера и положения окна и изменить высоту строк в таблице. Параметры сохраняются локально. Сброс нужно подтвердить кнопкой «Сохранить». Рабочие данные при этом сохраняются.

В разделе «Документы» можно скрыть текст первого документа. Имена файлов останутся видны, а содержимое готовых документов не изменится.

Нажмите `Ctrl+O` для выбора исходных данных или `Ctrl+Shift+O`, чтобы открыть результат. В настройках можно отключить автоматический предпросмотр, включить звуковой сигнал и открытие папки после обработки. Запоминание последних папок изначально выключено. При отключении сохранённые пути удаляются.

</details>

## Пример заполнения

| В шаблоне | В первом акте |
| --- | --- |
| `{{id}}` | DEMO-001 |
| `{{client}}` | Демонстрационный клиент 001 |
| `{{amount}}` | 2600 |

У каждого акта свой идентификатор. Если два идентификатора совпадут даже с разным регистром букв, генерация остановится до выгрузки. Все данные в примере вымышлены.

## Возможности

- Создание отдельного DOCX для каждой строки CSV.
- Подстановка маркеров вида `{{client}}` в абзацы, таблицы (в том числе вложенные) и колонтитулы.
- Замена текста в XML без удаления встроенных изображений. Поддержка маркеров, разделённых на несколько фрагментов форматирования. Вставленный текст наследует оформление начала маркера.
- Проверка обязательных полей, структуры CSV, имён файлов и дубликатов без учёта регистра.
- Подготовка всей партии во временной папке до записи результатов. Существующие файлы не перезаписываются.

## Запуск из командной строки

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

Для собственных файлов замените пути в команде.

```bash
python app.py template.docx data.csv new_output
```

CSV должен иметь уникальные заголовки и столбец `id`. Идентификаторы — латинские буквы, цифры, дефис или подчёркивание, до 120 символов, без зарезервированных имён Windows. Остальные столбцы соответствуют маркерам шаблона.

## Проверка и ограничения

[Тест партии](test_app.py) создаёт 100 актов по шаблону из `examples` и открывает каждый DOCX заново. Он сверяет номер, дату, заказчика, услугу и сумму в таблице и тексте. Отдельный тест проверяет, что при конфликте последнего имени в папке не появится ни одного нового документа.

Если в столбце суммы встретится `"1200"345`, программа укажет номер строки и не создаст ни одного акта. Поле `"ООО ""Север"", Самара"` допустимо. В документ попадёт `ООО "Север", Самара`. Оба случая проверяются в [тестах CSV](test_app.py).

CSV в UTF-8, значения без управляющих символов (включая переводы строк и табуляцию). Маркер не должен пересекать перенос строки, изображение или другой нетекстовый элемент. Сложные поля Word, элементы управления содержимым, примечания, PDF и сканы не поддерживаются. Для сложных шаблонов нужна индивидуальная проверка. Не заявляется транзакционная устойчивость к выключению питания или одновременному изменению выходной папки другими программами.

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

<details>
<summary>English</summary>

DocFlow generates Word documents from a DOCX template and CSV data. The included example uses synthetic data.

Supports placeholders across formatting runs, nested tables, headers and footers, while preserving inline drawings and unrelated text formatting. Replacement text inherits the formatting of the first part of the marker. Validates CSV structure and identifiers. Stages the batch before exporting without overwriting existing files.

Run the commands once from a fresh project directory. The demo generates 100 documents in `demo/output`. The last command uses the three included records and writes separate documents to `new_output`.

```bash
python -m pip install -r requirements.txt
python build_demo.py
python -m unittest -v
python app.py examples/template.docx examples/data.csv new_output
```

The batch test reopens all 100 documents and checks their content. Requires Python 3.10+, UTF-8 CSV with unique headers and an `id` column. Identifiers must be safe and unique even case-insensitively. Values cannot contain control characters. Markers must not cross non-text elements. Complex Word fields, content controls, comments, PDFs and scans are not supported. Concurrent external writes and crash recovery are outside the scope.

</details>

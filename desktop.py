"""Inspect the first populated Word document before generating a batch."""

from hashlib import sha256
from shutil import copyfile

from docx import Document
from PySide6.QtWidgets import QPlainTextEdit

from app import generate, read_rows, replace_paragraph
from scaling import dimensions
from ui import ROOT, Grid, box, label, launch
from workspace_ui import Workspace, exercise


def fingerprint(path):
    with path.open("rb") as stream:
        digest = sha256()
        for chunk in iter(lambda: stream.read(65536), b""):
            digest.update(chunk)
    return digest.digest()


def first_document(path, row):
    document = Document(path)
    for p in document.element.xpath(".//w:p"):
        replace_paragraph(p, row)
    paragraphs = [
        "".join(node.text or "" for node in p.xpath(".//w:t"))
        for p in document.element.xpath(".//w:p")
    ]
    return "\n".join(p for p in paragraphs if p.strip())[:5500]


class Window(Workspace):
    preset_title, preset_icon = "Документы", "file"
    preset_items = [("show_sample", "Показывать текст первого документа", True)]
    preset_hint = "Отключите показ текста, если работаете с клиентскими данными при посторонних. Список имён файлов останется видимым. Содержимое готовых документов не изменится."
    instructions = [
        "Выберите шаблон Word и CSV в кодировке UTF-8 с запятой в качестве разделителя.",
        "Поле {{client}} в шаблоне заполняется из столбца client. Каждой строке нужен уникальный id.",
        "Проверьте имена файлов и выберите папку. Программа не заменяет существующие документы.",
    ]

    def apply_options(self, previous):
        super().apply_options(previous)
        self.sample_panel.setVisible(self.options["show_sample"])

    name, title = "DocFlow", "Документы из таблицы"
    accents = (
        "#7141C9",
        "#592BAB",
        "#F1EBFF",
        "#FFFFFF",
        "#C6A5FF",
        "#D9C1FF",
        "#382858",
        "#24133E",
    )
    fields = [
        ("template", "Шаблон Word", "*.docx", "Выбрать DOCX", "file"),
        ("data", "Данные для заполнения", "*.csv", "Выбрать CSV", "grid"),
        ("out", "Папка для документов", "dir", "Выбрать папку", "folder"),
    ]
    form_title, preview_title = "Файлы", "Пакет документов"
    help_text = "Перетащите шаблон и CSV. В таблице нужен уникальный столбец id."
    empty_title = "Заполните первый документ"
    empty_text = "Выберите DOCX с полями {{id}}, {{client}} и таблицу CSV с такими же заголовками. Разделитель — запятая."
    action, action_icon, preview_icon = "Создать документы", "file", "file"

    def build_preview(self, layout):
        self.metrics(layout, ["Документов", "Столбцов в CSV", "Формат"])
        self.table = Grid()
        self.table.verticalHeader().setDefaultSectionSize(36)
        layout.addWidget(self.table, 9)
        panel, v = box(kind="sub", margin=14, gap=6)
        self.sample_panel = panel
        self.caption = label("", "field")
        v.addWidget(self.caption)
        self.sample = QPlainTextEdit()
        self.sample.setReadOnly(True)
        self.sample.design_css = "border:0; font-size:13px;"
        dimensions(self.sample, min_height=76)
        v.addWidget(self.sample)
        layout.addWidget(panel, 10)

    def render(self):
        ids, fields, lines, _ = self.preview
        self.set_stats(len(ids), fields, "DOCX")
        status = ("Создан", "ok") if self.output else ("К созданию", "accent")
        rows = [(i + 2, code + ".docx", status) for i, code in enumerate(ids)]
        self.table.fill(["Строка CSV", "Имя файла", "Статус"], rows, [114, 0, 136])
        self.caption.setText("Текст первого документа  ·  без оформления")
        self.sample.setPlainText(lines or "В основной части документа нет текста.")

    @staticmethod
    def samples(folder):
        for name in ("template.docx", "data.csv"):
            copyfile(ROOT / "examples" / name, folder / name)
        return dict(
            template=folder / "template.docx", data=folder / "data.csv", out=folder / "Готовые акты"
        )

    @staticmethod
    def execute(v, preview, write, progress):
        template, data = v["template"], v["data"]
        inputs = fingerprint(template), fingerprint(data)
        if write:
            if inputs != preview[-1]:
                raise ValueError("Исходные файлы изменились. Обновите просмотр.")
            try:
                files = generate(template, data, v["out"])
            except FileExistsError as exc:
                raise ValueError("Имена уже заняты. Выберите другую папку.") from exc
            return (
                preview,
                v["out"],
                f"Создано документов — {len(files)}. Исходный шаблон сохранён.",
            )
        try:
            rows, ids = read_rows(data)
            progress(50)
            lines = first_document(template, rows[0])
        except ValueError as exc:
            raise ValueError(
                "Проверьте поля шаблона, кодировку UTF-8 и уникальность id. " + str(exc)
            ) from exc
        return (
            (ids, len(rows[0]), lines, inputs),
            None,
            "Проверьте имена файлов и текст первого документа.",
        )


def verify(win):
    files = sorted(win.output.glob("*.docx"))
    assert len(files) == 3 and files[0].name == "DEMO-001.docx"
    assert "2600" in Document(files[0]).element.xml and "2600" in win.sample.toPlainText()


if __name__ == "__main__":
    launch(Window, lambda app: exercise(app, Window, verify))

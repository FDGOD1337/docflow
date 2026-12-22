"""Desktop entry point, shared with the command-line processing engine."""
import os
import sys
import tempfile
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from app import generate

NAME = "DocFlow"
HELP = "Шаблон Word с маркерами {{client}}, {{id}} и таблица CSV в UTF-8. Первая строка содержит имена полей, включая id. Разделитель — запятая."
ACTION = "Создать документы"
FIELDS = [
    ("template", "Шаблон Word", "*.docx", ""),
    ("data", "Данные для заполнения", "*.csv", ""),
    ("out", "Папка для готовых документов", "folder", ""),
]


def process_files(values):
    output = Path(values["out"])
    try:
        files = generate(values["template"], values["data"], output)
    except FileExistsError as exc:
        raise ValueError("Имена заняты. Выберите пустую папку.") from exc
    except ValueError as exc:
        raise ValueError("Проверьте маркеры, заголовки и уникальность id. " + str(exc)) from exc
    return f"Создано документов — {len(files)}.", output


def run_demo(parent):
    """Use only the bundled samples and keep each run in its own directory."""
    from shutil import copyfile

    folder = Path(tempfile.mkdtemp(prefix=NAME + "-", dir=parent))
    samples = Path(__file__).resolve().parent / "examples"
    for filename in ('template.docx', 'data.csv'):
        copyfile(samples / filename, folder / filename)
    message, _ = process_files({
        "template": folder / "template.docx",
        "data": folder / "data.csv",
        "out": folder / "Готовые акты",
    })
    return message + " Пример сохранён в " + str(folder), folder


def check_example(folder):
    from docx import Document

    template, data = folder / "шаблон.docx", folder / "данные.csv"
    doc = Document()
    doc.add_paragraph("Клиент {{client}}")
    doc.save(template)
    data.write_text("id,client\nA1,Анна\n", encoding="utf-8")
    _, out = process_files(dict(template=template, data=data, out=folder / "готово"))
    assert Document(out / "A1.docx").paragraphs[0].text == "Клиент Анна"


class Window:
    def __init__(self, root):
        self.root = root
        self.busy = False
        self.result = None
        self.entries = {}
        self.widgets = []
        self.worker = ThreadPoolExecutor(max_workers=1)
        if os.name == "nt":
            root.iconbitmap(default=str(Path(__file__).resolve().parent / "assets" / "app.ico"))
        root.title(NAME)
        root.minsize(560, 360)
        root.protocol("WM_DELETE_WINDOW", self.close)
        box = ttk.Frame(root, padding=22)
        box.pack(fill="both", expand=True)
        box.columnconfigure(0, weight=1)
        ttk.Label(box, text=NAME, font=("Segoe UI", 19, "bold")).grid(sticky="w")
        ttk.Label(box, text=HELP, wraplength=510).grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(6, 15)
        )
        for i, (key, title, kind, default) in enumerate(FIELDS):
            row = 2 + i * 2
            ttk.Label(box, text=title).grid(row=row, column=0, sticky="w")
            var = tk.StringVar(value=default)
            self.entries[key] = var
            entry = ttk.Entry(box, textvariable=var, width=58)
            entry.grid(row=row + 1, column=0, sticky="ew", pady=(3, 12))
            self.widgets.append(entry)
            if kind:
                pick = ttk.Button(box, text="Выбрать…", command=lambda k=key, t=kind: self.choose(k, t))
                pick.grid(row=row + 1, column=1, padx=(10, 0), pady=(3, 12))
                self.widgets.append(pick)
        row = 2 + len(FIELDS) * 2
        self.progress = ttk.Progressbar(box, mode="indeterminate")
        self.progress.grid(row=row, column=0, columnspan=2, sticky="ew", pady=6)
        self.status = ttk.Label(box, text="Заполните поля и нажмите «" + ACTION + "».", wraplength=520)
        self.status.grid(row=row+1, column=0, columnspan=2, sticky="w", pady=(4, 12))
        actions = ttk.Frame(box)
        actions.grid(row=row+2, column=0, columnspan=2, sticky="ew")
        start = ttk.Button(actions, text=ACTION, command=self.start)
        start.pack(side="right")
        self.widgets.append(start)
        self.show = ttk.Button(actions, text="Открыть результат", command=self.open, state="disabled")
        self.show.pack(side="left")
        demo = ttk.Button(actions, text="Проверить на примере", command=self.demo)
        demo.pack(side="left", padx=8)
        self.widgets.append(demo)

    def demo(self):
        parent = filedialog.askdirectory(
            parent=self.root, title="Где создать папку с примером и результатом?"
        )
        if parent:
            self.submit(run_demo, parent)

    def choose(self, key, kind):
        if kind == "folder":
            value = filedialog.askdirectory(parent=self.root)
        elif kind == "save":
            value = filedialog.asksaveasfilename(
                parent=self.root, defaultextension=".xlsx", initialfile="Сверка.xlsx",
                filetypes=[("Книга Excel", "*.xlsx")], confirmoverwrite=False
            )
            if value and Path(value).exists():
                messagebox.showwarning(NAME, "Нужно новое имя. Существующие файлы не заменяются.")
                return
        else:
            value = filedialog.askopenfilename(parent=self.root, filetypes=[("Данные", kind)])
        if value:
            self.entries[key].set(value)

    def start(self):
        values = {k: v.get().strip() for k, v in self.entries.items()}
        if not all(values.values()):
            messagebox.showwarning(NAME, "Заполните все поля.")
            return
        self.submit(process_files, values)

    def submit(self, task, argument):
        self.busy = True
        for w in self.widgets:
            w.configure(state="disabled")
        self.show.configure(state="disabled")
        self.status.configure(text="Обработка…")
        self.progress.start(12)
        self.future = self.worker.submit(task, argument)
        self.root.after(100, self.poll)

    def poll(self):
        if not self.future.done():
            self.root.after(100, self.poll)
            return
        self.busy = False
        self.progress.stop()
        for w in self.widgets:
            w.configure(state="normal")
        try:
            message, self.result = self.future.result()
        except Exception as exc:
            self.status.configure(text="Не удалось завершить обработку.")
            messagebox.showerror(NAME, str(exc) or type(exc).__name__)
        else:
            self.status.configure(text=message)
            self.show.configure(state="normal")

    def open(self):
        try:
            if self.result and self.result.exists():
                os.startfile(self.result)
            else:
                messagebox.showerror(NAME, "Результат был перемещён или удалён.")
        except OSError as exc:
            messagebox.showerror(NAME, str(exc))

    def close(self):
        if self.busy:
            messagebox.showinfo(NAME, "Дождитесь окончания обработки.")
            return
        self.worker.shutdown(wait=False)
        self.root.destroy()


def self_test():
    root = tk.Tk()
    root.withdraw()
    window = Window(root)
    try:
        root.update()
        assert root.title() == NAME
        with tempfile.TemporaryDirectory(prefix="Тест-") as temp:
            check_example(Path(temp))
            _, folder = run_demo(temp)
            assert run_demo(temp)[1] != folder
            from docx import Document
            documents = sorted((folder / "Готовые акты").glob("*.docx"))
            assert len(documents) == 3 and documents[0].name == "DEMO-001.docx"
            assert "2600" in Document(documents[0]).element.xml
    finally:
        window.close()


def checked_test(check):
    """Avoid an unhandled GUI error dialog on a headless CI worker."""
    try:
        check()
    except Exception:
        import traceback
        Path("self-test-error.txt").write_text(traceback.format_exc(), encoding="utf-8")
        raise SystemExit(1)


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        checked_test(self_test)
    else:
        main = tk.Tk()
        Window(main)
        main.mainloop()

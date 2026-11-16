import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import threading
from markitdown import MarkItDown
from extra_converters import EXTRA_EXTENSIONS, convert_extra

def select_file():
    # Открываем диалог выбора файла
    filepath = filedialog.askopenfilename(
        title="Выберите файл для конвертации",
        filetypes=[
            ("Все поддерживаемые файлы", "*.pdf *.docx *.doc *.pptx *.ppt *.xlsx *.html *.csv *.json *.xml *.rtf *.odt *.epub"),
            ("PDF документы", "*.pdf"),
            ("Word документы", "*.docx *.doc"),
            ("Excel таблицы", "*.xlsx"),
            ("PowerPoint презентации", "*.pptx *.ppt"),
            ("RTF, ODT, EPUB", "*.rtf *.odt *.epub"),
            ("Все файлы", "*.*")
        ]
    )
    
    if filepath:
        # Если файл выбран, обновляем интерфейс
        file_label.config(text=filepath)
        convert_button.config(state=tk.NORMAL)
        app.filepath = filepath
        status_label.config(text="", fg="black")

def run_conversion(input_path):
    md = MarkItDown()
    if input_path.suffix.lower() in EXTRA_EXTENSIONS:
        return convert_extra(input_path, md)
    return md.convert(str(input_path)).text_content

def convert_file():
    if not hasattr(app, 'filepath') or not app.filepath:
        return

    input_path = Path(app.filepath)
    # Меняем расширение исходного файла на .md
    output_path = input_path.with_suffix('.md')

    status_label.config(text="Идет конвертация... Пожалуйста, подождите.", fg="blue")
    convert_button.config(state=tk.DISABLED)
    btn_select.config(state=tk.DISABLED)

    # Конвертация идет в отдельном потоке: .doc/.ppt могут обрабатываться
    # десятки секунд, и окно не должно "зависать".
    outcome = {}

    def worker():
        try:
            outcome["text"] = run_conversion(input_path)
        except BaseException as e:  # MarkItDown бросает и не-Exception исключения
            outcome["error"] = e

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()

    def check():
        if thread.is_alive():
            app.after(100, check)
            return
        btn_select.config(state=tk.NORMAL)
        convert_button.config(state=tk.NORMAL)
        try:
            if "error" in outcome:
                raise outcome["error"]
            # Сохраняем результат
            with open(output_path, "w", encoding="utf-8") as f:
                f.write(outcome["text"])
            status_label.config(text="Готово!", fg="green")
            messagebox.showinfo(
                "Успешно",
                f"Файл успешно сконвертирован и сохранен рядом с исходным:\n\n{output_path.name}"
            )
        except BaseException as e:
            status_label.config(text="Произошла ошибка", fg="red")
            messagebox.showerror("Ошибка", f"Не удалось конвертировать файл.\n\nДетали:\n{e}")

    app.after(100, check)

# Настройка главного окна
app = tk.Tk()
app.title("MarkItDown Конвертер")
app.geometry("550x250")
app.resizable(False, False)

app.filepath = None

# Создаем рамку для отступов
frame = tk.Frame(app, padx=20, pady=20)
frame.pack(expand=True, fill=tk.BOTH)

# Элементы интерфейса
instruction_label = tk.Label(frame, text="Выберите файл, который нужно перевести в Markdown", font=("Arial", 10))
instruction_label.pack(pady=(0, 15))

btn_select = tk.Button(frame, text="Выбрать файл...", command=select_file, width=20, font=("Arial", 10))
btn_select.pack(pady=5)

file_label = tk.Label(frame, text="Файл не выбран", wraplength=500, fg="gray")
file_label.pack(pady=10)

convert_button = tk.Button(frame, text="Конвертировать", command=convert_file, state=tk.DISABLED, width=20, font=("Arial", 10, "bold"))
convert_button.pack(pady=5)

status_label = tk.Label(frame, text="", font=("Arial", 10))
status_label.pack(pady=5)

# Запуск приложения
app.mainloop()
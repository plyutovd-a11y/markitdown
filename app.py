import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

from markitdown import FileConversionException, MarkItDown, UnsupportedFormatException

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
    if not input_path.is_file():
        raise FileNotFoundError(str(input_path))
    md = MarkItDown()
    if input_path.suffix.lower() in EXTRA_EXTENSIONS:
        text = convert_extra(input_path, md)
    else:
        text = md.convert(str(input_path)).text_content
    if not (text or "").strip():
        raise RuntimeError(
            "В файле не найден текст.\n\n"
            "Если это скан или фотография документа, программа его не прочитает: "
            "распознавания текста (OCR) в ней нет."
        )
    return text


def free_output_path(path):
    """Возвращает path, а если такой файл уже есть - "имя (2).md", "имя (3).md" и т.д."""
    candidate, number = path, 2
    while candidate.exists():
        candidate = path.with_name(f"{path.stem} ({number}){path.suffix}")
        number += 1
    return candidate


def choose_output_path(input_path):
    """Куда сохранить результат. None - пользователь отменил конвертацию."""
    output_path = input_path.with_suffix('.md')
    if not output_path.exists():
        return output_path

    free_path = free_output_path(output_path)
    try:
        is_source = output_path.samefile(input_path)
    except OSError:
        is_source = False
    if is_source:
        # Исходный файл сам с расширением .md - его не перезаписываем никогда
        return free_path

    answer = messagebox.askyesnocancel(
        "Файл уже существует",
        f"Рядом с исходным файлом уже есть {output_path.name}.\n\n"
        f"Да - заменить его.\n"
        f"Нет - сохранить под именем {free_path.name}."
    )
    if answer is None:
        return None
    return output_path if answer else free_path


def describe_error(error):
    """Понятный текст ошибки для окна с сообщением."""
    if isinstance(error, UnsupportedFormatException):
        text = "Этот формат файла не поддерживается."
    elif isinstance(error, FileConversionException):
        # В тексте этой ошибки лежит весь технический отчёт; показываем только суть
        lines = [line.strip() for line in str(error).splitlines() if line.strip()]
        text = "Файл не удалось прочитать: возможно, он повреждён или защищён паролем."
        if lines:
            text += "\n\nТехнические детали: " + lines[-1]
    elif isinstance(error, PermissionError):
        text = ("Нет доступа к файлу. Возможно, он открыт в другой программе "
                "или папка защищена от записи.")
    elif isinstance(error, FileNotFoundError):
        text = "Файл не найден. Возможно, его переместили или удалили."
    elif isinstance(error, MemoryError):
        text = "Файл слишком большой: не хватило памяти."
    else:
        text = str(error).strip() or type(error).__name__
    return text if len(text) <= 700 else text[:700] + "..."


def convert_file():
    if not hasattr(app, 'filepath') or not app.filepath:
        return

    input_path = Path(app.filepath)
    # Результат сохраняется рядом с исходным файлом с расширением .md
    output_path = choose_output_path(input_path)
    if output_path is None:
        return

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
            messagebox.showerror("Ошибка", f"Не удалось конвертировать файл.\n\n{describe_error(e)}")

    app.after(100, check)


def build_window():
    global app, btn_select, file_label, convert_button, status_label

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


if __name__ == "__main__":
    build_window()
    # Запуск приложения
    app.mainloop()

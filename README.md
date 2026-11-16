# MarkItDown Конвертер

Небольшое окно на Tkinter, которое переводит файлы в Markdown с помощью библиотеки [MarkItDown](https://github.com/microsoft/markitdown). Результат сохраняется рядом с исходным файлом с расширением `.md`.

## Поддерживаемые форматы

| Формат | Расширения | Примечание |
|---|---|---|
| PDF | `.pdf` | только текстовый слой, без OCR |
| Word | `.docx`, `.doc` | `.doc` требует LibreOffice или Microsoft Word |
| PowerPoint | `.pptx`, `.ppt` | `.ppt` требует LibreOffice или Microsoft PowerPoint |
| Excel | `.xlsx`, `.xls` | |
| Текст и данные | `.txt`, `.csv`, `.json`, `.html`, `.xml` | |
| RTF | `.rtf` | через LibreOffice/Word, иначе встроенный разбор (без форматирования) |
| OpenDocument | `.odt` | встроенный разбор |
| Электронные книги | `.epub` | встроенный разбор, без картинок |

Дополнительно библиотека понимает `.zip`, `.msg`, `.ipynb`, `.wav`, `.mp3`, картинки.

## Запуск из исходников

```
python -m venv .venv
.venv\Scripts\pip install markitdown
.venv\Scripts\python app.py
```

## Сборка exe

`build.bat` запускает PyInstaller из `.venv` и пишет ход сборки в `build.log`. Готовый файл появляется в `dist\markitdown.exe`.

## Файлы

- `app.py` - окно программы
- `extra_converters.py` - конвертеры `.doc`, `.ppt`, `.rtf`, `.odt`, `.epub`
- `markitdown.spec`, `build.bat` - сборка exe

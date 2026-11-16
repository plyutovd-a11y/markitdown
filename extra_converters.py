"""Дополнительные конвертеры для MarkItDown: .doc, .ppt, .rtf, .odt, .epub.

.odt, .epub и .rtf разбираются средствами самой программы (без внешних программ).
.doc и .ppt - старые бинарные форматы, их без офисного пакета не прочитать:
файл сначала переводится в .docx/.pptx через LibreOffice или Microsoft Office
(что найдётся на компьютере), а дальше идёт обычным путём MarkItDown.
.rtf тоже сначала пробуется через офисный пакет (так лучше сохраняются
таблицы и заголовки), а если его нет - читается встроенным разборщиком.
"""

import codecs
import os
import posixpath
import re
import shutil
import signal
import subprocess
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET

EXTRA_EXTENSIONS = {".doc", ".ppt", ".rtf", ".odt", ".epub"}


def convert_extra(path, md):
    """Конвертирует файл одного из EXTRA_EXTENSIONS и возвращает текст Markdown.

    md - экземпляр MarkItDown (нужен для .doc, .ppt и .rtf)."""
    path = Path(path)
    ext = path.suffix.lower()
    if ext == ".epub":
        text = _zip_guard(_epub_to_markdown, path, md)
    elif ext == ".odt":
        text = _zip_guard(_odt_to_markdown, path)
    elif ext == ".rtf":
        try:
            text = _legacy_via_office(path, "docx", md)
        except _CONVERSION_ERRORS:
            text = _rtf_to_markdown(path.read_bytes())
    elif ext == ".doc":
        text = _legacy_via_office(path, "docx", md)
    elif ext == ".ppt":
        text = _legacy_via_office(path, "pptx", md)
    else:
        raise ValueError(f"Формат {ext} не поддерживается этим модулем")

    text = _tidy(text)
    if not text.strip():
        raise RuntimeError("В файле не удалось найти текст.")
    return text


def _conversion_errors():
    # MarkItDown 0.0.x бросает исключения, унаследованные от BaseException,
    # поэтому обычный "except Exception" их не ловит.
    from markitdown import FileConversionException, UnsupportedFormatException

    return (Exception, FileConversionException, UnsupportedFormatException)


_CONVERSION_ERRORS = _conversion_errors()


# ---------------------------------------------------------------------------
# Общие мелочи
# ---------------------------------------------------------------------------

def _tidy(text):
    text = "\n".join(line.rstrip() for line in re.split(r"\r?\n", text))
    return re.sub(r"\n{3,}", "\n\n", text).strip() + "\n"


def _esc(text):
    """Экранирует символы, которые Markdown принял бы за разметку."""
    return re.sub(r"([\\*_`])", r"\\\1", text)


# Ограничения на распаковку .odt/.epub: защита от "zip-бомб", когда маленький
# файл разворачивается в гигабайты и вешает программу.
_MAX_MEMBER = 64 * 1024 * 1024
_MAX_TOTAL = 256 * 1024 * 1024


def _read_member(z, name, optional=False):
    """Читает файл из архива, но не больше _MAX_MEMBER байт."""
    try:
        info = z.getinfo(name)
    except KeyError:
        if optional:
            return None
        raise RuntimeError(
            f"Файл повреждён или имеет другой формат: внутри нет «{name}»."
        ) from None
    too_big = RuntimeError("Файл слишком большой или повреждён: его содержимое не помещается в память.")
    if info.file_size > _MAX_MEMBER:
        raise too_big
    with z.open(info) as fh:
        data = fh.read(_MAX_MEMBER + 1)  # размер в заголовке архива может быть подделан
    if len(data) > _MAX_MEMBER:
        raise too_big
    return data


def _parse_xml(raw):
    # В служебных XML офисных документов и книг не бывает собственных ENTITY;
    # если они есть - это попытка атаки на разборщик XML.
    if b"<!ENTITY" in raw:
        raise RuntimeError("Файл содержит подозрительные XML-объявления и не будет обработан.")
    return ET.fromstring(raw)


def _zip_guard(func, path, *args):
    """Вызывает func(path, *args) и переводит типовые сбои в понятные сообщения."""
    try:
        return func(path, *args)
    except zipfile.BadZipFile:
        raise RuntimeError(
            f"Файл повреждён или это не настоящий файл {path.suffix.lower()}."
        ) from None
    except ET.ParseError:
        raise RuntimeError("Файл повреждён: не удалось прочитать его содержимое.") from None
    except RecursionError:
        raise RuntimeError("У файла слишком сложная структура, разобрать его не удалось.") from None


_SAFE_SCHEMES = {"http", "https", "mailto", "ftp", "tel"}
_HREF_ESCAPES = {" ": "%20", "(": "%28", ")": "%29", "<": "%3C", ">": "%3E"}


def _safe_href(href):
    """Адрес ссылки, пригодный для Markdown, или None, если ссылку лучше не выводить."""
    href = re.sub(r"[\x00-\x1f\x7f]", "", href or "").strip()
    if not href or href.startswith("#"):
        return None
    scheme = re.match(r"([a-zA-Z][a-zA-Z0-9+.\-]*):", href)
    if scheme and scheme.group(1).lower() not in _SAFE_SCHEMES:
        return None  # javascript:, file:, vbscript: и т.п.
    return "".join(_HREF_ESCAPES.get(c, c) for c in href)


def _md_table(rows):
    """rows - список строк, каждая - список готовых однострочных ячеек."""
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return ""
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]

    def line(cells):
        return "| " + " | ".join(cells) + " |"

    out = [line(rows[0]), line(["---"] * width)] + [line(r) for r in rows[1:]]
    return "\n".join(out)


def _join_blocks(blocks):
    """Склеивает блоки: пункты списка идут подряд, остальное - через пустую строку.

    "lis" - первый пункт списка: перед ним пустая строка, дальше идут обычные "li"."""
    out = []
    prev = None
    for kind, text in blocks:
        if out:
            out.append("\n" if kind == "li" and prev in ("li", "lis") else "\n\n")
        out.append(text)
        prev = kind
    return "".join(out)


# ---------------------------------------------------------------------------
# .doc / .ppt (и .rtf) через LibreOffice или Microsoft Office
# ---------------------------------------------------------------------------

# AutomationSecurity=3 (msoAutomationSecurityForceDisable) запрещает макросы:
# без этого Office при открытии файла "из программы" разрешает их выполнение.
# Закрываем Office, только если в нём не осталось чужих открытых документов.
_PS_WORD = "; ".join([
    "$ErrorActionPreference='Stop'",
    "$dst=$env:MD_DST",
    "$app=New-Object -ComObject Word.Application",
    "$sec=$app.AutomationSecurity",
    "try { $app.AutomationSecurity=3; $app.Visible=$false; $app.DisplayAlerts=0; "
    "$doc=$app.Documents.Open($env:MD_SRC,$false,$true); "
    "try { $doc.SaveAs2($dst,16) } catch { $doc.SaveAs([ref]$dst,[ref]16) }; "
    "$doc.Close($false) } "
    "finally { if ($app.Documents.Count -eq 0) { $app.Quit() } "
    "else { $app.AutomationSecurity=$sec } }",
])

_PS_POWERPOINT = "; ".join([
    "$ErrorActionPreference='Stop'",
    "$app=New-Object -ComObject PowerPoint.Application",
    "$sec=$app.AutomationSecurity",
    "try { $app.AutomationSecurity=3; "
    "$pres=$app.Presentations.Open($env:MD_SRC,-1,0,0); "
    "$pres.SaveAs($env:MD_DST,24); $pres.Close() } "
    "finally { if ($app.Presentations.Count -eq 0) { $app.Quit() } "
    "else { $app.AutomationSecurity=$sec } }",
])

# без мелькающего чёрного окна в exe, собранном с --noconsole
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _system32(name):
    """Полный путь к системной программе Windows.

    Программы запускаются только по полному пути: по одному имени Windows
    сначала ищет файл в текущей папке и может запустить подложенный туда."""
    root = os.environ.get("SystemRoot") or os.environ.get("windir") or r"C:\Windows"
    path = Path(root) / "System32" / name
    return str(path) if path.is_file() else None


def _kill_tree(proc):
    """Завершает процесс вместе с дочерними (soffice.exe запускает soffice.bin)."""
    try:
        if os.name == "nt":
            taskkill = _system32("taskkill.exe")
            if taskkill:
                subprocess.run(
                    [taskkill, "/PID", str(proc.pid), "/T", "/F"],
                    stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL, timeout=20, creationflags=_NO_WINDOW,
                )
        else:
            os.killpg(proc.pid, signal.SIGKILL)
    except (OSError, subprocess.SubprocessError):
        pass
    try:
        proc.kill()
        proc.wait(10)
    except (OSError, subprocess.SubprocessError):
        pass


def _run(cmd, timeout, env=None):
    """Запускает программу и ждёт её не дольше timeout секунд.

    Вывод программы не перехватывается: иначе на Windows после таймаута
    ожидание могло бы длиться вечно, пока жив хоть один дочерний процесс."""
    proc = subprocess.Popen(
        cmd,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        env=env,
        creationflags=_NO_WINDOW,
        start_new_session=os.name != "nt",
    )
    try:
        return proc.wait(timeout)
    except BaseException:
        _kill_tree(proc)
        raise


def _find_soffice():
    if os.name == "nt":
        names = ("soffice.exe",)
        dirs = [
            Path(os.environ[var]) / "LibreOffice" / "program"
            for var in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)")
            if os.environ.get(var)
        ]
    else:
        names = ("soffice", "libreoffice")
        dirs = [Path("/Applications/LibreOffice.app/Contents/MacOS")]
    # Из PATH берём только папки с полным путём: текущая папка и относительные
    # пути пропускаются, чтобы не запустить подложенный рядом файл.
    for entry in os.environ.get("PATH", "").split(os.pathsep):
        entry = entry.strip().strip('"')
        if entry and os.path.isabs(entry):
            dirs.append(Path(entry))
    for folder in dirs:
        for name in names:
            candidate = folder / name
            try:
                if candidate.is_file() and os.access(candidate, os.X_OK):
                    return str(candidate)
            except OSError:
                continue
    return None


def _libreoffice(src, target, tmp):
    soffice = _find_soffice()
    if not soffice:
        return None
    out_dir = tmp / "out"
    out_dir.mkdir(exist_ok=True)
    cmd = [
        soffice,
        # отдельный профиль, чтобы не конфликтовать с уже открытым LibreOffice
        "-env:UserInstallation=" + (tmp / "lo_profile").as_uri(),
        "--headless", "--norestore", "--nologo",
        "--convert-to", target,
        "--outdir", str(out_dir),
        str(src),
    ]
    try:
        _run(cmd, 240)
    except (OSError, subprocess.SubprocessError):
        return None
    result = out_dir / f"{src.stem}.{target}"
    return result if result.exists() else None


def _msoffice(src, target, tmp):
    if os.name != "nt":
        return None
    powershell = _system32(r"WindowsPowerShell\v1.0\powershell.exe")
    if not powershell:
        return None
    script = _PS_WORD if target == "docx" else _PS_POWERPOINT
    dst = tmp / f"ms_{src.stem}.{target}"
    env = dict(os.environ, MD_SRC=str(src), MD_DST=str(dst))
    cmd = [powershell, "-NoProfile", "-NonInteractive",
           "-ExecutionPolicy", "Bypass", "-Command", script]
    try:
        _run(cmd, 240, env)
    except (OSError, subprocess.SubprocessError):
        return None
    return dst if dst.exists() else None


def _legacy_via_office(src, target, md):
    """Переводит src в .docx/.pptx через офисный пакет и конвертирует результат."""
    with tempfile.TemporaryDirectory(prefix="mdconv_", ignore_cleanup_errors=True) as tmp:
        tmp = Path(tmp)
        # работаем с копией под простым именем: так не мешают пробелы и кириллица
        work = tmp / ("input" + src.suffix.lower())
        shutil.copyfile(src, work)
        converted = _libreoffice(work, target, tmp) or _msoffice(work, target, tmp)
        if converted is None:
            if _find_soffice():
                raise RuntimeError(
                    f"LibreOffice найден, но не смог открыть файл {src.name}. "
                    "Возможно, файл повреждён или защищён паролем."
                )
            raise RuntimeError(
                f"Файлы {src.suffix.lower()} - старый бинарный формат, для него нужна программа, "
                "которая умеет его открывать.\n\n"
                "Установите бесплатный LibreOffice (libreoffice.org) или Microsoft Office "
                "и повторите попытку."
            )
        return md.convert(str(converted)).text_content


# ---------------------------------------------------------------------------
# .epub
# ---------------------------------------------------------------------------

def _epub_to_markdown(path, md):
    from bs4 import BeautifulSoup
    from bs4.element import Comment, Declaration, Doctype, ProcessingInstruction

    title = ""
    chapters = []
    total = 0
    with zipfile.ZipFile(path) as z:
        container = _parse_xml(_read_member(z, "META-INF/container.xml"))
        rootfile = container.find(".//{urn:oasis:names:tc:opendocument:xmlns:container}rootfile")
        opf_path = rootfile.get("full-path") if rootfile is not None else None
        if not opf_path:
            raise RuntimeError("Файл повреждён или это не настоящая книга EPUB: в нём нет описания книги.")
        opf = _parse_xml(_read_member(z, opf_path))
        ns = {"o": "http://www.idpf.org/2007/opf", "dc": "http://purl.org/dc/elements/1.1/"}

        title_el = opf.find("o:metadata/dc:title", ns)
        if title_el is not None:
            title = (title_el.text or "").strip()

        manifest = {item.get("id"): item for item in opf.findall("o:manifest/o:item", ns)}
        base = posixpath.dirname(opf_path)
        for ref in opf.findall("o:spine/o:itemref", ns):
            item = manifest.get(ref.get("idref"))
            if item is None or "html" not in (item.get("media-type") or ""):
                continue
            if "nav" in (item.get("properties") or "").split():
                continue  # оглавление EPUB3, дублирует содержание
            href = unquote(item.get("href", "")).split("#")[0]
            name = posixpath.normpath(posixpath.join(base, href))
            raw = _read_member(z, name, optional=True)
            if raw is None:
                continue
            total += len(raw)
            if total > _MAX_TOTAL:
                raise RuntimeError("Книга слишком большая: её содержимое не помещается в память.")

            soup = BeautifulSoup(raw, "html.parser")
            junk = soup.find_all(
                string=lambda s: isinstance(s, (Comment, Declaration, Doctype, ProcessingInstruction))
            )
            for node in junk:
                node.extract()
            # картинки лежат внутри архива, ссылки на них в Markdown были бы битыми
            for tag in soup(["img", "svg", "script", "style"]):
                tag.decompose()
            body = soup.body if soup.body is not None else soup
            if body.get_text(strip=True):
                chapters.append("<div>" + body.decode_contents() + "</div>")

    text = ""
    if chapters:
        # главы склеиваются в одну HTML-страницу, её конвертирует сам MarkItDown
        page_html = "<html><body>\n" + "\n".join(chapters) + "\n</body></html>"
        with tempfile.TemporaryDirectory(prefix="mdconv_", ignore_cleanup_errors=True) as tmp:
            page = Path(tmp) / "book.html"
            page.write_text(page_html, encoding="utf-8")
            text = md.convert(str(page)).text_content.strip()

    # титульная страница книги обычно уже содержит название - не дублируем его
    if title and not text.lstrip("# ").startswith(title):
        text = ("# " + title + "\n\n" + text).strip()
    return text


# ---------------------------------------------------------------------------
# .odt
# ---------------------------------------------------------------------------

_ODF = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
}


def _q(prefix, name):
    return "{%s}%s" % (_ODF[prefix], name)


def _ws(text):
    return re.sub(r"[ \t\r\n]+", " ", text)


def _odt_to_markdown(path):
    with zipfile.ZipFile(path) as z:
        manifest = _read_member(z, "META-INF/manifest.xml", optional=True)
        if manifest and b"encryption-data" in manifest:
            raise RuntimeError(
                "Документ защищён паролем. Сохраните его без пароля и повторите попытку."
            )
        content = _parse_xml(_read_member(z, "content.xml"))
        roots = [content]
        styles = _read_member(z, "styles.xml", optional=True)
        if styles:
            roots.append(_parse_xml(styles))
    return _Odt(roots).convert(content)


class _Odt:
    # контейнеры, внутрь которых нужно заглянуть в поисках абзацев
    _CONTAINERS = {
        "section", "table-of-content", "alphabetical-index", "illustration-index",
        "object-index", "table-index", "user-index", "bibliography",
        "index-body", "index-title",
    }
    _SKIP_INLINE = {_q("text", "note"), _q("office", "annotation")}

    def __init__(self, roots):
        self.parents = {}    # имя стиля -> имя родительского стиля
        self.emphasis = {}   # имя стиля -> (жирный, курсив)
        self.list_kinds = {}  # имя стиля списка -> {уровень: "number"|"bullet"}
        self.blocks = []
        for root in roots:
            for st in root.iter(_q("style", "style")):
                name = st.get(_q("style", "name"))
                self.parents[name] = st.get(_q("style", "parent-style-name"))
                props = st.find(_q("style", "text-properties"))
                if name is None or props is None:
                    continue
                weight = props.get(_q("fo", "font-weight"), "")
                bold = weight == "bold" or (weight.isdigit() and int(weight) >= 600)
                italic = props.get(_q("fo", "font-style"), "") in ("italic", "oblique")
                if bold or italic:
                    self.emphasis[name] = (bold, italic)
            for ls in root.iter(_q("text", "list-style")):
                levels = {}
                for lv in ls:
                    try:
                        level = int(lv.get(_q("text", "level"), "1"))
                    except ValueError:
                        continue
                    number = lv.tag == _q("text", "list-level-style-number")
                    levels[level] = "number" if number else "bullet"
                self.list_kinds[ls.get(_q("style", "name"))] = levels

    def convert(self, content):
        body = content.find(_q("office", "body"))
        text = body.find(_q("office", "text")) if body is not None else None
        if text is not None:
            self._blocks(text)
        return _join_blocks(self.blocks)

    # --- блоки -------------------------------------------------------------

    def _blocks(self, parent):
        for el in parent:
            tag = el.tag
            if tag == _q("text", "h"):
                s = self._inline(el, plain=True).strip().replace("\n", " ")
                if s:
                    try:
                        level = int(el.get(_q("text", "outline-level"), "1"))
                    except ValueError:
                        level = 1
                    self.blocks.append(("p", "#" * min(max(level, 1), 6) + " " + s))
            elif tag == _q("text", "p"):
                s = self._inline(el).strip()
                if s:
                    level = self._style_heading_level(el.get(_q("text", "style-name")))
                    if level:
                        s = "#" * level + " " + s.replace("\n", " ")
                    self.blocks.append(("p", s))
            elif tag == _q("text", "list"):
                start = len(self.blocks)
                self._list(el, 0, None)
                if len(self.blocks) > start:
                    self.blocks[start] = ("lis", self.blocks[start][1])
            elif tag == _q("table", "table"):
                table = self._table(el)
                if table:
                    self.blocks.append(("p", table))
            elif tag.startswith("{%s}" % _ODF["text"]) and tag.split("}")[1] in self._CONTAINERS:
                self._blocks(el)

    def _style_heading_level(self, style):
        """Абзац со стилем "Заголовок N" (или "Title") - это заголовок, даже если он text:p."""
        for _ in range(10):
            if style == "Title":
                return 1
            m = re.fullmatch(r"Heading_20_(\d{1,2})", style or "")
            if m:
                return min(max(int(m.group(1)), 1), 6)  # в Markdown заголовков глубже 6 нет
            style = self.parents.get(style)
            if not style:
                break
        return None

    def _list(self, el, depth, inherited_style):
        style = el.get(_q("text", "style-name")) or inherited_style
        kind = self.list_kinds.get(style, {}).get(depth + 1, "bullet")
        indent = "   " * depth
        number = 1
        for item in el:
            if item.tag not in (_q("text", "list-item"), _q("text", "list-header")):
                continue
            first = True
            for child in item:
                if child.tag in (_q("text", "p"), _q("text", "h")):
                    s = self._inline(child, plain=child.tag == _q("text", "h"))
                    s = s.strip().replace("\n", " ")
                    if not s:
                        continue
                    if first:
                        marker = "%d. " % number if kind == "number" else "- "
                        self.blocks.append(("li", indent + marker + s))
                        first = False
                    else:
                        self.blocks.append(("li", indent + "   " + s))
                elif child.tag == _q("text", "list"):
                    self._list(child, depth + 1, style)
            if item.tag == _q("text", "list-item"):
                number += 1

    def _rows(self, el):
        for child in el:
            if child.tag == _q("table", "table-row"):
                yield child
            elif child.tag in (_q("table", "table-header-rows"),
                               _q("table", "table-row-group"),
                               _q("table", "table-rows")):
                yield from self._rows(child)

    @staticmethod
    def _repeat(el, attr):
        try:
            return max(1, min(int(el.get(_q("table", attr), "1")), 20))
        except ValueError:
            return 1

    def _cell_text(self, cell):
        parts = []
        for p in cell.iter():
            if p.tag in (_q("text", "p"), _q("text", "h")):
                s = self._inline(p, plain=True).strip()
                if s:
                    parts.append(s)
        text = " ".join(parts).replace("\n", " ")
        return text.replace("|", "\\|")

    def _table(self, table):
        rows = []
        for tr in self._rows(table):
            cells = []
            for td in tr:
                if td.tag == _q("table", "table-cell"):
                    text = self._cell_text(td)
                elif td.tag == _q("table", "covered-table-cell"):
                    text = ""
                else:
                    continue
                cells.extend([text] * self._repeat(td, "number-columns-repeated"))
            while cells and not cells[-1]:
                cells.pop()
            if cells:
                rows.extend([cells] * self._repeat(tr, "number-rows-repeated"))
        return _md_table(rows)

    # --- текст внутри абзаца ----------------------------------------------

    def _inline(self, el, plain=False):
        out = [_esc(_ws(el.text))] if el.text else []
        for ch in el:
            tag = ch.tag
            if tag == _q("text", "span"):
                s = self._inline(ch, plain)
                out.append(s if plain else self._emphasize(s, ch.get(_q("text", "style-name"))))
            elif tag == _q("text", "a"):
                s = self._inline(ch, plain)
                href = _safe_href(ch.get(_q("xlink", "href")))
                if href and s.strip():
                    label = s.replace("[", "\\[").replace("]", "\\]")
                    out.append("[%s](%s)" % (label, href))
                else:
                    out.append(s)
            elif tag == _q("text", "s"):
                try:
                    out.append(" " * int(ch.get(_q("text", "c"), "1")))
                except ValueError:
                    out.append(" ")
            elif tag == _q("text", "tab"):
                out.append(" ")
            elif tag == _q("text", "line-break"):
                out.append("\n")
            elif tag in self._SKIP_INLINE or tag.startswith("{%s}" % _ODF["draw"]):
                pass  # сноски, комментарии, картинки и фигуры
            else:
                out.append(self._inline(ch, plain))
            if ch.tail:
                out.append(_esc(_ws(ch.tail)))
        return "".join(out)

    def _emphasize(self, text, style):
        bold, italic = self.emphasis.get(style, (False, False))
        core = text.strip()
        if not core or not (bold or italic):
            return text
        mark = "***" if bold and italic else "**" if bold else "*"
        lead = text[: len(text) - len(text.lstrip())]
        trail = text[len(text.rstrip()):]
        return f"{lead}{mark}{core}{mark}{trail}"


# ---------------------------------------------------------------------------
# .rtf (встроенный разборщик: абзацы, простые списки и таблицы, без форматирования)
# ---------------------------------------------------------------------------

_RTF_TOKEN = re.compile(
    r"""
      \\'(?P<hex>[0-9a-fA-F]{2})
    | \\(?P<word>[a-zA-Z]{1,32})(?P<num>-?\d{1,10})?[ ]?
    | \\(?P<sym>[^a-zA-Z0-9'])
    | (?P<open>\{)
    | (?P<close>\})
    | (?P<text>[^\\{}]+)
    """,
    re.X | re.S,
)

# группы с этими "управляющими словами" содержат не текст документа
_RTF_SKIP = {
    "colortbl", "stylesheet", "info", "pict", "object", "objdata",
    "header", "footer", "headerl", "headerr", "headerf",
    "footerl", "footerr", "footerf", "footnote", "themedata", "colorschememapping",
    "datastore", "latentstyles", "listtable", "listoverridetable", "rsidtbl",
    "generator", "xmlnstbl", "fldinst", "revtbl", "filetbl", "pgptbl",
    "listtext", "pntext", "private", "mmathpr", "wgrffmtfilter", "shpinst",
    "bkmkstart", "bkmkend", "nonshppict",
}

_RTF_CHARS = {
    "bullet": "\u2022", "endash": "\u2013", "emdash": "\u2014",
    "lquote": "\u2018", "rquote": "\u2019", "ldblquote": "\u201c", "rdblquote": "\u201d",
    "enspace": " ", "emspace": " ", "qmspace": " ", "tab": " ", "line": "\n",
}

_RTF_CODEPAGES = {"pc": "cp437", "pca": "cp850", "mac": "mac_roman"}

# \fcharsetN в таблице шрифтов -> кодировка байтов \'hh, набранных этим шрифтом.
# 0 (ANSI), 1 (по умолчанию) и 2 (Symbol) не указаны: для них берётся кодировка документа.
_RTF_CHARSETS = {
    77: "mac_roman", 128: "cp932", 129: "cp949", 134: "gbk", 136: "cp950",
    161: "cp1253", 162: "cp1254", 163: "cp1258", 177: "cp1255", 178: "cp1256",
    186: "cp1257", 204: "cp1251", 222: "cp874", 238: "cp1250",
}


def _rtf_to_markdown(data):
    return _Rtf().convert(data.decode("latin-1"))


class _Rtf:
    def __init__(self):
        self.blocks = []
        self.cur = []          # куски текста текущего абзаца или ячейки
        self.row = []          # ячейки текущей строки таблицы
        self.table = []        # строки текущей таблицы
        self.in_table = False
        self.list_level = None
        self.pending = bytearray()  # байты \'hh, ещё не превращённые в символы
        self.codepage = "cp1252"
        self.font_cp = {}      # номер шрифта -> кодировка (из таблицы шрифтов)
        self.font = None       # текущий шрифт
        self.default_font = None
        self.in_fonttbl = False
        self.font_def = None   # шрифт, который сейчас описывается в таблице шрифтов
        self.skip = False
        self.uc = 1            # сколько символов после \uN - запасной вариант
        self.skip_n = 0
        self.stack = []

    def convert(self, text):
        pos, size = 0, len(text)
        while pos < size:
            m = _RTF_TOKEN.match(text, pos)
            if m is None:
                pos += 1
                continue
            pos = m.end()
            if m.group("hex") is not None:
                if self.skip_n:
                    self.skip_n -= 1
                elif not self.skip:
                    self.pending.append(int(m.group("hex"), 16))
                continue
            self._flush_bytes()
            if m.group("open") is not None:
                self.stack.append((self.skip, self.uc, self.in_fonttbl, self.font))
            elif m.group("close") is not None:
                if self.stack:
                    self.skip, self.uc, self.in_fonttbl, self.font = self.stack.pop()
                self.skip_n = 0
            elif m.group("text") is not None:
                s = m.group("text").replace("\r", "").replace("\n", "")
                if self.skip_n:
                    dropped = min(self.skip_n, len(s))
                    s, self.skip_n = s[dropped:], self.skip_n - dropped
                self._add(s)
            elif m.group("sym") is not None:
                self._symbol(m.group("sym"))
            else:
                word, num = m.group("word"), m.group("num")
                self._word(word, int(num) if num is not None else None)
                if word == "bin" and num:  # бинарные данные - пропускаем как есть
                    pos += int(num)
        self._flush_bytes()
        self._end_paragraph(force=True)
        self._flush_table()
        return _join_blocks(self.blocks)

    # --- токены ------------------------------------------------------------

    def _symbol(self, c):
        if c in "\\{}":
            self._add(c)
        elif c == "~":
            self._add(" ")
        elif c == "_":
            self._add("-")
        elif c == "*":
            self.skip = True  # необязательное назначение: безопаснее пропустить
        elif c in "\r\n":
            self._end_paragraph()

    def _word(self, word, n):
        if self.in_fonttbl:
            # из таблицы шрифтов нужна только кодировка каждого шрифта
            if word == "f" and n is not None:
                self.font_def = n
            elif word == "fcharset" and n in _RTF_CHARSETS:
                self.font_cp[self.font_def] = _RTF_CHARSETS[n]
            elif word == "cpg" and n and self._known_codec(f"cp{n}"):
                self.font_cp[self.font_def] = f"cp{n}"
            return
        if word == "fonttbl":
            self.in_fonttbl = True
            self.skip = True
            return
        if word.lower() in _RTF_SKIP:
            self.skip = True
            return
        if self.skip:
            return
        if word == "u" and n is not None:
            if n < 0:
                n += 65536
            # код вне Юникода бывает только в повреждённых файлах
            self._add(chr(n) if 0 <= n <= 0x10FFFF else "\ufffd")
            self.skip_n = self.uc
        elif word == "uc":
            self.uc = 1 if n is None else max(0, min(n, 16))
        elif word == "deff" and n is not None:
            self.default_font = n
            if self.font is None:
                self.font = n
        elif word == "f" and n is not None:
            self.font = n
        elif word == "plain":
            self.font = self.default_font
        elif word == "ansicpg" and n:
            self._set_codepage(f"cp{n}")
        elif word in _RTF_CODEPAGES:
            self._set_codepage(_RTF_CODEPAGES[word])
        elif word in ("par", "sect"):
            self._end_paragraph()
        elif word in ("cell", "nestcell"):
            self._end_cell()
        elif word in ("row", "nestrow"):
            self._end_row()
        elif word == "intbl":
            self.in_table = True
        elif word == "pard":
            self.in_table = False
            self.list_level = None
        elif word == "ls":
            if n != 0 and self.list_level is None:
                self.list_level = 0
        elif word == "ilvl" and n is not None:
            self.list_level = n
        elif word in _RTF_CHARS:
            self._add(_RTF_CHARS[word])

    @staticmethod
    def _known_codec(name):
        try:
            codecs.lookup(name)
            return True
        except LookupError:
            return False

    def _set_codepage(self, name):
        if self._known_codec(name):
            self.codepage = name

    def _flush_bytes(self):
        if self.pending:
            data = bytes(self.pending)
            self.pending.clear()
            codepage = self.font_cp.get(self.font, self.codepage)
            self._add(data.decode(codepage, errors="replace"))

    def _add(self, s):
        if s and not self.skip:
            self.cur.append(s)

    # --- абзацы и таблицы --------------------------------------------------

    @staticmethod
    def _clean(text):
        text = text.replace("\u00a0", " ")
        try:  # склеиваем суррогатные пары (эмодзи приходят двумя \u)
            text = text.encode("utf-16", "surrogatepass").decode("utf-16", "replace")
        except UnicodeError:
            pass
        text = re.sub(r"[ \t\f\v]+", " ", text)
        return "\n".join(line.strip() for line in text.split("\n")).strip()

    def _end_paragraph(self, force=False):
        text = "".join(self.cur)
        self.cur = []
        if self.in_table and not force:
            if text.strip():
                self.cur = [text, " "]  # несколько абзацев в одной ячейке
            return
        text = _esc(self._clean(text))
        self._flush_table()
        if not text:
            return
        if self.list_level is not None:
            self.blocks.append(("li", "  " * self.list_level + "- " + text.replace("\n", " ")))
        else:
            self.blocks.append(("p", text))

    def _end_cell(self):
        text = _esc(self._clean("".join(self.cur)))
        self.cur = []
        self.row.append(text.replace("\n", " ").replace("|", "\\|"))

    def _end_row(self):
        if self.cur:
            self._end_cell()
        if self.row:
            self.table.append(self.row)
        self.row = []
        self.in_table = False

    def _flush_table(self):
        if self.table:
            table = _md_table(self.table)
            if table:
                self.blocks.append(("p", table))
            self.table = []

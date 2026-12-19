"""
Функции получения мета-информации о файлах.

Правило: для расширения <ext> есть функция get_<ext>(path), которая
возвращает словарь {поле: значение}. У каждой функции есть атрибут .attr —
список полей, которые она может заполнить (из них строится таблица в БД).
"""
import os.path
import re
from datetime import datetime

from PIL import Image, ExifTags
from hachoir.parser import createParser
from hachoir.metadata import extractMetadata
import docx
import openpyxl
import pptx
from pypdf import PdfReader
from striprtf.striprtf import rtf_to_text
from bs4 import BeautifulSoup
from charset_normalizer import from_path


def fields(*names):
    """Декоратор: записывает список полей функции в атрибут .attr"""
    def wrap(func):
        func.attr = list(names)
        return func
    return wrap


def _dt(value):
    """Приводит дату к строке 'ГГГГ-ММ-ДД ЧЧ:ММ:СС' (или None)."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    return str(value)


def _text_stats(text):
    """Общая статистика по тексту: строки, слова, символы."""
    return {
        "lines": len(text.splitlines()),
        "words": len(text.split()),
        "chars": len(text),
    }


# ---------------------------------------------------------------- Общее

@fields("path", "name", "ext", "size", "mtime", "ctime")
def get_default(path):
    """Поля, которые есть у любого файла."""
    return {
        "path": path,
        "name": os.path.basename(path),
        "ext": os.path.splitext(path)[1][1:].lower(),
        "size": os.path.getsize(path),
        "mtime": _dt(datetime.fromtimestamp(os.path.getmtime(path))),
        "ctime": _dt(datetime.fromtimestamp(os.path.getctime(path))),
    }


@fields()
def get_unknown(path):
    """Для неизвестных расширений — ничего сверх общих полей."""
    return {}


# ---------------------------------------------------------------- Изображения
# Библиотека: Pillow

@fields("width", "height", "color_mode", "img_format", "frames",
        "camera_make", "camera_model", "date_taken")
def get_jpg(path):
    with Image.open(path) as im:
        res = {
            "width": im.width,
            "height": im.height,
            "color_mode": im.mode,
            "img_format": im.format,
            "frames": getattr(im, "n_frames", 1),  # у gif/webp кадров может быть много
        }
        exif = im.getexif()
        if exif:
            tags = {ExifTags.TAGS.get(k, k): v for k, v in exif.items()}
            # дата съёмки лежит во вложенном блоке EXIF (0x8769)
            sub = {ExifTags.TAGS.get(k, k): v
                   for k, v in exif.get_ifd(0x8769).items()}
            res["camera_make"] = tags.get("Make")
            res["camera_model"] = tags.get("Model")
            res["date_taken"] = sub.get("DateTimeOriginal") or tags.get("DateTime")
    return res


# у всех картинок один и тот же набор полей
get_jpeg = get_png = get_gif = get_webp = get_jpg


# ---------------------------------------------------------------- Видео
# Библиотека: hachoir (чистый Python, ничего доустанавливать не нужно)

@fields("width", "height", "duration_sec", "frame_rate",
        "mime_type", "producer", "creation_date")
def get_mp4(path):
    parser = createParser(path)
    if parser is None:
        return {}
    with parser:
        meta = extractMetadata(parser)
    if meta is None:
        return {}

    # у mkv/webm часть полей лежит не в общем блоке, а в блоке видеопотока
    blocks = [meta] + list(meta.iterGroups()) if hasattr(meta, "iterGroups") else [meta]

    def take(key):
        for block in blocks:
            if block.has(key):
                return block.get(key)
        return None

    duration = take("duration")
    created = take("creation_date")
    if created is not None and created.year < 1971:  # 1904-01-01 = «дата не задана»
        created = None
    return {
        "width": take("width"),
        "height": take("height"),
        "duration_sec": round(duration.total_seconds(), 2) if duration else None,
        "frame_rate": take("frame_rate"),
        "mime_type": take("mime_type"),
        "producer": take("producer"),
        "creation_date": _dt(created),
    }


get_mkv = get_mov = get_avi = get_webm = get_mp4


# ---------------------------------------------------------------- Офис
# Библиотеки: python-docx, openpyxl, python-pptx.
# У всех трёх форматов одинаковые «свойства документа» (core properties).

def _core(props):
    return {
        # в openpyxl автор называется creator, в docx/pptx — author
        "author": getattr(props, "author", None) or getattr(props, "creator", None),
        "title": props.title or None,
        "last_modified_by": props.last_modified_by or None,
        "created": _dt(props.created),
        "modified": _dt(props.modified),
    }


OFFICE = ("author", "title", "last_modified_by", "created", "modified")


@fields(*OFFICE, "paragraphs", "tables", "words", "chars")
def get_docx(path):
    d = docx.Document(path)
    text = "\n".join(p.text for p in d.paragraphs)
    res = _core(d.core_properties)
    res.update({
        "paragraphs": len(d.paragraphs),
        "tables": len(d.tables),
        "words": len(text.split()),
        "chars": len(text),
    })
    return res


@fields(*OFFICE, "sheets", "sheet_names", "max_rows", "max_cols")
def get_xlsx(path):
    wb = openpyxl.load_workbook(path, read_only=True)
    res = _core(wb.properties)
    res.update({
        "sheets": len(wb.sheetnames),
        "sheet_names": ", ".join(wb.sheetnames),
        "max_rows": max((ws.max_row or 0) for ws in wb.worksheets),
        "max_cols": max((ws.max_column or 0) for ws in wb.worksheets),
    })
    wb.close()
    return res


@fields(*OFFICE, "slides")
def get_pptx(path):
    p = pptx.Presentation(path)
    res = _core(p.core_properties)
    res["slides"] = len(p.slides)
    return res


# ---------------------------------------------------------------- Текст
# Библиотеки: charset-normalizer (кодировка), striprtf (rtf → текст)

@fields("encoding", "lines", "words", "chars")
def get_txt(path):
    best = from_path(path).best()
    if best is None:  # не текст или пустой файл
        return {"encoding": None}
    res = {"encoding": best.encoding}
    res.update(_text_stats(str(best)))
    return res


def _decode_rtf(raw):
    """Байты rtf-файла -> строка.
    Сначала пробуем utf-8, затем кодировку, указанную в самом файле
    (\\ansicpg1251 — русская Windows, \\ansicpg1252 — западная), затем cp1251."""
    encodings = ["utf-8"]
    declared = re.search(rb"\\ansicpg(\d+)", raw)
    if declared:
        encodings.append("cp" + declared.group(1).decode())
    encodings.append("cp1251")
    for encoding in encodings:
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):  # не подошла или неизвестна
            continue
    return raw.decode("cp1251", errors="replace")


@fields("lines", "words", "chars")
def get_rtf(path):
    with open(path, "rb") as f:
        text = rtf_to_text(_decode_rtf(f.read()), errors="replace")
    return _text_stats(text)


# ---------------------------------------------------------------- PDF
# Библиотека: pypdf

@fields("pages", "author", "title", "pdf_producer", "pdf_creator",
        "created", "modified", "encrypted")
def get_pdf(path):
    r = PdfReader(path)
    m = r.metadata or {}

    def take(key):
        value = m.get(key)
        return str(value) if value is not None else None

    res = {
        "pages": len(r.pages),
        "encrypted": int(r.is_encrypted),
        "author": take("/Author"),
        "title": take("/Title"),
        "pdf_producer": take("/Producer"),
        "pdf_creator": take("/Creator"),
    }
    # даты в pdf хранятся строкой вида D:20261201120000, pypdf их разбирает
    try:
        res["created"] = _dt(m.creation_date)
        res["modified"] = _dt(m.modification_date)
    except Exception:
        pass
    return res


# ---------------------------------------------------------------- HTML
# Библиотека: beautifulsoup4

@fields("title", "lang", "charset", "description", "author",
        "links", "images", "words")
def get_html(path):
    with open(path, "rb") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    def meta(name):
        tag = soup.find("meta", attrs={"name": name})
        return tag.get("content") if tag else None

    charset_tag = soup.find("meta", charset=True)
    html_tag = soup.find("html")
    return {
        "title": soup.title.string.strip() if soup.title and soup.title.string else None,
        "lang": html_tag.get("lang") if html_tag else None,
        "charset": charset_tag.get("charset") if charset_tag else None,
        "description": meta("description"),
        "author": meta("author"),
        "links": len(soup.find_all("a")),
        "images": len(soup.find_all("img")),
        "words": len(soup.get_text(" ").split()),
    }


get_htm = get_html

"""
ДЗ 2. Веб-интерфейс Скрепыша++ (Flask).

Показывает сведения о файлах из базы sp.sqlite3, которую в ДЗ 1
заполняет Летописец (python sp.py). Само приложение базу только читает.

Запуск: python app.py, затем открыть http://127.0.0.1:8080
"""
import os
import sqlite3
import unicodedata
from contextlib import closing

from flask import Flask, render_template, request

from letopisets import Letopisets

# Полный путь к базе: приложение найдёт её, из какой бы папки его ни запустили
DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sp.sqlite3")
TABLE = Letopisets.TABLE

app = Flask(__name__)


# ---------------------------------------------------------------- Задача 1: база

def connect():
    """Открывает базу только для чтения (mode=ro)."""
    con = sqlite3.connect(f"file:{DB_PATH}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row  # к полям строки можно обращаться по имени
    return con


def get_columns(con):
    """Список полей таблицы. Берём из самой базы, а не пишем вручную."""
    return [row["name"] for row in con.execute(f"PRAGMA table_info({TABLE})")]


# ---------------------------------------------------------------- Задачи 2-4: сводка

def count_files(con):
    """Задача 2: сколько всего файлов в базе."""
    return con.execute(f"SELECT COUNT(*) FROM {TABLE}").fetchone()[0]


def top_files(con, limit=10):
    """Задача 3: самые большие файлы, по убыванию размера."""
    return con.execute(
        f"SELECT name, path, size FROM {TABLE} ORDER BY size DESC LIMIT ?",
        (limit,),
    ).fetchall()


def count_by_ext(con):
    """Задача 4: сколько файлов каждого расширения."""
    return con.execute(
        f"SELECT ext, COUNT(*) AS n FROM {TABLE} GROUP BY ext ORDER BY n DESC, ext"
    ).fetchall()


# ---------------------------------------------------------------- Задача 5: поиск

def search_files(con, field, value):
    """Поиск по точному совпадению значения в выбранном поле.

    Защита от SQL-инъекций:
    - имя поля нельзя передать через «?», поэтому оно сверяется со списком
      настоящих полей таблицы; всё остальное отклоняется;
    - значение передаётся отдельно от запроса, через «?».
    """
    if field not in get_columns(con):
        raise ValueError("Такого поля в таблице нет.")

    # Буквы «й» и «ё» macOS может хранить в именах файлов как два символа.
    # На вид это то же самое слово, поэтому ищем оба варианта записи.
    nfc = unicodedata.normalize("NFC", value)
    nfd = unicodedata.normalize("NFD", value)

    # CAST нужен, потому что из формы всегда приходит текст,
    # а размер, ширина и т. п. лежат в базе числами.
    return con.execute(
        f'SELECT name, path, size, "{field}" AS found FROM {TABLE} '
        f'WHERE CAST("{field}" AS TEXT) IN (?, ?, ?) ORDER BY path',
        (value, nfc, nfd),
    ).fetchall()


# ---------------------------------------------------------------- Страница

@app.template_filter("filesize")
def filesize(size):
    """1536 -> '1.5 КБ'"""
    if size is None:
        return "—"
    for unit in ("Б", "КБ", "МБ", "ГБ"):
        if size < 1024 or unit == "ГБ":
            return f"{size} Б" if unit == "Б" else f"{size:.1f} {unit}"
        size /= 1024


@app.route("/")
def index():
    field = request.args.get("field", "name")
    value = request.args.get("value")  # None, если форму ещё не отправляли
    results, message = None, None

    try:
        with closing(connect()) as con:
            data = {
                "total": count_files(con),
                "top": top_files(con),
                "extensions": count_by_ext(con),
                "columns": get_columns(con),
            }
            if value == "":
                message = "Введите значение для поиска."
            elif value is not None:
                try:
                    results = search_files(con, field, value)
                except ValueError as e:
                    message = str(e)
    except sqlite3.OperationalError as e:
        # нет файла базы или таблица создана старой версией программы
        return render_template("index.html", db_error=str(e)), 500

    return render_template("index.html", field=field, value=value,
                           results=results, message=message, **data)


if __name__ == "__main__":
    app.run(port=8080)

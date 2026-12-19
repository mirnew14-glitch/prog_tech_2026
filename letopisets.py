"""
Летописец: берёт мета-информацию о файлах и записывает её в базу sqlite3.
"""
import os
import sqlite3

from tqdm import tqdm

import info
from vseved import Vseved


class Letopisets:
    TABLE = "letopis"

    def __init__(self, db_path="sp.sqlite3"):
        self.db_path = db_path
        self.columns = self._collect_columns()

    # ------------------------------------------------------------ подготовка

    def _collect_columns(self):
        """Собирает все поля из атрибутов .attr функций get_* в info.py.
        Общие поля (path, name, ...) идут первыми, остальные — по алфавиту."""
        default = list(dict.fromkeys(info.get_default.attr))
        other = set()
        for name in dir(info):
            if name.startswith("get_"):
                other.update(getattr(getattr(info, name), "attr", []))
        return default + sorted(other - set(default))

    # ------------------------------------------------------------ сбор данных

    def get_info(self, path):
        """Мета-информация об одном файле: общие поля + поля по типу файла.
        Любая ошибка попадает в поле error и не останавливает программу."""
        # то, что известно о файле, даже если открыть его не удастся
        result = {"path": path, "name": os.path.basename(path)}
        try:
            result.update(info.get_default(path))
            func = getattr(info, f"get_{result['ext']}", info.get_unknown)
            result.update(func(path))
        except Exception as e:
            result["error"] = f"{type(e).__name__}: {e}"
        return {key: self._clean(value) for key, value in result.items()}

    @staticmethod
    def _clean(value):
        """Готовит значение к записи в БД."""
        if value is None or isinstance(value, float):
            return value
        if isinstance(value, int) and abs(value) < 2 ** 63:  # больше sqlite не хранит
            return value
        # испорченные символы заменяем на «?», иначе sqlite откажется их писать
        text = str(value).encode("utf-8", errors="replace").decode("utf-8")
        # пустая строка (или одни пробелы) -> None, чтобы в БД был NULL
        return text if text.strip() else None

    def collect(self, data_dir):
        """Обходит папку и собирает мета-информацию обо всех файлах."""
        files = list(Vseved().provedi(data_dir))
        return [self.get_info(f) for f in tqdm(files)]

    # ------------------------------------------------------------ база данных

    def save(self, records):
        """Каждый раз заново создаёт таблицу и записывает в неё все записи.
        В таблице одна строка на файл; поля, которых у файла нет, = NULL."""
        columns = self.columns + ["error"]
        con = sqlite3.connect(self.db_path)
        cur = con.cursor()
        cur.execute(f"DROP TABLE IF EXISTS {self.TABLE};")
        cur.execute(f"CREATE TABLE {self.TABLE} ("
                    "id INTEGER PRIMARY KEY AUTOINCREMENT, "
                    + ", ".join(columns) + ");")

        placeholders = ", ".join("?" for _ in columns)
        rows = [tuple(r.get(c) for c in columns) for r in records]
        cur.executemany(
            f"INSERT INTO {self.TABLE} ({', '.join(columns)}) VALUES ({placeholders});",
            rows,
        )
        con.commit()
        con.close()
        return len(rows)

    def run(self, data_dir):
        """Всё вместе: собрать и сохранить."""
        records = self.collect(data_dir)
        return self.save(records)

    # ------------------------------------------------------------ проверка

    def check(self):
        """Печатает, что лежит в базе, чтобы убедиться, что всё сохранилось."""
        con = sqlite3.connect(self.db_path)
        cur = con.cursor()
        total = cur.execute(f"SELECT COUNT(*) FROM {self.TABLE}").fetchone()[0]
        print(f"В базе {total} записей.")
        print("По типам файлов:")
        for ext, n in cur.execute(
                f"SELECT ext, COUNT(*) FROM {self.TABLE} GROUP BY ext ORDER BY ext"):
            print(f"  {ext}: {n}")
        errors = cur.execute(
            f"SELECT path, error FROM {self.TABLE} WHERE error IS NOT NULL").fetchall()
        print(f"Файлов с ошибками чтения: {len(errors)}")
        for path, err in errors:
            print(f"  {path}: {err}")
        con.close()
        return total

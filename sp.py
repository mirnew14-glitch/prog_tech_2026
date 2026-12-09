"""
Контроллер Скрепыша++: только вызывает методы Летописца.
"""
from time import time

import settings
from intro import intro
from letopisets import Letopisets


start = time()
intro()

letopisets = Letopisets("sp.sqlite3")
count = letopisets.run(settings.DATADIR)
letopisets.check()

print(f"Итого обработано: {count} файлов.")
print(f"Время работы: {time() - start:.2f} секунд.")

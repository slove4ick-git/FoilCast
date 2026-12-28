"""Оновлення файла «Заявки та оплати» з командного рядка (те саме, що кнопка «Оновити файл заявок…» у програмі).

Запуск: python tools/build_zayavky_file.py ВХІД.xlsx ВИХІД.xlsx [--rows 300]
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from foilcast.engine.zayavky_file import *  # noqa: F401,F403,E402
from foilcast.engine.zayavky_file import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())

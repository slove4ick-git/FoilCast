"""Журнал: logs/foilcast_YYYYMMDD.log (повна діагностика). Користувачу — коротко українською."""
import datetime as dt
import logging
import os

from foilcast.engine.settings import app_root


def setup_logging():
    d = os.path.join(app_root(), "logs")
    try:
        os.makedirs(d, exist_ok=True)
        path = os.path.join(d, f"foilcast_{dt.date.today():%Y%m%d}.log")
        handler = logging.FileHandler(path, encoding="utf-8")
    except OSError:
        handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    root = logging.getLogger("foilcast")
    if not root.handlers:
        root.addHandler(handler)
    root.setLevel(logging.INFO)
    return root

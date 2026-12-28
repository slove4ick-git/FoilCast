"""FoilCast engine (SSOT). GUI і CLI викликають лише run_processing."""
APP_NAME = "FoilCast"
APP_TITLE = "Зведення ТМЦ: Залишки + Списано + Довідник + Заявки"
VERSION = "0.1.0"

from .processor import run_processing, ProcessingError, Cancelled  # noqa: E402

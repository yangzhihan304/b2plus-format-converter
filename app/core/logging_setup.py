"""日志：logs/app.log 轮转（约 1MB × 3），格式：时间 级别 [job] 消息。"""
from __future__ import annotations

import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent.parent
LOG_DIR = ROOT / "logs"
LOG_FILE = LOG_DIR / "app.log"

logger = logging.getLogger("fmtconv")


def setup() -> logging.Logger:
    if getattr(setup, "_done", False):
        return logger
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger.setLevel(logging.INFO)
    logger.propagate = False
    fmt = logging.Formatter("%(asctime)s %(levelname)s [%(job)s] %(message)s", "%Y-%m-%d %H:%M:%S")

    class _JobFilter(logging.Filter):
        def filter(self, record):
            if not hasattr(record, "job"):
                record.job = "-"
            return True

    fh = RotatingFileHandler(LOG_FILE, maxBytes=1024 * 1024, backupCount=3, encoding="utf-8")
    fh.setFormatter(fmt)
    fh.addFilter(_JobFilter())
    logger.addHandler(fh)

    class _MemHandler(logging.Handler):
        def emit(self, record):
            try:
                stored = getattr(logger, "records", None)
                if stored is not None:
                    stored.append(self.format(record))
                    del stored[:-5000]
            except Exception:
                pass

    if not hasattr(logger, "records"):
        logger.records = []
    mh = _MemHandler()
    mh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s", "%Y-%m-%d %H:%M:%S"))
    logger.addHandler(mh)
    setup._done = True
    return logger


def write(level: str, message: str) -> None:
    lg = setup()
    lvl = {"DEBUG": logging.DEBUG, "INFO": logging.INFO, "WARN": logging.WARNING,
           "WARNING": logging.WARNING, "ERROR": logging.ERROR}.get(str(level).upper(), logging.INFO)
    lg.log(lvl, str(message))

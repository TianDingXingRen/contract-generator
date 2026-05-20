"""Structured logging: file + console, rotating by date."""

import logging
import os
import sys

LOG_DIR = None
_logger = None


def setup_logging(log_dir=None, level=logging.INFO):
    global LOG_DIR, _logger
    LOG_DIR = log_dir or os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'logs')
    os.makedirs(LOG_DIR, exist_ok=True)

    fmt = logging.Formatter(
        '%(asctime)s [%(levelname)s] %(name)s: %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )

    _logger = logging.getLogger('contract_tool')
    _logger.setLevel(level)
    _logger.handlers.clear()

    file_handler = logging.FileHandler(
        os.path.join(LOG_DIR, 'app.log'), encoding='utf-8'
    )
    file_handler.setLevel(level)
    file_handler.setFormatter(fmt)
    _logger.addHandler(file_handler)

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.WARNING)
    console_handler.setFormatter(fmt)
    _logger.addHandler(console_handler)

    return _logger


def get_logger():
    if _logger is None:
        return setup_logging()
    return _logger

"""Application configuration loaded from config.json and environment variables."""

import json
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


class Config:
    HOST = '127.0.0.1'
    PORT = 5000
    DEBUG = False
    MAX_CONTENT_LENGTH_MB = 50
    CLEANUP_DAYS = 7
    RATE_LIMITS = {
        '/generate': (10, 60),
        '/generate-batch': (5, 60),
        '/template/upload-style': (20, 60),
    }
    RATE_LIMIT_DEFAULT = (30, 60)
    LOG_LEVEL = 'INFO'

    def __init__(self):
        self._load_file()
        self._load_env()

    def _load_file(self):
        config_path = os.path.join(BASE_DIR, 'config.json')
        if not os.path.isfile(config_path):
            return
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            for key in ('HOST', 'PORT', 'DEBUG', 'MAX_CONTENT_LENGTH_MB',
                        'CLEANUP_DAYS', 'LOG_LEVEL'):
                if key in data:
                    setattr(self, key, data[key])
            if 'RATE_LIMITS' in data and isinstance(data['RATE_LIMITS'], dict):
                self.RATE_LIMITS.update(data['RATE_LIMITS'])
            if 'RATE_LIMIT_DEFAULT' in data:
                self.RATE_LIMIT_DEFAULT = tuple(data['RATE_LIMIT_DEFAULT'])
        except (json.JSONDecodeError, TypeError, ValueError):
            pass

    def _load_env(self):
        for key in ('HOST', 'PORT', 'DEBUG', 'MAX_CONTENT_LENGTH_MB',
                    'CLEANUP_DAYS', 'LOG_LEVEL'):
            env_val = os.environ.get(f'CT_{key}')
            if env_val is None:
                continue
            if key in ('PORT', 'MAX_CONTENT_LENGTH_MB', 'CLEANUP_DAYS'):
                try:
                    setattr(self, key, int(env_val))
                except ValueError:
                    pass
            elif key == 'DEBUG':
                setattr(self, key, env_val.lower() in ('1', 'true', 'yes'))
            else:
                setattr(self, key, env_val)


config = Config()

import io
import json
import os
import time
from datetime import datetime

import requests
import openpyxl
from openpyxl.utils import get_column_letter

API = "https://platform-api.max.ru"   # при сбоях соединения попробуйте https://platform-api.max.ru
DISK_API = "https://cloud-api.yandex.net/v1/disk"

MAX_TOKEN = os.environ["MAX_BOT_TOKEN"]
YA_TOKEN = os.environ["YANDEX_OAUTH_TOKEN"]
YADISK_PATH = os.environ["YADISK_PATH"]

DATA_DIR = os.getenv('DATA_DIR', '/app/data')
STATE_FILE = os.path.join(DATA_DIR, 'pending.json')

DISK_HEADERS = {"Authorization": f"OAuth {YA_TOKEN}"}

# Колонки листа «Табель»
COL_FIO = 2
COL_POS = 3
FIRST_DAY_COL = 4      # D = день 1
DAYS = 31
COL_TOTAL = FIRST_DAY_COL + DAYS          # AI — Итого часов
COL_PAY = COL_TOTAL + 1                   # AJ — Начислено
COL_ADV = COL_PAY + 1                     # AK — Аванс, руб.
COL_DUE = COL_ADV + 1                     # AL — К выплате, руб.
RATE_CELL = "B2"


def load_pending():
    try:
        with open(STATE_FILE, 'r', encoding='utf-8') as f:
            raw = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}
    # кортежи при сохранении становятся списками — вернём их на место
    out = {}
    for k, v in raw.items():

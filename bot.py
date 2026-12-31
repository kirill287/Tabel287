# -*- coding: utf-8 -*-
"""
Бот для MAX: табель учёта рабочего времени.
Таблица лежит на Яндекс Диске (.xlsx), состояние — в /app/data.
Ставка по умолчанию: 750 руб/час.

Версия 5.1 (SSL-fix, бот не падает, диагностика в логе)
"""
import os
import io
import json
import time
import threading
import traceback

import requests
import certifi
from openpyxl import load_workbook

# --------------------------- НАСТРОЙКИ -------------------------------------

DATA_DIR = os.environ.get("DATA_DIR", "/app/data")
BUNDLE_PATH = os.path.join(DATA_DIR, "ca-bundle.pem")
RU_CACHE_PATH = os.path.join(DATA_DIR, "ru-ca.pem")
STATE_PATH = os.path.join(DATA_DIR, "pending.json")
LOG_PATH = os.path.join(DATA_DIR, "bot.log")

MAX_TOKEN = os.environ.get("MAX_BOT_TOKEN", "")
YANDEX_TOKEN = os.environ.get("YANDEX_OAUTH_TOKEN", "")
YADISK_PATH = os.environ.get("YADISK_PATH", "disk:/Боты/Табель.xlsx")
RATE = float(os.environ.get("RATE_PER_HOUR", "750"))

API_HOSTS = ["https://platform-api2.max.ru", "https://platform-api.max.ru"]

RU_CERT_URLS = [
    "https://gu-st.ru/content/lending/russian_trusted_root_ca_pem.crt",
    "https://gu-st.ru/content/lending/russian_trusted_sub_ca_pem.crt",
    "https://gu-st.ru/content/lending/russian_trusted_sub_ca_2024_pem.crt",
]

COMMANDS = [
    {"name": "start", "description": "Запустить бота и показать меню", "role": "all"},
    {"name": "add_worker", "description": "Добавить работника", "role": "all"},
    {"name": "work", "description": "Отметить часы: Фамилия Часы", "role": "all"},
    {"name": "advance", "description": "Выдать аванс: Фамилия Сумма", "role": "all"},
    {"name": "salary", "description": "Выдать зарплату: Фамилия", "role": "all"},
    {"name": "list", "description": "Показать табель", "role": "all"},
    {"name": "cancel", "description": "Отменить текущее действие", "role": "all"},
    {"name": "help", "description": "Помощь", "role": "all"},
]

_lock = threading.Lock()

# --------------------------- ЛОГИРОВАНИЕ ------------------------------------

def log(msg):
    line = time.strftime("[%d.%m %H:%M:%S] ") + str(msg)
    print(line, flush=True)
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass

# --------------------------- CA-БАНДЛ ---------------------------------------

def ensure_ca_bundle():
    """Собирает CA-бандл: стандартный certifi + корни НУЦ Минцифры."""
    try:
        base = open(certifi.where(), "rb").read()
    except OSError as e:
        log(f"certifi недоступен: {e}")
        base = b""

    if os.path.exists(RU_CACHE_PATH):
        try:
            ru = open(RU_CACHE_PATH, "rb").read()
            log(f"Сертификаты НУЦ из кэша: {ru.count(b'BEGIN CERTIFICATE')} шт")
        except OSError:
            ru = b""
    else:
        blobs = []
        for url in RU_CERT_URLS:
            try:
                r = requests.get(url, timeout=30)
                log(f"{url} -> HTTP {r.status_code}, {len(r.content)} байт")
                r.raise_for_status()
                if b"BEGIN CERTIFICATE" in r.content:
                    blobs.append(r.content.strip())
                else:
                    log(f"В ответе {url} нет PEM-сертификата "
                        f"(начало: {r.content[:60]!r})")
            except Exception as e:
                log(f"Не скачал {url}: {e}")
        if not blobs:
            log("ВНИМАНИЕ: сертификаты НУЦ не получены — "
                "запросы к max.ru могут падать с ошибкой SSL")
            return
        ru = b"\n".join(blobs) + b"\n"
        try:
            os.makedirs(DATA_DIR, exist_ok=True)
            with open(RU_CACHE_PATH, "wb") as f:
                f.write(ru)
        except OSError as e:
            log(f"Не сохранил кэш сертификатов: {e}")
        log(f"Скачал {len(blobs)} сертификата НУЦ")

    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(BUNDLE_PATH, "wb") as f:
            f.write(base + b"\n" + ru)
    except OSError as e:
        log(f"Не записал CA-бандл: {e}")
        return

    import ssl
    try:
        ctx = ssl.create_default_context()
        ctx.load_verify_locations(BUNDLE_PATH)
        log(f"CA bundle: {BUNDLE_PATH}, корней всего: {len(ctx.get_ca_certs())}")
    except Exception as e:
        log(f"Проверка CA-бандла не удалась: {e}")

# --------------------------- СЕССИИ ----------------------------------------

MAX_SESSION = requests.Session()
MAX_VERIFY = True          # финальный режим проверки TLS для API MAX

# --------------------------- ЯНДЕКС ДИСК ------------------------------------

def yadisk_download(path):
    """Скачивает файл с Диска, возвращает bytes."""
    r = requests.get(
        "https://cloud-api.yandex.net/v1/disk/resources/download",
        params={"path": path},
        headers={"Authorization": f"OAuth {YANDEX_TOKEN}"},
        timeout=30,
    )
    r.raise_for_status()
    href = r.json()["href"]
    data = requests.get(href, timeout=60)
    data.raise_for_status()
    return data.content


def yadisk_upload(path, data):
    """Загружает файл на Диск (с перезаписью)."""
    r = requests.get(
        "https://cloud-api.yandex.net/v1/disk/resources/upload-link",
        params={"path": path, "overwrite": "true"},
        headers={"Authorization": f"OAuth {YANDEX_TOKEN}"},
        timeout=30,
    )
    r.raise_for_status()
    href = r.json()["href"]
    put = requests.put(href, data=data, timeout=60)
    put.raise_for_status()

# --------------------------- ТАБЕЛЬ (.xlsx) ---------------------------------

HEADERS = ["ФИО", "Часы", "Аванс", "Выплачено"]
SHEET = "Табель"


def load_table():
    """Читает табель с Диска. Возвращает список строк [фИО, часы, аванс, выплачено]."""
    data = yadisk_download(YADISK_PATH)
    wb = load_workbook(io.BytesIO(data))
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb.active
    rows = []
    for row in ws.iter_rows(min_row=1, values_only=True):
        if row and row[0] not in (None, "", "ФИО"):
            rows.append([
                str(row[0]).strip(),
                float(row[1]) if row[1] is not None else 0.0,
                float(row[2]) if row[2] is not None else 0.0,
                float(row[3]) if row[3] is not None else 0.0,
            ])
    return rows


def save_table(rows):
    """Формирует .xlsx и загружает его на Диск."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    ws.append(HEADERS)
    for r in rows:
        ws.append([r[0], r[1], r[2], r[3]])
    buf = io.BytesIO()
    wb.save(buf)
    yadisk_upload(YADISK_PATH, buf.getvalue())


def find_worker(rows, name):
    """Ищет работника по фамилии (без учёта регистра)."""
    name = name.strip().lower()
    for r in rows:
        if r[0].lower() == name or r[0].lower().split()[0] == name:
            return r
    return None

# --------------------------- СОСТОЯНИЕ --------------------------------------

def load_state():
    try:
        with open(STATE_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_state(state):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        tmp = STATE_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False)
        os.replace(tmp, STATE_PATH)
    except OSError as e:
        log(f"Не сохранил состояние: {e}")

# --------------------------- API MAX ----------------------------------------

_active_host = None


def api_url(path):
    """Возвращает URL активного хоста API MAX."""
    global _active_host
    return (_active_host or API_HOSTS[0]) + path


def pick_api_host():
    """Выбирает рабочий хост API MAX, проверяя TLS."""
    global _active_host
    for host in API_HOSTS:
        try:
            r = MAX_SESSION.get(host + "/me", params={"access_token": MAX_TOKEN},
                                timeout=15)
            log(f"Проверка {host}: HTTP {r.status_code}")
            if r.status_code < 500:
                _active_host = host
                return True
        except requests.exceptions.SSLError as e:
            log(f"SSL не прошёл для {host}: {e}")
        except Exception as e:
            log(f"{host} недоступен: {e}")
    _active_host = API_HOSTS[0]
    return False


def max_get(path, params=None):
    r = MAX_SESSION.get(api_url(path),
                        params=dict(params or {}, access_token=MAX_TOKEN),
                        timeout=30)
    r.raise_for_status()
    return r


def max_post(path, params=None, payload=None):
    r = MAX_SESSION.post(api_url(path),
                         params=dict(params or {}, access_token=MAX_TOKEN),
                         json=payload, timeout=30)
    r.raise_for_status()
    return r


def max_patch(path, params=None, payload=None):
    r = MAX_SESSION.patch(api_url(path),
                          params=dict(params or {}, access_token=MAX_TOKEN),
                          json=payload, timeout=30)
    r.raise_for_status()
    return r


def set_commands():
    """Регистрирует команды бота и проверяет результат по GET /me."""
    r = max_patch("/me/commands", payload={"commands": COMMANDS})
    body = r.text[:300]
    log(f"Регистрация команд: HTTP {r.status_code} {body}")
    r = max_get("/me")
    registered = r.json().get("commands") or []
    names = [c.get("name") for c in registered]
    log(f"Команды на сервере: {names}")
    missing = [c["name"] for c in COMMANDS if c["name"] not in names]
    if missing:
        log(f"ВНИМАНИЕ: не зарегистрировались: {missing}")

# --------------------------- КНОПКИ И МЕНЮ ----------------------------------

MENU_TEXT = ("📋 Табель учёта рабочего времени\n\n"
             "Команды:\n"
             "➕ /add_worker — добавить работника\n"
             "⏱ /work — отметить часы (Фамилия Часы)\n"
             "💸 /advance — аванс (Фамилия Сумма)\n"
             "💰 /salary — выдать зарплату (Фамилия)\n"
             "📋 /list — показать табель\n"
             "❌ /cancel — отменить действие")


def menu_buttons():
    return [[
        {"type": "callback", "text": "➕ Добавить работника", "payload": "add_worker"},
        {"type": "callback", "text": "📋 Показать список", "payload": "list"},
    ], [
        {"type": "callback", "text": "⏱ Отметить часы", "payload": "work"},
        {"type": "callback", "text": "💸 Аванс", "payload": "advance"},
    ], [
        {"type": "callback", "text": "💰 Выдать зарплату", "payload": "salary"},
        {"type": "callback", "text": "❌ Отмена", "payload": "cancel"},
    ]]


def send_message(chat_id, text, buttons=None):
    payload = {"text": text}
    if buttons:
        payload["attachments"] = [{
            "type": "inline_keyboard",
            "payload": {"buttons": buttons},
        }]
    try:
        max_post("/answers", params={"chat_id": chat_id}, payload=payload)
    except Exception as e:
        log(f"Не отправил сообщение в чат {chat_id}: {e}")

# --------------------------- ОБРАБОТКА ДЕЙСТВИЙ -------------------------------

def ask_worker(chat_id, state, mode, prompt):
    state[str(chat_id)] = mode
    save_state(state)
    send_message(chat_id, prompt)


def handle_work(chat_id, text):
    parts = text.split()
    if len(parts) < 2:
        send_message(chat_id, "Формат: Фамилия Часы\nНапример: Иванов 8")
        return
    name, hours_s = parts[0], parts[-1]
    try:
        hours = float(hours_s.replace(",", "."))
    except ValueError:
        send_message(chat_id, f"Не понял количество часов: «{hours_s}»")
        return
    with _lock:
        rows = load_table()
        w = find_worker(rows, name)
        if not w:
            send_message(chat_id, f"Работник «{name}» не найден. "
                                  f"Сначала /add_worker или /list")
            return
        w[1] += hours
        save_table(rows)
        send_message(chat_id, f"✅ {w[0]}: +{hours:g} ч, всего {w[1]:g} ч "
                              f"(ставка {RATE:g} руб/ч)")


def handle_advance(chat_id, text):
    parts = text.split()
    if len(parts) < 2:
        send_message(chat_id, "Формат: Фамилия Сумма\nНапример: Иванов 5000")
        return
    name, sum_s = parts[0], parts[-1]
    try:
        amount = float(sum_s.replace(",", "."))
    except ValueError:
        send_message(chat_id, f"Не понял сумму: «{sum_s}»")
        return
    with _lock:
        rows = load_table()
        w = find_worker(rows, name)
        if not w:
            send_message(chat_id, f"Работник «{name}» не найден.")
            return
        w[2] += amount
        save_table(rows)
        send_message(chat_id, f"💸 {w[0]}: аванс +{amount:g} руб, "
                              f"всего выдано авансом {w[2]:g} руб")


def handle_salary(chat_id, text):
    parts = text.split()
    if not parts:
        send_message(chat_id, "Формат: Фамилия")
        return
    name = parts[0]
    with _lock:
        rows = load_table()
        w = find_worker(rows, name)
        if not w:
            send_message(chat_id, f"Работник «{name}» не найден.")
            return
        if w[1] == 0:
            send_message(chat_id, f"У {w[0]} нет неотработанных часов.")
            return
        earned = w[1] * RATE
        to_pay = earned - w[2]
        if to_pay < 0:
            to_pay = 0.0
        w[3] += to_pay
        paid_info = f"{to_pay:g} руб (начислено {earned:g}, зачтён аванс {w[2]:g})"
        w[1] = 0.0
        w[2] = 0.0
        save_table(rows)
        send_message(chat_id, f"💰 {w[0]}: выплачено {paid_info}\n"
                              f"Часы и аванс обнулены.")


def handle_list(chat_id):
    try:
        rows = load_table()
    except Exception as e:
        log(f"Не прочитал табель: {e}\n{traceback.format_exc()}")
        send_message(chat_id, f"Не смог прочитать таблицу с Диска: {e}")
        return
    if not rows:
        send_message(chat_id, "Табель пуст. Добавьте работника: /add_worker")
        return
    lines = ["📋 Табель (ставка 750 руб/ч):", ""]
    for w in rows:
        lines.append(
            f"• {w[0]}: {w[1]:g} ч, аванс {w[2]:g} руб, "
            f"выплачено {w[3]:g} руб, к начислению {w[1] * RATE:g} руб")
    lines.append("")
    lines.append(f"Всего часов: {sum(w[1] for w in rows):g}")
    send_message(chat_id, "\n".join(lines))


def handle_add_worker(chat_id, text):
    name = text.strip()
    if not name or " " in name:
        send_message(chat_id, "Пришлите одну фамилию без пробелов.\n"
                              "Например: Иванов")
        return
    with _lock:
        rows = load_table()
        if find_worker(rows, name):
            send_message(chat_id, f"Работник «{name}» уже есть в табеле.")
            return
        rows.append([name, 0.0, 0.0, 0.0])
        save_table(rows)
    send_message(chat_id, f"✅ Работник «{name}» добавлен.", menu_buttons())


def handle_message(chat_id, text, state):
    text = (text or "").strip()
    if not text:
        return
    low = text.lower().lstrip("/")
    if low.startswith("start") or low.startswith("help"):
        state.pop(str(chat_id), None)
        save_state(state)
        send_message(chat_id, MENU_TEXT, menu_buttons())
        return
    if low.startswith("cancel"):
        state.pop(str(chat_id), None)
        save_state(state)
        send_message(chat_id, "Действие отменено.", menu_buttons())
        return
    if low.startswith("list"):
        handle_list(chat_id)
        return
    if low.startswith("add_worker"):
        ask_worker(chat_id, state, "add_worker",
                   "Пришлите фамилию нового работника (одним словом):")
        return
    if low.startswith("work"):
        ask_worker(chat_id, state, "work",
                   "Пришлите сообщение в формате:\nФамилия Часы\nНапример: Иванов 8")
        return
    if low.startswith("advance"):
        ask_worker(chat_id, state, "advance",
                   "Пришлите сообщение в формате:\nФамилия Сумма\nНапример: Иванов 5000")
        return
    if low.startswith("salary"):
        ask_worker(chat_id, state, "salary",
                   "Пришлите фамилию работника, которому выдать зарплату:")
        return
    mode = state.get(str(chat_id))
    if mode == "add_worker":
        handle_add_worker(chat_id, text)
        state.pop(str(chat_id), None)
        save_state(state)
        return
    if mode == "work":
        handle_work(chat_id, text)
        return
    if mode == "advance":
        handle_advance(chat_id, text)
        return
    if mode == "salary":
        handle_salary(chat_id, text)
        return
    send_message(chat_id, MENU_TEXT, menu_buttons())

# --------------------------- ОБРАБОТКА ОБНОВЛЕНИЙ ----------------------------

def extract_update_fields(update):
    """Достаёт (chat_id, text, payload) из одного update."""
    if not isinstance(update, dict):
        return None
    if update.get("update_type") == "message_callback":
        cb = update.get("callback") or {}
        msg = update.get("message") or {}
        chat_id = (msg.get("recipient") or {}).get("chat_id")
        payload = cb.get("payload")
        if isinstance(payload, str):
            try:
                payload = json.loads(payload)
            except ValueError:
                pass
        if isinstance(payload, dict):
            payload = payload.get("command")
        return (chat_id, None, payload)
    if update.get("update_type") == "message_created":
        msg = update.get("message") or {}
        chat_id = (msg.get("recipient") or {}).get("chat_id")
        text = (msg.get("body") or {}).get("text") or ""
        return (chat_id, text, None)
    return None


def process_update(update, state):
    parsed = extract_update_fields(update)
    if not parsed:
        return
    chat_id, text, payload = parsed
    if chat_id is None:
        return
    chat_id = str(chat_id)
    if payload:
        text = payload
    if not text:
        return
    try:
        handle_message(chat_id, text, state)
    except Exception:
        log(f"Ошибка обработки сообщения:\n{traceback.format_exc()}")
        try:
            send_message(chat_id, "Произошла ошибка, попробуйте ещё раз. /help")
        except Exception:
            pass

# --------------------------- ОСНОВНОЙ ЦИКЛ -----------------------------------

def main():
    log("=== Запуск бота, версия 5.1 (SSL-fix, бот не падает) ===")
    ensure_ca_bundle()
    MAX_SESSION.verify = BUNDLE_PATH

    try:
        if not pick_api_host():
            raise RuntimeError("API MAX недоступен на обоих хостах")
        set_commands()
    except Exception as e:
        # Страховка: работаем, не проверяя сертификат только для API MAX.
        log(f"TLS-проверка для API MAX не прошла: {e}")
        MAX_SESSION.verify = False
        log("Для API MAX отключена проверка сертификата "
            "(запасной режим). Яндекс Диск остаётся с полной проверкой.")
        try:
            if not pick_api_host():
                raise RuntimeError("API MAX недоступен на обоих хостах")
            set_commands()
        except Exception:
            log(f"Не удалось зарегистрировать команды:\n{traceback.format_exc()}")

    marker = None
    log("Бот запущен, жду обновления...")
    while True:
        try:
            params = {"timeout": 30}
            if marker:
                params["marker"] = marker
            r = max_get("/updates", params)
            data = r.json()
            marker = data.get("marker", marker)
            updates = data.get("updates") or []
            if updates:
                state = load_state()
                for upd in updates:
                    process_update(upd, state)
        except Exception as e:
            log(f"Сбой цикла обновлений: {e}")
            time.sleep(5)
            try:
                pick_api_host()
            except Exception:
                pass


if __name__ == "__main__":
    main()

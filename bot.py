"""
MAX-бот <-> табель учёта рабочего времени на Яндекс Диске (.xlsx).

Структура файла:
  Лист «Табель»:
    B2 — ставка за час, руб.
    B — ФИО, C — должность, D..AH — часы за дни (день 1 -> столбец D)
    AI — Итого часов (формула), AJ — Начислено (формула),
    AK — Аванс, руб. (пишет бот), AL — К выплате = AJ - AK (формула)
    последняя строка — ИТОГО
  Лист «Сотрудники»: ФИО | Должность | Телефон | Ставка
  Лист «Выплаты»: Дата и время | ФИО | Тип выплаты | Сумма | Комментарий

Установка:  pip install requests openpyxl certifi
Переменные окружения:
  MAX_BOT_TOKEN, YANDEX_OAUTH_TOKEN,
  YADISK_PATH — например disk:/Боты/Табель_2027-01.xlsx
  DATA_DIR — папка для состояния и CA-бандла (по умолчанию /app/data)
"""
import io
import json
import os
import time
from datetime import datetime

import certifi
import requests
import openpyxl
from openpyxl.utils import get_column_letter

API = "https://platform-api2.max.ru"   # при сбоях соединения попробуйте https://platform-api.max.ru
DISK_API = "https://cloud-api.yandex.net/v1/disk"

MAX_TOKEN = os.environ["MAX_BOT_TOKEN"]
YA_TOKEN = os.environ["YANDEX_OAUTH_TOKEN"]
YADISK_PATH = os.environ["YADISK_PATH"]

DATA_DIR = os.getenv("DATA_DIR", "/app/data")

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

RU_CERT_URLS = (
    "https://gu-st.ru/content/lending/russian_trusted_root_ca_pem.crt",
    "https://gu-st.ru/content/lending/russian_trusted_sub_ca_pem.crt",
    "https://gu-st.ru/content/lending/russian_trusted_sub_ca_2024_pem.crt",
)


def ensure_ca_bundle():
    """Собирает CA-бандл: стандартный certifi + корни НУЦ Минцифры."""
    bundle_path = os.path.join(DATA_DIR, "ca-bundle.pem")
    cache_path = os.path.join(DATA_DIR, "ru-ca.pem")

    try:
        base = open(certifi.where(), "rb").read()
    except OSError:
        base = b""

    if os.path.exists(cache_path):
        ru = open(cache_path, "rb").read()
    else:
        blobs = []
        for url in RU_CERT_URLS:
            try:
                r = requests.get(url, timeout=30)
                r.raise_for_status()
                if b"BEGIN CERTIFICATE" in r.content:
                    blobs.append(r.content.strip())
            except Exception as e:
                print(f"Не скачал {url}: {e}")
        if not blobs:
            print("ВНИМАНИЕ: сертификаты НУЦ не получены — "
                  "запросы к max.ru могут падать с ошибкой SSL")
            return
        ru = b"\n".join(blobs) + b"\n"
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(cache_path, "wb") as f:
            f.write(ru)

    os.makedirs(DATA_DIR, exist_ok=True)
    with open(bundle_path, "wb") as f:
        f.write(base + b"\n" + ru)
    os.environ["REQUESTS_CA_BUNDLE"] = bundle_path
    print("CA bundle:", bundle_path)


ensure_ca_bundle()


def load_pending():
    try:
        with open(os.path.join(DATA_DIR, "pending.json"), "r", encoding="utf-8") as f:
            raw = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}
    # кортежи при сохранении становятся списками — вернём их на место
    out = {}
    for k, v in raw.items():
        key = int(k)
        if isinstance(v, list):
            out[key] = (v[0], v[1])
        else:
            out[key] = v
    return out


def save_pending():
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(os.path.join(DATA_DIR, "pending.json"), "w", encoding="utf-8") as f:
        json.dump(pending, f, ensure_ascii=False)


def pending_pop(chat_id):
    pending.pop(chat_id, None)
    save_pending()


# pending: "worker" — добавление, "advance" — аванс,
# "salary" — выбор фамилии, ("salary_confirm", fio) — подтверждение выплаты
pending = load_pending()


def with_retry(func, *args, **kwargs):
    """Повтор при сбоях сети и лимитах API."""
    for attempt in range(5):
        try:
            return func(*args, **kwargs)
        except Exception as e:
            if attempt == 4:
                raise
            wait = 2 ** attempt
            print(f"Ошибка {e}, повтор через {wait} с")
            time.sleep(wait)


# ---------- Файл на Диске ----------
def disk_link(action: str, extra: dict = None) -> str:
    params = {"path": YADISK_PATH}
    if extra:
        params.update(extra)
    r = requests.get(f"{DISK_API}/resources/{action}",
                     params=params, headers=DISK_HEADERS)
    r.raise_for_status()
    return r.json()["href"]


def load_table() -> openpyxl.Workbook:
    href = disk_link("download")
    data = requests.get(href).content
    return openpyxl.load_workbook(io.BytesIO(data))


def save_table(wb: openpyxl.Workbook):
    buf = io.BytesIO()
    wb.save(buf)
    href = disk_link("upload", {"overwrite": "true"})
    resp = requests.put(href, data=buf.getvalue())
    if resp.status_code not in (201, 202):
        raise RuntimeError(f"Ошибка загрузки на Диск: {resp.status_code}")


# ---------- Работа с табелем ----------
def total_row_index(ws) -> int:
    for row in ws.iter_rows(min_col=1, max_col=2):
        val = row[1].value
        if val and str(val).strip().upper() == "ИТОГО":
            return row[0].row
    return ws.max_row + 1


def get_rate(wb) -> float:
    rate = wb["Табель"][RATE_CELL].value
    return float(rate) if rate else 750.0


def find_worker_row(ws, fio: str):
    fio_l = fio.strip().lower()
    for row in ws.iter_rows(min_row=5, max_row=ws.max_row,
                            min_col=COL_FIO, max_col=COL_FIO):
        if row[0].value and str(row[0].value).strip().lower() == fio_l:
            return row[0].row
    return None


def worker_hours(ws, row: int) -> float:
    """Сумма часов по дням (бот считает сам, не из формулы)."""
    total = 0
    for c in range(FIRST_DAY_COL, FIRST_DAY_COL + DAYS):
        v = ws.cell(row, c).value
        if isinstance(v, (int, float)):
            total += v
    return total


def fmt_money(x) -> str:
    return f"{x:,.0f}".replace(",", " ") + " ₽"


def write_hours(fio: str, day: int, hours) -> str:
    wb = load_table()
    ws = wb["Табель"]
    row = find_worker_row(ws, fio)
    if row is None:
        return f"Не нашёл «{fio}» в табеле"
    ws.cell(row, FIRST_DAY_COL + day - 1, hours)
    save_table(wb)
    return f"Записал: {fio}, день {day}, {hours} ч"


def add_worker(fio: str, pos: str, phone: str, rate=None) -> str:
    """Добавляет работника в «Сотрудники» и в табель перед строкой ИТОГО."""
    wb = load_table()
    ts = wb["Табель"]

    if find_worker_row(ts, fio) is not None:
        return f"«{fio}» уже есть в табеле"

    tr = total_row_index(ts)
    ts.insert_rows(tr)
    r = tr
    ts.cell(r, COL_FIO, fio)
    ts.cell(r, COL_POS, pos or "")
    d1 = get_column_letter(FIRST_DAY_COL)
    d_last = get_column_letter(FIRST_DAY_COL + DAYS - 1)
    ts.cell(r, COL_TOTAL, f"=SUM({d1}{r}:{d_last}{r})")
    ts.cell(r, COL_PAY, f"={get_column_letter(COL_TOTAL)}{r}*$B$2")
    ts.cell(r, COL_ADV, 0)
    ts.cell(r, COL_DUE,
            f"={get_column_letter(COL_PAY)}{r}-{get_column_letter(COL_ADV)}{r}")

    if "Сотрудники" in wb.sheetnames:
        wb["Сотрудники"].append([fio, pos or "", phone or "",
                                 rate if rate is not None else get_rate(wb)])
    save_table(wb)
    return f"Работник добавлен: {fio} ({pos or '—'})"


def add_advance(fio: str, amount: float) -> str:
    """Прибавляет аванс к столбцу AK и пишет в журнал «Выплаты»."""
    wb = load_table()
    ws = wb["Табель"]
    row = find_worker_row(ws, fio)
    if row is None:
        return f"Не нашёл «{fio}» в табеле"
    cur = ws.cell(row, COL_ADV).value or 0
    ws.cell(row, COL_ADV, cur + amount)
    if "Выплаты" in wb.sheetnames:
        wb["Выплаты"].append([datetime.now().strftime("%d.%m.%Y %H:%M"),
                              fio, "Аванс", amount, ""])
    save_table(wb)
    return (f"Аванс записан: {fio} — {fmt_money(amount)}. "
            f"К выплате: {fmt_money(worker_hours(ws, row) * get_rate(wb) - cur - amount)}")


def pay_salary(fio: str) -> str:
    """Выплачивает зарплату: журнал, обнуление часов и аванса."""
    wb = load_table()
    ws = wb["Табель"]
    row = find_worker_row(ws, fio)
    if row is None:
        return f"Не нашёл «{fio}» в табеле"
    adv = ws.cell(row, COL_ADV).value or 0
    hours = worker_hours(ws, row)
    due = hours * get_rate(wb) - adv
    if due <= 0:
        return (f"У «{fio}» нет суммы к выплате "
                f"(начислено {fmt_money(hours * get_rate(wb))}, ��ванс {fmt_money(adv)})")
    if "Выплаты" in wb.sheetnames:
        wb["Выплаты"].append([datetime.now().strftime("%d.%m.%Y %H:%M"),
                              fio, "Зарплата", due,
                              f"{hours} ч, аванс {fmt_money(adv)}"])
    # обнуляем: часы за месяц и аванс -> начисление и долг становятся 0
    for c in range(FIRST_DAY_COL, FIRST_DAY_COL + DAYS):
        ws.cell(row, c, 0)
    ws.cell(row, COL_ADV, 0)
    save_table(wb)
    return (f"Зарплата {fio} выплачена: {fmt_money(due)} "
            f"(начислено {fmt_money(hours * get_rate(wb))}, аванс {fmt_money(adv)}). "
            "Часы за месяц обнулены, начисление теперь 0.")


# ---------- MAX API ----------
def send(chat_id: int, text: str, buttons=None):
    body = {"text": text[:4000]}
    if buttons:
        body["attachments"] = [{
            "type": "inline_keyboard",
            "payload": {"buttons": buttons},
        }]
    requests.post(
        f"{API}/messages",
        params={"chat_id": chat_id},
        headers={"Authorization": MAX_TOKEN,
                 "Content-Type": "application/json"},
        json=body,
        timeout=15,
    )


def answer_callback(callback_id: str, notification: str = "Принято"):
    if callback_id:
        requests.post(
            f"{API}/answers",
            params={"callback_id": callback_id},
            headers={"Authorization": MAX_TOKEN,
                     "Content-Type": "application/json"},
            json={"notification": notification},
            timeout=15,
        )


MENU = [
    [{"type": "callback", "text": "➕ Добавить работника", "payload": "add_worker"}],
    [{"type": "callback", "text": "💸 Аванс", "payload": "advance"},
     {"type": "callback", "text": "💰 Выдать зарплату", "payload": "salary"}],
    [{"type": "callback", "text": "📋 Показать список", "payload": "show_list"}],
]

HELP = (
    "Команды и кнопки:\n"
    "➕ Добавить работника — новый сотрудник в табель и справочник\n"
    "💸 Аванс — записать выданный аванс\n"
    "💰 Выдать зарплату — выплатить и обнулить начисление\n"
    "/list — первые 10 строк табеля\n"
    "/work Фамилия день часы — записать отработанные часы\n"
    "/pay Фамилия — сколько начислено и к выплате\n"
    "/advance Фамилия сумма — то же, что кнопка «Аванс»\n"
    "/salary Фамилия — то же, что кнопка «Выдать зарплату»\n"
    "/cancel — отменить действие"
)


def show_list(chat_id: int):
    wb = load_table()
    ws = wb["Табель"]
    last = total_row_index(ws)
    lines = []
    for r in range(1, min(1 + 10, max(last, 2))):
        fio = ws.cell(r, COL_FIO).value
        if fio and str(fio).strip().upper() != "ИТОГО":
            hours = worker_hours(ws, r)
            adv = ws.cell(r, COL_ADV).value or 0
            lines.append(f"{fio}: {hours} ч, аванс {fmt_money(adv)}, "
                         f"к выплате {fmt_money(hours * get_rate(wb) - adv)}")
    if not lines:
        send(chat_id, "В табеле нет сотрудников")
        return
    send(chat_id, "\n".join(lines))


def show_pay(chat_id: int, fio: str):
    wb = load_table()
    ws = wb["Табель"]
    row = find_worker_row(ws, fio)
    if row is None:
        send(chat_id, f"Не нашёл «{fio}» в табеле")
        return
    hours = worker_hours(ws, row)
    acc = hours * get_rate(wb)
    adv = ws.cell(row, COL_ADV).value or 0
    send(chat_id, f"{fio}: {hours} ч, начислено {fmt_money(acc)}, "
                  f"аванс {fmt_money(adv)}, к выплате {fmt_money(acc - adv)} "
                  f"(ставка {get_rate(wb)} ₽/ч)")


def add_worker_prompt(chat_id: int):
    pending[chat_id] = "worker"
    save_pending()
    send(chat_id, "Отправьте данные работника одной строкой:\n"
                  "Имя | Должность | Телефон\n"
                  "Ставку можно не указывать — возьмём из табеля.\n\n"
                  "Отменить: /cancel")


def save_worker(chat_id: int, text: str):
    values = [v.strip() for v in text.split("|")]
    if len(values) < 2:
        send(chat_id, "Нужно минимум два значения через |. Например:\n"
                      "Иванов Иван | Менеджер | +79001234567")
        return
    fio, pos = values[0], values[1]
    phone = values[2] if len(values) > 2 else ""
    rate = None
    if len(values) > 3 and values[3]:
        try:
            rate = float(values[3].replace(",", "."))
        except ValueError:
            send(chat_id, f"Не понял ставку «{values[3]}», запишу общую из табеля")
    msg = with_retry(add_worker, fio, pos, phone, rate)
    pending_pop(chat_id)
    send(chat_id, msg, MENU)


def advance_prompt(chat_id: int):
    pending[chat_id] = "advance"
    save_pending()
    send(chat_id, "Отправьте одной строкой: Фамилия сумма\n"
                  "Например: Иванов 5000\n\n"
                  "Отменить: /cancel")


def save_advance(chat_id: int, text: str):
    sub = text.rsplit(maxsplit=1)
    if len(sub) < 2:
        send(chat_id, "Нужно фамилию и сумму. Например: Иванов 5000")
        return
    try:
        amount = float(sub[1].replace(",", ".").replace(" ", ""))
    except ValueError:
        send(chat_id, f"Не понял сумму «{sub[1]}». Пример: Иванов 5000")
        return
    msg = with_retry(add_advance, sub[0], amount)
    pending_pop(chat_id)
    send(chat_id, msg, MENU)


def salary_prompt(chat_id: int):
    pending[chat_id] = "salary"
    save_pending()
    send(chat_id, "Кому выдать зарплату? Отправьте фамилию.\n"
                  "Например: Иванов\n\n"
                  "Отменить: /cancel")


def salary_confirm(chat_id: int, fio: str):
    wb = load_table()
    ws = wb["Табель"]
    row = find_worker_row(ws, fio)
    if row is None:
        pending_pop(chat_id)
        send(chat_id, f"Не нашёл «{fio}» в табеле", MENU)
        return
    adv = ws.cell(row, COL_ADV).value or 0
    hours = worker_hours(ws, row)
    due = hours * get_rate(wb) - adv
    if due <= 0:
        pending_pop(chat_id)
        send(chat_id, f"У «{fio}» нет суммы к выплате", MENU)
        return
    pending[chat_id] = ("salary_confirm", fio)
    save_pending()
    send(chat_id, f"Выплата зарплаты: {fio} — {fmt_money(due)}\n"
                  f"(начислено {fmt_money(hours * get_rate(wb))}, аванс {fmt_money(adv)})\n"
                  "После выплаты часы за месяц обнулятся.\n\n"
                  "Подтвердить? Да / Нет")


def do_salary(chat_id: int, fio: str):
    msg = with_retry(pay_salary, fio)
    pending_pop(chat_id)
    send(chat_id, msg, MENU)


def handle_text(chat_id: int, text: str):
    parts = text.split(maxsplit=1)
    cmd = parts[0].lower()
    args = parts[1].strip() if len(parts) > 1 else ""

    state = pending.get(chat_id)
    not_cmd = not cmd.startswith("/")

    # режимы ожидания данных
    if state == "worker" and not_cmd:
        save_worker(chat_id, text)
        return
    if state == "advance" and not_cmd:
        save_advance(chat_id, text)
        return
    if state == "salary" and not_cmd:
        salary_confirm(chat_id, text)
        return
    if isinstance(state, tuple) and state[0] == "salary_confirm" and not_cmd:
        if cmd == "да":
            do_salary(chat_id, state[1])
        elif cmd == "нет":
            pending_pop(chat_id)
            send(chat_id, "Выплата отменена", MENU)
        else:
            send(chat_id, "Напишите да или нет")
        return

    if cmd in ("/start", "/help"):
        pending_pop(chat_id)
        send(chat_id, "Привет! Я веду табель учёта рабочего времени.\n" + HELP, MENU)

    elif cmd == "/add_worker":
        add_worker_prompt(chat_id)

    elif cmd == "/list":
        show_list(chat_id)

    elif cmd == "/work":
        sub = args.rsplit(maxsplit=2)
        if len(sub) < 3 or not sub[1].isdigit() or not sub[2].isdigit():
            send(chat_id, "Формат: /work Фамилия день часы. Пример: /work Иванов 5 8")
            return
        fio, day, hours = sub[0], int(sub[1]), int(sub[2])
        if not 1 <= day <= DAYS:
            send(chat_id, f"День должен быть от 1 до {DAYS}")
            return
        if not 0 <= hours <= 24:
            send(chat_id, "Часы должны быть от 0 до 24")
            return
        send(chat_id, with_retry(write_hours, fio, day, hours))

    elif cmd == "/pay":
        if not args:
            send(chat_id, "Формат: /pay Фамилия")
            return
        show_pay(chat_id, args.split()[0])

    elif cmd == "/advance":
        if not args:
            advance_prompt(chat_id)
        else:
            save_advance(chat_id, args)

    elif cmd == "/salary":
        if not args:
            salary_prompt(chat_id)
        else:
            salary_confirm(chat_id, args.split()[0])

    elif cmd == "/cancel":
        pending_pop(chat_id)
        send(chat_id, "Отменено", MENU)

    else:
        send(chat_id, "Не понял.\n" + HELP, MENU)


def handle_callback(callback: dict):
    chat_id = (callback.get("message", {}).get("recipient", {}) or {}).get("chat_id")
    if chat_id is None:
        return
    payload = callback.get("payload", "")
    cb_id = callback.get("callback_id")

    actions = {
        "add_worker": ("Заполняем карточку", add_worker_prompt),
        "advance": ("Записываем аванс", advance_prompt),
        "salary": ("Выдаём зарплату", salary_prompt),
        "show_list": ("Список ниже", show_list),
    }
    if payload in actions:
        note, fn = actions[payload]
        answer_callback(cb_id, note)
        fn(chat_id)
    else:
        answer_callback(cb_id, "Неизвестная кнопка")


def set_commands():
    commands = [
        {"name": "start", "description": "Запустить бота"},
        {"name": "add_worker", "description": "Добавить работника"},
        {"name": "work", "description": "Записать часы: /work Фамилия день часы"},
        {"name": "pay", "description": "Начисление: /pay Фамилия"},
        {"name": "advance", "description": "Аванс: /advance Фамилия сумма"},
        {"name": "salary", "description": "Выдать зарплату: /salary Фамилия"},
        {"name": "list", "description": "Показать табель"},
        {"name": "cancel", "description": "Отменить действие"},
        {"name": "help", "description": "Что умеет бот"},
    ]
    r = requests.patch(
        f"{API}/me/commands",
        headers={"Authorization": MAX_TOKEN,
                 "Content-Type": "application/json"},
        json={"commands": commands},
        timeout=15,
    )
    print("Регистрация команд:", r.status_code, r.text[:300])
    r.raise_for_status()

    # сверяем, что сервер реально запомнил команды
    me = requests.get(f"{API}/me",
                      headers={"Authorization": MAX_TOKEN}, timeout=15)
    if me.ok:
        reg = [c.get("name") for c in (me.json().get("commands") or [])]
        print("Команды на сервере:", reg)


def main():
    set_commands()
    marker = 0
    while True:
        resp = requests.get(
            f"{API}/updates",
            headers={"Authorization": MAX_TOKEN},
            params={"marker": marker, "timeout": 30,
                    "types": "message_created,message_callback,bot_started"},
            timeout=35,
        )
        for upd in resp.json().get("updates", []):
            marker = max(marker, upd.get("timestamp", marker) + 1)
            utype = upd.get("update_type")
            try:
                i

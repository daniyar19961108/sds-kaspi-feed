"""
Фид СДС для Kaspi (WSP).

1. Заходит в Gmail по IMAP и ищет последнее письмо поставщика с вложением .xlsx.
2. Если письмо новое (или запуск с --force / --file), разбирает лист «общий на 1 стр».
3. Собирает docs/sds.xml в формате Kaspi: цена = дилерская (закупочная), остаток = Free stock.
   Товары, которые были в прошлых прайсах, а в новом пропали, выводятся с available="no".

Переменные окружения (секреты GitHub):
  GMAIL_USER          — адрес Gmail
  GMAIL_APP_PASSWORD  — пароль приложения Gmail (16 символов)
  SDS_FROM            — (необязательно) отправитель; по умолчанию sender из config.json
Настройки — в config.json.
"""
import argparse
import datetime as dt
import email
import imaplib
import io
import json
import os
import re
import sys
from email.header import decode_header
from xml.sax.saxutils import escape, quoteattr

import openpyxl

ROOT = os.path.dirname(os.path.abspath(__file__))
CONFIG = json.load(open(os.path.join(ROOT, "config.json"), encoding="utf-8"))
STATE_PATH = os.path.join(ROOT, "state.json")
OUT_PATH = os.path.join(ROOT, "docs", CONFIG.get("output_file", "sds.xml"))


# ---------- почта ----------

def _dec(value):
    if not value:
        return ""
    parts = []
    for text, enc in decode_header(value):
        parts.append(text.decode(enc or "utf-8", errors="replace") if isinstance(text, bytes) else text)
    return "".join(parts)


def fetch_latest_price():
    """Возвращает (message_id, дата, имя файла, bytes) последнего прайса или None."""
    user = os.environ["GMAIL_USER"]
    pwd = os.environ["GMAIL_APP_PASSWORD"].replace(" ", "")
    sender = os.environ.get("SDS_FROM") or CONFIG.get("sender", "")
    days = int(CONFIG.get("search_days", 14))

    im = imaplib.IMAP4_SSL("imap.gmail.com")
    im.login(user, pwd)
    folder = "INBOX"
    if CONFIG.get("search_all_mail", True):
        # «Вся почта» называется по-разному в зависимости от языка — ищем по флагу \\All
        typ, boxes = im.list()
        for b in boxes or []:
            line = b.decode(errors="replace")
            if "\\All" in line:
                folder = line.rsplit(' "/" ', 1)[-1]
                break
    typ, _ = im.select(folder, readonly=True)
    if typ != "OK":
        im.select("INBOX", readonly=True)
    since = (dt.date.today() - dt.timedelta(days=days)).strftime("%d-%b-%Y")
    criteria = ["SINCE", since]
    if sender:
        criteria += ["FROM", f'"{sender}"']
    typ, data = im.search(None, *criteria)
    ids = data[0].split() if typ == "OK" else []

    best = None
    for num in reversed(ids):  # от новых к старым
        typ, msg_data = im.fetch(num, "(RFC822)")
        if typ != "OK":
            continue
        msg = email.message_from_bytes(msg_data[0][1])
        for part in msg.walk():
            fname = _dec(part.get_filename())
            want = CONFIG.get("filename_contains", "").lower()
            if fname and re.search(r"\.xlsx?$", fname, re.I) and (not want or want in fname.lower()):
                payload = part.get_payload(decode=True)
                when = email.utils.parsedate_to_datetime(msg["Date"]) if msg["Date"] else None
                cand = (msg.get("Message-ID", num.decode()), when, fname, payload)
                if best is None or (when and best[1] and when > best[1]):
                    best = cand
        if best:
            break  # самое новое письмо с вложением найдено
    im.logout()
    return best


# ---------- разбор прайса ----------

def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.replace("\xa0", "").replace(" ", "").replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return None
    return None


def _sku(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().replace("\xa0", "")


def parse_price(data):
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    wanted = CONFIG.get("sheet", "общий на 1 стр").strip().lower()
    ws = next((s for s in wb.worksheets if s.title.strip().lower() == wanted), None)
    if ws is None:
        raise SystemExit(f"Лист «{wanted}» не найден. Листы: {wb.sheetnames}")

    rows = ws.iter_rows(values_only=True)
    col = None
    for row in rows:
        names = [str(c).strip().lower() if c is not None else "" for c in row]
        if "articul" in names or "part number" in names:
            find = lambda *keys: next((i for i, n in enumerate(names) if any(n.startswith(k) for k in keys)), None)
            col = {
                "brand": find("brand"),
                "sku": find("articul", "part number"),
                "name": find("product name"),
                "stock": find("free stock"),
                "price": find("dealer price"),
            }
            break
    if not col or None in (col["sku"], col["stock"], col["price"]):
        raise SystemExit(f"Не нашёл нужные колонки в листе «{ws.title}»: {col}")

    items = {}
    for row in rows:
        get = lambda k: row[col[k]] if col[k] is not None and col[k] < len(row) else None
        sku = _sku(get("sku"))
        stock, price = _num(get("stock")), _num(get("price"))
        if not sku or stock is None or price is None or stock <= 0 or price <= 0:
            continue
        item = {
            "sku": sku,
            "brand": str(get("brand") or "").strip(),
            "name": re.sub(r"\s+", " ", str(get("name") or "")).strip(),
            "stock": int(stock),
            "price": int(round(price)),
        }
        prev = items.get(sku)
        if prev:  # дубль артикула: берём больший остаток и меньшую цену
            prev["stock"] = max(prev["stock"], item["stock"])
            prev["price"] = min(prev["price"], item["price"])
        else:
            items[sku] = item
    return list(items.values())


# ---------- XML ----------

def build_xml(items, gone):
    store = CONFIG["store_id"]
    now = dt.datetime.now(dt.timezone(dt.timedelta(hours=5))).strftime("%Y-%m-%dT%H:%M:%S")
    out = [
        '<?xml version="1.0" encoding="utf-8"?>',
        f'<kaspi_catalog date="{now}" xmlns="kaspiShopping" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" '
        'xsi:schemaLocation="kaspiShopping http://kaspi.kz/kaspishopping.xsd">',
        f"  <company>{escape(CONFIG['company'])}</company>",
        f"  <merchantid>{escape(str(CONFIG['merchant_id']))}</merchantid>",
        "  <offers>",
    ]
    for it in sorted(items, key=lambda x: (x["brand"], x["sku"])):
        out += [
            f"    <offer sku={quoteattr(it['sku'])}>",
            f"      <model>{escape(it['name'] or it['sku'])}</model>",
            f"      <brand>{escape(it['brand'])}</brand>",
            "      <availabilities>",
            f'        <availability available="yes" storeId="{store}" stockCount="{it["stock"]}"/>',
            "      </availabilities>",
            f"      <price>{it['price']}</price>",
            "    </offer>",
        ]
    for it in sorted(gone, key=lambda x: (x["brand"], x["sku"])):
        out += [
            f"    <offer sku={quoteattr(it['sku'])}>",
            f"      <model>{escape(it['name'] or it['sku'])}</model>",
            f"      <brand>{escape(it['brand'])}</brand>",
            "      <availabilities>",
            f'        <availability available="no" storeId="{store}" stockCount="0"/>',
            "      </availabilities>",
            f"      <price>{it['price']}</price>",
            "    </offer>",
        ]
    out += ["  </offers>", "</kaspi_catalog>", ""]
    return "\n".join(out)


# ---------- main ----------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", help="взять прайс из файла, а не из почты")
    ap.add_argument("--force", action="store_true", help="пересобрать, даже если письмо не новое")
    args = ap.parse_args()

    state = json.load(open(STATE_PATH, encoding="utf-8")) if os.path.exists(STATE_PATH) else {}

    if args.file:
        data, msg_id, fname, when = open(args.file, "rb").read(), "local:" + args.file, os.path.basename(args.file), None
    else:
        found = fetch_latest_price()
        if not found:
            print("Писем с прайсом не найдено — фид не меняю.")
            return
        msg_id, when, fname, data = found
        if msg_id == state.get("last_message_id") and not args.force:
            print(f"Новых прайсов нет (последний: {fname}, {when}).")
            return

    items = parse_price(data)
    if len(items) < int(CONFIG.get("min_items", 50)):
        raise SystemExit(f"В прайсе всего {len(items)} позиций — похоже на ошибку, фид не меняю.")

    known = {k["sku"]: k for k in state.get("known", [])}
    current = {i["sku"] for i in items}
    gone = [k for s, k in known.items() if s not in current]
    for i in items:
        known[i["sku"]] = {"sku": i["sku"], "brand": i["brand"], "name": i["name"], "price": i["price"]}

    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    with open(OUT_PATH, "w", encoding="utf-8") as f:
        f.write(build_xml(items, gone))

    state.update({
        "last_message_id": msg_id,
        "last_file": fname,
        "last_email_date": when.isoformat() if when else None,
        "built_at": dt.datetime.now(dt.timezone.utc).isoformat(),
        "in_stock": len(items),
        "out_of_stock": len(gone),
        "known": sorted(known.values(), key=lambda x: x["sku"]),
    })
    with open(STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=1)
    print(f"Фид собран из «{fname}»: в наличии {len(items)}, снято с продажи {len(gone)} → {OUT_PATH}")


if __name__ == "__main__":
    sys.exit(main())

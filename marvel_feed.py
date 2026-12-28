"""
Фид Marvel Казахстан для Kaspi (WSP). Работает рядом с фидом СДС и берёт те же секреты Gmail.

1. Ищет в Gmail последнее письмо Marvel с вложением Marvel_Stock_*.xlsx.
2. Берёт товары с упаковкой «OK», числовой ценой и свободным остатком на складе (без транзита).
3. Цены в USD переводит в тенге: курс Нацбанка РК на сегодня + usd_markup_percent.
4. Пишет docs/marvel.xml в том же формате, что и фид СДС.

Фид пересобирается, если пришёл новый прайс или изменился курс. Настройки — в marvel_config.json.
Секреты GitHub: GMAIL_USER, GMAIL_APP_PASSWORD.
"""
import argparse
import datetime as dt
import email
import email.utils
import imaplib
import io
import json
import os
import re
import sys
import urllib.request
import xml.etree.ElementTree as ET
from decimal import ROUND_HALF_UP, Decimal
from email.header import decode_header
from xml.sax.saxutils import escape, quoteattr

from python_calamine import CalamineWorkbook  # openpyxl не открывает файл Marvel из-за ошибки в его стилях

ROOT = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(ROOT, "marvel_config.json"), encoding="utf-8") as _f:
    CONFIG = json.load(_f)
STATE_PATH = os.path.join(ROOT, "marvel_state.json")
OUT_PATH = os.path.join(ROOT, "docs", CONFIG["output_file"])
TZ = dt.timezone(dt.timedelta(hours=5))


# ---------- почта ----------

def _dec(value):
    return "".join(
        t.decode(enc or "utf-8", errors="replace") if isinstance(t, bytes) else t
        for t, enc in decode_header(value or "")
    )


def fetch_latest_price():
    """Возвращает (message_id, дата, имя файла, bytes) самого нового прайса или None."""
    im = imaplib.IMAP4_SSL("imap.gmail.com")
    im.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"].replace(" ", ""))
    try:
        folder = "INBOX"
        for b in im.list()[1] or []:  # «Вся почта» ищем по флагу \All: имя зависит от языка
            line = b.decode(errors="replace")
            if "\\All" in line:
                folder = line.rsplit(' "/" ', 1)[-1]
                break
        if im.select(folder, readonly=True)[0] != "OK":
            im.select("INBOX", readonly=True)
        since = (dt.date.today() - dt.timedelta(days=int(CONFIG["search_days"]))).strftime("%d-%b-%Y")
        typ, data = im.search(None, "SINCE", since, "FROM", f'"{CONFIG["sender"]}"')
        want = CONFIG["filename_contains"].lower()
        for num in reversed(data[0].split() if typ == "OK" else []):
            typ, msg_data = im.fetch(num, "(RFC822)")
            if typ != "OK":
                continue
            msg = email.message_from_bytes(msg_data[0][1])
            sender = email.utils.parseaddr(_dec(msg.get("From")))[1].lower()
            if not sender.endswith("@" + CONFIG["sender"]):
                continue
            for part in msg.walk():
                fname = _dec(part.get_filename())
                if want in fname.lower() and fname.lower().endswith((".xlsx", ".xls")):
                    when = email.utils.parsedate_to_datetime(msg["Date"]) if msg["Date"] else None
                    return msg.get("Message-ID", num.decode()), when, fname, part.get_payload(decode=True)
        return None
    finally:
        im.logout()


# ---------- курс ----------

def parse_rate(xml_bytes):
    for item in ET.fromstring(xml_bytes).iter("item"):
        if (item.findtext("title") or "").strip().upper() == "USD":
            quant = Decimal((item.findtext("quant") or "1").strip())
            rate = Decimal((item.findtext("description") or "").strip().replace(",", ".")) / quant
            if not 100 < rate < 2000:
                raise ValueError(f"странный курс {rate}")
            return rate
    raise ValueError("в ответе Нацбанка нет USD")


def usd_rate(state):
    """Курс Нацбанка на сегодня; если сайт недоступен — последний сохранённый (не старше rate_max_age_days)."""
    if CONFIG.get("usd_fixed_rate"):
        return Decimal(str(CONFIG["usd_fixed_rate"])), "фиксированный"
    today = dt.datetime.now(TZ).date()
    for url in (f"https://nationalbank.kz/rss/get_rates.cfm?fdate={today:%d.%m.%Y}",
                "https://nationalbank.kz/rss/rates_all.xml"):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=30) as r:
                return parse_rate(r.read()), today.isoformat()
        except Exception as e:
            print(f"Курс не получен ({url}): {e}")
    saved, day = state.get("nb_rate"), state.get("nb_rate_date")
    if saved and day and (today - dt.date.fromisoformat(day)).days <= int(CONFIG["rate_max_age_days"]):
        print(f"::warning::Нацбанк недоступен, беру сохранённый курс {saved} от {day}")
        return Decimal(saved), day
    raise SystemExit("Нет курса Нацбанка и нет свежего сохранённого — фид не меняю.")


# ---------- разбор прайса ----------

def _stock(v):
    """«100+» → 100, число → число, пусто → 0."""
    if isinstance(v, (int, float)):
        return int(v)
    m = re.fullmatch(r"(\d+)\+?", str(v or "").strip())
    return int(m.group(1)) if m else 0


def _text(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def parse_price(data, rate):
    rows = CalamineWorkbook.from_filelike(io.BytesIO(data)).get_sheet_by_index(0).to_python()
    head_at = next((i for i, r in enumerate(rows[:30]) if "Артикул" in map(_text, r)), None)
    if head_at is None:
        raise SystemExit("Не нашёл строку заголовков в прайсе Marvel.")
    head = [_text(c) for c in rows[head_at]]
    try:
        sku_i, name_i, pack_i, price_i, cur_i = (
            head.index(n) for n in ("Артикул", "Наименование", "Упаковка", "Цена", "Валюта"))
        # «Свободно» встречается дважды: склад и ближний транзит. Нужна колонка сразу за «Склад».
        stock_i = head.index("Склад") + 1
    except ValueError as e:
        raise SystemExit(f"В прайсе Marvel изменились колонки: {e}")
    if stock_i >= len(head) or head[stock_i] != "Свободно":
        raise SystemExit("После колонки «Склад» нет «Свободно» — структура прайса изменилась.")

    allowed = {p.lower() for p in CONFIG["packaging"]}
    k = rate * (1 + Decimal(str(CONFIG["usd_markup_percent"])) / 100)
    items, skipped = {}, {}
    for r in rows[head_at + 1:]:
        sku, price, cur = _text(r[sku_i]), r[price_i], _text(r[cur_i]).upper()
        stock = _stock(r[stock_i])
        if not sku or _text(r[pack_i]).lower() not in allowed or stock <= 0:
            continue
        if not isinstance(price, (int, float)) or price <= 0:  # «Call» — цена по запросу
            continue
        if cur not in ("KZT", "USD"):
            skipped[cur] = skipped.get(cur, 0) + 1
            continue
        kzt = Decimal(str(price)) * (k if cur == "USD" else 1)
        kzt = max(1, int(kzt.quantize(Decimal(1), ROUND_HALF_UP)))
        prev = items.get(sku)
        if prev:  # дубль артикула: больший остаток и меньшая цена, как в фиде СДС
            prev["stock"], prev["price"] = max(prev["stock"], stock), min(prev["price"], kzt)
        else:
            items[sku] = {"sku": sku, "name": _text(r[name_i]), "stock": stock, "price": kzt, "cur": cur}
    if skipped:
        print(f"::warning::Пропущены товары в неизвестной валюте: {skipped}")
    return list(items.values())


# ---------- XML ----------

def build_xml(items):
    now = dt.datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")
    out = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<kaspi_catalog xmlns="kaspiShopping" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" '
        f'date="{now}" xsi:schemaLocation="kaspiShopping https://kaspi.kz/kaspishopping.xsd">',
        f" <company>{escape(CONFIG['company'])}</company>",
        f" <merchantid>{escape(CONFIG['merchant_id'])}</merchantid>",
        " <offers>",
    ]
    for it in items:
        out += [
            f"  <offer sku={quoteattr(it['sku'])}>",
            f"   <model>{escape((it['name'] or it['sku'])[:CONFIG['model_max']])}</model>",
            f"   <brand>{escape(CONFIG['brand'])}</brand>",
            "   <availabilities>",
            f'    <availability available="yes" storeId="{CONFIG["store_id"]}" stockCount="{it["stock"]}"/>',
            "   </availabilities>",
            f'   <price min="{it["price"]}">{it["price"]}</price>',
            "  </offer>",
        ]
    out += [" </offers>", "</kaspi_catalog>", ""]
    return "\n".join(out)


# ---------- main ----------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", help="взять прайс из файла, а не из почты")
    ap.add_argument("--force", action="store_true", help="пересобрать, даже если ничего не изменилось")
    args = ap.parse_args()

    state = {}
    if os.path.exists(STATE_PATH):
        with open(STATE_PATH, encoding="utf-8") as f:
            state = json.load(f)

    if args.file:
        with open(args.file, "rb") as f:
            msg_id, when, fname, data = "local", None, os.path.basename(args.file), f.read()
    else:
        found = fetch_latest_price()
        if not found:
            print("::warning::Писем Marvel с прайсом не найдено — фид не меняю.")
            return
        msg_id, when, fname, data = found

    rate, rate_date = usd_rate(state)
    same = msg_id == state.get("last_message_id") and str(rate) == state.get("nb_rate")
    if same and not args.force:
        print(f"Нового прайса нет, курс прежний ({fname}, {rate}).")
        return

    items = parse_price(data, rate)
    if len(items) < CONFIG["min_items"]:
        raise SystemExit(f"В прайсе всего {len(items)} позиций — похоже на ошибку, фид не меняю.")

    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    with open(OUT_PATH, "w", encoding="utf-8") as f:
        f.write(build_xml(items))
    usd = sum(i["cur"] == "USD" for i in items)
    state = {
        "last_message_id": msg_id,
        "last_file": fname,
        "last_email_date": when.isoformat() if when else None,
        "built_at": dt.datetime.now(dt.timezone.utc).isoformat(),
        "nb_rate": str(rate),
        "nb_rate_date": rate_date if rate_date != "фиксированный" else None,
        "in_stock": len(items),
        "in_stock_usd": usd,
        "in_stock_kzt": len(items) - usd,
    }
    with open(STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=1)
    print(f"Фид собран из «{fname}»: {len(items)} товаров (USD {usd}, KZT {len(items) - usd}), курс {rate} + "
          f"{CONFIG['usd_markup_percent']}% → {OUT_PATH}")


if __name__ == "__main__":
    sys.exit(main())

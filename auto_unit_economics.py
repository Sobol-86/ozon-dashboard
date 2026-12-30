import os
import time
import argparse
import requests
import pandas as pd
from calendar import monthrange
from datetime import date, timedelta
from dotenv import load_dotenv
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

load_dotenv()
H = {
    "Client-Id": os.getenv("OZON_CLIENT_ID"),
    "Api-Key": os.getenv("OZON_API_KEY"),
    "Content-Type": "application/json",
}
BASE = "https://api-seller.ozon.ru"
PERF_BASE = "https://api-performance.ozon.ru"
PERF_CLIENT_ID = os.getenv("OZON_PERF_CLIENT_ID")
PERF_CLIENT_SECRET = os.getenv("OZON_PERF_CLIENT_SECRET")

PRICE_FILE = "Шаблон для обновления цен_29.12.26.xlsx"

RU_SERVICE_NAMES = {
    "Acquiring": "Эквайринг",
    "Drop-Off Agent": "Агент сдачи отправлений",
    "LastMileCourier": "Курьер последней мили",
    "Logistic": "Логистика",
    "PackageCost": "Стоимость упаковки",
    "PackingFee": "Сбор за упаковку",
    "PickUpPointReturnAcceptance": "Приём возврата в ПВЗ",
    "ReturnFlowLogistic": "Логистика возвратов",
    "SellerReturns": "Возвраты продавцу",
    "TemporaryPlacementsAgent": "Агент временного размещения",
    "DeliveryToHandoverPlaceByOzon": "Доставка до места передачи (Ozon)",
    "SellerReturnDelivery": "Доставка возврата продавцу",
    "CourierDeliveryReinvoice": "Перевыставление курьерской доставки",
    "CourierDeliveryReinvoiceReturn": "Перевыставление возврата курьером",
    "CrossDock": "Кросс докинг",
}
RETURN_KEYWORDS = ("возврат", "return")

CAMPAIGN_SKU_MAP = {
    "44521301": "5632896085",
    "44521302": "5632925618",
}

_perf_token = None
_perf_token_expiry = 0


def norm_sku(x):
    return str(x).strip().split(".")[0]


def get_perf_token():
    global _perf_token, _perf_token_expiry
    if _perf_token and time.time() < _perf_token_expiry:
        return _perf_token
    r = requests.post(
        f"{PERF_BASE}/api/client/token",
        json={
            "client_id": PERF_CLIENT_ID,
            "client_secret": PERF_CLIENT_SECRET,
            "grant_type": "client_credentials",
        },
        timeout=30,
    )
    r.raise_for_status()
    data = r.json()
    _perf_token = data["access_token"]
    _perf_token_expiry = time.time() + data.get("expires_in", 1800) - 60
    return _perf_token


def perf_get(endpoint, params=None):
    token = get_perf_token()
    r = requests.get(
        f"{PERF_BASE}{endpoint}",
        headers={"Authorization": f"Bearer {token}"},
        params=params,
        timeout=60,
    )
    if r.status_code == 401:
        global _perf_token
        _perf_token = None
        token = get_perf_token()
        r = requests.get(
            f"{PERF_BASE}{endpoint}",
            headers={"Authorization": f"Bearer {token}"},
            params=params,
            timeout=60,
        )
    r.raise_for_status()
    return r.json()


def fetch_perf_expense(date_from, date_to):
    data = perf_get("/api/client/statistics/expense/json", {"dateFrom": date_from, "dateTo": date_to})
    by_campaign = {}
    for row in data.get("rows", []):
        cid = str(row.get("id") or row.get("campaignId") or "")
        raw = str(row.get("moneySpent", "0")).replace(",", ".").replace(" ", "")
        try:
            spent = float(raw)
        except ValueError:
            spent = 0.0
        if cid:
            by_campaign[cid] = by_campaign.get(cid, 0.0) + spent
    return by_campaign


def fetch_campaign_products(campaign_id):
    try:
        data = perf_get(f"/api/client/campaign/{campaign_id}/v2/products")
        products = data.get("products") or data.get("result", {}).get("products") or []
        skus = [norm_sku(p.get("sku")) for p in products if p.get("sku")]
        if skus:
            return skus
    except Exception:
        pass
    try:
        token = get_perf_token()
        r = requests.post(
            f"{PERF_BASE}/api/client/campaign/search_promo/v2/products",
            headers={"Authorization": f"Bearer {token}"},
            json={"campaignId": int(campaign_id), "page": 1, "pageSize": 1000},
            timeout=60,
        )
        if r.status_code == 200:
            products = r.json().get("products") or []
            return [norm_sku(p.get("sku")) for p in products if p.get("sku")]
    except Exception:
        pass
    return []


def distribute_ad_expense(by_campaign, revenue_by_sku, sku_to_offer):
    ad_click = {}
    ad_order = {}
    unknown_total = 0.0

    for cid, spent in by_campaign.items():
        ctype = "order" if ("order" in cid.lower() or "заказ" in cid.lower()) else "click"

        if cid in CAMPAIGN_SKU_MAP:
            sku = CAMPAIGN_SKU_MAP[cid]
            target = ad_order if ctype == "order" else ad_click
            target[sku] = target.get(sku, 0.0) + spent
            continue

        skus = fetch_campaign_products(cid)
        if len(skus) == 1:
            target = ad_order if ctype == "order" else ad_click
            target[skus[0]] = target.get(skus[0], 0.0) + spent
            continue

        if skus and revenue_by_sku:
            total_rev = sum(revenue_by_sku.get(s, 0.0) for s in skus)
            if total_rev > 0:
                target = ad_order if ctype == "order" else ad_click
                for s in skus:
                    share = revenue_by_sku.get(s, 0.0) / total_rev
                    target[s] = target.get(s, 0.0) + spent * share
                continue

        unknown_total += spent

    return ad_click, ad_order, unknown_total


def load_costs(path="cost_prices.csv"):
    res = {}
    with open(path, "r", encoding="utf-8-sig") as f:
        lines = [l.strip() for l in f if l.strip()]
    if not lines:
        return res
    start = 1 if ("sku" in lines[0].lower() or "себест" in lines[0].lower()) else 0
    for line in lines[start:]:
        parts = line.split(";")
        if len(parts) < 2:
            continue
        sku = norm_sku(parts[0])
        raw = parts[1].strip().replace(",", ".")
        try:
            res[sku] = float(raw)
        except ValueError:
            continue
    return res


def load_prices(path=PRICE_FILE):
    res = {}
    if not os.path.exists(path):
        print(f"Файл цен не найден: {path}")
        return res
    df = None
    for hdr in range(0, 10):
        try:
            df = pd.read_excel(path, sheet_name="Товары и цены", header=hdr)
            cols = [str(c).lower() for c in df.columns]
            if any("sku" in c for c in cols) and any("предельн" in c for c in cols):
                break
        except Exception:
            continue
    if df is None:
        print("Не удалось прочитать файл цен")
        return res
    sku_col = None
    price_col = None
    for c in df.columns:
        low = str(c).lower()
        if "sku" in low and sku_col is None:
            sku_col = c
        if "предельн" in low and price_col is None:
            price_col = c
    if sku_col is None or price_col is None:
        print("В файле цен не найдены колонки SKU / Предельная цена")
        return res
    for _, row in df.iterrows():
        sku = row.get(sku_col)
        price = row.get(price_col)
        if pd.isna(sku) or pd.isna(price):
            continue
        try:
            res[norm_sku(sku)] = float(price)
        except ValueError:
            continue
    print(f"Предельных цен из Excel: {len(res)}")
    return res


def fetch_limit_prices_from_api():
    result = {}
    last_id = ""
    while True:
        body = {"filter": {"visibility": "ALL"}, "limit": 1000}
        if last_id:
            body["last_id"] = last_id
        r = requests.post(f"{BASE}/v5/product/info/prices", headers=H, json=body, timeout=60)
        if r.status_code != 200:
            print("info/prices HTTP", r.status_code, r.text[:200])
            break
        data = r.json()
        items = data.get("items") or data.get("result", {}).get("items") or []
        for it in items:
            sku = norm_sku(it.get("sku") or it.get("product_id") or "")
            price_block = it.get("price") or {}
            limit = None
            for field in ("min_price", "old_price", "price"):
                v = price_block.get(field)
                if v not in (None, "", 0, "0"):
                    try:
                        limit = float(str(v).replace(",", "."))
                        break
                    except ValueError:
                        continue
            if sku and limit is not None:
                result[sku] = limit
        last_id = data.get("last_id") or data.get("result", {}).get("last_id", "")
        if not items or not last_id:
            break
        time.sleep(0.2)
    print(f"Предельных цен из API: {len(result)}")
    return result


def fetch_types():
    r = requests.post(f"{BASE}/v1/finance/accrual/types", headers=H, json={}, timeout=30)
    if r.status_code != 200:
        print("types HTTP", r.status_code, r.text[:200])
        return {}
    data = r.json()
    types = data.get("accrual_types") or data.get("result") or []
    out = {}
    for t in types:
        tid = t.get("id") or t.get("type_id")
        name = t.get("name") or t.get("title")
        if tid is not None:
            out[int(tid)] = name
    return out


def build_sku_to_offer():
    items = []
    last_id = ""
    while True:
        body = {"filter": {"visibility": "ALL"}, "limit": 1000}
        if last_id:
            body["last_id"] = last_id
        r = requests.post(f"{BASE}/v3/product/list", headers=H, json=body, timeout=30)
        if r.status_code != 200:
            print("product/list HTTP", r.status_code, r.text[:200])
            break
        data = r.json().get("result", {})
        part = data.get("items", [])
        items.extend(part)
        last_id = data.get("last_id", "")
        if not part or not last_id:
            break

    product_ids = [str(i["product_id"]) for i in items if "product_id" in i]
    sku_to_offer = {}
    for start in range(0, len(product_ids), 1000):
        batch = product_ids[start:start + 1000]
        r = requests.post(
            f"{BASE}/v3/product/info/list",
            headers=H,
            json={"product_id": batch},
            timeout=30,
        )
        if r.status_code != 200:
            print("info/list HTTP", r.status_code, r.text[:200])
            continue
        for p in r.json().get("items", []):
            oid = str(p.get("offer_id"))
            for src in p.get("sources") or []:
                sku = src.get("sku")
                if sku:
                    sku_to_offer[norm_sku(sku)] = oid
            pid = p.get("id") or p.get("product_id")
            if pid and oid:
                sku_to_offer.setdefault(norm_sku(pid), oid)
    return sku_to_offer


def fetch_posting_statuses(date_from, date_to):
    since = f"{date_from}T00:00:00Z"
    to = f"{date_to}T23:59:59Z"
    stats = {}

    def add(sku, status, qty):
        key = norm_sku(sku)
        s = stats.setdefault(key, {"delivered": 0, "returned": 0, "cancelled": 0, "in_transit": 0, "total": 0})
        s["total"] += qty
        st = (status or "").lower()
        if "return" in st:
            s["returned"] += qty
        elif st == "delivered":
            s["delivered"] += qty
        elif st == "cancelled":
            s["cancelled"] += qty
        else:
            s["in_transit"] += qty

    for endpoint, is_fbo in ((f"{BASE}/v3/posting/fbo/list", True), (f"{BASE}/v4/posting/fbs/list", False)):
        cursor = ""
        while True:
            body = {"filter": {"since": since, "to": to}, "limit": 100, "sort_dir": "ASC"}
            if cursor:
                body["cursor"] = cursor
            if is_fbo:
                body["cursor"] = cursor
            r = requests.post(endpoint, headers=H, json=body, timeout=60)
            if r.status_code != 200:
                print("posting HTTP", r.status_code, r.text[:200])
                break
            data = r.json()
            postings = data.get("postings", [])
            for p in postings:
                st = p.get("status")
                for prod in p.get("products") or []:
                    sku = prod.get("sku")
                    qty = int(prod.get("quantity", 1) or 1)
                    if sku is not None:
                        add(sku, st, qty)
            if not data.get("has_next"):
                break
            new_cursor = data.get("cursor", "")
            if not new_cursor or new_cursor == cursor:
                break
            cursor = new_cursor
            time.sleep(0.2)

    print("Статусы собраны, SKU:", len(stats))
    return stats


def fetch_day(day_str):
    rows_all = []
    last_id = ""
    while True:
        body = {"date": day_str}
        if last_id:
            body["last_id"] = last_id
        r = requests.post(f"{BASE}/v1/finance/accrual/by-day", headers=H, json=body, timeout=30)
        if r.status_code != 200:
            print(f"  {day_str}: HTTP {r.status_code} {r.text[:150]}")
            break
        data = r.json()
        rows = data.get("accruals", [])
        rows_all.extend(rows)
        last_id = data.get("last_id", "")
        if not last_id or not rows:
            break
        time.sleep(0.2)
    return rows_all


def is_return_type(name):
    if not name:
        return False
    low = name.lower()
    return any(k in low for k in RETURN_KEYWORDS)


def get_comm_field(comm, key):
    v = comm.get(key)
    if isinstance(v, dict):
        return float(v.get("amount", 0) or 0)
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0


def parse_row(row, types):
    out = []
    posting = row.get("posting") or {}
    for p in posting.get("products") or []:
        sku = p.get("sku")
        if sku is None:
            continue
        comm = p.get("commission") or {}

        sale_price = get_comm_field(comm, "sale_price")
        sale_amount = get_comm_field(comm, "sale_amount")
        commission_raw = get_comm_field(comm, "commission")

        if sale_amount > 0 and sale_price > 0:
            commission_pct = abs(commission_raw) / sale_amount
            commission = -sale_price * commission_pct
        else:
            commission = commission_raw

        revenue = sale_price

        services = {}
        return_amount = 0.0
        for svc in (p.get("delivery") or {}).get("services") or []:
            tid = svc.get("type_id")
            acc = svc.get("accrued") or {}
            amt = float(acc.get("amount", 0) or 0)
            if tid is not None:
                services[int(tid)] = services.get(int(tid), 0.0) + amt
                if is_return_type(types.get(int(tid))):
                    return_amount += amt

        qty = int(p.get("quantity", 1) or 1)
        out.append({
            "sku": norm_sku(sku),
            "revenue": revenue,
            "commission": commission,
            "services": services,
            "return_amount": return_amount,
            "qty": qty,
        })

    for group in (row.get("item_fees") or {}).get("fees") or []:
        sku = group.get("sku")
        if sku is None:
            continue
        fees = {}
        return_amount = 0.0
        for fee in group.get("fees") or []:
            tid = fee.get("type_id")
            acc = fee.get("accrued") or {}
            amt = float(acc.get("amount", 0) or 0)
            if tid is not None:
                fees[int(tid)] = fees.get(int(tid), 0.0) + amt
                if is_return_type(types.get(int(tid))):
                    return_amount += amt
        if fees:
            out.append({
                "sku": norm_sku(sku),
                "revenue": 0.0,
                "commission": 0.0,
                "services": fees,
                "return_amount": return_amount,
                "qty": 0,
            })
    return out


def month_period(month_str):
    y, m = map(int, month_str.split("-"))
    first = date(y, m, 1)
    last_day = monthrange(y, m)[1]
    last = date(y, m, last_day)
    today = date.today()
    if last > today:
        last = today
    return first.isoformat(), last.isoformat()


def month_range(start_month, end_month):
    y1, m1 = map(int, start_month.split("-"))
    y2, m2 = map(int, end_month.split("-"))
    result = []
    y, m = y1, m1
    while (y, m) <= (y2, m2):
        result.append(f"{y:04d}-{m:02d}")
        m += 1
        if m > 12:
            m = 1
            y += 1
    return result


def existing_months(reports_root="reports_by_month"):
    if not os.path.isdir(reports_root):
        return []
    months = []
    for name in os.listdir(reports_root):
        if len(name) == 7 and name[4] == "-" and name[:4].isdigit() and name[5:].isdigit():
            months.append(name)
    return sorted(months)


def build_report(month_str, costs, sku_to_offer, types, prices_by_sku, prices_by_offer, backup=True):
    date_from, date_to = month_period(month_str)
    print(f"\n=== Месяц {month_str}: {date_from} — {date_to} ===")

    statuses = fetch_posting_statuses(date_from, date_to)

    data = {}
    d = date.fromisoformat(date_from)
    end = date.fromisoformat(date_to)
    while d <= end:
        ds = d.isoformat()
        for row in fetch_day(ds):
            for rec in parse_row(row, types):
                acc = data.setdefault(rec["sku"], {
                    "revenue": 0.0, "commission": 0.0, "services": {},
                    "return_amount": 0.0, "qty": 0,
                    "prices": [],
                })
                acc["revenue"] += rec["revenue"] * rec["qty"]
                acc["commission"] += rec["commission"] * rec["qty"]
                acc["qty"] += rec["qty"]
                acc["return_amount"] += rec["return_amount"]
                for tid, amt in rec["services"].items():
                    acc["services"][tid] = acc["services"].get(tid, 0.0) + amt
                if rec["revenue"] > 0 and rec["qty"] > 0:
                    acc["prices"].append(rec["revenue"])
        d += timedelta(days=1)

    revenue_by_sku = {sku: v["revenue"] for sku, v in data.items()}
    by_campaign = fetch_perf_expense(date_from, date_to)
    ad_click, ad_order, unknown_total = distribute_ad_expense(by_campaign, revenue_by_sku, sku_to_offer)
    print(f"Кампаний: {len(by_campaign)}, неизвестно: {unknown_total:.2f} ₽")

    used_tids = set()
    for v in data.values():
        used_tids.update(v["services"].keys())

    service_cols = {}
    for tid in sorted(used_tids):
        api_name = types.get(tid, f"type_{tid}")
        ru_name = RU_SERVICE_NAMES.get(api_name, api_name)
        service_cols[tid] = f"Услуга: {ru_name}"

    rows_out = []
    total_orders_all = 0
    delivered_all = 0
    returned_all = 0
    cancelled_all = 0
    total_ad_all = 0.0
    total_revenue_all = 0.0

    for sku, v in data.items():
        offer_id = sku_to_offer.get(sku, f"SKU:{sku}")
        cost = costs.get(sku)
        st = statuses.get(sku, {"delivered": 0, "returned": 0, "cancelled": 0, "in_transit": 0, "total": 0})
        delivered, returned, cancelled, in_transit, total_orders = (
            st["delivered"], st["returned"], st["cancelled"], st["in_transit"], st["total"]
        )
        total_orders_all += total_orders
        delivered_all += delivered
        returned_all += returned
        cancelled_all += cancelled

        buy_percent = (delivered / total_orders * 100) if total_orders else 0.0
        refuse_percent = ((cancelled + returned) / total_orders * 100) if total_orders else 0.0

        buy_ratio = delivered / total_orders if total_orders else 0.0
        revenue = v["revenue"] * buy_ratio
        revenue_orders = v["revenue"]
        commission = v["commission"]
        services = v["services"]
        return_amount = v["return_amount"]
        ozon_expenses = commission + sum(services.values())

        ad_click_sku = ad_click.get(sku, 0.0)
        ad_order_sku = ad_order.get(sku, 0.0)
        ad_expense = ad_click_sku + ad_order_sku
        total_ozon_with_ads = ozon_expenses - ad_expense

        total_ad_all += ad_expense
        total_revenue_all += revenue

        prices_list = v.get("prices") or []
        avg_price = (sum(prices_list) / len(prices_list)) if prices_list else None

        drr_vikup = (ad_expense / revenue * 100) if revenue else 0.0
        drr_orders = (ad_expense / revenue_orders * 100) if revenue_orders else 0.0

        pred_price = prices_by_sku.get(sku) or prices_by_offer.get(norm_sku(offer_id))

        if cost is None:
            total_cost = profit_after_ads = margin_after_ads = markup = None
            money_margin = None
        else:
            total_cost = cost * delivered
            profit = revenue + ozon_expenses - total_cost
            profit_after_ads = profit - ad_expense
            margin_after_ads = (profit_after_ads / revenue * 100) if revenue else 0
            markup = ((revenue + ozon_expenses - ad_expense) / total_cost - 1) * 100 if total_cost > 0 else None
            money_in = revenue + ozon_expenses - ad_expense
            money_margin = (money_in / total_cost - 1) * 100 if total_cost > 0 else None

        row_out = {
            "Артикул": offer_id,
            "SKU": sku,
            "Заказано, шт": total_orders,
            "Выкуплено, шт": delivered,
            "Процент выкупа, %": round(buy_percent, 2),
            "Процент отказа, %": round(refuse_percent, 2),
            "Отменено/не выкуплено, шт": cancelled,
            "В пути/прочее, шт": in_transit,
            "Количество в начислениях, шт": v["qty"],
            "Возвраты (по начислениям), ₽": round(return_amount, 2),
            "Выручка (по выкупу), ₽": round(revenue, 2),
            "Выручка по заказам, ₽": round(revenue_orders, 2),
            "Предельная цена на сегодня": None if pred_price is None else round(pred_price, 2),
            "Средняя цена реализации за период": None if avg_price is None else round(avg_price, 2),
            "Комиссия Ozon, ₽": round(commission, 2),
        }
        for tid, col_name in service_cols.items():
            row_out[col_name] = round(services.get(tid, 0.0), 2)
        row_out["Расходы Ozon, ₽"] = round(ozon_expenses, 2)
        row_out["Реклама за клик"] = round(ad_click_sku, 2)
        row_out["Реклама за заказ"] = round(ad_order_sku, 2)
        row_out["Всего услуги Ozon с рекламой, ₽"] = round(total_ozon_with_ads, 2)
        row_out["ДРР по заказам, %"] = round(drr_orders, 2)
        row_out["ДРР по выкупам, %"] = round(drr_vikup, 2)
        row_out["Себестоимость, ₽"] = None if total_cost is None else round(total_cost, 2)
        row_out["Прибыль после рекламы, ₽"] = None if profit_after_ads is None else round(profit_after_ads, 2)
        row_out["Маржа после рекламы, %"] = None if margin_after_ads is None else round(margin_after_ads, 2)
        row_out["Маржинальность (по деньгам), %"] = None if money_margin is None else round(money_margin, 2)
        row_out["Наценка на товар, %"] = None if markup is None else round(markup, 2)
        rows_out.append(row_out)

    df = pd.DataFrame(rows_out)

    example_order = [
        "Артикул", "SKU", "Заказано, шт", "Выкуплено, шт", "Процент выкупа, %",
        "Процент отказа, %", "Отменено/не выкуплено, шт", "В пути/прочее, шт",
        "Количество в начислениях, шт", "Возвраты (по начислениям), ₽",
        "Выручка (по выкупу), ₽", "Выручка по заказам, ₽",
        "Предельная цена на сегодня", "Средняя цена реализации за период",
        "Комиссия Ozon, ₽",
    ]
    service_order = [c for c in df.columns if c.startswith("Услуга:")]
    tail_order = [
        "Расходы Ozon, ₽", "Реклама за клик", "Реклама за заказ",
        "Всего услуги Ozon с рекламой, ₽", "ДРР по заказам, %", "ДРР по выкупам, %",
        "Себестоимость, ₽", "Прибыль после рекламы, ₽", "Маржа после рекламы, %",
        "Маржинальность (по деньгам), %", "Наценка на товар, %",
    ]
    final_cols = [c for c in example_order if c in df.columns] + service_order + [c for c in tail_order if c in df.columns]
    df = df[final_cols]

    numeric_cols = [c for c in df.columns if c not in (
        "Артикул", "SKU", "Процент выкупа, %", "Процент отказа, %",
        "Предельная цена на сегодня", "Средняя цена реализации за период",
        "ДРР по заказам, %", "ДРР по выкупам, %", "Маржа после рекламы, %",
        "Маржинальность (по деньгам), %", "Наценка на товар, %",
    )]
    totals = {"Артикул": "ИТОГО", "SKU": ""}
    for c in numeric_cols:
        if pd.api.types.is_numeric_dtype(df[c]):
            totals[c] = round(df[c].sum(), 2)
        else:
            totals[c] = None
    totals["Процент выкупа, %"] = round(delivered_all / total_orders_all * 100, 2) if total_orders_all else None
    totals["Процент отказа, %"] = round((cancelled_all + returned_all) / total_orders_all * 100, 2) if total_orders_all else None
    totals["Средняя цена реализации за период"] = round(totals["Выручка (по выкупу), ₽"] / delivered_all, 2) if delivered_all else None
    totals["ДРР по выкупам, %"] = round(total_ad_all / total_revenue_all * 100, 2) if total_revenue_all else None
    totals["ДРР по заказам, %"] = round(total_ad_all / totals["Выручка по заказам, ₽"] * 100, 2) if totals.get("Выручка по заказам, ₽") else None
    if totals.get("Себестоимость, ₽") and totals["Себестоимость, ₽"] > 0:
        totals["Маржа после рекламы, %"] = round(totals["Прибыль после рекламы, ₽"] / totals["Выручка (по выкупу), ₽"] * 100, 2) if totals.get("Выручка (по выкупу), ₽") else None
        totals["Наценка на товар, %"] = round(
            (totals["Выручка (по выкупу), ₽"] + totals["Расходы Ozon, ₽"] - totals["Реклама за клик"] - totals["Реклама за заказ"])
            / totals["Себестоимость, ₽"] * 100 - 100, 2
        )
        totals["Маржинальность (по деньгам), %"] = round(
            (totals["Выручка (по выкупу), ₽"] + totals["Расходы Ozon, ₽"] - totals["Реклама за клик"] - totals["Реклама за заказ"])
            / totals["Себестоимость, ₽"] * 100 - 100, 2
        )
    else:
        totals["Маржа после рекламы, %"] = None
        totals["Наценка на товар, %"] = None
        totals["Маржинальность (по деньгам), %"] = None

    df = pd.concat([df, pd.DataFrame([totals])], ignore_index=True)

    out_dir = os.path.join("reports_by_month", month_str)
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"unit_economics_{month_str}.xlsx")
    if backup and os.path.exists(out):
        backup_path = out.replace(".xlsx", f"_backup_{date.today().isoformat()}.xlsx")
        os.replace(out, backup_path)
        print(f"Бэкап: {backup_path}")
    df.to_excel(out, index=False)
    style_excel(out)
    print(f"Отчёт сохранён: {out}")


def style_excel(path):
    wb = load_workbook(path)
    ws = wb.active
    green = PatternFill("solid", fgColor="C6EFCE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    red = PatternFill("solid", fgColor="FFC7CE")
    total_fill = PatternFill("solid", fgColor="D9E1F2")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.freeze_panes = "B2"

    headers = [c.value for c in ws[1]]
    header_to_idx = {h: i + 1 for i, h in enumerate(headers)}

    service_idxs = [idx for h, idx in header_to_idx.items() if h and str(h).startswith("Услуга:")]
    if service_idxs:
        first_s = min(service_idxs)
        last_s = max(service_idxs)
        for col in range(first_s, last_s + 1):
            ws.column_dimensions[get_column_letter(col)].outline_level = 1

    profit_idx = header_to_idx.get("Прибыль после рекламы, ₽", 1)
    margin_idx = header_to_idx.get("Маржа после рекламы, %", 1)
    money_margin_idx = header_to_idx.get("Маржинальность (по деньгам), %", 1)
    last_row = ws.max_row

    for row in range(2, last_row + 1):
        c = ws.cell(row=row, column=margin_idx)
        if isinstance(c.value, (int, float)):
            c.fill = green if c.value >= 20 else (yellow if c.value >= 0 else red)
        c = ws.cell(row=row, column=money_margin_idx)
        if isinstance(c.value, (int, float)):
            c.fill = green if c.value >= 30 else (yellow if c.value >= 0 else red)
        c = ws.cell(row=row, column=profit_idx)
        if isinstance(c.value, (int, float)):
            c.font = Font(color="006100" if c.value >= 0 else "9C0006", bold=True)

    for cell in ws[last_row]:
        cell.fill = total_fill
        cell.font = Font(bold=True)

    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        max_len = max((len(str(c.value)) for c in col if c.value is not None), default=10)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 45)

    wb.save(path)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--month", help="Один месяц в формате YYYY-MM")
    parser.add_argument("--from", dest="month_from", help="Начало диапазона YYYY-MM")
    parser.add_argument("--to", dest="month_to", help="Конец диапазона YYYY-MM")
    parser.add_argument("--refresh", action="store_true",
                        help="Обновить все месяцы, папки которых уже есть в reports_by_month/")
    parser.add_argument("--no-backup", action="store_true",
                        help="Не делать бэкап старого файла перед перезаписью")
    parser.add_argument("--closed-only", action="store_true",
                        help="При --refresh пропускать текущий незакрытый месяц")
    args = parser.parse_args()

    if args.refresh:
        months = existing_months()
        if args.closed_only:
            today_month = date.today().strftime("%Y-%m")
            months = [m for m in months if m < today_month]
        if not months:
            print("В reports_by_month/ нет папок месяцев — нечего обновлять")
            return
        print(f"Найдено месяцев для обновления: {months}")
    elif args.month:
        months = [args.month]
    elif args.month_from and args.month_to:
        months = month_range(args.month_from, args.month_to)
    else:
        months = [date.today().strftime("%Y-%m")]

    costs = load_costs()
    sku_to_offer = build_sku_to_offer()
    types = fetch_types()

    # Главный источник цен — API Ozon, актуально на сегодня
    try:
        prices_by_sku = fetch_limit_prices_from_api()
    except Exception as e:
        print("Не удалось получить цены из API:", e)
        prices_by_sku = {}

    # Excel — только как запасной вариант, если API ничего не вернул
    if not prices_by_sku:
        print("API не вернул цены — пробуем Excel как запасной вариант")
        prices_by_sku = load_prices()

    for month_str in months:
        print(f"\n########## {month_str} ##########")
        build_report(month_str, costs, sku_to_offer, types,
                     prices_by_sku, prices_by_offer, backup=not args.no_backup)


if __name__ == "__main__":
    main()

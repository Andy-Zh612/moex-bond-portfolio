import re
from datetime import date, datetime, timedelta
import requests
from bs4 import BeautifulSoup
import os

from calculations import _parse_date


ISS_BASE = os.getenv("MOEX_ISS_BASE", "https://iss.moex.com/iss").rstrip("/")


SMARTLAB_URL = "https://smart-lab.ru/q/bonds/{code}/"


CBR_KEYRATE_URL = "https://www.cbr.ru/hd_base/KeyRate/"


HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; bond-portfolio-script/1.0)"}


_RATING_CACHE = {}


_KEY_RATE_CACHE = {}


RATING_TO_RISK = {
    "AAA": "Низкий", "AA+": "Низкий", "AA": "Низкий", "AA-": "Умеренный",
    "A+": "Повышенный", "A": "Повышенный", "A-": "Повышенный",
    "BBB+": "Высокий", "BBB": "Высокий", "BBB-": "Высокий",
    "BB+": "Очень высокий", "BB": "Очень высокий", "BB-": "Очень высокий",
    "B+": "Очень высокий", "B": "Очень высокий", "B-": "Очень высокий",
    "CCC": "Очень высокий", "CC": "Очень высокий",
    "C": "Очень высокий", "D": "Очень высокий",
}


def _get_json(path, params=None):
    """Повторяет запрос к ISS при обрыве связи или временной ошибке сервера."""
    import time

    params = dict(params or {})
    params["iss.meta"] = "off"
    for attempt in range(4):
        try:
            resp = requests.get(f"{ISS_BASE}{path}", params=params,
                                headers=HTTP_HEADERS, timeout=30)
            resp.raise_for_status()
            return resp.json()
        except requests.HTTPError as exc:
            if exc.response is None or exc.response.status_code not in (408, 429, 500, 502, 503, 504):
                raise
            if attempt == 3:
                raise
        except (requests.ConnectionError, requests.Timeout, requests.exceptions.ChunkedEncodingError,
                requests.exceptions.JSONDecodeError):
            if attempt == 3:
                raise
        delay = 2 ** attempt
        print(f"Мосбиржа: сбой запроса {path}, повтор {attempt + 1}/3 через {delay} с")
        time.sleep(delay)


def _find_security(isin):
    """Ищет бумагу на бирже по ISIN. Возвращает (secid, primary_board, type)."""
    data = _get_json("/securities.json", {"q": isin})
    block = data.get("securities", {})
    cols = block.get("columns", [])
    for row in block.get("data", []):
        item = dict(zip(cols, row))
        if (item.get("isin") or "").upper() == isin.upper():
            return (item.get("secid"), item.get("primary_boardid"),
                    item.get("type"), item.get("emitent_title"))
    return None, None, None, None


def _pick_board_row(rows, primary_board):
    """Выбирает строку нужного режима торгов из списка строк по бумаге."""
    if not rows:
        return None
    for row in rows:
        if row.get("BOARDID") == primary_board:
            return row
    for row in rows:
        if row.get("YIELDATPREVWAPRICE") is not None:
            return row
    return rows[0]


def rating_to_risk(rating):
    """Преобразует рейтинг в уровень риска."""
    if not rating or rating == "н/д":
        return "Не определён"
    code = rating.strip().upper()
    if code.startswith("RU"):
        code = code[2:]
    return RATING_TO_RISK.get(code, "Не определён")


def _extract_smartlab_rating(html):
    """Извлекает кредитный рейтинг из HTML страницы облигации smart-lab."""
    soup = BeautifulSoup(html, "html.parser")
    for row in soup.find_all("div", class_="quotes-simple-table__row"):
        label = row.find("div", class_="quotes-simple-table__item")
        if not label or "кредитный рейтинг" not in label.get_text(strip=True).lower():
            continue
        value_div = row.find("div", class_="linear-progress-bar__text")
        value = (value_div or row).get_text(" ", strip=True)
        value = value.replace("Кредитный рейтинг", "").strip()
        if value and value not in ("-", "—", "н/д"):
            return value
    return None


def fetch_smartlab_rating(isin, secid=None):
    """Возвращает кредитный рейтинг облигации со smart-lab.ru.

    На smart-lab у каждого выпуска есть отдельная страница
    https://smart-lab.ru/q/bonds/<код>/ с блоком «Кредитный рейтинг».
    В адресе используется либо ISIN (корпоративные выпуски), либо биржевой
    код SECID, поэтому пробуем оба варианта. Результат кэшируется.
    """
    for code in (isin, secid):
        if not code:
            continue
        code = code.strip()
        if code in _RATING_CACHE:
            cached = _RATING_CACHE[code]
            if cached:
                return cached
            continue
        try:
            resp = requests.get(SMARTLAB_URL.format(code=code),
                                headers=HTTP_HEADERS, timeout=20)
        except requests.RequestException:
            _RATING_CACHE[code] = None
            continue
        if resp.status_code != 200:
            _RATING_CACHE[code] = None
            continue
        rating = _extract_smartlab_rating(resp.text)
        _RATING_CACHE[code] = rating
        if rating:
            return rating
    return None


def fetch_key_rate():
    """Возвращает текущую ключевую ставку ЦБ РФ, % (или None).

    Ставка парсится со страницы https://www.cbr.ru/hd_base/KeyRate/.
    """
    if "rate" in _KEY_RATE_CACHE:
        return _KEY_RATE_CACHE["rate"]
    rate = None
    try:
        resp = requests.get(CBR_KEYRATE_URL, headers=HTTP_HEADERS, timeout=25)
        table = re.search(r"<table.*?</table>", resp.text, re.S)
        if table:
            rows = re.findall(r"<tr.*?</tr>", table.group(0), re.S)
            parsed = []
            for row in rows:
                cells = [re.sub(r"<[^>]+>", "", c).strip()
                         for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row, re.S)]
                if len(cells) == 2:
                    try:
                        parsed.append((datetime.strptime(cells[0], "%d.%m.%Y").date(),
                                       float(cells[1].replace(",", "."))))
                    except ValueError:
                        continue
            if parsed:
                rate = max(parsed, key=lambda x: x[0])[1]
    except requests.RequestException:
        rate = None
    _KEY_RATE_CACHE["rate"] = rate
    return rate


def fetch_bondization(secid):
    """Возвращает графики купонов и амортизаций/погашений по бумаге."""
    path = f"/securities/{secid}/bondization.json"
    result = {"coupons": [], "amortizations": []}
    for start in range(0, 100000, 100):
        page = _get_json(path, {"limit": 100, "start": start})
        for name, items in result.items():
            block = page[name]
            rows = [dict(zip(block["columns"], r)) for r in block["data"]]
            if rows and items and rows[0] == items[0]:
                raise ValueError(f"{secid}: повтор страницы {name}")
            items.extend(rows)
        if all(len(page[k]["data"]) < 100 for k in result):
            return result["coupons"], result["amortizations"]
    raise ValueError(f"{secid}: график выплат не загружен полностью")


def history_rows(board, day, ticker=""):
    suffix = "/" + ticker if ticker else ""
    path = f"/history/engines/stock/markets/bonds/boards/{board}/securities{suffix}.json"
    start = 0
    while True:
        page = _get_json(path, {"from": day.isoformat(), "till": day.isoformat(),
                                "start": start})
        block = page["history"]
        for values in block["data"]:
            row = dict(zip(block["columns"], values))
            if _parse_date(row["TRADEDATE"]) == day:
                yield row
        start += len(block["data"])
        if not block["data"] or start >= page["history.cursor"]["data"][0][1]:
            break


def load_comparison(bonds, day):
    """Текущие количества переоцениваются по историческим ценам с НКД."""
    if not day:
        return []
    for b in bonds:
        try:
            row = next(history_rows(b["board"], day, b["secid"]), None)
            if not row or any(row.get(k) is None for k in
                              ("WAPRICE", "ACCINT", "FACEVALUE", "YIELDATWAP", "DURATION")):
                continue
            price = row["WAPRICE"] * row["FACEVALUE"] / 100 + row["ACCINT"]
            if price > 0 and row["DURATION"] > 0:
                b.update(hist_price=price, hist_duration=row["DURATION"] / 365,
                         hist_yield=row["YIELDATWAP"])
        except (requests.RequestException, ValueError, KeyError) as exc:
            print(f"История {b['isin']}: {exc}")
    try:
        return sorted((r["DURATION"] / 365, r["YIELDATWAP"])
                      for r in history_rows("TQOB", day)
                      if r["SECID"].startswith("SU26") and r.get("FACEUNIT") in ("RUB", "SUR")
                      and r.get("DURATION") and r.get("YIELDATWAP") is not None)
    except (requests.RequestException, ValueError, KeyError) as exc:
        print(f"История ОФЗ: {exc}")
        return []


def market_quote(row, md):
    # Цена и доходность должны относиться к одной сделке или одной оценке.
    day = _parse_date(md.get("TRADEDATE")) or _parse_date(md.get("SYSTIME"))
    prev = _parse_date(row.get("PREVDATE"))
    if (day and (not prev or day > prev) and (md.get("LAST") or 0) > 0
            and md.get("NUMTRADES", 1) != 0):
        return md["LAST"], md.get("YIELD"), day, "Последняя сделка"
    if (row.get("PREVWAPRICE") or 0) > 0:
        return row["PREVWAPRICE"], row.get("YIELDATPREVWAPRICE"), prev, "Оценка прошлой сессии"
    return row.get("PREVPRICE") or row.get("PREVLEGALCLOSEPRICE"), None, prev, "Только цена"


def fetch_bond(isin):
    """Возвращает словарь с параметрами облигации по её ISIN."""
    bond = {
        "isin": isin, "name": "не найдено", "rating": "н/д",
        "ytm": None, "coupon_percent": None, "coupon_rub": None,
        "price": None, "clean_price": None, "maturity": None, "offer": None,
        "risk": "Не определён",
        "secid": None, "facevalue": 1000, "benchmark": None, "spread": None,
        "duration": None, "issuename": None, "offer_price_pct": None,
        "coupons": [], "amortizations": [],
    }
    try:
        secid, primary_board, sec_type, issuer = _find_security(isin)
        bond["issuer"] = issuer
        if not secid:
            print(f"  ! {isin}: бумага не найдена на MOEX")
            return bond

        data = _get_json(f"/engines/stock/markets/bonds/securities/{secid}.json")
        sec_cols = data["securities"]["columns"]
        rows = [dict(zip(sec_cols, r)) for r in data["securities"]["data"]]
        row = _pick_board_row(rows, primary_board)
        if not row:
            print(f"  ! {isin}: нет данных по режиму торгов")
            return bond

        md = next((dict(zip(data["marketdata"]["columns"], values))
                   for values in data["marketdata"]["data"]
                   if values[data["marketdata"]["columns"].index("BOARDID")] == row["BOARDID"]), {})
        duration_days = md.get("DURATION")
        price_pct, ytm, day, source = market_quote(row, md)
        bond.update(price_date=day, price_source=source,
                    settlement=_parse_date(row.get("SETTLEDATE")))

        bond["name"] = row.get("SHORTNAME") or row.get("SECNAME") or secid
        bond["secid"] = secid
        bond["board"] = row["BOARDID"]
        bond["quote_date"] = _parse_date(row.get("PREVDATE"))
        bond["prev_yield"] = row.get("YIELDATPREVWAPRICE")
        bond["ytm"] = ytm
        bond["coupon_percent"] = row.get("COUPONPERCENT")
        bond["coupon_rub"] = row.get("COUPONVALUE")
        bond["maturity"] = _parse_date(row.get("MATDATE"))
        put = _parse_date(row.get("PUTOPTIONDATE"))
        offer = _parse_date(row.get("OFFERDATE"))
        call = _parse_date(row.get("CALLOPTIONDATE"))
        bond["offer"] = put or (offer if offer != call else None)
        if bond["offer"] and bond["offer"] == _parse_date(row.get("BUYBACKDATE")):
            bond["offer_price_pct"] = row.get("BUYBACKPRICE")
        bond["facevalue"] = row.get("FACEVALUE")
        # Дюрация MOEX приходит в днях — переводим в годы.
        if duration_days:
            bond["duration"] = round(duration_days / 365.0, 2)

        # Цена за одну бумагу, ₽: цена в % от номинала + накопленный купон (НКД).
        face = bond["facevalue"]
        nkd = row.get("ACCRUEDINT")
        if price_pct is not None and face is not None:
            # Чистая цена — без НКД (используется в расчётах доходностей).
            bond["market_pct"] = price_pct
            bond["clean_price"] = round(price_pct / 100 * face, 2)
            # Без НКД полную цену определить нельзя.
            if nkd is not None:
                bond["price"] = round(price_pct / 100 * face + nkd, 2)

        # Параметры плавающего купона (бенчмарк + спред) из описания бумаги.
        try:
            desc = _get_json(f"/securities/{secid}.json")
            params = {r[0]: r[2] for r in desc["description"]["data"]}
            bond["benchmark"] = params.get("COUPON_BENCHMARK")
            bond["issuename"] = params.get("ISSUENAME")
            spread = params.get("COUPON_BENCHMARK_SPREAD")
            bond["spread"] = float(spread) if spread not in (None, "") else None
        except (requests.RequestException, KeyError, ValueError):
            pass

        # Графики купонов и амортизаций/погашений.
        try:
            bond["coupons"], bond["amortizations"] = fetch_bondization(secid)
        except (requests.RequestException, KeyError):
            pass

        # Рейтинг: ОФЗ (AAA) -> smart-lab -> "н/д".
        is_ofz = sec_type == "ofz_bond" or str(row.get("SECID", "")).startswith("SU")
        rating = "AAA" if is_ofz else None
        if not rating:
            rating = fetch_smartlab_rating(isin, row.get("SECID"))
        bond["rating"] = rating or "н/д"
        bond["risk"] = rating_to_risk(bond["rating"])
    except requests.RequestException as exc:
        print(f"  ! {isin}: ошибка сети — {exc}")
    return bond


def index_snapshot(code, today, quote_date=None):
    """Последняя опубликованная доходность индекса за десять дней."""
    start = today - timedelta(days=10)
    try:
        block = _get_json(
            f"/history/engines/stock/markets/index/securities/{code}.json",
            {"from": start.isoformat(), "till": today.isoformat()},
        )["history"]
        for data in reversed(block["data"]):
            item = dict(zip(block["columns"], data))
            if item["SECID"] != code or item["YIELD"] is None:
                continue
            day = date.fromisoformat(item["TRADEDATE"])
            if start <= day <= today and (quote_date is None or day == quote_date):
                days = item.get("DURATION")
                return float(item["YIELD"]) / 100, float(days) / 365 if days else None, day
    except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
        print(f"{code}: {exc}")
    return None


def fetch_fund(code, qty, entry):
    """Цена за пай в рублях. Расходы УК уже отражены в цене."""
    data = _get_json(f"/engines/stock/markets/shares/securities/{code}.json")

    def main_board(key):
        table = data[key]
        for values in table["data"]:
            row = dict(zip(table["columns"], values))
            if row.get("BOARDID") == "TQBR" and row.get("SECID") == code:
                return row
        return {}

    sec, md = main_board("securities"), main_board("marketdata")
    day = _parse_date(md.get("TRADEDATE") or md.get("SYSTIME"))
    prev = _parse_date(sec.get("PREVDATE"))
    live = (day and (not prev or day > prev) and (md.get("NUMTRADES") or 0) > 0
            and (md.get("LAST") or 0) > 0)
    price = md["LAST"] if live else sec.get("PREVPRICE")
    if not live:
        day = prev
    if not day or not price or price <= 0:
        raise ValueError(f"{code}: нет цены пая или даты. Книга не обновлена.")
    fund = dict(code=code, qty=qty, entry=entry, price=price, day=day,
                settlement=_parse_date(sec.get("SETTLEDATE")), value=qty * price,
                source="Сделка" if live else "Прошлая сессия", annual=None)
    target = day - timedelta(days=90)
    try:
        table = _get_json(f"/history/engines/stock/markets/shares/boards/TQBR/securities/{code}.json",
                          {"from": (target - timedelta(days=10)).isoformat(),
                           "till": target.isoformat()})["history"]
        for values in reversed(table["data"]):
            row = dict(zip(table["columns"], values))
            start = _parse_date(row.get("TRADEDATE"))
            if start and start <= target and (row.get("CLOSE") or 0) > 0:
                fund.update(start=start, base=row["CLOSE"],
                            annual=(price / row["CLOSE"]) ** (365 / (day - start).days) - 1)
                break
    except (requests.RequestException, KeyError, ValueError) as exc:
        print(f"{code}: нет истории для годового сценария ({exc})")
    return fund

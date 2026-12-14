"""Котировки и графики выплат Мосбиржи, ставка ЦБ и рейтинги Smart-Lab."""

import os
import re
from datetime import date, datetime, timedelta

import requests
from bs4 import BeautifulSoup

from calculations import _parse_date


ISS_BASE = os.getenv("MOEX_ISS_BASE", "https://iss.moex.com/iss").rstrip("/")
SMARTLAB_URL = "https://smart-lab.ru/q/bonds/{code}/"
CBR_KEYRATE_URL = "https://www.cbr.ru/hd_base/KeyRate/"
HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; bond-portfolio-script/1.0)"}

# Кэш рейтингов smart-lab: код бумаги -> рейтинг (или None, если не найден).
_RATING_CACHE = {}

# Соответствие рейтинга уровню риска (национальная шкала, без префикса "ru").
# Начиная с BBB уровень риска считается высоким.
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
    """GET-запрос к ISS MOEX с возвратом JSON."""
    params = dict(params or {})
    params["iss.meta"] = "off"
    resp = requests.get(f"{ISS_BASE}{path}", params=params,
                        headers=HTTP_HEADERS, timeout=30)
    resp.raise_for_status()
    return resp.json()


def _find_security(isin):
    """Возвращает биржевой код, режим торгов, тип бумаги и эмитента."""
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
    return rate


def fetch_bondization(secid):
    """Возвращает графики купонов и амортизаций/погашений по бумаге."""
    data = _get_json(f"/securities/{secid}/bondization.json", {"limit": 100})
    coupons = [dict(zip(data["coupons"]["columns"], r))
               for r in data["coupons"]["data"]]
    amortizations = [dict(zip(data["amortizations"]["columns"], r))
                     for r in data["amortizations"]["data"]]
    return coupons, amortizations


def fetch_ofz_curve(quote_date=None):
    """Кривая доходности ОФЗ: отсортированный список (дюрация_лет, доходность_%)."""
    curve = []
    try:
        data = _get_json(
            "/engines/stock/markets/bonds/boards/TQOB/securities.json",
            {"iss.only": "securities,marketdata",
             "securities.columns": "SECID,YIELDATPREVWAPRICE,PREVDATE",
             "marketdata.columns": "SECID,BOARDID,DURATION"},
        )
        # Рублёвые ОФЗ-ПД. Исключаем флоатеры, индексируемые и амортизируемые бумаги.
        yields = {code: y for code, y, day in data["securities"]["data"]
                  if code.startswith("SU26") and y is not None
                  and (quote_date is None or _parse_date(day) == quote_date)}
        for r in data["marketdata"]["data"]:
            secid, _board, dur_days = r
            if dur_days and secid in yields:
                curve.append((dur_days / 365.0, yields[secid]))
        curve.sort()
    except (requests.RequestException, KeyError) as exc:
        print(f"Кривая ОФЗ недоступна ({exc})")
    return curve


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

        # Доходность к погашению и дюрация: из marketdata нужного режима торгов.
        ytm = row.get("YIELDATPREVWAPRICE")
        duration_days = None
        md_cols = data["marketdata"]["columns"]
        for md_row in data["marketdata"]["data"]:
            md = dict(zip(md_cols, md_row))
            if md.get("BOARDID") == row.get("BOARDID"):
                if ytm is None and md.get("YIELD"):
                    ytm = md["YIELD"]
                duration_days = md.get("DURATION")
                break

        bond["name"] = row.get("SHORTNAME") or row.get("SECNAME") or secid
        bond["secid"] = secid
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
        price_pct = row.get("PREVPRICE")
        if price_pct is None:
            price_pct = row.get("PREVLEGALCLOSEPRICE")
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
        except (requests.RequestException, KeyError, ValueError) as exc:
            print(f"{isin}: параметры купона недоступны ({exc})")

        try:
            bond["coupons"], bond["amortizations"] = fetch_bondization(secid)
        except (requests.RequestException, KeyError) as exc:
            print(f"{isin}: график выплат недоступен ({exc})")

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

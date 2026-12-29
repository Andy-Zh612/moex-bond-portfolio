import math
from collections import defaultdict
from datetime import date, datetime, timedelta

from settings import MARKET_EXIT_PRICES, OFFER_PAYMENTS, OFFER_PRICES, OFFER_RATE


def _days_in_year(year):
    """Число дней в году (365 или 366) — для расчёта купона по факту дней."""
    return 366 if (year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)) else 365


def _parse_date(value):
    """'2026-12-02' -> datetime.date (или None)."""
    if not value:
        return None
    try:
        return datetime.strptime(str(value)[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def interp_ofz_yield(curve, duration):
    """Линейная интерполяция доходности ОФЗ по дюрации (или None)."""
    if not curve or duration is None:
        return None
    if not curve[0][0] <= duration <= curve[-1][0]:
        return None
    if duration == curve[0][0]:
        return curve[0][1]
    for (d1, y1), (d2, y2) in zip(curve, curve[1:]):
        if d1 <= duration <= d2:
            if d2 == d1:
                return y1
            w = (duration - d1) / (d2 - d1)
            return y1 + w * (y2 - y1)
    return None


def _face_at(bond, on_date):
    """Остаток номинала на дату (₽ на 1 бумагу).

    MOEX в поле FACEVALUE отдаёт уже текущий (непогашенный) номинал, поэтому
    вычитаются только амортизации, наступающие после сегодняшнего дня и не
    позднее запрошенной даты.
    """
    face = bond.get("facevalue")
    if face is None:
        return None
    today = (bond.get("settlement") or date.today())
    for a in bond["amortizations"]:
        d = _parse_date(a.get("amortdate"))
        if d and today < d <= on_date and a.get("value_rub"):
            face -= a["value_rub"]
    return max(face, 0)


def _coupon_rate_percent(bond, key_rate):
    """Текущая купонная ставка, % годовых.

    Для флоатеров (бенчмарк RREFKEYR) ставка неизвестна и оценивается как
    «текущая ключевая ставка ЦБ + спред».
    """
    rate = bond.get("coupon_percent")
    if (rate is None and bond.get("benchmark") == "RREFKEYR"
            and bond.get("spread") is not None and key_rate is not None):
        rate = key_rate + bond["spread"]
    return rate


def _coupons_per_year(bond):
    """Оценка числа купонных выплат в год по графику купонов."""
    dates = sorted(d for d in (_parse_date(c.get("coupondate"))
                               for c in bond["coupons"]) if d)
    if len(dates) < 2:
        return 1
    gaps = sorted((b - a).days for a, b in zip(dates, dates[1:])
                  if (b - a).days > 0)
    if not gaps:
        return 1
    return max(1, round(365 / gaps[len(gaps) // 2]))


def annual_coupon_rub(bond, key_rate):
    """Годовой купон в ₽ на 1 бумагу по текущему номиналу.

    Если ставка известна (в % от номинала), переводим её в рубли с учётом
    текущего непогашенного номинала — это важно для амортизируемых выпусков.
    """
    face = _face_at(bond, (bond.get("settlement") or date.today()))
    rate = _coupon_rate_percent(bond, key_rate)
    if rate is not None and face is not None:
        return rate / 100 * face
    if bond.get("coupon_rub"):
        return bond["coupon_rub"] * _coupons_per_year(bond)
    return None


def current_yield(bond, key_rate):
    """Текущая доходность (брутто), %: годовой купон / чистая цена.

    НДФЛ не учитывается (брутто). Чистая цена — без НКД.
    """
    price = bond.get("clean_price")
    annual = annual_coupon_rub(bond, key_rate)
    if not price or annual is None:
        return None
    return round(annual / price * 100, 2)


def _dated_coupons(bond, key_rate, start, end):
    """Фактические суммы и оценки купонов. None означает отсутствие данных."""
    coupons = sorted(
        ((d, c) for c in bond["coupons"]
         if (d := _parse_date(c.get("coupondate")))),
        key=lambda item: item[0],
    )
    previous = None
    for d, coupon in coupons:
        period_start = _parse_date(coupon.get("startdate")) or previous
        previous = d
        if not start <= d <= end:
            continue
        value = coupon.get("value_rub")
        if value == 0 and (bond.get("benchmark") or bond.get("coupon_percent") != 0):
            value = None
        kind = "Купон"
        if value is None and d >= date.today() and period_start and period_start < d:
            rate = coupon.get("valueprc") or None
            if not rate and bond.get("benchmark") == "RREFKEYR":
                rate = None
                if key_rate is not None and bond.get("spread") is not None:
                    rate = key_rate + bond["spread"]
            elif rate is None and not bond.get("benchmark") and bond.get("coupon_percent"):
                if not bond.get("offer") or d <= bond["offer"]:
                    rate = bond.get("coupon_percent")
            face = _face_at(bond, d - timedelta(days=1))
            if rate is not None and face is not None:
                value = round(rate / 100 * face * (d - period_start).days
                              / _days_in_year(d.year), 2)
                kind = "Купон (оценка)"
        yield d, value, kind


def _residual_accrued_coupon(bond, key_rate, exit_date):
    """Оценка НКД при выходе между купонными датами."""
    previous = None
    for d, coupon in sorted(
        ((d, c) for c in bond["coupons"]
         if (d := _parse_date(c.get("coupondate")))),
        key=lambda item: item[0],
    ):
        if d == exit_date:
            return 0.0
        if d > exit_date:
            period_start = _parse_date(coupon.get("startdate")) or previous
            if period_start is None:
                return None
            if exit_date <= period_start:
                return 0.0
            _, value, _ = next(_dated_coupons(bond, key_rate, d, d))
            if value is None:
                return None
            return value * (exit_date - period_start).days / (d - period_start).days
        previous = d
    return 0.0 if bond.get("coupon_percent") == 0 else None


def redemption_schedule(bond):
    """Будущие выплаты тела без предположения об исполнении оферты."""
    today = (bond.get("settlement") or date.today())
    remaining = bond.get("facevalue")
    if not remaining:
        return []
    maturity = bond.get("maturity")
    schedule = []
    for a in sorted(bond["amortizations"],
                    key=lambda item: _parse_date(item.get("amortdate")) or date.max):
        d = _parse_date(a.get("amortdate"))
        value = a.get("value_rub")
        if not d or d <= today or (maturity and d > maturity) or not value:
            continue
        paid = min(remaining, value)
        schedule.append((d, paid))
        remaining = round(remaining - paid, 2)
        if remaining <= 0:
            return schedule
    if maturity and maturity > today:
        schedule.append((maturity, remaining))
    return schedule


def _planned_exit(bond):
    """Ближайшая будущая оферта или полное погашение."""
    schedule = redemption_schedule(bond)
    nominal = bond.get("facevalue")
    fully_repaid = schedule and sum(value for _, value in schedule) >= nominal - 0.005
    maturity = schedule[-1][0] if fully_repaid else bond.get("maturity")
    maturity = maturity if maturity and maturity > (bond.get("settlement") or date.today()) else None
    offer = bond.get("offer")
    if offer and offer > (bond.get("settlement") or date.today()) and (maturity is None or offer < maturity):
        return offer, True
    return maturity, False


def _xirr(flows):
    """Эффективная годовая ставка по датированным потокам (ACT/365)."""
    ordered = sorted((d, amount) for d, amount in flows.items() if amount)
    if len(ordered) < 2 or ordered[0][1] >= 0:
        return None
    # Для нетипичных потоков с несколькими сменами знака корень неоднозначен.
    if any(amount < 0 for _, amount in ordered[1:]):
        return None
    origin = ordered[0][0]
    terms = [((d - origin).days / 365, amount) for d, amount in ordered]

    def npv(log_rate):
        scale = max(0.0, -log_rate * terms[-1][0])
        return sum(amount * math.exp(-log_rate * years - scale)
                   for years, amount in terms)

    low, high = -1.0, 1.0
    while low > -512 and npv(low) < 0:
        low *= 2
    while high < 512 and npv(high) > 0:
        high *= 2
    if npv(low) < 0 or npv(high) > 0:
        return None
    for _ in range(75):
        mid = (low + high) / 2
        if npv(mid) > 0:
            low = mid
        else:
            high = mid
    return round(math.expm1((low + high) / 2) * 100, 2)


def net_cashflows(bond, key_rate, tax_rate=0.13, buy_fee=0.003,
                    exit_fee=0.0, offer_fixed_fee=0.0, exit_mode="planned"):
    """Датированные потоки одной бумаги с комиссиями и расчётным налогом."""
    clean = bond.get("clean_price")
    dirty = bond.get("price")
    nominal = bond.get("facevalue")
    exit_date, is_offer = _planned_exit(bond)
    today = bond.get("settlement", date.today())
    if not today or not clean or not dirty or not nominal or not exit_date:
        return None
    offer_payment = OFFER_PAYMENTS.get((bond.get("isin"), exit_date))
    if not (is_offer and exit_mode == "planned"):
        offer_payment = None

    coupon_dates = {_parse_date(c.get("coupondate")) for c in bond["coupons"]}
    if offer_payment:
        last_coupon, _, _ = offer_payment
        if today < last_coupon and last_coupon not in coupon_dates:
            return None
    elif bond.get("coupon_percent") != 0 and not any(
        d and d >= exit_date for d in coupon_dates
    ):
        return None

    buy_commission = clean * buy_fee
    # Удержание с полного купона. НКД входит в расходы при возврате тела.
    flows = defaultdict(float, {today: -(dirty + buy_commission)})
    annual_base = defaultdict(float)
    withheld = defaultdict(float)
    for d, value, _ in _dated_coupons(bond, key_rate, today + timedelta(days=1), exit_date):
        if value is None:
            return None
        tax = value * tax_rate
        annual_base[d.year] += value
        withheld[d.year] += tax
        flows[d] += value - tax

    principal = [(d, value) for d, value in redemption_schedule(bond) if d <= exit_date]
    remaining = max(0.0, round(nominal - sum(value for _, value in principal), 2))
    basis = dirty + buy_commission
    for d, value in principal:
        flows[d] += value
        annual_base[d.year] += value - basis * value / nominal

    if exit_mode == "market" and remaining > 0:
        price = MARKET_EXIT_PRICES.get(bond.get("isin"))
        if price is None or price <= 0:
            return None
        nkd = _residual_accrued_coupon(bond, key_rate, exit_date)
        if nkd is None:
            return None
        exit_proceeds = price + nkd - price * exit_fee
    elif is_offer and remaining > 0:
        if offer_payment:
            _, exit_proceeds, _ = offer_payment
        else:
            percent = OFFER_PRICES.get(bond.get("isin"), bond.get("offer_price_pct"))
            if percent is None or percent <= 0:
                return None
            nkd = _residual_accrued_coupon(bond, key_rate, exit_date)
            if nkd is None:
                return None
            exit_proceeds = remaining * percent / 100 + nkd
        offer_body = exit_proceeds if offer_payment else remaining * percent / 100
        exit_proceeds -= offer_body * OFFER_RATE
        exit_proceeds -= offer_fixed_fee / max(bond.get("quantity") or 1, 1)
    elif remaining > 0:
        return None
    else:
        exit_proceeds = 0.0
    flows[exit_date] += exit_proceeds
    annual_base[exit_date.year] += exit_proceeds - basis * remaining / nominal

    # Перерасчёт по одной бумаге: сальдирование внутри года, без иных сделок.
    for year, base in annual_base.items():
        settlement = max(d for d in flows if d.year == year)
        flows[settlement] += withheld[year] - max(0.0, base) * tax_rate
    return flows


def net_real_return(bond, key_rate, *args, **kwargs):
    return _xirr(net_cashflows(bond, key_rate, *args, **kwargs) or {})


def portfolio_xirr(bonds):
    combined = defaultdict(float)
    active = [b for b in bonds if b["quantity"] > 0]
    if len({b.get("settlement") for b in active}) != 1:
        return None
    for b in active:
        if not b.get("net_flows"):
            return None
        for day, amount in b["net_flows"].items():
            combined[day] += amount * b["quantity"]
    return _xirr(combined)


def build_coupon_flow(bonds, key_rate, start, end):
    """Денежный поток купонов и амортизаций в интервале дат [start, end].

    Для флоатеров (бенчмарк RREFKEYR) будущий купон считается по схеме
    «текущая ключевая ставка ЦБ + спред» за фактическое число дней периода.
    """
    payments = []
    for bond in bonds:
        qty = bond["quantity"]
        for d, value, kind in _dated_coupons(bond, key_rate, start, end):
            if value is not None:
                payments.append({
                    "date": d, "isin": bond["isin"], "name": bond["name"],
                    "kind": kind, "per_bond": value, "quantity": qty,
                    "total": round(value * qty, 2),
                })

        schedule = redemption_schedule(dict(bond, settlement=date.today()))
        fully_repaid = schedule and sum(value for _, value in schedule) >= bond["facevalue"] - 0.005
        for i, (d, value) in enumerate(schedule):
            if start <= d <= end:
                kind = "Погашение" if fully_repaid and i == len(schedule) - 1 else "Амортизация"
                payments.append({
                    "date": d, "isin": bond["isin"], "name": bond["name"],
                    "kind": kind, "per_bond": value, "quantity": qty,
                    "total": round(value * qty, 2),
                })


    payments.sort(key=lambda p: (p["date"], p["name"]))
    return payments


def common_quote_date(bonds):
    dates = {b.get("quote_date") for b in bonds if b.get("quantity", 0) > 0}
    if len(dates) == 1:
        day = dates.pop()
        if day and 0 <= (date.today() - day).days <= 10:
            return day
    return None


def account_rate(bonds, funds, tax_rate, stream="hold", shift=0.0):
    """Сценарная продажа паёв через 365 дней. Купоны БПИФ не начисляются."""
    active = [b for b in bonds if b["quantity"]]
    days = {b.get("settlement") for b in active} | {f["settlement"] for f in funds}
    if len(days) != 1 or None in days or not active:
        return None
    day = days.pop()
    flows = defaultdict(float)
    for b in active:
        if not b.get(stream):
            return None
        for t, amount in b[stream].items():
            flows[t] += amount * b["quantity"]
    for f in funds:
        if f["annual"] is None or abs((day - f["day"]).days) > 10:
            return None
        growth = max(-1, f["annual"] + shift)
        flows[day] -= f["value"]
        flows[day + timedelta(days=365)] += f["value"] * (1 + growth - max(growth, 0) * tax_rate)
    return _xirr(flows)

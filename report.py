import math
from collections import defaultdict
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference, ScatterChart, Series
from openpyxl.chart.marker import Marker
from openpyxl.chart.series import Series as PieSeries
from openpyxl.chart.data_source import AxDataSource, NumData, NumDataSource, NumVal, StrData, StrVal
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from settings import ANALYTICS_ISSUERS, BUY_FEE_RATE, EXIT_FEE_RATE, EXIT_MODE, INSTRUCTION_FEE, OFFER_FIXED_FEE
from calculations import _dated_coupons, _planned_exit, _xirr, account_rate, build_coupon_flow, common_quote_date, current_yield, interp_ofz_yield, net_cashflows
from market import index_snapshot


RISK_ORDER = {
    "Низкий": 0, "Умеренный": 1, "Повышенный": 2, "Высокий": 3,
    "Очень высокий": 4, "Не определён": 5,
}


THIN = Side(style="thin", color="B0B0B0")


BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")


HEADER_FONT = Font(bold=True, color="FFFFFF")


TITLE_FONT = Font(size=14, bold=True, color="1F4E78")


SECTION_FONT = Font(bold=True, color="1F4E78")


EDITABLE_FILL = PatternFill("solid", fgColor="FFF2CC")


def add_coupon_flow_sheet(wb, bonds, key_rate, tax_rate=0.13):
    """Добавляет лист с денежным потоком до конца текущего года."""
    today = date.today()
    year = today.year
    end = date(year, 12, 31)
    payments = build_coupon_flow(bonds, key_rate, today + timedelta(days=1), end)

    ws = wb.create_sheet("Купонный поток")

    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")

    columns = [
        ("Дата", 12), ("ISIN", 15), ("Название", 26), ("Тип выплаты", 18),
        ("Сумма на 1 бумагу, ₽", 18), ("Кол-во", 8),
        ("Новые деньги, ₽", 16), ("Накопительным итогом, ₽", 22), ("Итого, ₽", 14),
        ("НДФЛ, ₽", 12), ("Новые деньги после НДФЛ, ₽", 20),
    ]
    n_cols = len(columns)
    header_row = 4
    first_data = header_row + 1

    ws["A1"] = f"ДЕНЕЖНЫЙ ПОТОК ПО КУПОНАМ И АМОРТИЗАЦИЯМ ДО 31.12.{year}"
    ws["A1"].font = Font(size=14, bold=True, color="1F4E78")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    ws["A1"].alignment = Alignment(horizontal="center")

    note = f"После {today.strftime('%d.%m.%Y')} — {end.strftime('%d.%m.%Y')}."
    if key_rate is not None:
        note += (f" Ключевая ставка ЦБ: {key_rate:.2f}%. "
                 "Будущие купоны без объявленной суммы оценены по доступной ставке.")
    note += (" Колонка «Новые деньги» — только купоны; амортизации и погашения "
             "в неё не входят (это возврат тела вложений). "
             f"НДФЛ в таблице — оценка удержания с купонов по ставке {tax_rate:.0%}. "
             "Для резидентов 15% применяется к превышению 2,4 млн ₽ по соответствующей "
             "совокупности баз. Налог с результата по телу зависит от цены покупки.")
    ws["A2"] = note
    ws["A2"].font = Font(italic=True, size=10)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)

    for idx, (title, width) in enumerate(columns, start=1):
        cell = ws.cell(row=header_row, column=idx, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[header_row].height = 30

    for i, p in enumerate(payments):
        r = first_data + i
        ws.cell(row=r, column=1, value=p["date"]).number_format = "DD.MM.YYYY"
        ws.cell(row=r, column=2, value=p["isin"])
        ws.cell(row=r, column=3, value=p["name"])
        ws.cell(row=r, column=4, value=p["kind"])
        ws.cell(row=r, column=5, value=p["per_bond"]).number_format = "#,##0.00"
        ws.cell(row=r, column=6, value=p["quantity"])
        # Новые деньги: только купоны (амортизации и погашения — возврат тела).
        is_coupon = p["kind"].startswith("Купон")
        ws.cell(row=r, column=7,
                value=p["total"] if is_coupon else 0).number_format = "#,##0.00"
        # Накопительным итогом — накопленная сумма всех выплат (столбец «Итого»).
        ws.cell(row=r, column=8,
                value=f"=SUM($I${first_data}:$I{r})").number_format = "#,##0.00"
        ws.cell(row=r, column=9, value=p["total"]).number_format = "#,##0.00"
        # Исторической себестоимости лотов нет. Показываем оценку с купонов.
        tax = round(p["total"] * tax_rate, 2) if is_coupon else 0
        ws.cell(row=r, column=10, value=tax).number_format = "#,##0.00"
        ws.cell(row=r, column=11,
                value=round(p["total"] - tax, 2) if is_coupon else 0
                ).number_format = "#,##0.00"
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            cell.alignment = Alignment(
                horizontal="left" if c in (2, 3) else "center", vertical="center")

    total_row = first_data + len(payments)
    ws.cell(row=total_row, column=4, value=f"ИТОГО к концу {year} года, ₽")
    ws.cell(row=total_row, column=7,
            value=f"=SUM($G${first_data}:$G${total_row - 1})" if payments else 0).number_format = "#,##0.00"
    ws.cell(row=total_row, column=9,
            value=f"=SUM($I${first_data}:$I${total_row - 1})" if payments else 0).number_format = "#,##0.00"
    ws.cell(row=total_row, column=10,
            value=f"=SUM($J${first_data}:$J${total_row - 1})" if payments else 0).number_format = "#,##0.00"
    ws.cell(row=total_row, column=11,
            value=f"=SUM($K${first_data}:$K${total_row - 1})" if payments else 0).number_format = "#,##0.00"
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=total_row, column=c)
        cell.border = border
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = f"A{first_data}"
    return len(payments), total_row


def _norm(v, vmin, vmax):
    """Нормирует значение в диапазон 0..1 по логарифмической шкале.

    Логарифм растягивает мелкие суммы, иначе они «сливаются» у светлого края.
    """
    if vmax <= vmin:
        return 1.0
    if vmin <= 0 or v <= 0:
        return (v - vmin) / (vmax - vmin)
    lo, hi = math.log(vmin), math.log(vmax)
    return (math.log(v) - lo) / (hi - lo)


_GREEN_SHADES = [
    (0.00, (232, 245, 223)),   # самый светлый
    (0.20, (198, 226, 180)),
    (0.40, (159, 205, 130)),
    (0.60, (109, 176, 78)),
    (0.80, (56, 118, 29)),     # самый тёмный
]


def _month_color(ratio):
    """Цвет ячейки календаря: дискретные зелёные оттенки (резкий переход)."""
    ratio = max(0.0, min(1.0, ratio))
    rgb = _GREEN_SHADES[0][1]
    for threshold, color in _GREEN_SHADES:
        if ratio >= threshold:
            rgb = color
    return PatternFill("solid", fgColor="{:02X}{:02X}{:02X}".format(*rgb))


def _write_table(ws, col, headers, pairs):
    """Пишет таблицу (заголовок + строки) и возвращает (hdr, first, last)."""
    hr = 2
    for j, title in enumerate(headers):
        cell = ws.cell(row=hr, column=col + j, value=title)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = BORDER
    r = hr + 1
    for key, val in pairs:
        ws.cell(row=r, column=col, value=key).border = BORDER
        cell = ws.cell(row=r, column=col + 1, value=round(val, 2))
        cell.number_format = "#,##0"
        cell.border = BORDER
        r += 1
    return hr, hr + 1, r - 1


PERCENT = "0.00%"


RUBLES = "#,##0.00"


def report_layout(ws, widths, headers):
    edge = Side(style="thin", color="000000")
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    ws.sheet_view.showGridLines = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for row in ws:
        n = row[0].row
        if all(c.value is None for c in row):
            ws.row_dimensions[n].height = 9
            continue
        ws.row_dimensions[n].height = 38 if n in headers else 30
        for c in row:
            c.font = Font(name="Calibri", size=11, bold=n in headers, color="000000")
            c.alignment = Alignment(vertical="center", wrap_text=True)
            c.border = border


def fraction(rate):
    return rate / 100 if rate is not None else "н/д"


def add_position_chart(ws, positions):
    """Доли выпусков по полной стоимости на момент сборки книги."""
    amounts = [b["quantity"] * (b["price"] or 0) for b in positions]
    if not sum(amounts):
        return
    chart = PieChart()
    chart.title = "Структура портфеля по выпускам"
    chart.width = 25
    chart.height = 15
    series = PieSeries()
    names = [StrVal(idx=i, v=b["name"]) for i, b in enumerate(positions)]
    points = [NumVal(idx=i, v=value) for i, value in enumerate(amounts)]
    series.cat = AxDataSource(strLit=StrData(ptCount=len(names), pt=names))
    series.val = NumDataSource(numLit=NumData(ptCount=len(points), pt=points))
    chart.series.append(series)
    ws.add_chart(chart, f"A{ws.max_row + 3}")


def add_portfolio(ws, bonds, key_rate, tax):
    ws.append(["Выпуск", "Рейтинг", "Шт.", "Купоны за 365 дней после НДФЛ, ₽",
               "XIRR покупки", "XIRR удержания", "XIRR с платой за оферту",
               "Дата выхода", "Выход"])
    def sort_key(item):
        return ANALYTICS_ISSUERS.get(item["isin"], item["name"]), item["name"]

    positions = sorted(bonds, key=sort_key)
    for b in positions:
        day, end = b.get("settlement"), b["exit_date"]
        income = None
        if day and end and end > day and b.get("coupons") and b["hold"]:
            payments = [amount for _, amount, _ in _dated_coupons(
                b, key_rate, day + timedelta(days=1), min(end, day + timedelta(days=365)))]
            if None not in payments:
                income = round(sum(payments) * b["quantity"] * (1 - tax), 2)
        b["coupon_net_365"] = income
        offer = b["exit_is_offer"] and EXIT_MODE != "market"
        event = "Продажа" if EXIT_MODE == "market" else "Оферта" if offer else "Погашение"
        ws.append([b["name"], b["rating"], b["quantity"], income if income is not None else "н/д",
                   fraction(b["net_real_return"]), fraction(_xirr(b["hold"] or {})),
                   fraction(_xirr(b["stress"] or {})) if offer else "—",
                   end or "н/д", event if end else "н/д"])
        for c, fmt in zip(ws[ws.max_row][3:8], [RUBLES, PERCENT, PERCENT, PERCENT, "dd.mm.yyyy"]):
            c.number_format = fmt
    notes = {
        'E1': (
            'Новые деньги. '
            'Сравнивайте XIRR покупки разных выпусков с учётом срока, риска и купонов в рублях. '
            'Расчёт включает комиссию за покупку по текущей цене. '
            'Разница с XIRR удержания того же выпуска не служит критерием отбора.'
        ),
        'F1': (
            'Текущая позиция. '
            'Прогноз от сегодняшней полной цены без повторной комиссии за покупку. '
            'Для перекладки сравнивайте удержание старой бумаги и покупку новой на общем горизонте. '
            'Учитывайте цену продажи, комиссию, налог и условия реинвестирования.'
        ),
        'G1': (
            'Оферта. '
            'Показывает, как фиксированная плата за поручение меняет XIRR удержания. '
            'Сверьте тариф брокера перед предъявлением.'
        ),
    }
    for cell, text in notes.items():
        comment = Comment(text, "Портфель облигаций")
        comment.width = 380
        comment.height = 140
        ws[cell].comment = comment
    add_position_chart(ws, positions)
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "B2"
    report_layout(ws, [23, 12, 8, 24, 15, 16, 20, 16, 16], {1})
    ws.row_dimensions[1].height = 52


def add_analytics_sheet(wb, bonds):
    ws = wb.create_sheet("Аналитика")
    active = [b for b in bonds if b["quantity"] > 0]
    day = common_quote_date(active)
    stamp = day.strftime("%d.%m.%Y") if day else "нет общей даты"
    ws.append([f"Рынок на {stamp}", "Доходность до налога", "Дюрация, лет",
               "Портфель минус ориентир, б.п."])
    weights = [(b.get("hist_price") or 0) * b["quantity"] for b in active]

    def weighted(field):
        if not day or not weights or min(weights) <= 0 or any(b.get(field) is None for b in active):
            return None
        return sum(b[field] * v for b, v in zip(active, weights)) / sum(weights)

    y, term, spread = weighted("hist_yield"), weighted("hist_duration"), weighted("gspread")
    ws.append(["Облигации портфеля", fraction(y), term if term is not None else "н/д", "—"])
    ws.append(["ОФЗ по дюрации выпусков", fraction(y - spread / 100 if spread is not None else None),
               ws["C2"].value, spread if spread is not None else "н/д"])
    for code, label in [("RUCBTRNS", "Широкий рынок"), ("RUCBTR3YNS", "Среднесрочные"),
                        ("RUCBITR1Y", "До года")]:
        data = index_snapshot(code, date.today(), day) if day else None
        ws.append([f"{label} ({code})", data[0] if data else "н/д",
                   data[1] if data and data[1] is not None else "н/д",
                   (y - data[0] * 100) * 100 if data and y is not None else "н/д"])
    for row in ws.iter_rows(min_row=2, max_row=6):
        row[1].number_format, row[2].number_format, row[3].number_format = PERCENT, "0.00", "+0;-0;0"

    ws.append([])
    ws.append(["Структура облигаций", "Доля", "Выпусков", "Купоны за 365 дней, ₽ после НДФЛ"])
    total = sum(b["price"] * b["quantity"] for b in active)

    def exposure(label, items):
        amount = sum(b["price"] * b["quantity"] for b in items)
        ws.append([label, amount / total if total else "н/д", len(items), coupon_total(items)])
        ws.cell(ws.max_row, 2).number_format = PERCENT
        ws.cell(ws.max_row, 4).number_format = RUBLES

    exposure("Флоатеры", [b for b in active if b.get("benchmark")])
    exposure("Фиксированный купон", [b for b in active if not b.get("benchmark")])
    exposure("Рейтинг A+ и ниже", [b for b in active if b.get("rating") not in
                               (None, "", "н/д", "AAA", "AA+", "AA", "AA-")])
    unknown = [b for b in active if b.get("rating") in (None, "", "н/д")]
    if unknown:
        exposure("Нет рейтинга", unknown)
    issuers = defaultdict(list)
    for b in active:
        issuer = ANALYTICS_ISSUERS.get(b["isin"]) or b.get("issuer") or b["isin"]
        issuers[issuer].append(b)
    ws.append([])
    ws.append(["Пять крупнейших эмитентов", "Доля", "Выпусков", "Купоны за 365 дней, ₽ после НДФЛ"])
    header = ws.max_row
    largest = sorted(issuers, key=lambda name: -sum(b["price"] * b["quantity"] for b in issuers[name]))
    for name in largest[:5]:
        exposure(name, issuers[name])
    ws.freeze_panes = "B2"
    report_layout(ws, [38, 21, 18, 26], {1, 8, header})


def coupon_total(bonds):
    values = [b["coupon_net_365"] for b in bonds if b["quantity"]]
    return "н/д" if None in values else round(sum(values), 2)


def add_graphs_sheet(wb, bonds):
    """Лист «Графики»: карта доходности, структура по рейтингам и риску."""
    ws = wb.create_sheet("Графики")
    ws["A1"] = "ГРАФИКИ ПОРТФЕЛЯ"
    ws["A1"].font = TITLE_FONT

    def value(bond):
        return bond["quantity"] * (bond["price"] or 0)

    # --- Вспомогательные таблицы данных (не перекрываются диаграммами) ---
    # 1) Карта доходности: дюрация vs YTM, серии по уровню риска (колонки L:N).
    by_risk = {}
    for b in bonds:
        if b["duration"] is not None and b["ytm"] is not None:
            by_risk.setdefault(b["risk"], []).append(b)
    col = 12  # L
    hr = 2
    for j, title in enumerate(("Риск", "Дюрация, лет", "YTM, %")):
        ws.cell(row=hr, column=col + j, value=title)
    rr = hr + 1
    spans = {}
    for risk in sorted(by_risk, key=lambda x: RISK_ORDER.get(x, 9)):
        start = rr
        for b in sorted(by_risk[risk], key=lambda x: x["duration"]):
            ws.cell(row=rr, column=col, value=risk)
            ws.cell(row=rr, column=col + 1, value=b["duration"])
            ws.cell(row=rr, column=col + 2, value=b["ytm"])
            rr += 1
        spans[risk] = (start, rr - 1)
    last_row = rr - 1  # последняя занятая строка вспомогательных таблиц

    # 2) Структура по рейтингам (колонки P:Q).
    rating_sum = {}
    for b in bonds:
        rating_sum[b["rating"]] = rating_sum.get(b["rating"], 0) + value(b)
    rating_pairs = sorted(rating_sum.items(), key=lambda x: -x[1])
    rating_range = (_write_table(ws, 16, ("Рейтинг", "Сумма, ₽"), rating_pairs)
                    if rating_pairs else None)
    if rating_range:
        last_row = max(last_row, rating_range[2])

    # 3) Структура по уровню риска (колонки S:T).
    risk_sum = {}
    for b in bonds:
        risk_sum[b["risk"]] = risk_sum.get(b["risk"], 0) + value(b)
    risk_pairs = sorted(risk_sum.items(), key=lambda x: RISK_ORDER.get(x[0], 9))
    risk_range = (_write_table(ws, 19, ("Риск", "Сумма, ₽"), risk_pairs)
                  if risk_pairs else None)
    if risk_range:
        last_row = max(last_row, risk_range[2])

    # --- Диаграммы ---
    if spans:
        scatter = ScatterChart()
        scatter.title = "Карта доходности: дюрация vs YTM"
        scatter.x_axis.title = "Дюрация, лет"
        scatter.y_axis.title = "Доходность к погашению, %"
        scatter.height, scatter.width, scatter.style = 10, 18, 13
        for risk, (s0, s1) in spans.items():
            xref = Reference(ws, min_col=col + 1, min_row=s0, max_row=s1)
            yref = Reference(ws, min_col=col + 2, min_row=s0, max_row=s1)
            series = Series(yref, xref, title=risk)
            series.marker = Marker(symbol="circle", size=8)
            scatter.series.append(series)
        ws.add_chart(scatter, "A3")

    # Круговые диаграммы — ниже и левее всех таблиц, чтобы не перекрываться
    # при любом числе выпусков.
    charts_row = max(24, last_row + 2)
    if rating_range:
        hr, f, l = rating_range
        pie_r = PieChart()
        pie_r.title = "Структура по рейтингам"
        pie_r.add_data(Reference(ws, min_col=17, min_row=hr, max_row=l),
                       titles_from_data=True)
        pie_r.set_categories(Reference(ws, min_col=16, min_row=f, max_row=l))
        pie_r.height, pie_r.width = 9, 15
        ws.add_chart(pie_r, f"A{charts_row}")
    if risk_range:
        hr, f, l = risk_range
        pie_k = PieChart()
        pie_k.title = "Структура по уровню риска"
        pie_k.add_data(Reference(ws, min_col=20, min_row=hr, max_row=l),
                       titles_from_data=True)
        pie_k.set_categories(Reference(ws, min_col=19, min_row=f, max_row=l))
        pie_k.height, pie_k.width = 9, 15
        ws.add_chart(pie_k, f"J{charts_row}")
    return ws


def add_coupon_calendar_sheet(wb, bonds, key_rate=None):
    """Лист «Календарь купонов»: тепловая карта выплат по месяцам текущего года."""
    year = date.today().year
    ws = wb.create_sheet("Календарь купонов")
    ws["A1"] = f"КУПОНЫ ДО НАЛОГА С {date.today() + timedelta(days=1):%d.%m.%Y} ДО КОНЦА {year} ГОДА"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)

    months = ["Янв", "Фев", "Мар", "Апр", "Май", "Июн",
              "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"]
    header_row = 3
    ws.cell(row=header_row, column=1, value="Выпуск").font = HEADER_FONT
    ws.cell(row=header_row, column=1).fill = HEADER_FILL
    ws.cell(row=header_row, column=1).border = BORDER
    ws.column_dimensions["A"].width = 26
    for i, m in enumerate(months):
        cell = ws.cell(row=header_row, column=2 + i, value=m)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(2 + i)].width = 9
    cell = ws.cell(row=header_row, column=14, value="Итого")
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.border = BORDER
    ws.column_dimensions["N"].width = 13

    grid = []
    month_totals = [0.0] * 12
    values = []
    for b in bonds:
        q = b["quantity"]
        row_vals = [0.0] * 12
        for d, value, _ in _dated_coupons(b, key_rate, date.today() + timedelta(days=1), date(year, 12, 31)):
            if value is not None:
                row_vals[d.month - 1] += round(value * q, 2)
        grid.append((b, row_vals))
        for i in range(12):
            month_totals[i] += row_vals[i]
            if row_vals[i]:
                values.append(row_vals[i])
    vmin = min(values) if values else 0.0
    vmax = max(values) if values else 0.0

    r = header_row + 1
    for b, row_vals in grid:
        ws.cell(row=r, column=1, value=b["name"]).border = BORDER
        for i, v in enumerate(row_vals):
            cell = ws.cell(row=r, column=2 + i, value=round(v, 2) if v else None)
            cell.number_format = "#,##0.00"
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center")
            if v:
                cell.fill = _month_color(_norm(v, vmin, vmax))
        total = ws.cell(row=r, column=14, value=round(sum(row_vals), 2))
        total.number_format = "#,##0.00"
        total.border = BORDER
        total.font = Font(bold=True)
        r += 1

    ws.cell(row=r, column=1, value="Итого по месяцам").font = Font(bold=True)
    ws.cell(row=r, column=1).border = BORDER
    nz = [v for v in month_totals if v]
    tmin = min(nz) if nz else 0.0
    tmax = max(nz) if nz else 0.0
    for i, v in enumerate(month_totals):
        cell = ws.cell(row=r, column=2 + i, value=round(v, 2))
        cell.number_format = "#,##0.00"
        cell.font = Font(bold=True)
        cell.border = BORDER
        # Чем больше сумма за месяц, тем зеленее ячейка (резкие оттенки).
        if v:
            cell.fill = _month_color(_norm(v, tmin, tmax))
    total_row = r
    total = ws.cell(row=total_row, column=14, value=round(sum(month_totals), 2))
    total.number_format = "#,##0.00"
    total.font = Font(bold=True)
    total.border = BORDER

    ws.freeze_panes = f"B{header_row + 1}"
    return ws


def save_workbook(wb, output_file):
    """Сохраняет книгу; если файл занят (открыт в Excel) — пишет рядом копию."""
    try:
        wb.save(output_file)
        return output_file
    except PermissionError:
        alt = output_file.replace(".xlsx", "_new.xlsx")
        wb.save(alt)
        print(f"  ! Файл «{output_file}» открыт в Excel и заблокирован.")
        print(f"    Результат сохранён как «{alt}». Закройте Excel и запустите снова,")
        print("    чтобы обновить основной файл.")
        return alt


def add_account(wb, bonds, funds, tax):
    ws = wb.create_sheet("Счёт", 0)
    wb.active = 0
    ws.append(["Прогноз после налогов", "XIRR годовых", f"Расчёт на {date.today():%d.%m.%Y}"])
    ws.append(["Облигации", fraction(account_rate(bonds, [], tax)),
               "Удержание от текущей полной цены до оферты или погашения."])
    ws.append(["Весь счёт", fraction(account_rate(bonds, funds, tax)),
               "Продажа фондов через год при сохранении темпа последних 90 дней."])
    ws.append(["Счёт с платой за оферты", fraction(account_rate(bonds, funds, tax, "stress")),
               f"Сценарий с платой {INSTRUCTION_FEE:.0f} ₽ за каждое поручение на оферту."])
    for n in range(2, 5):
        ws.cell(n, 2).number_format = PERCENT
    ws.append([])
    ws.append(["Купонный поток", "Сумма, ₽", "Условия расчёта"])
    ws.append(["За 365 дней", coupon_total(bonds),
               f"После удержания {tax:.0%}, без погашений и реинвестирования. Ключевая ставка в прогнозе неизменна."])
    ws.append(["В среднем за месяц", '=IF(ISNUMBER(B7),B7/12,"н/д")',
               "Фактические суммы по месяцам меняются."])
    for n in (7, 8):
        ws.cell(n, 2).number_format = RUBLES
    ws.append([])
    ws.append(["Часть счёта", "Доля", "Как читать показатели"])
    value = sum(b["price"] * b["quantity"] for b in bonds if b["quantity"])
    total = value + sum(f["value"] for f in funds)
    ws.append(["Облигации", value / total if total else "н/д",
               f"XIRR покупки включает комиссию {BUY_FEE_RATE:.2%}. При удержании повторной комиссии нет."])
    for f in funds:
        ws.append([f["code"], f["value"] / total if total else "н/д",
                   "Рост цены пая входит в XIRR счёта. В купонах он не учитывается." if ws.max_row == 11 else "XIRR показывает прогноз от текущих цен. Цена входа в него не входит."])
    for n in range(11, ws.max_row + 1):
        ws.cell(n, 2).number_format = PERCENT
    report_layout(ws, [31, 18, 62], {1, 6, 10})
    for n in (2, 3, 4, 7, 11, 12):
        ws.row_dimensions[n].height = 51


def build_workbook(bonds, output_file, key_rate=None, deposit_rate=0.0,
                   tax_rate=0.13, ofz_curve=None, funds=None):
    """Строит и сохраняет книгу Excel с таблицей портфеля."""
    missing = [b["isin"] for b in bonds if b["quantity"] > 0 and not (b.get("price") or 0) > 0]
    if missing:
        raise ValueError("Книга не обновлена. Нет полной цены с НКД: " + ", ".join(missing))
    # Сортировка: по риску (низкий -> высокий), внутри — по доходности (убывание).
    bonds = sorted(bonds, key=lambda b: (RISK_ORDER.get(b["risk"], 5),
                                         -(b["ytm"] or 0)))

    # Дополнительные расчёты по каждой бумаге: G-спред, текущая доходность
    # и чистая реальная доходность по алгоритму (до оферты или погашения).
    for b in bonds:
        b["gspread"] = None
        if b.get("hist_yield") is not None and b.get("hist_duration") and ofz_curve:
            ofz = interp_ofz_yield(ofz_curve, b["hist_duration"])
            if ofz is not None:
                b["gspread"] = round((b["hist_yield"] - ofz) * 100, 1)
        b["current_yield"] = current_yield(b, key_rate)
        b["net_flows"] = net_cashflows(
            b, key_rate, tax_rate, BUY_FEE_RATE, EXIT_FEE_RATE,
            OFFER_FIXED_FEE, EXIT_MODE)
        b["net_real_return"] = _xirr(b["net_flows"] or {})
        b["hold"] = net_cashflows(b, key_rate, tax_rate, 0, EXIT_FEE_RATE, OFFER_FIXED_FEE, EXIT_MODE)
        b["stress"] = net_cashflows(b, key_rate, tax_rate, 0, EXIT_FEE_RATE, INSTRUCTION_FEE, EXIT_MODE)
        b["exit_date"], b["exit_is_offer"] = _planned_exit(b)

    wb = Workbook()
    ws = wb.active
    ws.title = "Портфель"
    add_portfolio(ws, bonds, key_rate, tax_rate)

    # Раздел с денежным потоком купонов/амортизаций до конца текущего года.
    n_flow, _ = add_coupon_flow_sheet(wb, bonds, key_rate, tax_rate)
    print(f"Денежный поток: {n_flow} выплат до конца года")

    # Аналитика, графики и календарь купонов.
    add_analytics_sheet(wb, bonds)
    add_graphs_sheet(wb, bonds)
    add_coupon_calendar_sheet(wb, bonds, key_rate)

    # Принудительный пересчёт формул при открытии файла.
    wb.calculation.fullCalcOnLoad = True
    add_account(wb, bonds, funds or [], tax_rate)
    return save_workbook(wb, output_file)

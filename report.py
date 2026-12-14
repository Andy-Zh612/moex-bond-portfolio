"""Пять листов Excel по позициям и графикам выплат."""

import math
from datetime import date

from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference, ScatterChart, Series
from openpyxl.chart.marker import Marker
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from calculations import (
    _dated_coupons,
    _planned_exit,
    build_coupon_flow,
    common_quote_date,
    current_yield,
    interp_ofz_yield,
    net_xirr,
)
from market import index_snapshot
from settings import (
    ANALYTICS_ISSUERS,
    BUY_FEE_RATE,
    EXIT_FEE_RATE,
    EXIT_MODE,
    OFFER_FIXED_FEE,
    OFFER_PAYMENTS,
)


RISK_ORDER = {
    "Низкий": 0, "Умеренный": 1, "Повышенный": 2, "Высокий": 3,
    "Очень высокий": 4, "Не определён": 5,
}

# Общие стили оформления листов.
THIN = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(size=14, bold=True, color="1F4E78")


def add_coupon_flow_sheet(wb, bonds, key_rate, tax_rate=0.13):
    """Добавляет лист с денежным потоком до конца текущего года."""
    today = date.today()
    year = today.year
    end = date(year, 12, 31)
    payments = build_coupon_flow(bonds, key_rate, today, end)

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

    note = f"Период: {today.strftime('%d.%m.%Y')} — {end.strftime('%d.%m.%Y')}."
    if key_rate is not None:
        note += (f" Ключевая ставка ЦБ: {key_rate:.2f}%. "
                 "Будущие купоны без объявленной суммы оценены по доступной ставке.")
    note += (
        " В колонке «Новые деньги» учтены только купоны. Амортизация и погашение возвращают капитал. "
        f"Удержание с купонов оценено по ставке {tax_rate:.0%}. "
        "Налог при продаже или погашении зависит от расходов на покупку."
    )
    ws["A2"] = note
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 48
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

    # Пустой диапазон SUM не должен захватывать строку итогов.
    total_row = first_data + max(1, len(payments))
    ws.cell(row=total_row, column=4, value=f"ИТОГО к концу {year} года, ₽")
    ws.cell(row=total_row, column=7,
            value=f"=SUM($G${first_data}:$G${total_row - 1})").number_format = "#,##0.00"
    ws.cell(row=total_row, column=9,
            value=f"=SUM($I${first_data}:$I${total_row - 1})").number_format = "#,##0.00"
    ws.cell(row=total_row, column=10,
            value=f"=SUM($J${first_data}:$J${total_row - 1})").number_format = "#,##0.00"
    ws.cell(row=total_row, column=11,
            value=f"=SUM($K${first_data}:$K${total_row - 1})").number_format = "#,##0.00"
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


# Дискретные зелёные оттенки: резкий переход между уровнями.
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
def add_analytics_sheet(wb, p_first, p_last, flow_total_row, issuers=None, quote_date=None):
    """Сравнивает текущую доходность выпусков с рыночными ориентирами."""
    ws = wb.create_sheet("Аналитика")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A3"
    for column, width in zip("ABCDE", (43, 18, 18, 19, 21)):
        ws.column_dimensions[column].width = width
    for column in "FGHIJKLMN":
        ws.column_dimensions[column].hidden = True

    def section(row, title):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        cell = ws.cell(row, 1, title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        ws.row_dimensions[row].height = 21

    def metric(row, label, value, note="", fmt="0.00%"):
        ws.cell(row, 1, label).border = BORDER
        cell = ws.cell(row, 2, value)
        cell.number_format = fmt
        cell.font = Font(bold=True, color="1F4E78")
        cell.border = BORDER
        if note:
            ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=5)
            hint = ws.cell(row, 3, note)
            hint.alignment = Alignment(wrap_text=True, vertical="center")
            ws.row_dimensions[row].height = 28

    def note(row, value):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        ws.cell(row, 1, value).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[row].height = 30

    def column(letter):
        return f"Портфель!${letter}${p_first}:${letter}${p_last}"

    values, exchange, net, duration, spread, risks = map(column, "OEGQRL")
    total = f"SUM({values})"

    def covered(series):
        return f"SUMPRODUCT({values},--ISNUMBER({series}))"

    def average(series, scale=1):
        weight = covered(series)
        return f'=IF({weight}>0,SUMPRODUCT({values},{series})/{weight}/{scale},"н/д")'

    # Одинаковые выпуски и веса с обеих сторон сравнения с кривой ОФЗ.
    ws["J1"] = f"=SUMPRODUCT({values},--ISNUMBER({exchange}),--ISNUMBER({spread}))"
    ws["J2"] = (f'=IF(J1>0,SUMPRODUCT({values},{exchange},--ISNUMBER({spread}))/J1/100,"н/д")')
    ws["J3"] = (f'=IF(J1>0,SUMPRODUCT({values},{spread},--ISNUMBER({exchange}))/J1,"н/д")')
    today = date.today()
    section(1, f"ДОХОДНОСТЬ ОБЛИГАЦИЙ   /   Расчёт на {today:%d.%m.%Y}   /   До налогов и комиссий")
    def line(row, entries):
        for col, value in enumerate(entries, 1):
            cell = ws.cell(row, col, value)
            cell.fill = HEADER_FILL if row == 2 else PatternFill(
                "solid", fgColor="D9F0EA" if row == 3 else ("ECF3FA" if row % 2 == 0 else "F7FAFC"))
            cell.font = HEADER_FONT if row == 2 else Font(
                bold=row == 3 or col == 4, color="17446B" if col != 1 or row < 5 else "006E86")
            cell.alignment = Alignment(horizontal="left" if col == 1 else "center",
                                       vertical="center", wrap_text=True)
            if row > 2:
                cell.number_format = ("General", "0.00%", "0.00", "+0.0;-0.0;0.0", "dd.mm.yyyy")[col-1]
        ws.row_dimensions[row].height = 29 if row == 2 else 23

    line(2, ("Портфель и ориентиры", "Доходность, годовых", "Дюрация, лет",
             "Портфель минус ориентир, б.п.", "Дата / источник"))
    line(3, ("Портфель", average(exchange, 100), average(duration), "—", quote_date or "Проверьте даты"))
    line(4, ("ОФЗ-ПД по дюрации выпусков",
             '=IF(ISNUMBER(J2),J2-J3/10000,"н/д")', "По выпускам", "=J3", quote_date or "Нет общей даты"))
    for row, (code, label) in enumerate((
        ("RUCBTRNS", "Широкий рынок"),
        ("RUCBTR3YNS", "Среднесрочные"),
        ("RUCBITR1Y", "До 1 года"),
    ), 5):
        snapshot = index_snapshot(code, today, quote_date) if quote_date else None
        rate, term, day = snapshot or ("—", "—", "Нет единой даты" if not quote_date else "Нет данных ISS")
        line(row, (f"{label}  ·  {code}", rate, term or "—",
                   f'=IF(AND(ISNUMBER(B3),ISNUMBER(B{row})),(B3-B{row})*10000,"—")', day))
        ws.cell(row, 1).hyperlink = f"https://www.moex.com/ru/index/{code}/archive"
    note(8, "Сравниваются текущие годовые доходности, а не результат счёта за период. "
            "Плюс означает более высокую доходность портфеля. 100 б.п. = 1 п.п. Источник индексов — Мосбиржа.")
    section(9, "СТОИМОСТЬ И РАСЧЁТНАЯ ДОХОДНОСТЬ")
    metric(10, "Стоимость облигаций с НКД, ₽", f"={total}", "Без свободных денег на счёте.", "#,##0.00")
    metric(11, "Чистая XIRR выпусков, годовых", average(net, 100),
           "Среднее по стоимости выпусков с учётом расчётных налогов и комиссий.")
    for row, label, weight, description in (
        (12, "Охват чистой XIRR", covered(net), "Доля стоимости с рассчитанной чистой доходностью."),
        (13, "Охват сравнения с ОФЗ", "J1", "Для ОФЗ и портфеля взяты одни и те же выпуски и веса."),
        (14, "Охват биржевой доходности", covered(exchange), "Доля стоимости для сравнения с индексами."),
    ):
        metric(row, label, f'=IF({total}>0,{weight}/{total},"н/д")', description)

    section(15, "РИСК И КОНЦЕНТРАЦИЯ")
    portfolio = wb["Портфель"]
    issuer_rows = {}
    issuers = issuers or {}
    for p_row in range(p_first, p_last + 1):
        isin = portfolio.cell(p_row, 3).value
        if not isin:
            continue
        issuer = ANALYTICS_ISSUERS.get(isin) or issuers.get(isin)
        if issuer:
            issuer_rows.setdefault(issuer, []).append(p_row)
        ws.cell(p_row, 12, (
            f'=IF(AND(ISNUMBER(Портфель!E{p_row}),ISNUMBER(Портфель!Q{p_row}),'
            f'Портфель!E{p_row}>-100),Портфель!O{p_row}*Портфель!Q{p_row}/'
            f'(1+Портфель!E{p_row}/100)*0.0001,"")'
        ))
        ws.cell(p_row, 13, f'=IF(ISNUMBER(L{p_row}),Портфель!O{p_row},0)')
    dv01, dv01_weights = f"L{p_first}:L{p_last}", f"M{p_first}:M{p_last}"
    metric(16, "Модифицированная дюрация, лет",
           f'=IF(SUM({dv01_weights})>0,B17*10000/SUM({dv01_weights}),"н/д")',
           "При росте доходностей на 1 п.п. стоимость снизится примерно на столько же процентов.", "0.00")
    metric(17, "DV01 при росте на 1 б.п., ₽",
           f'=IF(SUM({dv01_weights})>0,SUM({dv01}),"н/д")',
           "DV01, оценка при неизменных выплатах. При смене ставки купоны флоатеров меняются.",
           "#,##0.00")
    metric(18, "Потеря при росте на 1 п.п., ₽",
           '=IF(ISNUMBER(B17),B17*100,"н/д")',
           "Сценарий параллельного сдвига рыночных доходностей.", "#,##0")

    for i, (issuer, rows) in enumerate(issuer_rows.items(), 1):
        ws.cell(i, 11, issuer)
        refs = ",".join(f"Портфель!O{r}" for r in rows)
        ws.cell(i, 14, f"=SUM({refs})")
    issuer_last = max(len(issuer_rows), 1)
    names, amounts = f"K1:K{issuer_last}", f"N1:N{issuer_last}"
    metric(19, "Крупнейший эмитент",
           f'=IF(MAX({amounts})>0,INDEX({names},MATCH(MAX({amounts}),{amounts},0)),"н/д")')
    ws.cell(19, 3, f'=IF(AND({total}>0,MAX({amounts})>0),MAX({amounts})/{total},"н/д")'
            ).number_format = "0.0%"
    ws.merge_cells("D19:E19")
    ws["D19"] = "В C указана доля эмитента."
    metric(20, "Доля трёх крупнейших эмитентов",
           f'=IF(AND({total}>0,SUM({amounts})>0),'
           f'(LARGE({amounts},1)+IFERROR(LARGE({amounts},2),0)+'
           f'IFERROR(LARGE({amounts},3),0))/{total},"н/д")',
           "Считается по распознанным эмитентам.")
    metric(21, "Эффективное число эмитентов",
           f'=IF(AND({total}>0,ABS(SUM({amounts})-{total})<0.01),'
           f'{total}^2/SUMSQ({amounts}),"н/д")',
           "1 / HHI по эмитентам. Все позиции должны быть распределены.", "0.0")
    metric(22, "Доля облигаций без привязки к эмитенту",
           f'=IF({total}>0,MAX(0,1-SUM({amounts})/{total}),"н/д")',
           "При ненулевой доле концентрация по известным эмитентам неполная.")
    metric(23, "Повышенный риск и выше по шкале книги",
           f'=IF({total}>0,SUM(SUMIF({risks},'
           f'{{"Повышенный","Высокий","Очень высокий"}},{values}))/{total},"н/д")',
           "По категориям на листе «Портфель».")

    section(24, "ДЕНЬГИ ДО КОНЦА ГОДА")
    flow = "'Купонный поток'"
    metric(25, "Купоны после расчётного удержания, ₽", f"={flow}!K{flow_total_row}",
           "По датам и оценкам листа «Купонный поток».", "#,##0.00")
    metric(26, "Возврат номинала, ₽", f"={flow}!I{flow_total_row}-{flow}!G{flow_total_row}",
           "Амортизация и погашение. Это возврат капитала.", "#,##0.00")

    for row in range(10, 27):
        if row in (15, 24):
            continue
        ws.row_dimensions[row].height = 29
        for cell in ws[row][:5]:
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            if row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="EEF5FA")
    ws.print_area = "A1:E26"
    ws.print_options.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    return ws


def add_graphs_sheet(wb, bonds):
    """Лист «Графики»: карта доходности, структура по рейтингам и риску."""
    ws = wb.create_sheet("Графики")
    ws["A1"] = "ГРАФИКИ ПОРТФЕЛЯ"
    ws["A1"].font = TITLE_FONT

    def value(bond):
        return bond["quantity"] * (bond["price"] or 0)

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
    ws["A1"] = f"КАЛЕНДАРЬ КУПОННЫХ ВЫПЛАТ НА {year} ГОД"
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
        for d, value, _ in _dated_coupons(b, key_rate, date(year, 1, 1), date(year, 12, 31)):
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


def add_entry_prices(wb, bonds, first):
    """Переоценка остатка по чистым ценам. История купонов и сделок не требуется."""
    ws = wb["Портфель"]
    last = first + len(bonds) - 1
    headers = [
        ("Вход, % номинала", 16),
        ("Рынок, % номинала", 16),
        ("Остаточный номинал, ₽", 17),
        ("Изменение цены, %", 17),
        ("Переоценка остатка, ₽", 19),
    ]
    fill = PatternFill("solid", fgColor="16645E")
    entry_fill = PatternFill("solid", fgColor="FFF2CC")
    for col, (title, width) in enumerate(headers, 20):
        cell = ws.cell(first-1, col, title)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = width
    for r, bond in enumerate(bonds, first):
        ws.cell(r, 20, bond.get("entry_pct")).fill = entry_fill
        ws.cell(r, 21, bond.get("market_pct"))
        ws.cell(r, 22, bond.get("facevalue"))
        valid = f"AND(COUNT(T{r}:V{r})=3,T{r}>0,V{r}>0,M{r}>0)"
        ws.cell(r, 23, f'=IF({valid},U{r}/T{r}-1,"")')
        ws.cell(r, 24, f'=IF({valid},ROUND((U{r}-T{r})*V{r}*M{r}/100,2),"")')
        for col, fmt in enumerate(("0.00##", "0.00##", "#,##0.00", "+0.00%;[Red]-0.00%;0.00%",
                                   "+#,##0.00;[Red]-#,##0.00;0.00"), 20):
            cell = ws.cell(r, col)
            cell.number_format = fmt
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center")
    changes = f"X{first}:X{last}"
    total = ws.cell(last+1, 24, f'=IF(COUNT({changes}),SUM({changes}),"")')
    total.number_format = "#,##0.00;[Red]-#,##0.00;0.00"
    total.font = Font(bold=True)
    total.border = BORDER
    ws.freeze_panes = f"C{first}"
    ws.merge_cells("T1:X1")
    ws["T1"] = "ИЗМЕНЕНИЕ ЧИСТОЙ ЦЕНЫ С МОМЕНТА ПОКУПКИ"
    ws["T1"].font = Font(bold=True, color="16645E")
    for row, text in enumerate((
        "Вход задаётся в колонке entry_pct файла CSV рядом с количеством.",
        "Для амортизируемых бумаг обе цены применяются к оставшемуся номиналу.",
        "Без НКД, купонов, погашенной части, комиссий и налогов. Пусто, если вход неизвестен.",
    ), 2):
        ws.merge_cells(f"T{row}:X{row}")
        ws.cell(row, 20, text).font = Font(size=10, color="365466")
    summary = wb["Аналитика"]
    summary.merge_cells("A27:E27")
    summary["A27"] = "ПЕРЕОЦЕНКА ОТКРЫТЫХ ПОЗИЦИЙ"
    summary["A27"].font = HEADER_FONT
    summary["A27"].fill = HEADER_FILL
    summary.row_dimensions[27].height = 21
    changes = f"Портфель!{changes}"
    weights = f"Портфель!O{first}:O{last}"
    for row, (title, formula, fmt, note) in enumerate((
        ("Охват по рыночной стоимости",
         f'=IFERROR(SUMPRODUCT({weights},--ISNUMBER({changes}))/SUM({weights}),0)', "0.0%",
         "Доля облигаций с указанной ценой входа. Заполните entry_pct в CSV."),
        ("Изменение чистой цены, ₽",
         f'=IF(COUNT({changes}),SUM({changes}),"Нет цен входа")', "#,##0.00;[Red]-#,##0.00;0.00",
         "Только остаток по известным ценам. Без купонов, НКД, комиссий и налогов."),
    ), 28):
        summary.row_dimensions[row].height = 30
        summary.merge_cells(f"C{row}:E{row}")
        summary.cell(row, 1, title).border = BORDER
        value = summary.cell(row, 2, formula)
        value.number_format = fmt
        value.font = Font(bold=True, color="16645E")
        value.border = BORDER
        summary.cell(row, 3, note).alignment = Alignment(wrap_text=True, vertical="center")
    summary.print_area = "A1:E29"


def build_workbook(bonds, output_file, key_rate=None, tax_rate=0.13, ofz_curve=None):
    """Строит и сохраняет книгу Excel с таблицей портфеля."""
    missing = [b["isin"] for b in bonds if b["quantity"] > 0 and (b.get("price") or 0) <= 0]
    if missing:
        raise ValueError("Книга не обновлена. Нет полной цены с НКД: " + ", ".join(missing))
    bonds = sorted(bonds, key=lambda b: (RISK_ORDER.get(b["risk"], 5),
                                         -(b["ytm"] or 0)))

    for b in bonds:
        b["gspread"] = None
        if b["ytm"] is not None and b["duration"] is not None and ofz_curve:
            ofz = interp_ofz_yield(ofz_curve, b["duration"])
            if ofz is not None:
                b["gspread"] = round((b["ytm"] - ofz) * 100, 1)
        b["current_yield"] = current_yield(b, key_rate)
        b["net_xirr"] = net_xirr(
            b, key_rate, tax_rate, BUY_FEE_RATE, EXIT_FEE_RATE,
            OFFER_FIXED_FEE, EXIT_MODE)
        b["exit_date"], b["exit_is_offer"] = _planned_exit(b)

    wb = Workbook()
    ws = wb.active
    ws.title = "Портфель"

    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    editable_fill = PatternFill("solid", fgColor="FFF2CC")

    columns = [
        ("№", 5),
        ("Название", 26),
        ("ISIN", 15),
        ("Рейтинг", 10),
        ("Биржевая доходность, %", 15),
        ("Текущая доходность (брутто), %", 18),
        ("Чистая доходность (XIRR), %", 24),
        ("Купон, % годовых", 13),
        ("Купон, ₽ за выплату", 15),
        ("Дата погашения", 14),
        ("Дата оферты", 12),
        ("Уровень риска", 15),
        ("Количество, шт", 12),
        ("Цена с НКД, ₽", 12),
        ("Стоимость с НКД, ₽", 16),
        ("Доля от портфеля, %", 16),
        ("Дюрация, лет", 12),
        ("G-спред к ОФЗ, б.п.", 16),
        ("Расчёт до", 34),
    ]
    n_cols = len(columns)
    header_row = 5
    first_data = header_row + 1
    last_data = first_data + len(bonds) - 1
    total_row = last_data + 1

    ws["A1"] = "ПОРТФЕЛЬ РОССИЙСКИХ ОБЛИГАЦИЙ"
    ws["A1"].font = Font(size=14, bold=True, color="1F4E78")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    ws["A1"].alignment = Alignment(horizontal="center")

    ws["A2"] = "Облигации с НКД, ₽"
    ws["A2"].font = Font(bold=True)
    ws["B2"] = f"=SUM($O${first_data}:$O${last_data})"
    ws["B2"].number_format = "#,##0"
    ws["B2"].fill = editable_fill

    ws["A3"] = "Средневзвешенная биржевая доходность, %"
    ws["A3"].font = Font(bold=True)
    values = f"$O${first_data}:$O${last_data}"
    yields = f"$E${first_data}:$E${last_data}"
    weights = f"SUMPRODUCT({values},--ISNUMBER({yields}))"
    ws["B3"] = (f'=IF({weights}=0,"н/д",'
                f'SUMPRODUCT({values},{yields})/{weights})')
    ws["B3"].number_format = "0.00"

    ws["A4"] = "Количество выпусков"
    ws["A4"].font = Font(bold=True)
    ws["B4"] = f"=COUNTA($C${first_data}:$C${last_data})"

    for idx, (title, width) in enumerate(columns, start=1):
        cell = ws.cell(row=header_row, column=idx, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[header_row].height = 42

    for i, bond in enumerate(bonds):
        r = first_data + i
        ws.cell(row=r, column=1, value=i + 1)
        ws.cell(row=r, column=2, value=bond["name"])
        ws.cell(row=r, column=3, value=bond["isin"])
        ws.cell(row=r, column=4, value=bond["rating"])
        ws.cell(row=r, column=5, value=bond["ytm"]).number_format = "0.00"
        ws.cell(row=r, column=6,
                value=bond["current_yield"]).number_format = "0.00"
        ws.cell(row=r, column=7,
                value=bond["net_xirr"]).number_format = "0.00"
        ws.cell(row=r, column=8, value=bond["coupon_percent"]).number_format = "0.00"
        ws.cell(row=r, column=9, value=bond["coupon_rub"]).number_format = "#,##0.00"
        ws.cell(row=r, column=10, value=bond["maturity"]).number_format = "DD.MM.YYYY"
        ws.cell(row=r, column=11, value=bond["offer"]).number_format = "DD.MM.YYYY"
        ws.cell(row=r, column=12, value=bond["risk"])

        ws.cell(row=r, column=13, value=bond["quantity"]).number_format = "0"
        ws.cell(row=r, column=14, value=bond["price"]).number_format = "#,##0.00"

        ws.cell(row=r, column=15, value=f"=M{r}*N{r}").number_format = "#,##0"

        ws.cell(
            row=r, column=16,
            value=(f"=IF(SUM($O${first_data}:$O${last_data})=0,0,"
                   f"O{r}/SUM($O${first_data}:$O${last_data}))"),
        ).number_format = "0.0%"

        ws.cell(row=r, column=17, value=bond["duration"]).number_format = "0.00"
        ws.cell(row=r, column=18, value=bond["gspread"]).number_format = "#,##0"

        exit_date = bond.get("exit_date")
        if exit_date is not None:
            label = "оферта" if bond.get("exit_is_offer") else "погашение"
            offer_payment = OFFER_PAYMENTS.get((bond["isin"], exit_date))
            if (EXIT_MODE == "planned" and label == "оферта"
                    and offer_payment and offer_payment[2]):
                label = "оферта, без доп. НКД"
            ws.cell(row=r, column=19,
                    value=f"{exit_date.strftime('%d.%m.%Y')} ({label})")

        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            cell.alignment = Alignment(
                horizontal="left" if c == 2 else "center", vertical="center"
            )

    ws.cell(row=total_row, column=2, value="ИТОГО")
    ws.cell(row=total_row, column=15,
            value=f"=SUM($O${first_data}:$O${last_data})").number_format = "#,##0"
    ws.cell(row=total_row, column=16,
            value=f"=SUM($P${first_data}:$P${last_data})").number_format = "0.0%"
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=total_row, column=c)
        cell.border = border
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    if EXIT_MODE == "market":
        exit_note = (f"продажа в стакан — {EXIT_FEE_RATE:.1%} от чистой цены"
                     if EXIT_FEE_RATE else "продажа в стакан — без комиссии")
    else:
        exit_note = "погашение — 0 ₽"
        if OFFER_FIXED_FEE:
            exit_note += (f", оферта — {OFFER_FIXED_FEE:,.0f} ₽ на выпуск "
                          "(делится на количество бумаг)")
        else:
            exit_note += ", оферта — 0 ₽"
    note_row = total_row + 2
    ws.cell(row=note_row, column=1, value=(
        "«Расчёт до» показывает дату выхода. XIRR учитывает полную цену покупки, "
        "даты купонов и выплат тела, комиссии и НДФЛ. "
        f"Налоговый сценарий: ставка {tax_rate:.0%}, сальдирование по одной бумаге "
        "на дату последнего потока каждого года, без иных сделок и переноса убытков. "
        f"Комиссия покупки {BUY_FEE_RATE:.1%} от чистой цены, выход — {exit_note}. "
        "«Без доп. НКД» означает, что возможный НКД сверх цены оферты не учтён. "
        "Пустая доходность означает нехватку данных для расчёта. "
        "Будущие купоны без объявленной суммы могут быть оценочными."
    ))
    ws.cell(row=note_row, column=1).font = Font(italic=True, size=10)
    ws.cell(row=note_row, column=1).alignment = Alignment(
        horizontal="left", vertical="top", wrap_text=True)
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row,
                   end_column=n_cols)
    ws.row_dimensions[note_row].height = 58

    if bonds:
        pie = PieChart()
        pie.title = "Структура портфеля по выпускам"
        labels = Reference(ws, min_col=2, min_row=first_data, max_row=last_data)
        data = Reference(ws, min_col=15, min_row=header_row, max_row=last_data)
        pie.add_data(data, titles_from_data=True)
        pie.set_categories(labels)
        pie.height = 10
        pie.width = 16
        ws.add_chart(pie, f"A{note_row + 3}")

    n_flow, flow_total_row = add_coupon_flow_sheet(wb, bonds, key_rate, tax_rate)
    print(f"Денежный поток: {n_flow} выплат до конца года")

    add_analytics_sheet(wb, first_data, last_data, flow_total_row,
                        {b["isin"]: b.get("issuer") for b in bonds}, common_quote_date(bonds))
    add_entry_prices(wb, bonds, first_data)
    add_graphs_sheet(wb, bonds)
    add_coupon_calendar_sheet(wb, bonds, key_rate)

    wb.calculation.fullCalcOnLoad = True
    return save_workbook(wb, output_file)

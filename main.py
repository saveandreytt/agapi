"""
Парсеры для 4 типов отчётов из 1С.
Каждый парсер использует outline_level/indent для корректной работы с иерархией.
"""
from __future__ import annotations
import re
from datetime import date, datetime
from io import BytesIO
from typing import Any

import openpyxl


# ---------- УТИЛИТЫ ----------

def _to_num(v: Any) -> float | None:
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("\xa0", "").replace(" ", "").replace(",", ".")
    s = re.sub(r"[^\d\.\-]", "", s)
    try:
        return float(s) if s else None
    except ValueError:
        return None


def _to_date(v: Any) -> str | None:
    if v is None or v == "":
        return None
    if isinstance(v, (date, datetime)):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    m = re.match(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})", s)
    if m:
        d, mo, y = m.groups()
        y = "20" + y if len(y) == 2 else y
        return f"{y}-{mo.zfill(2)}-{d.zfill(2)}"
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
    return m.group(0) if m else None


def _row_level(ws, row_idx: int) -> tuple[int, float]:
    """Вернёт (outline_level, indent) для строки — нужна нам для иерархии."""
    rd = ws.row_dimensions.get(row_idx)
    outline = rd.outline_level if rd else 0
    cell = ws.cell(row=row_idx, column=1)
    indent = cell.alignment.indent if cell.alignment else 0.0
    return outline or 0, indent or 0.0


def _first_col_value(ws, row_idx: int) -> str | None:
    v = ws.cell(row=row_idx, column=1).value
    return str(v).strip() if v else None


# ---------- ОПРЕДЕЛЕНИЕ ТИПА ОТЧЁТА ----------

REPORT_SIGNATURES = {
    "deficit": ["Причина отмены: Дефицит", "Сумма отмены", "% сервиса"],
    "debt_aging": ["Задолженность клиентов по срокам", "От 1 до 7 дней"],
    "sales_dynamics": ["Динамика продаж", "Сегмент номенклатуры"],
    "cash_inflow": ["Движение денежных средств", "Партнер.Бизнес-регион"],
}


def detect_report_type(ws) -> str | None:
    """Скажет, какой это отчёт, по маркерам в первых 20 строках."""
    text = ""
    for row_idx in range(1, min(21, ws.max_row + 1)):
        for col_idx in range(1, min(10, ws.max_column + 1)):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v:
                text += str(v) + " "

    scores = {}
    for rtype, signals in REPORT_SIGNATURES.items():
        scores[rtype] = sum(1 for s in signals if s in text)

    best = max(scores.items(), key=lambda x: x[1])
    return best[0] if best[1] >= 2 else None


# ---------- ПАРСЕР: ДЕФИЦИТ ----------

def parse_deficit(ws) -> dict:
    """
    Структура:
      outline 0: Бизнес-регион
      outline 1: Партнёр
      outline 2: Заказ (дата в строке)
      outline 3: Номенклатура
    Колонки: [1]Иерархия, [5]Сумма отмены, [6]Сумма заказа, [7]% сервиса
    """
    meta = {"report_type": "deficit"}
    period_match = None
    for row_idx in range(1, 10):
        for col_idx in range(1, 10):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v and "Период:" in str(v):
                period_match = re.search(r"(\d{2}\.\d{2}\.\d{4})\s*-\s*(\d{2}\.\d{2}\.\d{4})", str(v))
    if period_match:
        meta["period_from"] = _to_date(period_match.group(1))
        meta["period_to"] = _to_date(period_match.group(2))

    rows = []
    current = {"region": None, "partner": None, "order_num": None, "order_date": None}

    # Найдём строку с заголовками
    header_row = None
    for row_idx in range(1, min(15, ws.max_row + 1)):
        if _first_col_value(ws, row_idx) == "Бизнес регион":
            header_row = row_idx
            break
    start = (header_row or 5) + 4

    for row_idx in range(start, ws.max_row + 1):
        name = _first_col_value(ws, row_idx)
        if not name:
            continue
        cancel_amount = _to_num(ws.cell(row=row_idx, column=5).value)
        order_amount = _to_num(ws.cell(row=row_idx, column=6).value)
        service_pct = _to_num(ws.cell(row=row_idx, column=7).value)
        level, _indent = _row_level(ws, row_idx)

        if level == 0:
            current["region"] = name
        elif level == 1:
            current["partner"] = name
        elif level == 2:
            m = re.match(r"Заказ клиента\s+([\w-]+)\s+от\s+(\d{2}\.\d{2}\.\d{4})", name)
            if m:
                current["order_num"] = m.group(1)
                current["order_date"] = _to_date(m.group(2))
            else:
                current["order_num"] = name
                current["order_date"] = None
        elif level == 3:
            rows.append({
                "business_region": current["region"],
                "partner": current["partner"],
                "order_num": current["order_num"],
                "order_date": current["order_date"],
                "product_name": name,
                "cancel_amount": cancel_amount,
                "order_amount": order_amount,
                "service_pct": service_pct,
            })

    # Суммарные KPI по регионам
    regions_summary = {}
    for r in rows:
        reg = r["business_region"] or "—"
        s = regions_summary.setdefault(reg, {"cancel_amount": 0, "order_amount": 0, "lines": 0})
        if r["cancel_amount"]:
            s["cancel_amount"] += r["cancel_amount"]
        if r["order_amount"]:
            s["order_amount"] += r["order_amount"]
        s["lines"] += 1

    total_cancel = sum(r["cancel_amount"] or 0 for r in rows)
    unique_orders = len(set(r["order_num"] for r in rows if r["order_num"]))

    return {
        "meta": meta,
        "summary": {
            "total_cancel_amount": abs(total_cancel),
            "unique_orders": unique_orders,
            "total_lines": len(rows),
            "regions": regions_summary,
        },
        "rows": rows,
    }


# ---------- ПАРСЕР: ДЕБИТОРКА ----------

def parse_debt_aging(ws) -> dict:
    """
    Два блока:
      1) Свод по интервалам (строки 11..~19)
      2) Иерархия: outline 0 (регион) → 1 (клиент) → 2 (заказ с датами)
    Колонки в детализации: начиная с [14] идут buckets и дата отгрузки/оплаты.
    """
    meta = {"report_type": "debt_aging"}

    for row_idx in range(1, 10):
        for col_idx in range(1, 10):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v and "Дата отчета:" in str(v):
                m = re.search(r"(\d{2}\.\d{2}\.\d{4})", str(v))
                if m:
                    meta["report_date"] = _to_date(m.group(1))

    # Блок 1: свод по интервалам
    buckets = []
    for row_idx in range(11, min(25, ws.max_row + 1)):
        c1 = ws.cell(row=row_idx, column=1).value
        c2 = ws.cell(row=row_idx, column=2).value
        amount = _to_num(ws.cell(row=row_idx, column=6).value)
        pct = _to_num(ws.cell(row=row_idx, column=7).value)
        # Пропускаем строку-заголовок (№ п/п | Наименование интервала)
        if c1 and "п/п" in str(c1):
            continue
        # Имя бакета — в col2, а Итого лежит в col1
        name = str(c2).strip() if c2 else (str(c1).strip() if c1 else None)
        if name and amount is not None:
            buckets.append({"bucket": name, "amount": amount, "pct": pct})
        if name and name == "Итого":
            break

    # Блок 2: детализация — начинается после таблицы buckets, ищем заголовок "Клиент.Бизнес-регион"
    detail_start = None
    for row_idx in range(15, min(40, ws.max_row + 1)):
        v = _first_col_value(ws, row_idx)
        if v and "Клиент.Бизнес-регион" in v:
            detail_start = row_idx + 3  # пропустить три строки заголовков
            break

    rows = []
    hierarchy = {}
    if detail_start:
        # Иерархия дебиторки:
        #   outline 1 (indent=2): верхний регион (DIY-E-COM)
        #   outline 2 (indent=4): суб-регион (KAM - ЛОКАЛЬНЫЕ ...)
        #   outline 3 (indent=6): город (Уфа DIY)
        #   outline 4 (indent=8): клиент (ИП ...)
        #   outline 5 (indent=0): заказ — его описание в колонке 2 (в колонке 1 — порядковый №)
        for row_idx in range(detail_start, ws.max_row + 1):
            level, _indent = _row_level(ws, row_idx)
            col1 = _first_col_value(ws, row_idx)
            col2 = ws.cell(row=row_idx, column=2).value
            name = col1 if level < 5 else (str(col2).strip() if col2 else None)
            if not name:
                continue

            total = _to_num(ws.cell(row=row_idx, column=14).value)
            overdue_amt = _to_num(ws.cell(row=row_idx, column=16).value)
            overdue_pct = _to_num(ws.cell(row=row_idx, column=17).value)
            days_since = _to_num(ws.cell(row=row_idx, column=18).value)
            b_not_overdue = _to_num(ws.cell(row=row_idx, column=21).value)
            b_1_7 = _to_num(ws.cell(row=row_idx, column=22).value)
            b_8_15 = _to_num(ws.cell(row=row_idx, column=23).value)
            b_16_30 = _to_num(ws.cell(row=row_idx, column=24).value)
            b_31_60 = _to_num(ws.cell(row=row_idx, column=25).value)
            b_61_90 = _to_num(ws.cell(row=row_idx, column=26).value)
            b_90_plus = _to_num(ws.cell(row=row_idx, column=27).value)

            hierarchy[level] = name
            for l in list(hierarchy.keys()):
                if l > level:
                    hierarchy.pop(l)

            if level == 5:
                ship_date = _to_date(ws.cell(row=row_idx, column=9).value)
                pay_date = _to_date(ws.cell(row=row_idx, column=10).value)
                delay_days = _to_num(ws.cell(row=row_idx, column=13).value)
                m = re.match(r"Заказ клиента\s+([\w-]+)\s+от\s+(\d{2}\.\d{2}\.\d{4})", name)
                order_num = m.group(1) if m else name
                rows.append({
                    "business_region_top": hierarchy.get(1),
                    "business_sub_region": hierarchy.get(2),
                    "city_region": hierarchy.get(3),
                    "client": hierarchy.get(4),
                    "order_num": order_num,
                    "order_description": name,
                    "ship_date": ship_date,
                    "pay_date": pay_date,
                    "delay_days": delay_days,
                    "total_debt": total,
                    "overdue_amount": overdue_amt,
                    "overdue_pct": overdue_pct,
                    "days_since_shipment": days_since,
                    "bucket_not_overdue": b_not_overdue,
                    "bucket_1_7": b_1_7,
                    "bucket_8_15": b_8_15,
                    "bucket_16_30": b_16_30,
                    "bucket_31_60": b_31_60,
                    "bucket_61_90": b_61_90,
                    "bucket_90_plus": b_90_plus,
                })

    # Сводка
    itogo_row = next((b for b in buckets if b.get("bucket") == "Итого"), None)
    total_debt = itogo_row["amount"] if itogo_row else 0
    total_overdue = sum(
        b["amount"] or 0 for b in buckets
        if b.get("bucket") and b["bucket"] not in ("Не просрочено", "Итого")
    )
    critical_debt = sum(
        b["amount"] or 0 for b in buckets
        if b.get("bucket") in ("От 61 до 90 дней", "Свыше 91 дней")
    )

    # Топ должников
    top_debtors = sorted(
        [r for r in rows if r["overdue_amount"]],
        key=lambda x: x["overdue_amount"] or 0,
        reverse=True,
    )[:10]

    return {
        "meta": meta,
        "summary": {
            "total_debt": total_debt,
            "total_overdue": total_overdue,
            "critical_debt_60plus": critical_debt,
            "overdue_pct": round(total_overdue / total_debt * 100, 1) if total_debt else 0,
            "top_debtors": top_debtors,
        },
        "buckets": buckets,
        "rows": rows,
    }


# ---------- ПАРСЕР: ДИНАМИКА ОТГРУЗОК ----------

def parse_sales_dynamics(ws) -> dict:
    """
    Колонки: [1] иерархия, [6]+[8] — итого 2025 (кол-во, выручка),
    потом пары по месяцам, начиная с [24]/[25] — январь, и т.д.
    Иерархия через outline_level + indent.
    Продукт отличается от категории по indent (16 vs 14 на уровне 7).
    """
    meta = {"report_type": "sales_dynamics"}

    # Период
    for row_idx in range(1, 12):
        for col_idx in range(1, 10):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v and "Период:" in str(v):
                m = re.search(r"(\d{2}\.\d{2}\.\d{4})\s*-\s*(\d{2}\.\d{2}\.\d{4})", str(v))
                if m:
                    meta["period_from"] = _to_date(m.group(1))
                    meta["period_to"] = _to_date(m.group(2))

    # Определим колонки месяцев по строке заголовка (обычно ряд 11)
    header_row = None
    for row_idx in range(8, 14):
        if _first_col_value(ws, row_idx) and "регион" in _first_col_value(ws, row_idx).lower():
            header_row = row_idx
            break
    header_row = header_row or 11

    months = {}
    for col_idx in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=col_idx).value
        if v:
            m = re.match(r"(Январь|Февраль|Март|Апрель|Май|Июнь|Июль|Август|Сентябрь|Октябрь|Ноябрь|Декабрь)\s+(\d{4})", str(v).strip())
            if m:
                months[col_idx] = f"{m.group(2)}-{['Январь','Февраль','Март','Апрель','Май','Июнь','Июль','Август','Сентябрь','Октябрь','Ноябрь','Декабрь'].index(m.group(1))+1:02d}"

    # Пары колонок: (qty_col, revenue_col) на каждый месяц — смещения в разных файлах разные,
    # определим по подстрочному заголовку (ряд header_row+1)
    sub_header = header_row + 1
    month_cols = {}  # month -> (qty_col, rev_col)
    month_positions = sorted(months.items())
    for i, (mcol, mkey) in enumerate(month_positions):
        next_mcol = month_positions[i + 1][0] if i + 1 < len(month_positions) else ws.max_column + 1
        qty_c = rev_c = None
        for c in range(mcol, next_mcol):
            sv = ws.cell(row=sub_header, column=c).value
            if sv:
                svs = str(sv).strip()
                if svs == "Количество" and qty_c is None:
                    qty_c = c
                elif svs == "Выручка" and rev_c is None:
                    rev_c = c
        if qty_c and rev_c:
            month_cols[mkey] = (qty_c, rev_c)

    # Итого-2025 (годовой): ищем такие же "Количество/Выручка" до первого месяца
    yearly_qty_c = yearly_rev_c = None
    for c in range(2, month_positions[0][0] if month_positions else ws.max_column):
        sv = ws.cell(row=sub_header, column=c).value
        if sv:
            svs = str(sv).strip()
            if svs == "Количество" and yearly_qty_c is None:
                yearly_qty_c = c
            elif svs == "Выручка" and yearly_rev_c is None:
                yearly_rev_c = c

    # Детализация — после sub_header
    rows = []
    hierarchy_stack = {}  # level -> name
    data_start = sub_header + 2

    for row_idx in range(data_start, ws.max_row + 1):
        name = _first_col_value(ws, row_idx)
        if not name:
            continue
        level, indent = _row_level(ws, row_idx)

        # Для этого отчёта: уровень 7 + indent==16 = SKU; всё остальное — группировка
        is_sku = (level == 7 and indent == 16) or (level >= 7 and indent >= 16)

        # Обновим контекст иерархии
        hierarchy_stack[level] = name
        for l in list(hierarchy_stack.keys()):
            if l > level:
                hierarchy_stack.pop(l, None)

        if not is_sku:
            continue

        yearly_qty = _to_num(ws.cell(row=row_idx, column=yearly_qty_c).value) if yearly_qty_c else None
        yearly_rev = _to_num(ws.cell(row=row_idx, column=yearly_rev_c).value) if yearly_rev_c else None

        by_month = {}
        for mkey, (qc, rc) in month_cols.items():
            q = _to_num(ws.cell(row=row_idx, column=qc).value)
            r = _to_num(ws.cell(row=row_idx, column=rc).value)
            if q or r:
                by_month[mkey] = {"quantity": q or 0, "revenue": r or 0}

        rows.append({
            "level_1": hierarchy_stack.get(1),  # ДИСТРИБУЦИЯ РФ / DIY-E-COM
            "level_2": hierarchy_stack.get(2),  # РРН
            "level_3": hierarchy_stack.get(3),  # РМ
            "level_4": hierarchy_stack.get(4),  # регион
            "level_5": hierarchy_stack.get(5),  # клиент
            "category_group": hierarchy_stack.get(6),
            "category": hierarchy_stack.get(7) if indent > 16 else None,
            "product_name": name,
            "yearly_quantity": yearly_qty,
            "yearly_revenue": yearly_rev,
            "by_month": by_month,
        })

    total_revenue = sum(r["yearly_revenue"] or 0 for r in rows)
    total_quantity = sum(r["yearly_quantity"] or 0 for r in rows)

    # Разрез по месяцам (агрегат)
    monthly_agg = {}
    for r in rows:
        for mkey, v in r["by_month"].items():
            a = monthly_agg.setdefault(mkey, {"revenue": 0, "quantity": 0})
            a["revenue"] += v["revenue"]
            a["quantity"] += v["quantity"]

    return {
        "meta": meta,
        "summary": {
            "total_revenue": total_revenue,
            "total_quantity": total_quantity,
            "unique_skus": len(set(r["product_name"] for r in rows)),
            "monthly": dict(sorted(monthly_agg.items())),
        },
        "rows": rows,
    }


# ---------- ПАРСЕР: ПРИХОД ДС ----------

def parse_cash_inflow(ws) -> dict:
    """
    Иерархия: outline 0 — бизнес-регион, 1 — партнёр, 2 — регистратор (документ поступления).
    Колонки месяцев определяем так же как в sales_dynamics.
    """
    meta = {"report_type": "cash_inflow"}

    for row_idx in range(1, 12):
        for col_idx in range(1, 10):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v and "Период:" in str(v):
                m = re.search(r"(\d{2}\.\d{2}\.\d{4})\s*-\s*(\d{2}\.\d{2}\.\d{4})", str(v))
                if m:
                    meta["period_from"] = _to_date(m.group(1))
                    meta["period_to"] = _to_date(m.group(2))

    # Поиск заголовка
    header_row = None
    for row_idx in range(8, 15):
        v = _first_col_value(ws, row_idx)
        if v and "Партнер.Бизнес-регион" in v:
            header_row = row_idx
            break
    header_row = header_row or 11

    month_cols = {}
    total_col = None
    for col_idx in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=col_idx).value
        if v:
            sv = str(v).strip()
            if sv == "Итого":
                total_col = col_idx
            m = re.match(r"(Январь|Февраль|Март|Апрель|Май|Июнь|Июль|Август|Сентябрь|Октябрь|Ноябрь|Декабрь)\s+(\d{4})", sv)
            if m:
                mkey = f"{m.group(2)}-{['Январь','Февраль','Март','Апрель','Май','Июнь','Июль','Август','Сентябрь','Октябрь','Ноябрь','Декабрь'].index(m.group(1))+1:02d}"
                month_cols[col_idx] = mkey

    rows = []
    hierarchy = {}

    for row_idx in range(header_row + 3, ws.max_row + 1):
        name = _first_col_value(ws, row_idx)
        if not name:
            continue
        level, _indent = _row_level(ws, row_idx)

        total_amount = _to_num(ws.cell(row=row_idx, column=total_col).value) if total_col else None
        by_month = {}
        for mc, mkey in month_cols.items():
            a = _to_num(ws.cell(row=row_idx, column=mc).value)
            if a:
                by_month[mkey] = a

        hierarchy[level] = name
        for l in list(hierarchy.keys()):
            if l > level:
                hierarchy.pop(l)

        # Иерархия прихода ДС:
        #   outline 0: бизнес-регион (DIY-E-COM)
        #   outline 1: суб-регион (КАМ - ФЕДЕРАЛЬНЫЕ Громов)
        #   outline 2: город (Москва DIY)
        #   outline 3: партнёр (АЛЬЯНС ДЕВЕЛОПМЕНТ ООО)
        #   outline 4: документ поступления
        if level == 4:
            m = re.match(r"Поступление[^\d]*([\w-]+)\s+от\s+(\d{2}\.\d{2}\.\d{4})", name)
            doc_num = m.group(1) if m else None
            doc_date = _to_date(m.group(2)) if m else None
            rows.append({
                "business_region_top": hierarchy.get(0),
                "business_sub_region": hierarchy.get(1),
                "city_region": hierarchy.get(2),
                "partner": hierarchy.get(3),
                "doc_num": doc_num,
                "doc_date": doc_date,
                "doc_description": name,
                "total_amount": total_amount,
                "by_month": by_month,
            })

    # Сводки
    by_region = {}
    by_partner = {}
    for r in rows:
        reg = r["business_sub_region"] or r["business_region_top"] or "—"
        by_region.setdefault(reg, 0)
        by_region[reg] += r["total_amount"] or 0
        pkey = f"{r['city_region'] or reg} / {r['partner']}"
        by_partner.setdefault(pkey, 0)
        by_partner[pkey] += r["total_amount"] or 0

    monthly_agg = {}
    for r in rows:
        for mkey, amt in r["by_month"].items():
            monthly_agg[mkey] = monthly_agg.get(mkey, 0) + amt

    top_partners = sorted(by_partner.items(), key=lambda x: x[1], reverse=True)[:10]

    return {
        "meta": meta,
        "summary": {
            "total_inflow": sum(r["total_amount"] or 0 for r in rows),
            "unique_docs": len(rows),
            "by_region": by_region,
            "top_partners": [{"name": k, "amount": v} for k, v in top_partners],
            "monthly": dict(sorted(monthly_agg.items())),
        },
        "rows": rows,
    }


# ---------- ТОЧКА ВХОДА ----------

PARSERS = {
    "deficit": parse_deficit,
    "debt_aging": parse_debt_aging,
    "sales_dynamics": parse_sales_dynamics,
    "cash_inflow": parse_cash_inflow,
}


def parse_xlsx(file_bytes: bytes, hint: str | None = None) -> dict:
    """Точка входа. file_bytes — бинарь xlsx, hint — опциональная подсказка типа."""
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rtype = hint if hint in PARSERS else detect_report_type(ws)
    if not rtype:
        return {"error": "Не удалось определить тип отчёта", "sheet_title": ws.title}
    result = PARSERS[rtype](ws)
    result["detected_type"] = rtype
    return result

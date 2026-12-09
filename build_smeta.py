# -*- coding: utf-8 -*-
"""Генератор смет xlsx из спецификации (specs/*.json) и шаблона сметы.

Спека бывает двух видов:
  - одиночная: {"project": {...}, "stages": [...], "rows": [...]}
  - бандл вариантов: {"project": {...}, "variants": [{"sheet": ..., "stages": [...], "rows": [...]}, ...]}

Использование:  python build_smeta.py specs/kroypek.json
Результат:      out/<domain>.xlsx (Обложка + по листу на вариант)
"""
import json
import math
import re
import shutil
import sys
import zipfile
from datetime import date
from pathlib import Path

import openpyxl
import yaml
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).parent
TEMPLATE = ROOT / "template" / "smeta_template.xlsx"
OUT_DIR = ROOT / "out"

ROLES = ["management", "design", "development", "marketing"]
ROLE_LABELS = {
    "management": "Управление,\nчасов",
    "design": "Дизайн,\nчасов",
    "development": "Разработка,\nчасов",
    "marketing": "Маркетинг,\nчасов",
}
ROLE_COL = {"management": "D", "design": "E", "development": "F", "marketing": "G"}

# Выработка команды: людей на роль и часов в неделю на человека.
# development — не более 2 программистов параллельно на проекте.
DEFAULT_TEAM = {
    "management": {"people": 1, "hpw": 20},
    "design": {"people": 1, "hpw": 20},
    "development": {"people": 1, "hpw": 20},
    "marketing": {"people": 1, "hpw": 20},
}


def _days_word(n):
    n = abs(n) % 100
    if 11 <= n <= 14:
        return "рабочих дней"
    n %= 10
    if n == 1:
        return "рабочий день"
    if 2 <= n <= 4:
        return "рабочих дня"
    return "рабочих дней"


def stage_role_totals(rows, sid):
    """Часы этапа по ролям; management ≈ 20% от рабочих, если не задан явно."""
    totals = {r: 0.0 for r in ROLES}
    for row in rows:
        if row.get("stage") != sid:
            continue
        hh = hours_of(row)
        work = sum(hh[r] for r in ("design", "development", "marketing"))
        for r in ("design", "development", "marketing"):
            totals[r] += hh[r]
        mgmt = hh["management"]
        if not mgmt and work and not row.get("fixed_price"):
            mgmt = 0.2 * work  # как формула CEILING(...*0,2) в смете
        totals["management"] += mgmt
    return totals


def stage_workdays(rows, stages, team):
    """Длительность этапа в рабочих днях = max по ролям от часов/(люди*ч/нед)*5."""
    result = {}
    for s in stages:
        sid = s["id"]
        totals = stage_role_totals(rows, sid)
        days = 0
        for r, h in totals.items():
            if h <= 0:
                continue
            t = team.get(r) or DEFAULT_TEAM[r]
            days = max(days, math.ceil(h / (t["people"] * t["hpw"]) * 5))
        result[sid] = days
    return result


def hours_of(row):
    h = row.get("hours") or {}
    return {r: float(h.get(r, 0) or 0) for r in ROLES}


def even_hours(h):
    """Часы в колонках Дизайн/Разработка/Маркетинг всегда кратны 2 (к ближайшему чётному)."""
    n = 2 * round(h / 2)
    return n if n or not h else 2


def resolve_percent_rows(rows):
    """Считает строки с percent_of от агрегатов по обычным строкам."""
    design_page = sum(
        hours_of(r)["design"] for r in rows
        if r.get("page") and r.get("stage") == "design"
    )
    dev_hours = sum(
        hours_of(r)["development"] for r in rows
        if r.get("stage") == "dev" and not r.get("percent_of")
        and not r.get("exclude_from_dev_hours")
    )
    # для шаблонного/Tilda-вариантов: проценты считаем от всех строк этапа dev/main
    if dev_hours == 0:
        for st in {r.get("stage") for r in rows}:
            s = sum(
                hours_of(r)["development"] for r in rows
                if r.get("stage") == st and not r.get("percent_of")
                and not r.get("exclude_from_dev_hours")
            )
            if s:
                dev_hours = s
                break
    aggregates = {"design_page_hours": design_page, "dev_hours": dev_hours}
    # агрегаты по этапам: stage_hours:<id> = все часы кроме управления и процентных строк
    for sid in {r.get("stage") for r in rows}:
        aggregates[f"stage_hours:{sid}"] = sum(
            sum(hours_of(r)[r2] for r2 in ("design", "development", "marketing"))
            for r in rows
            if r.get("stage") == sid and not r.get("percent_of")
        )

    for r in rows:
        if not r.get("percent_of"):
            continue
        base = aggregates[r["percent_of"]]
        role = r.get("role", "development")
        hours = base * float(r["percent"])
        r.setdefault("hours", {})[role] = even_hours(hours)
    return rows


def _wrap_lines(text, width):
    """Число строк после переноса текста по словам в колонку шириной width (символов)."""
    lines = 0
    for para in text.split("\n"):
        cur = 0
        for w in para.split():
            if cur == 0:
                cur = len(w)
            elif cur + 1 + len(w) <= width:
                cur += 1 + len(w)
            else:
                lines += 1
                cur = len(w)
        lines += 1
    return max(lines, 1)


def fit_layout(ws):
    """Подгоняет ширину колонок B/C под контент листа и высоту строк под перенос."""
    merged_cells = set()
    for rng in ws.merged_cells.ranges:
        for rr in range(rng.min_row, rng.max_row + 1):
            for cc in range(rng.min_col, rng.max_col + 1):
                merged_cells.add((rr, cc))

    for col, cidx, lo, hi, div in (("B", 2, 30, 60, 2), ("C", 3, 50, 85, 4)):
        texts = [
            ws.cell(row=r, column=cidx).value
            for r in range(1, ws.max_row + 1)
            if (r, cidx) not in merged_cells
        ]
        texts = [t for t in texts if isinstance(t, str) and t.strip() and not t.startswith("=")]
        if texts:
            w = min(hi, max(lo, math.ceil(max(len(t) for t in texts) / div)))
            ws.column_dimensions[col].width = w

    col_w = {c: ws.column_dimensions[c].width or 8.43 for c in "BCDEFGHI"}
    merged = {}
    for rng in ws.merged_cells.ranges:
        wsum = sum(col_w[get_column_letter(i)] for i in range(rng.min_col, rng.max_col + 1))
        for rr in range(rng.min_row, rng.max_row + 1):
            for cc in range(rng.min_col, rng.max_col + 1):
                merged[(rr, cc)] = wsum

    for r in range(1, ws.max_row + 1):
        max_lines = 1
        for c in range(2, 10):
            v = ws.cell(row=r, column=c).value
            if not isinstance(v, str) or not v.strip() or v.startswith("="):
                continue
            w = merged.get((r, c), col_w[get_column_letter(c)])
            max_lines = max(max_lines, _wrap_lines(v, w))
        if max_lines > 1:
            ws.row_dimensions[r].height = max_lines * 15

    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name="Arial", size=10, bold=bool(cell.font.b), italic=bool(cell.font.i))


def render_sheet(wb, title, vspec, project):
    """Рисует один лист-смету варианта."""
    rows = resolve_percent_rows([dict(r) for r in vspec["rows"]])
    stages = vspec["stages"]
    team = {r: dict(DEFAULT_TEAM[r], **((project.get("team") or {}).get(r) or {}),
                    **((vspec.get("team") or {}).get(r) or {})) for r in ROLES}
    days_map = stage_workdays(rows, stages, team)
    ws = wb.create_sheet(title[:31])

    bold = Font(bold=True)
    ws["B1"] = "ВЕБ-СТУДИЯ\nразработка и продвижение сайтов"
    ws["B1"].font = Font(bold=True, size=12)
    ws.merge_cells("B1:I1")

    vat = project.get("vat_rate", 0.05)
    ws["B4"] = "Платформа разработки:";            ws["B4"].font = bold
    ws["C4"] = vspec.get("platform", project.get("platform", ""))
    ws["B5"] = "Языковые версии:";                 ws["B5"].font = bold
    lang = project.get("languages", "")
    ws["C5"] = ", ".join(lang) if isinstance(lang, list) else lang
    ws["B6"] = "Стоимость нормо-часа, ₽ (с НДС):"; ws["B6"].font = bold
    ws["C6"] = f"=C7*(1+{vat})"
    ws["B7"] = "Стоимость нормо-часа, ₽ (без НДС):"; ws["B7"].font = bold
    ws["C7"] = project["rate_no_vat"]
    ws["B8"] = "Срок разработки:";                 ws["B8"].font = bold
    ws["C8"] = vspec.get("deadline", project.get("deadline", ""))
    ws["B9"] = "Форма сотрудничества:";           ws["B9"].font = bold
    ws["C9"] = vspec.get("payment", project.get("payment", ""))
    ws["B10"] = "Срок действия предложения:";      ws["B10"].font = bold
    ws["C10"] = project.get("validity", "")
    ws["B11"] = "Портфолио:";                     ws["B11"].font = bold
    ws["C11"] = project.get("portfolio", "")
    for rr in range(4, 12):
        ws.cell(row=rr, column=3).alignment = Alignment(wrap_text=True, vertical="top")

    col_headers = ["Услуги", "Примечание"] + [ROLE_LABELS[r] for r in ROLES] + [
        "Стоимость,\nбез НДС, ₽", "Стоимость,\nс НДС, ₽"
    ]
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    widths = {"B": 55, "C": 70, "D": 12, "E": 12, "F": 12, "G": 12, "H": 16, "I": 16}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.column_dimensions["A"].width = 2

    cur = 13
    stage_rows = {}
    for s in stages:
        stage_rows[s["id"]] = []

    body_start = {}
    for s in stages:
        sid = s["id"]
        body_start[sid] = cur
        ws.cell(row=cur, column=2, value=s["label"]).font = Font(bold=True, size=11)
        cur += 1
        for ci, h in enumerate(col_headers, start=2):
            c = ws.cell(row=cur, column=ci, value=h)
            c.font = bold
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            c.border = border
        cur += 1
        for row in rows:
            if row.get("stage") != sid:
                continue
            rnum = cur
            stage_rows[sid].append((rnum, row))
            ws.cell(row=rnum, column=2, value=row["name"]).alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(row=rnum, column=3, value=row.get("note", "")).alignment = Alignment(wrap_text=True, vertical="top")

            hh = hours_of(row)
            has_work = any(hh[r] for r in ("design", "development", "marketing"))
            for role in ROLES:
                col = ROLE_COL[role]
                if role == "management":
                    if has_work and not row.get("fixed_price") and not hh["management"]:
                        ws[f"{col}{rnum}"] = f"=CEILING(SUM(E{rnum}:G{rnum})*{project.get('mgmt_rate', 0.2)},0.5)"
                    elif hh["management"]:
                        ws[f"{col}{rnum}"] = hh["management"]
                    else:
                        ws[f"{col}{rnum}"] = "-"
                elif hh[role]:
                    ws[f"{col}{rnum}"] = even_hours(hh[role])
                else:
                    ws[f"{col}{rnum}"] = "-"

            if row.get("fixed_price"):
                fp = row["fixed_price"]
                price = fp.get("typical", fp.get("min"))
                ws[f"H{rnum}"] = price
                ws[f"I{rnum}"] = price * (1 + vat)
            else:
                ws[f"H{rnum}"] = f"=SUM(D{rnum}:G{rnum})*$C$7"
                ws[f"I{rnum}"] = f"=SUM(D{rnum}:G{rnum})*$C$6"
            for cc in range(2, 10):
                cell = ws.cell(row=rnum, column=cc)
                cell.border = border
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            cur += 1

        first, last = body_start[sid] + 2, cur - 1
        n = days_map.get(sid, 0)
        days_txt = s.get("days") or f"{n} {_days_word(n)}"
        ws.cell(row=cur, column=2, value="Итого за этап:").font = bold
        ws.cell(row=cur, column=3, value=f"Срок оказания услуги {days_txt}*" if days_txt else "*")
        for role, col in ROLE_COL.items():
            ws[f"{col}{cur}"] = f"=SUM({col}{first}:{col}{last})"
            ws[f"{col}{cur}"].font = bold
        ws[f"H{cur}"] = f"=SUM(H{first}:H{last})"; ws[f"H{cur}"].font = bold
        ws[f"I{cur}"] = f"=SUM(I{first}:I{last})"; ws[f"I{cur}"].font = bold
        stage_rows[sid].append((cur, "TOTAL"))
        cur += 2

    total_row = cur
    ws.cell(row=total_row, column=2, value="Итого за проект:").font = Font(bold=True, size=12)
    totals = [rnum for s in stages for rnum, row in stage_rows[s["id"]] if row == "TOTAL"]
    for role, col in ROLE_COL.items():
        expr = "+".join(f"{col}{t}" for t in totals)
        ws[f"{col}{total_row}"] = f"=SUM({expr})" if len(totals) > 1 else f"={col}{totals[0]}"
        ws[f"{col}{total_row}"].font = bold
    ws[f"H{total_row}"] = "=" + "+".join(f"H{t}" for t in totals)
    ws[f"I{total_row}"] = "=" + "+".join(f"I{t}" for t in totals)
    ws[f"H{total_row}"].font = bold
    ws[f"I{total_row}"].font = bold

    # --- Сводка по этапам ---
    cur = total_row + 2
    ws.cell(row=cur, column=2, value="Сводка по этапам:").font = bold
    cur += 1
    for ci, h in enumerate(col_headers, start=2):
        c = ws.cell(row=cur, column=ci, value=h)
        c.font = bold
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = border
    cur += 1
    proj_hours = sum(sum(stage_role_totals(rows, s["id"]).values()) for s in stages)
    for s in stages:
        sid = s["id"]
        tr = next(rn for rn, rw in stage_rows[sid] if rw == "TOTAL")
        totals = stage_role_totals(rows, sid)
        share = (sum(totals.values()) / proj_hours) if proj_hours else 0
        nd = days_map.get(sid, 0)
        ws.cell(row=cur, column=2, value=s["label"]).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=cur, column=3, value=f"{nd} {_days_word(nd)} • {share:.0%} проекта")
        for role, col in ROLE_COL.items():
            ws[f"{col}{cur}"] = f"={col}{tr}"
        ws[f"H{cur}"] = f"=H{tr}"
        ws[f"I{cur}"] = f"=I{tr}"
        for cc in range(2, 10):
            cell = ws.cell(row=cur, column=cc)
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        cur += 1
    cur += 1

    extras = vspec.get("extras") or []
    if extras:
        ws.cell(row=cur, column=2, value="Дополнительные работы (вне основного объёма):").font = bold
        ws.cell(row=cur, column=3,
                value="Стоимость нормо-часа — по ставке сметы; объём часов "
                      "определяется при согласовании.").font = Font(italic=True, size=9)
        cur += 1
        for ci, h in enumerate(col_headers, start=2):
            c = ws.cell(row=cur, column=ci, value=h)
            c.font = bold
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            c.border = border
        cur += 1
        for ex in extras:
            ws.cell(row=cur, column=2, value=ex["name"]).alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(row=cur, column=3, value=ex.get("note", "")).alignment = Alignment(wrap_text=True, vertical="top")
            role = ex.get("role", "development")
            for r in ROLES:
                col = ROLE_COL[r]
                ws[f"{col}{cur}"] = (f"от {ex['hours']}" if r == role and ex.get("hours")
                                     else "-")
            ws[f"H{cur}"] = "-"
            ws[f"I{cur}"] = "-"
            for cc in range(2, 10):
                cell = ws.cell(row=cur, column=cc)
                cell.border = border
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            cur += 1
        cur += 1

    # --- График работ (диаграмма Гантт) ---
    # Данные для чарта пишутся в скрытые колонки J–L; видимой таблицы нет —
    # этапы и сроки уже показаны в «Сводке по этапам».
    ws.cell(row=cur, column=2, value="График работ (диаграмма Гантт):").font = bold
    gantt_first = cur + 1
    offset = 0
    for i, s in enumerate(stages):
        sid = s["id"]
        n = days_map.get(sid, 0)
        r = gantt_first + i
        ws.cell(row=r, column=10, value=s["label"])
        ws.cell(row=r, column=11, value=offset)
        ws.cell(row=r, column=12, value=n)
        offset += n
    gantt_last = gantt_first + len(stages) - 1
    for col in ("J", "K", "L"):
        ws.column_dimensions[col].hidden = True
    ws.cell(row=gantt_first - 1, column=10, value="Этап")
    ws.cell(row=gantt_first - 1, column=11, value="База")
    ws.cell(row=gantt_first - 1, column=12, value="Длит.")

    from openpyxl.chart import BarChart, Reference
    chart = BarChart()
    chart.type = "bar"
    chart.grouping = "stacked"
    chart.title = "График работ (рабочие дни)"
    chart.style = 10
    chart.legend = None
    data = Reference(ws, min_col=11, max_col=12, min_row=gantt_first - 1, max_row=gantt_last)
    cats = Reference(ws, min_col=10, min_row=gantt_first, max_row=gantt_last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    if chart.series:
        chart.series[0].graphicalProperties.solidFill = "FFFFFF"
    if len(chart.series) > 1:
        chart.series[1].graphicalProperties.solidFill = "4472C4"
    chart.y_axis.scaling.orientation = "maxMin"
    ws.add_chart(chart, f"B{cur + 2}")
    cur += 18  # место под диаграмму

    ws.cell(row=cur, column=2, value="Примечания:").font = bold
    cur += 1
    defaults = [
        "Управление проектом включает: коммуникация с заказчиком, сбор информации, участие во встречах; постановка и контроль выполнения задач; координация и управление рабочей группой проекта; документооборот.",
        "Стоимость домена и хостинга не включена в смету. Приобретается на стороне клиента.",
        "В смету включено тестовое наполнение контентом, не более 5 элементов. Наполнение сайта контентом осуществляется на стороне Заказчика.",
        "Гарантийный срок на устранение дефектов, выявленных при приёмке и запуске, — 3 месяца с момента подписания акта.",
        "*Смета носит ориентировочный характер и будет уточнена в большую или меньшую стороны после разработки ТЗ и дизайна главной страницы. Указано прогнозное рабочее время без учета времени на согласование и предоставление контента Заказчиком.",
    ]
    defaults += vspec.get("assumptions", project.get("assumptions", []))
    for note in defaults:
        ws.cell(row=cur, column=2, value="• " + note).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=cur, start_column=2, end_row=cur, end_column=9)
        cur += 1

    fit_layout(ws)
    return {"total_row": total_row, "days": offset, "sheet": title}


VALID_PERCENT_BASES = {"design_page_hours", "dev_hours"}


def _catalog_bands(cat, row):
    """role -> (lo, hi, src) ожидаемых часов из каталога для строки спеки.

    Берёт min/max по тирам сложности (simple/medium/hard); если в строке
    задан complexity — только этот тир. Возвращает {} если каталог молчит.
    """
    tiers = [row.get("complexity")] if row.get("complexity") else ["simple", "medium", "hard"]
    bands = {}

    def _add(role, spec, src):
        vals = []
        for t in tiers:
            v = (spec or {}).get(t)
            if isinstance(v, (list, tuple)):
                vals += [x for x in v if isinstance(x, (int, float))]
            elif isinstance(v, (int, float)):
                vals.append(v)
        if vals:
            lo, hi = min(vals), max(vals)
            cur = bands.get(role)
            bands[role] = (min(lo, cur[0]), max(hi, cur[1]), src) if cur else (lo, hi, src)

    pt = (cat.get("page_types") or {}).get(row.get("page_type") or "")
    if pt:
        for role in ("design", "development", "management", "marketing"):
            sub = pt.get(role)
            if isinstance(sub, dict):
                _add(role, sub, f"page_type={row['page_type']}")
    item = next((it for it in (cat.get("items") or [])
                 if it.get("id") == row.get("item_id")), None)
    if item:
        for role, rs in (item.get("roles") or {}).items():
            if role in ROLES:
                rs = rs or {}
                spec = rs.get("tiers")
                if not spec and rs.get("range"):
                    spec = {t: rs["range"] for t in ("simple", "medium", "hard")}
                _add(role, spec, f"item={item['id']}")
    return bands


def validate_spec(spec, cat):
    """Проверяет спеку до рендера. Возвращает (errors, warnings)."""
    errors, warnings = [], []
    project = spec.get("project") or {}
    for f in ("domain", "customer", "rate_no_vat"):
        if not project.get(f):
            errors.append(f"project.{f} — обязательное поле")
    if not isinstance(project.get("rate_no_vat"), (int, float)) or project.get("rate_no_vat", 0) <= 0:
        errors.append("project.rate_no_vat должен быть положительным числом")

    pt_known = set((cat.get("page_types") or {}))
    item_known = {it["id"] for it in (cat.get("items") or [])}

    variants = spec.get("variants") or [
        {"sheet": "Смета", "stages": spec.get("stages"), "rows": spec.get("rows"),
         "extras": spec.get("extras", [])}
    ]
    if not variants:
        errors.append("нет variants и нет stages/rows на верхнем уровне")
    sheets = set()
    for vi, v in enumerate(variants):
        tag = f"variants[{vi}]({v.get('sheet', '?')})" if spec.get("variants") else "spec"
        sheet = (v.get("sheet") or "").strip()
        if not sheet:
            errors.append(f"{tag}: пустое имя листа sheet")
        elif len(sheet) > 31:
            errors.append(f"{tag}: имя листа длиннее 31 символа ({len(sheet)})")
        elif sheet in sheets:
            errors.append(f"{tag}: дублируется имя листа «{sheet}»")
        sheets.add(sheet)

        stages = v.get("stages") or []
        rows = v.get("rows") or []
        if not stages:
            errors.append(f"{tag}: нет stages")
        if not rows:
            errors.append(f"{tag}: нет rows")
        stage_ids = [s.get("id") for s in stages]
        if len(set(stage_ids)) != len(stage_ids):
            errors.append(f"{tag}: дублируются id этапов: {stage_ids}")

        for ri, r in enumerate(rows):
            rtag = f"{tag} rows[{ri}] «{r.get('name', '?')[:40]}»"
            if not r.get("name"):
                errors.append(f"{rtag}: пустое name")
            if r.get("stage") not in stage_ids:
                errors.append(f"{rtag}: stage «{r.get('stage')}» не найден в stages")
            hh = r.get("hours") or {}
            for role, val in hh.items():
                if role not in ROLES:
                    errors.append(f"{rtag}: неизвестная роль «{role}»")
                elif not isinstance(val, (int, float)) or val < 0:
                    errors.append(f"{rtag}: hours.{role} должен быть неотрицательным числом")
            if r.get("percent_of"):
                base = r["percent_of"]
                ok = base in VALID_PERCENT_BASES or (
                    base.startswith("stage_hours:") and base.split(":", 1)[1] in stage_ids
                )
                if not ok:
                    errors.append(f"{rtag}: percent_of «{base}» — неизвестный агрегат")
                if not isinstance(r.get("percent"), (int, float)) or r.get("percent", 0) <= 0:
                    errors.append(f"{rtag}: percent должен быть положительным числом")
                if r.get("role", "development") not in ROLES:
                    errors.append(f"{rtag}: неизвестная role «{r.get('role')}»")
            if r.get("page_type") and r["page_type"] not in pt_known:
                errors.append(f"{rtag}: page_type «{r['page_type']}» отсутствует в catalog.yaml")
            if r.get("item_id") and r["item_id"] not in item_known:
                errors.append(f"{rtag}: item_id «{r['item_id']}» отсутствует в catalog.yaml")
            if not r.get("percent_of") and not any(hh.get(ro) for ro in ROLES) \
                    and not r.get("fixed_price"):
                warnings.append(f"{rtag}: нет часов и не процентная строка — попадёт в смету пустой")
            if hh and not r.get("percent_of"):
                bands = _catalog_bands(cat, r)
                for role, val in hh.items():
                    b = bands.get(role)
                    if b and isinstance(val, (int, float)) and val > 0:
                        lo, hi, src = b
                        if val < lo * 0.8 or val > hi * 1.2:
                            warnings.append(
                                f"{rtag}: hours.{role}={val:g} вне типичного диапазона "
                                f"каталога {lo:g}–{hi:g} ({src})")

        for ri, ex in enumerate(v.get("extras") or []):
            etag = f"{tag} extras[{ri}] «{ex.get('name', '?')[:40]}»"
            if not ex.get("name"):
                errors.append(f"{etag}: пустое name")
            if ex.get("role", "development") not in ROLES:
                errors.append(f"{etag}: неизвестная role «{ex.get('role')}»")
            if ex.get("hours") and not isinstance(ex["hours"], (int, float, str)):
                errors.append(f"{etag}: hours должен быть числом или строкой")

        team = {**(project.get("team") or {}), **(v.get("team") or {})}
        for role, t in team.items():
            if role not in ROLES:
                errors.append(f"{tag}: team — неизвестная роль «{role}»")
                continue
            if not isinstance(t, dict) or t.get("people", 0) < 1 or t.get("hpw", 0) <= 0:
                errors.append(f"{tag}: team.{role} — нужны people ≥ 1 и hpw > 0")
    return errors, warnings


def build(spec_path: Path):
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise SystemExit(f"Файл не найден: {spec_path}")
    except json.JSONDecodeError as e:
        raise SystemExit(f"Ошибка JSON в {spec_path.name}: {e}")
    cat = yaml.safe_load((ROOT / "catalog" / "catalog.yaml").read_text(encoding="utf-8"))
    errors, warnings = validate_spec(spec, cat)
    for w in warnings:
        print(f"WARN: {w}")
    if errors:
        for e in errors:
            print(f"ERROR: {e}")
        raise SystemExit(f"Спека {spec_path.name}: {len(errors)} ошибок, сборка отменена")

    project = spec["project"]
    variants = spec.get("variants") or [
        {"sheet": "Смета", "stages": spec["stages"], "rows": spec["rows"],
         "assumptions": spec.get("assumptions", []), "platform": spec.get("platform"),
         "extras": spec.get("extras", [])}
    ]

    wb = openpyxl.load_workbook(TEMPLATE)
    cover = wb["Обложка"]
    # нейтрализация брендинга шаблона для open-source
    for row in cover.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                c.value = (c.value
                           .replace("Маркетинговой группой «Текарт» www.techart.ru",
                                    "командой веб-студии")
                           .replace("Маркетинговая группа «Текарт»:", "Услуги студии:")
                           .replace("Текарт", "Студия")
                           .replace("techart.ru", "example.com"))
    for ws in list(wb.worksheets):
        if ws.title != "Обложка":
            wb.remove(ws)

    cover["A9"] = f"Смета на разработку {project['domain']}"
    cover["A11"] = f"Заказчик: {project['customer']}"
    cover["A13"] = f"Дата: {date.today().strftime('%d.%m.%Y')}"
    cover["A15"] = "Версия документа: 1.0"
    cover["A20"] = f"Менеджер проекта: {project.get('manager', 'ХХХ')}"
    cover["A21"] = project.get("phone", "")
    cover["A22"] = project.get("email", "")
    cover["A23"] = "Проверил: ____________________"
    cover["A24"] = "Утвердил: ____________________"

    infos = []
    for v in variants:
        infos.append(render_sheet(wb, v["sheet"], v, project))

    if len(infos) > 1:
        render_compare_sheet(wb, infos, project)

    OUT_DIR.mkdir(exist_ok=True)
    out = OUT_DIR / f"{project['domain']}.xlsx"
    wb.save(out)
    strip_comments(out)
    print(f"Saved: {out}  (sheets: {[s.title for s in wb.worksheets]})")


DROP_PART = re.compile(r"(comments|threadedComments|vmlDrawing|commentsDrawing)", re.I)
DROP_REL_TYPE = re.compile(r"(comments|vmlDrawing)", re.I)
DROP_CT = re.compile(r"<(Override|Default)[^>]*(comment|vmlDrawing)[^>]*/>", re.I)
DROP_LEGACY = re.compile(r"<legacyDrawing[^>]*/>")


def render_compare_sheet(wb, infos, project):
    """Лист «Сравнение вариантов»: часы/цена/срок каждого варианта рядом."""
    ws = wb.create_sheet("Сравнение вариантов")
    ws["B1"] = f"Сравнение вариантов — {project['domain']}"
    ws["B1"].font = Font(bold=True, size=12)
    headers = ["Вариант", "Срок, р.д.", "Управление, ч", "Дизайн, ч",
               "Разработка, ч", "Маркетинг, ч", "Стоимость без НДС, ₽", "Стоимость с НДС, ₽"]
    for ci, h in enumerate(headers, start=2):
        c = ws.cell(row=3, column=ci, value=h)
        c.font = Font(bold=True)
        c.border = Border(*[Side(style="thin", color="999999")] * 4)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for i, info in enumerate(infos):
        r = 4 + i
        title = info["sheet"]
        ref = f"'{title}'"
        ws.cell(row=r, column=2, value=title)
        ws.cell(row=r, column=3, value=info["days"])
        for j, col in enumerate("DEFG", start=4):
            ws.cell(row=r, column=j, value=f"={ref}!{col}{info['total_row']}")
        ws.cell(row=r, column=8, value=f"={ref}!H{info['total_row']}")
        ws.cell(row=r, column=9, value=f"={ref}!I{info['total_row']}")
        for cc in range(2, 10):
            cell = ws.cell(row=r, column=cc)
            cell.border = Border(*[Side(style="thin", color="999999")] * 4)
    for col, w in {"B": 30, "C": 12, "D": 14, "E": 10, "F": 14, "G": 14, "H": 20, "I": 20}.items():
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                cell.font = Font(name="Arial", size=10, bold=bool(cell.font.b))


def strip_comments(path: Path):
    """Удаляет комментарии и vml-части, приехавшие из шаблона (openpyxl их сохраняет,
    но Excel показывает служебный текст в ячейке)."""
    tmp = path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            name = item.filename
            if DROP_PART.search(name):
                continue
            data = zin.read(name)
            if name == "[Content_Types].xml":
                data = DROP_CT.sub("", data.decode("utf-8")).encode("utf-8")
            elif name.endswith(".rels"):
                text = data.decode("utf-8")
                text = re.sub(r"<Relationship[^>]*?/>", lambda m: "" if DROP_REL_TYPE.search(m.group(0)) else m.group(0), text)
                data = text.encode("utf-8")
            elif re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                text = data.decode("utf-8")
                text = DROP_LEGACY.sub("", text)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


if __name__ == "__main__":
    build(Path(sys.argv[1]))

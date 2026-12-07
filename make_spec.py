# -*- coding: utf-8 -*-
"""Генератор скелета спеки specs/<name>.json из файла ответов опросника.

Использование:
    python make_spec.py specs/answers/<name>.yaml
    python make_spec.py specs/answers/<name>.yaml -o specs/<name>.json

Часы подставляются из catalog.yaml: для страниц — середина диапазона
разработки и точное значение дизайна выбранного тира сложности,
для items — тир сложности по каждой роли. Всё это — черновик:
PM обязан пройтись по строкам и скорректировать часы под проект.
"""
import argparse
import json
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import build_smeta as bs  # noqa: E402

CAT = yaml.safe_load((ROOT / "catalog" / "catalog.yaml").read_text(encoding="utf-8-sig"))
PT = CAT.get("page_types") or {}
ITEMS = {it["id"]: it for it in (CAT.get("items") or [])}
COMPLEXITIES = ("simple", "medium", "hard")

DEFAULT_STAGES = [
    {"id": "tz", "label": "Этап 1. Аналитика и черновик ТЗ"},
    {"id": "design", "label": "Этап 2. Проектирование и разработка дизайна"},
    {"id": "dev", "label": "Этап 3. Разработка и запуск"},
]

# этап каталога -> этап спеки (можно переопределить stage: в элементе items)
STAGE_MAP = {"analytics": "tz", "ux": "design", "concept": "design",
             "design": "design", "dev": "dev", "launch": "dev"}


def _midpoint(rng):
    """Середина диапазона [lo,hi] -> int, кратно 2."""
    if isinstance(rng, (list, tuple)) and len(rng) == 2:
        return bs.even_hours((rng[0] + rng[1]) / 2)
    return bs.even_hours(rng)


def _pt_hours(pt_id, complexity, role):
    spec = (PT.get(pt_id) or {}).get(role) or {}
    if complexity in COMPLEXITIES:
        v = spec.get(complexity)
        return _midpoint(v) if v else 0
    # без complexity — максимум по тирам (консервативно)
    vals = [spec[t] for t in COMPLEXITIES if spec.get(t)]
    if not vals:
        return 0
    flat = []
    for v in vals:
        flat += list(v) if isinstance(v, (list, tuple)) else [v]
    return bs.even_hours(max(flat))


def _item_hours(item, complexity):
    hours = {}
    for role, rs in (item.get("roles") or {}).items():
        if role not in bs.ROLES:
            continue  # management_note и пр. — не роли часов
        tiers = (rs or {}).get("tiers") or {}
        v = tiers.get(complexity) if complexity in COMPLEXITIES else None
        if v is None and tiers:
            v = max(tiers.values())
        if v is None and (rs or {}).get("range"):
            v = _midpoint(rs["range"])  # формат «range: [lo, hi]»
        if v:
            hours[role] = v  # tiers — int из каталога; range уже через _midpoint
    return hours


def _page_rows(page):
    """Одна запись pages -> две строки спеки (design + dev)."""
    pt_id = page["page_type"]
    pt = PT.get(pt_id)
    if not pt:
        raise SystemExit(f"pages: page_type «{pt_id}» отсутствует в catalog.yaml")
    cx = page.get("complexity", "medium")
    if cx not in COMPLEXITIES:
        raise SystemExit(f"pages: complexity «{cx}» — допустимы {COMPLEXITIES}")
    count = int(page.get("count", 1))
    base = page.get("name") or pt.get("label") or pt_id
    rows = []
    for i in range(count):
        suffix = f" ({i + 1})" if count > 1 else ""
        d_hours = _pt_hours(pt_id, cx, "design")
        v_hours = _pt_hours(pt_id, cx, "development")
        if d_hours:
            rows.append({
                "stage": "design", "name": f"Дизайн-макет: {base}{suffix}",
                "note": pt.get("note_design", ""), "hours": {"design": d_hours},
                "page": True, "page_type": pt_id})
        if v_hours:
            rows.append({
                "stage": "dev", "name": f"Разработка: {base}{suffix}",
                "note": pt.get("note_dev", ""), "hours": {"development": v_hours},
                "page": True, "page_type": pt_id})
    return rows


def _item_row(entry):
    if entry.get("name") and entry.get("hours"):
        # произвольная строка без привязки к каталогу
        return {k: entry[k] for k in
                ("stage", "name", "item_id", "note", "hours", "percent_of",
                 "percent", "role", "page", "page_type", "fixed_price",
                 "price_type", "exclude_from_dev_hours") if k in entry}
    item_id = entry.get("id")
    item = ITEMS.get(item_id)
    if not item:
        raise SystemExit(f"items: id «{item_id}» отсутствует в catalog.yaml")
    stage = entry.get("stage") or STAGE_MAP.get(item.get("stage"), "dev")
    row = {"stage": stage, "name": entry.get("name") or item["name"],
           "item_id": item_id, "note": entry.get("note") or item.get("note", "")}
    if entry.get("percent_of"):
        row.update({"percent_of": entry["percent_of"],
                    "percent": entry.get("percent", 0.1),
                    "role": entry.get("role", "development")})
    elif entry.get("hours"):
        row["hours"] = entry["hours"]
    else:
        row["hours"] = _item_hours(item, entry.get("complexity", "medium"))
    if entry.get("exclude_from_dev_hours"):
        row["exclude_from_dev_hours"] = True
    if entry.get("fixed_price") is not None:
        row["fixed_price"] = entry["fixed_price"]
    return row


def generate(answers_path: Path) -> dict:
    ans = yaml.safe_load(answers_path.read_text(encoding="utf-8-sig"))
    if not isinstance(ans, dict):
        raise SystemExit(f"{answers_path}: ожидается YAML-маппинг")

    project = dict(ans.get("project") or {})
    for f in ("domain", "customer", "rate_no_vat"):
        if not project.get(f):
            raise SystemExit(f"project.{f} — обязательное поле в {answers_path.name}")

    stages = ans.get("stages") or DEFAULT_STAGES
    stage_ids = {s["id"] for s in stages}
    for sid in ("design", "dev"):
        if sid not in stage_ids:
            raise SystemExit(f"stages: нужен этап с id «{sid}» для строк страниц")

    rows = []
    if ans.get("always_include", True):
        for pt_id in CAT.get("always_include") or []:
            rows += _page_rows({"page_type": pt_id})
    for page in ans.get("pages") or []:
        rows += _page_rows(page)
    # строки-страницы в начале, items — после (как в ручных спеках)
    for entry in ans.get("items") or []:
        rows.append(_item_row(entry))
    rows += list(ans.get("rows") or [])  # произвольные строки как есть

    variant = {
        "sheet": "Индивидуальная разработка",
        "platform": project.get("platform"),
        "stages": stages,
        "assumptions": ans.get("assumptions") or [],
        "rows": rows,
        "extras": ans.get("extras") or [],
    }
    variant.update(ans.get("variant") or {})

    spec = {"project": project, "variants": [variant]}
    return spec


def main():
    ap = argparse.ArgumentParser(description=" answers.yaml -> specs/*.json")
    ap.add_argument("answers", type=Path, help="YAML-файл с ответами опросника")
    ap.add_argument("-o", "--out", type=Path,
                    help="куда писать (по умолчанию specs/<имя_файла>.json)")
    args = ap.parse_args()

    spec = generate(args.answers)
    out = args.out or (ROOT / "specs" / f"{args.answers.stem}.json")
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(spec, ensure_ascii=False, indent=2) + "\n",
                   encoding="utf-8")

    v = spec["variants"][0]
    totals = {r: sum((row.get("hours") or {}).get(r, 0) for row in v["rows"])
              for r in bs.ROLES}
    print(f"Saved: {out}")
    print(f"  rows: {len(v['rows'])}, этапов: {len(v['stages'])}")
    print("  часы (черновик): " + ", ".join(
        f"{r}={totals[r]:g}" for r in bs.ROLES if totals[r]))
    print("Дальше: python build_smeta.py " + str(out))
    print("Не забудьте скорректировать часы под проект и прогнать "
          "python audit.py / валидацию при сборке.")


if __name__ == "__main__":
    main()

# -*- coding: utf-8 -*-
"""Аудит покрытия каталога спеками.

Показывает:
  1. page_types: использование / отсутствующие в каталоге / строки page:true
     без page_type (ручная оценка);
  2. items: строки с item_id — неизвестные id, позиции каталога без
     использования (optional отдельно), строки без page_type и item_id.

Использование:  python audit.py
"""
import json
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).parent


def iter_variants(spec):
    return spec.get("variants") or [spec]


def main():
    cat = yaml.safe_load((ROOT / "catalog" / "catalog.yaml").read_text(encoding="utf-8"))
    pt_known = set(cat.get("page_types", {}))
    items = {it["id"]: it for it in cat.get("items", [])}
    item_known = set(items)

    pt_used = {}
    item_used = {}
    pt_unknown, item_unknown, manual = [], [], []

    for p in sorted((ROOT / "specs").glob("*.json")):
        spec = json.loads(p.read_text(encoding="utf-8"))
        for v in iter_variants(spec):
            for r in v.get("rows", []):
                pt, iid = r.get("page_type"), r.get("item_id")
                if pt:
                    pt_used.setdefault(pt, set()).add(p.stem)
                    if pt not in pt_known:
                        pt_unknown.append((p.stem, pt))
                if iid:
                    item_used.setdefault(iid, set()).add(p.stem)
                    if iid not in item_known:
                        item_unknown.append((p.stem, iid))
                if not pt and not iid:
                    manual.append((p.stem, r.get("stage"), r.get("name")))

    print("=== page_types: использование в спеках ===")
    for pt in sorted(pt_known):
        print(f"  {pt:18} {', '.join(sorted(pt_used.get(pt, {'—'})))}")

    print("\n=== page_type в спеках, ОТСУТСТВУЮЩИЕ в каталоге ===")
    for s, pt in pt_unknown:
        print(f"  {s}: {pt}")
    if not pt_unknown:
        print("  нет")

    print("\n=== items: использование в спеках ===")
    for iid in sorted(item_known):
        it = items[iid]
        mark = "opt " if it.get("optional") else "    "
        srcs = ", ".join(sorted(item_used.get(iid, {"—"})))
        print(f"  {mark}{iid:28} {srcs}")

    print("\n=== item_id в спеках, ОТСУТСТВУЮЩИЕ в каталоге ===")
    for s, iid in item_unknown:
        print(f"  {s}: {iid}")
    if not item_unknown:
        print("  нет")

    print("\n=== Строки БЕЗ page_type и item_id (ручная оценка — проверить) ===")
    for s, st, n in manual:
        print(f"  {s} | {st} | {n}")
    if not manual:
        print("  нет")


if __name__ == "__main__":
    sys.exit(main())

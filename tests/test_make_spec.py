# -*- coding: utf-8 -*-
"""Тесты make_spec.py: answers.yaml -> валидная спека."""
import sys
from pathlib import Path

import pytest
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import build_smeta as bs  # noqa: E402
import make_spec  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
ANSWERS = ROOT / "specs" / "answers" / "example.yaml"


def test_example_answers_produce_valid_spec():
    spec = make_spec.generate(ANSWERS)
    cat = yaml.safe_load(
        (ROOT / "catalog" / "catalog.yaml").read_text(encoding="utf-8-sig"))
    errors, _ = bs.validate_spec(spec, cat)
    assert errors == []


def test_pages_generate_design_and_dev_rows():
    spec = make_spec.generate(ANSWERS)
    rows = spec["variants"][0]["rows"]
    pages = [r for r in rows if r.get("page_type") == "main_page"]
    assert len(pages) == 2  # design + dev
    assert {r["stage"] for r in pages} == {"design", "dev"}
    assert all(r["hours"] for r in pages)


def test_always_include_adds_service_pages():
    spec = make_spec.generate(ANSWERS)
    pts = {r.get("page_type") for r in spec["variants"][0]["rows"]}
    assert {"error_404", "policy_pages", "cookie_notice"} <= pts


def test_percent_item_has_no_hours():
    spec = make_spec.generate(ANSWERS)
    row = next(r for r in spec["variants"][0]["rows"]
               if r.get("item_id") == "adaptive_layouts")
    assert row["percent_of"] == "design_page_hours"
    assert "hours" not in row


def test_missing_required_field_fails(tmp_path):
    bad = tmp_path / "bad.yaml"
    bad.write_text(yaml.safe_dump({"project": {"domain": "x.ru"}}),
                   encoding="utf-8")
    with pytest.raises(SystemExit):
        make_spec.generate(bad)


def test_count_multiplies_page_rows():
    spec = make_spec.generate(ANSWERS)
    cards = [r for r in spec["variants"][0]["rows"]
             if r.get("name", "").startswith("Дизайн-макет: Карточка товара")]
    assert len(cards) == 2  # count: 2

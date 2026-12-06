# -*- coding: utf-8 -*-
"""Тесты расчётного ядра build_smeta.py. Запуск: pytest tests/ -v"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import build_smeta as bs  # noqa: E402


def test_even_hours_rounds_to_nearest_even():
    assert bs.even_hours(4.5) == 4
    assert bs.even_hours(4.6) == 4   # 4.6 ближе к 4
    assert bs.even_hours(5.1) == 6
    assert bs.even_hours(16.5) == 16
    assert bs.even_hours(0) == 0
    assert bs.even_hours(0.4) == 2  # минимум 2 для ненулевого


def test_resolve_percent_rows():
    rows = [
        {"stage": "design", "page": True, "hours": {"design": 10}},
        {"stage": "design", "page": True, "hours": {"design": 20}},
        {"stage": "dev", "hours": {"development": 100}},
        {"stage": "dev", "percent_of": "dev_hours", "percent": 0.1,
         "role": "development"},
    ]
    out = bs.resolve_percent_rows([dict(r) for r in rows])
    pct = out[3]
    assert pct["hours"]["development"] == bs.even_hours(100 * 0.1)


def test_exclude_from_dev_hours():
    rows = [
        {"stage": "dev", "hours": {"development": 50},
         "exclude_from_dev_hours": True},
        {"stage": "dev", "hours": {"development": 100}},
        {"stage": "dev", "percent_of": "dev_hours", "percent": 0.1,
         "role": "development"},
    ]
    out = bs.resolve_percent_rows([dict(r) for r in rows])
    # база = 100 (строка с exclude не входит), тест = 10 → чётное
    assert out[2]["hours"]["development"] == 10


def test_stage_workdays_uses_max_role():
    rows = [{"stage": "s", "hours": {"design": 40, "development": 200}}]
    stages = [{"id": "s"}]
    team = {
        "management": {"people": 1, "hpw": 20},
        "design": {"people": 1, "hpw": 20},
        "development": {"people": 2, "hpw": 20},
        "marketing": {"people": 1, "hpw": 20},
    }
    days = bs.stage_workdays(rows, stages, team)["s"]
    # design: 40/(1*20)*5=10; dev: 200/(2*20)*5=25 → max=25
    assert days == 25


def test_validate_spec_catches_errors():
    spec = {
        "project": {"domain": "x.ru", "customer": "T", "rate_no_vat": 100},
        "variants": [{
            "sheet": "S",
            "stages": [{"id": "s", "label": "S"}],
            "rows": [{"stage": "nope", "name": "r",
                      "hours": {"design": 2}, "page_type": "bad"}],
        }],
    }
    cat = {"page_types": {}, "items": []}
    errors, _ = bs.validate_spec(spec, cat)
    assert any("stage" in e for e in errors)
    assert any("page_type" in e for e in errors)

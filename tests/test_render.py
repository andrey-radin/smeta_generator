# -*- coding: utf-8 -*-
"""Smoke-тест полного рендера: реальная спека -> xlsx -> проверка содержимого."""
import sys
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import build_smeta as bs  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def _build(tmp_path, monkeypatch, spec_name="pasta"):
    monkeypatch.setattr(bs, "OUT_DIR", tmp_path)
    bs.build(ROOT / "specs" / f"{spec_name}.json")
    return tmp_path / {"pasta": "pastamille.ru.xlsx",
                       "dentalpro": "dentalpro.ru.xlsx"}[spec_name]


def test_build_produces_xlsx_with_all_sheets(tmp_path, monkeypatch):
    out = _build(tmp_path, monkeypatch)
    assert out.exists()
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Обложка", "Индивидуальная разработка",
                             "На базе шаблона", "Tilda", "Сравнение вариантов"]


def test_variant_sheet_has_rows_formulas_and_chart(tmp_path, monkeypatch):
    out = _build(tmp_path, monkeypatch)
    wb = openpyxl.load_workbook(out)
    ws = wb["Индивидуальная разработка"]
    values = [c.value for row in ws.iter_rows() for c in row]
    formulas = [v for v in values if isinstance(v, str) and v.startswith("=")]
    assert len(formulas) > 50
    # есть часы разработки (development — самая большая роль)
    assert any(v == "Разработка, ч" or (isinstance(v, str) and "азработка" in v)
               for v in values)
    # Гантт-чарт существует
    assert ws._charts, "на листе варианта нет диаграммы"


def test_cover_has_project_fields(tmp_path, monkeypatch):
    out = _build(tmp_path, monkeypatch)
    wb = openpyxl.load_workbook(out)
    cover = wb["Обложка"]
    assert "pastamille.ru" in str(cover["A9"].value)
    assert "Паста Милле" in str(cover["A11"].value)
    assert cover["A15"].value == "Версия документа: 1.0"


def test_compare_sheet_links_totals(tmp_path, monkeypatch):
    out = _build(tmp_path, monkeypatch)
    wb = openpyxl.load_workbook(out)
    ws = wb["Сравнение вариантов"]
    formulas = [c.value for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and "Индивидуальная" in c.value]
    assert formulas, "нет строки варианта в сравнении"
    # кросс-ссылки на итоги листов
    allf = [c.value for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=")]
    assert len(allf) >= 6


def test_single_variant_has_no_compare_sheet(tmp_path, monkeypatch):
    out = _build(tmp_path, monkeypatch, "dentalpro")
    wb = openpyxl.load_workbook(out)
    assert "Сравнение вариантов" not in wb.sheetnames
    assert wb.sheetnames == ["Обложка", "Индивидуальная разработка"]

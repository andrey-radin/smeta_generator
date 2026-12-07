# AGENTS.md — smeta_generator

Генератор смет xlsx: опросник → JSON-спека → `build_smeta.py` → `out/*.xlsx`.

## Команды

```powershell
pip install openpyxl pyyaml
python build_smeta.py specs\<name>.json   # → out\<domain>.xlsx
python make_spec.py specs\answers\<name>.yaml  # answers -> черновик спеки
python audit.py                          # покрытие catalog.yaml спеками
python -m pytest tests/ -q               # unit + render smoke-тесты
python -m compileall -q .                # проверка синтаксиса
```

## Структура

- `build_smeta.py` — единственный entry point. Конвейер: `validate_spec` → `resolve_percent_rows` → `stage_workdays`/`stage_role_totals` → `render_sheet` (строки, формулы, сводка, гантт) → `fit_layout` → `strip_comments`.
- `catalog/catalog.yaml` — page_types (часы по типам страниц) + items (позиции работ) + note_rules (стиль примечаний).
- `specs/*.json` — спеки проектов (обезличенные примеры: `pasta.json`, `dentalpro.json`, `example.json`). Формат: `docs/formats.md`.
- `specs/answers/*.yaml` — ответы опросника; `make_spec.py` превращает их в черновик спеки (часы — середина диапазонов каталога, tiers/range).
- `intake_questions.yaml` — опросник (блоки A–F), маппится на поля спеки.
- `template/smeta_template.xlsx` — базовый шаблон (Обложка).
- `out/` — генерируемый результат, в .gitignore.

## Жёсткие правила

- Часы design/development/marketing — всегда кратны 2 (`even_hours`).
- Тесты — только от «чистого кода» (`exclude_from_dev_hours` на ТЗ/требованиях).
- `percent_of` ссылается на `design_page_hours` / `dev_hours` / `stage_hours:<id>`.
- Новая страница/работа → сначала в `catalog.yaml`, потом в спеку; проверка `python audit.py`.
- Примечания — по `catalog.meta.note_rules` (без часов, процентов, «прочие работы»).
- Спеки и каталог могут содержать BOM — чтение только `utf-8-sig`.

## Конвенции

- Русские комментарии и строки; JSON-спеки пишутся `json.dump(ensure_ascii=False, indent=2)`.
- `item_id` обязателен у каждой строки спеки (связь с каталогом для аудита).
- `page_type` — у строк-страниц (`"page": true`).

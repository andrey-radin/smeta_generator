# Contributing

## Setup

```powershell
pip install -r requirements.txt
```

Python 3.10+. No external services, no database, no env vars required.

## Workflow

1. `python build_smeta.py specs/<name>.json` → `out/<domain>.xlsx`
2. `python audit.py` — проверь покрытие каталога спеками
3. Правки расчётного ядра (`even_hours`, `resolve_percent_rows`,
   `stage_workdays`, `stage_role_totals`) — добавь тест в `tests/`

## Rules

- Спеки и каталог могут содержать BOM — читать только `utf-8-sig`.
- Часы design/development/marketing — всегда кратны 2.
- Новая страница/работа → сначала `catalog/catalog.yaml`, потом спека.
- `item_id` и `page_type` обязательны у строк спеки.
- Не коммить реальные клиентские данные, PII, внутренние URL.
- Docs: `docs/pipeline.md` (пайплайн), `docs/formats.md` (форматы данных),
  `AGENTS.md` (правила для AI-агентов).

# Форматы данных

## 1. `intake_questions.yaml` — опросник вводных

Проходится в чате **полностью** на каждый проект. Правило: неполные вводные →
уточняющий вопрос; дефолты молча не подставляются.

```yaml
blocks:
  - id: A1                      # уникальный id
    q: "текст вопроса клиенту/себе"
    type: free_text | choice | multi | boolean
    options: [...]              # для choice/multi
    maps_to: "project.{domain,...} / page_types / items / vspec.extras"
    note: "подсказка для агента"
```

Блоки:

| Блок | Содержание | Куда маппится |
|---|---|---|
| A | Рамка: домен, платформа, ставка, языки, сроки/оплата | `project.*`, `multilanguage` |
| B | Структура сайта: страницы, каталог/e-com, ЛК, поиск | `rows[]`, `page_types`, `lk_page` |
| C | Функционал и интеграции: 1С, CRM, формы, контент | `integration_*`, `content_*` |
| D | Этапы процесса: аналитика, UX, ТЗ, дизайн-опции, SEO, документация, запуск, extras | `stage` items, `vspec.extras[]` |
| E | Коммерция: лицензии, число вариантов, формат документа | листы xlsx |
| F | Команда и сроки: people × hpw по ролям | `project.team` |

## 2. `catalog/catalog.yaml` — база знаний

### `meta`

Ставки по умолчанию, правило управления (`management_rule`: 20% от суммы
design+development+marketing, шаг 0.5), дефолтные примечания и `note_rules` —
стиль колонки «Примечание» (что можно/нельзя писать клиенту).

### `page_types` — типы страниц

```yaml
main_page:
  label: "Главная страница"
  design:      {simple: 8, medium: 16, hard: 32}
  development: {simple: [40,60], medium: [60,80], hard: [80,120]}
  note_design: "шаблон примечания для дизайн-строки"
  note_dev:    "шаблон примечания для dev-строки"
  requires: [catalog]        # опционально: условия включения
```

Формы часов: фикс `{simple/medium/hard}`, диапазон `[a,b]` (берётся середина),
`fix: N`, `per_page: N` (× количество страниц), `percent_of` (см. `calc_rules`).

### `items` — позиции работ

```yaml
- id: multilanguage
  stage: dev                 # этап по умолчанию
  name: "Мультиязычность"
  optional: true
  roles:
    development: {range: [36, 44]}
    design:       {range: [4, 8]}
  note: "описание для колонки Примечание"
```

- `stage`: `tz | design | dev | main | build` — к какому этапу относится;
- `optional: true` — не включается без явного запроса;
- `exclude_from_dev_hours` — исключает из базы расчёта тестов;
- `price_type: fixed` + `fixed_price` — строка с фикс-ценой (лицензии),
  без расчёта от часов.

## 3. `specs/<project>.json` — спецификация проекта

```jsonc
{
  "project": {
    "domain": "pastamille.ru",          // → имя выходного файла out/<domain>.xlsx
    "customer": "ООО «Паста Милле»",
    "platform": "Laravel",
    "languages": "Рус.",
    "rate_no_vat": 2600,                // ставка нормо-часа без НДС
    "vat_rate": 0.05,
    "deadline": "...", "payment": "...", "validity": "30 дней",
    "portfolio": "...", "manager": "...", "phone": "...", "email": "...",
    "team": {                            // команда для автрасчёта сроков
      "management":  {"people": 1, "hpw": 20},
      "design":       {"people": 1, "hpw": 20},
      "development":  {"people": 1, "hpw": 20},
      "marketing":    {"people": 1, "hpw": 20}
    },
    "assumptions": ["..."]               // доп. строки в «Примечаниях»
  },

  "variants": [                          // каждый вариант = лист в xlsx
    {
      "sheet": "Индивидуальная разработка",   // имя листа (≤31 симв.)
      "platform": "Laravel",
      "deadline": "≈ 2,5 месяца",            // переопределяет project.deadline
      "team": {...},                          // опционально: команда варианта
      "stages": [
        {"id": "design", "label": "Этап 2. ..."}   // "days" — ручное переопределение срока
      ],
      "rows": [
        {
          "stage": "design",                  // id этапа
          "name": "Дизайн-макет главной страницы",
          "note": "Примечание для клиента",
          "item_id": "design_page",           // привязка к каталогу (аудит)
          "page": true, "page_type": "main_page",  // тип страницы → часы из каталога
          "hours": {"design": 16, "development": 70},  // явные часы по ролям
          "percent_of": "dev_hours",          // ИЛИ процент от агрегата
          "percent": 0.14, "role": "development",
          "exclude_from_dev_hours": true,     // исключить из базы тестов
          "fixed_price": {"typical": 20500},  // фикс-цена (лицензии)
          "price_type": "fixed"
        }
      ],
      "extras": [                            // блок «Дополнительные работы», «от N ч»
        {"name": "Интеграция с CRM", "role": "development", "hours": "16", "note": "..."}
      ],
      "assumptions": ["..."]
    }
  ]
}
```

Допустимые `stage`-id: `tz`, `design`, `dev`, `main`, `build` — произвольные,
важна лишь согласованность `rows[].stage` ↔ `stages[].id`.

Альтернатива: одиночная смета без `variants` — тогда `stages`/`rows` лежат
на верхнем уровне spec.

## 4. Правила контента

- Примечания — по `catalog.meta.note_rules`: объём и состав работ,
  артефакт («Результат: …»), явные границы; запрещены часы, проценты,
  «прочие работы» без расшифровки.
- Часы Дизайн/Разработка/Маркетинг в xlsx всегда кратны 2.
- Управление в ТЗ-строках задаётся явно (75% управление / 25% разработка),
  в остальных — формулой 20%.

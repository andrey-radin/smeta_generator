# smeta_generator

Автоматическая генерация смет (xlsx) для веб-студии: по опроснику собирается
JSON-спецификация проекта, а `build_smeta.py` рендерит из неё листы-сметы
(несколько вариантов в одном файле) на базе типового шаблона.

## Пайплайн

```mermaid
flowchart LR
    A["Запрос клиента"] --> B["Опросник<br/>intake_questions.yaml"]
    B --> C["Спецификация проекта<br/>specs/&lt;domain&gt;.json"]
    C --> D["Каталог работ<br/>catalog/catalog.yaml"]
    D --> E["build_smeta.py"]
    E --> F["out/&lt;domain&gt;.xlsx<br/>Обложка + листы вариантов"]
    C -.->|проверка покрытия| G["audit.py"]
```

```mermaid
flowchart TD
    subgraph INPUT["Входные данные"]
        Q["intake_questions.yaml<br/>блоки A–F"]
        CAT["catalog.yaml<br/>page_types + items + note_rules"]
    end
    subgraph SPEC["specs/&lt;project&gt;.json"]
        P["project: domain, ставка,<br/>языки, team"]
        V["variants[]: sheet, stages,<br/>rows[], extras[]"]
    end
    subgraph ENGINE["build_smeta.py"]
        R1["resolve_percent_rows<br/>проценты → часы"]
        R2["stage_workdays<br/>часы + team → сроки"]
        R3["render_sheet<br/>строки, формулы, часы"]
        R4["fit_layout<br/>ширины/высоты строк"]
        R5["strip_comments<br/>чистка шаблона"]
    end
    OUT["out/*.xlsx"]

    Q -->|ответы интервью| SPEC
    CAT -.->|справочник id/часов| SPEC
    SPEC --> R1 --> R2 --> R3 --> R4 --> R5 --> OUT
```

## Структура репозитория

| Путь | Назначение |
|---|---|
| `intake_questions.yaml` | Опросник вводных (блоки A–F). Проходится **полностью** на каждый проект; неполные вводные → уточняющий вопрос, дефолты молча не подставляются. |
| `catalog/catalog.yaml` | База знаний: типы страниц (`page_types`), позиции работ (`items`), правила примечаний (`note_rules`). Шаблон покрывает не всё — новая страница/работа сначала добавляется сюда. |
| `specs/*.json` | Спецификации проектов: `project` (рамка) + `variants` (листы смет). Один JSON = один выходной xlsx. |
| `specs/answers/*.yaml` | Ответы опросника по проекту — вход для `make_spec.py`. |
| `make_spec.py` | Генератор черновика спеки: answers.yaml → specs/<name>.json. Часы из каталога (середина диапазонов) — PM корректирует вручную. |
| `build_smeta.py` | Генератор: JSON → xlsx по шаблону. Валидация: неизвестные id, дубли, `percent_of`, team + **warnings** при часах вне диапазонов каталога. |
| `audit.py` | Аудит покрытия: какие `page_types`/`items` используются в спеках, какие id неизвестны, какие строки без привязки. |
| `template/smeta_template.xlsx` | Базовый шаблон сметы (Обложка + пример листа). |
| `out/*.xlsx` | Результат генерации. |

| `analyze.py`, `check.py`, `inspect_zip.py` | Вспомогательные скрипты разбора шаблонов и проверки xlsx. |

## Быстрый старт

```powershell
python make_spec.py specs\answers\example.yaml   # опросник -> черновик specs\example.json
python build_smeta.py specs\pasta.json          # → out\pastamille.ru.xlsx
python audit.py                                  # аудит покрытия каталога
python -m pytest tests/ -q                        # unit + smoke-тесты
```

Типовой путь нового проекта: пройти `intake_questions.yaml` → заполнить
`specs/answers/<проект>.yaml` → `make_spec.py` → скорректировать часы в JSON →
`build_smeta.py`.

Зависимости: Python 3.10+, `openpyxl`, `pyyaml`.

## Ключевые правила генератора

- **Часы** в колонках Дизайн/Разработка/Маркетинг всегда кратны 2 (к ближайшему чётному).
- **Тесты** считаются процентом от «чистого кода»: строки с `exclude_from_dev_hours`
  (ТЗ, требования) исключаются из базы.
- **Управление** — явные часы или формула `CEILING(сумма E:G × 0.2; 0.5)`.
- **Сроки этапов** — автоматически: `дни = ceil(часы_роли / (people × hpw) × 5)`,
  этап = max по ролям; команда задаётся в `project.team` (выработка зависит от
  загрузки — уточняется на опроснике, блок F).
- **Вёрстка**: ширины колонок B/C под контент листа, высоты строк под перенос,
  единый шрифт Arial 10.
- **Extras**: блок «Дополнительные работы» в конце листа — формат «от N ч», без цены.
- **Шаблонные варианты** (Tilda/Bitrix): дизайнер собирает, разработчик тестирует
  и публикует; без корзины/заказа, если проект не e-commerce.

## Документация

- [docs/pipeline.md](docs/pipeline.md) — подробные схемы пайплайна и расчётов
- [docs/formats.md](docs/formats.md) — форматы `intake_questions.yaml`, `catalog.yaml`, `specs/*.json`

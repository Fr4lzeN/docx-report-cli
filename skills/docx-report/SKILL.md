---
name: docx-report
description: "Create, check, troubleshoot or customize Word reports with docx-report-cli. Use for YAML or JSON report outlines, DOCX and PDF, university cover sheets, DOTX styles, cross-references, charts, equations, automatic contents, importing a DOCX example and comparing formatting. Отчёты Word, стили, титульники и оглавление."
---

# Подготовка отчёта Word

Проверь `docx-report --version` и `docx-report doctor`. Для версии 1.0
используй команды ниже. При первом запуске открой [установку и демонстрацию](references/getting-started.md).
Сохраняй исходные файлы и предыдущие результаты. Пользовательские отчёты,
шаблоны и реквизиты оставляй локально.

## Выбери путь по входным данным

| Что есть | Как действовать |
| --- | --- |
| Код профиля и тема | Посмотри `profiles` и `config show --profile код`. Уточни только недостающие данные. |
| Свой DOCX или DOTX со стилями | Прочти [стили](references/styles.md). Найди имена через `inspect styles`. Запиши `source` и `map` в конфигурацию. |
| Титульник, заполненный бланк или новые поля | Открой [титулы](references/covers.md). Выполни `inspect cover`. Для старого текста используй `find` и `replace` с одной меткой `%s` в замене. |
| Несколько вузов или дисциплин | Настрой [профили](references/configuration.md). Привяжи `cover` и `theme` к нужным профилям. |
| Образец готового отчёта | Следуй [импорту](references/import.md). Проверь `missing_fields` и `ambiguities`, затем `preview` и `compare`. |
| Ошибка команды или оформления | Сверь [диагностику](references/troubleshooting.md), исправь копию и повтори проверку. |

## Собери отчёт

1. Указывай один и тот же `--config` во всех командах. Для встроенных
   профилей без локальных данных используй `--config -`. Сначала выполни
   `docx-report config validate config.yaml`. Не считай примерные имена
   и названия подтверждёнными реквизитами.
2. Заполни [блоки отчёта](references/blocks.md). Храни текст и факты в
   исходнике, оформление в конфигурации. Не добавляй вымышленные измерения.
   Для новых отчётов есть [минимальный пример](examples/minimal/report.yaml),
   [два вуза](examples/university/config.yaml) и [свой стиль](examples/custom/config.yaml).
3. Проверь документ и собери его в свободный путь. Для готового отчёта
   используй новое имя. Замени `lab` и остальные значения реальными данными.

```sh
docx-report --config config.yaml init report.yaml --profile lab --number 7 --title "Тема"
# Заполни report.yaml до проверки
docx-report --config config.yaml check report.yaml
docx-report --config config.yaml build report.yaml --pdf -o out/report.docx
```

4. Выполни [проверку результата](references/validation.md). Если доступен
   только `check`, сообщи, что страницы и PDF остались непроверенными.
   Верни пути к результатам и редактируемому описанию. Для переноса приложи
   конфигурацию, исходные шаблоны, вложенные файлы и иллюстрации с относительными
   путями. Проверь сборку копии отдельно.

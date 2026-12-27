# Конфигурация и профили

Сохраняй повторно используемые стили, титулы и реквизиты в YAML или JSON.
Приоритет выбора файла от высшего к низшему

1. `--config file.yaml` для одного вызова. `--config -` отключает локальные настройки.
2. Переменная `DOCX_REPORT_CONFIG`.
3. Первый существующий файл `config.yaml`, `config.yml`, `config.json` в `~/.config/docx-report`.

Файл в текущем каталоге подключай явно. Путь к шаблону и реестру считается от
каталога конфигурации, к рисунку — от файла, где он указан. Пути из командной
строки считаются от рабочего каталога. Для переноса проекта храни исходники
в одной папке с относительными путями. Проверь копию из другого каталога.

```sh
docx-report config init config.yaml --profile lab
docx-report config validate config.yaml
docx-report --config config.yaml profiles
docx-report --config config.yaml config show --profile lab
docx-report --config config.yaml init report.yaml --profile lab --number 1 --title "Тема"
```

`config init` создаёт пример. Замени условные данные перед выпуском отчёта.
`config show` раскрывает реквизиты и абсолютные пути. Передавай их только
владельцу. `init` создаёт план с подсказками. Удали их после заполнения.
Если у профиля свой титул, проверь [правила замены](covers.md). Для нескольких
вузов заведи отдельные ключи в `profiles` и выбери `cover` и `theme` в каждом.
Вынеси в `defaults` только действительно общие поля.

## Подсказки редактора

```sh
docx-report schema config -o config.schema.json
docx-report schema report -o report.schema.json
docx-report config init local.yaml --schema config.schema.json
docx-report --config local.yaml init plan.json --schema report.schema.json --profile lab --number 2 --title "Оптика"
```

В YAML команда добавляет комментарий для YAML Language Server. В JSON
добавляет ключ `$schema`. Редактор проверяет форму данных. Для файлов,
уникальности меток и ссылок выполни ещё [проверку CLI](validation.md).
Старые настройки без номера версии читаются как `version: 1`. Для обновления
копии выполни `docx-report config migrate old.yaml -o new.yaml` и проверь
новый файл. Версия формата задаётся отдельно от версии CLI.

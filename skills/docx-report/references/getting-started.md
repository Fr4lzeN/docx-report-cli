# Первый запуск

Нужны Python 3.11 или новее и команда `docx-report`. Если она уже установлена,
проверь версию и редактор. Для версии 1.0 выполни в новом каталоге проекта

```sh
docx-report --version
docx-report doctor
docx-report examples init demo
docx-report config validate demo/university.yaml
docx-report --config demo/university.yaml check demo/integrator.yaml
docx-report --config demo/university.yaml build demo/integrator.yaml --pdf -o out/demo.docx
```

В `demo` будут готовый профиль, описание, титул, стили и рисунок. Данные
в примерах условные. Для своего отчёта заполни [профиль](configuration.md)
сведениями пользователя. Не меняй глобальные настройки ради одной работы.

Если команда отсутствует, при наличии разрешения установи её из локального
репозитория командой `pipx install .` или `uv tool install .`. Можно указать
путь к wheel вместо точки. Выбери один способ. Для установки самого навыка
используй `docx-report skill install`. Команда создаёт новый каталог
`$CODEX_HOME/skills/docx-report`, по умолчанию в `~/.codex`. Через `--dest`
можно задать другой свободный путь.

`doctor` показывает Python, платформу, пути к LibreOffice и доступность Word
на macOS. Для `check` достаточно Python с зависимостями CLI. Для `preview`
и `build` требуется редактор даже при сохранении одного DOCX.

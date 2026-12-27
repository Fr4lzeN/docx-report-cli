# docx-report-cli

[English](README.en.md) · [Руководство для агента](skills/docx-report/SKILL.md) · [Лицензия MIT](LICENSE)

Опишите работу в YAML или JSON. Команда `docx-report` оформит титульный
лист, заголовки, оглавление, таблицы и рисунки в Word. Профиль хранит
повторяющиеся реквизиты и связывает их с шаблоном титула и стилями.
Для следующего отчёта достаточно выбрать профиль, указать номер, тему и блоки.

## Установка

Нужен Python 3.11 или новее. Из папки репозитория выполните одну
команду — `pipx install .` или `uv tool install .`. Можно установить готовый
файл `.whl`, указав его путь вместо точки. Проект пока не опубликован на PyPI.

Для расчёта страниц и вывода PDF установите LibreOffice. На Mac можно
использовать Microsoft Word. Просмотр настроек, импорт и проверка исходников
работают без редактора. Команда `docx-report doctor` покажет найденные программы.

## Первый отчёт

В свободном каталоге выполните команды ниже. CLI выгрузит [описание отчёта](examples/integrator.yaml),
[профиль](examples/university.yaml), [стили](examples/department.dotx),
[титул](examples/title.docx) и рисунок. Данные в примере условные.

```sh
docx-report doctor
docx-report examples init demo
docx-report config validate demo/university.yaml
docx-report --config demo/university.yaml check demo/integrator.yaml
docx-report --config demo/university.yaml build demo/integrator.yaml --pdf -o out/report.docx
```

В `out` появятся `report.docx` и `report.pdf`. При повторной сборке
укажите новое имя через `-o`. Ключ `--force` разрешает замену результата.
В режиме `--json` команда записывает данные в stdout, ошибки ввода — в stderr.

## Своя работа

Создайте заготовки, замените условные реквизиты и заполните текст отчёта.

```sh
docx-report config init config.yaml --profile lab
docx-report --config config.yaml init report.yaml --profile lab --number 7 --title "Проверка модели"
```

Например, для линейной зависимости можно заполнить `report.yaml` так

```yaml
profile: lab
number: 7
title: Проверка модели
blocks:
  - h1: Расчёт
  - "В таблице {{values}} приведены значения функции y = 2x."
  - table:
      id: values
      caption: Расчётные значения
      headers: [x, y]
      rows: [[0, 0], [1, 2], [2, 4]]
  - conclusion: Вывод
  - При увеличении аргумента на единицу значение функции возрастает на два.
```

Для пробного просмотра без своего отчёта выполните `preview`.
Проверяйте и собирайте готовую работу с тем же файлом настроек.

```sh
docx-report config validate config.yaml
docx-report --config config.yaml preview --profile lab -o out/preview.docx
docx-report --config config.yaml check report.yaml
docx-report --config config.yaml build report.yaml --pdf -o out/lab.docx
```

## Настройка оформления

| Задача | С чего начать |
| --- | --- |
| Задать профили, пути к файлам и подсказки редактора | [Конфигурация и JSON Schema](skills/docx-report/references/configuration.md) |
| Перенести стили из DOTX или DOCX, задать отступы, подписи и нумерацию | [Стили и страницы](skills/docx-report/references/styles.md) |
| Заменить `Работа №[%s]`, имя, дисциплину или добавить своё поле | [Титульные листы](skills/docx-report/references/covers.md) |
| Описать формулы LaTeX, рисунки, графики, ссылки, списки или разделы | [Справочник блоков](skills/docx-report/references/blocks.md) |
| Получить настройки по готовому отчёту и сравнить результат | [Импорт и сравнение](skills/docx-report/references/import.md) |
| Проверить результат или исправить ошибку | [Проверка](skills/docx-report/references/validation.md) и [диагностика](skills/docx-report/references/troubleshooting.md) |

Пути к шаблонам отсчитываются от файла конфигурации, к иллюстрациям —
от файла с блоком. Вместо `--config` можно задать переменную `DOCX_REPORT_CONFIG`
или сохранить профиль в `~/.config/docx-report/config.yaml`.
Для изолированной проверки встроенных профилей служит `--config -`.

Команды для импорта по имеющемуся образцу

```sh
docx-report inspect document sample.docx
docx-report inspect styles department.dotx
docx-report inspect cover title.docx
docx-report config import --sample sample.docx --styles department.dotx --cover title.docx -o draft.yaml
```

Проверьте `ambiguities` и заполните поля из `missing_fields`.
Настройки `--styles` и `--cover` необязательны. При их отсутствии
CLI берёт стили из образца и использует встроенный титул.
Команда `compare` сравнивает распознанные параметры оформления.
Для оценки переносов строк и страниц откройте PDF.

## Расчёт страниц

По умолчанию CLI предпочитает LibreOffice без окон. При необходимости
укажите путь к исполняемому файлу в `DOCX_REPORT_SOFFICE`. Режим
`--engine libreoffice` исключает запуск Word. В DOCX сохраняются поля
TOC, PAGEREF, SEQ и REF. После ручной правки обновите поля в редакторе.

На Mac вариант `--engine word` использует AppleScript. Word может
запросить доступ к временному документу. Переносы зависят от редактора
и установленных шрифтов. Для печати используйте PDF из той же сборки.

## Работа с агентом

Выполните `docx-report skill install`, чтобы установить навык в каталог
Codex. Для отдельной копии укажите новый каталог через `--dest`.
Команда сохраняет существующие файлы. Пример задания

> Подготовь отчёт № 7 «Проверка модели» по профилю lab из config.yaml.
> Возьми измерения из приложенной таблицы, добавь рисунок signal.png
> и сформулируй вывод. Сохрани описание отчёта, DOCX и PDF.
> Сверь номера страниц и упоминания рисунка и таблицы.

[Испытания с агентами](evals/README.md) показывают, как проверены
инструкции. Для изменений кода есть [тесты и снапшоты](tests/README.md).

# Настройки по образцу DOCX

Возьми исходный отчёт, отдельный титул и DOTX, если они есть. Сохрани их
без изменений. Посмотри, какие роли и страницы распознаются.

```sh
docx-report inspect document sample.docx
docx-report inspect styles department.dotx
docx-report inspect cover title.docx
docx-report config import --sample sample.docx --styles department.dotx --cover title.docx --profile lab -o draft.yaml
```

Можно пропустить `--styles`, тогда источником стилей будет сам образец.
Если отдельного титула нет, пропусти `--cover`. CLI подключит встроенный бланк.
Не используй многостраничный образец как титул.

1. Прочти `ambiguities` и `missing_fields`. Уточни спорные соответствия
   по [списку ролей](styles.md). Заполни пустые поля по данным пользователя.
   Проверь город, названия, ФИО и год. Найди уже заполненные строки на
   [титуле](covers.md) и задай для них `find` и `replace`.
2. Для образца с несколькими разделами сверь параметры последнего раздела.
   Внутренние смены формата бумаги опиши в отчёте блоками `section`.
3. Выполни `docx-report config validate draft.yaml`. Проверь результат командой
   `docx-report --config draft.yaml preview --profile lab -o out/preview.docx`.
   Она создаёт пробные DOCX и PDF. Если профиль требует дополнительных
   данных, передай `--fields fields.yaml` со словарём реквизитов без обёртки.
4. После [сборки своего отчёта](validation.md) выполни
   `docx-report compare sample.docx out/report.docx`. Смотри `equal`,
   `differences` и `ambiguities`. При различиях команда может завершиться
   с кодом 0. Она сравнивает параметры распознанных ролей и разделов.
   Отдельные выделения внутри абзаца и расположение объектов на странице
   проверь в PDF самостоятельно.

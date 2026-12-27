# docx-report-cli

[Russian version](README.md)

Write a report as YAML or JSON. The `docx-report` command applies Word styles,
fills a cover sheet, numbers headings and captions, and builds a table of
contents. You can reuse the same profile across reports. The bundled examples
and most CLI messages are in Russian.

## Install

Use Python 3.11 or later. This project is not yet on PyPI. From a Git checkout,
choose one of the following installation methods.

- With pipx, run `pipx install .`.
- With uv, run `uv tool install .`.
- To build a wheel for another machine, run `python -m pip wheel . --no-deps -w dist`.
  Copy the resulting wheel to that machine and pass its path to `pipx install`
  or `uv tool install`.

For pagination and PDF export, install LibreOffice or use Microsoft Word on
macOS. Run `docx-report doctor` to see which renderer is available. If needed,
set `DOCX_REPORT_SOFFICE` to the path of the LibreOffice executable.

## Build your first report

Start in a directory where `demo` does not exist. You can export the bundled
examples and validate the input without a renderer.

```sh
docx-report examples init demo
docx-report --config demo/university.yaml check demo/integrator.yaml
```

With LibreOffice installed, generate `out/report.docx` and `out/report.pdf`.

```sh
docx-report --config demo/university.yaml build demo/integrator.yaml \
  --engine libreoffice --pdf -o out/report.docx
```

Use a new output path on subsequent runs or pass `--force` to replace the
results. The [example report](examples/integrator.yaml) includes an equation,
a table, an image and cross-references. The [configuration](examples/university.yaml)
maps report roles to styles in a DOTX file and cover fields to markers in a DOCX.
Template paths are relative to the configuration file. Image paths are relative
to the report file.

## Start a new report

Export JSON Schemas for your editor and create a configuration and report
that reference them. Replace the sample values in `config.yaml` and edit the
`blocks` in `report.yaml`.

```sh
docx-report schema config -o config.schema.json
docx-report schema report -o report.schema.json
docx-report config init config.yaml --schema config.schema.json
docx-report --config config.yaml init report.yaml --profile lab \
  --number 1 --title "First experiment" --schema report.schema.json
docx-report config validate config.yaml
docx-report --config config.yaml check report.yaml
```

Use `preview` to see how the profile formats sample content. It writes
`preview.docx` and `preview.pdf`. Use `build` for the actual report.

```sh
docx-report --config config.yaml preview --profile lab -o preview.docx --engine libreoffice
docx-report --config config.yaml build report.yaml --engine libreoffice --pdf
```

## Reuse an existing Word layout

Try these commands with the example output first. Substitute your own DOCX
sample, style library and cover sheet when ready.

```sh
docx-report inspect document out/report.docx
docx-report inspect styles demo/department.dotx
docx-report inspect cover demo/title.docx
docx-report config import --sample out/report.docx --styles demo/department.dotx \
  --cover demo/title.docx --profile lab -o imported.yaml
```

Import creates a draft. Review `ambiguities` and fill in the profile values
listed in `missing_fields`. Both `--styles` and `--cover` are optional. Without
them the CLI reads styles from the sample and uses its built-in cover.
Validate with `docx-report config validate imported.yaml` and preview the
profile using `--config imported.yaml`. Compare the layout with
`docx-report compare out/report.docx preview.docx` after generating a fresh
preview. The comparison focuses on formatting by role and ignores body text.

For automation, add `--json` to CLI commands. See the [agent guide](skills/docx-report/SKILL.md)
for block syntax and template maps.

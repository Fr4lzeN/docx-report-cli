from pathlib import Path
import json

from docx_report.cli import main

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def invoke(capsys, *args, status=0):
    assert main(["--config", "-", *map(str, args), "--json"]) == status
    result = capsys.readouterr()
    return json.loads(result.err if status else result.out)


def test_json(capsys, tmp_path):
    assert "navigation" in invoke(capsys, "profiles")
    assert invoke(capsys, "styles", EXAMPLES / "department.dotx")[0]["name"]
    assert invoke(capsys, "check", EXAMPLES / "integrator.yaml")["blocks"] == 14
    assert "error" in invoke(capsys, "check", tmp_path / "missing", status=2)


def test_doctor_respects_explicit_binary(capsys, monkeypatch, tmp_path):
    path = tmp_path / "my-soffice"
    path.touch()
    monkeypatch.setenv("DOCX_REPORT_SOFFICE", str(path))
    assert invoke(capsys, "doctor")["soffice"] == str(path)


def test_example_export(tmp_path, capsys):
    dest = tmp_path / "example"
    result = invoke(capsys, "examples", "init", dest)
    assert (dest / "title.docx").exists()
    assert main(["--config", result["config"], "check", str(dest / "integrator.yaml")]) == 0
    capsys.readouterr()
    invoke(capsys, "examples", "init", dest, status=2)


def test_skill_install(tmp_path, capsys, monkeypatch):
    monkeypatch.setenv("CODEX_HOME", str(tmp_path))
    result = invoke(capsys, "skill", "install")
    dest = Path(result["skill"])
    assert dest == tmp_path / "skills/docx-report"
    assert (dest / "references/blocks.md").is_file()
    (dest / "SKILL.md").write_text("local")
    invoke(capsys, "skill", "install", status=2)
    assert (dest / "SKILL.md").read_text() == "local"


def test_config_init(capsys, tmp_path):
    path = tmp_path / "a/config.json"
    invoke(capsys, "config", "init", path, "--profile", "demo")
    assert json.loads(path.read_text(encoding="utf-8"))["profiles"]["demo"]["discipline"]
    invoke(capsys, "config", "init", path, status=2)


def test_config_show(capsys):
    result = invoke(capsys, "config", "show", "--profile", "navigation")
    assert result["values"]["discipline"] == "Навигация"
    assert Path(result["templates"]["cover"]).is_file()


def test_migration(capsys, tmp_path):
    source = EXAMPLES / "university.yaml"
    target = tmp_path / "new/config.json"
    invoke(capsys, "config", "migrate", source, "-o", target)
    assert json.loads(target.read_text(encoding="utf-8"))["version"] == 1
    assert main(["--config", str(target), "check", str(EXAMPLES / "integrator.yaml")]) == 0


def test_migration_across_drives_preserves_resource_paths(capsys, tmp_path):
    from unittest.mock import patch

    target = tmp_path / "new/config.json"
    # Windows cannot express a path from the temporary directory on C: to a D: checkout.
    with patch("os.path.relpath", side_effect=ValueError("paths on different drives")):
        invoke(capsys, "config", "migrate", EXAMPLES / "university.yaml", "-o", target)
    data = json.loads(target.read_text(encoding="utf-8"))
    assert Path(data["themes"]["department"]["file"]) == EXAMPLES / "department.dotx"
    assert Path(data["covers"]["practical"]["file"]) == EXAMPLES / "title.docx"
    assert main(["--config", str(target), "check", str(EXAMPLES / "integrator.yaml")]) == 0


def test_cover_inspection(capsys):
    result = invoke(capsys, "inspect", "cover", EXAMPLES / "title.docx")
    assert "{title}" in result["markers"]
    assert result["sections"] == 1


def test_validate_all_templates(tmp_path, capsys):
    assert invoke(capsys, "config", "validate", EXAMPLES / "university.yaml")["valid"]
    config = tmp_path / "c.yaml"
    for group in ("themes", "covers"):
        config.write_text(group + ": {other: {file: missing.docx}}", encoding="utf-8")
        result = invoke(capsys, "config", "validate", config, status=2)
        assert f"{group}.other" in result["error"]


def test_field_hints(tmp_path, capsys):
    spec = tmp_path / "test.yml"
    spec.write_text("profile: navigation\ntitle: T\nnumber: 1\nyear: '2025'\n", encoding="utf-8")
    assert "year: 2026" in invoke(capsys, "check", spec, status=2)["error"]
    spec.write_text("profils: {}", encoding="utf-8")
    assert "profiles" in invoke(capsys, "config", "validate", spec, status=2)["error"]


def test_check_counts_hidden_headings(capsys, tmp_path):
    config = tmp_path / "c.yaml"
    config.write_text("toc: {enabled: false}", encoding="utf-8")
    assert main(["--config", str(config), "check", str(EXAMPLES / "integrator.yaml"), "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["headings"] == 5


def test_word_inspect(capsys):
    data = invoke(capsys, "inspect", "document", EXAMPLES / "title.docx")
    assert data["sections"] and "ambiguities" in data
    assert invoke(capsys, "inspect", "styles", EXAMPLES / "department.dotx")[0]["properties"] is not None


def test_format_comparison(capsys):
    template = EXAMPLES / "title.docx"
    assert invoke(capsys, "compare", template, template)["equal"]


def test_nested_global_options(capsys):
    assert main(["config", "show", "--profile", "navigation", "--config",
                 str(EXAMPLES / "university.yaml"), "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["templates"]["styles"].endswith("department.dotx")
    assert main(["config", "show", "--json"]) == 2
    assert "--profile" in json.loads(capsys.readouterr().err)["error"]


def test_import_exposes_uncertainties(capsys, tmp_path):
    output = tmp_path / "imported.yaml"
    result = invoke(capsys, "config", "import", "--sample", EXAMPLES / "title.docx",
                    "--styles", EXAMPLES / "department.dotx", "--profile", "demo", "-o", output)
    assert result["ambiguities"] and "teacher" in result["missing_fields"]
    assert "demo" in output.read_text(encoding="utf-8")


def test_style_preview(tmp_path, capsys, monkeypatch):
    cfg = tmp_path / "cfg.yaml"
    cfg.write_text("styles: {overrides: {note: {italic: true}}}\n"
                   "profiles: {custom: {discipline: Optics, teacher: Lecturer}}", encoding="utf-8")
    def capture(doc, entries, dest, pdf, engine, force):
        assert pdf and not force and entries
        assert any(p.style.name == "Report role note" and "note" in p.text for p in doc.paragraphs)
        assert any("Optics" in p.text for p in doc.paragraphs)
        return "libreoffice", 5, [3, 4, 5]
    monkeypatch.setattr("docx_report.cli.publish", capture)
    result = invoke(capsys, "preview", "--config", cfg, "-o", tmp_path / "sample.docx")
    assert result["pdf"].endswith("sample.pdf")
    invoke(capsys, "preview", "--profile", "unknown", status=2)


def test_force_cannot_replace_other_profiles_or_file_aliases(tmp_path, capsys, monkeypatch):
    from shutil import copyfile
    def fail(*args):
        raise AssertionError("would overwrite a template")
    monkeypatch.setattr("docx_report.cli.publish", fail)
    cfg = tmp_path / "cfg.yaml"
    cfg.write_text("covers: {unused: {file: old.docx}}", encoding="utf-8")
    template = tmp_path / "old.docx"
    copyfile(EXAMPLES / "title.docx", template)
    alias = tmp_path / "alias.docx"
    alias.hardlink_to(template)
    for target in [template, alias, tmp_path / "OLD.docx"]:
        if target.exists():
            result = invoke(capsys, "build", EXAMPLES / "integrator.yaml", "--config",
                            cfg, "--force", "-o", target, status=2)
            assert "исходным файлом" in result["error"]


def test_validate_and_preview_reject_malformed_overrides(tmp_path, capsys):
    config = tmp_path / "broken.yaml"
    for content in ["styles: {overrides: 5}", "themes: {other: {overrides: null}}"]:
        config.write_text(content, encoding="utf-8")
        for command in [("config", "validate"), ("preview",)]:
            result = invoke(capsys, "--config", config, *command, status=2)
            assert "overrides" in result["error"]

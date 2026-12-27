"""Functional counterparts to the twelve independent agent tasks.

These are CLI and artifact checks, not scores for an agent. The render suite
requires DOCX_REPORT_RENDER=1 and a working LibreOffice executable.
"""
import json
from io import BytesIO
from pathlib import Path

import pytest
import yaml
from docx import Document

from docx_report.cli import main
from docx_report.config import Settings
from docx_report.render import compose
from docx_report.spec import load_spec


@pytest.fixture
def cli(capsys, monkeypatch, tmp_path):
    monkeypatch.setenv("DOCX_REPORT_CONFIG", "-")
    monkeypatch.chdir(tmp_path)

    def invoke(*args, status=0):
        result = main(["--json", *map(str, args)])
        output = capsys.readouterr()
        assert result == status, output.err or output.out
        if status:
            return json.loads(output.err)["error"]
        return json.loads(output.out)

    return invoke


def save(path, data):
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
    return path


def read(path):
    return yaml.safe_load(path.read_text(encoding="utf-8"))


def materialize(cli, config, path):
    """Run the actual check command and inspect a serialized, reopened DOCX without an editor."""
    cli("--config", config, "check", path)
    settings = Settings(config)
    spec = load_spec(path, settings.profiles)
    doc, _ = compose(spec, path.parent, **settings.templates(spec["profile_name"]))
    buf = BytesIO()
    doc.save(buf)
    return Document(buf)


def report(path, **fields):
    return save(path, {"profile": "lab", "number": 7, "title": "Свет", "year": 2031,
                       "blocks": [{"h1": "Раздел"}, "Текст работы."], **fields})


def test_01_first_start_without_access_to_local_profiles(cli, tmp_path):
    config = tmp_path / "config.yaml"
    cli("config", "init", "--profile", "optics")
    settings = read(config)
    settings["defaults"].update(student="Студент Тестовый", group="ПР-2")
    save(config, settings)
    assert cli("config", "validate", config)["valid"]
    profile = cli("--config", config, "config", "show", "--profile", "optics")
    assert profile["values"]["student"] == "Студент Тестовый"
    path = tmp_path / "report.yaml"
    cli("--config", config, "init", path, "--profile", "optics", "--number", "5", "--title", "Линза")
    source = read(path)
    assert source["title"] == "Линза"
    assert source["number"] == "5"
    assert cli("--config", config, "check", path)["blocks"] == len(source["blocks"])
    assert "optics" not in cli("profiles")


def test_02_ready_profile_needs_only_number_title_and_content(cli, tmp_path):
    config = tmp_path / "course.yaml"
    cli("config", "init", config, "--profile", "lab")
    values = cli("--config", config, "config", "show", "--profile", "lab")["values"]
    before = config.read_bytes()
    for number, title in [(1, "Цвет"), (2, "Отражение")]:
        path = report(tmp_path / f"report-{number}.yaml", number=number, title=title)
        doc = materialize(cli, config, path)
        paragraphs = "\n".join(p.text for p in doc.paragraphs)
        for field in ("student", "teacher", "discipline", "institution"):
            assert values[field] in paragraphs
        assert title in paragraphs and f"№ {number}" in paragraphs
    assert config.read_bytes() == before

"""Functional counterparts to the twelve independent agent tasks.

These are CLI and artifact checks, not scores for an agent. The render suite
requires DOCX_REPORT_RENDER=1 and a working LibreOffice executable.
"""
import json
from pathlib import Path

import pytest
import yaml

from docx_report.cli import main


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

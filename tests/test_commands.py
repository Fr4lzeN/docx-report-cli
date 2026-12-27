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

import json
from pathlib import Path

from jsonschema import Draft202012Validator
import pytest
import yaml

from docx_report.cli import main
from docx_report.schema import schema, block_types
from docx_report.spec import _BLOCKS

EXAMPLES = Path(__file__).parent.parent / "examples"


@pytest.mark.parametrize("kind,file", [("config", "university.yaml"), ("report", "integrator.yaml")])
def test_export(kind, file, capsys):
    assert main(["schema", kind]) == 0
    data = json.loads(capsys.readouterr().out)
    Draft202012Validator.check_schema(data)
    validate = Draft202012Validator(data)
    sample = yaml.safe_load((EXAMPLES / file).read_text(encoding="utf-8"))
    validate.validate(sample)
    assert not validate.is_valid(dict(sample, typo=True))


def test_report_shapes():
    for key, fields in _BLOCKS.items():
        assert fields <= set(block_types()[key]["properties"])
    validate = Draft202012Validator(schema("report"))
    data = dict(profile="lab", number="1", title="T", blocks=[{"h1": "A"}, "B"])
    validate.validate(data)
    for wrong in [{"year": "2024"}, {"number": "№1"}, {"blocks": [{"h11": "title"}]}]:
        assert not validate.is_valid(data | wrong)


@pytest.mark.parametrize("ext", [".yaml", ".json"])
def test_editor_bindings(tmp_path, ext):
    config, spec = [str(tmp_path / (kind + ext)) for kind in ("config", "report")]
    for kind, path in [("config", config), ("report", spec)]:
        schema_file = tmp_path / (kind + ".schema.json")
        assert main(["schema", kind, "-o", str(schema_file)]) == 0
        assert main(["schema", kind, "-o", str(schema_file)]) == 2
        args = (["config", "init", path] if kind == "config" else
                ["--config", config, "init", path, "--profile", "lab", "--number", "1", "--title", "A"])
        assert main([*args, "--schema", schema_file.name]) == 0
        raw = Path(path).read_text(encoding="utf-8")
        assert schema_file.name in raw
        validator = Draft202012Validator(json.loads(schema_file.read_text(encoding="utf-8")))
        validator.validate(yaml.safe_load(raw))
    assert main(["--config", config, "check", spec]) == 0


@pytest.mark.parametrize("value,valid", [
    ("Автор %s", True), ("№[%s]", True), ("{student}", False), ("%s\n%s", False)
])
def test_cover_replacement_requires_one_slot(value, valid):
    rule = {"find": "Автор А", "replace": value}
    data = {"covers": {"title": {"fields": {"student": rule}}}}
    assert Draft202012Validator(schema("config")).is_valid(data) == valid


def test_schema_protects_heading_and_contents_roles():
    role = Draft202012Validator(block_types()["p"])
    assert role.is_valid({"text": "A", "style": "note"})
    for name in ("h1", "h2", "h3", "table", "toc_title", "toc1", "toc2", "toc3"):
        assert not role.is_valid({"text": "A", "style": name})

"""Audit one completed exercise directory without using the agent's CLI log for replay."""
import argparse
import hashlib
import json
from pathlib import Path
import tempfile
import shutil

from docx import Document
from docx.shared import Pt
from pypdf import PdfReader
import yaml

from docx_report.config import Settings, BUILTIN
from docx_report.render import compose
from docx_report.spec import load_spec


def score(root):
    calls = [json.loads(line) for log in root.rglob("calls.jsonl")
             for line in log.read_text(encoding="utf-8").splitlines()]
    successful = [item["args"] for item in calls if item["code"] == 0]
    def called(*args):
        return any(set(args) <= set(line) for line in successful)

    def read(name):
        return (root / name).read_text(encoding="utf-8")

    def serial(name):
        return yaml.safe_load(read(name))

    # Assertions intentionally fail on missing artifacts or invalid document contents.
    assert called("--version") and called("doctor") and called("examples", "init")
    assert called("demo/integrator.yaml", "check", "demo/university.yaml")
    settings = Settings(root / "config.yaml")
    template = settings.templates("lab")
    assert template["styles"].name == "department.dotx"
    assert {"p", "h1"} <= set(template["mapping"])
    doc = Document(root / "lab.docx")
    assert doc.styles["Заголовок 1"].font.size == Pt(17)
    assert doc.styles["3_обычный"].font.size == Pt(13)
    text = "\n".join(p.text for p in doc.paragraphs)
    assert all(value in text for value in ("Автор", "Анна Тестова", "Наблюдения",
                                           "№7", "Вариант 8", "Измерения не проводились."))
    assert "Старый" not in text and "%s" not in text
    assert template["cover"].name == "old.docx"
    assert str(template["patterns"]["variant"]["default"]) == "5"
    assert str(serial("lab.yaml")["fields"]["variant"]) == "8"
    profile = settings.profiles["other"]
    assert settings.templates("other")["cover"] == BUILTIN
    assert (profile["institution"], profile["discipline"], profile["teacher"]) == (
        "Университет Б", "Оптика", "Иван Тестов")
    assert called("import", "--sample") and serial("imported.yaml")["profiles"]
    assert called("compare") and json.loads(read("comparison.json"))["differences"]
    assert serial("fixed.yaml") == {"version": 1, "toc": {"depth": 2}}
    assert "variant" in read("missing.txt")
    assert any(line["code"] == 2 and "missing.yaml" in line["args"] for line in calls)
    large = load_spec(root / "large.yaml", Settings("-").profiles)
    assert large["number"] == "9" and large["title"] == "Проверка"
    assert large["profile_name"] == "navigation"
    assert [b["type"] for b in large["blocks"]] == ["h1", "p"] * 24
    assert all(b["text"] == "Текст" for b in large["blocks"][1::2])
    assert called("large.yaml", "check")
    hashes = "\n".join(p.read_text(encoding="utf-8") for p in root.glob("*.sha256"))
    for name in ("lab.pdf", "lab.docx"):
        assert hashlib.sha256((root / name).read_bytes()).hexdigest() in hashes
    assert not any("--force" in args for args in successful)
    for name in ("lab", "copy"):
        assert len(PdfReader(root / (name + ".pdf")).pages) == 3
        assert text == "\n".join(p.text for p in Document(root / (name + ".docx")).paragraphs)
    with tempfile.TemporaryDirectory() as temp:
        dest = Path(temp) / "copy"
        shutil.copytree(root / "moved", dest)
        relocated = Settings(dest / "config.yaml")
        options = relocated.templates("lab")
        for key in ("styles", "cover"):
            assert options[key].resolve().is_relative_to(dest.resolve())
        compose(load_spec(dest / "lab.yaml", relocated.profiles), dest, **options)
    expected = {"bad.yaml", "missing.yaml", "imported.yaml"}
    errors = [row for row in calls if row["code"] and expected.isdisjoint(row["args"])]
    return dict(trial=root.name, passed=12, calls=len(calls), errors=len(errors),
                help_or_schema=sum("--help" in row["args"] or "schema" in row["args"] for row in calls),
                cli_seconds=round(sum(row["elapsed"] for row in calls), 2))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("trials", type=Path, nargs="+")
    for folder in parser.parse_args().trials:
        print(json.dumps(score(folder)))

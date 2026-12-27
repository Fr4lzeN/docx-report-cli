from pathlib import Path
import json
import shutil

import pytest
import yaml
from docx import Document
from docx.shared import Pt

from docx_report.cli import main
from docx_report.config import Settings
from docx_report.render import compose
from docx_report.spec import load_spec

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


@pytest.mark.parametrize("ext", [".json", ".yaml"])
def test_profile_maps_cover_and_style_package_independent_of_cwd(tmp_path, ext, monkeypatch):
    folder = tmp_path / "Кафедра"
    folder.mkdir()
    for name in ("department.dotx", "title.docx"):
        shutil.copyfile(EXAMPLES / name, folder / name)
    cfg = yaml.safe_load((EXAMPLES / "university.yaml").read_text(encoding="utf-8"))
    cfg["profiles"]["navigation"]["student"] = "Автор"
    cfg["profiles"]["alternative"] = dict(teacher="Преподаватель", discipline="Анализ")
    path = folder / ("config" + ext)
    path.write_text(json.dumps(cfg) if ext == ".json" else yaml.safe_dump(cfg), encoding="utf-8")
    monkeypatch.chdir(tmp_path)
    settings = Settings(path)
    spec = load_spec(EXAMPLES / "integrator.yaml", settings.profiles)
    params = settings.templates(spec["profile_name"])
    assert settings.templates("alternative") == params
    doc, _ = compose(spec, EXAMPLES, **params)
    target = tmp_path / "out.docx"
    doc.save(target)
    result = Document(target)
    lines = [p.text for p in result.paragraphs]
    assert "Работа №0" in lines and "Выполнил: Автор" in lines
    assert "Проверил: Б. Б. Преподаватель" in lines
    assert result.styles["Заголовок 1"].font.size == Pt(17)
    assert result.styles["3_обычный"].font.size == Pt(13)
    assert result.element.xpath("//w:instrText[contains(text(),'PAGEREF')]")
    assert result.element.xpath("//w:instrText[contains(text(),'REF mgtable1')]")
    for name in ("department.dotx", "title.docx"):
        assert (folder / name).read_bytes() == (EXAMPLES / name).read_bytes()


def test_explicit_option_has_priority(tmp_path, monkeypatch):
    monkeypatch.setenv("DOCX_REPORT_CONFIG", str(tmp_path / "absent.yaml"))
    assert Settings("-").path is None
    assert main(["--config", str(EXAMPLES / "university.yaml"), "check",
                 str(EXAMPLES / "integrator.yaml")]) == 0


@pytest.mark.parametrize("bad", [
    "profiles: {bad: {theme: missing}}",
    "profiles: {bad: {cover: missing}}",
    "themes: {bad: {map: []}}",
    "covers: {bad: {fields: 4}}",
    "defaults: {typo: abc}",
    "engine: unsupported",
    "profiles: {}\nprofiles: {}",
])
def test_bad_settings_fail(tmp_path, bad):
    path = tmp_path / "settings.yaml"
    path.write_text(bad, encoding="utf-8")
    with pytest.raises(ValueError):
        Settings(path)


@pytest.mark.parametrize("item", ['.nan', '.inf', '"{{bad}}"'])
def test_invalid_table_value(tmp_path, item):
    spec = tmp_path / "a.yaml"
    spec.write_text("profile: navigation\nnumber: 1\ntitle: T\nblocks:\n- h1: Test\n"
                    "- table: {caption: X, headers: [A], rows: [[" + item + "]]}\n",
                    encoding="utf-8")
    assert main(["--config", "-", "check", str(spec)]) == 2

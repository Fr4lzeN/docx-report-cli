"""Only packaged resources should be necessary to run the guide examples."""
import re
from pathlib import Path

import pytest

from docx_report.bundle import install_skill
from docx_report.cli import main


@pytest.mark.parametrize("kind", ["minimal", "university", "custom"])
def test_skill_examples_run_after_install(tmp_path, kind):
    guide = install_skill(tmp_path / "guide")["skill"]
    source = guide / "examples" / kind
    cfg = source / "config.yaml"
    assert main(["--config", str(cfg) if cfg.exists() else "-", "check",
                 str(source / "report.yaml")]) == 0


def test_installed_guide_is_self_contained(tmp_path):
    root = install_skill(tmp_path / "guide")["skill"]
    for path in root.rglob("*.md"):
        for target in re.findall(r"\]\(([^)#]+)", path.read_text(encoding="utf-8")):
            if "://" not in target:
                ref = (path.parent / target).resolve()
                assert ref.is_relative_to(root.resolve()) and ref.is_file(), (path, target)
    assert not list(Path(root).rglob("*.pyc"))

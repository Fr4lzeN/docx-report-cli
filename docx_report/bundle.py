"""Read the same materials from a source tree and an installed wheel."""
from pathlib import Path
import shutil


def bundled(name):
    package = Path(__file__).parent
    if (package / name).is_dir():
        return package / name
    return package.parent / ("skills/docx-report" if name == "guide" else "examples")


def export_examples(path):
    if path.exists():
        raise ValueError(f"{path} уже существует. Выберите новый каталог для примеров")
    shutil.copytree(bundled("examples"), path, ignore=shutil.ignore_patterns("__*"))
    return {"directory": path.absolute(), "config": (path / "university.yaml").absolute()}

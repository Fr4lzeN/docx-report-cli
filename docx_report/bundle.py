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


def install_skill(target=None):
    """Install only into a new directory. Never replace local changes."""
    import os
    from tempfile import TemporaryDirectory
    root = Path(os.environ.get("CODEX_HOME", Path.home() / ".codex"))
    dest = target or root / "skills" / "docx-report"
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists() or dest.is_symlink():
        raise ValueError(f"{dest} уже существует. Выберите новый путь через --dest")
    with TemporaryDirectory(dir=dest.parent) as tmp:
        staged = Path(tmp) / "docx-report"
        shutil.copytree(bundled("guide"), staged, ignore=shutil.ignore_patterns("__*"))
        staged.rename(dest)
    return {"skill": dest.absolute()}

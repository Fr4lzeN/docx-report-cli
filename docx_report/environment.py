"""One source of truth for renderer discovery and doctor."""
import os
import platform
import shutil
from pathlib import Path


def soffice():
    configured = os.environ.get("DOCX_REPORT_SOFFICE")
    if configured:
        path = Path(configured).expanduser()
        return str(path) if path.is_file() else None
    which = shutil.which("soffice")
    if which:
        return which
    roots = [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    for var in ("ProgramFiles", "ProgramFiles(x86)"):
        if var in os.environ:
            roots.append(Path(os.environ[var]) / "LibreOffice/program/soffice.exe")
    return next((str(path) for path in roots if path.is_file()), None)


def doctor():
    office = soffice()
    word = platform.system() == "Darwin" and Path("/Applications/Microsoft Word.app").exists()
    return dict(python=platform.python_version(), system=platform.system(), soffice=office,
                word=word, auto="libreoffice" if office else "word" if word else None,
                hint=None if office or word else "Укажите путь к soffice в DOCX_REPORT_SOFFICE")

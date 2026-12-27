"""Opt-in LibreOffice page snapshots. A mismatch writes diff PNGs to pytest's temp dir."""
import os
import subprocess

import pytest

from docx_report.render import publish
from test_snapshots import example, GOLDEN

pytestmark = pytest.mark.skipif(os.environ.get("DOCX_REPORT_VISUAL") != "1",
                                reason="requires matching LibreOffice, Poppler and fonts")


def test_rendered_pages(tmp_path):
    from PIL import Image, ImageChops

    doc, entries = example(True)
    _, count, pages = publish(doc, entries, tmp_path / "sample.docx", True, "libreoffice", False)
    assert count == 5 and pages[0] == 3 and pages[-1] == 5
    subprocess.run(["pdftoppm", "-r", "90", "-png", "sample.pdf", "page"],
                   cwd=tmp_path, check=True)
    for num in range(1, count + 1):
        name = f"page-{num}.png"
        actual = Image.open(tmp_path / name).convert("RGB")
        reference = GOLDEN / name
        if os.environ.get("UPDATE_DOCX_SNAPSHOTS") == "1" and not os.getenv("CI"):
            actual.save(reference)
        expected = Image.open(reference).convert("RGB")
        assert expected.size == actual.size
        diff = ImageChops.difference(actual, expected)
        # Ignore very small differences in text edge antialiasing.
        changed = sum(diff.convert("L").histogram()[25:])
        if changed > actual.width * actual.height * 0.0004:
            diff.save(tmp_path / f"diff-{name}")
            pytest.fail(f"{name}: {changed} pixels changed, see {tmp_path}")

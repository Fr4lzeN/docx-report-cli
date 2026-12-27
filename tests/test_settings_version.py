import pytest
from docx_report.config import Settings


def test_legacy_and_v1_match(tmp_path):
    path = tmp_path / "example.yaml"
    path.write_text("version: 1\n", encoding="utf-8")
    assert Settings(path).profiles == Settings("-").profiles


@pytest.mark.parametrize("value", ["false", "true", "3", "null", "'1'"])
def test_reject_unsupported_version(tmp_path, value):
    path = tmp_path / "config.yaml"
    path.write_text(f"version: {value}", encoding="utf-8")
    with pytest.raises(ValueError, match="version"):
        Settings(path)

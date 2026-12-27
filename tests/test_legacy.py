"""Compatibility with unversioned configurations and the original profile registry."""
import json

import pytest
import yaml

from docx_report.cli import main


@pytest.mark.parametrize("profile", ["navigation", "control", "modeling", "reliability", "systems"])
@pytest.mark.parametrize("suffix", [".yaml", ".json"])
def test_original_profile_with_unversioned_config(profile, suffix, tmp_path, capsys):
    config = tmp_path / ("legacy" + suffix)
    report = tmp_path / ("report" + suffix)
    data = {"profiles": {profile: {"discipline": "Test", "teacher": "T"}}}
    spec = {"number": "6–7", "title": "Experiment", "profile": profile,
            "blocks": [{"h1": "Results"}, {"h2": "Test"}, "A", {"conclusion": "Summary"}, "B"]}
    for path, obj in ((config, data), (report, spec)):
        path.write_text(json.dumps(obj) if suffix == ".json" else yaml.safe_dump(obj), encoding="utf-8")
    initial = config.read_bytes()
    assert main(["--config", "-", "profiles", "--json"]) == 0
    assert profile in json.loads(capsys.readouterr().out)
    assert main(["check", str(report), "--config", str(config)]) == 0
    migrated = tmp_path / "new" / config.name
    assert main(["config", "migrate", str(config), "-o", str(migrated)]) == 0
    assert main(["check", str(report), "--config", str(migrated)]) == 0
    assert config.read_bytes() == initial

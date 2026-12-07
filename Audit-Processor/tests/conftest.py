import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))


import json  # noqa: E402

import pytest  # noqa: E402


@pytest.fixture(autouse=True)
def _isolated_downloads(tmp_path, monkeypatch):
    """Auto-find must never read the real Downloads folder or settings during tests."""
    folder = tmp_path / "Downloads"
    folder.mkdir()
    settings = tmp_path / "settings.json"
    settings.write_text(json.dumps({"folder": str(folder)}), encoding="utf-8")
    monkeypatch.setenv("AUDIT_PREPPER_SETTINGS", str(settings))
    return folder

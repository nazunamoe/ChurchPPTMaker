"""실제 앱 창으로 하는 UI 시험 (ui_scenarios.py 를 임시 복사본에서 따로 실행). Linux 는 Xvfb 가 필요:
`xvfb-run -a python -m pytest`. 화면·tkinter·customtkinter 가 없으면 건너뜀."""
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent


def _ui_available() -> bool:
    if sys.platform != "win32" and not os.environ.get("DISPLAY"):
        return False
    try:
        import customtkinter  # noqa: F401
        import tkinter  # noqa: F401
    except ImportError:
        return False
    return True


@pytest.mark.skipif(not _ui_available(), reason="화면(DISPLAY)·tkinter·customtkinter 필요")
def test_ui_scenarios(tmp_path):
    app = tmp_path / "app"
    app.mkdir()
    for f in ROOT.glob("*.py"):
        shutil.copy2(f, app)
    shutil.copytree(ROOT / "assets", app / "assets")
    r = subprocess.run([sys.executable, str(Path(__file__).with_name("ui_scenarios.py")), str(app)],
                       capture_output=True, text=True, encoding="utf-8", timeout=300)
    out = (r.stdout + r.stderr)[-4000:]
    assert r.returncode == 0, out
    assert r.stdout.strip().splitlines()[-1].startswith("OK"), out

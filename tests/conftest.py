import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent))
if sys.platform != "win32":
    import win_stubs  # noqa: F401  — 프로젝트 모듈보다 먼저

"""Windows 전용 모듈(pywin32·ctypes.windll·winreg)을 가짜로 바꿔 Linux 에서 엔진·UI 를 시험하기 위한 스텁.
Windows 가 아닐 때만 conftest.py / ui_scenarios.py 가 프로젝트 모듈보다 먼저 import 한다.
win32com.client.GetActiveObject / Dispatch 는 기본으로 실패(PowerPoint 없음) — 테스트가 가짜 앱으로 바꿔 끼운다."""
import ctypes, sys, types
class ComError(Exception): excepinfo = None
pywintypes = types.ModuleType("pywintypes"); pywintypes.com_error = ComError; pywintypes.error = OSError
pythoncom = types.ModuleType("pythoncom")
pythoncom.CoInitialize = pythoncom.CoUninitialize = pythoncom.PumpWaitingMessages = lambda *a: None
win32com = types.ModuleType("win32com"); client = types.ModuleType("win32com.client"); win32com.client = client
def _noapp(*a): raise ComError()
client.GetActiveObject = client.Dispatch = _noapp
win32con = types.ModuleType("win32con")
for k in ("GWL_EXSTYLE", "WS_EX_LAYERED", "LWA_ALPHA"): setattr(win32con, k, 0)
win32gui = types.ModuleType("win32gui"); win32process = types.ModuleType("win32process")
win32process.EnumProcesses = lambda: []
win32process.GetWindowThreadProcessId = lambda h: (1, 1234)
for n, m in dict(pywintypes=pywintypes, pythoncom=pythoncom, win32com=win32com, **{"win32com.client": client},
                 win32con=win32con, win32gui=win32gui, win32process=win32process).items():
    sys.modules.setdefault(n, m)
class _Fn:
    def __init__(s): s.argtypes = None; s.restype = None
    def __call__(s, *a, **k): raise OSError("stub")
class _Lib:
    def __getattr__(s, n):
        f = _Fn(); setattr(s, n, f); return f
ctypes.WinDLL = lambda *a, **k: _Lib()
ctypes.windll = _Lib()
ctypes.oledll = _Lib()
if not hasattr(ctypes, "WINFUNCTYPE"):
    ctypes.WINFUNCTYPE = ctypes.CFUNCTYPE
ctypes.get_last_error = lambda: 0
winreg = types.ModuleType("winreg")
winreg.HKEY_CURRENT_USER = winreg.HKEY_LOCAL_MACHINE = 0
def _nokey(*a, **k): raise OSError("stub")
winreg.OpenKey = winreg.QueryValue = winreg.QueryValueEx = _nokey
sys.modules.setdefault("winreg", winreg)

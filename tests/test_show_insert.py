"""쇼에 긴급 추가 — 엔진·빌더 흐름 (가짜 PowerPoint, CLAUDE.md §7 쇼에 끼워 넣기)."""
from pathlib import Path

import pytest
import win32com.client

import fake_ppt as F
import ppt_engine as pe
import worship_builder as wb
from models import KIND_HYMN, ServiceItem


@pytest.fixture
def use_app(monkeypatch):
    def _use(app):
        if app is None:
            def fail(name): raise F.ComError("없음")
            monkeypatch.setattr(win32com.client, "GetActiveObject", fail)
        else:
            monkeypatch.setattr(win32com.client, "GetActiveObject", lambda name: app)
        def no_dispatch(name): raise AssertionError("쇼에 끼워 넣기는 PowerPoint 를 새로 켜면 안 됨")
        monkeypatch.setattr(win32com.client, "Dispatch", no_dispatch)
        return app
    return _use


def run(app, job, repl=None, goto=False):
    logs = []
    with pe.PptEngine(logs.append, "{{내용}}", "내용", attach_only=True) as eng:
        r = eng.insert_into_show(job, repl, goto=goto)
    return r, logs


def first_texts(pres):
    return [s.texts()[0] for s in pres.slides]


def test_insert_after_current_slide(use_app):
    show = F.Pres("예배.pptx", [[f"슬라이드{i}"] for i in range(1, 6)])
    ssw = F.SSW(show, 3)
    app = use_app(F.App([ssw], {"찬송.pptx": [["찬송 {{내용1}} {{날짜}}"], ["2절"]]}))
    r, _ = run(app, pe.MergeJob(Path("찬송.pptx"), "찬송 29장", ["29장"]), {"{{날짜}}": "2026-12-20"})
    assert first_texts(show) == ["슬라이드1", "슬라이드2", "슬라이드3", "찬송 29장 2026-12-20", "2절", "슬라이드4", "슬라이드5"]
    assert (r.after, r.count, r.presentation, r.full_name) == (3, 2, "예배.pptx", show.FullName)
    assert r.slide_ids == (show.slides[3].SlideID, show.slides[4].SlideID)
    assert app.opened[0].closed and ssw.activated and not show.closed
    assert ssw.View.idx == 3  # goto 가 아니면 지금 슬라이드 그대로


def test_insert_at_end_and_show_end_screen(use_app):
    show = F.Pres("a.pptx", [["1"], ["2"]])
    run(use_app(F.App([F.SSW(show, 2)], {"x.pptx": [["X"]]})), pe.MergeJob(Path("x.pptx"), "x"))
    assert first_texts(show) == ["1", "2", "X"]
    show = F.Pres("a.pptx", [["1"], ["2"], ["3"]])
    run(use_app(F.App([F.SSW(show, 3, state=5)], {"x.pptx": [["X"]]})), pe.MergeJob(Path("x.pptx"), "x"))
    assert first_texts(show) == ["1", "2", "3", "X"]


def test_empty_token_removed(use_app):
    show = F.Pres("a.pptx", [["1"]])
    run(use_app(F.App([F.SSW(show, 1)], {"x.pptx": [["{{내용1}}/{{내용2}}"]]})), pe.MergeJob(Path("x.pptx"), "x", ["값"]))
    assert show.slides[1].texts()[0] == "값/"


def test_no_show_or_no_powerpoint(use_app):
    with pytest.raises(pe.PptEngineError, match="진행 중인 슬라이드 쇼가 없습니다"):
        run(use_app(F.App([], {})), pe.MergeJob(Path("x.pptx"), "x"))
    with pytest.raises(pe.PptEngineError, match="켜져 있지 않음"):
        run(use_app(None), pe.MergeJob(Path("x.pptx"), "x"))


def test_range_show_warning(use_app):
    show = F.Pres("a.pptx", [["1"]]); show.SlideShowSettings.RangeType = 2
    _, logs = run(use_app(F.App([F.SSW(show, 1)], {"x.pptx": [["X"]]})), pe.MergeJob(Path("x.pptx"), "x"))
    assert any("일부 슬라이드만" in l for l in logs)


def test_two_shows_uses_active(use_app):
    a, b = F.Pres("a.pptx", [["a1"]]), F.Pres("b.pptx", [["b1"]])
    run(use_app(F.App([F.SSW(a, 1), F.SSW(b, 1)], {"x.pptx": [["X"]]}, active=b)), pe.MergeJob(Path("x.pptx"), "x"))
    assert len(b.slides) == 2 and len(a.slides) == 1


def test_hwnd_as_method_and_unreadable(use_app):
    # 실측 버그 2026-12-20: HWND 가 숫자 대신 메서드로 와서 int() TypeError → '쇼에 추가 실패'
    show = F.Pres("a.pptx", [["1"], ["2"]]); ssw = F.SSW(show, 1); ssw.HWND = lambda: 77
    run(use_app(F.App([ssw], {"x.pptx": [["X"]]})), pe.MergeJob(Path("x.pptx"), "x"))
    assert first_texts(show) == ["1", "X", "2"] and ssw.activated

    class BadHwnd(F.SSW):
        HWND = property(lambda self: object())
    show = F.Pres("a.pptx", [["1"]])
    r, _ = run(use_app(F.App([BadHwnd(show, 1)], {"x.pptx": [["X"]]})), pe.MergeJob(Path("x.pptx"), "x"))
    assert len(show.slides) == 2 and r.count == 1


def test_goto_inserted_slide(use_app):
    show = F.Pres("a.pptx", [["1"], ["2"], ["3"]]); ssw = F.SSW(show, 2)
    run(use_app(F.App([ssw], {"x.pptx": [["X"], ["Y"]]})), pe.MergeJob(Path("x.pptx"), "x"), goto=True)
    assert ssw.View.idx == 3 and ssw.View.Slide.texts()[0] == "X"


def test_remove_inserted_by_slide_id(use_app):
    show = F.Pres("a.pptx", [["1"], ["2"], ["3"]]); ssw = F.SSW(show, 1)
    app = use_app(F.App([ssw], {"x.pptx": [["X"], ["Y"]], "z.pptx": [["Z"]]}))
    r, _ = run(app, pe.MergeJob(Path("x.pptx"), "x"))
    ssw.View.idx = 1
    run(app, pe.MergeJob(Path("z.pptx"), "z"))  # 그 앞에 또 넣어 번호가 밀려도
    assert first_texts(show) == ["1", "Z", "X", "Y", "2", "3"]
    with pe.PptEngine(None, attach_only=True) as eng:
        assert eng.remove_from_show(r.full_name, r.slide_ids) == 2
    assert first_texts(show) == ["1", "Z", "2", "3"]  # 같은 슬라이드(X·Y)만 빠짐
    with pe.PptEngine(None, attach_only=True) as eng:
        assert eng.remove_from_show(r.full_name, r.slide_ids) == 0  # 이미 빠진 것은 건너뜀


def test_remove_when_presentation_closed(use_app):
    show = F.Pres("a.pptx", [["1"]])
    app = use_app(F.App([F.SSW(show, 1)], {"x.pptx": [["X"]]}))
    r, _ = run(app, pe.MergeJob(Path("x.pptx"), "x"))
    app.shows.clear()
    with pytest.raises(pe.PptEngineError, match="더 이상 열려 있지 않습니다"):
        with pe.PptEngine(None, attach_only=True) as eng:
            eng.remove_from_show(r.full_name, r.slide_ids)


class _Cfg:
    def __init__(self, d): self.d = d
    def get(self, *k, default=None):
        sec = {"ppt": {"text_placeholder": "{{내용}}", "text_shape_name": "내용", "fill_defaults": ["", "", ""]}}.get(k[0], {})
        return sec if len(k) == 1 else sec.get(k[1], default)
    def resolve_path(self, key): return self.d


def test_builder_insert_and_remove(use_app, tmp_path):
    (tmp_path / "029장 예수 사랑하심은.pptx").write_bytes(b"PK")
    show = F.Pres("예배.pptx", [["1"], ["2"]]); ssw = F.SSW(show, 1)
    use_app(F.App([ssw], {"029장 예수 사랑하심은.pptx": [["찬송 {{요일}}요일"]]}))
    prog = []
    b = wb.WorshipBuilder(_Cfg(tmp_path), lambda m: None, lambda v, m: prog.append(m))
    r = b.insert_into_show(ServiceItem(KIND_HYMN, "찬송", "29장"), "2026-12-20", "사랑교회", "주일오전예배", goto=True)
    assert first_texts(show) == ["1", "찬송 일요일", "2"] and prog[-1] == "완료" and ssw.View.idx == 2
    assert b.remove_from_show(r) == 1 and first_texts(show) == ["1", "2"]
    with pytest.raises(wb.BuildError, match="찾지 못함"):
        b.insert_into_show(ServiceItem(KIND_HYMN, "찬송", "999장"), "2026-12-20", "a", "b")

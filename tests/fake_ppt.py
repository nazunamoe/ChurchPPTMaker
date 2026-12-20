"""PowerPoint COM 개체를 흉내 낸 아주 작은 모형 — 쇼에 끼워 넣기·빼기 흐름(위치·텍스트·SlideID)을 PowerPoint 없이 시험.
실제 PowerPoint 동작(렌더링·서식)은 확인하지 못한다 → 실제 PC 에서 따로 확인할 것 (CLAUDE.md §7)."""
import itertools
import types
from pathlib import Path

from pywintypes import com_error as ComError  # 엔진이 잡는 것과 같은 예외 (Linux 에서는 win_stubs 의 것)


CLIP: list = []
_ids = itertools.count(256)


class Coll:
    def __init__(s, items): s.items = items
    Count = property(lambda s: len(s.items))
    def __call__(s, i): return s.items[i - 1]


class TR:
    def __init__(s, t): s.Text = t
    def Replace(s, find, repl, after=0):
        i = s.Text.lower().find(find.lower(), after)
        if i < 0:
            return None
        s.Text = s.Text[:i] + repl + s.Text[i + len(find):]
        return types.SimpleNamespace(Start=i + 1, Length=len(repl))


class Shape:
    Type = 1; HasTable = False; HasTextFrame = True; Visible = -1
    def __init__(s, name, text):
        s.Name = name
        s.TextFrame = types.SimpleNamespace(HasText=bool(text), TextRange=TR(text))


class Slide:
    DisplayMasterShapes = -1
    def __init__(s, texts, pres=None, bg=None):
        s.shapes = [Shape(f"s{i}", t) for i, t in enumerate(texts)]; s.Parent = pres
        s.SlideID = next(_ids)
        s.FollowMasterBackground = bg is None
        s.Background = types.SimpleNamespace(Fill=types.SimpleNamespace(Type=bg or 1))
        s.exported = 0
        s.Design = types.SimpleNamespace(Name="D", SlideMaster=types.SimpleNamespace(CustomLayouts=Coll([])))
        s.CustomLayout = types.SimpleNamespace(Name="L")
    Shapes = property(lambda s: Coll(s.shapes))
    SlideIndex = property(lambda s: s.Parent.slides.index(s) + 1)
    def texts(s): return [x.TextFrame.TextRange.Text for x in s.shapes]
    def Delete(s): s.Parent.slides.remove(s)
    def Export(s, *a): s.exported += 1


class Range:
    def __init__(s, slides): s.slides = slides
    def Copy(s): CLIP[:] = [[x.TextFrame.TextRange.Text for x in sl.shapes] for sl in s.slides]
    Count = property(lambda s: len(s.slides))
    def __call__(s, i): return s.slides[i - 1]


class Slides:
    def __init__(s, pres): s.p = pres
    Count = property(lambda s: len(s.p.slides))
    def __call__(s, i): return s.p.slides[i - 1]
    def Range(s): return Range(s.p.slides)
    def Paste(s, index):
        new = [Slide(t, s.p) for t in CLIP]
        s.p.slides[index - 1:index - 1] = new
        return Range(new)
    def FindBySlideID(s, sid):
        for sl in s.p.slides:
            if sl.SlideID == sid:
                return sl
        raise ComError("없음")


class Pres:
    def __init__(s, name, slides_texts):
        s.Name = name; s.FullName = "C:\\" + name; s.closed = False
        s.slides = [Slide(t, s) for t in slides_texts]
        s.PageSetup = types.SimpleNamespace(SlideWidth=960, SlideHeight=540)
        s.SlideShowSettings = types.SimpleNamespace(RangeType=1)
    Slides = property(lambda s: Slides(s))
    def Close(s): s.closed = True


class View:
    def __init__(s, pres, idx, state=1): s.p, s.idx, s.State = pres, idx, state
    Slide = property(lambda s: s.p.slides[s.idx - 1])
    LastSlideViewed = property(lambda s: s.p.slides[s.idx - 1])
    def GotoSlide(s, i): s.idx = i


class SSW:
    HWND = 99
    def __init__(s, pres, idx, state=1): s.Presentation = pres; s.View = View(pres, idx, state); s.activated = False
    def Activate(s): s.activated = True


class App:
    DisplayAlerts = 2; AutomationSecurity = 1
    def __init__(s, shows, files, active=None):
        s.shows = shows; s.files = files; s.opened = []; s._active = active
        s.extra = []  # 쇼가 아닌 열린 문서
    SlideShowWindows = property(lambda s: Coll(s.shows))
    @property
    def ActivePresentation(s):
        return s._active or (s.shows[0].Presentation if s.shows else None)
    @property
    def Presentations(s):
        app = s
        class P(Coll):
            def Open(self, path, *a):
                p = Pres(Path(path).name, app.files[Path(path).name]); app.opened.append(p); return p
        return P([sh.Presentation for sh in s.shows] + s.extra)

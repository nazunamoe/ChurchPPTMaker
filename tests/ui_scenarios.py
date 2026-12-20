"""실제 앱 창(App)을 띄워 순서 목록·드래그·긴급 추가 메뉴를 시험한다. test_ui.py 가 임시 폴더에 복사한 앱으로 따로 실행
(설정 파일 경로가 import 때 정해져서 — config_manager.app_dir). 인자: 앱 폴더. Linux 는 DISPLAY(Xvfb) 필요.
성공하면 마지막 줄에 'OK n', 실패하면 예외로 끝남."""
import json
import os
import sys
import types

APP = sys.argv[1]
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
if sys.platform != "win32":
    import win_stubs  # noqa: F401
sys.path.insert(0, APP)
os.chdir(APP)

# 실제와 비슷한 자료: 찬송가 645곡, CCM 300곡(하위 폴더), 템플릿·기도, 순서 15개 프리셋
for d in ("templates", "hymns", "ccm", "prayers", "output"):
    os.makedirs(d, exist_ok=True)
for i in range(1, 646):
    open(f"hymns/{i:03d}장.pptx", "wb").close()
for i in range(300):
    os.makedirs(f"ccm/폴더{i % 10}", exist_ok=True)
    open(f"ccm/폴더{i % 10}/곡 제목 {i}.pptx", "wb").close()
for n in ["예배로 부름", "축도", "광고", "봉헌"]:
    open(f"templates/{n}.pptx", "wb").close()
for n in ("합심기도", "대표기도"):
    open(f"prayers/{n}.pptx", "wb").close()
items = ([{"kind": "custom", "label": "예배로 부름", "value": "인도자", "options": {}},
          {"kind": "prayer", "label": "대표기도", "value": "홍길동 장로", "options": {}}]
         + [{"kind": "hymn", "label": "찬송", "value": f"{n}장", "options": {}} for n in (8, 29, 94, 288, 305)]
         + [{"kind": "ccm", "label": "CCM", "value": f"폴더{i}/곡 제목 {i}.pptx", "options": {}} for i in range(4)]
         + [{"kind": "sermon", "label": "설교", "value": "아주 긴 설교 제목이 들어가는 경우를 시험합니다",
             "options": {"preacher": "김목사"}},
            {"kind": "custom", "label": "광고", "value": "", "options": {}},
            {"kind": "custom", "label": "봉헌", "value": "", "options": {}},
            {"kind": "custom", "label": "축도", "value": "", "options": {}}])
json.dump({"setup_done": True, "church_name": "사랑교회"}, open("config.json", "w", encoding="utf-8"), ensure_ascii=False)
json.dump({"presets": [{"name": "주일오전예배", "items": items}]}, open("presets.json", "w", encoding="utf-8"),
          ensure_ascii=False)

import customtkinter as ctk  # noqa: E402

import main  # noqa: E402
from models import ServiceItem  # noqa: E402

if sys.platform != "win32":
    main.ctk.CTk.iconbitmap = lambda *a, **k: None  # Linux Tk 는 -default 를 모름
app = main.App()
while not app._revealed:
    app.update()
app._apply_preset("주일오전예배")
app.update()

n_ok = 0


def check(cond, msg):
    global n_ok
    if not cond:
        raise AssertionError(msg)
    n_ok += 1


# ---- 순서 행 다시 쓰기 (CLAUDE.md §11 창 크기 조절 렉 4)
def consistent(tag):
    slaves = [w for w in app.scroll.pack_slaves() if w is not app.indicator and w is not app._empty_label]
    check(slaves == app.row_widgets, f"{tag}: pack 순서")
    for i, p in enumerate(app._row_parts):
        check(p["item"] is app.items[i], f"{tag}: 항목 {i}")
        check(p["texts"] == (app.items[i].label, app.items[i].display_value), f"{tag}: 글자 {i}")
    check(len(app._row_cache) == len(app.items), f"{tag}: 캐시 크기")


def click(part, sym):
    lbl = next(l for l in part["tool_labels"] if l.cget("text") == sym)
    lbl.event_generate("<ButtonRelease-1>")
    app.update()


consistent("프리셋")
x = app._row_parts[2]["item"]
click(app._row_parts[2], "▼"); check(app.items[3] is x, "▼ 2→3"); consistent("▼")
click(app._row_cache[id(x)], "▼"); check(app.items[4] is x, "다시 쓴 행의 ▼ 3→4"); consistent("▼▼")
click(app._row_cache[id(x)], "▲"); check(app.items[3] is x, "▲ 4→3"); consistent("▲")
y = app.items[0]; click(app._row_parts[0], "✕")
check(all(it is not y for it in app.items), "✕ 삭제"); consistent("✕")
a, b = ServiceItem("hymn", "찬송", "29장"), ServiceItem("hymn", "찬송", "29장")
app._insert(a); app._insert(b); consistent("같은 내용 둘")
click(app._row_cache[id(b)], "✕")
check(any(it is a for it in app.items) and all(it is not b for it in app.items), "같은 내용 중 누른 것만 삭제")
app.items.clear(); app._render_list(); check(app._empty_label is not None and not app._row_cache, "빈 목록 안내")
app._apply_preset("주일오전예배"); app._render_list(rebuild=True); consistent("rebuild")
app._on_appearance_change("Dark"); app.update(); consistent("모드 변경")

# ---- 팔레트 드래그·클릭 (CLAUDE.md §4 팔레트)
calls = []
app._prompt_new = lambda kind, idx: calls.append((kind, idx))


def find_btn(text):
    stack = [app]
    while stack:
        w = stack.pop()
        if isinstance(w, ctk.CTkButton) and w.cget("text") == text:
            return w
        stack.extend(w.winfo_children())


app.scroll._parent_canvas.yview_moveto(0); app.update()  # 앞의 추가로 아래로 스크롤돼 있음
btn = find_btn("찬송"); dc = app.drag
cx, cy = btn.winfo_rootx() + btn.winfo_width() // 2, btn.winfo_rooty() + btn.winfo_height() // 2


def ev(px, py):
    return types.SimpleNamespace(x_root=px, y_root=py)


def drag(moves, release_at, payload=("new", "hymn"), source=btn, start=(cx, cy)):
    calls.clear(); ghosts = 0
    dc._press(ev(*start), payload, "찬송", source)
    for m in moves:
        dc._motion(ev(*m)); ghosts += dc._ghost is not None
    dc._release(ev(*release_at)); app.update()
    return ghosts


check(drag([(cx + 3, cy + 2), (cx + 5, cy)], (cx + 5, cy)) == 0 and calls == [("hymn", len(app.items))],
      "손 떨림은 클릭 (고스트 창 없음)")
check(drag([(cx + 20, cy + 6)], (cx + 20, cy + 6)) == 0 and calls == [("hymn", len(app.items))], "버튼 안 20px 은 클릭")
r3 = app.row_widgets[2]; tx, ty = r3.winfo_rootx() + 50, r3.winfo_rooty() + 2
check(drag([(cx, cy - 40), (tx, ty)], (tx, ty)) > 0 and calls == [("hymn", 2)], "목록 위에 놓으면 그 위치")
check(not app.indicator.winfo_ismapped(), "놓은 뒤 표시줄 숨김")
check(drag([(cx, cy - 60), (cx, cy)], (cx, cy)) > 0 and calls == [] and dc._ghost is None, "버튼으로 돌아와 놓으면 취소")
check(not app.indicator.winfo_ismapped(), "취소 뒤 표시줄 숨김")
part = app._row_parts[0]; h = part["handle"]; it0 = part["item"]
hx, hy = h.winfo_rootx() + h.winfo_width() // 2, h.winfo_rooty() + h.winfo_height() // 2
r4 = app.row_widgets[3]; dy = r4.winfo_rooty() + r4.winfo_height() - 2
dc._press(ev(hx, hy), ("move", app._index_of(it0)), "x", h)
dc._motion(ev(hx, hy + 30)); dc._motion(ev(hx, dy)); dc._release(ev(hx, dy)); app.update()
check(app._index_of(it0) == 3, "손잡이로 순서 바꾸기")

# ---- 쇼에 긴급 추가 메뉴: 바로 넘기기 체크·방금 넣은 것 빼기 (CLAUDE.md §4 쇼에 긴급 추가)
import tkinter as tk  # noqa: E402

menus = []
orig_popup = tk.Menu.tk_popup
tk.Menu.tk_popup = lambda self, *a, **k: menus.append(self)
try:
    app._open_live_menu()
    m = menus[-1]
    labels = [m.entrycget(i, "label") if m.type(i) != "separator" else "-" for i in range(m.index("end") + 1)]
    undo_i = next(i for i, l in enumerate(labels) if l.startswith("↶"))
    check(m.entrycget(undo_i, "state") == "disabled", "넣은 것이 없으면 빼기 잠김")
    goto_i = labels.index("넣은 뒤 바로 그 슬라이드로 넘기기")
    m.invoke(goto_i)
    check(app.cfg.get("ppt", "live_goto") is True, "바로 넘기기 체크가 설정에 저장")
    from ppt_engine import ShowInsertResult
    app._live_last = (ShowInsertResult("예배.pptx", 3, 2, "C:\\예배.pptx", (300, 301)), "찬송 29장")
    app._open_live_menu()
    m = menus[-1]
    labels = [m.entrycget(i, "label") if m.type(i) != "separator" else "-" for i in range(m.index("end") + 1)]
    undo_i = next(i for i, l in enumerate(labels) if l.startswith("↶"))
    check("찬송 29장 (2장)" in labels[undo_i] and m.entrycget(undo_i, "state") == "normal", "빼기에 방금 넣은 항목 표시")
    check(bool(app._live_goto_var.get()), "다시 열어도 바로 넘기기 체크 유지")
finally:
    tk.Menu.tk_popup = orig_popup

app.destroy()
print(f"OK {n_ok}")

"""교독문 항목: 번호 정리·검증·폴더에서 찾기·텍스트 파일 왕복·빌더 해석."""
import worship_builder as wb
from models import (KIND_HYMN, KIND_READING, ServiceItem, export_to_text, import_from_text, make_item,
                    normalize_reading, validate_item)


def test_normalize_and_validate():
    assert normalize_reading("12") == "12번"
    assert normalize_reading(" 012 번 ") == "12번"
    assert normalize_reading("12번") == "12번"
    assert normalize_reading("제12편") == "제12편"  # 다른 글자가 붙으면 그대로
    it = make_item(KIND_READING, "아무거나", "7")
    assert (it.label, it.value, it.fill_values) == ("교독문", "7번", ["7번"])
    assert validate_item(make_item(KIND_READING, "", " ")) == "교독문 번호를 입력해 주세요."
    assert validate_item(it) is None


def test_find_reading(tmp_path):
    sub = tmp_path / "1부"
    sub.mkdir()
    for name in ("교독문 001 시편 1편.pptx", "012번.pptx", "120.pptx", "메모.txt"):
        (sub if name.startswith("교독문") else tmp_path).joinpath(name).write_bytes(b"PK")
    assert wb.find_reading(tmp_path, "12번").name == "012번.pptx"
    assert wb.find_reading(tmp_path, "1번").name == "교독문 001 시편 1편.pptx"  # 하위 폴더, 첫 번째 숫자
    assert wb.find_reading(tmp_path, "120번").name == "120.pptx"
    assert wb.find_reading(tmp_path, "13번") is None
    assert wb.find_reading(tmp_path, "시편") is not None  # 숫자 없는 값은 이름에 포함
    # 찬송가와 단위가 섞여도 (012번 파일을 찬송 12장으로) 첫 번째 숫자 규칙으로는 찾힘 — 폴더가 따로라 문제 없음
    assert wb.find_hymn(tmp_path, "12장").name == "012번.pptx"


def test_text_round_trip():
    items = [make_item(KIND_HYMN, "찬송", "29"), make_item(KIND_READING, "교독문", "12")]
    back, _meta = import_from_text(export_to_text(items))
    assert [(i.kind, i.label, i.value) for i in back] == [("hymn", "찬송", "29장"), ("reading", "교독문", "12번")]
    assert ServiceItem.from_dict(items[1].to_dict()).kind == KIND_READING


class _Cfg:
    def __init__(self, d):
        self.d = d
        self.keys = []

    def resolve_path(self, key):
        self.keys.append(key)
        return self.d


def test_builder_resolves_reading_folder(tmp_path):
    (tmp_path / "012번.pptx").write_bytes(b"PK")
    cfg = _Cfg(tmp_path)
    b = wb.WorshipBuilder(cfg, lambda m: None, lambda v, m: None)
    p, problem = b.resolve_item(ServiceItem(KIND_READING, "교독문", "12번"))
    assert p.name == "012번.pptx" and problem is None and cfg.keys == ["reading_dir"]
    p, problem = b.resolve_item(ServiceItem(KIND_READING, "교독문", "99번"))
    assert p is None and "교독문 폴더" in problem

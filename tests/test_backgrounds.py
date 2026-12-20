"""그림 배경을 파일에서 꺼내 쓰기 (ppt_engine.zip_picture_backgrounds / _capture_background) — CLAUDE.md §7 windowless."""
import zipfile
from pathlib import Path

import fake_ppt as F
import ppt_engine as pe

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')


def bg(blip_extra="", fill_extra="<a:stretch><a:fillRect/></a:stretch>", rid="rId2"):
    return (f'<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rid}">{blip_extra}</a:blip>'
            f'{fill_extra}</a:blipFill><a:effectLst/></p:bgPr></p:bg>')


def make_pptx(path: Path, slides: list[tuple[str, str | None]]):
    """slides: [(배경 XML 또는 "", 그림 파일 이름 또는 None)] — 같은 이름이면 같은 그림 파트를 가리킴."""
    with zipfile.ZipFile(path, "w") as z:
        ids = "".join(f'<p:sldId id="{256 + i}" r:id="rId{10 + i}"/>' for i in range(len(slides)))
        z.writestr("ppt/presentation.xml", f'<p:presentation {NS}><p:sldIdLst>{ids}</p:sldIdLst></p:presentation>')
        rels = "".join(f'<Relationship Id="rId{10 + i}" Type="x/slide" Target="slides/slide{i + 1}.xml"/>'
                       for i in range(len(slides)))
        z.writestr("ppt/_rels/presentation.xml.rels", f"<Relationships>{rels}</Relationships>")
        written = set()
        for i, (bgxml, img) in enumerate(slides, start=1):
            z.writestr(f"ppt/slides/slide{i}.xml", f'<p:sld {NS}><p:cSld>{bgxml}<p:spTree/></p:cSld></p:sld>')
            if img:
                z.writestr(f"ppt/slides/_rels/slide{i}.xml.rels",
                           f'<Relationships><Relationship Id="rId2" Type="x/image" Target="../media/{img}"/></Relationships>')
                if img not in written:
                    z.writestr(f"ppt/media/{img}", f"IMG:{img}".encode())
                    written.add(img)


def test_extracts_stretched_picture_backgrounds_once(tmp_path):
    src = tmp_path / "찬송.pptx"
    make_pptx(src, [(bg(), "a.png"), (bg(), "a.png"), (bg(), "b.jpg"), ("", None),
                    (bg(fill_extra="<a:tile/>"), "a.png"),               # 바둑판 → 꺼내지 않음(내보내기)
                    (bg(blip_extra='<a:alphaModFix amt="50000"/>'), "a.png"),  # 투명도 → 내보내기
                    (bg(rid="rId9"), "a.png")])                         # 깨진 참조 → 없음
    out = tmp_path / "out"; out.mkdir()
    got = pe.zip_picture_backgrounds(src, out)
    assert set(got) == {1, 2, 3}
    assert got[1] == got[2] and got[1] != got[3]  # 같은 그림은 한 번만
    assert got[1].read_bytes() == b"IMG:a.png" and got[3].suffix == ".jpg"


def test_bad_files_give_nothing(tmp_path):
    out = tmp_path / "out"; out.mkdir()
    (tmp_path / "x.pptx").write_bytes(b"not a zip")
    assert pe.zip_picture_backgrounds(tmp_path / "x.pptx", out) == {}
    assert pe.zip_picture_backgrounds(tmp_path / "missing.pptx", out) == {}
    with zipfile.ZipFile(tmp_path / "y.pptx", "w") as z:
        z.writestr("hello.txt", "x")
    assert pe.zip_picture_backgrounds(tmp_path / "y.pptx", out) == {}


def test_external_or_outside_media_target_ignored(tmp_path):
    src = tmp_path / "e.pptx"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("ppt/presentation.xml", f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>')
        z.writestr("ppt/_rels/presentation.xml.rels", '<Relationships><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>')
        z.writestr("ppt/slides/slide1.xml", f'<p:sld {NS}><p:cSld>{bg()}</p:cSld></p:sld>')
        z.writestr("ppt/slides/_rels/slide1.xml.rels",
                   '<Relationships><Relationship Id="rId2" Target="../../docProps/core.xml"/></Relationships>')
        z.writestr("docProps/core.xml", "secret")
    out = tmp_path / "out"; out.mkdir()
    assert pe.zip_picture_backgrounds(src, out) == {}


def test_capture_uses_extracted_picture_without_export(tmp_path):
    eng = pe.PptEngine(None)
    eng._tmp = tmp_path
    pic = tmp_path / "p.png"; pic.write_bytes(b"x")
    s = F.Slide(["t"], F.Pres("a.pptx", []), bg=pe.MSO_FILL_PICTURE)
    assert eng._capture_background(s, 1, pic) == ("image", pic) and s.exported == 0
    s2 = F.Slide(["t"], F.Pres("a.pptx", []), bg=7)  # 그라데이션 등 → 예전처럼 내보내기
    assert eng._capture_background(s2, 2, pic)[0] == "image" and s2.exported == 1
    s3 = F.Slide(["t"], F.Pres("a.pptx", []))  # 마스터 배경
    assert eng._capture_background(s3, 3, pic) is None

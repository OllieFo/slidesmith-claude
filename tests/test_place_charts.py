"""Tests for place_charts.py. Run: python -m pytest tests (python-pptx and Pillow installed)."""
import base64
import http.server
import importlib.util
import json
import os
import re
import shutil
import struct
import subprocess
import threading
import zipfile
import zlib

import pytest
from lxml import etree
from pptx import Presentation
from pptx.util import Emu

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.join(HERE, "..", "skills", "slidesmith-charts", "scripts", "place_charts.py")
spec = importlib.util.spec_from_file_location("place_charts", SCRIPT)
pc = importlib.util.module_from_spec(spec)
spec.loader.exec_module(pc)

NS = {"p": pc.NS_P, "a": pc.NS_A, "r": pc.NS_R}
TAG_A = "slidesmith-chart-0b8f1c2e-1111-4222-8333-444455556666"
TAG_B = "slidesmith-chart-9a8f1c2e-aaaa-4bbb-8ccc-ddddeeeeffff"


def png(width=8, height=6, colour=(30, 60, 90)):
    raw = b"".join(b"\x00" + bytes(colour) * width for _ in range(height))

    def chunk(kind, data):
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)

    return (pc.PNG_MAGIC + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def envelope(size):
    return "ss6." + base64.urlsafe_b64encode(os.urandom(size * 3 // 4)).decode().rstrip("=")[:size - 4]


def make_deck(path, size=(12192000, 6858000)):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(size[0]), Emu(size[1])
    layout = prs.slide_layouts[6]
    s1, s2 = prs.slides.add_slide(layout), prs.slides.add_slide(layout)
    s1.shapes.add_textbox(Emu(100000), Emu(100000), Emu(2000000), Emu(500000)).name = "Title"
    box_a = s1.shapes.add_shape(1, Emu(500000), Emu(900000), Emu(5000000), Emu(3000000))
    box_a.name = "slidesmith:revenue"
    s1.shapes.add_textbox(Emu(6000000), Emu(100000), Emu(2000000), Emu(500000)).name = "After"
    box_b = s2.shapes.add_shape(1, Emu(700000), Emu(800000), Emu(4000000), Emu(2500000))
    box_b.name = "slidesmith:mix"
    prs.save(path)


def make_bundle(directory, desc_sizes=(3000, 200000)):
    os.makedirs(directory, exist_ok=True)
    descs = [envelope(s) for s in desc_sizes]
    charts = [
        {"ref": "revenue", "ok": True, "tag": TAG_A, "pictures": [
            {"n": 0, "kind": "plot", "tag": TAG_A, "xEmu": 500000, "yEmu": 900000, "widthEmu": 4000000,
             "heightEmu": 3000000, "description": descs[0]},
            {"n": 1, "kind": "legend", "tag": TAG_A + ":legend", "xEmu": 4600000, "yEmu": 900000,
             "widthEmu": 900000, "heightEmu": 1500000}]},
        {"ref": "mix", "ok": True, "tag": TAG_B, "pictures": [
            {"n": 2, "kind": "plot", "tag": TAG_B, "xEmu": 700000, "yEmu": 800000, "widthEmu": 4000000,
             "heightEmu": 2500000, "description": descs[1]}]},
    ]
    with open(os.path.join(directory, "manifest.json"), "w") as handle:
        json.dump({"v": 1, "charts": charts}, handle)
    for n in range(3):
        with open(os.path.join(directory, "%d.png" % n), "wb") as handle:
            handle.write(png(8 + n, 6))
    return charts


def slide_xml(path, number):
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read("ppt/slides/slide%d.xml" % number))


def run(argv):
    return pc.main(argv)


@pytest.fixture
def work(tmp_path):
    deck = str(tmp_path / "deck.pptx")
    make_deck(deck)
    bundle = str(tmp_path / "bundle")
    charts = make_bundle(bundle)
    return deck, bundle, charts, tmp_path


def test_boxes_16_9(work, capsys):
    deck, _, _, _ = work
    assert run(["boxes", deck]) == 0
    out = json.loads(capsys.readouterr().out)
    assert out["slide"] == {"w": 12192000, "h": 6858000}
    assert out["boxes"] == [
        {"ref": "revenue", "slide": 1, "box": {"x": 500000, "y": 900000, "w": 5000000, "h": 3000000}},
        {"ref": "mix", "slide": 2, "box": {"x": 700000, "y": 800000, "w": 4000000, "h": 2500000}}]
    assert set(out["theme"]) == {"LIGHT1", "DARK1", "LIGHT2", "DARK2", "ACCENT1", "ACCENT2", "ACCENT3",
                                 "ACCENT4", "ACCENT5", "ACCENT6"}
    assert all(re.fullmatch(r"#[0-9a-f]{6}", v) for v in out["theme"].values())
    assert out["theme"]["LIGHT1"] == "#ffffff" and out["theme"]["DARK1"] == "#000000"  # system colours resolved
    assert out["font"] == "Calibri"


def test_boxes_4_3(tmp_path, capsys):
    deck = str(tmp_path / "d43.pptx")
    make_deck(deck, (9144000, 6858000))
    run(["boxes", deck])
    assert json.loads(capsys.readouterr().out)["slide"] == {"w": 9144000, "h": 6858000}


def test_boxes_reports_problems(tmp_path, capsys):
    deck = str(tmp_path / "d.pptx")
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    for name in ("slidesmith:a", "slidesmith:a", "slidesmith:bad ref!"):
        s.shapes.add_shape(1, Emu(1), Emu(1), Emu(10), Emu(10)).name = name
    prs.save(deck)
    run(["boxes", deck])
    out = json.loads(capsys.readouterr().out)
    assert [b["ref"] for b in out["boxes"]] == ["a"]
    assert len(out["problems"]) == 2


def test_place_writes_pictures(work, capsys):
    deck, bundle, charts, tmp = work
    out = str(tmp / "out.pptx")
    assert run(["place", deck, "--bundle", bundle, "--out", out]) == 0
    result = json.loads(capsys.readouterr().out)
    assert [(r["ref"], r["status"]) for r in result["charts"]] == [("revenue", "placed"), ("mix", "placed")]
    original = Presentation(deck)
    assert [s.name for s in original.slides[0].shapes] == ["Title", "slidesmith:revenue", "After"]  # input untouched

    prs = Presentation(out)
    s1, s2 = prs.slides
    names1 = [s.name for s in s1.shapes]
    # stacking order: the new pictures stand where the box stood, plot first, then legend
    assert names1 == ["Title", TAG_A, TAG_A + ":legend", "After"]
    assert [s.name for s in s2.shapes] == [TAG_B]
    plot, legend = list(s1.shapes)[1:3]
    assert (plot.left, plot.top, plot.width, plot.height) == (500000, 900000, 4000000, 3000000)
    assert (legend.left, legend.top, legend.width, legend.height) == (4600000, 900000, 900000, 1500000)

    root = slide_xml(out, 1)
    pics = root.findall(".//p:pic", NS)
    assert len(pics) == 2
    for pic, chart_pic in zip(pics, charts[0]["pictures"]):
        props = pic.find("p:nvPicPr/p:cNvPr", NS)
        assert props.get("name") == chart_pic["tag"]
        assert props.get("title") == chart_pic["tag"]
        assert props.get("descr") == chart_pic.get("description", "")  # byte for byte
    plot_pic, legend_pic = pics
    legend_tags = legend_pic.find("p:nvPicPr/p:nvPr/p:custDataLst/p:tags", NS)
    with zipfile.ZipFile(out) as z:
        rels = etree.fromstring(z.read("ppt/slides/_rels/slide1.xml.rels"))
        rel = [r for r in rels if r.get("Id") == legend_tags.get("{%s}id" % pc.NS_R)][0]
        legend_list = etree.fromstring(z.read("ppt/" + rel.get("Target").replace("../", "")))
        assert [(t.get("name"), t.get("val")) for t in legend_list.findall("p:tag", NS)] == [
            ("SLIDESMITH_CHART", TAG_A + ":legend")]  # a region carries its tag, never the chart
    tags_el = plot_pic.find("p:nvPicPr/p:nvPr/p:custDataLst/p:tags", NS)
    rid = tags_el.get("{%s}id" % pc.NS_R)
    with zipfile.ZipFile(out) as z:
        rels = etree.fromstring(z.read("ppt/slides/_rels/slide1.xml.rels"))
        rel = [r for r in rels if r.get("Id") == rid][0]
        assert rel.get("Type") == pc.RT_TAGS
        target = "ppt/" + rel.get("Target").replace("../", "")
        tag_list = etree.fromstring(z.read(target))
        assert [(t.get("name"), t.get("val")) for t in tag_list.findall("p:tag", NS)] == [
            ("SLIDESMITH_CHART", TAG_A), ("SLIDESMITH_DOC", charts[0]["pictures"][0]["description"])]
        content_types = z.read("[Content_Types].xml").decode()
        assert '/' + target in content_types and pc.CT_TAGS in content_types
        # the big envelope on slide 2 survives whole
        root2 = etree.fromstring(z.read("ppt/slides/slide2.xml"))
        descr2 = root2.find(".//p:pic/p:nvPicPr/p:cNvPr", NS).get("descr")
        assert descr2 == charts[1]["pictures"][0]["description"] and len(descr2) == 200000


def test_reserved_box_gone_and_files_valid(work):
    deck, bundle, _, tmp = work
    out = str(tmp / "o.pptx")
    run(["place", deck, "--bundle", bundle, "--out", out])
    prs = Presentation(out)
    assert not any(s.name.startswith("slidesmith:") for sl in prs.slides for s in sl.shapes)
    with zipfile.ZipFile(out) as z:
        assert z.testzip() is None


def test_in_place_and_idempotent(work, capsys):
    deck, bundle, charts, _ = work
    assert run(["place", deck, "--bundle", bundle]) == 0
    capsys.readouterr()
    first = [s.name for s in Presentation(deck).slides[0].shapes]
    assert run(["place", deck, "--bundle", bundle]) == 0
    result = json.loads(capsys.readouterr().out)
    assert [r["status"] for r in result["charts"]] == ["already_placed", "already_placed"]
    assert result["written"] is False
    assert [s.name for s in Presentation(deck).slides[0].shapes] == first
    assert len(slide_xml(deck, 1).findall(".//p:pic", NS)) == 2
    with zipfile.ZipFile(deck) as z:
        assert len([n for n in z.namelist() if n.startswith("ppt/tags/")]) == 3


def test_replaces_existing_tagged_pictures_when_box_returns(work):
    deck, bundle, charts, tmp = work
    run(["place", deck, "--bundle", bundle])
    prs = Presentation(deck)
    box = prs.slides[0].shapes.add_shape(1, Emu(500000), Emu(900000), Emu(5000000), Emu(3000000))
    box.name = "slidesmith:revenue"
    prs.save(deck)
    out = str(tmp / "again.pptx")
    run(["place", deck, "--bundle", bundle, "--out", out])
    names = [s.name for s in Presentation(out).slides[0].shapes]
    assert names.count(TAG_A) == 1 and names.count(TAG_A + ":legend") == 1
    with zipfile.ZipFile(out) as z:
        assert len([n for n in z.namelist() if n.startswith("ppt/tags/")]) == 3  # old tag part dropped


def test_missing_box_reports_row(work, capsys):
    deck, bundle, charts, tmp = work
    prs = Presentation(deck)
    for s in prs.slides[1].shapes:
        if s.name == "slidesmith:mix":
            s.name = "Rectangle"
    prs.save(deck)
    code = run(["place", deck, "--bundle", bundle])
    result = json.loads(capsys.readouterr().out)
    assert code == 1
    assert [r.get("error") for r in result["charts"]] == [None, "no_box"]


def test_foreign_address_refused(work, capsys):
    deck, _, _, _ = work
    before = open(deck, "rb").read()
    for address in ("https://evil.example.com/v1/agent/bundle/abc",
                    "http://api.useslidesmith.com/v1/agent/bundle/abc",
                    "https://api.useslidesmith.com.evil.com/v1/agent/bundle/abc",
                    "https://user@api.useslidesmith.com/v1/agent/bundle/abc",
                    "https://api.useslidesmith.com/other/abc",
                    "http://169.254.169.254/latest",
                    "file:///etc/passwd"):
        assert run(["place", deck, "--bundle", address]) == pc.EXIT_INPUT, address
    assert "refused" in capsys.readouterr().err
    assert open(deck, "rb").read() == before


def test_loopback_accepted():
    assert pc.check_address("http://127.0.0.1:8787/v1/agent/bundle/xyz/") == "http://127.0.0.1:8787/v1/agent/bundle/xyz"
    assert pc.check_address("http://localhost:1/x")
    assert pc.check_address("https://api.useslidesmith.com/v1/agent/bundle/abc")


class _Handler(http.server.BaseHTTPRequestHandler):
    root = None
    mode = "ok"

    def log_message(self, *a):
        pass

    def do_GET(self):
        if self.mode == "redirect":
            self.send_response(302)
            self.send_header("Location", "http://127.0.0.1:1/")
            self.end_headers()
            return
        if self.mode == "denied":
            self.send_response(403)
            self.end_headers()
            return
        name = self.path.rsplit("/", 1)[-1]
        name = "manifest.json" if not name.endswith(".png") else name
        path = os.path.join(self.root, name)
        if not os.path.exists(path):
            self.send_response(404)
            self.end_headers()
            return
        data = open(path, "rb").read()
        self.send_response(200)
        self.end_headers()
        self.wfile.write(data)


def serve(root, mode="ok"):
    handler = type("H", (_Handler,), {"root": root, "mode": mode})
    server = http.server.HTTPServer(("127.0.0.1", 0), handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server


def test_download_over_loopback(work, capsys):
    deck, bundle, _, tmp = work
    server = serve(bundle)
    try:
        out = str(tmp / "net.pptx")
        assert run(["place", deck, "--bundle", "http://127.0.0.1:%d/v1/agent/bundle/TOK" % server.server_port,
                    "--out", out]) == 0
    finally:
        server.shutdown()
    assert [s.name for s in Presentation(out).slides[1].shapes] == [TAG_B]


@pytest.mark.parametrize("mode", ["denied", "redirect"])
def test_failed_download_leaves_deck_untouched(work, capsys, mode):
    deck, bundle, _, _ = work
    before = open(deck, "rb").read()
    server = serve(bundle, mode)
    try:
        code = run(["place", deck, "--bundle", "http://127.0.0.1:%d/v1/agent/bundle/TOK" % server.server_port])
    finally:
        server.shutdown()
    assert code == pc.EXIT_NETWORK
    assert open(deck, "rb").read() == before
    assert os.listdir(os.path.dirname(deck)).count("deck.pptx") == 1
    assert not [f for f in os.listdir(os.path.dirname(deck)) if f.startswith(".slidesmith-")]


def test_unreachable_message(work, capsys):
    deck, _, _, _ = work
    before = open(deck, "rb").read()
    # nothing listens on port 9 of loopback
    code = run(["place", deck, "--bundle", "http://127.0.0.1:9/v1/agent/bundle/TOK"])
    err = capsys.readouterr().err
    assert code == pc.EXIT_NETWORK
    assert "Allowed websites" in err and "NOT placed" in err
    assert open(deck, "rb").read() == before


def test_unknown_bundle_404(work, capsys):
    deck, _, _, tmp = work
    empty = str(tmp / "empty")
    os.makedirs(empty)
    server = serve(empty)
    try:
        code = run(["place", deck, "--bundle", "http://127.0.0.1:%d/v1/agent/bundle/TOK" % server.server_port])
    finally:
        server.shutdown()
    assert code == pc.EXIT_NETWORK and "expired" in capsys.readouterr().err


def test_bad_picture_leaves_deck_untouched(work):
    deck, bundle, _, _ = work
    before = open(deck, "rb").read()
    with open(os.path.join(bundle, "1.png"), "wb") as handle:
        handle.write(b"not a png")
    assert run(["place", deck, "--bundle", bundle]) == pc.EXIT_INPUT
    assert open(deck, "rb").read() == before


def test_picture_cap(work, monkeypatch):
    deck, bundle, _, _ = work
    monkeypatch.setattr(pc, "MAX_PICTURES", 2)
    assert run(["place", deck, "--bundle", bundle]) == pc.EXIT_INPUT


def test_refused_chart_row(work, capsys):
    deck, bundle, charts, _ = work
    manifest = json.load(open(os.path.join(bundle, "manifest.json")))
    manifest["charts"][1] = {"ref": "mix", "ok": False, "error": "invalid_chart", "message": "bad table"}
    json.dump(manifest, open(os.path.join(bundle, "manifest.json"), "w"))
    assert run(["place", deck, "--bundle", bundle]) == 1
    rows = json.loads(capsys.readouterr().out)["charts"]
    assert rows[0]["ok"] and rows[1]["error"] == "invalid_chart"
    assert [s.name for s in Presentation(deck).slides[1].shapes] == ["slidesmith:mix"]


# ---- pending: charts asked for and not drawn (no connector, no download) ----------------

ASKED = [
    {"ref": "revenue", "type": "bar", "legend": True, "box": {"x": 500000, "y": 900000, "w": 5000000, "h": 3000000},
     "table": [["", "2024", "2025"], ["Nord", 12, 15.5], ["Süd", 8, 9]], "format": {"prefix": "€"}},
    {"ref": "mix", "type": "pie", "box": {"x": 700000, "y": 800000, "w": 4000000, "h": 2500000},
     "table": [["", "Share"], ["A", 60], ["B", 40]], "labels": {"values": True}},
]
UUID_TAG = re.compile(r"^slidesmith-chart-[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$")


def asked_file(tmp, body=None):
    path = str(tmp / "charts.json")
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(ASKED if body is None else body, handle, ensure_ascii=False)
    return path


def decode_png(data):
    """(width, height, colour type, the palette indices row by row) of a palette PNG."""
    assert data.startswith(pc.PNG_MAGIC)
    at, chunks = 8, {}
    while at < len(data):
        length = struct.unpack(">I", data[at:at + 4])[0]
        kind = data[at + 4:at + 8]
        body = data[at + 8:at + 8 + length]
        assert struct.unpack(">I", data[at + 8 + length:at + 12 + length])[0] == zlib.crc32(kind + body) & 0xFFFFFFFF
        chunks[kind] = chunks.get(kind, b"") + body
        at += 12 + length
    width, height, depth, colour = struct.unpack(">IIBB", chunks[b"IHDR"][:10])
    lines = zlib.decompress(chunks[b"IDAT"])
    assert depth == 8 and len(lines) == (width + 1) * height
    return width, height, colour, [lines[y * (width + 1) + 1:(y + 1) * (width + 1)] for y in range(height)]


def test_standin_png_is_the_box_shape():
    width, height, colour, rows = decode_png(pc.standin_png(6096000, 3429000))
    assert (width, height, colour) == (640, 360, 3)
    assert rows[180][365] > 1 and rows[20][20] == 0 and rows[0][0] == 1  # the glyph, the panel, the dashed edge
    assert decode_png(pc.standin_png(952500, 476250))[:2] == (100, 50)
    from PIL import Image
    assert Image.open(__import__("io").BytesIO(pc.standin_png(3000000, 3000000))).size == (315, 315)


def test_request_text_is_the_chart_without_ref_box_and_plot():
    text = pc.request_text(ASKED[0], "comma")
    assert text.startswith("ssr.") and "\n" not in text and "Süd" in text
    body = json.loads(text[4:])
    assert body == {"v": 1, "numbers": "comma", "chart": {k: v for k, v in ASKED[0].items() if k not in ("ref", "box")}}
    assert "numbers" not in json.loads(pc.request_text(ASKED[1])[4:])


def test_pending_writes_standins_into_the_deck(work, capsys):
    deck, _, _, tmp = work
    out = str(tmp / "out.pptx")
    assert run(["pending", deck, "--charts", asked_file(tmp), "--out", out]) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["pending"] is True and result["written"] is True
    assert [(r["ref"], r["status"], r["slide"]) for r in result["charts"]] == [("revenue", "pending", 1), ("mix", "pending", 2)]
    tags = [r["tag"] for r in result["charts"]]
    assert all(UUID_TAG.match(t) for t in tags) and tags[0] != tags[1]
    assert [s.name for s in Presentation(deck).slides[0].shapes] == ["Title", "slidesmith:revenue", "After"]  # input untouched

    prs = Presentation(out)
    s1, s2 = prs.slides
    assert [s.name for s in s1.shapes] == ["Title", tags[0], "After"]  # where the box stood, the box gone
    bar, pie = list(s1.shapes)[1], list(s2.shapes)[0]
    assert (bar.left, bar.top, bar.width, bar.height) == (500000, 900000, 5000000, 3000000)
    # a pie stands in the largest square centred in its box
    assert (pie.left, pie.top, pie.width, pie.height) == (700000 + 750000, 800000, 2500000, 2500000)
    assert decode_png(bar.image.blob)[:2] == (525, 315)

    root = slide_xml(out, 1)
    pic = root.find(".//p:pic", NS)
    props = pic.find("p:nvPicPr/p:cNvPr", NS)
    text = props.get("descr")
    assert props.get("name") == tags[0] and props.get("title") == tags[0]
    assert text == pc.request_text(ASKED[0]) and "plot" not in json.loads(text[4:])
    rid = pic.find("p:nvPicPr/p:nvPr/p:custDataLst/p:tags", NS).get("{%s}id" % pc.NS_R)
    with zipfile.ZipFile(out) as z:
        assert z.testzip() is None
        rels = etree.fromstring(z.read("ppt/slides/_rels/slide1.xml.rels"))
        rel = [r for r in rels if r.get("Id") == rid][0]
        tag_list = etree.fromstring(z.read("ppt/" + rel.get("Target").replace("../", "")))
        assert [(t.get("name"), t.get("val")) for t in tag_list.findall("p:tag", NS)] == [
            ("SLIDESMITH_CHART", tags[0]), ("SLIDESMITH_DOC", text)]


def test_pending_missing_box_reports_row_and_keeps_the_others(work, capsys):
    deck, _, _, tmp = work
    body = {"numbers": "comma", "charts": [ASKED[0], dict(ASKED[1], ref="elsewhere")]}
    assert run(["pending", deck, "--charts", asked_file(tmp, body)]) == pc.EXIT_PARTIAL
    result = json.loads(capsys.readouterr().out)
    assert [(r["ref"], r["ok"]) for r in result["charts"]] == [("revenue", True), ("elsewhere", False)]
    assert "slidesmith:elsewhere" in result["charts"][1]["message"]
    s1, s2 = Presentation(deck).slides
    assert [s.name for s in s2.shapes] == ["slidesmith:mix"]
    descr = slide_xml(deck, 1).find(".//p:pic/p:nvPicPr/p:cNvPr", NS).get("descr")
    assert json.loads(descr[4:])["numbers"] == "comma"
    # a second run finds no box for the chart already written and writes nothing twice
    assert run(["pending", deck, "--charts", asked_file(tmp, [ASKED[0]])]) == pc.EXIT_PARTIAL
    assert len(slide_xml(deck, 1).findall(".//p:pic", NS)) == 1


def test_pending_without_a_deck_answers_what_to_put_in_google_slides(tmp_path, capsys):
    assert run(["pending", "--charts", asked_file(tmp_path)]) == 0
    result = json.loads(capsys.readouterr().out)
    bar, pie = [row["pictures"][0] for row in result["charts"]]
    assert UUID_TAG.match(bar["tag"]) and bar["tag"] == result["charts"][0]["tag"]
    assert (bar["xEmu"], bar["yEmu"], bar["widthEmu"], bar["heightEmu"]) == (500000, 900000, 5000000, 3000000)
    assert bar["url"] == "https://api.useslidesmith.com/v1/agent/standin/5000000x3000000.png"
    assert bar["altText"] == pc.request_text(ASKED[0])
    assert (pie["xEmu"], pie["widthEmu"], pie["heightEmu"]) == (1450000, 2500000, 2500000)
    assert pie["url"].endswith("/2500000x2500000.png")


@pytest.mark.parametrize("body, said", [
    ([], "1 to 32 charts"),
    ([{"ref": "a b", "type": "bar"}], "ref must be"),
    ([{"ref": "a", "type": "bar"}, {"ref": "a", "type": "pie"}], "more than one chart"),
    ([{"ref": "a", "type": "donut"}], "type must be one of"),
    ([{"ref": "a", "type": "bar", "title": "Revenue"}], "title is not an option"),
    ([{"ref": "a", "type": "bar", "table": [["", "A"]]}], "header row and at least one more row"),
    ({"numbers": "dot", "charts": [{"ref": "a", "type": "bar"}]}, "point"),
    ([{"ref": "a", "type": "bar"}], "needs its box"),
    ([{"ref": "a", "type": "bar", "box": {"x": 0, "y": 0, "w": 9000000, "h": 1000}}], "too small"),
])
def test_pending_refuses_what_it_can_check(tmp_path, capsys, body, said):
    assert run(["pending", "--charts", asked_file(tmp_path, body)]) == pc.EXIT_INPUT
    assert said in capsys.readouterr().err


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice is not installed")
def test_libreoffice_opens_result(work):
    deck, bundle, _, tmp = work
    out = str(tmp / "lo.pptx")
    run(["place", deck, "--bundle", bundle, "--out", out])
    pdf_dir = str(tmp / "pdf")
    subprocess.run(["soffice", "--headless", "-env:UserInstallation=file://" + str(tmp / "profile"),
                    "--convert-to", "pdf", "--outdir", pdf_dir, out], check=True, capture_output=True, timeout=240)
    pdf = os.path.join(pdf_dir, "lo.pdf")
    assert os.path.getsize(pdf) > 1000
    assert open(pdf, "rb").read().count(b"/Type /Page\n") + open(pdf, "rb").read().count(b"/Type/Page") >= 1

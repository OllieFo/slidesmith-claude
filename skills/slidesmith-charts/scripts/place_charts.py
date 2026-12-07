#!/usr/bin/env python3
"""Write SlideSmith chart pictures into a PowerPoint (.pptx) file.

Three commands:

  boxes DECK.pptx
      Print JSON with the slide size, the theme colours, the body font and every
      reserved box (a shape named "slidesmith:" followed by a ref).

  place DECK.pptx --bundle ADDRESS [--out OUT.pptx]
      Download the bundle that the SlideSmith connector answered (or read a local
      folder that holds manifest.json and N.png), write each chart's pictures where
      its reserved box stands, and remove the box.

  pending [DECK.pptx] --charts FILE.json [--out OUT.pptx]
      For when the SlideSmith connector cannot be called. FILE.json holds the charts
      as they would be sent to create_charts. With a deck: write, where each reserved
      box stands, a stand-in picture that carries what was asked; SlideSmith draws the
      chart when the deck is opened with it. Without a deck (a Google Slides deck):
      print, per chart, the tag, the stand-in picture's address and the alt text to set.
      Nothing is downloaded and nothing is sent anywhere.

The only dependency is python-pptx (which brings lxml). Everything else is the
standard library.
"""
from __future__ import annotations

import argparse
import io
import ipaddress
import json
import os
import re
import sys
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zlib

BOX_PREFIX = "slidesmith:"
REF_RE = re.compile(r"^[A-Za-z0-9_-]{1,64}$")
TAG_RE = re.compile(r"^slidesmith-chart-[A-Za-z0-9-]{8,64}(:[A-Za-z]{1,24})?$")
PNG_MAGIC = b"\x89PNG\r\n\x1a\n"

ALLOWED_HOST = "api.useslidesmith.com"
BUNDLE_PATH_PREFIX = "/v1/agent/bundle/"
MAX_MANIFEST_BYTES = 16 * 1024 * 1024
MAX_PICTURE_BYTES = 20 * 1024 * 1024
MAX_DESCRIPTION_CHARS = 5 * 1024 * 1024
MAX_PICTURES = 256
TIMEOUT_SECONDS = 30

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RT_TAGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags"
CT_TAGS = "application/vnd.openxmlformats-officedocument.presentationml.tags+xml"
TAG_CHART = "SLIDESMITH_CHART"
TAG_DOC = "SLIDESMITH_DOC"

TAG_PREFIX = "slidesmith-chart-"
REQUEST_PREFIX = "ssr."
STANDIN_ADDRESS = "https://%s/v1/agent/standin/%%dx%%d.png" % ALLOWED_HOST
CHART_TYPES = ("bar", "waterfall", "mekko", "area", "pie", "scatter", "boxdot")
CHART_KEYS = ("ref", "type", "box", "table", "orientation", "layout", "share", "lines", "roles", "widths",
              "labels", "format", "legend", "axis", "dates", "fontSize", "colors", "annotations", "joins")
MAX_CHARTS = 32
MAX_CHARTS_FILE_BYTES = 4 * 1024 * 1024
EMU_PER_PX = 9525
# A stand-in's box side, in EMU, and the most one side may exceed the other: what the
# address above draws.
STANDIN_EMU = (9525 * 8, 100000000)
STANDIN_ASPECT = 20

EXIT_INPUT = 2
EXIT_NETWORK = 3
EXIT_PARTIAL = 1


class Failure(Exception):
    """An error whose message is meant for the assistant to read and act on."""

    def __init__(self, message, code=EXIT_INPUT):
        super().__init__(message)
        self.message = message
        self.code = code


def _need_pptx():
    try:
        import pptx  # noqa: F401
    except ImportError:
        raise Failure(
            "The python-pptx package is not installed. Run: python3 -m pip install python-pptx "
            "and then run this command again. The deck was not changed."
        )


# --------------------------------------------------------------------------------------
# Reading the deck


def _shapes_named_boxes(prs):
    """Yield (slide_number, slide, shape, ref) for every reserved box, top-level shapes only."""
    for number, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            name = (shape.name or "").strip()
            if name.lower().startswith(BOX_PREFIX):
                yield number, slide, shape, name[len(BOX_PREFIX):].strip()


def _theme_part_of(prs):
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT

    slides = list(prs.slides)
    master = prs.slide_masters[0]
    if slides:
        try:
            master = slides[0].slide_layout.slide_master
        except Exception:
            pass
    return master.part.part_related_by(RT.THEME)


def read_theme(prs):
    from lxml import etree

    part = _theme_part_of(prs)
    root = etree.fromstring(part.blob)
    ns = {"a": NS_A}
    scheme = root.find(".//a:themeElements/a:clrScheme", ns)
    if scheme is None:
        raise Failure("The deck has no theme colours that this script can read.")

    def colour(slot):
        el = scheme.find("a:" + slot, ns)
        if el is None or len(el) == 0:
            return None
        child = el[0]
        local = etree.QName(child).localname
        value = child.get("lastClr") if local == "sysClr" else child.get("val")
        if value and re.fullmatch(r"[0-9A-Fa-f]{6}", value):
            return "#" + value.lower()
        return None

    slots = {
        "LIGHT1": "lt1", "DARK1": "dk1", "LIGHT2": "lt2", "DARK2": "dk2",
        "ACCENT1": "accent1", "ACCENT2": "accent2", "ACCENT3": "accent3",
        "ACCENT4": "accent4", "ACCENT5": "accent5", "ACCENT6": "accent6",
    }
    theme = {}
    for key, slot in slots.items():
        value = colour(slot)
        if value:
            theme[key] = value
    latin = root.find(".//a:themeElements/a:fontScheme/a:minorFont/a:latin", ns)
    font = latin.get("typeface") if latin is not None and latin.get("typeface") else None
    return theme, font


def cmd_boxes(deck_path):
    _need_pptx()
    from pptx import Presentation

    prs = _open(Presentation, deck_path)
    theme, font = read_theme(prs)
    boxes, problems, seen = [], [], set()
    for number, _slide, shape, ref in _shapes_named_boxes(prs):
        if not REF_RE.match(ref):
            problems.append("Slide %d: the box name 'slidesmith:%s' does not carry a valid ref "
                            "(1 to 64 of letters, digits, underscore, hyphen)." % (number, ref))
            continue
        if ref in seen:
            problems.append("Slide %d: the ref '%s' is used by more than one box." % (number, ref))
            continue
        if None in (shape.left, shape.top, shape.width, shape.height):
            problems.append("Slide %d: the box '%s' has no position of its own; give it a size." % (number, ref))
            continue
        seen.add(ref)
        boxes.append({"ref": ref, "slide": number,
                      "box": {"x": int(shape.left), "y": int(shape.top),
                              "w": int(shape.width), "h": int(shape.height)}})
    out = {"slide": {"w": int(prs.slide_width), "h": int(prs.slide_height)},
           "theme": theme, "font": font, "boxes": boxes}
    if problems:
        out["problems"] = problems
    return out


def _open(Presentation, path):
    if not os.path.isfile(path):
        raise Failure("The deck '%s' does not exist." % path)
    try:
        return Presentation(path)
    except Exception as exc:  # a damaged or non-pptx file
        raise Failure("The deck '%s' could not be opened as a .pptx file (%s)." % (path, exc))


# --------------------------------------------------------------------------------------
# Getting the bundle


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def check_address(address):
    """Accept only the SlideSmith API and loopback addresses. Returns the cleaned address."""
    parts = urllib.parse.urlsplit(address.strip())
    host = (parts.hostname or "").lower()
    if parts.username or parts.password or parts.query or parts.fragment:
        raise Failure("The bundle address is not accepted.")
    if parts.scheme == "https" and host == ALLOWED_HOST and parts.port in (None, 443):
        if not parts.path.startswith(BUNDLE_PATH_PREFIX) or len(parts.path) <= len(BUNDLE_PATH_PREFIX):
            raise Failure("The bundle address must be the one the create_charts answer gave, "
                          "https://%s%sTOKEN." % (ALLOWED_HOST, BUNDLE_PATH_PREFIX))
        return address.strip().rstrip("/")
    loopback = host == "localhost"
    if not loopback and host:
        try:
            loopback = ipaddress.ip_address(host).is_loopback
        except ValueError:
            loopback = False
    if loopback and parts.scheme in ("http", "https"):
        return address.strip().rstrip("/")
    raise Failure("The bundle address '%s' is refused: this script only downloads from "
                  "https://%s/ and from loopback addresses. Nothing was downloaded and the deck was not changed."
                  % (address, ALLOWED_HOST))


def _network_failure(address, reason):
    return Failure(
        "The sandbox could not reach %s (%s). The charts were NOT placed and the deck was not changed. "
        "Tell the person what to change: in Cowork, open Settings, Capabilities, Allowed websites and allow "
        "api.useslidesmith.com; on a Team or Enterprise plan, the owner adds api.useslidesmith.com in the "
        "organisation's Capabilities settings; in Claude Code, approve the address when asked. "
        "Then run the same place command again with the same bundle address (it lives one hour)." % (address, reason),
        EXIT_NETWORK)


def _http_get(url, limit):
    opener = urllib.request.build_opener(_NoRedirect)
    request = urllib.request.Request(url, headers={"User-Agent": "slidesmith-claude-plugin"})
    try:
        with opener.open(request, timeout=TIMEOUT_SECONDS) as response:
            data = response.read(limit + 1)
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            raise Failure("The bundle was not found: it expired (a bundle lives one hour) or the address is wrong. "
                          "Call create_charts again for the charts, then place the new bundle. "
                          "The deck was not changed.", EXIT_NETWORK)
        if 300 <= exc.code < 400:
            raise Failure("The server answered a redirect, which this script does not follow. "
                          "The deck was not changed.", EXIT_NETWORK)
        raise _network_failure(url, "the server answered HTTP %d" % exc.code)
    except (urllib.error.URLError, OSError, TimeoutError) as exc:
        raise _network_failure(url, getattr(exc, "reason", None) or exc)
    if len(data) > limit:
        raise Failure("A download from the bundle is larger than the %d MB this script accepts. "
                      "The deck was not changed." % (limit // (1024 * 1024)), EXIT_NETWORK)
    return data


def _read_local(directory, name, limit):
    path = os.path.join(directory, name)
    if not os.path.isfile(path):
        raise Failure("The bundle folder '%s' has no file '%s'." % (directory, name))
    if os.path.getsize(path) > limit:
        raise Failure("The file '%s' is larger than the %d MB this script accepts." % (path, limit // (1024 * 1024)))
    with open(path, "rb") as handle:
        return handle.read()


def load_bundle(bundle):
    """Return (manifest charts, {n: png bytes}). Downloads everything before the deck is touched."""
    if os.path.isdir(bundle):
        fetch = lambda name, limit: _read_local(bundle, name, limit)  # noqa: E731
    else:
        base = check_address(bundle)
        fetch = lambda name, limit: _http_get(base if name == "manifest.json" else "%s/%s" % (base, name), limit)  # noqa: E731
    try:
        manifest = json.loads(fetch("manifest.json", MAX_MANIFEST_BYTES).decode("utf-8"))
    except (ValueError, UnicodeDecodeError):
        raise Failure("The bundle's manifest is not valid JSON. The deck was not changed.", EXIT_NETWORK)
    charts = manifest.get("charts") if isinstance(manifest, dict) else manifest
    if not isinstance(charts, list) or not charts:
        raise Failure("The bundle's manifest lists no charts. The deck was not changed.")
    total = 0
    for chart in charts:
        _check_chart_shape(chart)
        total += len(chart.get("pictures") or [])
    if total > MAX_PICTURES:
        raise Failure("The bundle lists %d pictures; this script accepts at most %d." % (total, MAX_PICTURES))
    pngs = {}
    for chart in charts:
        for pic in chart.get("pictures") or []:
            n = pic["n"]
            if n in pngs:
                continue
            data = fetch("%d.png" % n, MAX_PICTURE_BYTES)
            if not data.startswith(PNG_MAGIC):
                raise Failure("Picture %d of the bundle is not a PNG. The deck was not changed." % n)
            pngs[n] = data
    return charts, pngs


def _check_chart_shape(chart):
    if not isinstance(chart, dict) or not isinstance(chart.get("ref"), str) or not REF_RE.match(chart["ref"]):
        raise Failure("The bundle's manifest has a chart without a valid ref.")
    if chart.get("ok") is False:
        return
    if not isinstance(chart.get("tag"), str) or not TAG_RE.match(chart["tag"]):
        raise Failure("Chart '%s' in the manifest has no valid tag." % chart["ref"])
    pictures = chart.get("pictures")
    if not isinstance(pictures, list) or not pictures:
        raise Failure("Chart '%s' in the manifest has no pictures." % chart["ref"])
    for index, pic in enumerate(pictures):
        where = "Chart '%s', picture %d" % (chart["ref"], index)
        if not isinstance(pic, dict):
            raise Failure("%s is not an object." % where)
        if type(pic.get("n")) is not int or pic["n"] < 0:
            raise Failure("%s has no valid number n." % where)
        if not isinstance(pic.get("tag"), str) or not TAG_RE.match(pic["tag"]):
            raise Failure("%s has no valid tag." % where)
        for key in ("xEmu", "yEmu", "widthEmu", "heightEmu"):
            if type(pic.get(key)) is not int or abs(pic[key]) > 2 ** 40:
                raise Failure("%s has no valid %s." % (where, key))
        if pic["widthEmu"] <= 0 or pic["heightEmu"] <= 0:
            raise Failure("%s has an empty box." % where)
        desc = pic.get("description")
        if desc is not None and (not isinstance(desc, str) or len(desc) > MAX_DESCRIPTION_CHARS):
            raise Failure("%s has an invalid description." % where)
    if not pictures[0].get("description"):
        raise Failure("Chart '%s': the first (plot) picture has no description." % chart["ref"])


# --------------------------------------------------------------------------------------
# Writing the pictures


def _local(el):
    return el.tag.rsplit("}", 1)[-1]


def _cnvpr(pic):
    return pic.find("{%s}nvPicPr/{%s}cNvPr" % (NS_P, NS_P))


def _pictures_of(slide):
    return [el for el in slide.shapes._spTree if _local(el) == "pic" and _cnvpr(el) is not None]


def _base_tag(tag):
    return tag.split(":", 1)[0]


def _carries(pic, base):
    props = _cnvpr(pic)
    for value in (props.get("name"), props.get("title")):
        if value and (value == base or value.startswith(base + ":")):
            return True
    return False


def _tags_xml(pairs):
    from lxml import etree

    root = etree.Element("{%s}tagLst" % NS_P, nsmap={"a": NS_A, "r": NS_R, "p": NS_P})
    for name, value in pairs:
        tag = etree.SubElement(root, "{%s}tag" % NS_P)
        tag.set("name", name)
        tag.set("val", value)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _add_tags_part(slide_part, pairs):
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI

    package = slide_part.package
    partname = package.next_partname("/ppt/tags/tag%d.xml")
    part = Part(PackURI(str(partname)), CT_TAGS, package, _tags_xml(pairs))
    return slide_part.relate_to(part, RT_TAGS)


def _drop_pic(slide, pic):
    """Remove a picture and the relationships only it used (its tags part and its image)."""
    rids = [value for el in pic.iter() for key, value in el.attrib.items()
            if key.startswith("{%s}" % NS_R) and value]
    pic.getparent().remove(pic)
    for rid in rids:
        try:
            slide.part.drop_rel(rid)
        except Exception:
            pass


def _add_picture(slide, png, box, tag, description, document):
    """Add one picture at `box` (x, y, w, h in EMU) with its tag as name and alt-text
    title, its alt-text description, and a tags part: SLIDESMITH_CHART, and
    SLIDESMITH_DOC when `document` is given (the plot picture). Returns its element."""
    from pptx.util import Emu

    added = slide.shapes.add_picture(io.BytesIO(png), Emu(box[0]), Emu(box[1]), Emu(box[2]), Emu(box[3]))
    el = added._element
    props = _cnvpr(el)
    props.set("name", tag)
    props.set("descr", description)
    props.set("title", tag)
    pairs = [(TAG_CHART, tag)]
    if document is not None:
        pairs.append((TAG_DOC, document))
    rid = _add_tags_part(slide.part, pairs)
    nv_pr = el.find("{%s}nvPicPr/{%s}nvPr" % (NS_P, NS_P))
    cust = nv_pr.makeelement("{%s}custDataLst" % NS_P, {})
    tags = cust.makeelement("{%s}tags" % NS_P, {"{%s}id" % NS_R: rid})
    cust.append(tags)
    nv_pr.append(cust)
    return el


def _take_the_box_place(tree, box_el, new_elements):
    """Move the new pictures to where the reserved box stands in the stack, then remove the box."""
    anchor = list(tree).index(box_el)
    for offset, el in enumerate(new_elements):
        tree.remove(el)
        tree.insert(anchor + offset, el)
    tree.remove(box_el)


def _place_chart(prs, chart, pngs, boxes):
    """Place one chart. Returns its result row."""
    ref, tag = chart["ref"], chart["tag"]
    base = _base_tag(tag)
    box = boxes.get(ref)
    if box is None:
        # The box is gone: a second run of the same bundle finds the pictures already there.
        for number, slide in enumerate(prs.slides, start=1):
            if any(_carries(pic, base) for pic in _pictures_of(slide)):
                return {"ref": ref, "ok": True, "status": "already_placed", "slide": number, "tag": tag}
        return {"ref": ref, "ok": False, "error": "no_box",
                "message": "No box named 'slidesmith:%s' stands in the deck, and the chart is not on any slide. "
                           "Add an empty rectangle with that name where the chart goes, then place again." % ref}
    number, slide, shape = box
    tree = slide.shapes._spTree
    replaced = False
    for pic in [p for p in _pictures_of(slide) if _carries(p, base)]:
        _drop_pic(slide, pic)
        replaced = True
    box_el = shape._element
    new_elements = []
    for pic in chart["pictures"]:
        # Every picture carries its tag; the plot picture carries the chart as well.
        document = pic["description"] if pic is chart["pictures"][0] else None
        new_elements.append(_add_picture(slide, pngs[pic["n"]], (pic["xEmu"], pic["yEmu"], pic["widthEmu"], pic["heightEmu"]),
                                         pic["tag"], pic.get("description") or "", document))
    _take_the_box_place(tree, box_el, new_elements)
    return {"ref": ref, "ok": True, "status": "replaced" if replaced else "placed",
            "slide": number, "tag": tag, "pictures": len(new_elements)}


def cmd_place(deck_path, bundle, out_path):
    _need_pptx()
    from pptx import Presentation

    prs = _open(Presentation, deck_path)
    charts, pngs = load_bundle(bundle)
    boxes = {}
    for number, slide, shape, ref in _shapes_named_boxes(prs):
        boxes.setdefault(ref, (number, slide, shape))
    results, changed = [], False
    for chart in charts:
        if chart.get("ok") is False:
            results.append({"ref": chart["ref"], "ok": False, "error": chart.get("error", "refused"),
                            "message": chart.get("message", "The chart was refused by the server.")})
            continue
        row = _place_chart(prs, chart, pngs, boxes)
        changed = changed or row.get("status") in ("placed", "replaced")
        results.append(row)
    target = out_path or deck_path
    if changed:
        _save_atomically(prs, target)
    elif out_path and os.path.abspath(out_path) != os.path.abspath(deck_path):
        _save_atomically(prs, target)
    return {"deck": target, "written": bool(changed), "charts": results}


def _save_atomically(prs, target):
    directory = os.path.dirname(os.path.abspath(target)) or "."
    handle, temp = tempfile.mkstemp(prefix=".slidesmith-", suffix=".pptx", dir=directory)
    os.close(handle)
    try:
        prs.save(temp)
        # prove the file reads back before it replaces anything
        from pptx import Presentation
        Presentation(temp)
        os.replace(temp, target)
    except BaseException:
        if os.path.exists(temp):
            os.unlink(temp)
        raise


# --------------------------------------------------------------------------------------
# Charts asked for and not drawn: for when the connector cannot be called


def standin_png(width_emu, height_emu):
    """The stand-in picture for a box: a pale panel with a dashed edge and a small column
    glyph, as a palette PNG in the box's proportions. It is what the address
    STANDIN_ADDRESS serves; a .pptx gets it from here, with no download."""
    scale = min(1.0, 640.0 * EMU_PER_PX / max(width_emu, height_emu))
    width = max(8, int(round(width_emu / EMU_PER_PX * scale)))
    height = max(8, int(round(height_emu / EMU_PER_PX * scale)))
    rows = [bytearray(width) for _ in range(height)]
    for x in range(width):
        if x % 10 < 6:
            rows[0][x] = rows[height - 1][x] = 1
    for y in range(height):
        if y % 10 < 6:
            rows[y][0] = rows[y][width - 1] = 1
    side = min(120, int(round(min(width, height) * 0.34)))
    if side >= 12:
        columns = ((0.45, 2), (0.7, 3), (0.55, 4), (1.0, 5))
        unit = side / (len(columns) * 1.5 - 0.5)
        line = max(1, int(round(side / 40.0)))
        left = int(round((width - side) / 2.0))
        top = int(round((height - side - line) / 2.0))
        for i, (share, colour) in enumerate(columns):
            x0 = left + int(round(i * unit * 1.5))
            x1 = left + int(round(i * unit * 1.5 + unit))
            for y in range(top + int(round(side * (1 - share))), top + side):
                rows[y][x0:x1] = bytes([colour]) * (x1 - x0)
        for y in range(top + side, top + side + line):
            rows[y][left:left + side] = bytes([1]) * side
    palette = bytes([0xF6, 0xF8, 0xFB, 0xAD, 0xC6, 0xE4, 0xCF, 0xDC, 0xEE, 0xAD, 0xC6, 0xE4, 0x86, 0xAA, 0xD6, 0x5B, 0x8A, 0xC2])

    def chunk(kind, data):
        body = kind + data
        return len(data).to_bytes(4, "big") + body + (zlib.crc32(body) & 0xFFFFFFFF).to_bytes(4, "big")

    head = width.to_bytes(4, "big") + height.to_bytes(4, "big") + bytes([8, 3, 0, 0, 0])
    lines = b"".join(b"\x00" + bytes(row) for row in rows)
    return PNG_MAGIC + chunk(b"IHDR", head) + chunk(b"PLTE", palette) + chunk(b"IDAT", zlib.compress(lines, 9)) + chunk(b"IEND", b"")


def request_text(chart, numbers=None):
    """What the stand-in's alt text holds: "ssr." and the chart as it was asked for, with no
    ref, no box and no plot. SlideSmith reads it when the deck is opened and draws the chart."""
    body = {"v": 1, "chart": {key: value for key, value in chart.items() if key not in ("ref", "box")}}
    if numbers is not None:
        body["numbers"] = numbers
    return REQUEST_PREFIX + json.dumps(body, ensure_ascii=False, separators=(",", ":"))


def _is_emu(value):
    return type(value) in (int, float) and value == value and value > 0


def read_asked(path):
    """The charts file: a list of charts, or the body of a create_charts call
    ({"charts": [...], "numbers": ...}; its other keys are not needed here).
    Returns (charts, numbers). Checks what can be checked without the server."""
    if not os.path.isfile(path):
        raise Failure("The charts file '%s' does not exist." % path)
    if os.path.getsize(path) > MAX_CHARTS_FILE_BYTES:
        raise Failure("The charts file is larger than the %d MB this script accepts." % (MAX_CHARTS_FILE_BYTES // (1024 * 1024)))
    try:
        with open(path, "r", encoding="utf-8") as handle:
            body = json.load(handle)
    except (ValueError, UnicodeDecodeError) as exc:
        raise Failure("The charts file is not valid JSON (%s)." % exc)
    numbers = None
    if isinstance(body, dict):
        numbers = body.get("numbers")
        body = body.get("charts")
    if numbers not in (None, "point", "comma"):
        raise Failure('numbers must be "point" or "comma", the decimal mark.')
    if not isinstance(body, list) or not 1 <= len(body) <= MAX_CHARTS:
        raise Failure("The charts file holds a list of 1 to %d charts, or an object with that list under \"charts\"." % MAX_CHARTS)
    seen = set()
    for index, chart in enumerate(body):
        where = "charts[%d]" % index
        if not isinstance(chart, dict):
            raise Failure("%s is not an object with a ref, a type and a table." % where)
        ref = chart.get("ref")
        if not isinstance(ref, str) or not REF_RE.match(ref):
            raise Failure("%s.ref must be 1 to 64 letters, digits, underscores or hyphens." % where)
        if ref in seen:
            raise Failure("%s.ref '%s' is used by more than one chart." % (where, ref))
        seen.add(ref)
        if chart.get("type") not in CHART_TYPES:
            raise Failure("%s.type must be one of %s." % (where, ", ".join(CHART_TYPES)))
        for key in chart:
            if key not in CHART_KEYS:
                raise Failure("%s.%s is not an option of a chart. A chart takes: %s." % (where, key, ", ".join(CHART_KEYS)))
        table = chart.get("table")
        if table is not None and not (isinstance(table, list) and len(table) >= 2 and all(isinstance(row, list) and row for row in table)):
            raise Failure("%s.table must be a header row and at least one more row, each a list." % where)
    return body, numbers


def _standin_box(chart, box):
    """Where the stand-in stands: the chart's box, or for a pie the largest square centred
    in it (a pie is drawn in a square). Whole EMU."""
    x, y, w, h = (int(round(v)) for v in box)
    if chart["type"] == "pie" and w != h:
        side = min(w, h)
        x, y, w, h = x + (w - side) // 2, y + (h - side) // 2, side, side
    low, high = STANDIN_EMU
    if not (low <= w <= high and low <= h <= high) or w > h * STANDIN_ASPECT or h > w * STANDIN_ASPECT:
        raise Failure("The box of chart '%s' is %d by %d EMU: too small, too large or too thin for a chart." % (chart["ref"], w, h))
    return x, y, w, h


def cmd_pending(charts_path, deck_path, out_path):
    asked, numbers = read_asked(charts_path)
    if deck_path is None:
        # A Google Slides deck: the assistant inserts the pictures itself, from these rows.
        rows = []
        for chart in asked:
            box = chart.get("box")
            if not (isinstance(box, dict) and all(_is_emu(box.get(k)) for k in ("w", "h")) and
                    all(type(box.get(k)) in (int, float) for k in ("x", "y"))):
                raise Failure("Chart '%s' needs its box { x, y, w, h } in EMU on the slide." % chart["ref"])
            x, y, w, h = _standin_box(chart, (box["x"], box["y"], box["w"], box["h"]))
            tag = TAG_PREFIX + str(uuid.uuid4())
            rows.append({"ref": chart["ref"], "ok": True, "tag": tag,
                         "pictures": [{"kind": "plot", "tag": tag, "xEmu": x, "yEmu": y, "widthEmu": w, "heightEmu": h,
                                       "url": STANDIN_ADDRESS % (w, h), "altText": request_text(chart, numbers)}]})
        return {"pending": True, "charts": rows}

    _need_pptx()
    from pptx import Presentation

    prs = _open(Presentation, deck_path)
    boxes = {}
    for number, slide, shape, ref in _shapes_named_boxes(prs):
        boxes.setdefault(ref, (number, slide, shape))
    results, changed = [], False
    for chart in asked:
        ref = chart["ref"]
        if ref not in boxes:
            results.append({"ref": ref, "ok": False, "error": "no_box",
                            "message": "No box named 'slidesmith:%s' stands in the deck. Add an empty rectangle with "
                                       "that name where the chart goes, then run the command again." % ref})
            continue
        number, slide, shape = boxes[ref]
        if None in (shape.left, shape.top, shape.width, shape.height):
            results.append({"ref": ref, "ok": False, "error": "no_box",
                            "message": "The box 'slidesmith:%s' has no position of its own; give it a size." % ref})
            continue
        box = _standin_box(chart, (shape.left, shape.top, shape.width, shape.height))
        tag = TAG_PREFIX + str(uuid.uuid4())
        text = request_text(chart, numbers)
        el = _add_picture(slide, standin_png(box[2], box[3]), box, tag, text, text)
        _take_the_box_place(slide.shapes._spTree, shape._element, [el])
        changed = True
        results.append({"ref": ref, "ok": True, "status": "pending", "slide": number, "tag": tag})
    target = out_path or deck_path
    if changed or (out_path and os.path.abspath(out_path) != os.path.abspath(deck_path)):
        _save_atomically(prs, target)
    return {"deck": target, "written": bool(changed), "pending": True, "charts": results}


# --------------------------------------------------------------------------------------


def main(argv=None):
    parser = argparse.ArgumentParser(description="Place SlideSmith charts in a .pptx file.")
    sub = parser.add_subparsers(dest="command", required=True)
    p_boxes = sub.add_parser("boxes", help="list the reserved boxes, the slide size, theme and font")
    p_boxes.add_argument("deck")
    p_place = sub.add_parser("place", help="write the bundle's pictures into the deck")
    p_place.add_argument("deck")
    p_place.add_argument("--bundle", required=True, help="the bundle address, or a local folder")
    p_place.add_argument("--out", help="write here instead of replacing the deck")
    p_pending = sub.add_parser("pending", help="without the connector: leave each chart to be drawn by SlideSmith")
    p_pending.add_argument("deck", nargs="?", help="the .pptx; leave out for a Google Slides deck")
    p_pending.add_argument("--charts", required=True, help="a JSON file: the charts as create_charts takes them")
    p_pending.add_argument("--out", help="write here instead of replacing the deck")
    args = parser.parse_args(argv)
    try:
        if args.command == "boxes":
            result = cmd_boxes(args.deck)
            code = 0
        elif args.command == "pending":
            result = cmd_pending(args.charts, args.deck, args.out)
            code = 0 if all(row.get("ok") for row in result["charts"]) else EXIT_PARTIAL
        else:
            result = cmd_place(args.deck, args.bundle, args.out)
            code = 0 if all(row.get("ok") for row in result["charts"]) else EXIT_PARTIAL
    except Failure as failure:
        sys.stderr.write(failure.message + "\n")
        return failure.code
    print(json.dumps(result, indent=2, ensure_ascii=False))
    return code


if __name__ == "__main__":
    sys.exit(main())

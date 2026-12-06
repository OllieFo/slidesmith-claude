#!/usr/bin/env python3
"""Write SlideSmith chart pictures into a PowerPoint (.pptx) file.

Two commands:

  boxes DECK.pptx
      Print JSON with the slide size, the theme colours, the body font and every
      reserved box (a shape named "slidesmith:" followed by a ref).

  place DECK.pptx --bundle ADDRESS [--out OUT.pptx]
      Download the bundle that the SlideSmith connector answered (or read a local
      folder that holds manifest.json and N.png), write each chart's pictures where
      its reserved box stands, and remove the box.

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


def _place_chart(prs, chart, pngs, boxes):
    """Place one chart. Returns its result row."""
    from pptx.util import Emu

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
    anchor = list(tree).index(box_el)
    new_elements = []
    for pic in chart["pictures"]:
        added = slide.shapes.add_picture(io.BytesIO(pngs[pic["n"]]), Emu(pic["xEmu"]), Emu(pic["yEmu"]),
                                         Emu(pic["widthEmu"]), Emu(pic["heightEmu"]))
        el = added._element
        props = _cnvpr(el)
        props.set("name", pic["tag"])
        props.set("descr", pic.get("description") or "")
        props.set("title", pic["tag"])
        # Every picture carries its tag; the plot picture carries the chart as well.
        pairs = [(TAG_CHART, pic["tag"])]
        if pic is chart["pictures"][0]:
            pairs.append((TAG_DOC, pic["description"]))
        rid = _add_tags_part(slide.part, pairs)
        nv_pr = el.find("{%s}nvPicPr/{%s}nvPr" % (NS_P, NS_P))
        cust = nv_pr.makeelement("{%s}custDataLst" % NS_P, {})
        tags = cust.makeelement("{%s}tags" % NS_P, {"{%s}id" % NS_R: rid})
        cust.append(tags)
        nv_pr.append(cust)
        new_elements.append(el)
    for offset, el in enumerate(new_elements):
        tree.remove(el)
        tree.insert(anchor + offset, el)
    # the box now sits after the new pictures; remove it with its place taken over
    tree.remove(box_el)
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


def main(argv=None):
    parser = argparse.ArgumentParser(description="Place SlideSmith charts in a .pptx file.")
    sub = parser.add_subparsers(dest="command", required=True)
    p_boxes = sub.add_parser("boxes", help="list the reserved boxes, the slide size, theme and font")
    p_boxes.add_argument("deck")
    p_place = sub.add_parser("place", help="write the bundle's pictures into the deck")
    p_place.add_argument("deck")
    p_place.add_argument("--bundle", required=True, help="the bundle address, or a local folder")
    p_place.add_argument("--out", help="write here instead of replacing the deck")
    args = parser.parse_args(argv)
    try:
        if args.command == "boxes":
            result = cmd_boxes(args.deck)
            code = 0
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

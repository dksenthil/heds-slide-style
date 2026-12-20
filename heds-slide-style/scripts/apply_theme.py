"""Rebuild a deck on the HeDS theme. Usage: apply_theme.py SRC.pptx TEMPLATE.pptx OUT.pptx

Per slide: title text box -> title placeholder; old top strips, footer rules and page numbers dropped;
remaining content copied (images re-linked), nudged/scaled into the content area, hex colours and fonts
mapped to the theme. Content text is never changed.
"""
import copy
import io
import re
import subprocess
import sys

from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

SRC, TPL, OUT = sys.argv[1:4]
src, prs = Presentation(SRC), Presentation(TPL)
LAY = {l.name: l for l in prs.slide_layouts}
IN = 914400
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
COLORMAP = {"1F2452": "1D2C4D", "2F3470": "1D2C4D", "DC1F30": "A4373D", "0F172A": "262626", "1F2937": "262626",
            "EEF0FF": "EFF3FC", "FDECEE": "F7EDEE"}
report = {"warn": [], "small_runs": {}, "notes": []}


def inch(v):
    return v / IN


def xfrm_of(el):
    tag = etree.QName(el).localname
    if tag == "graphicFrame":
        return el.find(qn("p:xfrm"))
    if tag == "grpSp":
        return el.find(qn("p:grpSpPr")).find(qn("a:xfrm"))
    spPr = el.find(qn("p:spPr"))
    return spPr.find(qn("a:xfrm")) if spPr is not None else None


def box(el):
    xf = xfrm_of(el)
    if xf is None:
        return None
    o, e = xf.find(qn("a:off")), xf.find(qn("a:ext"))
    return int(o.get("x")), int(o.get("y")), int(e.get("cx")), int(e.get("cy"))


def set_box(el, x, y, w, h):
    xf = xfrm_of(el)
    xf.find(qn("a:off")).set("x", str(int(x))); xf.find(qn("a:off")).set("y", str(int(y)))
    xf.find(qn("a:ext")).set("cx", str(int(w))); xf.find(qn("a:ext")).set("cy", str(int(h)))


def retheme(el):
    """Hex colours -> theme palette, fixed fonts -> theme fonts, highlighter -> bold."""
    for c in el.iter(qn("a:srgbClr")):
        v = c.get("val", "").upper()
        if v in COLORMAP:
            c.set("val", COLORMAP[v])
    for tag, theme in (("a:latin", "+mn-lt"), ("a:ea", "+mn-ea"), ("a:cs", "+mn-cs")):
        for f in el.iter(qn(tag)):
            if f.get("typeface") in ("Calibri", "Arial", "Calibri Light"):
                f.set("typeface", theme)
    for rpr in list(el.iter(qn("a:rPr"))):
        hl = rpr.find(qn("a:highlight"))
        if hl is not None:
            rpr.remove(hl)
            rpr.set("b", "1")


def relink(el, src_part, dst_slide):
    """Re-point image/hyperlink relationships from the source slide to the new slide."""
    done = set()
    for blip in el.iter(qn("a:blip")):
        for ext in blip.findall(qn("a:extLst")):   # svg / hdphoto side-files
            svg = ext.find(".//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip")
            if svg is not None and blip.get(R_NS + "embed") is None:   # SVG-only picture: rasterise it
                png = subprocess.run(["rsvg-convert", "-w", "2000", "-f", "png"], input=src_part.rels[svg.get(R_NS + "embed")].target_part.blob,
                                     capture_output=True, check=True).stdout
                _, rid = dst_slide.part.get_or_add_image_part(io.BytesIO(png))
                blip.set(R_NS + "embed", rid)
                done.add(id(blip))
            blip.remove(ext)
    for node in el.iter():
        if id(node) in done:
            continue
        for attr in [a for a in node.attrib if a.startswith(R_NS)]:
            rel = src_part.rels[node.get(attr)]
            if rel.is_external:
                new = dst_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            elif rel.reltype == RT.IMAGE:
                _, new = dst_slide.part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
            else:
                report["warn"].append(f"unhandled rel {rel.reltype} on <{etree.QName(node).localname}>")
                return False
            node.set(attr, new)
    return True


def text_of(shape):
    return re.sub(r"\s+", " ", shape.text_frame.text.replace("\x0b", " ")).strip()


def classify(shapes):
    """-> (title_shape or None, drop set, keep list). Sizes in inches."""
    title, drop, keep = None, set(), []
    for sh in shapes:
        t, h, w = inch(sh.top), inch(sh.height), inch(sh.width)
        txt = text_of(sh) if sh.has_text_frame else ""
        if t < 0.2 and h < 0.2 and w > 3:
            drop.add(sh.shape_id)                      # old top strip
        elif t >= 7.0 and h < 0.05:
            drop.add(sh.shape_id)                      # old footer rule
        elif txt and t >= 7.0:
            drop.add(sh.shape_id)                      # old footer text
        elif txt and re.fullmatch(r"\d+ / \d+", txt):
            drop.add(sh.shape_id)                      # old page number
    cands = [s for s in shapes if s.shape_id not in drop and s.has_text_frame and text_of(s) and inch(s.top) < 1.2
             and inch(s.width) > 4 and inch(s.height) <= 0.75]
    if cands:
        title = min(cands, key=lambda s: s.top)
        drop.add(title.shape_id)
    keep = [s for s in shapes if s.shape_id not in drop]
    return title, drop, keep


def fit(els, x0, y0, x1, y1):
    """Scale down uniformly if too big, then shift into [x0..x1] x [y0..y1]. Tables scale rows/cols too."""
    bs = [(e, box(e)) for e in els if box(e)]
    if not bs:
        return 1.0
    l = min(b[0] for _, b in bs); t = min(b[1] for _, b in bs)
    r = max(b[0] + b[2] for _, b in bs); bt = max(b[1] + b[3] for _, b in bs)
    W, H = r - l, bt - t
    aw, ah = (x1 - x0) * IN, (y1 - y0) * IN
    s = min(1.0, ah / H if H else 1, aw / W if W else 1)
    for e, (x, y, w, h) in bs:
        set_box(e, l + (x - l) * s, t + (y - t) * s, w * s, h * s)
        if s < 1 and etree.QName(e).localname == "graphicFrame":
            for gc in e.iter(qn("a:gridCol")):
                gc.set("w", str(int(int(gc.get("w")) * s)))
            for tr in e.iter(qn("a:tr")):
                tr.set("h", str(int(int(tr.get("h")) * s)))
    nl, nt, nr, nb = l, t, l + W * s, t + H * s
    dy = 0
    if nt < y0 * IN:
        dy = y0 * IN - nt
    elif nb > y1 * IN:
        dy = -min(nb - y1 * IN, nt - y0 * IN)
    dx = 0
    if nl < x0 * IN:
        dx = x0 * IN - nl
    elif nr > x1 * IN:
        dx = -(nr - x1 * IN)
    if dx or dy:
        for e, _ in bs:
            x, y, w, h = box(e)
            set_box(e, x + dx, y + dy, w, h)
    return s


def unique_ids(tree, el):
    """Give every shape in `el` an id not yet used on the slide (duplicate ids make PowerPoint repair the file)."""
    used = {int(c.get("id")) for c in tree.iter(qn("p:cNvPr"))}
    remap = {}
    for c in el.iter(qn("p:cNvPr")):
        old = int(c.get("id"))
        if old in used:
            new = max(used) + 1
            remap[old] = new
            c.set("id", str(new))
            used.add(new)
        else:
            used.add(old)
    for tag in ("a:stCxn", "a:endCxn"):            # connector attachments follow their shapes
        for cx in el.iter(qn(tag)):
            if int(cx.get("id")) in remap:
                cx.set("id", str(remap[int(cx.get("id"))]))


def copy_content(slide, src_slide, keep, region):
    els = []
    tree = slide.shapes._spTree
    for sh in keep:
        el = copy.deepcopy(sh._element)
        if not relink(el, src_slide.part, slide):
            continue
        retheme(el)
        unique_ids(tree, el)
        tree.append(el)
        els.append(el)
    for el in els:
        for tbl in el.iter(qn("a:tableStyleId")):
            tbl.text = "{8A4B1D3E-5C2F-4E7A-9B61-4D2E7F0A1C53}"
    s = fit(els, *region)
    return els, s


def count_small(slide_no, els):
    n = 0
    for el in els:
        for rpr in el.iter(qn("a:rPr")):
            if rpr.get("sz") and int(rpr.get("sz")) < 1400:
                n += 1
        for rpr in el.iter(qn("a:defRPr")):
            pass
    if n:
        report["small_runs"][slide_no] = n


def copy_notes(slide, src_slide):
    if src_slide.has_notes_slide:
        txt = src_slide.notes_slide.notes_text_frame.text if src_slide.notes_slide.notes_text_frame is not None else ""
        if txt.strip():
            slide.notes_slide.notes_text_frame.text = txt


TITLED_REGION = (0.4, 1.2, 12.93, 6.65)
BLANK_REGION = (0.3, 0.3, 13.03, 6.8)

out_no = 0
for i, ss in enumerate(src.slides, 1):
    shapes = list(ss.shapes)
    title, drop, keep = classify(shapes)
    if i == 1:
        # Title slide from the SOP title + one-line objective, then a Title Only slide for the four cards.
        t_box = next(s for s in shapes if s.has_text_frame and "Pathogen sequence retrieval" in text_of(s))
        sub = next(s for s in shapes if s.has_text_frame and text_of(s).startswith("Every sequence"))
        s1 = prs.slides.add_slide(LAY["HeDS Title"])
        s1.shapes.title.text_frame.text = text_of(t_box)
        for ph in s1.placeholders:
            if ph.placeholder_format.idx == 1:
                ph.text_frame.text = text_of(sub)
            if ph.placeholder_format.idx == 13:
                ph.text_frame.text = "Senthil Kailasam | HeDS"
        copy_notes(s1, ss)
        cards = [s for s in shapes if s.shape_id not in drop and s is not t_box and s is not sub
                 and not (inch(s.top) < 3.0 and inch(s.height) < 0.1)]   # also drop the small red accent bar
        s2 = prs.slides.add_slide(LAY["Title Only (free canvas)"])
        s2.shapes.title.text_frame.text = "SOP overview: four steps"
        els, _ = copy_content(s2, ss, cards, TITLED_REGION)
        # centre the cards vertically in the content area
        bs = [box(e) for e in els]
        t0 = min(b[1] for b in bs); b0 = max(b[1] + b[3] for b in bs)
        dy = ((TITLED_REGION[1] + TITLED_REGION[3]) / 2) * IN - (t0 + b0) / 2
        for e in els:
            x, y, w, h = box(e); set_box(e, x, y + dy, w, h)
        count_small(i, els)
        out_no += 2
        report["notes"].append("slide 1 split into a title slide + 'SOP overview: four steps' (title is new)")
        continue
    if title is None:
        layout, region = LAY["Blank (footer only)"], BLANK_REGION
    else:
        layout, region = LAY["Title Only (free canvas)"], TITLED_REGION
    ns = prs.slides.add_slide(layout)
    if title is not None:
        ns.shapes.title.text_frame.text = text_of(title)
    els, s = copy_content(ns, ss, keep, region)
    if i == 5:
        for e in els:
            if etree.QName(e).localname == "graphicFrame":
                x, y, w, h = box(e); set_box(e, x, y - 0.32 * IN, w, h)
        report["notes"].append("slide 5 (now 6): tables moved up 0.32 in; Arial wraps more than Calibri")
    copy_notes(ns, ss)
    count_small(i, els)
    out_no += 1
    if s < 1:
        report["notes"].append(f"slide {i}: content scaled to {s:.2f} to clear title band/footer")

def register_notes_master(prs):
    pres = prs.part._element
    if pres.find(qn("p:notesMasterIdLst")) is not None:
        return
    rid = next((r.rId for r in prs.part.rels.values() if r.reltype == RT.NOTES_MASTER), None)
    if rid is None:
        return
    lst = etree.SubElement(pres, qn("p:notesMasterIdLst"))
    nm = etree.SubElement(lst, qn("p:notesMasterId"))
    nm.set("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", rid)
    pres.remove(lst)
    pres.find(qn("p:sldMasterIdLst")).addnext(lst)   # schema order: sldMasterIdLst, notesMasterIdLst, sldIdLst


register_notes_master(prs)
prs.save(OUT)
print("saved", OUT, "slides:", len(prs.slides._sldIdLst))
print("small (<14pt) runs per source slide:", report["small_runs"])
print("warnings:", report["warn"])
for n in report["notes"]:
    print(" -", n)

"""Materialize slide placeholders without modifying the source layout or master."""
from copy import deepcopy
from pathlib import PurePosixPath
import posixpath
from urllib.parse import unquote

from lxml import etree as ET

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
TRUE = {"1", "true"}
NAMESPACES = {"a": A[1:-1], "p": P[1:-1], "r": R[1:-1]}


def xml(data):
    node = ET.fromstring(data, parser=ET.XMLParser(resolve_entities=False, no_network=True))
    if node.getroottree().docinfo.doctype:
        raise ValueError("Unsupported XML with DOCTYPE")
    return node


def links(z, part):
    path = PurePosixPath(part)
    rel = (path.parent / "_rels" / (path.name + ".rels")).as_posix()
    if rel not in z.NameToInfo:
        return {}
    out = {}
    for r in xml(z.read(rel)):
        if r.get("TargetMode") == "External" or r.get("Id") is None:
            continue
        target = posixpath.normpath(posixpath.join(str(path.parent), unquote(r.get("Target"))))
        out[r.get("Id")] = (r.get("Type", "").split("/")[-1], target.lstrip("/"))
    return out


def related(z, part, kind):
    return next((p for k, p in links(z, part).values() if k == kind), None)


class Inheritance:
    def __init__(self, z):
        self.z = z
        self.cache = {}

    def load(self, part, kind):
        if not part:
            return None, None
        key = (part, kind)
        if key not in self.cache:
            name = related(self.z, part, kind)
            self.cache[key] = (name, xml(self.z.read(name)) if name else None)
        return self.cache[key]

    def resolve(self, slide, ph):
        layout_name, layout = self.load(slide, "slideLayout")
        _, master = self.load(layout_name, "slideMaster")
        idx = ph.get("idx", "0")
        base = None
        if layout is not None:
            base = next((node for node in layout.iter(P+"ph")
                         if node.get("idx", "0") == idx), None)
        kind = ph.get("type") or (base.get("type") if base is not None else None) or "obj"
        cat = {"ctrTitle": "title", "subTitle": "body", "obj": "body",
               "pic": "body", "chart": "body", "tbl": "body", "dgm": "body"}.get(kind, kind)
        m = None
        style = None
        if master is not None:
            m = next((n for n in master.iter(P+"ph") if n.get("type") == cat), None)
            s = "title" if cat == "title" else "body" if cat == "body" else "other"
            style = master.find(f"{P}txStyles/{P}{s}Style")
            if style is None and master.find(P+"txStyles") is None:
                # Some generators add a layout-only master. Preserve the baseline
                # title/body paragraph metrics used when PowerPoint opens it.
                _, first = self.load("ppt/presentation.xml","slideMaster")
                if first is not None:
                    style = first.find(f"{P}txStyles/{P}{s}Style")
        parents = [q.getparent().getparent().getparent() for q in (m, base) if q is not None]
        return parents, style


# Child order and mutually exclusive choices in DrawingML property containers.
ORDERS = {
    "spPr": "xfrm prstGeom|custGeom noFill|solidFill|gradFill|blipFill|pattFill|grpFill ln effectLst|effectDag scene3d sp3d extLst",
    "bodyPr": "prstTxWarp noAutofit|normAutofit|spAutoFit scene3d sp3d|flatTx extLst",
    "lstStyle": "defPPr " + " ".join(f"lvl{i}pPr" for i in range(1,10)) + " extLst",
    "pPr": "lnSpc spcBef spcAft buClr|buClrTx buSzTx|buSzPct|buSzPts buFont|buFontTx buNone|buAutoNum|buChar|buBlip tabLst defRPr extLst",
    "defRPr": "ln noFill|solidFill|gradFill|blipFill|pattFill|grpFill effectLst|effectDag highlight uLnTx|uLn uFillTx|uFill latin ea cs sym hlinkClick hlinkMouseOver rtl extLst",
    "xfrm": "off ext chOff chExt",
}
SLOTS = {k: {n: i for i, group in enumerate(v.split()) for n in group.split("|")}
         for k, v in ORDERS.items()}


def merge(tag, nodes):
    """Combine inherited properties from farthest to closest, including text defaults."""
    spec = ET.QName(tag).localname
    keys = SLOTS.get("pPr" if spec.endswith("pPr") or spec == "defPPr" else spec, {})
    res = ET.Element(tag)
    values = {}
    for node in nodes:
        if node is None:
            continue
        res.attrib.update(node.attrib)
        for child in node:
            if not isinstance(child.tag, str):
                continue
            name = ET.QName(child).localname
            slot = keys.get(name, child.tag)
            if slot in values and (name.endswith("pPr") or name in ("defPPr","defRPr","xfrm")):
                values[slot] = merge(child.tag, [values[slot], child])
            else:
                values[slot] = deepcopy(child)
    for key in sorted(values, key=lambda k: k if isinstance(k, int) else 1000):
        res.append(values[key])
    return res


def setprop(parent, tag, nodes, idx):
    cur = parent.find(tag)
    prop = merge(tag, [*nodes, cur])
    if cur is None:
        parent.insert(idx, prop)
    else:
        parent.replace(cur, prop)
    return prop


def detach(roots, part, ph):
    """Make a safe slide-local shape, or keep an unresolved placeholder for review."""
    sh = ph.getparent().getparent().getparent()
    if sh.tag not in (P+"sp", P+"pic"):
        raise ValueError("non-shape placeholder")
    nv = sh.find("./*/"+P+"cNvPr")
    sid = nv.get("id") if nv is not None else None
    if sh.tag == P+"sp" and not any(t.text for t in sh.iter(A+"t")) and sh.find(".//"+A+"fld") is None:
        root = sh.getroottree().getroot()
        if sid and (root.xpath("//*[@spid=$id]", id=sid)
                    or root.xpath("//a:stCxn[@id=$id] | //a:endCxn[@id=$id]", id=sid, namespaces=NAMESPACES)
                    or sh.xpath(".//@r:*", namespaces=NAMESPACES)):
            raise ValueError("empty placeholder has a reference")
        if sh.xpath("./p:spPr/*[not(self::a:xfrm or self::a:prstGeom or self::a:noFill or self::a:extLst)] | ./p:style", namespaces=NAMESPACES):
            raise ValueError("empty placeholder has explicit artwork")
        sh.getparent().remove(sh)
        return "empty_removed"
    parents, master_style = roots.resolve(part, ph)
    # Never move a layout relationship ID into a different part.
    copy = deepcopy(sh)
    props = [x.find(P+"spPr") for x in parents]
    if sh.tag == P+"pic":
        cur = copy.find(P+"spPr")
        if cur is None or cur.find(A+"xfrm") is None:
            raise ValueError("picture needs inherited crop or bounds")
    else:
        if any(n.xpath("./p:spPr//@r:* | ./p:txBody/a:lstStyle//@r:* | ./p:style//@r:*",
                       namespaces=NAMESPACES) for n in parents):
            raise ValueError("layout-specific media or link")
        sp = setprop(copy, P+"spPr", props, 1)
        if sp.find(A+"prstGeom") is None and sp.find(A+"custGeom") is None:
            geo = ET.Element(A+"prstGeom", prst="rect")
            ET.SubElement(geo, A+"avLst")
            sp.insert(1, geo)
        if copy.find(P+"style") is None:
            style = next((s.find(P+"style") for s in reversed(parents) if s.find(P+"style") is not None),None)
            if style is not None:
                copy.insert(2,deepcopy(style))
        tx = copy.find(P+"txBody")
        if tx is not None:
            bodies = [t for s in parents if (t := s.find(P+"txBody")) is not None]
            setprop(tx,A+"bodyPr",[t.find(A+"bodyPr") for t in bodies],0)
            setprop(tx,A+"lstStyle",[master_style]+[t.find(A+"lstStyle") for t in bodies],1)
        c = copy.find(f"{P}nvSpPr/{P}cNvSpPr")
        if c is not None and sp.find(A+"prstGeom") is not None and sp.find(A+"prstGeom").get("prst") == "rect":
            c.set("txBox", "1")
    xf = copy.find(f"{P}spPr/{A}xfrm")
    if xf is None or xf.find(A+"off") is None or xf.find(A+"ext") is None:
        raise ValueError("cannot resolve bounds")
    mark = copy.find(f"./*/{P}nvPr/{P}ph")
    mark.getparent().remove(mark)
    sh.getparent().replace(sh, copy)
    return "materialized"

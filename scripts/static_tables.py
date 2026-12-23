"""Optional conversion of explicitly formatted, static DrawingML tables."""
from copy import deepcopy

from lxml import etree as ET

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def _need(el, path):
    found = el.find(path)
    if found is None:
        raise ValueError("缺少显式表格属性 " + path.rsplit("}", 1)[-1])
    return found


def _signature(node):
    return (tuple(sorted(node.items())), tuple((x.tag, _signature(x)) for x in node))


def _cell(tc):
    if any(tc.get(k, "1") != "1" for k in ("rowSpan", "gridSpan")) or any(
        tc.get(k, "0") not in ("0", "false") for k in ("vMerge", "hMerge")
    ):
        raise ValueError("含合并单元格")
    if any(c.tag not in (A + "tcPr", A + "txBody") for c in tc):
        raise ValueError("单元格含扩展内容")
    pr = _need(tc, A + "tcPr")
    sides = [_need(pr, A + "ln" + edge) for edge in "LRTB"]
    fills = [c for c in pr if c.tag in (A + "solidFill", A + "noFill")]
    if len(fills) != 1 or len(pr) != 5 or set(pr.attrib) - {
        "marL", "marR", "marT", "marB", "anchor", "anchorCtr", "vert"
    }:
        raise ValueError("单元格样式复杂或依赖主题")
    if len({_signature(c) for c in sides}) != 1:
        raise ValueError("单元格四边线型不同")
    ln = deepcopy(sides[0])
    ln.tag = A + "ln"
    if ln.find(A + "noFill") is None and (
        ln.find(A + "solidFill") is None or ln.get("w") is None
    ):
        raise ValueError("边线依赖主题")

    text = deepcopy(_need(tc, A + "txBody"))
    text.tag = P + "txBody"
    body = _need(text, A + "bodyPr")
    if body.find(A + "spAutoFit") is not None:
        raise ValueError("自动调整单元格尺寸")
    for edge in "LRTB":
        body.set(edge.lower() + "Ins", pr.get("mar" + edge, "91440" if edge in "LR" else "45720"))
    body.set("anchor", pr.get("anchor", "t"))
    for k in ("anchorCtr", "vert"):
        if k in pr.attrib:
            body.set(k, pr.get(k))
    return deepcopy(fills[0]), ln, text


def convert_table(frame, next_id):
    """Return a detached group. The caller replaces the frame at the same index.

    next_id() must issue a fresh shape ID string for each cell on this slide.
    Raise ValueError before building the group for unsupported table constructs.
    """
    nv = _need(frame, P + "nvGraphicFramePr")
    info = _need(nv, P + "cNvPr")
    user = _need(nv, P + "nvPr")
    if (user.find(P + "ph") is not None or frame.find(P + "extLst") is not None
            or nv.find(P + "cNvGraphicFramePr/" + A + "extLst") is not None):
        raise ValueError("占位符表格或扩展对象")
    if any(info.get("id") == e.get("spid") for e in frame.getroottree().getroot().iter(P + "spTgt")):
        raise ValueError("表格参与动画")
    if any(x.get(k) in ("1", "true") for x in nv.iter(A + "graphicFrameLocks") for k in x.attrib):
        raise ValueError("表格有锁定属性")
    table = _need(frame, A + "graphic/" + A + "graphicData/" + A + "tbl")
    style = table.find(A + "tblPr")
    if style is not None and (len(style) or any(v not in ("0", "false") for v in style.attrib.values())):
        raise ValueError("依赖原生表格样式或方向")
    xf = _need(frame, P + "xfrm")
    off, ext = _need(xf, A + "off"), _need(xf, A + "ext")
    if not {"x", "y"} <= set(off.attrib):
        raise ValueError("表格未设置显式位置")
    widths = [int(c.get("w", "0")) for c in table.findall(A + "tblGrid/" + A + "gridCol")]
    rows = table.findall(A + "tr")
    heights = [int(row.get("h", "0")) for row in rows]
    if len(widths) == len(heights) == 1:
        raise ValueError("单个单元格无法组成多对象组合")
    if (not widths or not heights or min(widths + heights) <= 0
            or sum(widths) != int(ext.get("cx", "0")) or sum(heights) != int(ext.get("cy", "0"))):
        raise ValueError("表格网格尺寸与对象尺寸不一致")
    cells = []
    for row in rows:
        items = [_cell(tc) for tc in row.findall(A + "tc")]
        if len(items) != len(widths):
            raise ValueError("表格列数不一致")
        cells.append(items)
    if len({_signature(line) for row in cells for _, line, _ in row}) != 1:
        raise ValueError("相邻单元格边线样式不同")

    group = ET.Element(P + "grpSp", nsmap={"p": P[1:-1], "a": A[1:-1]})
    meta = ET.SubElement(group, P + "nvGrpSpPr")
    meta.append(deepcopy(info))
    ET.SubElement(meta, P + "cNvGrpSpPr")
    meta.append(deepcopy(user))
    geometry = ET.SubElement(ET.SubElement(group, P + "grpSpPr"), A + "xfrm", dict(xf.attrib))
    geometry.extend([deepcopy(off), deepcopy(ext)])
    ET.SubElement(geometry, A + "chOff", x="0", y="0")
    ET.SubElement(geometry, A + "chExt", dict(ext.attrib))
    y = 0
    for i, (height, row) in enumerate(zip(heights, cells), start=1):
        x = 0
        for j, (width, (fill, line, text)) in enumerate(zip(widths, row), start=1):
            shape = ET.SubElement(group, P + "sp")
            meta = ET.SubElement(shape, P + "nvSpPr")
            name = f"{info.get('name', '表格')} R{i}C{j}"
            ET.SubElement(meta, P + "cNvPr", id=next_id(), name=name)
            ET.SubElement(meta, P + "cNvSpPr")
            ET.SubElement(meta, P + "nvPr")
            props = ET.SubElement(shape, P + "spPr")
            geom = ET.SubElement(props, A + "xfrm")
            ET.SubElement(geom, A + "off", x=str(x), y=str(y))
            ET.SubElement(geom, A + "ext", cx=str(width), cy=str(height))
            ET.SubElement(ET.SubElement(props, A + "prstGeom", prst="rect"), A + "avLst")
            props.extend([fill, line])
            shape.append(text)
            x += width
        y += height
    return group

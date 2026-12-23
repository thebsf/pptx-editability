"""Read-only PowerPoint grouping and optional visual comparison on disposable copies."""
import argparse
from collections import Counter
from contextlib import contextmanager, ExitStack
import json
from pathlib import Path
import shutil
import sys
import tempfile

GROUP = 6  # msoGroup


@contextmanager
def disposable(app, path, tmp):
    if path.suffix.lower() != ".pptx":
        raise ValueError("Use a .pptx file")
    shutil.copyfile(path, tmp)
    # ReadOnly, Untitled, WithWindow. Never save, select, use the clipboard or call Quit.
    deck = app.Presentations.Open(str(tmp), -1, -1, 0)
    try:
        yield deck
    finally:
        deck.Saved = -1
        deck.Close()


def snapshot(shapes):
    """Keep top-level order and membership. Some Office versions flatten GroupItems."""
    structure, text = [], Counter()
    for shape in shapes:
        kind = shape.Type
        if kind == GROUP:
            value, subtext = snapshot(shape.GroupItems)
            text.update(subtext)
        elif shape.HasTable:
            t = shape.Table
            value = tuple(t.Cell(r, c).Shape.TextFrame.TextRange.Text
                          for r in range(1, t.Rows.Count + 1) for c in range(1, t.Columns.Count + 1))
            text.update(v for v in value if v.strip())
        else:
            value = shape.TextFrame.TextRange.Text if shape.HasTextFrame else ""
            if value.strip():
                text[value] += 1
        structure.append((kind, shape.Name, value))
    return tuple(structure), text


def check(condition, message):
    if not condition:
        raise ValueError(message)


def cycle(shapes, indices):
    size = shapes.Count
    group = shapes.Range(tuple(indices)).Group()
    check(group.Type == GROUP and shapes.Count == size - len(indices) + 1, "unexpected group size")
    children = group.Ungroup()
    check(children.Count == len(indices) and shapes.Count == size, "unexpected ungroup size")


def test_grouping(shapes, before):
    n = len(before)
    tested = []
    if n >= 2:
        for _ in range(2):
            cycle(shapes, range(1, n + 1))
        check(snapshot(shapes)[0] == before, "top-level order, membership or text changed")
        tested.append("full")
        if n > 2:
            # A partial group may move relative to other objects, so compare without z-order.
            i = next((j for j in range(1, n) if before[j][0] != before[0][0]), 1)
            cycle(shapes, (1, i + 1))
            check(Counter(snapshot(shapes)[0]) == Counter(before), "partial grouping changed objects")
            tested.append("pair")
    if any(item[0] == GROUP for item in before):
        sub = next(obj for obj in shapes if obj.Type == GROUP)
        children = sub.Ungroup()
        if children.Count >= 2:
            ids = {obj.Id for obj in children}
            positions = [i for i, obj in enumerate(shapes, 1) if obj.Id in ids]
            check(len(positions) == children.Count, "subgroup selection mismatch")
            cycle(shapes, positions)
            tested.append("subgroup")
    return tested


def compare(slide, old, text, folder, width, height):
    from PIL import Image, ImageChops
    source_text = snapshot(old.Shapes)[1]
    changes = sum((text - source_text).values()) + sum((source_text - text).values())
    def render(page, filename):
        path = folder / filename
        page.Export(str(path), "PNG", width, height)
        with Image.open(path) as img:
            return img.convert("RGB")
    diff = ImageChops.difference(render(slide, "out.png"), render(old, "base.png"))
    hist = ImageChops.lighter(ImageChops.lighter(*diff.split()[:2]), diff.getchannel(2)).histogram()
    return {"changed_pixels": sum(hist[1:]), "text_differences": changes}


def verify(args):
    from win32com.client import Dispatch
    app = Dispatch("PowerPoint.Application")
    with ExitStack() as stack:
        directory = Path(stack.enter_context(tempfile.TemporaryDirectory())).resolve()
        def load(path, label):
            return stack.enter_context(disposable(app, path, directory / label))
        deck = load(args.file, "test.pptx")
        original = load(args.compare, "original.pptx") if args.compare else None
        count = deck.Slides.Count
        pages = list(dict.fromkeys(map(int, args.slides.split(",")))) if args.slides else list(range(1, count + 1))
        check(pages and min(pages) > 0 and max(pages) <= count, "invalid slide range")
        result = {"checked": len(pages), "full": 0, "pair": 0, "subgroup": 0,
                  "skipped_full": [], "failures": {}}
        if original is not None:
            result["compared"] = 0
            result["differences"] = {}
            size = lambda d: (d.PageSetup.SlideWidth, d.PageSetup.SlideHeight)
            if size(deck) != size(original) or count != original.Slides.Count:
                result["failures"]["deck"] = "slide count or size differs"
            width = 1600
            height = round(width * size(deck)[1] / size(deck)[0])
        for i in pages:
            slide = deck.Slides.Item(i)
            before, text = snapshot(slide.Shapes)
            if original is not None and i <= original.Slides.Count:
                diff = compare(slide, original.Slides.Item(i), text, directory, width, height)
                result["compared"] += 1
                if any(diff.values()):
                    result["differences"][i] = diff
            if len(before) < 2:
                result["skipped_full"].append(i)
            try:
                for mode in test_grouping(slide.Shapes, before):
                    result[mode] += 1
            except Exception as exc:
                result["failures"][i] = str(exc)[:300]
        return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--compare", type=Path, help="original PPTX for exact per-slide text and pixel comparison")
    parser.add_argument("--slides", help="1-based slide numbers separated by commas, default all")
    try:
        report = verify(parser.parse_args())
        code = 2 if report["failures"] or report.get("differences") else 0
    except Exception as exc:
        report, code = {"error": str(exc)[:450]}, 1
    print(json.dumps(report, ensure_ascii=False))
    return code


if __name__ == "__main__":
    sys.exit(main())

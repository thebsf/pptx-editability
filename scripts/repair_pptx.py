"""Audit a PPTX, or fix Chinese proofing and grouping in a NEW file via -o."""
import argparse
from collections import Counter, defaultdict
from copy import copy
from itertools import count
import json
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
from zipfile import ZipFile

from lxml import etree as ET
from placeholders import A, P, R, TRUE, Inheritance, detach, links, xml
from static_tables import convert_table

HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\U00020000-\U0002ffff\U00030000-\U000323af]")
OTHER = re.compile(r"[\u3040-\u30ff\uac00-\ud7a3]")
PART = re.compile(r"ppt/(?:slides|slideMasters|slideLayouts|notesSlides|notesMasters|handoutMasters|charts|diagrams)/[^/]+\.xml$")
LOCKS = {A+x for x in ("spLocks","grpSpLocks","picLocks","cxnSpLocks","graphicFrameLocks","contentPartLocks")}
FLAGS = ("noGrp","noUngrp","noSelect","noMove","noResize","noEditPoints","noTextEdit")


def chinese(run):
    text = run.findtext(A+"t", "")
    if not HAN.search(text) or OTHER.search(text):
        return None
    prop = run.find(A+"rPr")
    lang = (prop.get("lang", "") if prop is not None else "").strip()
    if lang.lower().split("-")[0] in ("ja", "ko"):
        return None
    if lang.lower() in ("zh-tw","zh-hk","zh-mo","zh-sg","zh-hant","zh-hans") or lang.lower().startswith("zh-hant-"):
        return lang
    return "zh-CN"


def pin_missing_ea(run, prop, face):
    """Explicit opt-in for a verified original font, never override named local styles."""
    if prop.find(A+"ea") is not None:
        return False
    para = run.getparent()
    ppr = para.find(A+"pPr")
    level = int(ppr.get("lvl","0") if ppr is not None else "0") + 1
    body = para.getparent()
    styled = [ppr, body.find(f"{A}lstStyle/{A}lvl{level}pPr"), body.find(f"{A}lstStyle/{A}defPPr")]
    for style in styled:
        if style is not None:
            font = style.find(f"{A}defRPr/{A}ea")
            if font is not None and font.get("typeface","").strip():
                if not font.get("typeface").startswith("+"):
                    return False
                break
    before = {A+k for k in ("cs","sym","hlinkClick","hlinkMouseOver","rtl","extLst")}
    i = next((j for j,c in enumerate(prop) if c.tag in before),len(prop))
    prop.insert(i,ET.Element(A+"ea",typeface=face))
    return True


def proof(root, stats, apply, face=None):
    for run in root.iter(A+"r", A+"fld"):
        lang = chinese(run)
        if not lang:
            continue
        stats["chinese_runs"] += 1
        prop = run.find(A+"rPr")
        if prop is None or prop.get("lang") != lang or prop.get("noProof") not in TRUE or (
                prop.get("err") in TRUE or prop.get("dirty") in TRUE):
            stats["proof_issues"] += 1
        if not apply:
            continue
        if prop is None:
            prop = ET.Element(A+"rPr")
            run.insert(0,prop)
        attrs = {"lang": lang, "altLang": "en-US", "noProof": "1", "dirty": "0"}
        pinned = face and lang == "zh-CN" and pin_missing_ea(run,prop,face)
        if pinned:
            stats["fonts_pinned"] += 1
        if pinned or any(prop.get(k)!=v for k,v in attrs.items()) or "err" in prop.attrib:
            prop.attrib.update(attrs)
            prop.attrib.pop("err",None)
            stats["runs_updated"] += 1


def slide_map(z):
    doc = xml(z.read("ppt/presentation.xml"))
    if doc.tag != P+"presentation":
        raise ValueError("Expected a Transitional Office Open XML presentation. Export a standard .pptx first.")
    refs = links(z,"ppt/presentation.xml")
    return {refs[s.get(R+"id")][1]: i for i,s in
            enumerate(doc.findall(f"{P}sldIdLst/{P}sldId"),1)}


def objects(root, z, part, inher, stats, apply, args, note):
    refs = links(z,part)
    touched = 0
    for node in root.iter(*LOCKS):
        for flag in FLAGS:
            if node.get(flag) in TRUE:
                stats["locks"] += 1
                if apply and not args.proof_only:
                    node.attrib.pop(flag)
                    touched += 1
                else:
                    note(flag)
    for node in list(root.iter(P+"ph")):
        stats["placeholders"] += 1
        if apply and not args.proof_only and not args.keep_placeholders:
            try:
                stats[detach(inher,part,node)] += 1
                touched += 1
                continue
            except ValueError as e:
                note("kept: "+str(e))
        note("placeholder")
    ids = count(max((int(n.get("id","0")) for n in root.iter(P+"cNvPr")),default=0)+1)
    for frame in list(root.iter(P+"graphicFrame")):
        if frame.find(f"{A}graphic/{A}graphicData/{A}tbl") is not None:
            stats["native_tables"] += 1
            if apply and args.static_tables:
                try:
                    group = convert_table(frame,lambda: str(next(ids)))
                    frame.getparent().replace(frame,group)
                    stats["converted_tables"] += 1
                    touched += 1
                    continue
                except ValueError as e:
                    note("kept table: "+str(e))
            note("native table")
        else:
            note("check chart, SmartArt or embedded object")
    for pic in root.iter(P+"pic"):
        for n in pic.iter():
            if not isinstance(n.tag, str):
                continue
            rel = n.get(R+"embed") or n.get(R+"link")
            path = refs.get(rel, ("",""))[1].lower()
            if n.tag.endswith("}svgBlip") or path.endswith((".svg",".svgz")):
                note("SVG")
            if path.endswith(".gif"):
                note("GIF")
            if n.tag in (A+"videoFile", A+"audioFile") or n.tag.endswith("}media"):
                note("media")
    return touched


def plain_text(root):
    return tuple(n.text for n in root.iter(A+"t") if n.text)


def scan(z, args, apply=False):
    pages = slide_map(z)
    if not pages or not set(pages).issubset(z.namelist()):
        raise ValueError("Missing slide parts or empty deck")
    if args.slides and not set(args.slides).issubset(pages.values()):
        raise ValueError("Slide number out of range")
    inher = Inheritance(z)
    stats = Counter(slides=len(pages))
    issues = defaultdict(set)
    changes = {}
    for name in z.namelist():
        if not PART.fullmatch(name):
            continue
        idx = pages.get(name)
        if args.slides and idx not in args.slides:
            continue
        root = xml(z.read(name))
        before = plain_text(root)
        updated = stats["runs_updated"]
        errors = stats["proof_issues"]
        loc = str(idx) if idx else name
        def note(key):
            issues[key].add(loc)
        touched = False
        if idx is not None:
            stats["slides_checked"] += 1
            touched = objects(root,z,name,inher,stats,apply,args,note)
        proof(root,stats,apply,args.fallback_ea if idx is not None else None)
        if stats["proof_issues"] != errors and not apply:
            note("Chinese proofing")
        if apply and (touched or stats["runs_updated"] > updated):
            if before != plain_text(root):
                raise ValueError(f"Text changed in {name}, output cancelled")
            changes[name] = ET.tostring(root, encoding="UTF-8",xml_declaration=True,standalone=True)
    return dict(stats), {k:sorted(v,key=lambda x: (not x.isdigit(),int(x) if x.isdigit() else x))
                         for k,v in issues.items()}, changes


def write_package(src, changes, path):
    with ZipFile(path,"w") as target:
        target.comment = src.comment
        for info in src.infolist():
            # Pass a copy: ZipFile mutates the destination header offsets.
            if info.filename in changes:
                target.writestr(copy(info),changes[info.filename])
            else:
                with src.open(info) as r, target.open(copy(info),"w") as w:
                    shutil.copyfileobj(r,w,1024*1024)


def run(args):
    source = args.file.resolve(strict=True)
    out = args.output.absolute() if args.output else None
    if source.suffix.lower() != ".pptx" or out and out.suffix.lower() != ".pptx":
        raise ValueError("Use .pptx files only")
    if out and (out.exists() or out.is_symlink() or out.resolve() == source):
        raise FileExistsError(f"Refusing to overwrite {out}")
    with ZipFile(source) as z:
        if len(z.NameToInfo) != len(z.infolist()):
            raise ValueError("Duplicate ZIP members")
        if out and any(n.lower().startswith("_xmlsignatures/") or n.lower().endswith("vbaproject.bin") for n in z.namelist()):
            raise ValueError("Do not modify a signed or macro-enabled file with this helper")
        if not out:
            counts,issues,_ = scan(z,args)
            return {"mode":"audit","counts":counts,"review":issues}
        totals, notices, changes = scan(z,args,True)
        with tempfile.TemporaryDirectory(dir=out.parent) as tmp:
            pending = Path(tmp)/"result.pptx"
            if changes:
                write_package(z,changes,pending)
            else:
                shutil.copyfile(source,pending)
            with ZipFile(pending) as check:
                if check.namelist()!=z.namelist() or check.testzip() is not None:
                    raise ValueError("ZIP verification failed")
                for item in z.infolist():
                    if item.filename not in changes and check.getinfo(item.filename).CRC != item.CRC:
                        raise ValueError("Unrelated part changed")
                after,issues,_ = scan(check,args)
                if after.get("proof_issues",0) or after.get("chinese_runs") != totals.get("chinese_runs"):
                    raise ValueError("Chinese run verification failed")
            # On Windows a rename fails on collision, on POSIX use a no-clobber hard link.
            if os.name == "nt":
                pending.rename(out)
            else:
                os.link(pending,out)
        for key in notices:
            if key.startswith("kept"):
                issues[key]=notices[key]
        return {"mode":"repair","output":str(out),"before_and_actions":totals,
                "changed_parts":len(changes),"after":after,"review":issues}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("file",type=Path)
    cli.add_argument("-o","--output",type=Path,help="new .pptx path, omit for a read-only audit")
    cli.add_argument("--slides",help="limit work to these slide parts, e.g. 2,4 (skip shared parts)")
    cli.add_argument("--keep-placeholders",action="store_true",help="preserve slide placeholder bindings")
    cli.add_argument("--proof-only",action="store_true",help="preserve all object structures and locks")
    cli.add_argument("--fallback-ea",metavar="FONT",help="pin a verified fallback face for Simplified Chinese slide runs without a named East Asian font")
    cli.add_argument("--static-tables",action="store_true",help="replace simple display-only tables with editable cell groups")
    args = cli.parse_args()
    if args.static_tables and (args.proof_only or not args.output):
        cli.error("--static-tables requires -o, without --proof-only")
    if args.fallback_ea is not None and (not args.output or not args.fallback_ea.strip()):
        cli.error("--fallback-ea requires -o and a font name")
    try:
        if args.slides is not None:
            args.slides = {int(t) for t in args.slides.split(",")}
        report = run(args)
        print(json.dumps(report,ensure_ascii=False))
        return 2 if report["review"] else 0
    except Exception as error:
        print(json.dumps({"error":str(error)},ensure_ascii=False),file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())

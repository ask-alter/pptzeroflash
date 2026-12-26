"""Batch authoring on Windows with desktop PowerPoint."""
import argparse
import base64
import json
import os
import re
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

from PIL import Image, ImageOps, ImageDraw
import win32com.client

SLOT = re.compile(r"{{([\w.-]+)}}")
W, H = 960, 540


def rgb(code):
    return int.from_bytes(bytes.fromhex(code.lstrip("#")), "little")


def box(slide, value, x, y, w, h, size, color, bold=False, align=1):
    shape = slide.Shapes.AddTextbox(1, x, y, w, h)
    frame = shape.TextFrame
    frame.AutoSize = 0
    frame.WordWrap = -1
    frame.MarginLeft = frame.MarginRight = 0
    frame.MarginTop = frame.MarginBottom = 0
    frame.VerticalAnchor = 3
    t = frame.TextRange
    t.Text = str(value).replace("\n", "\r")
    t.Font.Name = "Arial"
    t.Font.NameFarEast = "Microsoft YaHei"
    t.Font.Size = size
    t.Font.Bold = -1 if bold else 0
    t.Font.Color.RGB = rgb(color)
    t.ParagraphFormat.Alignment = align
    floor = max(10, size * .68)
    while size > floor and (t.BoundHeight > h+2 or t.BoundWidth > w+2):
        size = max(floor, size-1)
        t.Font.Size = size
    return shape


def photo(slide, file, x, y, w, h, temp):
    with Image.open(file) as source:
        im = ImageOps.exif_transpose(source)
        im = ImageOps.fit(im, (round(w*2), round(h*2)))
        im.save(temp / "photo.png")
    return slide.Shapes.AddPicture(str(temp / "photo.png"), 0, -1, x, y, w, h)


def native(deck, page, root, temp, accent):
    slide = deck.Slides.Add(deck.Slides.Count+1, 12)
    kind = page.get("kind", "body")
    if kind not in ("cover", "section", "body", "compare", "table"):
        raise ValueError("unknown kind " + kind)
    dark = kind in ("cover", "section")
    slide.FollowMasterBackground = 0
    fill = slide.Background.Fill
    fill.Solid()
    fill.ForeColor.RGB = rgb("10273B" if dark else "F8FAFC")
    ink = "FFFFFF" if dark else "10273B"
    secondary = "ACC9DC" if dark else "445A6B"
    bright = "77E0CB" if dark else accent
    width = 848
    if page.get("image"):
        if kind in ("table", "compare"):
            raise ValueError("image requires cover/section/body")
        photo(slide, root / page["image"], 575, 0, 385, H, temp)
        width = 475
    if page.get("label"):
        box(slide, page["label"], 56, 28, width, 24, 14, bright, True)
    if dark:
        box(slide, page["title"], 56, 106, width, 190, 44, ink, True)
        box(slide, page.get("subtitle", ""), 56, 306, width, 115, 22, secondary)
        return slide
    box(slide, page["title"], 56, 55, width, 80, 30, ink, True)
    if kind == "table":
        data = page["rows"]
        cols = len(data[0])
        table = slide.Shapes.AddTable(len(data), cols, 56, 155, width, 300).Table
        for i, row in enumerate(data, 1):
            if len(row) != cols:
                raise ValueError("unequal row lengths")
            for j, cell in enumerate(row, 1):
                shape = table.Cell(i,j).Shape
                shape.Fill.ForeColor.RGB = rgb(accent if i == 1 else "EAF0F5")
                tr = shape.TextFrame.TextRange
                tr.Text = str(cell)
                tr.Font.Size = 16
                tr.Font.Color.RGB = rgb("FFFFFF" if i == 1 else ink)
    elif kind == "compare":
        if len(page["columns"]) != 2:
            raise ValueError("expected two columns")
        for x, (heading, body) in zip([56, 502], page["columns"]):
            box(slide, heading, x, 158, 395, 55, 24, bright, True)
            box(slide, body, x, 220, 395, 220, 20, ink)
    else:
        items = page["items"]
        if not isinstance(items, list) or not 1 <= len(items) <= 5:
            raise ValueError("use 1-5 items")
        step = 318 / len(items)
        for i, item in enumerate(items):
            y = 145 + i*step
            if isinstance(item, list):
                box(slide, item[0], 56, y, width*.28, step-5, 20, bright, True)
                box(slide, item[1], 56+width*.31, y, width*.69, step-5, 18, ink)
            else:
                box(slide, item, 56, y, width, step-5, 22, ink)
    if page.get("source"):
        box(slide, page["source"], 56, 482, width, 35, 12, secondary)
    return slide


def fields(shapes, prefix=""):
    for i in range(1, shapes.Count+1):
        obj = shapes.Item(i)
        key = prefix + str(i)
        if obj.Type == 6:
            yield from fields(obj.GroupItems, key+".")
        elif obj.HasTable:
            table = obj.Table
            for r in range(1, table.Rows.Count+1):
                for c in range(1, table.Columns.Count+1):
                    yield f"{key}.{r}.{c}", table.Cell(r,c).Shape
        elif obj.HasTextFrame or (obj.Type == 13 and not prefix):
            yield key, obj


def inspect_slide(slide):
    result = {}
    for key, obj in fields(slide.Shapes):
        if "." not in key and obj.Type == 13:
            result[key] = "[image]"
        else:
            value = obj.TextFrame.TextRange.Text
            result[key] = " ".join(SLOT.findall(value)) if SLOT.search(value) else value[:35] or "[empty]"
            if SLOT.search(value):
                result[key] = "slots: " + result[key]
    return result


def reuse(deck, original, page, root, temp):
    slide = original.Duplicate().Item(1)
    slide.MoveTo(deck.Slides.Count)
    slide.SlideShowTransition.Hidden = 0
    values = page.get("fill", {}).copy()
    pictures = page.get("images", {}).copy()
    slots = page.get("slots", {})
    used = set()
    for key, obj in list(fields(slide.Shapes)):
        if key in pictures:
            if "." in key or obj.Type != 13:
                raise ValueError("replace only top-level pictures")
            new = photo(slide, root / pictures.pop(key), obj.Left, obj.Top,
                        obj.Width, obj.Height, temp)
            while new.ZOrderPosition > obj.ZOrderPosition + 1:
                new.ZOrder(3)
            obj.Delete()
        elif key in values:
            obj.TextFrame.TextRange.Text = str(values.pop(key)).replace("\n", "\r")
        elif obj.HasTextFrame:
            tr = obj.TextFrame.TextRange
            for match in reversed(list(SLOT.finditer(tr.Text))):
                name = match[1]
                used.add(name)
                tr.Replace(match[0], str(slots[name]), match.start(), -1, 0)
    extra = set(values) | set(pictures) | (set(slots)-used)
    if extra:
        raise ValueError(f"unknown fields {extra}")
    return slide


def svg_page(deck, file, values, temp):
    tree = ET.parse(file)
    root = tree.getroot()
    _, _, sw, sh = map(float, root.attrib["viewBox"].split())
    scale = W/sw
    slots = []
    remaining = dict(values)
    for node in root.iter():
        href = next((k for k in node.attrib if k.split("}")[-1]=="href"), None)
        if href and not node.get(href).startswith(("#", "data:")):
            asset = (file.parent/node.get(href)).resolve()
            if not asset.is_relative_to(file.parent.parent.resolve()):
                raise ValueError("asset outside template folder")
            with Image.open(asset) as im:
                mime = Image.MIME[im.format]
            node.set(href, "data:"+mime+";base64,"+base64.b64encode(asset.read_bytes()).decode())
        if "data-pptx-bounds" not in node.attrib:
            continue
        for t in node.findall("{*}text"):
            match = SLOT.fullmatch(t.text or "")
            if match:
                name = match[1]
                bounds = [float(n)*scale for n in node.get("data-pptx-bounds").split()]
                slots.append((name, bounds, t.attrib))
                remaining.pop(name, None)
                node.remove(t)
    if remaining or not slots:
        raise ValueError(f"check SVG slots {list(remaining)}")
    bg = temp/"background.svg"
    ET.register_namespace("", "http://www.w3.org/2000/svg")
    ET.register_namespace("xlink","http://www.w3.org/1999/xlink")
    tree.write(bg, encoding="utf-8")
    slide = deck.Slides.Add(deck.Slides.Count+1,12)
    slide.Shapes.AddPicture(str(bg),0,-1,0,0,W,sh*scale)
    for name, bounds, style in slots:
        size = float(style.get("font-size", "24"))*scale
        color = style.get("fill", "#162839")
        if name == "CONTENT_AREA":
            size, color = 19, "#23384B"
        align = {"end":3, "middle":2}.get(style.get("text-anchor"),1)
        box(slide, values[name], *bounds, size, color,
            style.get("font-weight") in ["bold","700","800"], align)
    return slide


def preview(deck, path, warnings, start=1, end=None):
    end = min(end or deck.Slides.Count, deck.Slides.Count)
    if not 1 <= start <= end:
        raise ValueError("invalid preview range")
    width = 320
    height = round(width*deck.PageSetup.SlideHeight/deck.PageSetup.SlideWidth)
    with tempfile.TemporaryDirectory() as tmp:
        for offset, n in enumerate(range(start, end+1)):
            slide = deck.Slides(n)
            for key, obj in fields(slide.Shapes):
                if obj.HasTextFrame and obj.TextFrame.HasText:
                    tr = obj.TextFrame.TextRange
                    if tr.BoundHeight > obj.Height+3 or tr.BoundWidth > obj.Width+3:
                        warnings.append(f"{n}.{key} overflow?")
                    if SLOT.search(tr.Text):
                        warnings.append(f"{n}.{key} unfilled")
            index = offset % 12
            if index == 0:
                rows = (min(12, end-n+1)+2)//3
                sheet = Image.new("RGB",(3*width, rows*(height+18)), "#DDDDDD")
            file = Path(tmp)/f"{n}.png"
            slide.Export(str(file),"PNG",width,height)
            x, y = index%3*width, index//3*(height+18)
            with Image.open(file) as thumb:
                sheet.paste(thumb,(x,y))
            ImageDraw.Draw(sheet).text((x+4,y+height),str(n),fill="black")
            if index == 11 or n == end:
                sheet.save(path.with_name(f"{path.stem}-{offset//12+1}.jpg"),quality=88)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("file",type=Path)
    parser.add_argument("out",type=Path,nargs="?")
    parser.add_argument("--start",type=int,default=1)
    parser.add_argument("--end",type=int)
    parser.add_argument("--preview",action="store_true")
    args = parser.parse_args()
    file = args.file.resolve()
    if not args.out and file.is_dir():
        for svg in sorted(file.glob("*.svg")):
            print(svg.name, *SLOT.findall(svg.read_text(encoding="utf-8")))
        return
    app = win32com.client.Dispatch("PowerPoint.Application")
    if not args.out:
        deck = app.Presentations.Open(str(file), -1, -1, 0)
        try:
            end = min(args.end or args.start+11,deck.Slides.Count)
            print("slides",deck.Slides.Count)
            for n in range(args.start,end+1):
                print(n,json.dumps(inspect_slide(deck.Slides(n)),ensure_ascii=False)[:1200])
            if args.preview:
                preview(deck,Path.cwd()/"sample",[],args.start,end)
        finally:
            deck.Close()
        return
    spec = json.loads(file.read_text(encoding="utf-8-sig"))
    out = args.out.resolve()
    root = file.parent
    template = (root/spec["template"]).resolve() if spec.get("template") else None
    if out.suffix.lower() != ".pptx" or out in (file,template) or not spec["slides"]:
        raise ValueError("check output path and slides")
    out.parent.mkdir(parents=True,exist_ok=True)
    use_ppt = template and not template.is_dir()
    deck = app.Presentations.Open(str(template),-1,-1,0) if use_ppt else app.Presentations.Add(0)
    warnings = []
    try:
        with tempfile.TemporaryDirectory(dir=out.parent) as folder:
            temp = Path(folder)
            originals = list(deck.Slides)
            if not use_ppt:
                deck.PageSetup.SlideWidth = W
                deck.PageSetup.SlideHeight = H
            for n, page in enumerate(spec["slides"],1):
                try:
                    if use_ppt:
                        if not 1 <= page["page"] <= len(originals):
                            raise ValueError("invalid template page")
                        slide = reuse(deck,originals[page["page"]-1],page,root,temp)
                    elif template:
                        slide = svg_page(deck, template/page["svg"],page["slots"],temp)
                    else:
                        slide = native(deck,page,root,temp,spec.get("accent","006F70"))
                    slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = page.get("notes","")
                except Exception as e:
                    raise ValueError(f"page {n}: {e}") from e
            for slide in reversed(originals):
                slide.Delete()
            if args.preview:
                preview(deck,out,warnings,args.start,args.end)
            candidate = temp/"result.pptx"
            deck.SaveCopyAs(str(candidate),24)
            with ZipFile(candidate) as z:
                if z.testzip() or sum(bool(re.fullmatch("ppt/slides/slide[0-9]+.xml",s)) for s in z.namelist()) != len(spec["slides"]):
                    raise ValueError("invalid output package")
            os.replace(candidate,out)
            print("saved",out,"pages",len(spec["slides"]),"warnings",len(warnings),warnings[:15])
    finally:
        deck.Saved = -1
        deck.Close()


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        sys.exit(str(exc)[:650])


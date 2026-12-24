#!/usr/bin/env python3
"""只读检查印刷 PDF 的外侧栏线与大图版。判断边界见 references/check-print.md。"""
import argparse
import json
import re
from collections import Counter
from statistics import median
from typing import NamedTuple

try:
    import pdfplumber
    from pdfminer.pdfexceptions import PDFException
    from pypdfium2 import PdfiumError
except ImportError as error:
    import sys
    print(f"{error}. Install the PDF checker with: python -m pip install 'pdfplumber>=0.11.9,<0.12'", file=sys.stderr)
    raise SystemExit(2) from None


class Box(NamedTuple):
    x0: float
    y0: float
    x1: float
    y1: float

    @property
    def width(self):
        return self.x1 - self.x0

    @property
    def height(self):
        return self.y1 - self.y0

    @property
    def area(self):
        return max(0, self.width) * max(0, self.height)

    def clip(self, b):
        return Box(max(self.x0,b.x0), max(self.y0,b.y0), min(self.x1,b.x1), min(self.y1,b.y1))


def rgb(color):
    if isinstance(color, (int, float)):
        return (color,) * 3
    if not color or not all(isinstance(v, (int, float)) for v in color):
        return ()
    if len(color) == 4:
        return tuple(1 - min(1, c + color[-1]) for c in color[:3])
    return color


def merge_cells(cells, tolerance=1.5):
    # Unite touching light-gray Word cells. After a union, recheck earlier neighbors.
    groups = []
    for box in sorted(cells, key=lambda r: r.y0):
        i = 0
        while i < len(groups):
            other = groups[i]
            overlap = box.clip(other)
            if overlap.width < -tolerance or overlap.height < -tolerance:
                i += 1
                continue
            groups.pop(i)
            box = Box(min(box.x0,other.x0), min(box.y0,other.y0),
                      max(box.x1,other.x1), max(box.y1,other.y1))
            i = 0
        groups.append(box)
    return groups


def bounds(page, obj):
    # pdfplumber already applies page rotation. Use the visible CropBox as the origin.
    x, y = page.bbox[:2]
    return Box(obj['x0'] - x, obj['top'] - y, obj['x1'] - x, obj['bottom'] - y)


def find_plates(page, drawings):
    w, h = page.width, page.height
    cells = []
    for d in drawings:
        c = rgb(d.get("non_stroking_color"))
        if (d["fill"] and c and .80 <= min(c) and max(c) <= .985 and max(c) - min(c) <= .055
                and d["width"] > 0 and d["height"] > 0):
            cells.append(bounds(page, d))
    objects = [("gray", r) for r in merge_cells(cells)]
    objects += [("image", bounds(page, i)) for i in page.images]
    plates = []
    for kind, r in sorted(objects, key=lambda pair: pair[1].area, reverse=True):
        if r.width < .60*w or r.height < .18*h or r.area > .80*w*h:
            continue
        if not any(r.clip(other).area > .90*r.area for _, other in plates):
            plates.append((kind, r))
    return sorted(plates, key=lambda pair: pair[1].y0)


def rule_boxes(page, drawings):
    # A single stroked polyline can contain multiple independent border segments.
    for d in drawings:
        if d["object_type"] == "curve" and d["stroke"]:
            x, y = page.bbox[:2]
            last = start = None
            for op, *points in d.get("path", ()):
                if op == "m":
                    start = points[0]
                dest = start if op == "h" else (points[-1] if points else None)
                if last and dest and op in ("l", "h"):
                    a, b = last
                    c, e = dest
                    yield d, Box(min(a,c)-x, min(b,e)-y, max(a,c)-x, max(b,e)-y)
                last = dest
        else:
            yield d, bounds(page, d)


def find_rails(page, drawings, plates):
    """找外侧细竖线，按横坐标分组，合并成段后排除表格边框和图内线。"""
    w, h = page.width, page.height
    groups, horizontal = {}, []
    for d, r in rule_boxes(page, drawings):
        if not (d["stroke"] or d["fill"]):
            continue
        if r.height <= 2.5 and r.width >= 12:
            horizontal.append((r.x0, r.x1, (r.y0 + r.y1)/2))
        x = (r.x0 + r.x1)/2
        if not .08*w <= min(x, w-x) <= .29*w or r.height < 1 or r.width > 2.5:
            continue
        ink = rgb(d["stroking_color"] if d["stroke"] else d["non_stroking_color"])
        if not ink or min(ink) > .72 or (d["stroke"] and (d["linewidth"] or 0) > 2.5):
            continue
        key = next((k for k in groups if abs(k-x) <= 1.5), x)
        groups.setdefault(key, []).append((max(0, r.y0), min(h, r.y1)))

    rails = {}
    for x, pieces in groups.items():
        runs = []
        for top, bottom in sorted(pieces):
            if runs and top - runs[-1][1] <= 3:
                runs[-1][1] = max(bottom, runs[-1][1])
            else:
                runs.append([top, bottom])
        for top, bottom in runs:
            if bottom - top < .04*h:
                continue
            if any(r.x0-2 <= x <= r.x1+2 and r.y0-3 <= top and bottom <= r.y1+3
                   for _, r in plates):
                continue
            cuts = [y for a,b,y in horizontal if a-2 <= x <= b+2 and top-2 <= y <= bottom+2]
            if cuts and max(cuts) - min(cuts) > 5:
                continue
            rails.setdefault(x, []).append((top, bottom))
    return rails


def gray_panels(page):
    """Verify the visible gray field, including flattened images and adjoining cells."""
    # Bound the raster size even on oversized media. The render includes CropBox and rotation.
    a, b, c, d = page.mediabox
    scale = min(1.0, 1000 / max(c - a, d - b))
    image = page.to_image(resolution=72 * scale).original
    width, height = image.size
    pixel = image.load()
    bands = []
    # Sample every other point. Text and data marks may obscure parts of a uniform tint.
    for y in range(0, height, 2):
        xs, tones = [], Counter()
        for x in range(0, width, 2):
            r, g, b = pixel[x, y]
            if 204 <= g <= 251 and abs(r - g) <= 10 and abs(b - g) <= 10:
                xs.append(x)
                tones[g] += 1
        if len(xs) < .19 * width or max(tones.values()) < .60 * len(xs):
            continue
        left, right = xs[0], min(width, xs[-1] + 2)
        if right - left < .68 * width or 2 * len(xs) < .48 * (right - left):
            continue
        if not bands or y - bands[-1][-1][0] > max(3, .045 * height):
            bands.append([])
        bands[-1].append((y, left, right))
    for rows in bands:
        top, bottom = rows[0][0], min(height, rows[-1][0] + 2)
        if bottom - top <= .30 * height or 2 * len(rows) < .65 * (bottom - top):
            continue
        left, right = (median(row[i] for row in rows) for i in (1, 2))
        if top == 0 and right - left >= .98 * width:
            continue  # A full-bleed photographic cover or a tinted sheet.
        if right - left < .70 * width or (right - left) * (bottom - top) > .80 * width * height:
            continue
        yield Box(left * page.width / width, top * page.height / height,
                  right * page.width / width, bottom * page.height / height)


def short_column_ends(page, rails):
    """Flag one-glyph line endings only on the known mirrored Letter body grid."""
    if abs(page.width-612)>3 or abs(page.height-792)>3:
        return
    for rail, spans in rails.items():
        if min(abs(rail-114), abs(rail-498))>2:
            continue
        starts = (128.4,359.4) if rail<306 else (36,267)
        for side, start in zip(('左', '右'), starts):
            lines = []
            for ch in sorted(page.chars,key=lambda c:c['top']):
                x,y = ch['x0']-page.bbox[0], ch['top']-page.bbox[1]
                if not (start-1.5<=x<start+216.6 and 9.8<=ch['size']<=11.2
                        and any(a<=y<=b for a,b in spans) and ch['text'].strip()):
                    continue
                if not lines or y-lines[-1][0]>3:
                    lines.append((y,[]))
                lines[-1][1].append((x,ch['text']))
            for (prev, before),(top, letters) in zip(lines,lines[1:]):
                line=''.join(c for _,c in sorted(letters))
                if (12<top-prev<22 and len(before)>8 and abs(min(letters)[0]-start)<2 and
                        re.fullmatch(r'[一-鿿][。，、？！；：”》）]*',line)):
                    yield f'{side}栏 y={top:.0f} pt 附近可能有单字孤行。请检查断行与段落分配。'


def check_page(page):
    if page.cropbox != page.bbox:
        page = page.crop(page.cropbox, strict=False)
    w, h = page.width, page.height
    drawings = page.rects + page.lines + page.curves
    plates = find_plates(page, drawings)
    rails = find_rails(page, drawings, plates)
    issues, review, gaps = [], [], []
    # Confirm the printed color so a white chart, hidden fill or full-page paper
    # background never fails solely because of a large vector bounding box.
    panels = list(gray_panels(page))
    for panel in panels:
        issues.append(f"连续灰底过大，宽 {panel.width/w:.1%}、高 {panel.height/h:.1%}。请将灰底收成页尾窄图，或在白底上排图表。")
    for x, segments in rails.items():
        for (_, end), (start, _) in zip(segments, segments[1:]):
            gap = start - end
            gaps.append([round(x, 1), round(gap, 1)])
            if any(r.height >= .20*h and end-3 <= r.y0 and r.y1 <= start+3
                   for _, r in plates):
                issues.append(f"外侧栏线被大图版分成上下两截，x={x:.1f} pt，间隔 {gap:.1f} pt。请将图版移到正文前或后。")
            elif gap > .10*h:
                review.append(f"x={x:.1f} pt 处栏线中断 {gap:.1f} pt，请复看。")

    # 排除页眉页脚、紧贴图版的单行图注及并排但同高的短标题。
    lines = [bounds(page, line) for line in page.extract_text_lines(return_chars=False)]
    ys = [(r.y0+r.y1)/2 for r in lines if .065*h < r.y0 and r.y1 < .94*h
          and r.width > .10*w and r.height >= 8.5]
    review.extend(short_column_ends(page, rails))
    # Internal links in a table of contents are annotations, not external URLs.
    toc = len(page.annots)>=4 and any(c["text"]=="目" and c["size"]>14 for c in page.chars)
    if rails and len(page.chars)>120 and not toc:
        body_ink = [ch for ch in page.chars if .085*h < ch["top"]-page.bbox[1] < .94*h]
        title = any(ch["size"] >= .019*h and ch["top"]-page.bbox[1] < .23*h
                    and ch["text"].strip() not in ("", "●") for ch in body_ink)
        # A continuing argument can start with two subheads. Check repetition across pages.
        if not title and not any(ch['size']>=11.6 and ch['top']-page.bbox[1]<.18*h for ch in body_ink):
            review.append("未识别到页首图题或栏内小题，请检查续页的阅读起点。")
        if body_ink and max(c["bottom"]-page.bbox[1] for c in body_ink)<.69*h and not any(r.y1>.69*h for _,r in plates):
            review.append("正文页下方留白较多。检查能否合并相邻材料，勿靠放大图表填满。")
    if not lines:
        review.append("无可提取文字。整页图片或文字转曲的栏线与正文需目检。")
    for _, r in plates:
        above = [y for y in ys if y < r.y0-3]
        below = [y for y in ys if y > r.y1+3]
        if (r.height >= .30*h and above and below
                and max(above)-min(above) > 9 and max(below)-min(below) > 9):
            review.append(f"图版上、下均有多行文字，请检查阅读是否被打断（图顶 {r.y0:.1f} pt）。")
        if r.height > .44*h:
            review.append(f"图版占页高 {r.height/h:.1%}，请复核正文空间与图注位置。")

    body_title = any(.085*h < c['top']-page.bbox[1] < .18*h and 16 <= c['size'] <= 24
                     and c['text'].strip() for c in page.chars)
    # A full-width chart title sits above the body rail. Only a heading inside
    # the text field starts an opening, regardless of the size of the exhibit title.
    opens_text = any(start < .18*h for spans in rails.values() for start,_ in spans)
    return dict(page=page.page_number, heading_first=bool(opens_text and not toc and body_title),
                rails_pt=[[round(x,1), round(a,1), round(b,1)]
                          for x, spans in rails.items() for a,b in spans],
                gray_panels_pt=[[round(v,1) for v in r] for r in panels],
                gaps_pt=gaps, plates=[dict(kind=k, box_pt=[round(v,1) for v in r],
                                           height_pct=round(100*r.height/h,1)) for k,r in plates],
                issues=issues, review=review)


def review_sequence(pages):
    """Surface repeated chapter furniture in a long report, not a hard page quota."""
    run=0
    for page in pages:
        run = run+1 if page.get('heading_first') else 0
        if run==3:
            page['review'].append("连续三页从大标题起笔。请对照整册，核实是否把正文续页和图表页都套成章首。")


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("input", metavar="INPUT.pdf")
    cli.add_argument("--strict", action="store_true", help="遇到大灰底或栏线夹图时返回 1")
    args = cli.parse_args()
    try:
        with pdfplumber.open(args.input) as doc:
            pages = []
            for page in doc.pages:
                pages.append(check_page(page))
                page.close()
            if not pages:
                cli.error("需要可读取且未加密的 PDF。")
    except (OSError, RuntimeError, ValueError, PDFException, PdfiumError, pdfplumber.utils.exceptions.PdfminerException) as error:
        cli.error(str(error) or "需要可读取且未加密的 PDF。")
    review_sequence(pages)
    blocked = [p["page"] for p in pages if p["issues"]]
    print(json.dumps(dict(blocked_pages=blocked, pages=pages), ensure_ascii=False, indent=2))
    return int(args.strict and bool(blocked))


if __name__ == "__main__":
    raise SystemExit(main())

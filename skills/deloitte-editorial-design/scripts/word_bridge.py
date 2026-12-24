"""A compact waterfall made from native Word cells. No drawing or font dependency."""
from decimal import Decimal, InvalidOperation, localcontext
from unicodedata import east_asian_width

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def _width(s):
    return sum(1 if east_asian_width(c) in 'FWA' else .59 for c in s)


def _plan(spec):
    if not isinstance(spec, dict):
        raise ValueError('bridge must be an object.')
    for key in ('number', 'title', 'source'):
        v = spec.get(key)
        if not isinstance(v, str) or not v.strip() or '\n' in v:
            raise ValueError('Provide a single-line bridge number, title and source.')
    labels, raw = spec.get('labels'), spec.get('values')
    dp = spec.get('decimals', 0)
    if (not isinstance(labels, list) or not isinstance(raw, list)
            or not 3 <= len(labels) == len(raw) <= 7
            or type(dp) is not int or not 0 <= dp <= 4):
        raise ValueError('Use 3–7 labels and values, with 0–4 decimal places.')
    if _width(spec['number'])*8.5 > 432 or _width(spec['title'])*12.2 > 432 or _width(spec['source'])*8 > 432:
        raise ValueError('Shorten the waterfall title or move source details to the notes.')
    slot = 434 / len(raw)
    if any(not isinstance(x, str) or not x.strip() or '\n' in x or _width(x)*8.5 > slot-3 for x in labels):
        raise ValueError('Use short, nonempty category labels.')
    if any(type(v) not in (float, int) for v in raw):
        raise ValueError('Waterfall inputs must be numeric.')
    with localcontext() as ctx:
        ctx.prec = 36
        values = [Decimal(str(v)) for v in raw]
        quantum = Decimal(1).scaleb(-dp)
        try:
            if any(not v.is_finite() or v != v.quantize(quantum) for v in values):
                raise ValueError('Pass finite values at the stated display precision.')
        except InvalidOperation as exc:
            raise ValueError('Value cannot be rendered at the stated precision.') from exc
        if sum(values[:-1]) != values[-1]:
            raise ValueError('Opening balance plus all changes must equal the closing balance.')
        # Geometry uses the same visible values as the labels. Zero changes have no area.
        bars, balance = [], Decimal(0)
        for i, v in enumerate(values):
            total = i == 0 or i == len(values)-1
            start = Decimal(0) if total else balance
            balance = start + v
            if balance < 0:
                raise ValueError('A negative running balance requires a split-axis chart.')
            sign = '' if total or not v else '+' if v > 0 else '−'
            value = sign + format(abs(v), f',.{dp}f')
            if _width(value)*9.5 > slot*.52-1:
                raise ValueError('Use coarser units or reduce the number of bars.')
            color = '8FC60A' if i == len(values)-1 else '8D9691' if v < 0 else '111213'
            bars.append((max(start, balance), min(start, balance), balance, value, color))
        peak = max(b[0] for b in bars)
        if not peak:
            raise ValueError('Use a sentence or table for a zero-only series.')
        levels = sorted({v for b in bars for v in b[:2]}, reverse=True)
        # Quantize only the coordinates to Word's 1/20 pt grid, never the balances.
        edges = [round(2020*(peak-v)/peak) for v in levels]
        steps = [b-a for a,b in zip(edges, edges[1:])]
        if min(steps) < 12:
            raise ValueError('Two waterfall levels differ by less than 0.6 pt. Combine or tabulate them.')
    return bars, levels, steps


def _fill(cell, color):
    pr = cell._tc.get_or_add_tcPr()
    node = pr.find(qn('w:shd'))
    if node is None:
        node = OxmlElement('w:shd')
        pr.append(node)
    node.set(qn('w:val'), 'clear')
    node.set(qn('w:fill'), color)


def append_bridge(d, pg, even, font, grid, para, text, rule):
    """Add one 462 pt foot exhibit, with zero baseline and direct, signed labels."""
    spec = pg['bridge']
    bars, levels, steps = _plan(spec)
    n, paper = len(bars), 'F1F1F1'
    slot = 434/n
    # Round positions, not each column independently. This preserves 462 pt exactly.
    edges = [round(20*slot*(i+fraction)) for i in range(n) for fraction in (0, .24, .76)]
    widths = [14] + [(b-a)/20 for a,b in zip(edges,edges[1:]+[8680])] + [14]
    # Rows are heading, value headroom, one strip per distinct level, axis, source.
    axis = len(steps)+2
    table = grid(widths, axis+2, indent=69 if even else -9)
    backdrop = OxmlElement('w:shd')
    backdrop.set(qn('w:fill'),paper)
    table._tbl.tblPr.insert_element_before(backdrop, 'w:tblLayout')
    for ri, twips in enumerate([360]+steps, 1):
        row = table.rows[ri]
        row.height, row.height_rule = Pt(twips/20), WD_ROW_HEIGHT_RULE.EXACTLY
    head = table.cell(0, 0).merge(table.cell(0, len(widths)-1))
    text(para(head, 12, 7, 2, left=14, right=14, style='图注'), spec['number'], 8.5, color='515352')
    text(para(head, 17, after=3, left=14, right=14, style='图表题'), spec['title'], 12, True, '0B0D0C')
    for i, (high, low, after, label, color) in enumerate(bars):
        col = 2 + 3*i
        above = table.cell(1, col)
        top = 1 + levels.index(high)
        if top > 1:
            above = above.merge(table.cell(top, col))
        above.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
        text(para(above, 12, after=2.5, align=Align.CENTER), label, 9.5, True, '111213')
        for j in range(top+1, 2+levels.index(low)):
            _fill(table.cell(j, col), color)
        if i < n-1:
            for k in (col+1, col+2):
                link = table.cell(1+levels.index(after), k)
                rule(link, 'bottom', '737A76', 5)
                link._tc.xpath('./w:tcPr/w:tcBorders/w:bottom')[-1].set(qn('w:val'), 'dotted')
        cat = table.cell(axis, col-1).merge(table.cell(axis, col+1))
        rule(cat, 'top', '8E9691', 5)
        text(para(cat, 13, 5, 5, align=Align.CENTER), spec['labels'][i], 8.5, color='292C2A')
    src = table.cell(axis+1, 0).merge(table.cell(axis+1, len(widths)-1))
    text(para(src, 12, 4, 7, left=14, right=14, style='图注'), spec['source'], 8, color='505552', cite=True)
    # Raw cells include vMerge continuation cells, which table.cell aliases to the head.
    for tc in table._tbl.xpath('./w:tr/w:tc'):
        pr = tc.get_or_add_tcPr()
        if pr.find(qn('w:shd')) is None:
            shade = OxmlElement('w:shd')
            shade.set(qn('w:fill'), paper)
            pr.append(shade)
        for paragraph in tc.xpath('./w:p[not(w:r) and not(w:hyperlink)]'):
            ppr = paragraph.get_or_add_pPr()
            spacing = OxmlElement('w:spacing')
            for key, value in [('before', '0'), ('after', '0'), ('line', '1'), ('lineRule', 'exact')]:
                spacing.set(qn('w:'+key), value)
            ppr.append(spacing)

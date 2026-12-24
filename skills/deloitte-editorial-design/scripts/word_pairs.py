"""A shared-scale pair of horizontal bars per category, built from editable Word cells."""
from decimal import Decimal, InvalidOperation
from unicodedata import east_asian_width

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as V, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def _width(label, size):
    return size * sum(1 if east_asian_width(ch) in 'FWA' or ch in '%MW' else .6 for ch in label)


def _labels(names, width, size, lines):
    for name in names:
        if not isinstance(name, str) or any(c in name for c in '\t\r'):
            raise ValueError('Use plain text labels for paired bars.')
        parts = name.split('\n')
        if len(parts) > lines or any(not p.strip() or _width(p, size) > width for p in parts):
            raise ValueError('Shorten the label. Group names allow two lines, series names one.')
    if len({''.join(n.split()) for n in names}) != len(names):
        raise ValueError('Supply distinct groups and distinct series names.')


def _plan(spec):
    if not isinstance(spec, dict) or spec.get('kind') != 'pairs':
        raise ValueError('Expected a pairs figure.')
    groups, series = spec.get('groups'), spec.get('series')
    if not isinstance(groups, list) or len(groups) not in (2, 3):
        raise ValueError('Use two or three groups of paired bars.')
    if (not isinstance(series, list) or len(series) != 2 or
            not all(isinstance(s, dict) and set(s) == {'name','values'} for s in series)):
        raise ValueError('Use two series on one scale.')
    _labels(groups, 84, 11.3, 2)
    _labels([s.get('name') for s in series], 52, 9.7, 1)
    dp, suffix = spec.get('decimals', 1), spec.get('suffix', '')
    if type(dp) is not int or not 0 <= dp <= 4:
        raise ValueError('Use 0–4 decimal places for paired bars.')
    if not isinstance(suffix, str) or any(c in suffix for c in '\t\r\n'):
        raise ValueError('Use a short, single-line suffix for paired bars.')
    values, labels = [], []
    for i, s in enumerate(series):
        raw = s.get('values')
        if not isinstance(raw, list) or len(raw) != len(groups) or any(type(v) not in (int, float) for v in raw):
            raise ValueError('Supply one numeric value per group in each series.')
        row = [Decimal(str(v)) for v in raw]
        if any(not v.is_finite() or v < 0 for v in row):
            raise ValueError('Paired bars need finite, nonnegative values. Use a diverging plot for signed changes.')
        try:
            if any(v.quantize(Decimal(1).scaleb(-dp)) != v for v in row):
                raise ValueError('Choose decimals that preserve the original values.')
        except InvalidOperation as error:
            raise ValueError('The values exceed the available print precision.') from error
        values.append(row)
        labels.append([format(v if v else Decimal(0), f',.{dp}f') + suffix for v in row])
    peak = max(max(row) for row in values)
    if not peak:
        raise ValueError('All bars are zero. Use a short table or a sentence.')
    # Preserve the same ratio across all groups, leaving space for the longest number.
    reserve = max(_width(label, 14 if i else 11.6) for i, row in enumerate(labels) for label in row)
    span = min(305, int(346 - reserve - 10))
    if span < 230:
        raise ValueError('Move the unit to the heading or use shorter values.')
    # Round only the geometry to Word twips. A measured zero has no coloured mark.
    lengths = [[round(v * span * 20 / peak) for v in row] for row in values]
    if any(v and length < 20 for row, sizes in zip(values, lengths) for v, length in zip(row, sizes)):
        raise ValueError('A nonzero paired bar is narrower than 1 pt. Change the comparison or use a table.')
    return labels, lengths


def _shade(props, color):
    fill = OxmlElement('w:shd')
    fill.set(qn('w:val'), 'clear')
    fill.set(qn('w:fill'), color)
    props.insert_element_before(fill, 'w:tabs', 'w:spacing', 'w:ind', 'w:vAlign')


def append_pairs(pg, grid, para, text, rule):
    """Draw a 540 × 201 pt plot. The caller owns the heading and source."""
    spec = pg['main_chart']
    labels, lengths = _plan(spec)
    groups = spec['groups']
    # Make each bar end a column boundary. Merge across unused boundaries in each row.
    cuts = sorted({0, 346 * 20, *lengths[0], *lengths[1]})
    widths = [18, 90, 68] + [(b - a) / 20 for a, b in zip(cuts, cuts[1:])] + [18]
    table = grid(widths, 4 * len(groups), indent=0)
    line = 28 if len(groups) == 2 else 24
    for i, group in enumerate(groups):
        base = i * 4
        top, bottom = ((24.5, 20) if i == 0 else (20, 24.5)) if len(groups) == 2 else (9.5, 9.5)
        for j, h in enumerate((top, line, line, bottom)):
            row = table.rows[base+j]
            row.height, row.height_rule = Pt(h), WD_ROW_HEIGHT_RULE.EXACTLY
            if j in (0, 3):
                cells = row.cells
                space = cells[1].merge(cells[-2])
                if j == 3 and i < len(groups) - 1:
                    rule(space, 'bottom', 'C9CECA', 4)
        heading = table.cell(base+1, 1).merge(table.cell(base+2, 1))
        heading.vertical_alignment = V.CENTER
        text(para(heading, 17, left=2), group, 11.3, True, '111412')
        for j, series in enumerate(spec['series']):
            cells = table.rows[base+1+j].cells
            cells[2].vertical_alignment = V.CENTER
            text(para(cells[2], 15, align=A.RIGHT, right=14), series['name'],
                 9.7, bool(j), '111412' if j else '555B57')
            split = 3 + cuts.index(lengths[j][i])
            if split > 3:
                bar = cells[3].merge(cells[split-1]) if split > 4 else cells[3]
                bar.vertical_alignment = V.CENTER
                p = para(bar, 14 if j else 11)
                _shade(p._p.get_or_add_pPr(), '8DC70A' if j else '525956')
                text(p, ' ', 1)
            end = cells[split].merge(cells[-2]) if split < len(cells)-2 else cells[split]
            end.vertical_alignment = V.CENTER
            text(para(end, 18, left=8), labels[j][i], 14 if j else 11.6,
                 bool(j), '111412' if j else '474E4A')
    for tc in table._tbl.xpath('./w:tr/w:tc'):
        _shade(tc.get_or_add_tcPr(), 'F3F4F2')
    return table

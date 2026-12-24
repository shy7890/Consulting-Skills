"""A leading, white-paper figure with an editable takeaway, trend and short table."""
import math
from unicodedata import east_asian_width

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from word_series import draw_plot


def _width(value, size):
    # Estimate unbroken label width. The rendered page remains authoritative.
    return sum(1 if east_asian_width(c) in 'FWA' else .59 for c in value) * size


def _line(value, name, empty=False):
    if (not isinstance(value, str) or not (empty or value.strip())
            or any(c in value for c in '\n\r\t')):
        raise ValueError(f'Supply one short line for {name}.')
    return value.strip()


def append_spread(d, pg, font, grid, para, text, rule):
    """Render the figure only. report.py owns the book head, gap and body."""
    if pg.get('layout') != 'exhibit' or pg.get('width', 540) != 540:
        raise ValueError('A key_stat spread needs an explicit full-width exhibit.')
    if any(pg.get(k) for k in ('lead', 'figure', 'process', 'number', 'caption', 'source')):
        raise ValueError('Use chart.number, chart.title and chart.source for the whole spread.')
    key, chart, rows = (pg.get(k) for k in ('key_stat', 'chart', 'table'))
    if not isinstance(key, dict) or not isinstance(chart, dict):
        raise ValueError('Supply a key_stat object and a native chart.')
    value = _line(key.get('value'), 'key_stat.value')
    unit = _line(key.get('unit', ''), 'key_stat.unit', empty=True)
    label = _line(key.get('label'), 'key_stat.label')
    note = _line(key.get('note'), 'key_stat.note')
    if (_width(value, 30) + _width(unit, 11) + 5 > 141
            or _width(label, 10.5) > 141 or _width(note, 8.5) > 141):
        raise ValueError('Shorten the key_stat labels or move context to the body.')
    if (not isinstance(rows, list) or not 3 <= len(rows) <= 5
            or not isinstance(rows[0], list) or not 2 <= len(rows[0]) <= 6
            or not all(isinstance(row, list) and len(row)==len(rows[0]) for row in rows)):
        raise ValueError('Use a complete 2–6 column table with 3–5 rows including its header.')
    n = len(rows[0])
    widths = pg.get('widths', [180] + [360/(n-1)]*(n-1))
    if (not isinstance(widths, list) or len(widths)!=n
            or not all(type(x) in (float,int) and math.isfinite(x) and x>0 for x in widths)
            or abs(sum(widths)-540) > .1):
        raise ValueError('Use positive widths totaling 540 pt for the spread table.')
    numeric = pg.get('numeric', list(range(1,n)))
    if not isinstance(numeric,list) or any(type(j)!=int or not 0<=j<n for j in numeric):
        raise ValueError('Check numeric column indexes.')
    height = chart.get('height', 142)
    if (type(height) not in (int,float) or not 124 <= height <= 168
            or 66 + height + 21*len(rows) > 332):
        raise ValueError('Use a shallower plot or move table detail to another page.')
    for field in ('number','title','source'):
        _line(chart.get(field), 'chart.'+field)

    # Keep chart and summary on the same row. Only the table carries horizontal rules.
    text(para(line=12,after=2,style='图注'),chart['number'],8.5,color='535854')
    text(para(line=18,after=6,style='图表题'),chart['title'],12.5,True,'111111')
    pair = grid([153,387],indent=0)
    key_cell = pair.cell(0,0)
    key_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = para(key_cell,36,after=3,left=2)
    text(p,value,30,True,'608900')
    if unit:
        text(p,' '+unit,11,True,'608900')
    text(para(key_cell,15,after=2,left=2),label,10.5,True,'111111')
    text(para(key_cell,13,after=6,left=2),note,8.5,color='555B57')
    plot = para(pair.cell(0,1),1,after=3)
    plot.paragraph_format.line_spacing = 1.
    draw_plot(d, {**pg,'chart':{**chart,'height':height}}, 387, font, plot, paper=True)

    table = grid(widths,len(rows),indent=0)
    for i,row in enumerate(rows):
        for j,entry in enumerate(row):
            cell = table.cell(i,j)
            if i == 0:
                rule(cell,'top','222522',6)
            edge = i in (0,len(rows)-1)
            rule(cell,'bottom','252925' if edge else 'C5CAC6',6 if edge else 4)
            align = A.RIGHT if j in numeric else A.LEFT
            p = para(cell,13,4,4,align,2 if j==0 else 4,2 if j==n-1 else 4)
            text(p,entry,9.25 if not i else 9.5,not i or (j==0 and pg.get('stub',True)),'171A18')
    text(para(line=12,before=6,style='图注'),chart['source'],8.2,color='505552',cite=True)

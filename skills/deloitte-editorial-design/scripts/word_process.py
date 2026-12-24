"""A short, editable sequence on unshaded paper. Used by report.py."""
from unicodedata import east_asian_width


def _em(s):
    return sum(1 if east_asian_width(c) in 'FWA' else .59 for c in s)


def append_process(pg, even, grid, para, text, rule):
    items = pg['process']
    if not isinstance(items, list) or not 2 <= len(items) <= 4:
        raise ValueError('Use two to four sequential events. Describe branches in prose.')
    focus = pg.get('focus')
    if focus is not None and (type(focus) is not int or not 0 <= focus < len(items)):
        raise ValueError('focus must be the zero-based index of one event')
    gap, n = 14.4, len(items)
    w = (447.6 - (n-1)*gap)/n
    for event in items:
        if not isinstance(event, dict) or set(event) != {'label', 'title', 'detail'}:
            raise ValueError('Each event needs label, title and detail.')
        for key, size, lines in [('label', 17, 1), ('title', 10.5, 1), ('detail', 9.5, 3)]:
            v = event[key]
            if not isinstance(v, str) or not v.strip() or '\n' in v or _em(v)*size > w*lines:
                raise ValueError(f'Reflow process {key} into the body. Do not shrink the type.')
    start = 92.4 if even else 0
    # The gaps are actual columns. Adjacent stages never share a box or an arrow.
    table = grid([w,gap]*(n-1)+[w], rows=3, indent=start)
    last = 2*n-2
    cap = table.cell(0,0).merge(table.cell(0,last))
    text(para(cap, 18, after=11, style='图表题'), pg['caption'], 12, True, cite=True)
    for i, item in enumerate(items):
        c = table.cell(1,2*i)
        strong = i == focus
        rule(c, 'top', '83B800' if strong else '555A56', 12 if strong else 5)
        text(para(c,24,7,4), item['label'],17,True,'537A00' if strong else '121513')
        text(para(c,16,after=3),item['title'],10.5,True)
        text(para(c,14,after=6),item['detail'],9.5,color='414642',cite=True)
    src = table.cell(2,0).merge(table.cell(2,last))
    text(para(src,13,5,style='图注'),pg['source'],8.4,color='505552',cite=True)

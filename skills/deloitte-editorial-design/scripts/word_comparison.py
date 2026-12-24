"""Two-period measurements and a diverging change graph in a compact Word figure."""
from decimal import Decimal, InvalidOperation
from math import isfinite
import re
from unicodedata import east_asian_width

from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def _check_label(text, width, size):
    if not isinstance(text, str) or not text.strip() or '\n' in text:
        raise ValueError('Supply a nonempty, single-line comparison label.')
    if sum(1 if east_asian_width(x) in 'FWA' else .6 for x in text)*size > width:
        raise ValueError('Reflow long comparison label: ' + text)


def prepare(data):
    if not isinstance(data, dict):
        raise ValueError('comparison must be an object')
    dp = data.get('decimals', 0)
    if type(dp) is not int or not 0 <= dp <= 3:
        raise ValueError('comparison decimals must be between 0 and 3.')
    rows, names = data.get('rows'), data.get('columns')
    if not isinstance(rows, list) or not 2 <= len(rows) <= 5:
        raise ValueError('Use 2–5 comparable detail rows. The optional total is calculated separately.')
    if not isinstance(names, list) or len(names)!=3 or names[1]==names[2]:
        raise ValueError('Supply row, base period and comparison period names.')
    for n,w in zip(names,[113,51,51]):
        _check_label(n,w,8.4)
    for key, w, size in [('title',429,12), ('number',120,8), ('source',430,7.7)]:
        _check_label(data.get(key),w,size)
    focus = data.get('highlight')
    if focus is not None and (type(focus) is not int or not 0<=focus<len(rows)):
        raise ValueError('comparison highlight must identify a detail row.')
    if 'total' in data:
        _check_label(data['total'],110,9.3)
        if len(rows)>4:
            raise ValueError('Use at most four detail rows with a total.')
    detail = []
    for row in rows:
        if not isinstance(row,list) or len(row)!=3:
            raise ValueError('Each row must be [label, before, after].')
        name, a, b = row
        _check_label(name,110,9.4)
        if name in [item[0] for item in detail] or name==data.get('total'):
            raise ValueError('Use distinct comparison labels.')
        try:
            a,b=Decimal(str(a)), Decimal(str(b))
            if any(not v.is_finite() or v.quantize(Decimal(1).scaleb(-dp))!=v for v in (a,b)):
                raise ValueError('Choose decimals that preserve the original values.')
        except InvalidOperation:
            raise ValueError('Use finite numbers without thousands separators.') from None
        detail.append((name,a,b,b-a))
    return detail


def fill(pr, color):
    bg=OxmlElement('w:shd')
    bg.set(qn('w:val'),'clear')
    bg.set(qn('w:fill'),color)
    pr.append(bg)


def append_comparison(pg, even, grid, para, text, rule):
    data=pg['comparison']
    rows=prepare(data)
    dp=data.get('decimals',0)
    def fmt(x,sign=False):
        out=format(x, f',.{dp}f').replace('-','−')
        return ('+' if sign and x>0 else '')+out
    pos=max([x[3] for x in rows]+[Decimal(0)])
    neg=max([-x[3] for x in rows]+[Decimal(0)])
    if pos+neg==0:
        raise ValueError('All differences are zero. Use a simple value table.')
    # A shared scale. Reserve room for both headings without changing bar length ratios.
    plot=153
    left=max(45,min(108,round(plot*float(neg/(pos+neg)),1)))
    right=plot-left
    scale=min((w-5)/float(v) for w,v in ((left,neg),(right,pos)) if v)
    if any(0<abs(float(r[3]))*scale<.5 for r in rows):
        raise ValueError('A change would disappear at print size. Select another scale or figure.')
    if 'total' in data:
        rows.append((data['total'], *(sum(row[i] for row in rows) for i in range(1,4))))
    widths=[14,113,52,52,10,left,right,54,14]
    assert abs(sum(widths)-462)<.01
    n=len(rows)
    t=grid(widths,n+3,indent=69 if even else -9)
    head=t.cell(0,0).merge(t.cell(0,8))
    text(para(head,12,7,1.5,left=14,style='图注'),data['number'],8.4,color='565957')
    text(para(head,17,after=6,left=14,style='图表题'),data['title'],12.2,True,'101110',cite=True)
    def label(cell, value, size, bold, height, align=A.LEFT, color='161817', right=0):
        _check_label(value,cell.width.pt-right+0.1,size)
        line=min(14,height)
        text(para(cell,line,(height-line)/2,(height-line)/2,align=align,right=right),value,size,bold,color)
    a,b,c=data['columns']
    labels=[a,b,c,None,data.get('negative','减少'),data.get('positive','增加'),data.get('change','变动')]
    for j, value in enumerate(labels,1):
        cell=t.cell(1,j)
        if value:
            label(cell,value,8.3,True,19,A.CENTER if j in (5,6) else A.LEFT if j==1 else A.RIGHT,'505553')
        rule(cell,'bottom','343735',6)
    h=min(30,124/n)
    for i,(name,old,new,delta) in enumerate(rows):
        total=i==n-1 and 'total' in data
        hi=i==data.get('highlight')
        cells=t.rows[i+2].cells
        for j in range(1,8):
            if total:rule(cells[j],'top','666B66',5)
            if i==n-1:rule(cells[j],'bottom','353735',6)
        label(cells[1],name,9.4,True,h)
        label(cells[2],fmt(old),9.4,total,h,A.RIGHT)
        label(cells[3],fmt(new),9.4,True,h,A.RIGHT)
        label(cells[7],fmt(delta,True),9.6,True,h,A.RIGHT,'527B00' if hi else '101110')
        for j in (0,4,8):para(cells[j],1)
        if total:
            merged=cells[5].merge(cells[6])
            label(merged,data.get('total_label','合计变动'),8.4,False,h,A.CENTER,'555B56')
            continue
        rule(cells[5],'right','868C87',5)
        for j in (5,6):
            if not delta or (j==5)!=(delta<0):
                para(cells[j],1)
                continue
            gap=widths[j]-abs(float(delta))*scale
            # Blank lines isolate the bar from its neighbours. Indents encode magnitude.
            para(cells[j],(h-9)/2).add_run(' ')
            p=para(cells[j],9,left=gap if j==5 else 0,right=gap if j==6 else 0)
            fill(p._p.get_or_add_pPr(),'8DC60A' if hi else '131614')
            text(p,' ',1)
            text(para(cells[j],(h-9)/2),' ',1)
    footer=t.cell(n+2,0).merge(t.cell(n+2,8))
    text(para(footer,12,7,7,left=14,right=12,style='图注'),data['source'],7.7,color='484C49',cite=True)
    for c in t._tbl.xpath('.//w:tc'):
        fill(c.get_or_add_tcPr(),'F2F3F2')


def from_change_table(pg):
    """Recognise only unambiguous, additive before/after/delta tables. Leave others intact."""
    if pg.get('table_only') or pg.get('layout') in ('exhibit','text') or pg.get('bottom') is False:
        return None
    if (pg.get('width',462)!=462 or pg.get('shade') or not pg.get('stub',True)
            or pg.get('numeric',[1,2,3])!=[1,2,3]):
        return None
    if 'widths' in pg:
        widths=pg['widths']
        if (not isinstance(widths,list) or len(widths)!=4
                or not all(type(w) in (int,float) and isfinite(w) and w>0 for w in widths)
                or abs(sum(widths)-447.6)>.1):
            return None
    if any(k in pg for k in ('chart','process','figure','number','key_stat','comparison','bridge','total_row')):
        return None
    table=pg.get('table')
    if (not isinstance(table,list) or not 3<=len(table)<=6 or
            any(not isinstance(r,list) or len(r)!=4 for r in table)):
        return None
    head=table[0]
    if not all(isinstance(v,str) and v.strip() for v in head):
        return None
    delta_label=head[-1]
    if delta_label not in ('增减','增减额','增减量','变化','变动','净变化','差额','变动额',
                            head[2]+'较'+head[1],head[2]+'减'+head[1]):
        return None
    cap=pg.get('caption','')
    if not isinstance(cap,str):
        return None
    match=re.fullmatch(r'((?:图表|表|图)\s*[0-9一二三四五六七八九十]+)\s+(.+)',cap)
    labels=[r[0] for r in table[1:]]
    if not match or not pg.get('source') or not all(isinstance(x,str) for x in labels):
        return None
    if any(re.search(r'[%％‰率]|平均|占比|指数|得分|倍数|百分[比点]',x) for x in [cap,*head,*labels]):
        return None
    # Numbers from unrelated measures may happen to add up. Require a shared unit.
    unit_pattern=r'[（(]([^（）()]+)[）)]'
    unit=re.search(unit_pattern+r'(?:\s*\[[0-9, ]+\])?$',cap)
    if not unit or any(u.strip()!=unit[1].strip() for label in [*head,*labels]
                       for u in re.findall(unit_pattern,label)):
        return None
    parsed=[]
    for row in table[1:]:
        numbers=[str(v).replace('−','-') for v in row[1:]]
        if not all(re.fullmatch(r'[+-]?(?:0|[1-9][0-9]{0,5})',v) for v in numbers):
            return None
        before,after,delta=map(int,numbers)
        if after-before!=delta:
            return None
        parsed.append([row[0],before,after])
    result={'number':match[1],'title':match[2],'columns':head[:3],
            'rows':parsed,'source':pg['source'],'change':delta_label if len(delta_label)<=5 else '净变化'}
    if parsed[-1][0].strip().endswith(('合计','总计')):
        total=parsed.pop()
        if len(parsed)<2 or any(sum(r[i] for r in parsed)!=total[i] for i in (1,2)):
            return None
        result['total']=total[0]
        result['total_label']=delta_label if len(delta_label)>5 else '合计变动'
    elif len(delta_label)>5:
        return None
    if any(re.search(r'合计|总计|小计',r[0]) for r in parsed):
        return None
    changes=[r[2]-r[1] for r in parsed]
    if not min(changes)<0<max(changes):
        return None
    minority=[i for i,v in enumerate(changes) if v * sum(changes)<0]
    if 'total' in result and len(minority)==1:
        result['highlight']=minority[0]
    try:
        prepare(result)
        if max(map(abs,changes))>70*min(abs(x) for x in changes if x):
            return None
    except (ValueError, TypeError):
        return None
    return result

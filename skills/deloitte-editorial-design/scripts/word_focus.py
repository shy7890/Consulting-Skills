"""A white heading, one shallow plot, then the source and a continuous text field."""
from copy import deepcopy
from decimal import Decimal
from math import isfinite
from unicodedata import east_asian_width
from docx.enum.text import WD_TAB_ALIGNMENT as TAB
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree as ET


def _width(value, size, limit, name):
    if not isinstance(value, str) or not value.strip() or any(ch in value for ch in '\r\n\t'):
        raise ValueError(f'Provide a single nonempty line for {name}.')
    w = sum(1 if east_asian_width(ch) in 'FWA' or ch in '%MW' else .59 for ch in value) * size
    if w > limit:
        raise ValueError(f'Shorten {name} or move detail into the text.')
    return w


def _trend(spec):
    periods, series = spec.get('periods'), spec.get('series')
    if not isinstance(periods, list) or not 3 <= len(periods) <= 8:
        raise ValueError('Use 3–8 chronological, evenly spaced periods.')
    if not isinstance(series, list) or not 1 <= len(series) <= 2:
        raise ValueError('Use one or two series with the same unit.')
    dp, suffix = spec.get('decimals', 1), spec.get('suffix', '')
    if type(dp) is not int or not 0 <= dp <= 4 or not isinstance(suffix, str) or any(
            ch in suffix for ch in '"\r\n\t'):
        raise ValueError('Check trend decimals and suffix.')
    span = min(65, 340/(len(periods)-1))
    for p in periods:
        _width(p,9.5,span,'period')
    if len(set(p.strip() for p in periods)) != len(periods):
        raise ValueError('Use distinct periods.')
    values = []
    for row in series:
        if not isinstance(row,dict) or set(row) != {'name','values'}:
            raise ValueError('Each trend series needs only name and values.')
        _width(row['name'],10.5,110,'series name')
        nums = row['values']
        if not isinstance(nums,list) or len(nums)!=len(periods):
            raise ValueError('Supply every observation. Do not join missing data.')
        for value in nums:
            if (type(value) not in (float,int) or abs(value)>10**14 or not isfinite(value)
                    or Decimal(str(value)) != Decimal(format(value,f'.{dp}f'))):
                raise ValueError('Use finite numbers and decimals that preserve all values.')
            _width(format(value,f'.{dp}f')+suffix,11,span,'data label')
        values.extend(nums)
    lo,hi = min(values),max(values)
    delta = hi-lo or max(abs(lo)*.1,1)
    return dict(spec,ticks=[lo-.32*delta,hi+.32*delta],decimals=dp,suffix=suffix)


def configure_series(opt, spec, index):
    col = ('#111412','#474E4A')[index]
    opt['line']={'color':col,'width':1.55 if index else 1.85}
    if index:
        opt['line']['dash_type']='dash'
    opt['marker'].update(size=6,fill={'color':col})
    lab=opt['data_labels']
    lab['font'].update(size=11,color=col)
    lab['custom']=[]
    for j,v in enumerate(spec['series'][index]['values']):
        other=spec['series'][1-index]['values'][j] if len(spec['series'])==2 else v
        pos='above' if v>other or (v==other and index==0) else 'below'
        if j==len(spec['periods'])-1:
            lab['custom'].append({'position':pos,'font':{'name':'Arial','size':13,'bold':True,'color':'#577E00'}})
        else:
            lab['custom'].append({'position':pos})


def configure_plot(chart, spec, axis, surface):
    low,high=spec['ticks']
    chart.set_legend({'none':True})
    chart.set_size({'width':556,'height':268})
    chart.set_plotarea({**surface,'layout':{'x':.096,'y':.025,'width':.846,'height':.80}})
    chart.set_x_axis({**axis,'position_axis':'on_tick','label_position':'low',
                      'num_font':{**axis['num_font'],'size':9.5}})
    chart.set_y_axis({**axis,'min':low,'max':high,'label_position':'none',
                      'major_gridlines':{'visible':False}})
    if len(spec['series'])==2:
        chart.set_high_low_lines({'line':{'color':'#C9CECA','width':.5}})


def endpoint_labels(tree, ns, spec):
    """Colour only the final observation. Word labels stay bound to the data."""
    def tag(n):return '{'+ns['c']+'}'+n
    last=len(spec['periods'])-1
    for i,ser in enumerate(tree.findall('.//c:lineChart/c:ser',ns)):
        pt=ET.Element(tag('dPt'))
        ET.SubElement(pt,tag('idx'),val=str(last))
        marker=ET.SubElement(pt,tag('marker'))
        ET.SubElement(marker,tag('symbol'),val=('circle','square')[i])
        ET.SubElement(marker,tag('size'),val='8')
        props=ET.SubElement(marker,tag('spPr'))
        a='{'+ns['a']+'}'
        ET.SubElement(ET.SubElement(props,a+'solidFill'),a+'srgbClr',val='8DC70A')
        ET.SubElement(ET.SubElement(ET.SubElement(props,a+'ln',w='3200'),a+'solidFill'),a+'srgbClr',val='8DC70A')
        ser.insert(ser.index(ser.find(tag('dLbls'))),pt)
        # dPt/spPr also changes the preceding line segment in Word. Keep colour
        # on the marker only. The final label has its own font, so Word needs
        # an explicit number format there as well as on the parent label group.
        labels=ser.find(tag('dLbls'))
        for label in labels.findall(tag('dLbl')):
            label.insert(2,deepcopy(labels.find(tag('numFmt'))))


def _draw_trend(doc, pg, chart, font, grid, para, text):
    from word_series import draw_plot
    # Reserve the margin for live Word text. Some renderers split long CJK series
    # names into three lines when the name and the value share a native label.
    strip=grid([417,123],indent=0)
    plot,names=strip.rows[0].cells
    for cell in (plot,names):
        shade=OxmlElement('w:shd')
        shade.set(qn('w:fill'),'F3F4F2')
        cell._tc.get_or_add_tcPr().append(shade)
    p=para(plot,line=1)
    p.paragraph_format.line_spacing=1.
    draw_plot(doc,{**pg,'chart':chart},417,font,p,feature=True)
    lo,hi=chart['ticks']
    rows=sorted([(201*(.025+.8*(hi-a['values'][-1])/(hi-lo)),i,a['name'])
                 for i,a in enumerate(chart['series'])])
    close=len(rows)==2 and rows[1][0]-rows[0][0]<24
    if close:
        middle=(rows[0][0]+rows[1][0])/2
        rows=[(middle-12+24*j,i,name) for j,(_,i,name) in enumerate(rows)]
    end=0
    for y,i,name in rows:
        ln=para(names,14,before=max(0,y-7-end),left=1)
        if close:
            text(ln,('●  ','■  ')[i],7.5,True,'474E4A')
        text(ln,name,10,True,'474E4A' if i else '111412')
        end=y+7


def append_main_chart(doc, pg, font, grid, para, text, rule):
    s=pg['main_chart']
    kind=s['kind']
    fields={'number','title','scope','source','kind','series','decimals','suffix',
            'groups' if kind=='pairs' else 'periods'}
    if set(s)-fields:
        raise ValueError('Unsupported main_chart field(s): '+', '.join(sorted(set(s)-fields)))
    for k,size,limit in [('number',8.5,180),('source',8.25,536)]:
        _width(s.get(k),size,limit,k)
    scope_width=_width(s.get('scope'),9,210,'scope')
    _width(s.get('title'),17.5,522-scope_width,'main_chart title')
    text(para(line=12,after=2,style='图注'),s['number'],8.5,color='555B57')
    p=para(line=25,after=10,style='图表题')
    p.paragraph_format.tab_stops.add_tab_stop(Pt(539),TAB.RIGHT)
    text(p,s['title'],17.5,True,'111412',cite=True)
    text(p,'\t'+s['scope'],9,False,'555B57')
    if kind=='pairs':
        from word_pairs import append_pairs
        append_pairs(pg,grid,para,text,rule)
    else:
        _draw_trend(doc, pg, _trend(s), font, grid, para, text)
    text(para(line=13,before=8,after=3,style='图注'),s['source'],8.25,color='555B57',cite=True)

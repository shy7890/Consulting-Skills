"""Embed a compact native Word line chart and a data snapshot. Called by report.py."""
import io
import math
import re
import zipfile
from decimal import Decimal
from unicodedata import normalize
from xml.sax.saxutils import quoteattr

import xlsxwriter
from lxml import etree as ET
from docx.oxml import parse_xml
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.shared import Pt


def _finite(value):
    # In Python, bool is a subclass of int. Excel stores it as a different type.
    try:
        return type(value) in (int, float) and math.isfinite(value)
    except OverflowError:
        return False


def _check_periods(labels):
    if not isinstance(labels, list) or not 3 <= len(labels) <= 8:
        raise ValueError('Supply 3–8 periods as an array.')
    keys, years = set(), []
    for label in labels:
        if _finite(label):
            key = str(int(label)) if int(label) == label else str(label)
        elif isinstance(label, str) and label.strip() and not any(c in label for c in '\r\n\t'):
            key = ' '.join(normalize('NFKC', label).split()).casefold()
        else:
            raise ValueError('Each period needs a nonempty label or a finite number.')
        # Only infer calendar spacing for annual labels. Times, quarters and
        # other category names retain their original spelling and order.
        year = re.fullmatch(r'(?:fy\s*)?((?:18|19|20|21)\d{2})(?:\s*年(?:度)?)?', key)
        if year:
            key = year.group(1)
            years.append(int(key))
        if key in keys:
            raise ValueError('Use distinct periods. A period is repeated: ' + key)
        keys.add(key)
    if len(years) == len(labels):
        for before, after in zip(years, years[1:]):
            if after != before + 1:
                raise ValueError('Annual periods must be consecutive and increasing. '
                                 f'Expected {before + 1} after {before}, got {after}. '
                                 'Use a table for missing observations.')


def draw_plot(document, pg, width, font, paragraph, *, paper=False, compact=False, feature=False):
    """Put only the native plot in a paragraph, retaining the document's workbook relationship."""
    s = pg['chart']
    labels, series, ticks = s.get('periods'), s.get('series'), s.get('ticks')
    _check_periods(labels)
    if (not isinstance(series, list) or not 1 <= len(series) <= 2 or
            not all(isinstance(a, dict) for a in series)):
        raise ValueError('Supply one or two chart series.')
    if (not isinstance(ticks, list) or not 2 <= len(ticks) <= 7 or
            not all(map(_finite, ticks))):
        raise ValueError('Supply 2–7 finite numeric ticks.')
    names = [a.get('name') for a in series]
    if not all(isinstance(n,str) and n.strip() for n in names) or len(set(n.strip() for n in names)) != len(names):
        raise ValueError('Use distinct nonempty series names')
    if 'show' in s and (not isinstance(s['show'],list) or
                        not all(type(i) is int and 0 <= i < len(labels) for i in s['show'])):
        raise ValueError('Label index out of range')
    step = ticks[1]-ticks[0]
    if (not _finite(step) or any(y <= x for x, y in zip(ticks, ticks[1:])) or
            not all(math.isclose(x, ticks[0]+i*step, abs_tol=1e-8) for i,x in enumerate(ticks))):
        raise ValueError('Use an increasing axis with a constant step')
    decimals = s.get('decimals', 1)
    suffix = s.get('suffix', '')
    if (type(decimals) is not int or not 0 <= decimals <= 5 or
            not isinstance(suffix, str) or any(c in suffix for c in '"\r\n\t')):
        raise ValueError('Check decimals and suffix')
    for a in series:
        values = a.get('values')
        if (not isinstance(values, list) or len(values) != len(labels) or
                any(not _finite(v) or not ticks[0] <= v <= ticks[-1] for v in values)):
            raise ValueError('Out-of-range or missing data')
        if any(Decimal(str(v)) != Decimal(format(v, f'.{decimals}f')) for v in values):
            raise ValueError('Choose decimals that preserve the original values.')
    if any(not s.get(k,'').strip() for k in ('number','title','source')):
        raise ValueError('Number, chart title and source are required')
    # Values are in display units. A quoted % is a literal suffix, not a second conversion.
    fmt=('0' if not decimals else '0.'+'0'*decimals)+('"'+suffix+'"' if suffix else '')
    buf=io.BytesIO()
    book=xlsxwriter.Workbook(buf,{'in_memory':True,'strings_to_formulas':False,'strings_to_urls':False})
    sheet=book.add_worksheet('Data')
    sheet.set_column('A:D',17)
    sheet.write_row(0,0,['期间']+[a['name'] for a in series])
    sheet.write_column(1,0,labels)
    sheet.write_string(len(labels)+3,0,s['source'])
    if feature:
        sheet.write_string(len(labels)+2,0,s['scope'])
        sheet.set_column('A:C',22)
        sheet.write_row(0,0,['期间']+names,book.add_format({'bold':True,'align':'center','font_name':font}))
    ch=book.add_chart({'type':'line'})
    tint='FFFFFF' if paper else 'F1F1F1'
    if feature:
        from word_focus import configure_plot, configure_series
        tint='F3F4F2'
    for i,a in enumerate(series):
        sheet.write_column(1,i+1,a['values'])
        color=a.get('color',('#151515','#6C9900')[i])
        opt={'name':['Data',0,i+1],'categories':['Data',1,0,len(labels),0],
             'values':['Data',1,i+1,len(labels),i+1],
             'line':{'color':color,'width':1.45},'smooth':False,
             'marker':{'type':['circle','square'][i],'size':5,'border':{'none':True},'fill':{'color':color}}}
        if a.get('show',True):
            labs={'value':True,'position':'above','num_format':fmt,'font':{'name':'Arial','size':9,'color':'#151515','bold':True}}
            points=[]
            for j,v in enumerate(a['values']):
                if j not in s.get('show',range(len(labels))):
                    points.append({'delete':True})
                elif len(series)==2:
                    other=series[1-i]['values'][j]
                    points.append({'position':'above' if v>other or (v==other and not i) else 'below'})
                else:
                    points.append(None)
            labs['custom']=points
            opt['data_labels']=labs
        if feature:
            configure_series(opt, s, i)
        ch.add_series(opt)
    surface={'border':{'none':True},'fill':{'color':'#'+tint}}
    ch.set_chartarea(surface)
    ch.set_plotarea(surface)
    face={'name':font,'size':8.5,'color':'#454545'}
    axis={'num_font':face,'line':{'none':True},'major_tick_mark':'none','minor_tick_mark':'none'}
    ch.set_x_axis(axis)
    ch.set_y_axis({**axis,'min':ticks[0],'max':ticks[-1],'major_unit':step,'num_format':s.get('axisFormat',fmt),
                  'major_gridlines':{'visible':True,'line':{'color':'#CFCFCF','width':.45}}})
    if len(series)==1:ch.set_legend({'none':True})
    else:ch.set_legend({'position':'right','font':{**face,'size':9}})
    if feature:
        configure_plot(ch,s,axis,surface)
    sheet.insert_chart('E2',ch)
    book.close()
    with zipfile.ZipFile(buf) as z:
        tree=ET.fromstring(z.read('xl/charts/chart1.xml'))
    ns=tree.nsmap
    def C(tag):return '{'+ns['c']+'}'+tag
    # Excel omits false defaults. Word can treat an absent delete flag as hidden.
    for axis in tree.findall('.//c:catAx',ns)+tree.findall('.//c:valAx',ns):
        flag = axis.find(C('delete'))
        if flag is None:
            flag = ET.Element(C('delete'))
            axis.insert(axis.index(axis.find(C('axPos'))),flag)
        flag.set('val','0')
    for legend in tree.findall('.//c:legend',ns):
        if legend.find(C('overlay')) is None:
            legend.insert(2, ET.Element(C('overlay'),val='0'))
    for e in tree.findall('c:printSettings',ns):
        tree.remove(e)
    for ser in tree.findall('.//c:ser',ns):
        if ser.find(C('smooth')) is None:ET.SubElement(ser,C('smooth'),val='0')
    for e in tree.findall('.//c:dLbls',ns)+tree.findall('.//c:dLbl',ns):
        if e.find(C('delete')) is not None:continue
        val=e.find(C('showVal'))
        if val is not None and e.find(C('showLegendKey')) is None:
            e.insert(list(e).index(val),ET.Element(C('showLegendKey'),val='0'))
        for key in ('showCatName','showSerName','showPercent','showBubbleSize'):
            if e.find(C(key)) is None:ET.SubElement(e,C(key),val='0')
    if feature:
        from word_focus import endpoint_labels
        endpoint_labels(tree,ns,s)
    ext=ET.SubElement(tree,C('externalData'))
    ext.set('{'+ns['r']+'}id','rId1')
    ET.SubElement(ext,C('autoUpdate'),val='0')
    i=1+sum(r.reltype==RT.CHART for r in document.part.rels.values())
    pkg=document.part.package
    part=Part(PackURI('/word/charts/chart%d.xml'%i),'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
              ET.tostring(tree,encoding='utf-8',xml_declaration=True),pkg)
    data=Part(PackURI('/word/embeddings/data%d.xlsx'%i),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buf.getvalue(),pkg)
    if part.relate_to(data,RT.PACKAGE)!='rId1':raise ValueError('Invalid chart relationship')
    rid=document.part.relate_to(part,RT.CHART)
    height=201 if feature else s.get('height',108 if compact else 153)
    low,high=(201,201) if feature else ((96,115) if compact else (124,168))
    if not low <= height <= high:raise ValueError(f'Use a plot height of {low}–{high} pt')
    alt=quoteattr(pg.get('alt',s['title']))
    paragraph.add_run()._r.append(parse_xml(f'''<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="{ns['a']}" xmlns:c="{ns['c']}" xmlns:r="{ns['r']}"><wp:inline distT="0" distL="0" distR="0" distB="0"><wp:extent cx="{Pt(width)}" cy="{Pt(height)}"/><wp:docPr id="{1000+i}" name="Chart {i}" descr={alt}/><a:graphic><a:graphicData uri="{ns['c']}"><c:chart r:id="{rid}"/></a:graphicData></a:graphic></wp:inline></w:drawing>'''))
    return height


def append_chart(document, pg, width, left, font, write_text=None):
    """Legacy standalone caption, chart and source block."""
    s = pg['chart']
    tint='F1F1F1'
    def row(style,leading):
        p=document.add_paragraph(style=style)
        f=p.paragraph_format
        f.space_before=f.space_after=Pt(0)
        f.left_indent=Pt(left)
        f.right_indent=Pt(540-left-width)
        f.line_spacing=Pt(leading) if leading else 1.
        p._p.get_or_add_pPr().append(parse_xml(f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:fill="{tint}"/>'))
        return p
    def caption(txt,style,size,leading,bold=False):
        p=row(style,leading)
        if write_text:
            write_text(p,'　'+txt,size,bold,cite=True)
            return
        r=p.add_run('　'+txt)
        r.font.size=Pt(size)
        r.bold=bold
    caption(' '+s['number'],'图注',8.5,20)
    caption(s['title'],'图表题',12,20,True)
    # Reserve breathing room for labels near the upper axis tick.
    row('Normal',5).add_run(' ').font.size=Pt(1)
    draw_plot(document,pg,width,font,row('Normal',0))
    caption(' '+s['source'],'图注',8,20)

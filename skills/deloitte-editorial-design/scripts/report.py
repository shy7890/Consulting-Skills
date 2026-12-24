#!/usr/bin/env python3
"""Build a new editable report from UTF-8 JSON. See references/report-api.md."""
import argparse
from datetime import datetime, timezone
import json
import re
from pathlib import Path
from urllib.parse import urlparse

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as A, WD_TAB_ALIGNMENT as TAB
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Pt, RGBColor


_CITATION = re.compile(r'(\[\s*\d+(?:\s*[,，、]\s*\d+)*\s*\])')


def xml(tag, **attrs):
    node = OxmlElement(tag if ':' in tag else 'w:' + tag)
    for k, v in attrs.items():
        node.set(qn('w:' + k), str(v))
    return node


def rule(cell, side, color='232323', size=6):
    pr = cell._tc.get_or_add_tcPr()
    borders = pr.find(qn('w:tcBorders'))
    if borders is None:
        borders = xml('tcBorders')
        pr.append(borders)
    borders.append(xml(side, val='single', sz=size, color=color))


def page_number(section, start):
    """Replace a template's numbering rather than leaving conflicting starts."""
    pr = section._sectPr
    for existing in pr.findall(qn('w:pgNumType')):
        pr.remove(existing)
    pr.insert_element_before(xml('pgNumType',start=start), 'w:cols', 'w:docGrid')


def backdrop(p, path, alt):
    # Aspect-fill anchored below editable text. No bitmap is modified.
    i = p.add_run().add_picture(str(path))._inline
    ratio = i.extent.cx / i.extent.cy * 792 / 612
    sides = 'lr' if ratio > 1 else 'tb'
    crop = xml('a:srcRect')
    for s in sides:
        crop.set(s, str(round((1 - min(ratio, 1 / ratio)) * 50000)))
    i.find('.//' + qn('pic:blipFill')).insert(1, crop)
    for ext in [i.extent, i.find('.//' + qn('a:ext'))]:
        ext.set('cx', str(Pt(612)))
        ext.set('cy', str(Pt(792)))
    i.docPr.set('descr', alt)
    anchor = xml('wp:anchor')
    for k in ('distT','distB','distL','distR','simplePos','relativeHeight','locked','layoutInCell','behindDoc','allowOverlap'):
        anchor.set(k, '1' if k in ('behindDoc','allowOverlap') else '0')
    pt = xml('wp:simplePos')
    pt.set('x', '0')
    pt.set('y', '0')
    anchor.append(pt)
    for side in ('H','V'):
        pos = xml('wp:position' + side)
        pos.set('relativeFrom','page')
        offset = xml('wp:posOffset')
        offset.text = '0'
        pos.append(offset)
        anchor.append(pos)
    anchor.extend([i.extent, xml('wp:wrapNone'), i.docPr, i.find(qn('wp:cNvGraphicFramePr')), i.find(qn('a:graphic'))])
    i.getparent().replace(i, anchor)


def page_plan(pg):
    """Return a single text field and at most one exhibit, placed at an outer edge."""
    if any(k in pg for k in ('tab','ft','fn','rows','series','periods','ticks')):
        raise ValueError('Use page.table, caption, source and chart. Map custom data fields explicitly.')
    if any(k in pg and not pg[k] for k in ('figure','chart','table','process','comparison','bridge','key_stat')):
        raise ValueError('Omit unused plot fields or provide nonempty data.')
    if 'main_chart' in pg:
        if not isinstance(pg['main_chart'],dict) or pg['main_chart'].get('kind') not in ('pairs','trend'):
            raise ValueError('main_chart requires kind pairs or trend.')
        if (pg.get('layout','exhibit')!='exhibit' or pg.get('width',540)!=540
                or any(k in pg for k in ('chart','table','figure','process','number','caption',
                                         'source','comparison','bridge','key_stat','table_only'))):
            raise ValueError('Use main_chart alone as a 540 pt leading exhibit. Move details to another page.')
    has = bool(pg.get('main_chart') or pg.get('figure') or pg.get('table') or pg.get('chart') or pg.get('process') or pg.get('comparison') or pg.get('bridge'))
    if not has and any(pg.get(k) for k in ('number','caption','source')):
        raise ValueError('This page has a caption or source without an exhibit. Include it in the prose or add the exhibit.')
    if not pg.get('table') and any(k in pg for k in ('widths','numeric','total_row')):
        raise ValueError('Column widths and numeric indexes need a page.table.')
    role = pg.get('layout')
    if role is None:
        # A declared subentry without a lead is continuation copy, not a new chapter.
        if has and (pg.get('main_chart') or pg.get('bottom') is False or pg.get('key_stat')):
            role='exhibit'
        elif pg.get('sub') and not pg.get('lead') and not pg.get('mark') and not pg.get('process'):
            role='flow' if has else 'text'
        else:
            role='opening'
    if pg.get('key_stat') and (role!='exhibit' or not pg.get('chart') or not pg.get('table')):
        raise ValueError('Use key_stat with an exhibit, chart and table.')
    for key in ('comparison','bridge'):
        if pg.get(key):
            if role not in ('opening','flow') or any(pg.get(k) for k in
                    ('chart','table','figure','process','caption','source','number','bridge' if key=='comparison' else 'comparison')):
                raise ValueError('Use '+key+' as one self-contained bottom figure.')
            if pg.get('width',462)!=462:
                raise ValueError('Compact figures use a 462 pt width.')
    if 'total_row' in pg:
        idx=pg['total_row']
        if (type(idx) is not int or not 0<idx<len(pg['table']) or
                any(pg.get(k) for k in ('chart','figure','process','comparison','bridge','key_stat'))):
            raise ValueError('total_row must identify a data row in a standalone table.')
    if pg.get('process'):
        if role!='opening' or any(pg.get(k) for k in ('figure','chart','table','number')):
            raise ValueError('Use process alone at the foot of an opening page.')
        if any(not isinstance(pg.get(k),str) or not pg[k].strip() for k in ('caption','source')):
            raise ValueError('Provide a caption and source for the process.')
    elif 'focus' in pg:
        raise ValueError('focus requires a process.')
    if pg.get('chart') and pg.get('figure'):
        raise ValueError('Choose one chart or image for the plate.')
    if pg.get('chart') and any(pg.get(k) for k in ('number','caption','source')):
        raise ValueError('Use chart.number, chart.title and chart.source only.')
    if pg.get('chart'):
        chart = pg['chart']
        if not isinstance(chart,dict) or any(k in chart for k in ('rows','table','widths','key','keyUnit','keyLabel','keyNote')):
            raise ValueError('Use native line data under chart. Move detail rows to page.table and key figures to the text.')
        if any(not isinstance(chart.get(k),str) or not chart[k].strip() for k in ('number','title','source')):
            raise ValueError('Provide chart.number, chart.title and chart.source.')
    if pg.get('number') and not all(pg.get(k) for k in ('figure','caption','source')):
        raise ValueError('A numbered image needs figure, caption and source.')
    if role not in ('opening', 'flow', 'exhibit', 'text'):
        raise ValueError('Use opening, flow, exhibit or text. Never split a text column around a plate.')
    heading = role == 'opening'
    top = role == 'exhibit'
    if top and not has:
        raise ValueError('exhibit needs a chart or table')
    if role == 'text' and has:
        raise ValueError('Use flow for a bottom figure or exhibit for a leading figure')
    if pg.get('lead') and not heading:
        raise ValueError('Keep the lead together with the title and columns. Use opening, or move it into the body.')
    if 'bottom' in pg and has and bool(pg['bottom']) == top:
        raise ValueError('The position conflicts with the layout')
    if pg.get('mark') and not heading:
        raise ValueError('Only an actual chapter opener carries a marker.')
    if 'closing' in pg:
        pair = pg['closing']
        if has and not top:
            raise ValueError('Keep the closing after the columns, without a following plate.')
        if not isinstance(pair,list) or len(pair)!=2 or not all(isinstance(v,str) and v.strip() for v in pair):
            raise ValueError('closing must be [heading, paragraph].')
    width = float(pg.get('width',540 if top else 462))
    if not 0 < width <= 540:
        raise ValueError('Figure outside the print area')
    return dict(role=role,heading=heading,top=top,has=has,width=width)


def build(spec, root, template=None, *, page=None):
    """Render the full manuscript or one planned physical body page, numbered from 1."""
    if page is not None:
        first_body = 3 if spec.get('front', True) else 1
        last_body = first_body + len(spec['pages']) - 1
        if type(page) is not int or not first_body <= page <= last_body:
            raise ValueError(f'Choose a body page in {first_body}–{last_body}.')
        spec = {**spec, 'front': False, 'pages': [spec['pages'][page-first_body]]}
    d = Document(str(template)) if template else Document()
    if template:
        # Only a trusted, blank style base. Never append to an existing manuscript.
        body = d._element.body
        if (len(d.sections) != 1 or any(child.tag not in (qn('w:p'), qn('w:sectPr')) for child in body)
                or any(p._p.xpath('./*[not(self::w:pPr)]') for p in d.paragraphs)
                or body.xpath('.//w:headerReference|.//w:footerReference')):
            raise ValueError('Use a blank, single-section DOCX without headers or footers.')
        for p in d.paragraphs:
            body.remove(p._p)
    title = spec['title']
    short = spec.get('short_title', title.replace('\n',''))
    front = spec.get('front', True)
    pages = []
    for source_page in spec['pages']:
        pg = source_page
        # An implicit continuation must not hide the only unabridged page title.
        if (pg.get('layout') is None and pg.get('sub') and pg.get('section',pg['title'])!=pg['title']
                and (not front or pg.get('toc',pg['title'])!=pg['title'])
                and not pg.get('key_stat') and 'main_chart' not in pg and pg.get('bottom') is not False):
            pg={**pg,'layout':'opening'}
        if pg.get('table') and not pg.get('table_only') and 'main_chart' not in pg:
            from word_comparison import from_change_table
            comparison = from_change_table(pg)
            if comparison:
                pg={k:v for k,v in pg.items() if k not in
                    ('table','caption','source','widths','numeric','stub','shade')}
                pg['comparison']=comparison
        pages.append(pg)
    first = 2 if front else 1
    sources = spec.get('sources', [])
    if not isinstance(sources, list) or any(
            not isinstance(source, dict) or not isinstance(source.get('text'), str)
            or not source['text'].strip() for source in sources):
        raise ValueError('Every source must have nonempty text.')
    cited = set()
    notes = spec.get('ref_notes', [])
    if notes and not sources:
        raise ValueError('ref_notes belong on a sources page.')
    if not pages:
        raise ValueError('At least one body page required')
    props = d.core_properties
    props.title, props.author, props.comments = title.replace('\n',''), spec.get('author',''), ''
    props.last_modified_by = props.author
    props.subject, props.keywords = spec.get('subject',''), spec.get('keywords','')
    props.created = props.modified = datetime.now(timezone.utc)
    settings = d.settings.element
    if settings.find(qn('w:doNotAutoCompressPictures')) is None:
        settings.insert_element_before(xml('doNotAutoCompressPictures'), 'w:shapeDefaults', 'w:decimalSymbol', 'w:listSeparator')
    sec = d.sections[0]
    sec.page_width, sec.page_height = Pt(612), Pt(792)
    sec.top_margin, sec.bottom_margin = Pt(27.5), Pt(18)
    sec.left_margin = sec.right_margin = Pt(36)
    sec.header_distance, sec.footer_distance = Pt(15), Pt(21)
    font, latin = spec.get('font','Hiragino Sans GB'), spec.get('latin','Arial')
    dot = '94CE0C'
    normal = d.styles['Normal']
    normal.font.name, normal.font.size = latin, Pt(10.5)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'),font)
    for key in ('叙述正文','导语','目录条目','文献条目','图表题','图注','页眉短题','栏内小标题','章标题'):
        style = d.styles[key] if key in d.styles else d.styles.add_style(key, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = normal
        if key == '章标题' and not style.element.xpath('./w:pPr/w:outlineLvl'):
            style.element.get_or_add_pPr().append(xml('outlineLvl', val=0))

    def para(box=d, line=16, before=0, after=0, align=A.LEFT, left=0, right=0, style='Normal'):
        pp = box.paragraphs if box is not d else []
        p = pp[0] if len(pp)==1 and not pp[0]._p.xpath('./w:r|./w:hyperlink') else box.add_paragraph()
        p.style = style
        f = p.paragraph_format
        f.space_before, f.space_after, f.line_spacing = Pt(before), Pt(after), Pt(line)
        f.left_indent, f.right_indent = Pt(left), Pt(right)
        f.keep_together = f.keep_with_next = f.widow_control = False
        p.alignment = align
        for k in ['snapToGrid','autoSpaceDN','autoSpaceDE']:
            p._p.get_or_add_pPr().append(xml(k, val=0))
        return p

    def text(p, value, pt=10.5, bold=False, color='222222', link=None, cite=True):
        content = p._p
        if link:
            content = xml('hyperlink')
            if isinstance(link,int):
                content.set(qn('w:anchor'),'Section'+str(link))
            elif urlparse(link).scheme in ('http','https'):
                content.set(qn('r:id'),p.part.relate_to(link, RT.HYPERLINK,is_external=True))
            else:
                raise ValueError('External citations require http(s)')
            p._p.append(content)
        for token in _CITATION.split(str(value)) if cite else [str(value)]:
            if not token:
                continue
            is_ref = cite and _CITATION.fullmatch(token)
            # Keep a superscript with its preceding punctuation in Word.
            r = p.add_run(('\u2060' if is_ref and p.runs else '') + token)
            r.font.name, r.font.size, r.bold = latin, Pt(pt), bold
            r.font.color.rgb = RGBColor.from_string(color)
            r._r.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),font)
            if is_ref:
                indexes = [int(s) for s in re.findall(r'\d+',token)]
                if any(not 1 <= n <= len(sources) for n in indexes):
                    raise ValueError('Unresolved citation '+token)
                cited.update(indexes)
                r.font.superscript = True
            if link:
                content.append(r._r)

    def grid(widths, rows=1, indent=None):
        t = d.add_table(rows=rows, cols=len(widths))
        t.autofit, t.alignment = False, WD_TABLE_ALIGNMENT.CENTER
        if indent is not None:
            t.alignment = WD_TABLE_ALIGNMENT.LEFT
            pr = t._tbl.tblPr
            w = pr.find(qn('w:tblW'))
            w.set(qn('w:type'), 'dxa')
            w.set(qn('w:w'), str(round(sum(widths)*20)))
            pr.insert_element_before(xml('tblInd',w=round(indent*20),type='dxa'), 'w:tblLayout')
            borders = xml('tblBorders')
            for side in ('top','left','bottom','right','insideH','insideV'):
                borders.append(xml(side,val='nil'))
            pr.insert_element_before(borders, 'w:tblLayout')
            for row in t.rows:
                row._tr.get_or_add_trPr().append(xml('cantSplit'))
        m = xml('tblCellMar')
        for k in ['top','left','bottom','right']:
            m.append(xml(k,w=0,type='dxa'))
        t._tbl.tblPr.append(m)
        for j,w in enumerate(widths):
            t.columns[j].width = Pt(w)
            for cell in t.columns[j].cells:
                cell.width = Pt(w)
        return t

    def space(h):
        text(para(line=h),' ',1)

    if front:
        cover = para(line=1)
        if spec.get('cover'):
            backdrop(cover, root / spec['cover'],spec.get('alt','封面主视觉'))
        crew = spec.get('members',[])
        team = spec.get('team','')
        layout = grid([391.5,95.5,53] if crew else ([410,130] if team else [540]))
        text(para(layout.cell(0,0),36.8),title,spec.get('title_pt',30),True,'080808')
        if team:
            text(para(layout.cell(0,1),18.3,align=A.RIGHT,right=14.2),team,12,True)
        if crew:
            rule(layout.cell(0,2),'left','9A9A9A',5)
            if not isinstance(crew,list) or not all(isinstance(m,str) and m.strip() for m in crew):
                raise ValueError('members must be a list of verified names')
            for member in crew:
                text(para(layout.cell(0,2),18.3,left=10),member,12)
        # Two lines of title and four names occupy about 74 pt.
        space(max(1,680.6 - max(36.8 * (1 + title.count('\n')),18.3 * len(crew)) - spec.get('cover_lift',0)))
        p = para(line=24)
        text(p,spec.get('label','咨询报告'),19,True,'080808')
        if spec.get('cover_mark'):
            text(p,' ●',12,True,dot)
        text(para(line=16,before=1),spec.get('subtitle',''),10.5)
        sec = d.add_section()
        # Word may insert a blank even page if both the cover and TOC count as 1.
        page_number(d.sections[0],0)
    sec.top_margin, sec.bottom_margin = Pt(33), Pt(35)
    page_number(sec,1)
    sec.different_first_page_header_footer = bool(front)
    d.settings.odd_and_even_pages_header_footer = True
    for foot,side in ((sec.footer,A.RIGHT),(sec.even_page_footer,A.LEFT)):
        foot.is_linked_to_previous = False
        p = para(foot,11,align=side)
        text(p,'',7.5)
        page_field=xml('fldSimple', instr=' PAGE ')
        fld_run=xml('r')
        fld_props=xml('rPr')
        fld_props.append(xml('sz',val=15))
        fld_run.append(fld_props)
        page_field.append(fld_run)
        p._p.append(page_field)

    ref_title = spec.get('references_title','参考文献与数据来源')
    if front:
        entries = []
        for i,pg in enumerate(pages,2):
            entries.append((pg.get('toc',pg['title']),i,pg.get('sub',False)))
            entries.extend((s,i,True) for s in pg.get('subentries',[]))
        if sources:
            entries.append((ref_title,len(pages)+2,False))
        space(40)
        text(para(line=26,left=92.4,after=36),short,17.5,True)
        toc = grid([78,14.4,372,75.6])
        rule(toc.cell(0,0),'right')
        text(para(toc.cell(0,0),22,right=13,align=A.RIGHT),'目\n录',18,True)
        for i,(name,no,sub) in enumerate(entries):
            after=8 if i==len(entries)-1 else 18 if entries[i+1][2] else 26
            p = para(toc.cell(0,2),19.5,after=max(1,min(after,525/len(entries)-19.5)),left=27 if sub else 0,style='目录条目')
            p.paragraph_format.tab_stops.add_tab_stop(Pt(371.5),TAB.RIGHT)
            text(p,name,12.5 if sub else 14,not sub,link=no)
            text(p,'\t')
            text(p,str(no),12.5 if sub else 14,link=no)

    def start(no, chapter):
        p = para(line=10.5,after=46.5,align=A.LEFT if no%2==0 else A.RIGHT,style='页眉短题')
        p.paragraph_format.page_break_before = front or no!=first
        p._p.append(xml('bookmarkStart',id=no,name='Section'+str(no)))
        text(p,short,7,True,'080808')
        if chapter and chapter!=short:
            text(p,'  |  '+chapter,7,False,'151515')
        p._p.append(xml('bookmarkEnd',id=no))

    def picture(p, pg, width):
        p.paragraph_format.line_spacing = 1.
        shape = p.add_run().add_picture(str(root/pg['figure']),width=Pt(width))
        for side in ('distL','distR','distT','distB'):
            shape._inline.set(side,'0')
        shape._inline.docPr.set('descr',pg.get('alt',pg.get('caption','图版')))
        return shape.height.pt

    def check_depth(pg, plan, depth):
        limit = 332 if plan['top'] else 232
        if depth > limit and not pg.get('allow_tall'):
            raise ValueError(f"Plate is at least {depth:.1f} pt deep. Recompose for {plan['role']} at {limit} pt or less.")

    def plate(pg, plan, even):
        """Keep combination plates on paper. Tint only a single narrow plot."""
        width = plan['width']
        inner = width-28
        if inner <= 0:
            raise ValueError('The plate must fit two 14 pt margins.')
        chart = pg.get('chart')
        rows = pg.get('table') or []
        widths = [width]
        if rows:
            n = len(rows[0])
            if not n or any(len(r)!=n for r in rows):
                raise ValueError('Use the same positive column count in every row.')
            cols = pg.get('widths', [inner/n]*n)
            if (len(cols)!=n or min(cols)<=0 or
                    min(abs(sum(cols)-w) for w in (inner,540)) > .1):
                raise ValueError(f'Column widths should total {inner:g} pt or 540 pt.')
            widths = [14]+[inner*w/sum(cols) for w in cols]+[14]
        paper = plan['top'] or bool(rows)
        compact = bool(rows) and not plan['top']
        x = (540-width)/2 if plan['top'] else (540-width if even else 0) - pg.get('bleed',9)
        if compact:
            x = 540-width if even else -14
        t = grid(widths,3+len(rows),indent=x)

        def full(i):
            first = t.cell(i,0)
            return first.merge(t.cell(i,len(widths)-1)) if rows else first

        heading = full(0)
        number, caption, source = ((chart['number'],chart['title'],chart['source']) if chart else
                                   (pg['number'],pg['caption'],pg['source']))
        if paper and not compact:
            rule(heading,'top','242424',6)
        text(para(heading,11 if compact else 12,5 if compact else 7,1.5 if compact else 2,
                  left=14,right=8,style='图注'),number,8.5,color='575757')
        text(para(heading,16 if compact else 17,after=7,left=14,right=9,
                  style='图表题'),caption,12.3,True,'111111')
        plot = para(full(1),1,after=3 if plan['top'] else 0,left=14)
        if chart:
            from word_series import draw_plot
            plot.paragraph_format.line_spacing = 1.
            depth = draw_plot(d,pg,inner,font,plot,paper=paper,compact=compact)
        else:
            depth = picture(plot,pg,inner)
        # A lower bound only. Rendering is still required for real line wraps.
        check_depth(pg,plan,depth+(59.5+16.6*len(rows) if compact else 69.9+(3 if plan['top'] else 0)+20.5*len(rows)))
        for i,row in enumerate(rows):
            for edge in (0,len(widths)-1):
                para(t.cell(i+2,edge),1)
            for j,value in enumerate(row):
                cell = t.cell(i+2,j+1)
                if i==0:
                    rule(cell,'top','242424',6)
                end = i in (0,len(rows)-1)
                rule(cell,'bottom','242424' if end else 'C9C9C9',6 if end else 4)
                align = A.RIGHT if j in pg.get('numeric',[]) else A.LEFT
                p=para(cell,12.6 if compact else 13.2,2 if compact else 3.6,2 if compact else 3.7,align,1.8,2.4)
                text(p,value,9.4,i==0 or (j==0 and pg.get('stub',True)),'151515')
        text(para(full(len(rows)+2),11 if compact else 11.5,3 if compact else 5.9,5 if compact else 7.5,left=14,right=12,style='图注'),
             source,7.8,color='444444',cite=True)
        if not paper:
            for cell in t._tbl.xpath('.//w:tc'):
                cell.get_or_add_tcPr().append(xml('shd',val='clear',fill='F1F1F1'))

    def exhibit(pg, plan, even):
        if pg.get('main_chart'):
            from word_focus import append_main_chart
            append_main_chart(d, pg, font, grid, para, text, rule)
            return
        if pg.get('comparison'):
            from word_comparison import append_comparison
            append_comparison(pg,even,grid,para,text,rule)
            return
        if pg.get('bridge'):
            from word_bridge import append_bridge
            append_bridge(d,pg,even,font,grid,para,text,rule)
            return
        if pg.get('key_stat'):
            from word_spread import append_spread
            append_spread(d,{**pg,'layout':plan['role']},font,grid,para,text,rule)
            return
        if pg.get('process'):
            from word_process import append_process
            append_process(pg,even,grid,para,text,rule)
            return
        if pg.get('number') or (pg.get('chart') and (pg.get('table') or plan['top'])):
            plate(pg,plan,even)
            return
        if pg.get('chart'):
            from word_series import append_chart
            x = (540-plan['width'] if even else 0) - pg.get('bleed',9)
            append_chart(d,pg,plan['width'],x,font,write_text=text)
            return
        if not pg.get('figure') and not pg.get('table'):
            return
        narrow = not plan['top'] and not pg.get('figure') and abs(sum(pg.get('widths',[447.6]))-447.6)<.1
        inset = 92.4 if narrow and even else 0
        right = 92.4 if narrow and not even else 0
        if pg.get('caption'):
            text(para(line=19,after=7,left=inset,right=right,style='图表题'),pg['caption'],12,True,cite=True)
        if pg.get('figure'):
            width = plan['width']
            x = (540-width if even else 0) if not plan['top'] else (540-width)/2
            # In the publication the gray panel bleeds 9 pt into the paper margin.
            x -= pg.get('bleed',9)
            p = para(line=1,align=A.LEFT,left=x,right=-9)
            check_depth(pg,plan,picture(p,pg,width))
        if pg.get('table'):
            rows = pg['table']
            ncol = len(rows[0])
            target = 447.6 if narrow else 540
            if not ncol:
                raise ValueError('Table needs at least one column.')
            widths = pg.get('widths',[target/ncol]*ncol)
            if len(widths)!=ncol or abs(sum(widths)-target)>0.1 or min(widths)<=0 or any(len(r)!=ncol for r in rows):
                raise ValueError('Check table row lengths and widths (447.6 pt bottom or 540 pt full width)')
            t = grid(widths,len(rows),indent=inset)
            for i,row in enumerate(rows):
                for j,v in enumerate(row):
                    c = t.cell(i,j)
                    if i==0 and pg.get('shade',False):
                        c._tc.get_or_add_tcPr().append(xml('shd',fill='EEF1EE'))
                    if i==0 or i==pg.get('total_row'):
                        rule(c,'top','333333',6)
                    rule(c,'bottom','333333' if i in (0,len(rows)-1) else 'C4C7C5',6 if i==0 else 4)
                    align = A.RIGHT if j in pg.get('numeric',[]) else A.LEFT
                    text(para(c,14,5,5,align,6,6),v,9.5,i==0 or i==pg.get('total_row') or (j==0 and pg.get('stub',False)))
        if pg.get('source'):
            text(para(line=13,before=6,left=inset,right=right,style='图注'),pg['source'],8.5,color='505552',cite=True)

    for no,pg in enumerate(pages,first):
        plan = page_plan(pg)
        chapter = pg.get('section',pg['title'])
        # Continuations have no large heading. Keep the full title when a
        # shortened running head and an absent/abridged TOC would hide it.
        in_toc = front and pg.get('toc',pg['title']) == pg['title']
        if not plan['heading'] and not in_toc and pg['title'] not in (chapter, short):
            chapter = '  |  '.join(x for x in (chapter if chapter != short else '', pg['title']) if x)
        start(no, chapter)
        even = no%2==0
        if plan['top']:
            exhibit(pg,plan,even)
            space(pg.get('exhibit_gap',30))
        widths = [78,14.4,216.6,14.4,216.6]
        heading = plan['heading']
        pitch = pg.get('line',19.3 if plan['top'] else 17.3 if heading and plan['has'] else 18.6)
        t = grid(widths if even else widths[::-1], 2 if heading else 1)
        gutter,off = (0,2) if even else (4,0)
        for k in range(len(t.rows)):
            c = t.cell(k,gutter)
            if pg.get('rule',True):
                rule(c,'right' if even else 'left','080808',6)
            if k==0 and heading and pg.get('mark',not pg.get('sub')):
                text(para(c,36,align=A.RIGHT if even else A.LEFT,left=0 if even else 11,right=11 if even else 0),'●',37,False,dot)
            else:
                text(para(c,1),' ',1)
        if heading:
            c = t.cell(0,off).merge(t.cell(0,off+2))
            text(para(c,25,after=8 if pg.get('lead') else 15,style='章标题'),pg['title'],18,True,'080808')
            if pg.get('lead'):
                text(para(c,19.7,after=pg.get('lead_gap',21),style='导语'),pg['lead'],13.5,cite=True)
        for k,key in enumerate(['left','right']):
            c = t.cell(int(heading),off+2*k)
            data = pg[key]
            if not isinstance(data,list) or not data:
                raise ValueError('Supply nonempty left and right arrays')
            for j,item in enumerate(data):
                if item.startswith('#'):
                    text(para(c,19.5,before=7 if j else 0,after=5,style='栏内小标题'),item.lstrip('# '),12 if heading else 12.5,True,'080808')
                else:
                    text(para(c,pitch,after=7 if j+1<len(data) else 2.3,align=A.JUSTIFY,style='叙述正文'),item,pg.get('pt',10.5),cite=True)
        if plan['has'] and not plan['top']:
            space(pg.get('exhibit_gap',20 if heading else 24))
            exhibit(pg,plan,even)
        if pg.get('closing'):
            space(26)
            c = grid([447.6],indent=92.4 if even else 0).cell(0,0)
            rule(c,'top','161616',7)
            text(para(c,18,11,5),pg['closing'][0],12.5,True)
            text(para(c,17.6,align=A.JUSTIFY,style='叙述正文'),pg['closing'][1],cite=True)

    if page is not None:
        # Keep original reference numbers and hyperlinks on the extract. Never
        # copy the entire bibliography or global notes onto a second page.
        for i, j in enumerate(sorted(cited)):
            s = sources[j-1]
            p = para(line=12,before=9 if i==0 else 2,left=20,style='文献条目')
            p.paragraph_format.first_line_indent = Pt(-20)
            p.paragraph_format.tab_stops.add_tab_stop(Pt(20))
            text(p,f'[{j}]\t',8,color='555B57',cite=False)
            text(p,s['text'],8,color='555B57',link=s.get('url'),cite=False)
    elif sources:
        start(len(pages)+first,ref_title)
        t = grid([540])
        rule(t.cell(0,0),'top',size=17)
        text(para(t.cell(0,0),26,14,23,style='章标题'),ref_title,18,True)
        t = grid([260,20,260])
        split = spec.get('ref_split',(len(sources)+1)//2)
        for j,s in enumerate(sources,1):
            c = t.cell(0,0 if j<=split else 2)
            if s.get('group'):
                text(para(c,18,after=10),s['group'],11.5,True)
            p = para(c,14,after=10,left=22,style='文献条目')
            p.paragraph_format.first_line_indent = Pt(-22)
            p.paragraph_format.tab_stops.add_tab_stop(Pt(22))
            text(p,f'[{j}]\t',9,cite=False)
            text(p,s['text'],9.5,link=s.get('url'),cite=False)
        for i,note in enumerate(notes):
            c = t.cell(0,0 if i<(len(notes)+1)//2 else 2)
            text(para(c,17.5,7,4),note['title'],11.5,True)
            text(para(c,14.8,after=8,align=A.JUSTIFY),note['text'],9.5,cite=True)
    props.modified = datetime.now(timezone.utc)
    return d


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('input',type=Path)
    cli.add_argument('output',type=Path)
    cli.add_argument('--template',type=Path,help='Trusted blank, single-section DOCX style base')
    cli.add_argument('--page',type=int,help='Extract a single planned body page, using physical PDF numbering from 1')
    args = cli.parse_args()
    if args.output.suffix.lower()!='.docx':
        cli.error('Use a .docx output')
    spec = json.loads(args.input.read_text(encoding='utf-8'))
    try:
        d = build(spec,args.input.resolve().parent,args.template,page=args.page)
    except ValueError as error:
        cli.error(str(error))
    args.output.parent.mkdir(parents=True,exist_ok=True)
    with args.output.open('xb') as fp:
        d.save(fp)
    planned = 1 if args.page is not None else (2 if spec.get('front',True) else 0)+len(spec['pages'])+bool(spec.get('sources'))
    print(f"{args.output}  planned pages: {planned}")


if __name__=='__main__':
    main()

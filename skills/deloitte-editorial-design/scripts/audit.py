#!/usr/bin/env python3
"""Read-only checks for Word and PDF reports. See references/verify.md."""
import argparse
from collections import Counter
from pathlib import Path
import io
import json
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'

def xml(z, f):
    return ET.fromstring(z.read(f))

def txt(el):
    return ''.join(n.text or '' for n in el.findall('.//{*}t'))

def rels(z, f):
    folder, stem = posixpath.split(f)
    file = posixpath.join(folder,'_rels',stem+'.rels')
    if file not in z.namelist():
        return {}
    return {i.get('Id'):posixpath.normpath(posixpath.join(folder,i.get('Target'))).lstrip('/')
            for i in xml(z,file) if i.get('TargetMode') != 'External'}

def chart_book(z,path):
    chart=xml(z,path)
    data=chart.find('.//{*}externalData')
    wb=rels(z,path).get(data.get(R+'id')) if data is not None else None
    if wb and wb in z.namelist() and wb.lower().endswith(('.xlsx','.xlsm')):
        with ZipFile(io.BytesIO(z.read(wb))) as book:
            return 'xl/workbook.xml' in book.namelist() and book.testzip() is None
    return False

def word(z,a,err):
    root = xml(z,'word/document.xml')
    styles = {s.get(W+'styleId'):s.find(W+'name').get(W+'val') for s in xml(z,'word/styles.xml').findall(W+'style') if s.find(W+'name') is not None}
    wanted = set(a.styles.split(','))
    paras=[]
    cited, entries = set(), set()
    for p in root.iter(W+'p'):
        sty=p.find('./{*}pPr/{*}pStyle')
        style_id = sty.get(W+'val') if sty is not None else None
        style = styles.get(style_id, style_id)
        value = txt(p)
        if style in wanted:
            paras.append(re.sub(r'\[[\d,，、\s–-]+\]','',value))
        if style == '文献条目':
            index = re.match(r'^\s*\[(\d+)\]\s*(\S.*)$',value)
            if index:
                ref = int(index[1])
                if ref in entries:
                    err.append(f'重复的文献编号 [{ref}]')
                entries.add(ref)
        elif '文献条目' in styles.values():
            for token in re.findall(r'\[\s*\d+(?:\s*[,，、]\s*\d+)*\s*\]',value):
                cited.update(int(v) for v in re.findall(r'\d+',token))
    missing = sorted(cited - entries)
    if missing:
        err.append('缺少对应的文献条目 '+str(missing))
    char_count=sum(len(re.findall(r'[\u3400-\u4dbf\u4e00-\u9fff]',p)) for p in paras)
    count=char_count+sum(len(re.findall(r'[A-Za-z0-9]+(?:\.[0-9]+)?',p)) for p in paras)
    bookmarks={n.get(W+'name') for n in root.iter(W+'bookmarkStart')}
    links=[e.get(W+'anchor') for e in root.iter(W+'hyperlink') if e.get(W+'anchor')]
    broken=set(links)-bookmarks
    if broken:err.append('缺书签 '+str(sorted(broken)))
    if a.body_range and not(a.body_range[0]<=char_count<=a.body_range[1]):err.append('正文净汉字数不在指定范围或样式未匹配')
    if a.require_toc and not links:err.append('无目录锚点，域目录请更新后检查')
    urls={n.get('Target') for n in xml(z,'word/_rels/document.xml.rels') if n.get('TargetMode')=='External' and n.get('Type','').endswith('/hyperlink')}
    grids=Counter(tuple(round(int(c.get(W+'w','0'))/20,1) for c in grid) for grid in root.iter(W+'tblGrid'))
    links_to_parts=rels(z,'word/document.xml')
    parts=[links_to_parts[n.get(R+'id')] for n in root.iter(C+'chart')]
    books=sum(chart_book(z,path) for path in parts)
    if a.require_books and (not parts or books!=len(parts)):err.append('报告无原生图表或内嵌工作簿不全，请检查数据来源')
    return dict(charts=len(parts),linked_workbooks=books,body_paragraphs=len(paras),body_han=char_count if paras else None,body_mixed=count if paras else None,
                internal_links=len(links),bookmark_targets=len(set(links)),external_urls=len(urls),
                image_instances=len(root.findall('.//{*}blip')),mirror_grids=[grids[g] for g in [(78,14.4,216.6,14.4,216.6),(216.6,14.4,216.6,14.4,78)]])

def suspect_glyphs(content):
    """Catch tofu substitutions and collapsed CJK maps seen in real headless exports."""
    han = re.findall(r'[一-鿿]', content)
    repeated_lines = [line.strip() for line in content.splitlines()
                      if re.fullmatch(r'([一-鿿])\1{3,}', line.strip())]
    return (len(repeated_lines) >= 2 or bool(re.search(r'([一-鿿])\1{7,}|[□�]{4,}',content))
            or (len(han)>=16 and Counter(han).most_common(1)[0][1] >= .75*len(han)))


def pdf(path,a,err):
    try:
        from pypdf import PdfReader
    except ImportError:
        raise ImportError("PDF audit requires pypdf. Run python -m pip install 'pypdf>=6,<7'") from None
    db = PdfReader(path)
    obj = dict(pages=len(db.pages), links=0, no_text=[], suspect_glyph_pages=[])
    for n, page in enumerate(db.pages, 1):
        obj['links'] += sum(ref.get_object().get('/Subtype') == '/Link' for ref in page.annotations or [])
        content = page.extract_text() or ''
        if suspect_glyphs(content):
            obj['suspect_glyph_pages'].append(n)
        if not content.strip():
            obj['no_text'].append(n)
    if a.report_pages and obj['pages']!=a.report_pages:err.append('PDF 实际页数与计划不符')
    if obj['suspect_glyph_pages']:err.append('疑似中文字体缺失或映射错误，请检查字体和导出结果 '+str(obj['suspect_glyph_pages']))
    if obj['no_text']:err.append('PDF 存在无可提取文字页，请确认是否为纯图')
    return obj

def main():
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('files',type=Path,nargs='+')
    for k in ['strict','require-toc','require-books']:cli.add_argument('--'+k,action='store_true')
    cli.add_argument('--body-range',type=int,nargs=2)
    cli.add_argument('--report-pages',type=int)
    cli.add_argument('--styles',default='导语,叙述正文')
    a=cli.parse_args()
    results=[]
    for path in a.files:
        obj={'file':path.name,'issues':[]}
        issues=obj['issues']
        try:
            if path.suffix.lower()=='.pdf':obj.update(pdf(path,a,issues))
            elif path.suffix.lower()=='.docx':
                with ZipFile(path) as z:
                    if z.testzip():issues.append('压缩包损坏')
                    obj.update(word(z,a,issues))
            else:
                issues.append('仅支持 DOCX 与 PDF 报告')
        except Exception as e:
            issues.append(f'{type(e).__name__}: {e}')
        results.append(obj)
    print(json.dumps(results,ensure_ascii=False,indent=2))
    return int(a.strict and any(x['issues'] for x in results))
if __name__=='__main__':
    raise SystemExit(main())

"""Rename slide objects in a copy; preserve IDs, order, text and animations."""
import re,csv,zipfile,io,json
from pathlib import Path
from lxml import etree as E

NS={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
KINDS={'sp','pic','grpSp','graphicFrame','cxnSp'}

def own_nv(s):
    for ch in s:
        if E.QName(ch).localname.startswith('nv'):
            return ch.find('p:cNvPr',NS)

def classify(s,sw,sh):
    kind=E.QName(s).localname;nv=own_nv(s);name=nv.get('name','')
    text=' '.join(s.xpath('./p:txBody//a:t/text()',namespaces=NS)).strip()
    if kind=='grpSp':return '组合','组合内部对象分别命名'
    if kind=='graphicFrame':return ('表格' if s.find('.//a:tbl',NS) is not None else '图表或嵌入对象'),'按原生对象类型'
    if kind=='cxnSp':return '分隔线或连接线','连接线类型'
    if re.search(r'(文字){3,}|副标题标题|^vv$',text):return '模板占位待核查','占位文本；不自动删除，可能在画布外'
    if text:
        if '选自《' in text:return '出处','含选自标识'
        if text in ['古文精读','古文通读','语段研读','人物品读','手法品读','故事情节','总结与收获']:return '环节标题','已知环节名'
        if text in ['词义解释','字词解释','通假字','古今异义','词类活用','文言知识','收获启示','品读人物','人物特点']:return '知识分类标签','已知分类名'
        if re.match(r'^[\u4e00-\u9fff]{1,8}[（(][^）)]*[）)]\s*[:：]|^[\u4e00-\u9fff]{1,8}\s*[:：]',text):return '释义或知识点','词条冒号结构'
        if '？' in text or '?' in text:return '提问或原文问句待核查','含问号，需结合语境区分'
        if any(w in name for w in ['原文','课文']):return '原文','原对象名称有明确用途'
        if any(w in name for w in ['译文','翻译']):return '译文','原对象名称有明确用途'
        if len(text)>45:return '文段待分类','长文本，未强猜原文或译文'
        return '短文字待分类','保留文本摘要便于识别'
    x=s.find('./p:spPr/a:xfrm',NS)
    if x is not None:
        ext=x.find('a:ext',NS)
        if ext is not None:
            w=int(ext.get('cx',0));h=int(ext.get('cy',0))
            if w>=sw*.92 and h>=sh*.92:return '背景候选','接近整页大小；未删除或移动'
            if w>h*5 and h<sh*.1:return '衬条或分隔线候选','扁平长条几何形状'
    return ('图片待分类' if kind=='pic' else '板框或装饰待分类'),'仅凭几何无法可靠判断具体功能'

ROLE_NAMES={'环节标题':'标题','知识分类标签':'标签','释义或知识点':'释义','提问或原文问句待核查':'文字','文段待分类':'文字','短文字待分类':'文字','背景候选':'背景','衬条或分隔线候选':'长条','图片待分类':'图片','板框或装饰待分类':'形状','模板占位待核查':'占位','分隔线或连接线':'线条'}

def brief(text,limit=14):
    text=re.sub(r'\s+','',text).strip()
    return text[:limit]+('…' if len(text)>limit else '')

def display_name(role,text='',position=''):
    return ROLE_NAMES.get(role,role)+('｜'+brief(text) if text else '｜'+position if position else '')

def unique_names(entries):
    from collections import Counter
    totals=Counter(name for _,name in entries);counts=Counter()
    for obj,name in entries:
        counts[name]+=1
        yield obj,name+(f'·{counts[name]:02}' if totals[name]>1 else '')

def position(x,y,w,h,sw,sh):
    cx=(x+w/2)/sw;cy=(y+h/2)/sh
    return ('上' if cy<.33 else '下' if cy>.67 else '')+('左' if cx<.33 else '右' if cx>.67 else '中')


def rename_copy(source,destination=None):
    source=Path(source)
    dest=Path(destination) if destination else source.with_name(source.stem+'_图层已命名.pptx')
    if source.resolve()==dest.resolve():raise ValueError('输出必须是副本。')
    if dest.exists():raise FileExistsError('输出已存在，请选择新的文件名。')
    rows=[]
    with zipfile.ZipFile(source) as src:
        p=E.fromstring(src.read('ppt/presentation.xml'));sz=p.find('p:sldSz',NS);sw=int(sz.get('cx'));sh=int(sz.get('cy'))
        # Map actual presentation order, not slide XML part numbers.
        rel=E.fromstring(src.read('ppt/_rels/presentation.xml.rels'))
        targets={r.get('Id'):r.get('Target') for r in rel}
        import posixpath
        order={posixpath.normpath(posixpath.join('ppt',targets[n.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')])):i for i,n in enumerate(p.find('p:sldIdLst',NS),1)}
        modified={}
        for part,page in order.items():
            root=E.fromstring(src.read(part))
            entries=[]
            for s in root.iter():
                if E.QName(s).localname not in KINDS:continue
                nv=own_nv(s)
                if nv is None:continue
                old=nv.get('name','');role,reason=classify(s,sw,sh)
                text=''.join(s.xpath('./p:txBody//a:t/text()',namespaces=NS))
                new=display_name(role,text)
                entries.append((nv,new))
                rows.append([page,nv.get('id'),old,new,reason])
            for nv,new in unique_names(entries):
                nv.set('name',new)
                next(r for r in rows if r[0]==page and r[1]==nv.get('id'))[3]=new
            modified[part]=E.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        dest.parent.mkdir(parents=True,exist_ok=True)
        with zipfile.ZipFile(dest,'w',zipfile.ZIP_DEFLATED) as out:
            for info in src.infolist():out.writestr(info,modified.get(info.filename,src.read(info.filename)))
    with dest.with_suffix('.图层映射.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f);w.writerow(['页码','对象ID','原名称','新名称','判断依据']);w.writerows(rows)
    return dest,len(rows)

if __name__=='__main__':
    import argparse
    p=argparse.ArgumentParser();p.add_argument('source');p.add_argument('--output');args=p.parse_args()
    print(rename_copy(args.source,args.output))


def rename_live(p,progress=None):
    """Readable selection-pane names; IDs, stacking, groups and animations unchanged."""
    import template_bars
    changes=[];quotes={}
    def text_of(obj):
        return obj.TextFrame.TextRange.Text if obj.HasTextFrame and obj.TextFrame.HasText else ''
    def describe(obj):
        text=text_of(obj)
        if template_bars.is_brush(obj):
            try:quote=json.loads(obj.Tags.Item('PPTCHECK_ANCHOR')).get('quote','')
            except (ValueError,TypeError):quote=''
            return display_name('高亮',quote or quotes.get(obj.Id,'') or '',position(obj.Left,obj.Top,obj.Width,obj.Height,p.PageSetup.SlideWidth,p.PageSetup.SlideHeight))
        if obj.Type==6:
            children=list(obj.GroupItems)
            texts=[text_of(c) for c in children if text_of(c)]
            gloss=next((t for t in texts if re.match(r'^[“「]?[\u4e00-\u9fff]{1,6}[”」]?[:：]',t)),None)
            if gloss:return display_name('释义卡',re.split('[:：]',gloss,1)[0])
            return display_name('组合',next(iter(texts),'') or '',position(obj.Left,obj.Top,obj.Width,obj.Height,p.PageSetup.SlideWidth,p.PageSetup.SlideHeight))
        kind='pic' if obj.Type in (11,13) else 'graphicFrame' if obj.HasTable or obj.HasChart else 'cxnSp' if obj.Type==9 else 'sp'
        element=E.Element('{'+NS['p']+'}'+kind)
        nv=E.SubElement(element,'{'+NS['p']+'}nvSpPr');E.SubElement(nv,'{'+NS['p']+'}cNvPr',name=obj.Name)
        if text:
            body=E.SubElement(element,'{'+NS['p']+'}txBody');E.SubElement(body,'{'+NS['a']+'}t').text=text
        props=E.SubElement(element,'{'+NS['p']+'}spPr');x=E.SubElement(props,'{'+NS['a']+'}xfrm')
        E.SubElement(x,'{'+NS['a']+'}ext',cx=str(round(obj.Width*12700)),cy=str(round(obj.Height*12700)))
        if obj.HasTable:E.SubElement(element,'{'+NS['a']+'}tbl')
        role,_=classify(element,p.PageSetup.SlideWidth*12700,p.PageSetup.SlideHeight*12700)
        if not text and obj.Type==1 and role=='板框或装饰待分类':role='底板' if obj.Width>p.PageSetup.SlideWidth*.2 and obj.Height>p.PageSetup.SlideHeight*.15 else '形状'
        return display_name(role,text,position(obj.Left,obj.Top,obj.Width,obj.Height,p.PageSetup.SlideWidth,p.PageSetup.SlideHeight))
    def visit(shapes,parent=''):
        entries=[]
        for n,obj in enumerate(shapes):
            name=('底色' if n==0 else '叠色') if parent=='高亮' else describe(obj)
            if parent=='释义卡' and text_of(obj):name=display_name('释义文字',text_of(obj))
            entries.append((obj,name))
        for obj,new in unique_names(entries):
            if obj.Name!=new:changes.append((obj,obj.Name,new))
            if obj.Type==6:visit(obj.GroupItems,'高亮' if template_bars.is_brush(obj) else '释义卡' if new.startswith('释义卡｜') else '')
    for slide in p.Slides:
        if progress:progress(f'图层命名：第 {slide.SlideIndex}/{p.Slides.Count} 页')
        import highlights,core
        quotes.clear()
        for key,textbox,cell in core.walk(slide.Shapes):
            if not cell and textbox.HasTextFrame and textbox.TextFrame.HasText:
                for bar,anchor in highlights.capture(p,slide.SlideIndex,key,textbox):quotes[bar.Id]=anchor['quote']
        visit(slide.Shapes)
    applied=[]
    try:
        for obj,old,new in changes:
            match=re.match(r'^PPTCHECK_HL_(\d+)_',old)
            if match:obj.Tags.Add('PPTCHECK_HL_OWNER',match[1])
            obj.Name=new;applied.append((obj,old))
    except Exception:
        for obj,old in reversed(applied):obj.Name=old
        raise
    return p.Name,len(changes)

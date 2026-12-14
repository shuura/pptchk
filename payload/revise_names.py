from pathlib import Path
f=Path('layers.py');s=f.read_text('utf-8').replace('import re,csv,zipfile,io','import re,csv,zipfile,io,json')
s=s.replace("if text in ['词义解释','通假字','古今异义','词类活用','文言知识','收获启示','品读人物']", "if text in ['词义解释','字词解释','通假字','古今异义','词类活用','文言知识','收获启示','品读人物','人物特点']")
idx=s.index('\ndef rename_copy')
s=s[:idx]+'''
ROLE_NAMES={'环节标题':'标题','知识分类标签':'标签','释义或知识点':'释义','提问或原文问句待核查':'文字','文段待分类':'文字','短文字待分类':'文字','背景候选':'背景','衬条或分隔线候选':'长条','图片待分类':'图片','板框或装饰待分类':'形状','模板占位待核查':'占位','分隔线或连接线':'线条'}

def brief(text,limit=14):
    text=re.sub(r'\\s+','',text).strip()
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

'''+s[idx:]
s=s.replace("            for s in root.iter():", "            entries=[]\n            for s in root.iter():")
a=s.index("                brief=re.sub",s.index('def rename_copy'));b=s.index("            modified[part]",a)
s=s[:a]+'''                new=display_name(role,text)
                entries.append((nv,new))
                rows.append([page,nv.get('id'),old,new,reason])
            for nv,new in unique_names(entries):
                nv.set('name',new)
                next(r for r in rows if r[0]==page and r[1]==nv.get('id'))[3]=new
'''+s[b:]
a=s.index('def rename_live(')
s=s[:a]+'''def rename_live(p,progress=None):
    """Readable selection-pane names; IDs, stacking, groups and animations unchanged."""
    import template_bars
    changes=[]
    def text_of(obj):
        return obj.TextFrame.TextRange.Text if obj.HasTextFrame and obj.TextFrame.HasText else ''
    def describe(obj):
        text=text_of(obj)
        if template_bars.is_brush(obj):
            try:quote=json.loads(obj.Tags.Item('PPTCHECK_ANCHOR')).get('quote','')
            except (ValueError,TypeError):quote=''
            return display_name('高亮',quote or '',position(obj.Left,obj.Top,obj.Width,obj.Height,p.PageSetup.SlideWidth,p.PageSetup.SlideHeight))
        if obj.Type==6:
            children=list(obj.GroupItems)
            texts=[text_of(c) for c in children if text_of(c)]
            gloss=next((t for t in texts if re.match(r'^[“「]?[\\u4e00-\\u9fff]{1,6}[”」]?[:：]',t)),None)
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
        visit(slide.Shapes)
    applied=[]
    try:
        for obj,old,new in changes:obj.Name=new;applied.append((obj,old))
    except Exception:
        for obj,old in reversed(applied):obj.Name=old
        raise
    return p.Name,len(changes)
'''
f.write_text(s,encoding='utf-8')
f=Path('summary_layout.py');s=f.read_text('utf-8').replace('import re','import re,json',1)
s=s.replace("        if any(s.Name.startswith(f'PPTCHECK_HL_{title.Id}_') for title in labels):s.Delete()", "        try:anchor=json.loads(s.Tags.Item('PPTCHECK_ANCHOR') or '{}')\n        except ValueError:anchor={}\n        if anchor.get('shape') in {str(title.Id) for title in labels} or any(s.Name.startswith(f'PPTCHECK_HL_{title.Id}_') for title in labels):s.Delete()")
f.write_text(s,encoding='utf-8')

"""Read-only placeholder audit; explicit object deletion across slides and inherited layers."""
import re
import core


def reason(s):
    text=s.TextFrame.TextRange.Text if s.HasTextFrame else ''
    if core.is_template_filler(text,s):return '未替换的模板示例文字'
    if re.fullmatch(r'(?:单击此处|点击此处)(?:添加|输入|编辑)(?:标题|副标题|文本|文字|内容)',re.sub(r'\s+','',text)):
        return '模板编辑提示文字'
    if (s.Type==17 and not text.strip() and re.fullmatch(r'(?:标题|Title)\s*[0-9０-９]+',s.Name,re.I)
            and not s.Fill.Visible and not s.Line.Visible):
        return '空的编号标题文本框'
    if s.Type==14 and s.PlaceholderFormat.Type in (1,2,3,4,5,6,7):
        if s.PlaceholderFormat.Type in (1,3,5) and re.fullmatch(r'标题\s*(?:[0-9０-９]+|[xX])',text.strip()):
            return '未替换的编号标题占位文字'
        if not text.strip():return '未填写的原生文本占位框'
    return None


def objects(shapes,prefix=''):
    for s in shapes:
        if s.Tags.Item('PPTCHECK')=='KEEP':continue
        key=prefix+str(s.Id)
        if s.Type==6:yield from objects(s.GroupItems,key+'/')
        elif not s.HasTable:yield key,s


def collect(p,ids,cancel=None):
    rows=[]
    used={}  # A populated/protected title still needs its layout title style.
    def add(s,key,why,scope,slide,location,owner):
        t=dict(slide=slide,shape=key,name=s.Name,text=s.TextFrame.TextRange.Text if s.HasTextFrame else '',
               reason=why,scope=scope,location=location,owner=owner)
        rows.append((t,s))
    for slide in p.Slides:
        n=slide.SlideIndex
        if ids is not None and n not in ids:continue
        if ids is None:
            layout=(slide.Design.Index,slide.CustomLayout.Index)
            keep=used.setdefault(layout,set())
            for ph in slide.Shapes.Placeholders:
                typ=ph.PlaceholderFormat.Type
                if ph.Tags.Item('PPTCHECK')=='KEEP' or not reason(ph):keep.add(typ)
        for key,s in objects(slide.Shapes):
            core.checkpoint(cancel)
            why=reason(s)
            if why:add(s,key,why,'slide',n,f'第 {n} 页',slide.SlideID)
    if ids is None:
        for design in p.Designs:
            master=design.SlideMaster
            for idx,container in [(0,master)]+[(x.Index,x) for x in master.CustomLayouts]:
                layout=(design.Index,idx)
                scope='layout' if idx else 'master'
                location=f'版式「{container.Name}」' if idx else f'母版「{design.Name}」'
                for key,s in objects(container.Shapes):
                    core.checkpoint(cancel)
                    why=reason(s)
                    if s.Type==14:
                        typ=s.PlaceholderFormat.Type
                        # Master placeholders define formatting, not visible slide objects.
                        # Remove a used layout's unused title slot, not a live title style.
                        if not idx or typ not in (1,3,5) or layout not in used or used[layout]&{1,3,5}:continue
                        why='没有实际标题使用的版式标题占位框'
                    if why:add(s,key,why,scope,1,location,list(layout))
    return rows


def audit(p,ids=None,cancel=None):
    targets=[t for t,_ in collect(p,ids,cancel)]
    if not targets:return []
    t=targets[0]
    return [core.Issue(t['slide'],t['shape'] if t['scope']=='slide' else '',0,'placeholder_delete',
                       f'清理占位元素（{len(targets)}个）：查看清单后删除','',{'targets':targets,'pages':ids})]


def apply(p,issue):
    # Recheck content, identity and inherited title usage before deleting anything.
    targets=issue.value['targets']
    def identity(t):return (t['scope'],str(t['owner']),t['shape'])
    fresh={identity(t):(t,s) for t,s in collect(p,issue.value['pages'])}
    pending=[]
    for t in targets:
        row=fresh.get(identity(t))
        if not row or row[0]!=t:raise RuntimeError('占位内容或版式已变化，请重新检查。')
        pending.append(row[1])
    # Remove inheritance sources first. PowerPoint can recreate a slide title
    # when its layout changes or when a filled title placeholder is deleted.
    for t,s in reversed(list(zip(targets,pending))):
        if t['scope']!='slide':s.Delete()
    for t,s in zip(targets,pending):
        if t['scope']=='slide':s.Delete()
    pages=issue.value['pages']
    for row,s in collect(p,range(1,p.Slides.Count+1) if pages is None else pages):
        if identity(row) not in fresh and row['reason']=='未填写的原生文本占位框':s.Delete()
    issue.applied=True


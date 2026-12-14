import re

def book_name(text):
    m=re.fullmatch(r'\s*[（(]\s*选自\s*《([^》\r\n]+)》\s*[）)]\s*',text)
    return m[1] if m else None

def body_for(p,page,key,source):
    import core
    parent=key.rpartition('/')[0];found=[]
    for k,s,cell in core.walk(p.Slides(page).Shapes):
        if k==key or cell or k.rpartition('/')[0]!=parent or not s.HasTextFrame or not s.TextFrame.HasText:continue
        if s.Tags.Item('PPTCHECK')=='KEEP' or not core.in_content_area(p,s):continue
        text=s.TextFrame.TextRange.Text
        if s.Top>=source.Top+source.Height-3 and s.Left<source.Left+source.Width and s.Left+s.Width>source.Left and len(re.findall('[，。；！？]',text))>=3:
            found.append((k,s))
    return found[0] if len(found)==1 else None

def format_body(s):
    tr=s.TextFrame2.TextRange
    for i in range(tr.GetParagraphs().Count,0,-1):
        q=tr.GetParagraphs(i)
        if not q.Text.strip():continue
        sizes=[]
        for j in range(1,q.GetRuns().Count+1):
            run=q.GetRuns(j);sizes.extend([float(run.Font.Size)]*len(run.Text))
        size=max(set(sizes),key=sizes.count) if sizes else 24
        m=re.match(r'^[ \t\u3000]+',q.Text)
        if m:q.GetCharacters(1,len(m[0])).Delete()
        q=tr.GetParagraphs(i);q.ParagraphFormat.Alignment=1;q.ParagraphFormat.FirstLineIndent=2*size

def apply(p,page,key,source):
    import core,highlights
    book=book_name(source.TextFrame.TextRange.Text)
    pair=body_for(p,page,key,source)
    if not book or pair is None:raise RuntimeError('无法唯一确认出处下方的正文，未自动移动，请人工确认。')
    bodykey,body=pair
    region=core.content_region() or [7,13,92,92]
    bottom=p.PageSetup.SlideHeight*region[3]/100
    size=min(20,max(12,float(source.TextFrame.TextRange.Characters(1,1).Font.Size)))
    height=size*1.8;top=source.Top
    citation_top=bottom-height;available=citation_top-12-top
    if available<40:raise RuntimeError('本页没有足够空间放置正文与出处。')
    temp=body.Duplicate().Item(1)
    try:
        temp.TextFrame2.AutoSize=0;temp.TextFrame2.VerticalAnchor=1
        temp.Top=top;temp.Height=available;format_body(temp)
        if temp.TextFrame2.TextRange.BoundHeight+temp.TextFrame2.MarginTop+temp.TextFrame2.MarginBottom>available:
            raise RuntimeError('正文左对齐后超出可用区域，请扩大区域或拆页；未移动原文。')
    finally:temp.Delete()
    bindings=highlights.capture(p,page,bodykey,body)
    body.TextFrame2.AutoSize=0;body.TextFrame2.VerticalAnchor=1
    body.Top=top;body.Height=available;format_body(body)
    highlights.realign(body,bindings)
    source.TextFrame2.AutoSize=0;source.TextFrame2.VerticalAnchor=1
    source.Left=body.Left;source.Width=body.Width;source.Top=citation_top;source.Height=height
    tr=source.TextFrame2.TextRange;tr.Text=f'——选自《{book}》'
    tr.Font.Size=size;tr.Font.Fill.ForeColor.RGB=10526880
    tr.ParagraphFormat.Alignment=3;tr.ParagraphFormat.FirstLineIndent=0;tr.ParagraphFormat.LeftIndent=0

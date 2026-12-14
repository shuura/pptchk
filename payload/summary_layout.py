"""Reflow the recognized two-row classical lesson summary template."""
import re,json

LABELS={'文言知识','品读人物','收获启示','总结与收获','明白道理','人物特点'}
def label(text):return re.sub(r'\s+','',text) in LABELS

def remove_duplicates(shape,deletes):
    tr=shape.TextFrame2.TextRange
    for index in reversed(deletes):tr.GetParagraphs(index).Delete()
    if deletes:
        while tr.Text.endswith('\r'):tr.GetCharacters(len(tr.Text),1).Delete()

def duplicate_paragraphs(text,seen):
    delete=[]
    for i,line in enumerate(text.split('\r'),1):
        parts=re.split(r'\s{2,}',line.strip())
        pairs=[]
        for part in parts:
            m=re.fullmatch(r'([^：:]{1,6})[:：]\s*([^：:]+)',part)
            if not m:break
            pairs.append(tuple(re.sub(r'[\s。．.]','',v) for v in m.groups()))
        else:
            if pairs and all(pair in seen for pair in pairs):delete.append(i)
            seen.update(pairs)
    return delete

def structure(slide):
    shapes=list(slide.Shapes)
    labels=[s for s in shapes if s.HasTextFrame and s.TextFrame.HasText and label(s.TextFrame.TextRange.Text)]
    if len(labels)!=2 or not any(s.TextFrame.TextRange.Text.strip()=='文言知识' for s in labels):return None
    labels.sort(key=lambda s:s.Top)
    lines=[s for s in shapes if (s.Type==9 or s.Connector==-1) and s.Height<3 and s.Width>300 and labels[0].Top<s.Top<labels[1].Top]
    if len(lines)!=1:return None
    divider=lines[0]
    right=[s for s in shapes if s.HasTextFrame and s.TextFrame.HasText and s.Left>max(l.TextFrame.TextRange.BoundLeft+l.TextFrame.TextRange.BoundWidth for l in labels)+10]
    upper=sorted([s for s in right if s.Top<divider.Top],key=lambda s:s.Top)
    lower=sorted([s for s in right if s.Top>=divider.Top],key=lambda s:s.Top)
    if not upper or not lower:return None
    return labels,divider,upper,lower

def compact_text(s):
    tr=s.TextFrame.TextRange
    tr.ParagraphFormat.SpaceWithin=1.05
    tr.ParagraphFormat.SpaceBefore=0;tr.ParagraphFormat.SpaceAfter=0
    for i in range(1,tr.Runs().Count+1):
        run=tr.Runs(i);run.Font.Size=min(run.Font.Size,20)

class NoRoom(RuntimeError):pass

def reflow(p,slide,compact=False):
    import core
    parts=structure(slide)
    if not parts:raise RuntimeError('未识别到文言知识/下栏标题及横向分隔线，未自动重排。')
    labels,line,upper,lower=parts
    if any(s.Tags.Item('PPTCHECK')=='KEEP' for s in labels+[line]+upper+lower):raise RuntimeError('总结页对象标记为保持原样，未重排。')
    # Align actual first-line text origins, not textbox edges; preserve lower indentation.
    def first_x(shape):
        tr=shape.TextFrame.TextRange
        for i,c in enumerate(tr.Text,1):
            if not c.isspace():return tr.Characters(i,1).BoundLeft
        return shape.Left
    target=first_x(lower[0]);dx=target-min(first_x(s) for s in upper)
    widths={s.Id:min(float(s.Width),p.PageSetup.SlideWidth*.94-(s.Left+dx)) for s in upper}
    if any(s.Left+dx<0 or widths[s.Id]<2*float(s.TextFrame.TextRange.Font.Size) for s in upper):
        raise RuntimeError('知识区对齐后可用宽度不足，请调整文本框位置。')
    region=core.content_region() or [7,13,92,92]
    top=max(region[1]*p.PageSetup.SlideHeight/100+12,min(s.Top for s in upper)-24)
    # Preserve the established top on subsequent runs.
    saved=slide.Tags.Item('PPTCHECK_SUMMARY_TOP')
    if saved:top=max(region[1]*p.PageSetup.SlideHeight/100+12,float(saved))
    bottom=min(region[3]*p.PageSetup.SlideHeight/100,p.PageSetup.SlideHeight*.87)
    gap=16;seen=set();plans=[];copies=[]
    try:
        for s in upper+lower:
            temp=s.Duplicate().Item(1);copies.append(temp)
            if s.Id in widths:temp.Width=widths[s.Id]
            deletes=duplicate_paragraphs(temp.TextFrame2.TextRange.Text,seen) if s in upper else []
            remove_duplicates(temp,deletes)
            if compact:compact_text(temp)
            temp.TextFrame2.AutoSize=0;temp.TextFrame2.VerticalAnchor=1
            height=temp.TextFrame2.TextRange.BoundHeight+temp.TextFrame2.MarginTop+temp.TextFrame2.MarginBottom+3
            plans.append((s,deletes,height))
        def rows(entries):
            result=[]
            for entry in entries:
                if result and abs(entry[0].Top-result[-1][0][0].Top)<3:result[-1].append(entry)
                else:result.append([entry])
            return result
        upper_rows=rows(plans[:len(upper)]);lower_rows=rows(plans[len(upper):])
        def extent(rows):return sum(max(e[2] for e in row) for row in rows)+gap*(len(rows)-1)
        total=extent(upper_rows)+extent(lower_rows)+2*gap
        if total>bottom-top:raise NoRoom('本页可用高度不足，请核查虚线位置和字号；只有古今异义可在空间不足时统一简写。')
        split=top+extent(upper_rows)+gap
    finally:
        for temp in copies:temp.Delete()
    for s in upper:s.Left+=dx;s.Width=widths[s.Id]
    for section,y in ((upper_rows,top),(lower_rows,split+gap)):
        for row in section:
            for s,deletes,height in row:
                remove_duplicates(s,deletes)
                if compact:compact_text(s)
                s.TextFrame2.AutoSize=0;s.TextFrame2.VerticalAnchor=1;s.Top=y;s.Height=height
            y+=max(e[2] for e in row)+gap
    line.Top=split
    slide.Tags.Add('PPTCHECK_SUMMARY_TOP',str(top))
    # Keep section labels beside the actual content, not the unused page area.
    labels[0].Top=top+(extent(upper_rows)-labels[0].Height)/2
    labels[1].Top=split+gap+(extent(lower_rows)-labels[1].Height)/2
    # Delete only tool-generated highlights attached to these exact labels.
    for s in list(slide.Shapes):
        try:anchor=json.loads(s.Tags.Item('PPTCHECK_ANCHOR') or '{}')
        except ValueError:anchor={}
        if (anchor.get('shape') or s.Tags.Item('PPTCHECK_HL_OWNER')) in {str(title.Id) for title in labels} or any(s.Name.startswith(f'PPTCHECK_HL_{title.Id}_') for title in labels):s.Delete()

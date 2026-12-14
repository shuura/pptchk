"""Readable consequences of vertical spill, not shape-to-shape collisions."""


def rect(r):
    x,y=float(r.BoundLeft),float(r.BoundTop)
    return x,y,x+float(r.BoundWidth),y+float(r.BoundHeight)


def overlaps(a,b):
    return min(a[2],b[2])>max(a[0],b[0]) and min(a[3],b[3])>max(a[1],b[1])


def glyphs(line):
    for i in range(1,line.Length+1):
        ch=line.Characters(i,1)
        if not ch.Text.strip():continue
        l,t,r,b=rect(ch);dx=(r-l)*.2;dy=(b-t)*.25
        yield l+dx,t+dy,r-dx,b-dy


def lines(shape):
    tr=shape.TextFrame.TextRange
    for i in range(1,tr.Lines().Count+1):
        line=tr.Lines(i,1)
        if line.Text.strip():yield line


def audit(p,by_page,cancel):
    from core import Issue,checkpoint
    issues=[];height=float(p.PageSetup.SlideHeight)
    for page,shapes in by_page.items():
        objects=[]
        for key,s in shapes:
            checkpoint(cancel)
            if not s.Visible or s.Rotation%360 or s.TextFrame2.Orientation!=1:continue
            tr=s.TextFrame.TextRange
            objects.append((key,s,rect(tr)))
        for key,s,area in objects:
            checkpoint(cancel);bottom=float(s.Top+s.Height)
            if area[3]<=min(bottom,height):continue
            peers=[(v,a) for k,v,a in objects if k!=key and overlaps(a,area) and a[3]>bottom]
            if not peers and area[3]<=height:continue
            reason=None
            for line in lines(s):
                bounds=rect(line);quote=line.Text.strip()[:32]
                if bounds[3]>height and any(ch[3]>height for ch in glyphs(line)):
                    reason=f'「{quote}」的文字超出幻灯片下缘，请定位查看。';break
                if bounds[3]<=bottom:continue
                for other,a in peers:
                    if not overlaps(bounds,a):continue
                    for target in lines(other):
                        if not overlaps(bounds,rect(target)):continue
                        tail=[g for g in glyphs(line) if g[3]>bottom]
                        if any(overlaps((g[0],max(bottom,g[1]),g[2],g[3]),h) for h in glyphs(target) for g in tail):
                            reason=f'「{quote}」超出框底，与「{target.Text.strip()[:32]}」的文字位置重叠，请定位查看。';break
                    if reason:break
                if reason:break
            if reason:issues.append(Issue(page,key,0,'review',reason,s.TextFrame.TextRange.Text))
    return issues

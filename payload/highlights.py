"""Keep rectangle, rounded and parallelogram backing shapes bound to their text."""
import json,re
from bisect import bisect_right
from statistics import median
import template_bars

def compact(text):return re.sub(r'\s+','',text)

def make_anchor(key,text,start,end):
    return {'shape':key,'quote':compact(text[start:end]),'context':compact(text),'offset':len(compact(text[:start]))}

def anchor_start(anchor, normalized):
    quote=anchor.get('quote')
    if not isinstance(quote,str) or not quote:
        return None
    offset=anchor.get('offset')
    if anchor.get('context')==normalized and isinstance(offset,int) and offset>=0 and normalized[offset:offset+len(quote)]==quote:
        return offset
    if normalized.count(quote)==1:
        return normalized.index(quote)
    return None

def behind(slide,bar_key,text_key):
    bars=bar_key.split('/');texts=text_key.split('/');shapes=slide.Shapes
    for a,b in zip(bars,texts):
        if not a.isdigit() or not b.isdigit():return False
        left=next((s for s in shapes if s.Id==int(a)),None)
        right=next((s for s in shapes if s.Id==int(b)),None)
        if left is None or right is None:return False
        if a!=b:return left.ZOrderPosition<right.ZOrderPosition
        if left.Type!=6:return False
        shapes=left.GroupItems
    return False

def capture(p,page,key,textbox,*,vertical_slop=0,objects=None):
    tr=textbox.TextFrame.TextRange
    chars=None
    bindings=[]
    slide=p.Slides(page)
    if objects is None:objects=list(template_bars.atoms(slide.Shapes))
    for other,bar,_ in objects:
        if other==key:continue
        if bar.Tags.Item('PPTCHECK')=='KEEP':continue
        if bar.Visible != -1 or (bar.HasTextFrame and bar.TextFrame.HasText):continue
        saved=bar.Tags.Item('PPTCHECK_ANCHOR')
        if saved:
            try:
                anchor=json.loads(saved)
                if str(anchor['shape'])==key:
                    anchor['_slide']=slide
                    bindings.append((bar,anchor))
            except (ValueError,KeyError,TypeError):pass
            continue
        if not behind(slide,other,key):continue
        picture = bar.Type in (11, 13)
        native = template_bars.is_brush(bar)
        if not native:
            if abs(bar.Rotation) > .1:continue
            if picture:
                if bar.Width < bar.Height * 2:continue
            elif (bar.Type != 1 or bar.AutoShapeType not in (1, 2, 5)
                  or bar.Fill.Visible != -1 or bar.Fill.Type != 1 or bar.Line.Visible != 0
                  or not .2 <= bar.Fill.Transparency < 1):
                continue
        if chars is None:
            chars = []
            for index, ch in characters(tr, tr.Text, range(len(tr.Text))):
                chars.append((index, ch.BoundLeft, ch.BoundTop, ch.BoundWidth, ch.BoundHeight))
        left, top, width, height = bar.Left, bar.Top, bar.Width, bar.Height
        hit = [(i,x,y,w,h) for i,x,y,w,h in chars
               if .18*h <= height <= 1.2*h and left <= x+w/2 <= left+width
               and top-vertical_slop*h <= y+.65*h <= top+height+vertical_slop*h]
        if not hit:continue
        a,x,y,_,h = hit[0]
        b = hit[-1][0]
        if len(compact(tr.Text[a:b+1])) != len(hit):continue
        if any(min(y+h,j+k)-max(y,j) <= .5*min(h,k) for _,_,j,_,k in hit):continue
        # A plain strip should end close to the characters it covers.
        if not native and (left < x-h/2 or left+width > max(left_edge+w for _,left_edge,_,w,_ in hit)+h/2):
            continue
        # Exclude shared/decorative rectangles overlapping a second text box.
        ambiguous=False
        for otherkey,otherbox,_ in objects:
            if otherkey==key or not otherbox.HasTextFrame or not otherbox.TextFrame.HasText:continue
            r=otherbox.TextFrame.TextRange
            if r.BoundLeft<bar.Left+bar.Width and r.BoundLeft+r.BoundWidth>bar.Left and r.BoundTop<bar.Top+bar.Height and r.BoundTop+r.BoundHeight>bar.Top:
                ambiguous=True;break
        if ambiguous:continue
        anchor=make_anchor(key,tr.Text,a,b+1)
        if picture:
            from picture_highlights import brush_color
            color=brush_color(bar)
            if color is None:continue
            anchor['_picture_color']=color
        anchor['_slide']=slide
        bindings.append((bar,anchor))
    return bindings

def characters(tr, text, indices):
    offset = 1
    offsets = []
    for char in text:
        offsets.append(offset)
        offset += 1 if ord(char) <= 0xFFFF else 2
    for i in indices:
        char = text[i]
        if not char.isspace():
            yield i, tr.Characters(offsets[i], 1 if ord(char) <= 0xFFFF else 2)


def span_lines(tr, text, indices, autofit=False):
    from glyph_edges import ink_edges

    starts = [tr.Lines(i,1).Start for i in range(1,tr.Lines().Count+1)]
    lines = []
    for i, ch in characters(tr, text, indices):
        x, y, w, h = ch.BoundLeft, ch.BoundTop, ch.BoundWidth, ch.BoundHeight
        size = float(ch.Font.Size)
        line_number = bisect_right(starts,ch.Start)
        line = lines[-1] if lines else None
        if line is None or line['number'] != line_number:
            line = dict(number=line_number, top=y, bottom=y+h, left=(x, i, ch), right=(x+w, i, ch), size=size, scales=[])
            lines.append(line)
        line['top'] = min(line['top'], y)
        line['bottom'] = max(line['bottom'], y+h)
        if x < line['left'][0]:
            line['left'] = x, i, ch
        if x+w >= line['right'][0]:
            line['right'] = x+w, i, ch
        line['size'] = max(line['size'], size)
        if autofit and size > 0 and w > 0 and '一' <= text[i] <= '鿿':
            # Han advance measures the rendered em when Font.Size is nominal.
            line['scales'].append(w / size)

    bounds = []
    for line in lines:
        left, first, first_range = line['left']
        right, last, last_range = line['right']
        ink_left = ink_edges(first_range, text[first])[0]
        ink_right = ink_edges(last_range, text[last])[1]
        if ink_left < ink_right:
            left, right = ink_left, ink_right
        top, bottom, em = line['top'], line['bottom'], line['size']
        if line['scales']:
            em *= min(1, median(line['scales']))
        elif autofit:
            em = min(em, bottom-top)
        bounds.append((left, top, right, bottom, em))
    return bounds


def realign(textbox,bindings):
    if not bindings:return
    import template_bars
    tr=textbox.TextFrame.TextRange;text=tr.Text;normalized=compact(text)
    indices=[i for i,c in enumerate(text) if not c.isspace()]
    autofit = textbox.TextFrame2.AutoSize == 2
    families={}
    for bar,anchor in bindings:
        start=anchor_start(anchor,normalized)
        if start is None:raise RuntimeError('衬条对应的文字已变化，请重新确认高亮范围。')
        quote=anchor['quote']
        family=f'{anchor["shape"]}:{start}:{quote}'
        if family not in families:families[family]=[[],anchor,start,len(quote)]
        families[family][0].append(bar)
    with template_bars.sources() as sources:
        for family,(bars,anchor,start,length) in families.items():
            lines=span_lines(tr,text,indices[start:start+length],autofit)
            source,_=template_bars.choose(bars[0],sources,anchor.get('_picture_color'))
            slide=anchor['_slide']
            saved={k:v for k,v in anchor.items() if not k.startswith('_') and k!='layer'}
            saved.update(context=normalized,offset=start,family=family,version=5)
            whole=[b for b in bars if template_bars.is_fixed(b)]
            legacy=[b for b in bars if not template_bars.is_fixed(b)]
            # Never duplicate component rectangles. Every visual line owns one native group.
            for n,line in enumerate(lines):
                brush=whole[n] if n<len(whole) else template_bars.new_brush(slide,source)
                brush.LockAspectRatio=0
                brush.Left,brush.Top,brush.Width,brush.Height=template_bars.brush_geometry(*line)
                brush.Tags.Add('PPTCHECK_BRUSH','5')
                brush.Tags.Add('PPTCHECK_ANCHOR',json.dumps(dict(saved,part=n),ensure_ascii=False))
                # Place the whole brush immediately behind its text (or its containing group).
                if n>=len(whole):
                    root=int(anchor['shape'].split('/')[0])
                    target=next(s for s in slide.Shapes if s.Id==root)
                    while brush.ZOrderPosition>target.ZOrderPosition:brush.ZOrder(3)
            for extra in whole[len(lines):]+legacy:extra.Delete()

def create(p,page,key,textbox,value):
    """Create editable strips from the template, immediately binding their text span."""
    import template_bars
    text=textbox.TextFrame.TextRange.Text;a=value['start'];z=value['end']
    anchor=make_anchor(key,text,a,z);anchor['_slide']=p.Slides(page)
    with template_bars.sources() as sources:
        color,source=next(iter(sources.items()))
        bar=template_bars.new_brush(p.Slides(page),source)
    try:
        bar.Name=value['name']+'_0'
        root=int(key.split('/')[0])
        target=next(s for s in anchor['_slide'].Shapes if s.Id==root)
        while bar.ZOrderPosition>target.ZOrderPosition:bar.ZOrder(3)
        realign(textbox,[(bar,anchor)])
    except Exception:
        bar.Delete()
        raise

def needs_repair(textbox,bindings):
    tr=textbox.TextFrame.TextRange;text=tr.Text;normalized=compact(text)
    indices=[i for i,c in enumerate(text) if not c.isspace()]
    seen=set()
    for brush,a in bindings:
        if not template_bars.is_fixed(brush) or a.get('version')!=5:return True
        token=(a['shape'],a['offset'],a['quote'],a.get('part',0))
        if token in seen:return True
        seen.add(token)
        quote=a['quote'];start=a.get('offset')
        if not (a.get('context')==normalized and isinstance(start,int) and normalized[start:start+len(quote)]==quote):
            if normalized.count(quote)!=1:continue
            start=normalized.index(quote)
        lines=span_lines(tr,text,indices[start:start+len(quote)],textbox.TextFrame2.AutoSize == 2)
        part=a.get('part',0)
        if part>=len(lines):return True
        expected=template_bars.brush_geometry(*lines[part])
        if any(abs(v-w)>1 for v,w in zip((brush.Left,brush.Top,brush.Width,brush.Height),expected)):return True
    return False

def red_clauses(textbox):
    """Get punctuation-delimited spans from marked passages."""
    import core
    from red_review import is_red

    if textbox.Type == 15:return []
    tr=textbox.TextFrame.TextRange
    text=tr.Text
    allowed = []
    offset = 0
    explicit_body = textbox.Tags.Item('PPTCHECK') == 'BODY'
    for paragraph in text.split('\r'):
        start, end = offset, offset + len(paragraph)
        if explicit_body or core.paragraph_role(paragraph.replace('\v', '')) == 'prose':
            allowed.append((start, end))
        offset = end + 1
    if not allowed:return []

    styled = textbox.TextFrame2.TextRange
    for i in range(1, styled.GetRuns().Count + 1):
        font = styled.GetRuns(i).Font
        if font.Fill.Type != 1 or font.Line.Visible == -1 or font.Glow.Radius > 0 or font.Shadow.Visible == -1:
            return []
    red = set()
    offset = 0
    for i in range(1, tr.Runs().Count + 1):
        run = tr.Runs(i)
        end = offset + len(run.Text)
        try:
            if is_red(run.Font.Color.RGB):
                red.update(offset + j for j, char in enumerate(run.Text) if char.isalnum())
        except Exception:
            pass
        offset = end
    spans = []
    for start, end in allowed:
        for m in re.finditer(r'[^，,。！？!?；;]+[，,。！？!?；;]*', text[start:end]):
            a, b = start + m.start(), start + m.end()
            if any(i in red for i in range(a, b)):
                spans.append((a, b))
    return spans


def clause_bindings(textbox,bindings,key):
    text=textbox.TextFrame.TextRange.Text;norm=compact(text)
    targets=[make_anchor(key,text,a,b) for a,b in red_clauses(textbox)]
    result=[];covered=set();changed=False
    for bar,old in bindings:
        start=old.get('offset',0);quote=old['quote']
        if old.get('context')!=norm:
            if norm.count(quote)!=1:
                result.append((bar,old));continue
            start=norm.index(quote)
        hits=[(i,a) for i,a in enumerate(targets) if start<a['offset']+len(a['quote']) and a['offset']<start+len(quote)]
        if hits:
            # One existing strip is reused for the first clause; further clauses are created separately.
            i,a=hits[0];covered.add(i)
            updated=dict(old,**a)
            changed|=start!=a['offset'] or quote!=a['quote']
            result.append((bar,updated))
        else:result.append((bar,old))
    return result,[a for i,a in enumerate(targets) if i not in covered],changed

def clause_problem(textbox,bindings):
    updated,missing,changed=clause_bindings(textbox,bindings,'check')
    return bool(missing or changed or (bindings and needs_repair(textbox,bindings)))


def repair_clauses(p,page,key,textbox):
    bindings=capture(p,page,key,textbox)
    updated,missing,_=clause_bindings(textbox,bindings,key)
    realign(textbox,updated)
    text=textbox.TextFrame.TextRange.Text
    indices=[i for i,c in enumerate(text) if not c.isspace()]
    for anchor in missing:
        start=indices[anchor['offset']]
        end=indices[anchor['offset']+len(anchor['quote'])-1]+1
        create(p,page,key,textbox,{'start':start,'end':end,'name':f'PPTCHECK_HL_{textbox.Id}_{start}_{end}'})

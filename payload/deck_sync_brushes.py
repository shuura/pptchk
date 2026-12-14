"""Reflow existing highlight shapes with their text during cross-slide sync."""
from collections import defaultdict
from dataclasses import dataclass
import json

import highlights
import template_bars
import text_readability


GEOMETRY = ('Left', 'Top', 'Width', 'Height')


@dataclass(frozen=True)
class Brush:
    id: int
    bounds: tuple
    layer: int
    saved: str
    start: int
    quote: str
    part: int


def capture(deck, slide, body, box):
    """Return the identified brushes and any reason the body must stay put."""
    if not body.style:
        return (), ''
    objects = list(template_bars.atoms(slide.Shapes))
    key = str(body.id)
    paths = {path for path,_,_ in objects}
    paths.update(str(shape.Id) for shape in slide.Shapes)
    text = box.TextFrame.TextRange.Text
    normalized = highlights.compact(text)
    candidates = set()
    recovered = []
    for path, shape, _ in objects:
        if shape.Id == body.id or shape.Visible != -1 or (shape.HasTextFrame and shape.TextFrame.HasText):
            continue
        saved = shape.Tags.Item('PPTCHECK_ANCHOR')
        if saved:
            try:
                anchor = json.loads(saved)
                owner = str(anchor.get('shape'))
                if owner == key:
                    candidates.add(path)
                elif owner not in paths and template_bars.is_brush(shape) and anchor.get('context') == normalized:
                    start = highlights.anchor_start(anchor,normalized)
                    part = anchor.get('part',0)
                    if start is not None and isinstance(part,int):
                        tr = box.TextFrame.TextRange
                        indices = [i for i,c in enumerate(text) if not c.isspace()]
                        lines = highlights.span_lines(tr,text,indices[start:start+len(anchor['quote'])],box.TextFrame2.AutoSize == 2)
                        if 0 <= part < len(lines):
                            left,top,right,bottom,_ = lines[part]
                            center = (shape.Left+shape.Width/2,shape.Top+shape.Height/2)
                            if left <= center[0] <= right and top <= center[1] <= bottom:
                                candidates.add(path)
                                if shape.Tags.Item('PPTCHECK').upper() != 'KEEP':
                                    recovered.append((shape,anchor))
                continue
            except (ValueError, AttributeError):
                pass
        if shape.Type not in (1,5,6,11,13) or shape.ZOrderPosition >= body.layer:
            continue
        x,y,w,h = (float(getattr(shape,name)) for name in GEOMETRY)
        if h <= 0 or w <= h or not any(.18*(b-t) <= h <= 1.2*(b-t) and
                                       text_readability.overlaps((x,y,x+w,y+h),(l,t,r,b))
                                       for l,t,r,b in body.ink):
            continue
        if template_bars.is_brush(shape) or (
            shape.Type in (1,5) and shape.Fill.Visible == -1 and shape.Fill.Type == 1
            and shape.Line.Visible == 0 and .18 <= float(shape.Fill.Transparency) < 1
        ):
            candidates.add(path)
    if not candidates:
        return (), ''
    if not body.ink:
        return (), '衬条依附于旋转或非横排文字，保留原样'

    links = highlights.capture(deck,slide.SlideIndex,key,box,objects=objects) + recovered
    paths = {int(shape.Id): path for path,shape,_ in objects}
    if candidates - {paths[int(shape.Id)] for shape,_ in links}:
        return (), '衬条对应的文字无法确认，保留原样'
    if any('/' in paths[int(shape.Id)] or shape.ZOrderPosition >= body.layer
           or abs(shape.Rotation) > .1 or shape.Type not in (1,5,6,11,13)
           for shape,_ in links):
        return (), '衬条的组合、层级或旋转需手动处理'
    ids = {int(shape.Id) for shape,_ in links}
    sequences = slide.TimeLine
    if any(int(effect.Shape.Id) in ids for sequence in
           (sequences.MainSequence,*sequences.InteractiveSequences) for effect in sequence):
        return (), '衬条带动画，保留原样'

    brushes = []
    for shape,anchor in links:
        quote = anchor.get('quote')
        part = anchor.get('part',0)
        start = highlights.anchor_start(anchor,normalized)
        if start is None or not isinstance(part,int) or part < 0:
            return (), '衬条对应的文字无法确认，保留原样'
        bounds = tuple(round(float(getattr(shape,name)),4) for name in GEOMETRY)
        brushes.append(Brush(int(shape.Id),bounds,int(shape.ZOrderPosition),
                             shape.Tags.Item('PPTCHECK_ANCHOR'),start,quote,part))
    brushes.sort(key=lambda brush: (brush.start,brush.quote,brush.part,brush.layer))
    return tuple(brushes), ''


def layout(box, brushes):
    """Map each anchored span to PowerPoint's actual lines and glyph bounds."""
    tr = box.TextFrame.TextRange
    text = tr.Text
    normalized = highlights.compact(text)
    indices = [i for i,char in enumerate(text) if not char.isspace()]
    families = defaultdict(list)
    for brush in brushes:
        families[brush.start,brush.quote].append(brush)
    result = []
    for (start,quote), family in families.items():
        end = start + len(quote)
        if normalized[start:end] != quote:
            raise RuntimeError('同步时衬条对应的文字已变化。')
        lines = highlights.span_lines(tr,text,indices[start:end],box.TextFrame2.AutoSize == 2)
        bounds = tuple(template_bars.brush_geometry(*line) for line in lines)
        if not bounds or any(w <= 0 or h <= 0 for _,_,w,h in bounds):
            raise RuntimeError('无法读取衬条对应的文字行。')
        result.append((tuple(family),bounds))
    return tuple(result)


def reflow(slide, box, before, after):
    """Keep each original shape style, duplicating only when the span gains a line."""
    shapes = {int(shape.Id): shape for shape in slide.Shapes}
    text = highlights.compact(box.TextFrame.TextRange.Text)
    for (_,old_bounds),(family,bounds) in zip(before,after):
        if old_bounds == bounds:
            continue
        originals = [shapes[brush.id] for brush in family]
        first = originals[0]
        start,quote = family[0].start,family[0].quote
        anchor = {'shape': str(box.Id), 'quote': quote, 'context': text, 'offset': start,
                  'family': f'{box.Id}:{start}:{quote}', 'version': 5}
        for part,geometry in enumerate(bounds):
            if part < len(originals):
                brush = originals[part]
            else:
                brush = first.Duplicate().Item(1)
                while brush.ZOrderPosition > first.ZOrderPosition + 1:
                    brush.ZOrder(3)
            locked = brush.LockAspectRatio
            brush.LockAspectRatio = 0
            try:
                for name,value in zip(GEOMETRY,geometry):
                    setattr(brush,name,value)
            finally:
                brush.LockAspectRatio = locked
            brush.Tags.Add('PPTCHECK_ANCHOR',json.dumps(dict(anchor,part=part),ensure_ascii=False))
            if brush.ZOrderPosition >= box.ZOrderPosition or any(
                abs(float(getattr(brush,name))-value) > .1 for name,value in zip(GEOMETRY,geometry)
            ):
                raise RuntimeError(f'第 {slide.SlideIndex} 页的衬条未能跟随文字重排。')
        for extra in originals[len(bounds):]:
            extra.Delete()

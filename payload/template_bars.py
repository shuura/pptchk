"""Two-layer text brush from template slide 2 (not slide 9 annotation strips)."""
from contextlib import contextmanager
from functools import lru_cache
from zipfile import ZipFile
from lxml import etree
from resources import TEMPLATE
import core

@lru_cache(maxsize=1)
def specs():
    ns={'a':'http://schemas.openxmlformats.org/drawingml/2006/main','p':'http://schemas.openxmlformats.org/presentationml/2006/main'}
    with ZipFile(TEMPLATE) as z:root=etree.fromstring(z.read('ppt/slides/slide2.xml'))
    result={}
    for gid in (40,37,34,62):
        shape=root.xpath('//p:sp[p:nvSpPr/p:cNvPr/@id="%s"]'%gid,namespaces=ns)[0]
        assert len(shape.xpath('p:spPr/a:custGeom/a:pathLst/a:path',namespaces=ns))==2
        fill=shape.find('p:spPr/a:solidFill/a:srgbClr',ns);color=int.from_bytes(bytes.fromhex(fill.get('val')),'little')
        result[color]={'height':int(shape.find('p:spPr/a:xfrm/a:ext',ns).get('cy'))/12700,'group':gid}
    return result

@contextmanager
def sources():yield specs()

def nominal_height():return next(iter(specs().values()))['height']

def choose(bar,bars,picture_color=None):
    color = color_of(bar)&0xFFFFFF if picture_color is None else picture_color
    old={0x5CADF2:0x39B4F4,0x6DCE6F:0x28C42C,0xEBC177:0xF4A548,0x6767FD:0x5F5FF0}
    color=old.get(color,color)
    if color not in bars:
        color=min(bars,key=lambda c:sum((a-b)**2 for a,b in zip(core.rgb(color),core.rgb(c))))
    return bars[color],color

def is_fixed(s):return s.Type!=6 and (s.AlternativeText=='PPTChecker.FixedOffsetBrush.v1' or s.Tags.Item('PPTCHECK_BRUSH')=='5')

def is_brush(s):
    if is_fixed(s):return True
    if s.Type!=6:return False
    if s.Tags.Item('PPTCHECK_BRUSH')=='4':return True
    children=list(s.GroupItems)
    return len(children)==2 and all(c.Type==1 and c.AutoShapeType==1 and not c.TextFrame.HasText and abs(c.Fill.Transparency-.75)<.01 for c in children) and children[0].Fill.ForeColor.RGB==children[1].Fill.ForeColor.RGB

def atoms(shapes,prefix=''):
    for s in shapes:
        key=prefix+str(s.Id)
        if s.Type==6 and not is_brush(s):yield from atoms(s.GroupItems,key+'/')
        else:yield key,s,False

def color_of(s):return int((s.GroupItems(1) if s.Type==6 else s).Fill.ForeColor.RGB)

def new_brush(slide,source):
    app=core.win32com.client.Dispatch('PowerPoint.Application')
    deck=None;owned=False
    for p in app.Presentations:
        if str(p.FullName).casefold()==str(TEMPLATE).casefold():deck=p;break
    if deck is None:deck=app.Presentations.Open(str(TEMPLATE),True,False,False);owned=True
    try:
        original=next(s for s in deck.Slides(2).Shapes if s.Id==source['group'])
        original.Copy();brush=slide.Shapes.Paste().Item(1)
        brush.Tags.Add('PPTCHECK_BRUSH','5')
        return brush
    finally:
        if owned:deck.Close()

def brush_geometry(left, top, right, bottom, em):
    height = em
    pad = .04 * em
    # Extra leading in PowerPoint's bounds can put the center above the ink.
    leading = max(0.0, bottom-top-1.2*em)
    center = (top+bottom)/2 + min(.08*em, leading*.15)
    return left-pad, center-height/2, right-left+2*pad, height

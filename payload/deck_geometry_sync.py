"""Copy a selected PowerPoint object's geometry to matching objects on other slides."""
from dataclasses import dataclass, replace
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import tkinter as tk
from tkinter import messagebox, ttk

import pythoncom
import deck_sync_brushes
import text_readability


GEOMETRY = ('Left', 'Top', 'Width', 'Height')
ADAPT = '按样板对齐，按内容适配'
EXACT = '同步位置和大小'
STABLE = '翻页稳定（统一版式）'


@dataclass(frozen=True)
class Shape:
    id: int
    kind: tuple
    name: str
    text: str
    tag: str
    protected: bool
    bounds: tuple
    style: tuple = ()
    border: bool = False
    visible: bool = True
    ink: tuple = ()
    layer: int = 0


@dataclass(frozen=True)
class Row:
    page: int
    slide_id: int
    shape: Shape | None
    status: str
    matched_by: str = ''
    wanted: tuple | None = None
    frame: Shape | None = None
    candidates: tuple = ()
    height_limit: float = 0
    fit: tuple = ()
    spacing: tuple = ()
    wrap: bool = False
    fixed_box: bool = False
    flow: tuple = ()
    visual: tuple = ()
    brushes: tuple = ()


@dataclass(frozen=True)
class Leading:
    paragraph: int
    old_rule: int
    old: float
    new_rule: int
    new: float


def read_shape(shape):
    typ = int(shape.Type)
    subtype = int(shape.AutoShapeType) if typ == 1 else int(shape.PlaceholderFormat.Type) if typ == 14 else None
    text = ''
    style = ()
    ink = ()
    if shape.HasTextFrame:
        tr = shape.TextFrame.TextRange
        text = (tr.Text or '').replace('\r\n','\r')
        if text.strip():
            frame = shape.TextFrame2
            style = (str(tr.Font.Name), round(float(tr.Font.Size or 0),2), int(tr.ParagraphFormat.Alignment or 0),
                     round(float(shape.Rotation),2), int(frame.Orientation), int(frame.AutoSize), int(frame.WordWrap),
                     *[round(float(getattr(frame,key)),2) for key in ('MarginLeft','MarginTop','MarginRight','MarginBottom')])
            if abs(style[3]) < .05 and style[4] == 1:
                ink = ink_lines(shape)
    border = (typ == 1 and subtype in (1,5) and not text.strip() and shape.Visible == -1 and
              shape.Line.Visible == -1 and abs(float(shape.Rotation)) < .05)
    protected = shape.Tags.Item('PPTCHECK').upper() == 'KEEP'
    if typ == 6 and not protected:
        protected = any(read_shape(child).protected for child in shape.GroupItems)
    return Shape(int(shape.Id), (typ, subtype), str(shape.Name), text,
                 shape.Tags.Item('PPTCHECK_SYNC').strip(), protected,
                 tuple(round(float(getattr(shape, key)), 4) for key in GEOMETRY),style,border,shape.Visible == -1,ink,
                 int(shape.ZOrderPosition))


def ink_lines(shape):
    return tuple(tuple(round(value,4) for value in text_readability.rect(line))
                 for line in text_readability.lines(shape))


def choose(source, on_source, on_target, same_layout=False):
    compatible = [shape for shape in on_target if shape.kind == source.kind and shape.visible]
    if source.tag:
        compatible = [shape for shape in compatible if shape.tag == source.tag]
        if len(compatible) == 1:
            return compatible[0], '同步标记'
        return None, '同步标记重复' if compatible else '未找到相同标记'

    compatible = [shape for shape in compatible if not shape.tag]
    namable = bool(source.name) and sum(shape.name == source.name for shape in on_source) == 1
    names = [shape for shape in compatible if namable and shape.name == source.name]
    text = [shape for shape in compatible if source.text and shape.text == source.text]
    if names and text:
        common = [shape for shape in names if shape in text]
        if len(common) == 1:
            return common[0], '同名、同文字'
        return None, '同名对象与同文字对象无法唯一对应'
    if len(text) == 1 and sum(shape.kind == source.kind and shape.text == source.text for shape in on_source) == 1:
        return text[0], '文字一致'
    if same_layout and source.kind[0] == 14 and len(compatible) == 1 and sum(s.kind == source.kind for s in on_source) == 1:
        return compatible[0], '同版式、同占位符'
    if len(names) == 1 and same_layout and (not source.style or _style_matches(source,names[0])):
        return names[0], '同版式、同名、同类型'
    if source.style and same_layout:
        peers = [shape for shape in on_source if shape.kind == source.kind and _style_matches(source,shape)]
        styled = [shape for shape in compatible if _style_matches(source,shape)]
        if len(peers) == len(styled) == 1:
            return styled[0], '同版式、唯一同类文字样式'
        reference_frame = containing_frame(source,on_source)
        if reference_frame:
            source_in_frame = [shape for shape in peers if containing_frame(shape,on_source)==reference_frame]
            framed = [shape for shape in styled if _similar_frame(reference_frame,containing_frame(shape,on_target))]
            if len(source_in_frame) == len(framed) == 1:
                return framed[0], '相似边框内的同类文本'
    return None, '需要选择对应对象' if compatible else '未找到同类对象'


def _style_matches(source, target):
    a, b = source.style, target.style
    return (bool(a and b) and a[0].casefold() == b[0].casefold() and abs(a[1]-b[1]) <= 1.5
            and a[2] == b[2] and a[4] == b[4])


def containing_frame(shape, items):
    areas = [shape.bounds]
    if shape.ink:
        left,top = min(line[0] for line in shape.ink),min(line[1] for line in shape.ink)
        areas.insert(0,(left,top,max(line[2] for line in shape.ink)-left,max(line[3] for line in shape.ink)-top))
    matches = []
    for frame in items:
        if frame.id == shape.id or not frame.border:
            continue
        fx,fy,fw,fh = frame.bounds
        if any(fw*fh > w*h*1.02 and x >= fx-3 and y >= fy-3 and x+w <= fx+fw+3 and y+h <= fy+fh+3
               for x,y,w,h in areas):
            matches.append(frame)
    return min(matches,key=lambda f:f.bounds[2]*f.bounds[3],default=None)


def visual_limits(deck, slide, shape, items=None):
    if items is None:
        items = [read_shape(item) for item in slide.Shapes]
    frame = containing_frame(shape,items)
    width,height = float(deck.PageSetup.SlideWidth),float(deck.PageSetup.SlideHeight)
    if not frame and shape.ink:
        panels = []
        for item in items:
            x,y,w,h = item.bounds
            if item.visible and item.kind[0] in (11,13) and item.layer < shape.layer and (
                28 <= w <= width*.86 and 28 <= h and w*h <= width*height*.65
                and all(x-.8<=l and y-.8<=t and r<=x+w+.8 and b<=y+h+.8 for l,t,r,b in shape.ink)
            ):
                panels.append(item)
        frame = min(panels,key=lambda item:item.bounds[2]*item.bounds[3],default=None)
    if frame:
        left,top,width,height = frame.bounds
        boundary = (left,top,left+width,top+height)
    else:
        # An unknown artwork edge must not turn a narrow column into an entire slide.
        visible_right = max((r for _,_,r,_ in shape.ink),default=0.)
        boundary = (0.,0.,min(width,max(visible_right,shape.bounds[0]+shape.bounds[2])),height)
    # Preserve existing intentional overlaps. Prevent new collisions with independent visible text.
    obstacles = tuple(line for item in items if item.id != shape.id and item.visible
                      for line in item.ink if not any(text_readability.overlaps(line,old) for old in shape.ink))
    return boundary,obstacles


def fits_visual(shape, visual, *, vertical_only=False):
    boundary,obstacles = visual
    left,top,right,bottom = boundary
    lines = ink_lines(shape)
    for x,y,r,b in lines:
        if y < top-.8 or b > bottom+.8:
            return False
        if vertical_only:
            continue
        if x < left-.8 or r > right+.8:
            return False
        interior = (x+.6,y+.6,r-.6,b-.6)
        if any(text_readability.overlaps(interior,other) for other in obstacles):
            return False
    return bool(lines)


def _similar_frame(first, second):
    if not first or not second or first.kind != second.kind:
        return False
    x,y,w,h = first.bounds
    xx,yy,ww,hh = second.bounds
    return abs(x-xx) < max(24,w*.20) and abs(y-yy) < max(24,h*.20) and .5 <= ww/w <= 1.6


def resolve_page_range(value, total):
    pages = set()
    normalized = re.sub(r'\s*([-–—至])\s*',r'\1',value.strip())
    for part in re.split(r'[,，、\s]+', normalized):
        part = part.strip()
        if not part:
            continue
        match = re.fullmatch(r'(\d+)(?:\s*[-–—至]\s*(\d+))?', part)
        if not match:
            raise ValueError('请输入页码或范围，例如 3-9，12。')
        start = int(match[1])
        end = int(match[2]) if match[2] else start
        if not 1 <= start <= end <= total:
            raise ValueError(f'页码须在 1 到 {total} 之间，范围从小到大。')
        pages.update(range(start, end+1))
    if not pages:
        raise ValueError('请先输入目标页码。')
    return tuple(sorted(pages))


def _shape_at(slide, shape_id):
    return next((shape for shape in slide.Shapes if shape.Id == shape_id), None)


def _near(a, b):
    return all(abs(left-right) < .08 for left,right in zip(a,b))


def build_plan(deck, source_page, source, pages, mode=EXACT, overrides=None):
    ref = deck.Slides(source_page)
    original = _shape_at(ref, source.id)
    if original is None or read_shape(original) != source:
        raise RuntimeError('基准对象已变化，请重新从 PowerPoint 选择。')
    on_source = [read_shape(shape) for shape in ref.Shapes]
    source_frame = containing_frame(source,on_source)
    slide_bounds = (0.,0.,float(deck.PageSetup.SlideWidth),float(deck.PageSetup.SlideHeight))
    overrides = overrides or {}
    rows = []
    for page in pages:
        if page == source_page:
            continue
        slide = deck.Slides(page)
        on_target = [read_shape(shape) for shape in slide.Shapes]
        candidates = tuple(shape for shape in on_target if shape.kind == source.kind and shape.visible and not shape.protected)
        match, reason = choose(source, on_source, on_target,
                               same_layout=slide.CustomLayout.Index == ref.CustomLayout.Index and
                                           slide.Design.Index == ref.Design.Index)
        if page in overrides:
            match = next((shape for shape in candidates if shape.id == overrides[page]),None)
            reason = '手动指定' if match else '本页跳过'
        status = reason
        wanted, frame, height_limit, visual, brushes = None, None, 0, (), ()
        if match:
            brushes, brush_issue = deck_sync_brushes.capture(deck,slide,match,_shape_at(slide,match.id))
            if match.protected:
                status = '保持原样标记'
            elif brush_issue:
                status = brush_issue
            elif mode == EXACT or not source.style:
                wanted = source.bounds
            elif not match.style or abs(source.style[3]) > .05 or abs(match.style[3]) > .05 or match.style[4] != 1 or source.style[4] != 1:
                status = '旋转或非横排文字，请用精确同步'
            elif mode == STABLE:
                frame = containing_frame(match,on_target)
                visual = visual_limits(deck,slide,match,on_target)
                wanted = source.bounds
                height_limit = max(0.1,visual[0][3]-wanted[1])
            else:
                frame = containing_frame(match,on_target)
                if bool(source_frame) != bool(frame):
                    status = '边框关系不同，请核对目标或用精确同步'
                else:
                    sx,sy,sw,sh = source_frame.bounds if source_frame else slide_bounds
                    tx,ty,tw,th = frame.bounds if frame else slide_bounds
                    x,y,w,h = source.bounds
                    left,top = max(0,x-sx),max(0,y-sy)
                    right,bottom = max(0,sx+sw-x-w),min(max(0,sy+sh-y-h),max(4,top))
                    width = tw-left-right
                    new_x,new_y = tx+left,ty+top
                    floor = ty+th-bottom
                    for other in on_target:
                        ox,oy,ow,oh = other.bounds
                        if (other.id != match.id and other.visible and other.style and oy >= match.bounds[1]+match.bounds[3]-.1 and
                                new_x < ox+ow and ox < new_x+width):
                            floor = min(floor,oy-min(8,max(2,oy-match.bounds[1]-match.bounds[3])))
                    height_limit = round(floor-new_y,4)
                    if min(width,height_limit) < 4:
                        status = '该页空间不足，保留原样'
                    else:
                        wanted = tuple(round(v,4) for v in (new_x,new_y,width,min(h,height_limit)))
        if wanted:
            if brushes and not visual:
                visual = visual_limits(deck,slide,match,on_target)
            status = '已经一致' if _near(match.bounds,wanted) else '待同步'
        rows.append(Row(page,int(slide.SlideID),match,status,reason if match else '',wanted,frame,candidates,height_limit,
                        visual=visual,brushes=brushes))
    return tuple(rows)


def measure_plan(app, deck, plan):
    rows = [row for row in plan if row.wanted and row.height_limit and row.shape.style]
    if not rows:
        return plan
    if deck.HasVBProject:
        raise RuntimeError('含宏课件请使用「同步位置和大小」。')
    by_page = {row.page:row for row in plan}
    with TemporaryDirectory(prefix='ppt-geometry-sync-') as temp:
        path = Path(temp)/'measure.pptx'
        deck.SaveCopyAs(str(path),24,-1)
        copy = app.Presentations.Open(str(path),0,0,0)
        try:
            for row in rows:
                shape = _shape_at(copy.Slides.FindBySlideID(row.slide_id),row.shape.id)
                frame = shape.TextFrame2
                x,y,width,height = row.wanted
                max_height = row.height_limit
                auto = frame.AutoSize
                frame.AutoSize = 0
                _set_geometry(shape,(x,y,width,max_height))
                wrap = False
                fit = ()
                original_spacing = ()
                if not _fits(frame,width,max_height):
                    if frame.WordWrap == 0:
                        frame.WordWrap = -1
                        wrap = True
                    if not _fits(frame,width,max_height):
                        original_spacing = _line_settings(frame.TextRange)
                        _tighten_lines(frame,width,max_height,original_spacing)
                        if not _fits(frame,width,max_height):
                            fit = _shrink(frame,width,max_height,_line_settings(frame.TextRange))
                            if not fit:
                                by_page[row.page] = replace(row,status='已调整行距和字号，仍无法容纳',wanted=None)
                                continue
                spacing = _spacing_changes(frame.TextRange,original_spacing)
                measured = _text_extent(frame)[1]
                # An overflowing box first gets the whole available area before type is reduced.
                wanted = (x,y,width,max_height if fit or spacing else round(min(max_height,max(height,measured)),4))
                _set_geometry(shape,wanted)
                fixed_box = bool(fit or wrap or spacing)
                if not fixed_box:
                    frame.AutoSize = auto
                    if not _near(read_shape(shape).bounds,wanted):
                        frame.AutoSize = 0
                        _set_geometry(shape,wanted)
                        fixed_box = True
                if not _fits(frame,width,wanted[3]) or (row.visual and not fits_visual(shape,row.visual)):
                    by_page[row.page] = replace(row,status='重排后仍超出可用空间',wanted=None)
                    continue
                changed = fit or wrap or spacing or (fixed_box and auto!=0) or not _near(row.shape.bounds,wanted)
                by_page[row.page] = replace(row,wanted=wanted,fit=fit,spacing=spacing,wrap=wrap,fixed_box=fixed_box,
                                           status='待同步' if changed else '已经一致')
        finally:
            copy.Saved = True
            copy.Close()
    return tuple(by_page[row.page] for row in plan)


def _text_extent(frame):
    text = frame.TextRange
    return (float(text.BoundWidth)+float(frame.MarginLeft)+float(frame.MarginRight),
            float(text.BoundHeight)+float(frame.MarginTop)+float(frame.MarginBottom)+.5)


def _fits(frame, width, height):
    measured_width, measured_height = _text_extent(frame)
    return measured_width <= width+.6 and measured_height <= height+.1


def _line_value(text, index):
    paragraph = text.GetParagraphs(index,1)
    fmt = paragraph.ParagraphFormat
    return int(fmt.LineRuleWithin),round(float(fmt.SpaceWithin),4)


def _line_settings(text):
    result = []
    for index in range(1,text.GetParagraphs().Count+1):
        rule,value = _line_value(text,index)
        if rule not in (-1,0) or value <= 0:
            continue
        floor = .92
        if rule == 0:
            sizes = _run_sizes(text.GetParagraphs(index,1))
            floor = max((size for _,_,size in sizes),default=1)*1.08
        result.append((index,rule,value,round(min(value,max(floor,value*.73)),4)))
    return tuple(result)


def _write_lines(text, assignments):
    for index,rule,value in assignments:
        fmt = text.GetParagraphs(index,1).ParagraphFormat
        if fmt.LineRuleWithin != rule:
            fmt.LineRuleWithin = rule
        if abs(fmt.SpaceWithin-value) > .001:
            fmt.SpaceWithin = value


MARGINS = ('MarginLeft','MarginTop','MarginRight','MarginBottom')


def text_flow(frame):
    text = frame.TextRange
    return (tuple(round(float(getattr(frame,key)),4) for key in MARGINS),int(frame.VerticalAnchor),
            tuple(int(text.GetParagraphs(i,1).ParagraphFormat.Alignment)
                  for i in range(1,text.GetParagraphs().Count+1)))


def write_flow(frame, layout):
    margins,anchor,alignments = layout
    for key,value in zip(MARGINS,margins):
        if abs(float(getattr(frame,key))-value) > .001:
            setattr(frame,key,value)
    if frame.VerticalAnchor != anchor:
        frame.VerticalAnchor = anchor
    for i,value in enumerate(alignments,1):
        target = frame.TextRange.GetParagraphs(i,1).ParagraphFormat
        if target.Alignment != value:
            target.Alignment = value


def _tighten_lines(frame, width, height, settings):
    if _text_extent(frame)[1] <= height+.1 or not any(target < old for _,_,old,target in settings):
        return
    def apply_amount(fraction):
        _write_lines(frame.TextRange,((i,rule,old+(target-old)*fraction) for i,rule,old,target in settings))

    apply_amount(1.)
    if _fits(frame,width,height):
        low,high = 0.,1.
        for _ in range(8):
            amount = (low+high)/2
            apply_amount(amount)
            if _fits(frame,width,height):
                high = amount
            else:
                low = amount
        apply_amount(high)


def _spacing_changes(text, original):
    changes = []
    for index,rule,old,_ in original:
        new_rule,new = _line_value(text,index)
        if rule != new_rule or abs(old-new) > .001:
            changes.append(Leading(index,rule,old,new_rule,new))
    return tuple(changes)


def _run_sizes(text):
    runs = text.GetRuns()
    result = []
    for index in range(1,runs.Count+1):
        run = text.GetRuns(index,1)
        size = float(run.Font.Size)
        if size <= 0:
            raise RuntimeError('无法读取混合字号的文字片段。')
        result.append((int(run.Start-text.Start+1),int(run.Length),size))
    return tuple(result)


def _write_sizes(text, assignments):
    for start,length,size in reversed(tuple(assignments)):
        text.GetCharacters(start,length).Font.Size = size


def _shrink(frame, width, height, spacing):
    original = _run_sizes(frame.TextRange)
    low,high = 0.,1.
    def apply_scale(scale):
        trial = tuple((start,length,max(1,round(size*scale,2))) for start,length,size in original)
        _write_sizes(frame.TextRange,trial)
        # Fixed-point leading must follow smaller fonts. Relative leading already follows automatically.
        _write_lines(frame.TextRange,((i,rule,max(1,round(value*scale,2)))
                                     for i,rule,value,_ in spacing if rule==0))
        return trial

    # Wrapped line widths can jump as words reflow. Search by height, then verify both axes.
    apply_scale(0.)
    if _text_extent(frame)[1] > height+.1:
        return ()
    for _ in range(11):
        scale = (low+high)/2
        apply_scale(scale)
        if _text_extent(frame)[1] <= height+.1:
            low = scale
        else:
            high = scale
    for step in range(101):
        scale = max(0.,low-step*.01)
        trial = apply_scale(scale)
        if _fits(frame,width,height):
            return tuple((start,length,old,new) for (start,length,old),(_,_,new) in zip(original,trial))
        if not scale:
            break
    return ()


def _set_geometry(shape, bounds):
    locked = shape.LockAspectRatio == -1
    if locked:
        shape.LockAspectRatio = 0
    try:
        for key in ('Width','Height','Left','Top'):
            value = bounds[GEOMETRY.index(key)]
            if abs(float(getattr(shape,key))-value) >= .025:
                setattr(shape,key,value)
    finally:
        if locked:
            shape.LockAspectRatio = -1


def apply(app, deck, source_page, source, pages, plan, mode=EXACT, overrides=None, baseline=None):
    if deck.ReadOnly or deck.Final:
        raise RuntimeError('这份课件是只读或已标记为最终版本。')
    if build_plan(deck,source_page,source,pages,mode,overrides) != (plan if baseline is None else baseline):
        raise RuntimeError('基准对象或目标页已变化，请重新扫描。')
    work = [(row, _shape_at(deck.Slides(row.page),row.shape.id)) for row in plan if row.status == '待同步']
    if not work:
        return 0
    brush_layouts = {}
    for row,shape in work:
        slide = deck.Slides(row.page)
        brushes,issue = deck_sync_brushes.capture(deck,slide,row.shape,shape)
        if issue or brushes != row.brushes:
            raise RuntimeError(f'第 {row.page} 页的衬条已变化，请重新扫描。')
        if brushes:
            brush_layouts[row.page] = deck_sync_brushes.layout(shape,brushes)
        if row.fit and any(abs(float(shape.TextFrame2.TextRange.GetCharacters(start,length).Font.Size)-old) > .001
                           for start,length,old,_ in row.fit):
            raise RuntimeError(f'第 {row.page} 页的字号已变化，请重新扫描。')
        if row.spacing and any(_line_value(shape.TextFrame2.TextRange,s.paragraph)!=(s.old_rule,s.old)
                               for s in row.spacing):
            raise RuntimeError(f'第 {row.page} 页的行距已变化，请重新扫描。')
        if row.flow and text_flow(shape.TextFrame2)!=row.flow[0]:
            raise RuntimeError(f'第 {row.page} 页的内边距或对齐方式已变化，请重新扫描。')
        if row.visual and visual_limits(deck,deck.Slides(row.page),read_shape(shape))!=row.visual:
            raise RuntimeError(f'第 {row.page} 页的边框或周围文字已变化，请重新扫描。')
    app.StartNewUndoEntry()
    attempted = []
    reflow_started = False
    try:
        for row, shape in work:
            attempted.append((row,shape))
            if row.fixed_box or row.wrap or row.fit or row.spacing or row.flow:
                frame = shape.TextFrame2
                frame.AutoSize = 0
                if row.wrap:
                    frame.WordWrap = -1
                if row.fit:
                    _write_sizes(frame.TextRange,((start,length,new) for start,length,_,new in row.fit))
                if row.spacing:
                    _write_lines(frame.TextRange,((s.paragraph,s.new_rule,s.new) for s in row.spacing))
                if row.flow:
                    write_flow(frame,row.flow[1])
            _set_geometry(shape, row.wanted)
            if not row.fixed_box and (row.wrap or row.fit or row.spacing or row.flow):
                frame.AutoSize = row.shape.style[5]
            if not _near(read_shape(shape).bounds,row.wanted):
                raise RuntimeError(f'第 {row.page} 页的对象未达到指定位置或尺寸。')
            if row.visual and not fits_visual(shape,row.visual):
                raise RuntimeError(f'第 {row.page} 页写入后可见文字越界或与其他文字重叠。')
            if row.height_limit and not row.visual and not _fits(shape.TextFrame2,row.wanted[2],row.wanted[3]):
                raise RuntimeError(f'第 {row.page} 页写入后文字仍超出文本框。')
            if row.spacing and any(_line_value(shape.TextFrame2.TextRange,s.paragraph)!=(s.new_rule,s.new)
                                   for s in row.spacing):
                raise RuntimeError(f'第 {row.page} 页的行距没有达到预览值。')
            if row.flow and text_flow(shape.TextFrame2)!=row.flow[1]:
                raise RuntimeError(f'第 {row.page} 页的文字对齐没有达到预览值。')
        reflows = []
        for row,shape in work:
            if row.brushes:
                before = brush_layouts[row.page]
                after = deck_sync_brushes.layout(shape,row.brushes)
                if before != after:
                    reflows.append((deck.Slides(row.page),shape,before,after))
        for reflow in reflows:
            reflow_started = True
            deck_sync_brushes.reflow(*reflow)
    except Exception as error:
        if reflow_started:
            restored = False
            try:
                if app.ActivePresentation.FullName == deck.FullName:
                    app.CommandBars.ExecuteMso('Undo')
                    restored = all(
                        read_shape(_shape_at(deck.Slides(row.page),row.shape.id)) == row.shape
                        and deck_sync_brushes.capture(deck,deck.Slides(row.page),row.shape,
                                                      _shape_at(deck.Slides(row.page),row.shape.id)) == (row.brushes,'')
                        for row,_ in attempted
                    )
            except (AttributeError,pythoncom.com_error):
                pass
            message = '已撤销本次同步。' if restored else '请检查本次修改是否已在 PowerPoint 中撤销。'
            raise RuntimeError(f'{error} {message}') from error
        restored = True
        for row,shape in reversed(attempted):
            try:
                if row.fixed_box or row.wrap or row.fit or row.spacing or row.flow:
                    frame = shape.TextFrame2
                    frame.AutoSize = 0
                    if row.fit:
                        _write_sizes(frame.TextRange,((start,length,old) for start,length,old,_ in row.fit))
                    if row.spacing:
                        _write_lines(frame.TextRange,((s.paragraph,s.old_rule,s.old) for s in row.spacing))
                    if row.flow:
                        write_flow(frame,row.flow[0])
                    if row.wrap:
                        frame.WordWrap = row.shape.style[6]
                _set_geometry(shape,row.shape.bounds)
                if row.fixed_box or row.wrap or row.fit or row.spacing or row.flow:
                    frame.AutoSize = row.shape.style[5]
                restored &= _near(read_shape(shape).bounds,row.shape.bounds)
            except (AttributeError, pythoncom.com_error):
                restored = False
        message = '已恢复本次修改。' if restored else '请回到 PowerPoint，用一次撤销回退这批操作。'
        raise RuntimeError(f'{error} {message}') from error
    return len(work)


def selection(window):
    selected = window.Selection
    if selected.Type not in (2,3) or selected.HasChildShapeRange or selected.ShapeRange.Count != 1:
        raise ValueError('请到 PowerPoint 里选中一个独立对象或整个组合，再打开同步。')
    page = window.View.Slide
    shape = read_shape(selected.ShapeRange.Item(1))
    return int(page.SlideIndex), int(page.SlideID), shape


class SyncPanel:
    def __init__(self,parent,app,deck,window):
        self.app, self.deck, self.ppt_window = app,deck,window
        self.source_page,self.source_slide_id,self.source = selection(window)
        self.preview = None
        self.overrides = {}
        self.window = tk.Toplevel(parent)
        self.window.title('跨页同步相似对象')
        self.window.geometry('875x500')
        self.window.minsize(690,425)
        self.window.transient(parent)
        frame = ttk.Frame(self.window,padding=14)
        frame.pack(fill='both',expand=True)
        ttk.Label(frame,text=f'基准：第 {self.source_page} 页 · {self.source.name}').pack(anchor='w')
        readable = '  '.join(f'{name} {value:g}' for name,value in zip(('左','上','宽','高'),self.source.bounds))
        ttk.Label(frame,text=readable+' pt').pack(anchor='w',pady=(3,10))
        inputs = ttk.Frame(frame)
        inputs.pack(fill='x')
        ttk.Label(inputs,text='目标页码').pack(side='left')
        self.range = tk.StringVar()
        entry = ttk.Entry(inputs,textvariable=self.range,width=24)
        entry.pack(side='left',padx=8)
        ttk.Label(inputs,text='例如 3-9，12').pack(side='left')
        ttk.Button(inputs,text='扫描匹配',command=self.scan).pack(side='right')
        entry.bind('<Return>',lambda _:self.scan())
        entry.focus_set()
        mode_row = ttk.Frame(frame)
        mode_row.pack(fill='x',pady=(9,0))
        ttk.Label(mode_row,text='同步方式').pack(side='left')
        self.mode = tk.StringVar(value=STABLE if self.source.style else EXACT)
        ttk.Combobox(mode_row,textvariable=self.mode,values=(STABLE,ADAPT,EXACT),state='readonly',
                     width=27).pack(side='left',padx=8)

        grid = ttk.Frame(frame)
        grid.pack(fill='both',expand=True,pady=(10,8))
        self.rows = ttk.Treeview(grid,columns=('page','target','why','status'),show='headings',selectmode='browse')
        for key,title,width in (('page','页码',50),('target','目标对象及文字',235),
                                ('why','匹配依据',110),('status','状态',240)):
            self.rows.heading(key,text=title)
            self.rows.column(key,width=width,stretch=key=='target')
        scrollbar = ttk.Scrollbar(grid,orient='vertical',command=self.rows.yview)
        self.rows.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side='right',fill='y')
        self.rows.pack(fill='both',expand=True)
        self.rows.bind('<Double-1>',lambda _:self.choose_row())
        self.status = tk.StringVar(value='输入页码并扫描。预览会列出各页的排版变化。')
        ttk.Label(frame,textvariable=self.status,wraplength=600).pack(anchor='w',pady=(0,8))
        actions = ttk.Frame(frame)
        actions.pack(fill='x')
        ttk.Button(actions,text='指定目标',command=self.choose_row).pack(side='left')
        self.apply_button = ttk.Button(actions,text='应用同步',command=self.apply,state='disabled')
        self.apply_button.pack(side='right')
        ttk.Button(actions,text='关闭',command=self.window.destroy).pack(side='right',padx=8)
        self.range.trace_add('write',self.clear)
        self.mode.trace_add('write',self.clear)

    def clear(self,*_):
        self.overrides.clear()
        self.invalidate()
        self.status.set('页码或同步方式已变化，请重新扫描。')

    def invalidate(self):
        self.preview = None
        self.rows.delete(*self.rows.get_children())
        self.apply_button.configure(state='disabled')

    def scan(self):
        self.invalidate()
        self.status.set('正在查找对应对象并检查能否容纳文字…')
        self.window.update_idletasks()
        try:
            if self.deck.Slides(self.source_page).SlideID != self.source_slide_id:
                raise ValueError('基准页顺序已变化，请重新打开同步窗口。')
            pages = resolve_page_range(self.range.get(),self.deck.Slides.Count)
            mode = self.mode.get()
            baseline = build_plan(self.deck,self.source_page,self.source,pages,mode,self.overrides)
            if mode == STABLE:
                from deck_stable_layout import stable_plan
                plan = stable_plan(self.app,self.deck,self.source_page,self.source,baseline)
            else:
                plan = measure_plan(self.app,self.deck,baseline) if mode == ADAPT else baseline
        except (RuntimeError,ValueError,pythoncom.com_error) as error:
            self.status.set(str(error))
            return
        for row in plan:
            detail = _label(row.shape) if row.shape else ''
            status = row.status
            if row.spacing:
                leading = {(s.old_rule,s.old,s.new_rule,s.new) for s in row.spacing}
                if len(leading)==1:
                    old_rule,old,new_rule,new = next(iter(leading))
                    units = {-1:'倍',0:'磅'}
                    status += f'，行距 {old:.2f}{units[old_rule]}→{new:.2f}{units[new_rule]}'
                else:
                    status += f'，调整 {len(row.spacing)} 段行距'
            if row.fit:
                status += f'，字号调整至 {min(run[3] for run in row.fit):g} 磅'
            elif row.wrap:
                status += '，自动换行'
            if row.status == '待同步' and row.brushes:
                status += '，衬条随文字重排'
            self.rows.insert('', 'end',iid=str(row.page),values=(row.page,detail,row.matched_by,status))
        count = sum(row.status=='待同步' for row in plan)
        sample_change = any(row.page == self.source_page and row.status=='待同步' for row in plan)
        suffix = '为保持翻页稳定，本次包含样板页。' if sample_change else '双击有疑问的页，可指定该页的目标。'
        if mode == STABLE and count and not any(row.fit or row.spacing for row in plan):
            suffix = '本次保留各页原有字号和行距。'+suffix
        self.status.set(f'{count} 页可以同步。{suffix}')
        self.preview = pages,mode,baseline,plan
        if count:
            self.apply_button.configure(state='normal')

    def apply(self):
        if not self.preview:
            return
        try:
            if self.deck.Slides(self.source_page).SlideID != self.source_slide_id:
                raise RuntimeError('基准页顺序已变化，请重新打开同步窗口。')
            pages,mode,baseline,plan = self.preview
            self.ppt_window.Activate()
            count = apply(self.app,self.deck,self.source_page,self.source,pages,plan,mode,self.overrides,baseline)
        except (RuntimeError,ValueError,pythoncom.com_error) as error:
            self.clear()
            messagebox.showerror('同步未完成',str(error),parent=self.window)
            return
        for row in plan:
            if row.status == '待同步':
                status = '已同步'
                if row.spacing:
                    status += '，已调整行距'
                if row.fit:
                    status += '，已调整字号'
                self.rows.set(str(row.page),'status',status)
        first = next((row.page for row in plan if row.status == '待同步'),None)
        self.preview = None
        self.apply_button.configure(state='disabled')
        if first is not None:
            try:
                self.ppt_window.View.GotoSlide(first)
            except pythoncom.com_error:
                pass
        self.status.set(f'已同步 {count} 页。可以在 PowerPoint 中一次撤销。')

    def choose_row(self):
        selected = self.rows.selection()
        if not self.preview or not selected:
            self.status.set('请先扫描，然后在表格中选择一页。')
            return
        page = int(selected[0])
        if page == self.source_page:
            self.status.set('这是样板页。')
            return
        row = next(item for item in self.preview[3] if item.page == page)
        dialog = tk.Toplevel(self.window)
        dialog.title(f'指定第 {page} 页的目标')
        dialog.transient(self.window)
        choices = tk.Listbox(dialog,height=8,width=66,exportselection=False)
        choices.pack(fill='both',expand=True,padx=12,pady=10)
        options = (None,*row.candidates)
        for item in options:
            choices.insert('end',f'{_label(item)} 〔对象 {item.id}〕' if item else '跳过本页')
        choices.selection_set(next((i for i,item in enumerate(options) if row.shape and item and item.id==row.shape.id),0))
        def confirm():
            positions = choices.curselection()
            if not positions:
                return
            item = options[positions[0]]
            self.overrides[page] = item.id if item else None
            dialog.destroy()
            self.scan()
        ttk.Button(dialog,text='确定',command=confirm).pack(pady=(0,10))
        choices.bind('<Double-1>',lambda _:confirm())
        dialog.grab_set()


def _label(shape):
    text = ' '.join(shape.text.split())[:45]
    return ' · '.join(part for part in (shape.name,text) if part)

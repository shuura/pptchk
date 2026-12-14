"""Align screen coordinates first and adjust typography only when required."""
from collections import Counter
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory

import deck_geometry_sync as sync
import deck_sync_brushes
import text_readability


def _body_size(runs):
    sizes = Counter()
    for _,length,size in runs:
        sizes[size] += length
    if not sizes:
        raise ValueError('选中的文本框没有可测量的文字。')
    return sizes.most_common(1)[0][0]


def _same_lines(first, second):
    return len(first) == len(second) and all(
        a == b and sync._near(x,y) for (a,x),(b,y) in zip(first,second)
    )


def _line_layout(shape):
    return tuple((line.Text,text_readability.rect(line)) for line in text_readability.lines(shape))


def _size_changes(original, current):
    updates = []
    for start,length,old in original:
        for target,count,new in current:
            left,right = max(start,target),min(start+length,target+count)
            if right > left and abs(old-new) > .001:
                updates.append((left,right-left,old,new))
    return tuple(updates)


def stable_plan(app,deck,page,source,baseline):
    eligible = [row for row in baseline if row.wanted and row.height_limit and row.shape.style]
    if not eligible:
        return baseline
    if source.protected:
        raise ValueError('样板对象标记为保持原样。翻页稳定模式需要在必要时统一样板页，请换一个样板。')
    if deck.HasVBProject:
        raise RuntimeError('含宏课件请使用「同步位置和大小」。')
    sample_slide = deck.Slides(page)
    sample_frame = sync.containing_frame(source,[sync.read_shape(item) for item in sample_slide.Shapes])
    visual = sync.visual_limits(deck,sample_slide,source)
    brushes,brush_issue = deck_sync_brushes.capture(deck,sample_slide,source,sync._shape_at(sample_slide,source.id))
    sample = sync.Row(page,int(sample_slide.SlideID),source,'待同步','样板页',source.bounds,sample_frame,
                      height_limit=max(.1,visual[0][3]-source.bounds[1]),visual=visual,brushes=brushes)
    rows = [sample,*eligible]
    with TemporaryDirectory(prefix='ppt-stable-layout-') as directory:
        path = Path(directory)/'measure.pptx'
        deck.SaveCopyAs(str(path),24,-1)
        copy = app.Presentations.Open(str(path),0,0,0)
        try:
            result = _measure_common(copy,rows,source.bounds)
        finally:
            copy.Saved = True
            copy.Close()
    solved = {row.page:row for row in result}
    if brush_issue:
        solved[page] = replace(sample,status=brush_issue,wanted=None)
    return tuple(solved.get(row.page,row) for row in sorted([sample,*baseline],key=lambda row:row.page))


def _measure_common(copy,rows,box):
    x,y,width,height = box
    data = []
    for row in rows:
        shape = sync._shape_at(copy.Slides.FindBySlideID(row.slide_id),row.shape.id)
        frame = shape.TextFrame2
        text = frame.TextRange
        runs,space = sync._run_sizes(text),sync._line_settings(text)
        flow = sync.text_flow(frame)
        data.append((row,shape,frame,runs,space,flow,_body_size(runs)))
    sample_row,sample_shape,_,sample_sizes,sample_lines,sample_flow,body = data[0]
    if not sample_lines:
        raise ValueError('无法读取样板的行距，请换一个普通横排文本框。')
    _,rule,leading,floor = sample_lines[0]
    margin,_,alignments = sample_flow
    for _,shape,frame,_,_,flow,_ in data:
        frame.AutoSize = 0
        chosen = alignments[0] if len(set(alignments))==1 and alignments[0]>0 else None
        sync.write_flow(frame,(margin,1,tuple(chosen or align for align in flow[2])))
        sync._set_geometry(shape,box)

    sample_layout = _line_layout(sample_shape)
    repeated = set()
    for row,shape,frame,runs,_,_,_ in data[1:]:
        if row.shape.text != sample_row.shape.text:
            continue
        repeated.add(row.page)
        if _same_lines(sample_layout,_line_layout(shape)):
            continue
        text = frame.TextRange
        sync._write_sizes(text,((start,length,new) for start,length,_,new in _size_changes(runs,sample_sizes)))
        sync._write_lines(text,((i,line_rule,value) for i,line_rule,value,_ in sample_lines))

    def fits_all(*,vertical_only=False):
        return all(sync.fits_visual(shape,row.visual,vertical_only=vertical_only) for row,shape,*_ in data)

    def trial(space,*,scale=None,height_only=False):
        for row,_,frame,runs,lines,_,original_body in data:
            if scale is not None:
                if row.page in repeated:
                    runs,original_body = sample_sizes,body
                sizes = tuple((start,length,max(1,round(size/original_body*body*scale,2))) for start,length,size in runs)
                sync._write_sizes(frame.TextRange,sizes)
            actual = space if rule==-1 or scale is None else max(1.,round(space*scale,2))
            sync._write_lines(frame.TextRange,((i,rule,actual) for i,_,_,_ in lines))
        return fits_all(vertical_only=height_only)

    # A textbox's handles can sit across a frame; only the actual text lines need to fit visually.
    if not fits_all():
        right = min(row.visual[0][2] for row in rows)
        width_limit = round(min(width,right-x),4)
        if width_limit < 5:
            raise ValueError('选中页没有足够的共同区域。')
        width = width_limit
        box = (x,y,width,height)
        for row,shape,frame,*_ in data:
            sync._set_geometry(shape,box)
            if frame.WordWrap == 0 and not sync.fits_visual(shape,row.visual):
                frame.WordWrap = -1
    # Keep original character formatting if layout alone is enough.
    if not fits_all() and not trial(leading):
        if trial(floor):
            loose,tight = leading,floor
            for _ in range(8):
                middle = (loose+tight)/2
                if trial(middle):
                    tight = middle
                else:
                    loose = middle
            trial(tight)
        else:
            low,high = 0.,1.
            if not trial(floor,scale=0.):
                raise ValueError('按共同位置和宽度排版后，最长页仍无法容纳文字。')
            for _ in range(10):
                middle = (low+high)/2
                if trial(floor,scale=middle,height_only=True):
                    low = middle
                else:
                    high = middle
            for step in range(101):
                scale = max(0.,low-step*.01)
                if trial(floor,scale=scale):
                    break
                if not scale:
                    raise ValueError('统一排版后仍无法容纳文字。')

    result = []
    for row,shape,frame,runs,lines,old_flow,_ in data:
        if not sync.fits_visual(shape,row.visual):
            raise RuntimeError(f'第 {row.page} 页未通过可见文字检查。')
        text = frame.TextRange
        fit = _size_changes(runs,sync._run_sizes(text))
        leading_changes = sync._spacing_changes(text,lines)
        new_flow = sync.text_flow(frame)
        flow = (old_flow,new_flow) if old_flow!=new_flow else ()
        wrap = row.shape.style[6]==0 and frame.WordWrap==-1
        original_auto = row.shape.style[5]
        if original_auto and not (fit or leading_changes):
            frame.AutoSize = original_auto
            if not sync._near(sync.read_shape(shape).bounds,box) or not sync.fits_visual(shape,row.visual):
                frame.AutoSize = 0
                sync._set_geometry(shape,box)
        fixed_box = original_auto != frame.AutoSize
        if row.page == sample_row.page:
            sample_layout = _line_layout(sample_shape)
        if row.page in repeated and not _same_lines(sample_layout,_line_layout(shape)):
            result.append(replace(row,wanted=None,status='正文断行或位置仍与样板不同'))
            continue
        changed = fit or leading_changes or flow or wrap or not sync._near(row.shape.bounds,box) or fixed_box
        result.append(replace(row,wanted=box,status='待同步' if changed else '已经一致',fit=fit,spacing=leading_changes,
                              flow=flow,fixed_box=fixed_box,wrap=wrap))
    return result

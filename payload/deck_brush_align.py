"""Read and move existing PowerPoint brushes without rebuilding them."""
from collections import defaultdict
from dataclasses import dataclass
import math

import core
import highlights
import template_bars


PT_TOLERANCE = 0.75


@dataclass(frozen=True)
class Move:
    slide_id: int
    page: int
    key: str
    quote: str
    bounds: tuple
    target: float

    @property
    def delta(self):
        return self.target - self.bounds[1]


@dataclass(frozen=True)
class Plan:
    pages: int
    matched: int
    uncertain: int
    moves: tuple


def _protected(deck, page, key, shape):
    parts = key.split('/')
    return shape.Tags.Item('PPTCHECK').upper() == 'KEEP' or any(
        core.get_shape(deck, page, '/'.join(parts[:i])).Tags.Item('PPTCHECK').upper() == 'KEEP'
        for i in range(1, len(parts))
    )


def _bounds(shape):
    return tuple(round(float(v), 4) for v in (shape.Left, shape.Top, shape.Width, shape.Height))


def _target_top(box, bar, anchor):
    tr = box.TextFrame.TextRange
    text = tr.Text
    text_compact = highlights.compact(text)
    quote = anchor.get('quote')
    if not isinstance(quote, str) or not quote:
        return None
    offset = anchor.get('offset')
    if anchor.get('context') == text_compact and isinstance(offset, int) and offset >= 0 and text_compact[offset:offset+len(quote)] == quote:
        start = offset
    elif text_compact.count(quote) == 1:
        start = text_compact.index(quote)
    else:
        return None
    indices = [i for i, char in enumerate(text) if not char.isspace()]
    lines = highlights.span_lines(tr, text, indices[start:start+len(quote)], box.TextFrame2.AutoSize == 2)
    part = anchor.get('part')
    if part is None and len(lines) == 1:
        part = 0
    if not isinstance(part, int) or not 0 <= part < len(lines):
        return None
    left, top, right, bottom, em = lines[part]
    brush_left, nominal_top, brush_width, size = template_bars.brush_geometry(left, top, right, bottom, em)
    if not all(math.isfinite(value) for value in (brush_left, top, brush_width, size)) or size <= 0 or brush_width <= 0:
        return None
    if min(bar.Left + bar.Width, brush_left + brush_width) <= max(bar.Left, brush_left):
        return None
    return round(nominal_top + (size - float(bar.Height)) / 2, 4)


def scan(deck, direction, progress=lambda page, total: None, cancelled=lambda: False):
    if direction not in ('up', 'down', 'both'):
        raise ValueError('未知的衬条偏移方向。')
    moves = []
    matched = uncertain = 0
    count = deck.Slides.Count
    for page, slide in enumerate(deck.Slides, 1):
        if cancelled():
            raise InterruptedError('扫描已取消。')
        progress(page, count)
        objects = list(template_bars.atoms(slide.Shapes))
        key_by_id = {int(shape.Id): key for key, shape, _ in objects}
        protected = {key for key, shape, _ in objects if _protected(deck, page, key, shape)}
        candidates = defaultdict(list)
        for key, box, _ in objects:
            if cancelled():
                raise InterruptedError('扫描已取消。')
            if key in protected or box.Visible != -1 or not box.HasTextFrame or not box.TextFrame.HasText:
                continue
            for bar, anchor in highlights.capture(deck, page, key, box, vertical_slop=.4, objects=objects):
                bar_key = key_by_id[int(bar.Id)]
                if bar_key not in protected:
                    candidates[bar_key].append((bar, box, anchor))
        for key, bindings in candidates.items():
            if len(bindings) != 1:
                uncertain += 1
                continue
            bar, box, anchor = bindings[0]
            target = _target_top(box, bar, anchor)
            if target is None:
                uncertain += 1
                continue
            matched += 1
            move = Move(int(slide.SlideID), page, key, anchor['quote'], _bounds(bar), target)
            if abs(move.delta) < PT_TOLERANCE:
                continue
            if (direction == 'up' and move.delta < 0) or (direction == 'down' and move.delta > 0):
                continue
            moves.append(move)
    return Plan(count, matched, uncertain, tuple(moves))


def apply(app, deck, direction, plan, progress=lambda page, total: None):
    if deck.ReadOnly or deck.Final:
        raise RuntimeError('演示文稿是只读或已标记为最终版本。')
    confirmed = scan(deck, direction, progress)
    if confirmed != plan:
        raise RuntimeError('课件内容或衬条位置有变化，请重新生成预览。')
    targets = [(core.get_shape(deck, move.page, move.key), move) for move in confirmed.moves]
    if not targets:
        return 0
    app.StartNewUndoEntry()
    attempted = []
    try:
        for shape, move in targets:
            attempted.append((shape, move))
            shape.Top = move.target
            left, top, width, height = _bounds(shape)
            old_left, _, old_width, old_height = move.bounds
            if max(abs(top-move.target), abs(left-old_left), abs(width-old_width), abs(height-old_height)) > .1:
                raise RuntimeError(f'PowerPoint 未能按预览移动第 {move.page} 页的衬条。')
    except Exception as error:
        restored = True
        for shape, move in reversed(attempted):
            try:
                shape.Top = move.bounds[1]
                restored &= abs(float(shape.Top) - move.bounds[1]) <= .1
            except Exception:
                restored = False
        message = '已恢复本次尝试的衬条位置。' if restored else '可能有部分修改，请在 PowerPoint 中检查或撤销。'
        raise RuntimeError(f'{error} {message}') from error
    return len(targets)

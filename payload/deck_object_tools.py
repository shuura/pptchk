"""PowerPoint object discovery, preview validation, and confirmed writes."""
from dataclasses import dataclass
from difflib import SequenceMatcher
import math
import re

import pythoncom
import core
import template_bars


LABELS = {
    'left': '横向位置', 'top': '纵向位置', 'width': '宽度', 'height': '高度', 'rotation': '旋转角度',
    'text': '文字', 'font_size': '字号', 'font_name': '字体', 'bold': '加粗', 'italic': '斜体',
    'font_color': '文字颜色', 'fill_color': '填充颜色', 'fill_visible': '显示填充',
    'outline_color': '轮廓颜色', 'outline_width': '轮廓粗细', 'outline_visible': '显示轮廓',
    'brightness': '亮度', 'contrast': '对比度', 'crop_left': '左侧裁剪', 'crop_right': '右侧裁剪',
    'crop_top': '顶部裁剪', 'crop_bottom': '底部裁剪', 'chart_title': '图表标题', 'chart_legend': '显示图例',
    'visible': '显示对象', 'layer': '图层位置',
}
GENERAL = {'left': 'Left', 'top': 'Top', 'width': 'Width', 'height': 'Height', 'rotation': 'Rotation', 'visible': 'Visible'}
TEXT = {'font_size': 'Font.Size', 'font_name': 'Font.Name', 'bold': 'Font.Bold', 'italic': 'Font.Italic', 'font_color': 'Font.Color.RGB', 'text': 'Text'}
OUTLINE = {'outline_color': 'Line.ForeColor.RGB', 'outline_width': 'Line.Weight', 'outline_visible': 'Line.Visible'}
FILL = {'fill_color': 'Fill.ForeColor.RGB', 'fill_visible': 'Fill.Visible'}
PICTURE = {'brightness': 'Brightness', 'contrast': 'Contrast', 'crop_left': 'CropLeft', 'crop_right': 'CropRight', 'crop_top': 'CropTop', 'crop_bottom': 'CropBottom'}
BOOLEAN = {'visible', 'bold', 'italic', 'fill_visible', 'outline_visible', 'chart_legend'}
COLORS = {'font_color', 'fill_color', 'outline_color'}
NUMBERS = {
    'left': (-10000, 10000), 'top': (-10000, 10000), 'width': (.1, 10000), 'height': (.1, 10000),
    'rotation': (0, 360), 'font_size': (1, 4000), 'outline_width': (0, 1584),
    'brightness': (0, 100), 'contrast': (0, 100),
    **dict.fromkeys(('crop_left', 'crop_right', 'crop_top', 'crop_bottom'), (0, 10000)),
}
KINDS = {
    'textbox': r'文本框|文字框|text\s*box', 'picture': r'图片|照片|配图|picture|photo',
    'brush': r'衬条|刷条|刷色条|底色条', 'table': r'表格|table', 'table_cell': r'单元格|cell',
    'chart': r'图表|chart', 'group': r'组合对象|group', 'shape': r'形状|矩形|圆形|椭圆|shape',
}


def requested_kind(instruction):
    words = re.sub(r'“[^”]*”|「[^」]*」|『[^』]*』|"[^"]*"', '', instruction)
    def kinds(fragment):
        found = [kind for kind, pattern in KINDS.items() if re.search(pattern, fragment, re.I)]
        if 'table' in found and 'table_cell' in found:
            found.remove('table')
        return found
    direct = re.search(r'(?:把|将)(.*?)(?:[往向][上下左右]|[上下左右]移|移到|移动|挪|改[成为]|设[成为]|设置|调整|对齐|加粗|变成)', words)
    mentioned = kinds(direct[1]) if direct else []
    if not mentioned:
        mentioned = kinds(words)
    return mentioned[0] if len(mentioned) == 1 else None


def walk(shapes, prefix='', inherited_keep=False, *, cells=False):
    for shape in shapes:
        key = prefix + str(shape.Id)
        keep = inherited_keep or shape.Tags.Item('PPTCHECK').upper() == 'KEEP'
        yield key, shape, keep
        if shape.Type == 6 and not template_bars.is_brush(shape):
            yield from walk(shape.GroupItems, key+'/', keep, cells=cells)
        if cells and shape.HasTable:
            table = shape.Table
            for row in range(1, table.Rows.Count+1):
                for column in range(1, table.Columns.Count+1):
                    yield f'{key}/cell{row},{column}', table.Cell(row, column).Shape, keep


def kind_of(key, shape):
    if '/cell' in key:
        return 'table_cell'
    if template_bars.is_brush(shape):
        return 'brush'
    if shape.HasTable:
        return 'table'
    if shape.HasChart:
        return 'chart'
    if shape.Type in (11, 13, 28, 29) or (shape.Type == 14 and shape.PlaceholderFormat.ContainedType in (11, 13)):
        return 'picture'
    if shape.Type == 6:
        return 'group'
    if shape.Type in (14, 17) and shape.HasTextFrame:
        return 'textbox'
    if shape.Type == 16:
        return 'media'
    if shape.HasSmartArt:
        return 'smartart'
    return 'shape'


def locked_object(key, shape, keep, kind):
    return keep or (kind == 'group' and any(item_keep for _, _, item_keep in walk(shape.GroupItems)))


def current_context(app, deck):
    page, selection = None, set()
    try:
        window = app.ActiveWindow
        if window.Presentation.FullName == deck.FullName:
            page = int(window.View.Slide.SlideIndex)
            selected = window.Selection
            if selected.Type in (2, 3):
                shapes = selected.ChildShapeRange if selected.HasChildShapeRange else selected.ShapeRange
                selection = {int(shape.Id) for shape in shapes}
    except (AttributeError, TypeError, pythoncom.com_error):
        pass
    return {'pages': deck.Slides.Count, 'active_page': page, 'selected_shape_ids': sorted(selection),
            'slide_width': deck.PageSetup.SlideWidth, 'slide_height': deck.PageSetup.SlideHeight}


def text_of(shape):
    if shape.HasTextFrame:
        return shape.TextFrame.TextRange.Text or ''
    return ''


def list_objects(deck, page, *, filter_kind=None, query=None, offset=0):
    slide = slide_at(deck, page)
    if type(offset) is not int or offset < 0 or (query is not None and (not isinstance(query, str) or len(query) > 120)):
        raise ValueError('请提供有效的搜索词和偏移量。')
    entries = []
    total = 0
    for key, shape, keep in walk(slide.Shapes, cells=filter_kind == 'table_cell'):
        kind = kind_of(key, shape)
        if filter_kind and kind != filter_kind:
            continue
        text = text_of(shape)
        name = shape.Name
        if query and query.casefold() not in (name + '\n' + text).casefold():
            continue
        total += 1
        if total <= offset or len(entries) >= 60:
            continue
        entries.append({'id': f'{slide.SlideID}:{key}', 'type': kind, 'name': name, 'shape_id': shape.Id,
                        'text_excerpt': text[:130], 'protected': locked_object(key, shape, keep, kind)})
    return {'page': page, 'objects': entries, 'next_offset': offset + len(entries) if total > offset + len(entries) else None}


def slide_at(deck, page):
    if type(page) is not int or not 1 <= page <= deck.Slides.Count:
        raise ValueError('页码超出当前课件范围。')
    return deck.Slides(page)


def locate(deck, ref):
    if not isinstance(ref, str) or not re.fullmatch(r'\d+:\d+(?:/\d+)*(?:/cell\d+,\d+)?', ref):
        raise ValueError('对象 ID 无效，请先调用查找工具。')
    slide_id, key = ref.split(':', 1)
    slide = deck.Slides.FindBySlideID(int(slide_id))
    shape = core.get_shape(deck, slide.SlideIndex, key)
    kind = kind_of(key, shape)
    parts = key.split('/')
    ancestors = [core.get_shape(deck, slide.SlideIndex, '/'.join(parts[:i])) for i in range(1, len(parts))]
    keep = any(obj.Tags.Item('PPTCHECK').upper() == 'KEEP' for obj in [shape, *ancestors])
    return slide, shape, kind, locked_object(key, shape, keep, kind)


def get_member(obj, path):
    parts = path.split('.')
    for name in parts[:-1]:
        obj = getattr(obj, name)
    return obj, parts[-1]


def _hex(raw):
    raw = int(raw)
    return f'#{raw & 255:02X}{(raw >> 8) & 255:02X}{(raw >> 16) & 255:02X}'


def _normal_text(value):
    return value.replace('\r\n', '\r').replace('\n', '\r')


def _set_text(shape, value):
    rng = shape.TextFrame2.TextRange
    original = rng.Text or ''
    if not original:
        rng.Text = value
        return
    for op, a, b, c, d in reversed(SequenceMatcher(None, original, value, autojunk=False).get_opcodes()):
        if op == 'equal':
            continue
        offset = len(original[:a].encode('utf-16-le'))//2 + 1
        length = len(original[a:b].encode('utf-16-le'))//2
        if length:
            if c == d:
                rng.GetCharacters(offset, length).Delete()
            else:
                rng.GetCharacters(offset, length).Text = value[c:d]
        elif a == len(original):
            rng.InsertAfter(value[c:d])
        else:
            rng.GetCharacters(offset, 1).InsertBefore(value[c:d])


def property_map(shape, kind):
    fields = {}
    if kind != 'table_cell':
        fields.update({key: (shape, path) for key, path in GENERAL.items()})
        fields['layer'] = (shape, 'ZOrderPosition')
    if kind not in ('group', 'media', 'table', 'table_cell'):
        fields.update({key: (shape, path) for key, path in OUTLINE.items()})
    if kind not in ('group', 'media', 'table', 'picture', 'chart'):
        if shape.Fill.Type == 1:
            fields.update({key: (shape, path) for key, path in FILL.items()})
    if shape.HasTextFrame:
        fields.update({key: (shape.TextFrame.TextRange, path) for key, path in TEXT.items()})
    if kind == 'picture' and shape.Type not in (28, 29):
        fields.update({key: (shape.PictureFormat, path) for key, path in PICTURE.items()})
    if kind == 'chart':
        fields['chart_title'] = (shape.Chart, 'ChartTitle.Text')
        fields['chart_legend'] = (shape.Chart, 'HasLegend')
    return fields


def read_fields(shape, kind):
    values = {}
    for key, (owner, path) in property_map(shape, kind).items():
        try:
            if key == 'chart_title' and not owner.HasTitle:
                values[key] = ''
                continue
            obj, member = get_member(owner, path)
            raw = getattr(obj, member)
            if key in COLORS:
                raw = _hex(raw)
            elif key in BOOLEAN:
                raw = bool(raw) if raw in (0, -1, False, True) else None
            elif key in ('text', 'font_name', 'chart_title'):
                raw = raw or ''
            elif key in ('brightness', 'contrast'):
                raw = round(raw * 100, 4)
            elif isinstance(raw, float):
                raw = round(raw, 4)
            values[key] = raw
        except (AttributeError, ValueError, pythoncom.com_error):
            continue
    return values


def write_field(shape, kind, key, value):
    if key == 'text':
        _set_text(shape, value)
        return
    if key == 'chart_title':
        shape.Chart.HasTitle = bool(value)
        if value:
            shape.Chart.ChartTitle.Text = value
        return
    if key == 'layer':
        current = shape.ZOrderPosition
        for _ in range(abs(current-value)):
            shape.ZOrder(2 if value > current else 3)
        return
    owner, path = property_map(shape, kind)[key]
    if key in COLORS:
        value = int.from_bytes(bytes.fromhex(value[1:]), 'little')
    elif key in BOOLEAN and key != 'chart_legend':
        value = -1 if value else 0
    elif key in ('brightness', 'contrast'):
        value /= 100
    obj, member = get_member(owner, path)
    setattr(obj, member, value)


@dataclass(frozen=True)
class Change:
    id: str
    page: int
    name: str
    kind: str
    key: str
    before: object
    after: object


def validated_value(key, value, shape, slide):
    if key in NUMBERS:
        low, high = NUMBERS[key]
        if type(value) in (int, float) and math.isfinite(value) and low <= value <= high:
            return round(value % 360 if key == 'rotation' else value, 4)
    elif key == 'layer':
        count = shape.ParentGroup.GroupItems.Count if shape.Child == -1 else slide.Shapes.Count
        if type(value) is int and 1 <= value <= count:
            return value
    elif key in BOOLEAN:
        if type(value) is bool:
            return value
    elif key in COLORS:
        if isinstance(value, str) and re.fullmatch(r'#[0-9a-fA-F]{6}', value):
            return value.upper()
    elif key in ('text', 'font_name', 'chart_title'):
        if isinstance(value, str) and len(value) <= (20000 if key == 'text' else 200):
            return _normal_text(value)
    raise ValueError(f'「{LABELS[key]}」的值无效。')


def prepare(deck, edits, read_ids, instruction):
    if not isinstance(edits, list) or not 1 <= len(edits) <= 250:
        raise ValueError('修改清单应包含 1 到 250 个对象。')
    target_kind = requested_kind(instruction)
    changes = []
    seen = set()
    for edit in edits:
        if not isinstance(edit, dict) or not isinstance(edit.get('id'), str) or not isinstance(edit.get('set'), dict) or not edit['set']:
            raise ValueError('修改清单缺少对象 ID 或属性。')
        ref = edit['id']
        if ref not in read_ids or ref in seen:
            raise ValueError('请先读取每个对象的属性，并合并同一对象的修改。')
        seen.add(ref)
        slide, shape, kind, keep = locate(deck, ref)
        if keep or (target_kind and kind != target_kind):
            raise ValueError(f'「{shape.Name}」受保护或对象类型与用户指令不一致。')
        before = read_fields(shape, kind)
        proposed = dict(edit['set'])
        if 'fill_color' in proposed and before.get('fill_visible') is False:
            proposed.setdefault('fill_visible', True)
        if ('outline_color' in proposed or 'outline_width' in proposed) and before.get('outline_visible') is False:
            proposed.setdefault('outline_visible', True)
        if any(key not in before for key in proposed):
            missing = next(key for key in proposed if key not in before)
            raise ValueError(f'「{shape.Name}」没有可修改的属性 {missing}。')
        if kind != 'table_cell' and shape.LockAspectRatio == -1 and ('width' in proposed) != ('height' in proposed):
            if 'width' in proposed:
                width = validated_value('width', proposed['width'], shape, slide)
                proposed['height'] = before['height'] * width / before['width']
            else:
                height = validated_value('height', proposed['height'], shape, slide)
                proposed['width'] = before['width'] * height / before['height']
        for key, value in proposed.items():
            if key not in before:
                raise ValueError(f'「{shape.Name}」不支持该尺寸修改。')
            value = validated_value(key, value, shape, slide)
            if value != before[key]:
                changes.append(Change(ref, slide.SlideIndex, shape.Name, kind, key, before[key], value))
    return tuple(changes)


def apply(app, deck, changes):
    if deck.ReadOnly or deck.Final:
        raise RuntimeError('演示文稿是只读或已标记为最终版本。')
    targets = {}
    for change in changes:
        if change.id not in targets:
            slide, shape, kind, keep = locate(deck, change.id)
            if keep or kind != change.kind or slide.SlideIndex != change.page or shape.Name != change.name:
                raise RuntimeError('对象或所在页已变化，请重新生成预览。')
            targets[change.id] = (shape, kind, read_fields(shape, kind))
        if targets[change.id][2].get(change.key, object()) != change.before:
            raise RuntimeError('对象属性已变化，请重新生成预览。')
    app.StartNewUndoEntry()
    edits = {}
    for change in changes:
        edits.setdefault(change.id, []).append(change)
    try:
        for ref, properties in edits.items():
            shape, kind, _ = targets[ref]
            size_edit = any(item.key in ('width', 'height') for item in properties)
            locked = size_edit and shape.LockAspectRatio == -1
            if locked:
                shape.LockAspectRatio = 0
            try:
                # Cropping and resizing can affect the bounds. Apply the requested position after both.
                def order(item):
                    return 0 if item.key.startswith('crop_') else 2 if item.key in ('left', 'top') else 1
                for change in sorted(properties, key=order):
                    write_field(shape, kind, change.key, change.after)
            finally:
                if locked:
                    shape.LockAspectRatio = -1
        for change in changes:
            shape, kind, _ = targets[change.id]
            value = read_fields(shape, kind).get(change.key, object())
            if change.key in NUMBERS and isinstance(value, (int, float)):
                if abs(value-change.after) <= .12:
                    continue
            elif value == change.after:
                continue
            raise RuntimeError(f'「{change.name}」的{LABELS[change.key]}写入后与预览不同。')
    except Exception as error:
        raise RuntimeError(f'{error} PowerPoint 可能已应用部分改动，可用一次撤销回退这批操作。') from error
    return len(targets)

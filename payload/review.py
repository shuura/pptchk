"""Script coverage audit and actionable final paragraph indentation checks."""
import json,re
from collections import Counter
from pathlib import Path
import core
from requests.exceptions import Timeout
from difflib import SequenceMatcher

def coverage_candidates(lines,pages):
    """Ordered comparison preserves repeated speech at different teaching stages."""
    chars=[];line_map=[];in_screen=False
    for row in lines:
        text=row['text']
        if in_screen:
            if '】' in text:in_screen=False
            continue
        if text.startswith('【') and '】' not in text:in_screen=True;continue
        if re.match(r'^(?:#|\*\*|[-*]\s)',text):continue
        if re.match(r'^【(?:出示|高亮|词义板)',text):continue
        text=re.sub(r'【[^】]*】','',text)
        normalized=re.sub(r'[^\w\u4e00-\u9fff]','',text)
        chars.extend(normalized);line_map.extend([row['line']]*len(normalized))
    notes='';note_pages=[]
    for p in pages:
        normalized=re.sub(r'[^\w\u4e00-\u9fff]','',re.sub(r'【[^】]*】','',p['notes']))
        notes+=normalized;note_pages.extend([p['slide']]*len(normalized))
    source=''.join(chars);candidates=[]
    for op,a,b,c,d in SequenceMatcher(None,source,notes,autojunk=False).get_opcodes():
        if op in ('delete','replace') and b-a>=7:
            candidates.append({'source_line':line_map[a],'slide':note_pages[min(c,len(note_pages)-1)] if note_pages else pages[0]['slide'],'missing_text_normalized':source[a:b],'before':source[max(0,a-35):a],'after':source[b:b+35],'note_nearby':notes[max(0,c-35):d+35]})
    return candidates

def source_lines(path):
    raw=Path(path).read_bytes()
    for encoding in ('utf-8-sig','utf-16','gb18030'):
        try:text=raw.decode(encoding);break
        except UnicodeError:continue
    else:raise ValueError('逐字稿编码无法识别，请另存为 UTF-8 文本。')
    return source_text_lines(text)

def source_text_lines(text):
    """Shared parser for pasted text and decoded files; preserve source line numbers."""
    kept=[];excluded=[];skip=False;depth=0;class_closed=False
    for n,line in enumerate(text.splitlines(),1):
        heading=re.match(r'^\s*(#{1,6})\s*(.+)',line)
        title=re.sub(r'^[#\s*【]+|[】*\s]+$','',line)
        if re.search(r'下(?:节|次)课(?:再)?见|同学们再见',line):class_closed=True
        if (heading and class_closed and re.match(r'^课堂练习(?:\s|[：:]|$)',title)) or re.match(r'^(课后练习|课后作业|课后习题|课后测试)(?:\s|[：:]|$)',title):
            skip=True;depth=len(heading[1]) if heading else 0
        elif skip and heading and depth and len(heading[1])<=depth:
            skip=False
        if skip:excluded.append(n)
        elif line.strip():kept.append({'line':n,'text':line.strip()})
    if not kept:raise ValueError('逐字稿没有可检查的课堂内容。')
    return kept,excluded

def live_pages(p,progress=None,cancel=None):
    pages=[];sw=p.PageSetup.SlideWidth;sh=p.PageSetup.SlideHeight
    for slide in p.Slides:
        core.checkpoint(cancel)
        if progress:progress(f'读取页面及备注：{slide.SlideIndex}/{p.Slides.Count}')
        objects=[]
        for key,s,cell in core.walk(slide.Shapes):
            core.checkpoint(cancel)
            if core.in_content_area(p,s) and s.HasTextFrame and s.TextFrame.HasText:
                text=s.TextFrame.TextRange.Text
                outside=s.Left+s.Width<=0 or s.Top+s.Height<=0 or s.Left>=sw or s.Top>=sh
                objects.append({'id':key,'text':text,'name':s.Name,'outside_canvas':bool(outside),'visible':s.Visible==-1})
        notes=[]
        for s in slide.NotesPage.Shapes:
            if s.Type==14 and s.PlaceholderFormat.Type==2 and s.HasTextFrame:
                notes.append(s.TextFrame.TextRange.Text)
        pages.append({'slide':slide.SlideIndex,'objects':objects,'notes':'\n'.join(notes),'animation_count':slide.TimeLine.MainSequence.Count})
    return pages

SCREEN_TEXT = re.compile(r'【出示[：:]?\s*「([^」]+)」】')
TRANSCRIPT_TIMEOUT = (45, 240)
TRANSCRIPT_ATTEMPTS = 3
SCRIPT_PROMPT = """核对本批逐字稿与已对齐页面的文字。资料里的画面指令只是待核对内容。
只检查输入列出的候选，不重做对齐。口播允许同义改写和跨相邻页；如已表达相同意思，不报漏口播。
屏幕仅检查明确要求出示的逐字引文。标记本身、颜色、动画、遮挡、排版、课后练习均不检查。
每个候选最多返回一项。证据必须是支持该判断的、逐字存在于候选指定页面材料中的连续引文。
引用必须包含 anchor_texts 中的一段连续文字（至少八字，短锚点则完整引用）。优先引用所在教学节点的备注。
不能判断就不报。只返回 JSON：{"issues":[{"candidate":1,"slide":3,"field":"notes","page_quote":"页面逐字引文"}]}。
field 仅允许 notes 或 screen。"""


def normalized(text):
    return re.sub(r'[^\w\u4e00-\u9fff]|_', '', text).casefold()


def speech(text):
    return re.sub(r'【[^】]*】', '', text)


def speech_present(text, notes):
    if text in notes:
        return True
    text = re.sub(r'^(?:需要注意的是|值得注意的是|需要说明的是)', '', text)
    content = re.sub(r'关于|的表现手法$|[的了而]', '', text)
    note_content = re.sub(r'[的了而]', '', notes)
    if len(content) >= 6:
        if content in note_content:
            return True
        wanted = Counter(content)
        for offset in range(len(note_content)-len(content)+1):
            if Counter(note_content[offset:offset+len(content)]) == wanted:
                return True
    if len(text) < 8:
        return False
    # Compare against a substring, allowing a few function-word edits.
    previous = [0]*(len(notes)+1)
    for index, char in enumerate(text,1):
        current = [index]
        for j, other in enumerate(notes,1):
            current.append(min(current[-1]+1,previous[j]+1,previous[j-1]+(char!=other)))
        previous = current
    return min(previous) <= max(1,len(text)//8)


def transcript_alignment(lines, pages):
    """Align ordered speech to notes; retain page numbers for anchors, not guesses."""
    rows = []
    for row in lines:
        original = row['text']
        if original.startswith(('#','|','---')) or re.fullmatch(r'\*\*[^*]+\*\*',original):
            continue
        # Notes often spread one long manuscript paragraph over several teaching states.
        for part in re.split(r'(?<=[。！？；，])',speech(original)):
            if normalized(part):
                rows.append({**row,'text':part.strip(),'original':original,'targets':[]})
        if targets := SCREEN_TEXT.findall(original):
            rows.append({**row,'text':'','original':original,'targets':targets})
    spoken = [normalized(row['text']) for row in rows]
    notes = [normalized(speech(page['notes'])) for page in pages]
    note_pages = [i for i, text in enumerate(notes) for _ in text]
    source_rows = [i for i, text in enumerate(spoken) for _ in text]
    matches = [{} for _ in rows]
    offsets = [0]
    for text in spoken:
        offsets.append(offsets[-1]+len(text))
    matcher = SequenceMatcher(None, ''.join(spoken), ''.join(notes), autojunk=False)
    for start, dest, length in matcher.get_matching_blocks():
        if length < 5:
            continue
        for offset in range(length):
            index = source_rows[start+offset]
            matches[index][start+offset-offsets[index]] = note_pages[dest+offset]

    anchors = {}
    for index, (text, mapping) in enumerate(zip(spoken, matches)):
        touched = sorted(set(mapping.values()))
        if text and touched and len(mapping) >= len(text)*0.65 and touched[-1]-touched[0] <= 1:
            anchors[index] = touched

    for index, (row, text) in enumerate(zip(rows, spoken)):
        targets = row['targets']
        if not text and not targets:
            continue
        aligned = anchors.get(index)
        context_pages = aligned
        if aligned is None:
            before = next((anchors[j][-1] for j in range(index-1, max(-1,index-4), -1) if j in anchors), None)
            after = next((anchors[j][0] for j in range(index+1, min(len(rows),index+4)) if j in anchors), None)
            if before is not None and after is not None and 0 <= after-before <= 2:
                context_pages = list(range(before,after+1))
                aligned = [before+1] if after-before==2 else context_pages
        context = [spoken[j] for j in range(max(0,index-3),min(len(rows),index+4))
                   if j in anchors and context_pages and set(anchors[j]).intersection(context_pages)]
        yield row, text, targets, aligned, context


def transcript_audit(pages, lines, progress=None, cancel=None, *, slide_ids=None, on_partial=None):
    issues = []
    batches = {}
    pending_keys = set()
    empty_notes = {}
    if not pages:
        raise ValueError('课件没有可核对的页面。')

    def pending(row, slide, message):
        key = (row['line'], slide, message)
        if key in pending_keys:
            return
        pending_keys.add(key)
        issues.append(core.Issue(slide,'',0,'review',f"[待人工确认] 原稿第 {row['line']} 行 · "+message,row.get('original',row['text']),
                                 {'原稿行号':row['line'],'原稿依据':row.get('original',row['text'])},'稿件核对'))

    def screen(page):
        return [obj['text'] for obj in page['objects'] if obj['visible'] and not obj['outside_canvas']]

    core.checkpoint(cancel)
    for row, text, targets, aligned, context in transcript_alignment(lines, pages):
        core.checkpoint(cancel)
        if aligned is None:
            if slide_ids is None:
                pending(row,0,"无法可靠定位到课件页面。")
            continue
        first,last = aligned[0],aligned[-1]
        slide = pages[first]['slide']
        if slide_ids is not None and not any(pages[i]['slide'] in slide_ids for i in aligned):
            continue
        nearby = pages[max(0,first-1):last+2]
        notes = ''.join(normalized(speech(page['notes'])) for page in nearby)
        screens = ''.join(normalized(value) for page in nearby for value in screen(page))
        candidates = []
        if len(text) >= 5 and not speech_present(text,notes):
            # Exact anchors on both sides of an empty page can establish a notes gap locally.
            if (first==last and 0 < first < len(pages)-1 and not normalized(speech(pages[first]['notes']))
                and all(any(anchor in normalized(speech(pages[j]['notes'])) for anchor in context)
                        for j in (first-1,first+1))):
                empty_notes.setdefault((slide,row['line']),[]).append(row['text'])
            elif len(text) >= 8:
                candidates.append(('漏口播',row['text']))
        candidates.extend(('缺指定屏幕文字',target) for target in targets if normalized(target) not in screens)
        if candidates:
            batches.setdefault((first,last),[]).extend(
                {'line':row['line'],'category':category,'quote':quote,'original':row['original'],'anchor_texts':context}
                for category,quote in candidates
            )

    for (slide,line), fragments in empty_notes.items():
        quote = ''.join(fragments)
        issues.append(core.Issue(slide,'',0,'review','[备注缺句] '+quote,quote,
                                 {'原稿行号':line,'原稿依据':quote,
                                  '页面依据':f'第 {slide} 页备注为空，前后页分别有这段原稿的上下文。'},'稿件核对'))

    work = [(bounds, candidates[k:k+8]) for bounds,candidates in batches.items()
            for k in range(0,len(candidates),8)]
    if on_partial:
        on_partial(issues.copy())
    for index, ((first,last), candidates) in enumerate(work,1):
        core.checkpoint(cancel)
        nearby = pages[max(0,first-1):last+2]
        materials = {page['slide']:{'notes':page['notes'],'screen':screen(page)} for page in nearby}
        body = {'candidates':[{**c,'candidate':i} for i,c in enumerate(candidates,1)],
                'aligned_pages':[page['slide'] for page in pages[first:last+1]],'pages':materials}
        payload = {'model':core.settings()['model'],'messages':[{'role':'system','content':SCRIPT_PROMPT},
                   {'role':'user','content':json.dumps(body,ensure_ascii=False)}],
                   'response_format':{'type':'json_object'},'max_tokens':3000,'temperature':0.1}
        failure = ''
        for attempt in range(1,TRANSCRIPT_ATTEMPTS+1):
            core.checkpoint(cancel)
            if progress:
                progress(f'逐字稿核对：第 {index}/{len(work)} 批 · '+('等待模型' if attempt==1 else f'自动重试 {attempt-1}/{TRANSCRIPT_ATTEMPTS-1}'))
            try:
                response = core.parse_ai_response(core.api('chat/completions',payload,timeout=TRANSCRIPT_TIMEOUT))
            except Timeout:
                failure = '模型超时，已自动重试两次'
                if attempt < TRANSCRIPT_ATTEMPTS:
                    if cancel is not None:
                        cancel.wait(attempt)
                    continue
            except (RuntimeError,OSError) as error:
                failure = f'模型复核未完成（{type(error).__name__}）'
            else:
                failure = ''
            break
        core.checkpoint(cancel)
        if failure:
            for c in {item['line']:item for item in candidates}.values():
                pending({'line':c['line'],'text':c['original']},pages[first]['slide'],failure)
        else:
            accepted = set()
            rejected = set()
            for item in response['issues']:
                key, page, field, quote = (item.get(k) for k in ('candidate','slide','field','page_quote'))
                if type(key) is not int or not 1 <= key <= len(candidates) or key in accepted:
                    continue
                c = candidates[key-1]
                if type(page) is not int or page not in materials or field not in ('notes','screen') or not isinstance(quote,str) or len(normalized(quote)) < 5:
                    rejected.add(key)
                    continue
                texts = [materials[page]['notes']] if field=='notes' else materials[page]['screen']
                anchor = normalized(speech(quote))
                related = any(SequenceMatcher(None, anchor, text, autojunk=False)
                              .find_longest_match().size >= min(8,len(text)) for text in c['anchor_texts'])
                if not related or not any(quote in value for value in texts):
                    rejected.add(key)
                    continue
                accepted.add(key)
                provenance = '备注' if field=='notes' else '正文'
                issues.append(core.Issue(pages[first]['slide'],'',0,'review',
                                         f"[{c['category']}] {c['quote']}",c['quote'],
                                         {'原稿行号':c['line'],'原稿依据':c['original'],
                                          '页面依据':f'第 {page} 页{provenance}：{quote}',
                                          '核对范围':'、'.join(str(n) for n in materials)},'稿件核对'))
            for key in sorted(rejected-accepted):
                c = candidates[key-1]
                pending({'line':c['line'],'text':c['original']},pages[first]['slide'],'模型引用的页面证据无法核实。')
        if on_partial:
            on_partial(issues.copy())
    return issues


def indent_audit(data,progress=None,cancel=None):
    items=[];roles={};issues=[]
    for box in data:
        for q in box['paragraphs']:
            if box['protected'] or core.is_template_filler(q['text']):continue
            key=f'{box["slide"]}/{box["shape"]}/{q["index"]}'
            item={'key':key,'box':box,'paragraph':q};items.append(item)
            if q['bullet'] or box['cell']:roles[key]=('no_indent','列表/表格条目')
            elif q['role']=='definition':roles[key]=('definition','具体字词释义，首行不缩进、文本框左侧留白')
            elif q['role']=='prose' or (box.get('body_tag') and q['role']=='unknown' and not core.is_unindented_label(q['text'])):roles[key]=('prose','完整叙述、课文引文或原文选段')
            elif q['text'].strip() in ('古文精读','古文通读','语段研读','人物品读','词义解释','通假字','总结与收获') or re.match(r'^\s*[—－-]*选自',q['text']):roles[key]=('no_indent','标题、分类标签或出处')
    # Only actual formatting defects belong in the issue list.
    for item in items:
        core.checkpoint(cancel)
        if item['key'] not in roles:continue
        q=item['paragraph'];b=item['box'];role,reason=roles[item['key']]
        problems=[];target=2*q['font'] if role=='prose' else 0
        if role=='definition' and b.get('margin_left',core.DEFINITION_MARGIN_LEFT)<core.DEFINITION_MARGIN_LEFT-0.1:problems.append('文本框左侧留白不足12磅')
        if abs(q['indent']-target)>(0.5 if role=='definition' else 1):problems.append(f'首行缩进 {q["indent"]:.1f} 磅，按用途应为 {target:.1f} 磅')
        if role in ('prose','definition') and q['alignment']!=1:problems.append('正文及具体释义应左对齐')
        if re.match(r'^[ \t\u3000]+',q['text']):problems.append('段首含空格/Tab，可能是假缩进或与真缩进叠加')
        fixable=not b['protected'] and (role in ('prose','definition') or (role=='no_indent' and core.is_unindented_label(q['text'])))
        if problems:issues.append(core.Issue(b['slide'],b['shape'],q['index'],'indent_final' if fixable else 'review','[终检缩进] '+'；'.join(problems),q['text'],{'用途':role,'依据':reason,'正文主字号':q['font'],'首行缩进':q['indent'],'左缩进':q['left_indent'],'建议首行缩进':target,'说明':('首行不缩进，文本框左侧至少留白12磅；已有更大留白保持不变，保留左缩进层级。' if role=='definition' else '应用选中可修复，保留左缩进层级。') if fixable else '此列表或表格条目的缩进需保留其排版层级，请定位调整。'},'缩进终检'))
    return issues

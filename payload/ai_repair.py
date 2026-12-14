"""Model proposals are constrained operations, never executable model code."""
import json
import core

PROMPT=core.SYSTEM

def propose(p,issue):
    data=core.snapshot(p,[issue.slide])
    result=core.api('chat/completions',{'model':core.settings()['model'],'messages':[{'role':'system','content':PROMPT},{'role':'user','content':json.dumps({'problem':issue.__dict__,'page':data},ensure_ascii=False)}],'response_format':{'type':'json_object'},'temperature':0.1})
    plans=core.parse_ai_response(result)['issues']
    if not plans:return None
    if len(plans)!=1:raise ValueError('模型返回多个操作，请重新生成单项修复方案。')
    plan=plans[0].get('repair_plan')
    return prepare(data,issue,plan,p) if plan else None

def prepare(data,issue,plan,p=None):
    import copy
    data=[b for b in data if b['slide']==issue.slide]
    if not isinstance(plan,dict):raise ValueError('没有可执行的修复方案。')
    plan=copy.deepcopy(plan);plan.pop('summary_reflow',None);action=plan.get('action')
    if action!='text':raise ValueError('AI 仅支持内容修订；格式请使用规则检查。')
    shape=str(plan.get('shape'));para=plan.get('paragraph')
    if shape!=issue.shape or para!=issue.paragraph:raise ValueError('方案必须修改当前问题对应的段落。')
    box=next((b for b in data if b['shape']==shape and not b['protected']),None)
    q=next((q for q in box['paragraphs'] if q['index']==para),None) if box else None
    if not q:raise ValueError('模型未指定有效段落。')
    text=plan.get('text')
    if not isinstance(text,str) or not text.strip() or len(text)>2000:raise ValueError('模型替换文字无效。')
    if '\n' in text or '\r' in text:raise ValueError('跨段落重写需人工处理，避免改变段落结构。')
    if text==q['text']:raise ValueError('建议与原文相同，无需修改。')
    if core.paragraph_role(q['text'])=='keywords':
        import re
        words=[w.strip(' 。．.') for w in re.split(r'[、，,；;\s]+',re.split(r'[:：]',q['text'],maxsplit=1)[1]) if w.strip(' 。．.')]
        from summary_completion import terms
        missing=[w for w in words if w not in terms(text)]
        if missing:raise ValueError('补全方案缺少这些词的具体释义：'+'、'.join(missing))
    plan['shape']=shape;plan['before']=q['text']
    plan['snapshot']={b['shape']:'\r'.join(q['text'] for q in b['paragraphs']) for b in data}
    return core.Issue(issue.slide,issue.shape,issue.paragraph,'ai_edit',str(plan.get('reason','AI 修复方案')),issue.before,plan,'AI方案')

def preview(issue):
    value=issue.value if isinstance(issue.value,dict) else {}
    plan=value if issue.kind=='ai_edit' else value.get('修复方案')
    if plan:
        if plan['action']=='font_color':return f'将原文中的“{plan["word"]}”'+('改为标准深红色 #C00000（标准色第一个）。' if plan['make_red'] else '恢复为本段正文颜色。')+'其他字词、字号和排版保持不变。'
        if plan['action']=='text':return '修改前：\n'+plan['before']+'\n\n修改后：\n'+plan['text']
        if plan['action']=='format':return f'设为 {plan["font"]} 磅，首行缩进 {plan["indent"]} 磅，左对齐。'
        if plan['action']=='summary_compact':return '保留知识点、去除重复释义；字号最高 20 磅、1.05 倍行距，重排上下栏目及分隔线。'
    if issue.kind=='placeholder_delete':return '删除下列占位对象（含列出的版式、母版对象）。\n'+ '\n'.join(f"{t.get('location') or ('第 %s 页'%t['slide'])} · {t['name']} · {t['reason']} · {t['text'] or '空占位框'}" for t in issue.value['targets'])
    if issue.kind=='body':return f'首行缩进 {issue.value} 磅，统一左对齐，清除段首假缩进空格；衬条按素材模板样式跟随文字。'
    if issue.kind=='highlight_repair':return '恢复模板第 2 页双层矩形刷色：每层 75% 透明度、错位叠加、无描边；随关联文字调整宽度和位置，高度仅微调。'
    if issue.kind=='indent':return '具体释义首行不缩进，左对齐；文本框左侧至少留白12磅，已有更大留白保持不变。清除段首空格，保留段落左缩进。'
    if issue.kind in ('loan_gloss','lesson_marks'):return '修改前：\n'+issue.before+'\n\n修改后：\n'+issue.value
    if issue.kind=='replace':return '修改后：\n'+str(issue.value)
    if issue.kind=='summary_layout':return '去掉重复释义，按内容高度调整上下栏目、标题和分隔线。'
    if issue.kind=='citation':return '出处移到右下方，设为灰色“——选自《书名》”；正文上移、左对齐并保留两字缩进。'
    return value.get('预计修复') or value.get('修改建议') or value.get('建议') or value.get('说明') or ('需人工确认具体改法；当前没有可执行方案。' if issue.kind=='review' else str(issue.value))

def execute(p,page,plan):
    action=plan['action']
    if action!='text':raise ValueError('旧版 AI 格式方案已停用，请使用规则检查。')
    s=core.get_shape(p,page,plan['shape'])
    if s.Tags.Item('PPTCHECK')=='KEEP':raise RuntimeError('对象已标记保持原样。')
    tr=s.TextFrame2.TextRange;q=tr.GetParagraphs(plan['paragraph'])
    if q.Text.rstrip('\r\n')!=plan['before']:raise RuntimeError('文字已变化，请重新生成修复方案。')
    import highlights
    def excess_height():
        return max(0.,tr.BoundHeight-s.Height+s.TextFrame2.MarginTop+s.TextFrame2.MarginBottom)
    old_excess=excess_height()
    bindings=highlights.capture(p,page,plan['shape'],s)
    # Edit only differing spans, from right to left, retaining formatting of unchanged runs.
    from difflib import SequenceMatcher
    before=plan['before'];after=plan['text']
    for op,a,b,c,d in reversed(SequenceMatcher(None,before,after,autojunk=False).get_opcodes()):
        if op=='equal':continue
        offset=len(before[:a].encode('utf-16-le'))//2+1
        length=len(before[a:b].encode('utf-16-le'))//2
        if length:q.GetCharacters(offset,length).Text=after[c:d]
        elif a<len(before):q.GetCharacters(offset,1).InsertBefore(after[c:d])
        else:q.GetCharacters(1,len(before.encode('utf-16-le'))//2).InsertAfter(after[c:d])
    if plan.get('summary_reflow'):
        from summary_layout import NoRoom,reflow
        try:reflow(p,p.Slides(page))
        except NoRoom:reflow(p,p.Slides(page),compact=True)
    if excess_height()>old_excess+2:raise RuntimeError('试排后文字超出框高的程度增加，未应用到原页。')
    highlights.realign(s,bindings)

def apply(p,issue):
    if issue.value['action']=='font_color':
        from red_review import apply_color
        apply_color(p,issue.slide,issue.value);issue.applied=True;return
    evidence=issue.value.get('evidence',[])
    if evidence:
        pages={row['slide']:row['text'] for row in core.deck_context(p)}
        if any(e['quote'] not in pages.get(e['slide'],'') for e in evidence):
            raise RuntimeError('引用依据已变化，请重新进行 AI 内容检查。')
    original=p.Slides(issue.slide)
    trial=original.Duplicate().Item(1)
    try:execute(p,trial.SlideIndex,issue.value)
    finally:trial.Delete()
    execute(p,original.SlideIndex,issue.value)
    issue.applied=True

"""Parse source and summary entries without equating a word with a sense."""
import re

HEAD=re.compile(r'(?<![\u4e00-\u9fff])[“「"]?([\u4e00-\u9fff]{1,12})[”」"]?(?:[（(][^）)\r\n]{1,40}[）)])?\s*[:：]')

CATEGORIES=('古今异义','通假字','词类活用','使动用法','意动用法','一字多义')
COMPACT=re.compile(r'古今异义\s*[:：]\s*([\u4e00-\u9fff]+(?:[、，,][\u4e00-\u9fff]+)*)(?=[。；;\s]|$)')
def compact_heads(text):
    return {w for m in COMPACT.finditer(text) for w in re.split('[、，,]',m[1])}

def add_layout_facts(p,data):
    import loan_gloss,core
    for n in loan_gloss.summary_pages(data):
        slide=p.Slides(n);decor=[]
        for _,s,_ in core.walk(slide.Shapes):
            if s.Type==1 and s.AutoShapeType in (27,31,32) or s.Type==9 and s.Width>100 and s.Height<4:
                decor.append((s.Name,int(s.AutoShapeType) if s.Type==1 else '分隔线',round(s.Left),round(s.Top),round(s.Width),round(s.Height)))
        for b in data:
            if b['slide']==n:
                b['summary_layout_pt']=dict(page_size=[p.PageSetup.SlideWidth,p.PageSetup.SlideHeight],box=[b[k] for k in ('x','y','w','h')],fonts=[q['font'] for q in b['paragraphs']],braces_and_lines=decor)

def entries(text,source=False):
    for line in text.splitlines():
        line=re.sub(r'^\s*(?:重点字词|文言知识)\s*[:：]\s*','',line.strip().replace('**',''))
        if not source:line=COMPACT.sub('  ',line)
        for cat in CATEGORIES:
            line=re.sub(re.escape(cat)+r'\s*[:：]\s*',' ',line)
        # Some older boards use a semicolon instead of the first colon.
        pattern=HEAD if not source or HEAD.search(line) else re.compile(HEAD.pattern.replace('[:：]', '[:：；;]'))
        # Treat a summary's parenthesized loan entry as its own head.
        loan=re.compile(r'(?<![\u4e00-\u9fff])([\u4e00-\u9fff])[（(](?=[同通][“‘])')
        active=re.compile(r'(?<![\u4e00-\u9fff])([\u4e00-\u9fff]{1,8})[（(](?=[^（）()：:]*?(?:活用|使动|意动))')
        # An implicit head starts an entry, not a fragment inside a definition.
        explicit=list(pattern.finditer(line))
        implicit=[m for rx in (loan,active) for m in rx.finditer(line)
                  if (m.start()==0 or line[m.start()-1].isspace() or line[m.start()-1] in '；;。')
                  and not any(h.start()<=m.start()<h.end() for h in explicit)]
        matches=sorted([*explicit,*implicit],key=lambda m:m.start())
        for i,m in enumerate(matches):
            end=matches[i+1].start() if i+1<len(matches) else len(line)
            meaning=line[m.end():end].strip(); word=m[1]
            if m.re in (loan,active):meaning=meaning.rstrip('）)')
            if word in ('重点字词','文言知识','总结') or not re.search(r'[\w]',meaning):continue
            yield word,meaning,line[m.start():end].strip()

def terms(text):return list(dict.fromkeys([w for w,_,_ in entries(text)]+sorted(compact_heads(text))))

def glossary(context,before):
    result=[];seen=set()
    for page in context:
        text=page['text']
        if page['slide']>=before:continue
        if not any(t in text for t in ('词义解释','字词解释',*CATEGORIES)) and len([l for l in text.splitlines() if l.strip()])!=1:continue
        parsed=[]
        last_ancient=None
        for line in text.splitlines():
            if last_ancient and re.match(r'^\s*[（(]今[）)]',line):
                parsed.append((last_ancient,line.strip(),line.strip()));last_ancient=None;continue
            for word,meaning,quote in entries(line,True):
                parsed.append((word,meaning,quote))
                last_ancient=word if re.match(r'[（(]古[）)]',meaning) else None
        for word,meaning,quote in parsed:
            if word.endswith(('曰','云')) or quote not in text:continue
            key=word,meaning.strip(' 。.')
            if key in seen:continue
            seen.add(key);result.append(dict(term=word,definition=meaning,slide=page['slide'],quote=quote))
    return result

def uncovered(senses,text,mappings=()):
    """Literal matches are local; paraphrases need a model alignment anchored on both ends."""
    targets=list(entries(text)); result=[]
    for e in senses:
        if e['term'] in compact_heads(text) and re.match(r'[（(][古今][）)]',e['definition']):continue
        meanings=[v for w,v,_ in targets if w==e['term']]; src=e['definition'].rstrip(' 。.')
        def canon(v):return re.sub(r'^([同通])[“‘\"「]?([\u4e00-\u9fff])[”’\"」]?[,，]',r'同\2，',v)
        if re.match(r'[（(][古今][）)]',src) and any(src in v for v in meanings):continue
        # A merged polysemy entry can contain several meaning + source-clause pairs.
        if any(re.search(r'(?:^|[；;])\s*'+re.escape(src)+r'[（(][^（）()]+[）)]',v) for v in meanings):continue
        if any(canon(v.rstrip(' 。.'))==canon(src) for v in meanings):continue
        if any(v.rstrip(' 。.')==src or re.fullmatch(re.escape(src)+r'[（(][^）)]+[）)][。.]?',v) for v in meanings):continue
        if any(isinstance(a,dict) and a.get('slide')==e['slide'] and a.get('source')==e['quote'] and isinstance(a.get('summary'),str) and a['summary'].strip(' ，。；;') and any(a['summary'] in v for v in meanings) for a in mappings):continue
        result.append(e)
    return result

def tasks(data,context):
    import core
    result=[]
    for page in sorted({b['slide'] for b in data}):
        boxes=[b for b in data if b['slide']==page and not b['protected']]
        labels=[b for b in boxes if any(q['text'].strip()=='文言知识' for q in b['paragraphs'])]
        upper=[]
        if labels:
            label=labels[0]
            lower=[b for b in boxes if any(q['text'].strip() in ('人物特点','品读人物','收获启示','明白道理') for q in b['paragraphs'])]
            if lower and 'y' in label:
                upper=[b for b in boxes if b['paragraphs'] and b.get('x',0)>label.get('x',0)+20 and b.get('y',0)<min(x['y'] for x in lower) and b not in labels]
        keyword=[b for b in boxes if any(core.paragraph_role(q['text'])=='keywords' for q in b['paragraphs'])]
        targets=upper or keyword
        if not targets:continue
        entries=glossary(context,page)
        existing='  '.join(q['text'] for b in targets for q in b['paragraphs'])
        missing=uncovered(entries,existing)
        candidates=[(b,q) for b in targets for q in b['paragraphs'] if core.paragraph_role(q['text'])=='keywords']
        if not candidates and (missing or entries):candidates=[(targets[0],targets[0]['paragraphs'][0])]
        for b,q in candidates:
            elsewhere='  '.join(p['text'] for other in targets for p in other['paragraphs'] if (other['shape'],p['index'])!=(b['shape'],q['index']))
            needed=[e['term'] for e in entries if e['term'] not in terms(elsewhere)]
            if core.paragraph_role(q['text'])=='keywords':
                needed+=re.split(r'[、，,；;\s]+',re.split(r'[:：]',q['text'],maxsplit=1)[1].strip(' 。.'))
            needed=list(dict.fromkeys([w for w in needed if w]))
            result.append({'slide':page,'shape':b['shape'],'paragraph':q['index'],'text':q['text'],'elsewhere':elsewhere,'required_terms':needed,'taught_glossary':entries,'summary_reflow':bool(upper)})
    return result


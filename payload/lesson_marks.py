"""Local punctuation rules for classical-Chinese lesson slides."""
import re

HAN = r'[\u3400-\u9fff]'
LABELS = {'全文','原文','古文精读','古文通读','语段研读','课文原文','阅读全文','全文回顾','总结与收获','课堂总结','读一读','想一想','人物品读','词义解释','文言知识'}

FULLTEXT_LABELS = {'全文','原文','古文通读','课文原文','阅读全文','全文回顾'}


def title_targets(boxes, width, deck_name='', header_labels=None):
    """Find the work name immediately above the wide passage, not a side annotation."""
    targets = set()
    pages = {}
    for b in boxes:
        if not b['cell']:
            pages.setdefault(b['slide'], []).append(b)
    for n, page in pages.items():
        texts = [q['text'].strip() for b in page for q in b['paragraphs']]
        if header_labels is not None:
            texts.extend(header_labels(n))
        signposted = any(t in FULLTEXT_LABELS for t in texts)
        if not signposted and any(t in LABELS for t in texts):
            continue
        for body in page:
            if body['w'] < width * .48: continue
            for j,q in enumerate(body['paragraphs']):
                if q['role'] in ('definition','keywords') or not re.search(r'[。！？]',q['text']): continue
                candidates = []
                for b in page:
                    if b is body:
                        if not j: continue
                        h = b['paragraphs'][j-1]
                        distance = 0
                    else:
                        if len(b['paragraphs']) != 1 or b['y'] >= body['y']: continue
                        h = b['paragraphs'][0]
                        distance = body['y'] - b['y'] - b['h']
                        if not -h['font'] <= distance <= 5*h['font']: continue
                    t = strip_book_marks(h['text']).strip()
                    if t in LABELS or not re.fullmatch(r'[\u3400-\u9fff\w·・，、： \-]{1,45}',t): continue
                    if not (signposted or t in deck_name): continue
                    center = abs(b['x'] + b['w']/2 - (body['x'] + body['w']/2))
                    if t not in deck_name and (h['alignment']!=2 or center>width*.13): continue
                    candidates.append(((t not in deck_name,center,abs(distance)),b,h))
                if candidates:
                    candidates.sort(key=lambda item:item[0])
                    if len(candidates)==1 or candidates[0][0]!=candidates[1][0]:
                        _,b,h=candidates[0]
                        targets.add((n,b['shape'],h['index']))
    return targets

def slide_header_labels(slide, slide_height):
    # Body scanning can exclude the section label in the top band.
    from core import walk

    for _, shape, cell in walk(slide.Shapes):
        if cell or shape.Top >= slide_height * .16 or not shape.HasTextFrame or not shape.TextFrame.HasText:
            continue
        text = shape.TextFrame.TextRange.Text.strip()
        if text in LABELS:
            yield text


def strip_book_marks(text):
    return re.sub(r'^(\s*)[《〈]+|[》〉]+(\s*)$', r'\1\2', text)

def quote_pairs(text):
    """Only paired Chinese outer quotations; keep inner quotes and apostrophes."""
    chars=list(text)
    depth=0
    start=None
    for i,c in enumerate(text):
        if c in '“「『' or c=='"' and not depth:
            depth+=1; start=None
        elif c in '”」』"':
            depth=max(0,depth-1); start=None
        elif not depth:
            if c=='‘': start=(i,'’')
            elif c in "’'" and i and i+1<len(text) and text[i-1].isascii() and text[i-1].isalnum() and text[i+1].isascii() and text[i+1].isalnum(): continue
            elif start and c==start[1]:
                k,_=start
                if re.search(HAN,text[k+1:i]):chars[k],chars[i]='“','”'
                start=None
            elif c=="'": start=(i,c)
    return ''.join(chars)


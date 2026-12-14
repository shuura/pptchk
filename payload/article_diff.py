"""Exact text comparison. Offsets are half-open Python Unicode code-point ranges."""
from typing import NamedTuple
import unicodedata


class Change(NamedTuple):
    a0: int
    a1: int
    b0: int
    b1: int

    @property
    def kind(self):
        return '新增' if self.a0 == self.a1 else '删除' if self.b0 == self.b1 else '替换'


def _lcs_bits(a, b):
    """Bit j is the increase in LCS length from b[:j] to b[:j+1]."""
    masks = {}
    for j, ch in enumerate(b):
        masks[ch] = masks.get(ch, 0) | (1 << j)
    row = 0
    for ch in a:
        x = row | masks.get(ch, 0)
        row = x & ~(x - ((row << 1) | 1))
    return row


def _split(a, b, mid):
    # Hirschberg: choose the split of b maximizing the two halves' LCS.
    n = len(b)
    size = (n + 7) // 8
    left = _lcs_bits(a[:mid], b).to_bytes(size, 'little')
    right = _lcs_bits(a[mid:][::-1], b[::-1]).to_bytes(size, 'little')
    score = best = at = 0  # relative to the score at split 0
    for j in range(n):
        r = n - 1 - j
        score += ((left[j//8] >> (j%8)) & 1) - ((right[r//8] >> (r%8)) & 1)
        if score > best:
            best, at = score, j + 1
    return at


def compare(a, b):
    """Return consecutive differences separated by a longest exact common subsequence."""
    changes = []

    def emit(i, j, k, l):
        if i == j and k == l:
            return
        if changes and (changes[-1].a1, changes[-1].b1) == (i, k):
            i, _, k, _ = changes.pop()
        changes.append(Change(i, j, k, l))

    def visit(i, j, k, l):
        while i < j and k < l and a[i] == b[k]:
            i += 1
            k += 1
        while i < j and k < l and a[j-1] == b[l-1]:
            j -= 1
            l -= 1
        if i == j or k == l:
            emit(i, j, k, l)
        elif j-i == 1 or l-k == 1:
            if j-i == 1:
                x, y = i, b.find(a[i], k, l)
            else:
                x, y = a.find(b[k], i, j), k
            if min(x, y) < 0:
                emit(i, j, k, l)
            else:
                emit(i, x, k, y)
                emit(x+1, j, y+1, l)
        elif set(a[i:j]).isdisjoint(b[k:l]):
            emit(i, j, k, l)
        else:
            mid = (j-i)//2
            split = k + _split(a[i:j], b[k:l], mid)
            visit(i, i+mid, k, split)
            visit(i+mid, j, split, l)

    visit(0, len(a), 0, len(b))
    # Before reporting success check that no unequal text lies outside the report.
    i = k = 0
    for x, y, u, v in changes:
        if not (i <= x <= y <= len(a) and k <= u <= v <= len(b) and a[i:x] == b[k:u]):
            raise RuntimeError('差异位置未通过复核。')
        i, k = y, v
    if a[i:] != b[k:]:
        raise RuntimeError('文末差异未通过复核。')
    return changes


class Finding(NamedTuple):
    # Raw text ranges. An insertion point is represented by ((offset, offset),).
    left: tuple
    right: tuple
    reason: str

    @property
    def kind(self):
        return ('新增' if self.left[0][0] == self.left[-1][1] else
                '删除' if self.right[0][0] == self.right[-1][1] else '替换')


def _space(c):
    return c.isspace() or c in '\u200b\ufeff'


def _units(s):
    """Fold only explicit wide/narrow equivalents; keep other compatibility glyphs."""
    keys, spans = [], []
    for i, c in enumerate(s):
        if _space(c):
            continue
        d = unicodedata.decomposition(c)
        key = chr(int(d.split()[1], 16)) if d.startswith(('<wide>', '<narrow>')) else c
        # A half-width voiced kana occupies two input positions (e.g. ｶﾞ → ガ).
        if key in '\u3099\u309a' and keys and spans[-1][1] == i:
            pair = unicodedata.normalize('NFC', keys[-1]+key)
            if len(pair) == 1:
                keys[-1] = pair
                spans[-1] = (spans[-1][0], i+1)
                continue
        keys.append(key)
        spans.append((i,i+1))
    return ''.join(keys), spans


def _ranges(spans, start, end, point):
    if start == end:
        return ((point,point),)
    out = []
    for x,y in spans[start:end]:
        if out and out[-1][1] == x:
            out[-1] = (out[-1][0],y)
        else:
            out.append((x,y))
    return tuple(out)


def classify(a, b):
    """Align body text first; compare spacing and width at the original positions."""
    body, style = [], []
    if a == b:
        return {'正文': body, '格式': style}
    ak, aa = _units(a)
    bk, bb = _units(b)
    pa = pb = 0

    def gap(x, u):
        # Between two paired characters there may also be unpaired inserted/deleted
        # letters. Those belong to the body finding; reconcile only whitespace here.
        if a[pa:x] == b[pb:u]:
            return
        old = [(i,i+1) for i in range(pa,x) if _space(a[i])]
        new = [(i,i+1) for i in range(pb,u) if _space(b[i])]
        for i,j,k,l in compare(''.join(a[p] for p,_ in old), ''.join(b[p] for p,_ in new)):
            style.append(Finding(_ranges(old,i,j,old[i][0] if i<len(old) else x),
                                 _ranges(new,k,l,new[k][0] if k<len(new) else u),'空白'))

    def pair(i, k, equivalent):
        nonlocal pa,pb
        x,y = aa[i]; u,v = bb[k]
        gap(x,u)
        if equivalent and a[x:y] != b[u:v]:
            if style and style[-1].reason == '字形写法' and style[-1].left[-1][1] == x and style[-1].right[-1][1] == u:
                prev = style.pop()
                x = prev.left[0][0]; u = prev.right[0][0]
            style.append(Finding(((x,y),),((u,v),),'字形写法'))
        pa,pb = y,v

    i = k = 0
    for x,y,u,v in compare(ak,bk):
        for delta in range(x-i):
            pair(i+delta,k+delta,True)
        body.append(Finding(_ranges(aa,x,y,aa[x][0] if x<len(aa) else len(a)),
                            _ranges(bb,u,v,bb[u][0] if u<len(bb) else len(b)),'正文'))
        for delta in range(min(y-x,v-u)):
            pair(x+delta,u+delta,False)
        i,k = y,v
    for delta in range(len(ak)-i):
        pair(i+delta,k+delta,True)
    gap(len(a),len(b))
    def unmarked(s, side):
        mask = bytearray(len(s))
        for group in (body,style):
            for finding in group:
                for x,y in finding[side]:
                    mask[x:y] = b'\1' * (y-x)
        return ''.join(c for c,marked in zip(s,mask) if not marked)
    if unmarked(a,0) != unmarked(b,1):
        raise RuntimeError('分类后的差异未通过原文复核。')
    return {'正文': body, '格式': style}

import queue
import json
import re
import threading
import unicodedata
from bisect import bisect_left
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from article_diff import classify


def clean_pdf_breaks(text):
    """Merge likely wrapped prose, preserving every non-whitespace character."""
    count = 0
    def join(m):
        nonlocal count
        before = text[:m.start()].rsplit('\n', 1)[-1].rstrip()
        after = text[m.end():].split('\n', 1)[0]
        left = before.rstrip('”’」』）)]')
        # Empty lines, paragraph indentation, list items and complete sentences
        # remain boundaries. Hyphenation is ambiguous, so leave it untouched.
        if (not before or not after.strip() or not left or left[-1] in '。！？!?；;：:.…-‐‑'
                or after.startswith(('　','  ','\t'))
                or re.match(r'(?:[•●▪◆■]|[-*] |[（(]?[0-9一二三四五六七八九十]+[）)、.．])', after)):
            return m.group()
        count += 1
        # Chinese runs join directly; Latin words retain a word boundary.
        a, b = before[-1], after[0]
        latin = lambda c: c.isascii() and c.isalnum()
        return ' ' if latin(a) and latin(b) else ''
    result = re.sub(r'[^\S\r\n]*\r?\n(?![ \t　]*\r?\n)', join, text)
    return result, count


class Positions:
    def __init__(self, text, wide_tk):
        self.lines = [i for i, c in enumerate(text) if c == '\n']
        self.wide = [i for i, c in enumerate(text) if ord(c) > 0xffff] if wide_tk else []

    def at(self, offset):
        line = bisect_left(self.lines, offset)
        start = self.lines[line-1]+1 if line else 0
        col = offset-start
        units = col + bisect_left(self.wide, offset)-bisect_left(self.wide, start)
        return f'{line+1}.{units}', f'第 {line+1} 行 · 第 {col+1} 列'


NAMES = {' ': '空格', '　': '全角空格', '\t': '制表符', '\n': '换行', '\r': '回车',
         '\xa0': '不换行空格', '\u200b': '零宽空格', '\ufeff': 'BOM'}


def excerpt(s):
    if not s:
        return '（此处无字符）'
    def visible(c):
        if c in NAMES:
            return '⟦' + NAMES[c] + '⟧'
        n = ord(c)
        if not c.isprintable() or unicodedata.category(c).startswith('M') or 0x115f <= n <= 0x1160:
            return f'⟦U+{n:04X}⟧'
        return c
    preview = ''.join(map(visible, s[:32]))
    if len(s) > 32:
        preview += f'…（共 {len(s)} 字符）'
    elif len(s) <= 4:
        preview += '   ' + ' '.join(f'U+{ord(c):04X}' for c in s)
    return preview


def modification_list(old, final, groups):
    """Export all findings, never just the category currently visible in the UI."""
    q = lambda value: json.dumps(value, ensure_ascii=False)
    lines = [
        '# 文章修改清单：左栏旧文 → 右栏定稿',
        f'正文 {len(groups["正文"])} 处；格式 {len(groups["格式"])} 处。',
        '定稿以本次对比时右栏文本为准（若已清理 PDF 换行，则为清理后的文本）。',
        '',
        '## 给修改逐字稿的 AI',
        '按下列清单寻找逐字稿里对应的原文引用，包括朗读、讲解引用和回顾中的重复引用。',
        '只在对应引用中按旧文→定稿修改；不要全局替换标点，不要重写老师的解释、转述或其他内容。',
        '上下文只用于定位，不是整段替换指令；有多个不连续差异片段时，未列出的中间文字保持不变。',
        '全半角标点等字形格式按定稿核对；空白、换行单列供参考，不把文章的排版强套到逐字稿。',
        '无法确定对应位置的项目单列待确认。完成后列出已改位置、未找到项和待确认项。',
        '下方引号内使用 JSON 文本表示法：\\n 是换行，\\r 是回车，\\t 是制表符，空字符串表示无字符；不是要写入的字面转义符。',
        '范围按 Unicode 字符计数，从 1 开始；插入点另行标明。',
    ]
    positions = [Positions(s,False) for s in (old,final)]
    number = 0
    for key in ('正文','格式'):
        lines += ['',f'## {key}修改（{len(groups[key])} 处）']
        if not groups[key]:
            lines.append('无。')
        for f in groups[key]:
            number += 1
            lines += ['',f'### {number}. {f.kind} · {f.reason}']
            for title,s,ranges,pos in zip(('修改前（左栏旧文）','修改后（右栏定稿）'),
                                          (old,final),(f.left,f.right),positions):
                lines.append(title+'：')
                for x,y in ranges:
                    where = f'第 {x+1}–{y} 字符' if x!=y else f'第 {x+1} 字符前的插入点（可为文末）'
                    part=s[x:y]
                    lines.append(f'- {where}，{pos.at(x)[1]}：{q(part)}')
                    if 0<len(part)<=4:
                        lines.append('  码位：'+' '.join(f'U+{ord(c):04X}' for c in part))
                x,y=ranges[0][0],ranges[-1][1]
                lines.append('  前文：'+q(s[max(0,x-50):x]))
                lines.append('  对应片段：'+q(s[x:y]))
                lines.append('  后文：'+q(s[y:y+50]))
    return '\n'.join(lines)+'\n'


class ArticleCompare:
    def __init__(self, parent):
        self.window = w = tk.Toplevel(parent)
        w.title('文章对比'); w.geometry('880x550'); w.minsize(620, 400)
        self.version = 0
        self.running = False
        self.changes = []
        self.groups = None
        self.category = tk.StringVar(w, '正文')
        self.index = 0
        self.wide_tk = int(w.tk.call('string', 'length', '😀')) == 2
        frame = ttk.Frame(w, padding=14)
        frame.pack(fill='both', expand=True)
        frame.columnconfigure((0, 1), weight=1, uniform='panes')
        frame.rowconfigure(2, weight=1)
        bar = ttk.Frame(frame); bar.grid(row=0, columnspan=2, sticky='ew', pady=(0, 12))
        self.go = ttk.Button(bar, text='开始对比', command=self.run)
        self.go.pack(side='right')
        ttk.Label(bar, text='逐字对比', font=('Microsoft YaHei UI', 14, 'bold')).pack(side='left')
        ttk.Label(bar, text='空白、换行和全半角单列为格式差异。').pack(side='left', padx=12)
        self.editors = []
        self.details = []
        for side, title, color, active in [(0, '旧文', '#fbe5df', '#f4b2a1'), (1, '定稿', '#dcf1e7', '#9bd9bb')]:
            pad = (0, 6) if side == 0 else (6, 0)
            head = ttk.Frame(frame); head.grid(row=1, column=side, sticky='ew', padx=pad, pady=(0,4))
            ttk.Label(head, text=title, font=('Microsoft YaHei UI', 11, 'bold')).pack(side='left')
            ttk.Button(head, text='读入 TXT', command=lambda i=side: self.load(i)).pack(side='right')
            if side == 1:
                self.clean_button = ttk.Button(head, text='清理 PDF 换行', command=self.clean_right)
                self.clean_button.pack(side='right', padx=4)
            e = ScrolledText(frame, wrap='char', undo=True, font=('Microsoft YaHei UI', 11),
                             width=1, height=5, padx=8, pady=6)
            e.grid(row=2, column=side, sticky='nsew', padx=pad)
            e.tag_configure('change', background=color)
            e.tag_configure('format', background='#dbe9fb')
            e.tag_configure('active', background=active, underline=True)
            self.editors.append(e)
            e.bind('<<Modified>>', self.edited)
            v = tk.StringVar(w)
            label = ttk.Label(frame, textvariable=v, anchor='nw', justify='left', wraplength=270)
            label.grid(row=5, column=side, sticky='new', padx=pad)
            label.bind('<Configure>', lambda ev: ev.widget.configure(wraplength=max(100,ev.width-4)))
            self.details.append(v)
        categories = ttk.Frame(frame); categories.grid(row=3, columnspan=2, sticky='ew', pady=(10,0))
        self.copy_button = ttk.Button(categories,text='复制修改清单',state='disabled',command=self.copy_list)
        self.copy_button.pack(side='right')
        self.filters = {}
        for key in ('正文','格式'):
            btn = ttk.Radiobutton(categories, text=key, value=key, variable=self.category,
                                  state='disabled', command=self.select_group)
            btn.pack(side='left', padx=(0,16))
            self.filters[key] = btn
        nav = ttk.Frame(frame); nav.grid(row=4, columnspan=2, sticky='ew', pady=(4, 6))
        self.status = tk.StringVar(w, '分别粘贴两篇文章，或读入 UTF-8 文本。')
        ttk.Label(nav, textvariable=self.status).pack(side='left')
        self.next = ttk.Button(nav, text='下一处', state='disabled', command=lambda: self.show(self.index+1))
        self.prev = ttk.Button(nav, text='上一处', state='disabled', command=lambda: self.show(self.index-1))
        self.next.pack(side='right'); self.prev.pack(side='right', padx=4)
        self.editors[0].focus_set()

    def copy_list(self):
        if self.groups is None or self.running:
            return
        if tuple(e.get('1.0','end-1c') for e in self.editors) != self.texts:
            self.copy_button.configure(state='disabled')
            self.status.set('文本已更改，请重新对比后复制清单。')
            return
        report = modification_list(*self.texts,self.groups)
        try:
            self.window.clipboard_clear()
            self.window.clipboard_append(report)
        except tk.TclError:
            self.status.set('剪贴板暂时不可用，请重试。')
            return
        self.status.set(f'已复制全部清单：正文 {len(self.groups["正文"])} 处，格式 {len(self.groups["格式"])} 处（旧文 → 定稿）。')

    def clean_right(self):
        e = self.editors[1]
        old = e.get('1.0','end-1c')
        new, count = clean_pdf_breaks(old)
        if not count:
            self.status.set('未发现可合并的句中断行；空行和句末换行已保留。')
            return
        # A single undo operation restores the entire original paste.
        auto = e.cget('autoseparators')
        e.configure(autoseparators=False)
        try:
            e.edit_separator()
            e.delete('1.0','end'); e.insert('1.0',new)
            e.edit_separator()
        finally:
            e.configure(autoseparators=auto)
        self.edited(type('Event', (), {'widget':e})())
        self.status.set(f'右栏已合并 {count} 处断行；Ctrl+Z 可撤销，请重新对比。')
        e.focus_set()

    def load(self, side):
        name = filedialog.askopenfilename(parent=self.window, title='读入 UTF-8 文本',
                                          filetypes=[('UTF-8 文本', '*.txt'), ('所有文件', '*.*')])
        if not name:
            return
        try:
            # Preserve BOM, CRLF and trailing whitespace. Do not guess an encoding.
            s = Path(name).read_bytes().decode('utf-8')
        except UnicodeDecodeError:
            messagebox.showerror('无法读入', '请将文件另存为 UTF-8 文本，或直接粘贴正文。', parent=self.window)
            return
        except OSError as exc:
            messagebox.showerror('无法读入', str(exc), parent=self.window)
            return
        e = self.editors[side]
        old = e.get('1.0', 'end-1c')
        e.edit_separator(); e.delete('1.0', 'end'); e.insert('1.0', s); e.edit_separator()
        if e.get('1.0', 'end-1c') != s:
            e.delete('1.0', 'end'); e.insert('1.0', old)
            messagebox.showerror('无法读入', '文件含输入框不能完整保留的字符，已保留原内容。', parent=self.window)

    def edited(self, ev):
        if not ev.widget.edit_modified():
            return
        ev.widget.edit_modified(False)
        self.version += 1
        self.changes = []
        self.groups = None
        self.copy_button.configure(state='disabled')
        for key, btn in self.filters.items():
            btn.configure(text=key,state='disabled')
        for e, v in zip(self.editors, self.details):
            e.tag_remove('change', '1.0', 'end'); e.tag_remove('active', '1.0', 'end')
            e.tag_remove('format','1.0','end')
            v.set('')
        for btn in (self.prev, self.next):
            btn.configure(state='disabled')
        self.status.set('文本已更改，请开始对比。')

    def run(self):
        if self.running:
            return
        texts = tuple(e.get('1.0','end-1c') for e in self.editors)
        if not any(texts):
            self.status.set('请先输入文章。')
            return
        version = self.version
        self.running = True
        self.copy_button.configure(state='disabled')
        self.go.configure(state='disabled')
        self.status.set('正在逐字对比…')
        result = queue.Queue()
        def work():
            try:
                result.put((classify(*texts), [Positions(s, self.wide_tk) for s in texts]))
            except Exception as exc:
                result.put(str(exc) or type(exc).__name__)
        def finish():
            try:
                reply = result.get_nowait()
            except queue.Empty:
                self.window.after(40, finish)
                return
            self.running = False
            self.go.configure(state='normal')
            if version != self.version:
                return
            if isinstance(reply, str):
                self.status.set('未完成对比：' + reply)
                return
            self.groups, self.positions = reply
            self.texts = texts
            self.copy_button.configure(state='normal')
            for key, btn in self.filters.items():
                btn.configure(text=f'{key}  {len(self.groups[key])} 处',state='normal')
            self.category.set('格式' if self.groups['格式'] and not self.groups['正文'] else '正文')
            self.select_group()
        threading.Thread(target=work, daemon=True).start()
        self.window.after(20, finish)

    def select_group(self):
        if self.groups is None:
            return
        key = self.category.get()
        self.changes = self.groups[key]
        for e, v in zip(self.editors, self.details):
            for tag in ('change','format','active'):
                e.tag_remove(tag,'1.0','end')
            v.set('')
        for c in self.changes:
            for e,pos,ranges in zip(self.editors,self.positions,(c.left,c.right)):
                for x,y in ranges:
                    if x!=y:
                        e.tag_add('change' if key=='正文' else 'format',pos.at(x)[0],pos.at(y)[0])
        if self.changes:
            self.show(0)
        else:
            for btn in (self.prev,self.next):
                btn.configure(state='disabled')
            self.status.set(f'没有{key}差异。' if any(self.groups.values()) else
                            f'两篇文章完全一致，共 {len(self.texts[0])} 个字符。')

    def show(self, index):
        if not 0 <= index < len(self.changes):
            return
        c = self.changes[index]
        self.index = index
        key = self.category.get()
        label = '正文' if key == '正文' else f'格式（{c.reason}）'
        self.status.set(f'{label}  {index+1} / {len(self.changes)}  ·  {c.kind}')
        self.prev.configure(state='normal' if index else 'disabled')
        self.next.configure(state='normal' if index+1 < len(self.changes) else 'disabled')
        for title, e, pos, text, v, ranges in zip(('旧文','定稿'), self.editors, self.positions,
                                                  self.texts, self.details, (c.left,c.right)):
            start, loc = pos.at(ranges[0][0])
            e.tag_remove('active', '1.0', 'end')
            for x,y in ranges:
                if x != y:
                    e.tag_add('active', pos.at(x)[0], pos.at(y)[0])
            e.mark_set('insert', start); e.see(start)
            v.set(f'{title}  ·  {loc}\n{excerpt("".join(text[x:y] for x,y in ranges))}')

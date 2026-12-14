"""Offline pinyin for a selected range of PowerPoint text."""
import unicodedata
from itertools import groupby
import tkinter as tk
from tkinter import font, messagebox, ttk

FONT = '澳声通拼音文楷Regular'
FONT_ALIASES = (FONT, 'ToneOZ-Pinyin-WenKai-Regular')
FONT_LABEL = '澳声通拼音文楷 Regular'


def convert(text):
    from pypinyin import Style, lazy_pinyin

    def han(c):
        return c == '〇' or unicodedata.name(c, '').startswith(
            ('CJK UNIFIED IDEOGRAPH-', 'CJK COMPATIBILITY IDEOGRAPH-'))

    def unknown(text):
        raise ValueError(f'离线字典未收录「{text}」的读音。')

    # Group adjacent Han characters so the phrase dictionary can resolve readings.
    parts = []
    for is_han, group in groupby(text, han):
        part = ''.join(group)
        if is_han:
            part = '(' + ' '.join(lazy_pinyin(part, style=Style.TONE, errors=unknown)) + ')'
        parts.append(part)
    return ''.join(parts)


def selection():
    import core
    app,deck=core.connect()
    picked=app.ActiveWindow.Selection
    if picked.Type!=3 or picked.ShapeRange.Count!=1 or picked.TextRange.Length!=0:
        raise ValueError('请先在 PPT 文本框内单击要插入的位置，让光标闪烁，不用选中文字。')
    target=picked.TextRange
    return deck,target,(deck.FullName,app.ActiveWindow.View.Slide.SlideID,picked.ShapeRange.Item(1).Id,target.Start)


def insert(target,result,family):
    added=target.InsertAfter(result)
    added.Font.Name=family
    added.Font.NameAscii=family
    added.Font.Size=18
    added.Font.Bold=0
    added.Font.Italic=0


def open_panel(owner):
    try:
        _,_,ident=selection()
        installed={n.casefold():n for n in font.families(owner.root)}
        family=next((installed[n.casefold()] for n in FONT_ALIASES if n.casefold() in installed),None)
        if not family:raise ValueError(f'本机未找到「{FONT_LABEL}」。')
    except Exception as exc:
        messagebox.showwarning('文字转拼音',str(exc),parent=owner.root);return
    win=tk.Toplevel(owner.root);win.title('文字转拼音');win.transient(owner.root)
    frame=ttk.Frame(win,padding=16);frame.pack(fill='both',expand=True)
    ttk.Label(frame,text='要注音的汉字').pack(anchor='w')
    word=tk.StringVar();entry=ttk.Entry(frame,textvariable=word,width=40);entry.pack(fill='x',pady=(3,10))
    ttk.Label(frame,text='拼音预览 · 可修改多音字读音').pack(anchor='w')
    val=tk.StringVar()
    preview=ttk.Entry(frame,textvariable=val,font=(family,18));preview.pack(fill='x',pady=(3,6))
    ttk.Label(frame,text=f'{FONT_LABEL} · 18 磅').pack(anchor='w')
    def changed(*_):
        try:r=convert(word.get())
        except ValueError:r=''
        val.set(r if r!=word.get() else '')
    word.trace_add('write',changed)
    def apply():
        import core
        if not word.get().strip() or not val.get().strip():return
        try:
            deck,target,current=selection()
            if current!=ident:raise ValueError('插入位置已改变，请在新位置重新打开注音窗口。')
            if owner.busy or deck.ReadOnly or deck.Final:raise ValueError('请在可编辑的课件中、校对任务结束后插入。')
            insert(target,val.get().strip(),family)
        except Exception as exc:
            messagebox.showerror('未能插入拼音',str(exc),parent=win);return
        owner.status.set('已在光标处插入 18 磅拼音。');win.destroy()
    btn=ttk.Button(frame,text='在光标处插入',command=apply,state='disabled');btn.pack(anchor='e',pady=(12,0))
    val.trace_add('write',lambda *_:btn.configure(state='normal' if val.get().strip() and word.get().strip() else 'disabled'))
    win.bind('<Return>',lambda _:apply());win.bind('<Escape>',lambda _:win.destroy());entry.focus_set()

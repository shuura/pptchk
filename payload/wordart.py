"""Apply the five actual text-effect styles from the user's template."""
from pathlib import Path
import tkinter as tk
from tkinter import ttk
import queue
import core
from palette import Palette

from resources import TEMPLATE
STYLES=[(13,'蓝色立体 · 喜爱'),(14,'橙色立体 · 赞美'),(15,'橙色渐变 · 山环水绕'),(16,'绿色渐变 · 沃野千里'),(17,'黄色立体 · 喜爱')]

def collect(p,page):
    out=[]
    for key,s,cell in core.walk(p.Slides(page).Shapes):
        if cell or not s.HasTextFrame or not s.TextFrame.HasText or s.Tags.Item('PPTCHECK')=='KEEP':continue
        text=s.TextFrame.TextRange.Text
        f=s.TextFrame2.TextRange.GetCharacters(1,1).Font
        styled=bool(f.Glow.Radius>0 or f.Line.Visible==-1 or f.Fill.Type==3)
        out.append({'key':key,'name':s.Name,'text':text,'styled':styled,'geometry':[s.Left,s.Top,s.Width,s.Height]})
    return out

def apply_style(source,target):
    text=target.TextFrame2.TextRange.Text
    geometry=[target.Left,target.Top,target.Width,target.Height,target.Rotation]
    tf=target.TextFrame2
    margins=[tf.MarginLeft,tf.MarginRight,tf.MarginTop,tf.MarginBottom]
    wrap=tf.WordWrap;anchor=tf.VerticalAnchor
    runs=[];start=1
    for i in range(1,tf.TextRange.GetRuns().Count+1):
        run=tf.TextRange.GetRuns(i);runs.append((start,len(run.Text),float(run.Font.Size)));start+=len(run.Text)
    source.PickUp();target.Apply()
    tf=target.TextFrame2;tf.AutoSize=0;tf.WordWrap=wrap;tf.VerticalAnchor=anchor
    tf.MarginLeft,tf.MarginRight,tf.MarginTop,tf.MarginBottom=margins
    for start,length,size in runs:
        if length:tf.TextRange.GetCharacters(start,length).Font.Size=size
    target.Left,target.Top,target.Width,target.Height,target.Rotation=geometry
    if tf.TextRange.Text!=text:raise RuntimeError('样式复制改变了文字，已停止应用。')

def apply(p,app,slide_id,targets,style):
    if style not in {i for i,_ in STYLES}:raise ValueError('不支持的花字样式。')
    slide=p.Slides.FindBySlideID(slide_id)
    shapes=[]
    for item in targets:
        s=core.get_shape(p,slide.SlideIndex,item['key'])
        if s.Tags.Item('PPTCHECK')=='KEEP' or s.TextFrame.TextRange.Text!=item['text']:raise RuntimeError('文字已改变或被保护，请刷新当前页。')
        if any(abs(a-b)>.5 for a,b in zip(item['geometry'],[s.Left,s.Top,s.Width,s.Height])):raise RuntimeError('文字框位置已改变，请刷新当前页。')
        shapes.append(s)
    if not shapes:return
    template=None;owned=False;trials=[]
    try:
        for existing in app.Presentations:
            if str(existing.FullName).casefold()==str(TEMPLATE).casefold():template=existing;break
        if template is None:template=app.Presentations.Open(str(TEMPLATE),True,False,False);owned=True
        source=next(s for s in template.Slides(1).Shapes if s.Id==style)
        # Test on duplicate shapes; the real objects keep their IDs and animations.
        for s in shapes:
            trial=s.Duplicate().Item(1);trials.append(trial);apply_style(source,trial)
            tf=trial.TextFrame2
            if tf.TextRange.BoundHeight>trial.Height-tf.MarginTop-tf.MarginBottom+2 or tf.TextRange.BoundWidth>trial.Width-tf.MarginLeft-tf.MarginRight+2:
                raise RuntimeError('新字体在原文字框里放不下，请扩大文字框后重试。原对象未改。')
        for trial in trials:trial.Delete()
        trials=[]
        for s in shapes:apply_style(source,s)
    finally:
        for trial in trials:trial.Delete()
        if owned and template is not None:template.Close()

class WordArtPanel(Palette):
    def __init__(self,host):
        self.task_label='处理花字样式…'
        self.host=host;self.q=queue.Queue();self.targets=[];self.busy=False
        self.window=tk.Toplevel(host.root);self.window.title('整页花字 · 模板固定样式');self.window.geometry('550x430');self.window.attributes('-topmost',True)
        ttk.Label(self.window,text='读取当前页文字，勾选要换样式的对象。保留文字、原字号和位置。',wraplength=520).pack(padx=10,pady=8)
        ttk.Button(self.window,text='刷新当前页',command=self.read).pack()
        frame=ttk.Frame(self.window);frame.pack(fill='both',expand=True,padx=10,pady=8)
        self.tree=ttk.Treeview(frame,columns=('checked','text','style'),show='headings',height=6)
        for name,title,width in [('checked','选用',45),('text','页面文字',350),('style','当前',90)]:
            self.tree.heading(name,text=title);self.tree.column(name,width=width,stretch=name=='text')
        self.tree.pack(side='left',fill='both',expand=True)
        scroll=ttk.Scrollbar(frame,command=self.tree.yview);scroll.pack(side='right',fill='y');self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind('<ButtonRelease-1>',self.toggle)
        row=ttk.Frame(self.window);row.pack(fill='x',padx=10)
        for n,(style,title) in enumerate(STYLES):ttk.Button(row,text=title,command=lambda i=style:self.paint(i)).grid(row=n//2,column=n%2,sticky='ew',padx=4,pady=3)
        row.columnconfigure(0,weight=1);row.columnconfigure(1,weight=1)
        self.status=tk.StringVar(value='请勾选目标文字，再点样式。')
        ttk.Label(self.window,textvariable=self.status,wraplength=520).pack(padx=10,pady=8)
        self.window.after(100,self.poll)
        self.window.protocol('WM_DELETE_WINDOW',lambda:self.window.destroy() if not self.busy else self.status.set('请等当前操作完成后关闭。'))
        self.read()

    def read(self):
        def work():
            app,p=core.connect();slide=app.ActiveWindow.View.Slide
            return ('read',p.FullName,slide.SlideID,collect(p,slide.SlideIndex))
        self.run(work)

    def paint(self,style):
        chosen=[self.targets[int(k)] for k in self.tree.get_children() if self.tree.set(k,'checked')]
        if not chosen:self.status.set('请先勾选要换样式的文字。');return
        def work():
            app,p=core.connect()
            if p.FullName!=self.deck or app.ActiveWindow.View.Slide.SlideID!=self.slide_id:raise RuntimeError('已换课件或页面，请刷新当前页。')
            apply(p,app,self.slide_id,chosen,style)
            return ('paint',len(chosen),dict(STYLES)[style])
        self.run(work)

    def poll(self):
        try:
            kind,result=self.q.get_nowait();self.busy=False;self.host.busy=False;self.host.end_progress(kind=='ok')
            if kind=='error':self.status.set('未完成：'+result)
            elif result[0]=='read':
                _,self.deck,self.slide_id,self.targets=result;self.tree.delete(*self.tree.get_children())
                for i,t in enumerate(self.targets):self.tree.insert('','end',iid=str(i),values=('',t['text'].replace('\r',' / '),'花字/特效' if t['styled'] else '普通文字'))
                self.status.set(f'读到 {len(self.targets)} 个文字对象；勾选后点固定样式。')
            else:self.status.set(f'已将 {result[1]} 个对象切换为“{result[2]}”。')
            self.host.status.set(self.status.get())
        except queue.Empty:pass
        self.window.after(100,self.poll)

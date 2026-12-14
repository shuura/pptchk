"""Recolor backing shapes through their foreground text boxes."""
import tkinter as tk
from tkinter import ttk
import threading,queue,time,json
import pythoncom
import core,highlights,template_bars

COLORS=[('橙','F4B439'),('绿','2CC428'),('蓝','48A5F4'),('红','F05F5F')]

def is_bar(s):
    if template_bars.is_brush(s):return True
    return (s.Type==1 and s.AutoShapeType in (1,2,5) and s.Fill.Visible==-1
            and s.Fill.Type==1 and s.Width>=s.Height*.7
            and not (s.HasTextFrame and s.TextFrame.HasText)
            and s.Tags.Item('PPTCHECK')!='KEEP')

def collect_page(p,page):
    objects=list(template_bars.atoms(p.Slides(page).Shapes));targets=[]
    texts=[(k,s) for k,s,_ in objects if s.HasTextFrame and s.TextFrame.HasText]
    for key,bar,_ in objects:
        if not is_bar(bar) or not 3<=bar.Height<=p.PageSetup.SlideHeight*.12:continue
        quotes=[]
        for textkey,s in texts:
            if textkey.rpartition('/')[0]==key.rpartition('/')[0] and s.ZOrderPosition<bar.ZOrderPosition:continue
            tr=s.TextFrame.TextRange
            if not (tr.BoundLeft<bar.Left+bar.Width and tr.BoundLeft+tr.BoundWidth>bar.Left and tr.BoundTop<bar.Top+bar.Height and tr.BoundTop+tr.BoundHeight>bar.Top):continue
            chars=[tr.Characters(i,1) for i,c in enumerate(tr.Text,1) if not c.isspace()]
            hit=[c.Text for c in chars if c.BoundHeight*.18<=bar.Height<=c.BoundHeight*1.2 and bar.Left<=c.BoundLeft+c.BoundWidth/2<=bar.Left+bar.Width and bar.Top<=c.BoundTop+c.BoundHeight*.65<=bar.Top+bar.Height]
            if hit:quotes.append(''.join(hit))
        # Include unmatched thin shapes too, so already displaced bars can be recolored.
        targets.append(record(key,bar,' / '.join(quotes) if quotes else '未对上文字 · '+bar.Name))
    return targets

def brush_records(p,page,targets):
    out=[];groups={}
    for record in targets:
        s=core.get_shape(p,page,record['key'])
        raw=s.Tags.Item('PPTCHECK_ANCHOR')
        try:a=json.loads(raw) if raw else {}
        except ValueError:a={}
        group=None
        if a.get('version')==3:group=(a['family'],a['part'])
        elif '/' in record['key']:
            parent_key=record['key'].rsplit('/',1)[0]
            parent=core.get_shape(p,page,parent_key)
            if parent.Type==6 and parent.GroupItems.Count==2:
                children=list(parent.GroupItems)
                if all(is_bar(c) and c.AutoShapeType==1 and abs(c.Fill.Transparency-.75)<.01 for c in children) and children[0].Fill.ForeColor.RGB==children[1].Fill.ForeColor.RGB:
                    group=('native',parent_key)
        if group is not None:
            if group in groups:
                groups[group].setdefault('mates',[]).append(record);continue
            groups[group]=record
        out.append(record)
    return out

def collect(p,page,selected_ids):
    objects=list(template_bars.atoms(p.Slides(page).Shapes));byid={s.Id:k for k,s,_ in objects}
    targets=[];seen=set()
    selected_keys=[byid[i] for i in selected_ids if i in byid]
    for key,_,_ in objects:
        parts=key.split('/')
        for i,part in enumerate(parts[:-1]):
            if part.isdigit() and int(part) in selected_ids:selected_keys.append('/'.join(parts[:i+1]))
    # Include text in a selected group, but do not recolor group decorations directly.
    for key,s,_ in objects:
        if not any(key==k or key.startswith(k+'/') for k in selected_keys):continue
        if s.Tags.Item('PPTCHECK')=='KEEP':continue
        if s.HasTextFrame and s.TextFrame.HasText:
            tr=s.TextFrame.TextRange;chars=None
            for other,bar,_ in objects:
                if not is_bar(bar) or other.rpartition('/')[0]!=key.rpartition('/')[0] or bar.ZOrderPosition>=s.ZOrderPosition:continue
                if chars is None:chars=[tr.Characters(i,1) for i,c in enumerate(tr.Text,1) if not c.isspace()]
                hit=[ch for ch in chars if ch.BoundHeight*.18<=bar.Height<=ch.BoundHeight*1.1
                     and bar.Left<=ch.BoundLeft+ch.BoundWidth/2<=bar.Left+bar.Width
                     and bar.Top<=ch.BoundTop+ch.BoundHeight*.65<=bar.Top+bar.Height]
                if hit and other not in seen:
                    seen.add(other);targets.append(record(other,bar,''.join(ch.Text for ch in hit)))
        elif key in selected_keys and is_bar(s) and key not in seen:
            seen.add(key);targets.append(record(key,s,'直接选中的衬条'))
    return targets

def record(key,s,quote):
    rgb=template_bars.color_of(s)
    return {'key':key,'name':s.Name,'quote':quote,'color':'%02X%02X%02X'%core.rgb(rgb),
            'geometry':[float(s.Left),float(s.Top),float(s.Width),float(s.Height)]}

def recolor(p,slide_id,targets,color):
    if color not in {c for _,c in COLORS}:raise ValueError('请选择模板中的颜色。')
    slide=p.Slides.FindBySlideID(slide_id);changes=[]
    expanded=[]
    for target in targets:expanded.extend([target]+target.get('mates',[]))
    for target in expanded:
        s=core.get_shape(p,slide.SlideIndex,target['key'])
        if not is_bar(s) or s.Name!=target['name']:raise RuntimeError('衬条已改变，请刷新当前页。')
        if any(abs(a-b)>.5 for a,b in zip(target['geometry'],[s.Left,s.Top,s.Width,s.Height])):raise RuntimeError('衬条位置已改变，请刷新当前页。')
        for child in (list(s.GroupItems) if s.Type==6 and template_bars.is_brush(s) else [s]):
            changes.append((child,int(child.Fill.ForeColor.RGB)))
    if not changes:return
    rgb=int(color[0:2],16)+(int(color[2:4],16)<<8)+(int(color[4:6],16)<<16)
    try:
        for s,_ in changes:s.Fill.ForeColor.RGB=rgb
    except Exception:
        for s,old in changes:s.Fill.ForeColor.RGB=old
        raise

class Palette:
    def __init__(self,host):
        self.host=host;self.q=queue.Queue();self.targets=[];self.busy=False
        self.window=tk.Toplevel(host.root);self.window.title('整页衬条换色');self.window.geometry('480x340')
        self.window.attributes('-topmost',True)
        ttk.Label(self.window,text='直接读取当前页，无需选中对象。换页后点“刷新当前页”。',wraplength=440).pack(padx=10,pady=8)
        ttk.Button(self.window,text='刷新当前页',command=self.read).pack()
        frame=ttk.Frame(self.window);frame.pack(fill='both',expand=True,padx=10,pady=8)
        self.tree=ttk.Treeview(frame,columns=('checked','text','color'),show='headings',height=5)
        for name,title,width in [('checked','选用',45),('text','衬条覆盖文字',260),('color','当前色',70)]:
            self.tree.heading(name,text=title);self.tree.column(name,width=width,stretch=name=='text')
        self.tree.pack(side='left',fill='both',expand=True)
        scroll=ttk.Scrollbar(frame,command=self.tree.yview);scroll.pack(side='right',fill='y');self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind('<ButtonRelease-1>',self.toggle)
        row=ttk.Frame(self.window);row.pack()
        for name,color in COLORS:tk.Button(row,text=name,width=9,bg='#'+color,command=lambda c=color:self.paint(c)).pack(side='left',padx=5)
        self.status=tk.StringVar(value='默认勾选全部衬条；点列表可取消某条。保留原透明度。')
        ttk.Label(self.window,textvariable=self.status,wraplength=410).pack(padx=10,pady=8)
        self.window.after(100,self.poll)
        self.window.protocol('WM_DELETE_WINDOW',lambda: self.window.destroy() if not self.busy else self.status.set('请等当前操作完成后关闭。'))
        self.read()

    def toggle(self,event):
        if self.busy:return
        key=self.tree.identify_row(event.y)
        if key:self.tree.set(key,'checked','' if self.tree.set(key,'checked') else '✓')

    def run(self,fn):
        if self.host.busy or self.busy:return
        self.busy=True;self.host.busy=True;self.host.started=time.monotonic();self.host.phase=getattr(self,'task_label','处理衬条…')
        self.host.begin_progress();self.host.cancel_button.configure(state='disabled');self.status.set('处理中…')
        def work():
            pythoncom.CoInitialize()
            try:self.q.put(('ok',fn()))
            except Exception as e:self.q.put(('error',str(e)))
            finally:pythoncom.CoUninitialize()
        threading.Thread(target=work,daemon=True).start()

    def read(self):
        def work():
            app,p=core.connect()
            slide=app.ActiveWindow.View.Slide
            return ('read',p.FullName,slide.SlideID,collect_page(p,slide.SlideIndex))
        self.run(work)

    def paint(self,color):
        chosen=[self.targets[int(k)] for k in self.tree.get_children() if self.tree.set(k,'checked')]
        if not chosen:self.status.set('请先刷新当前页并勾选衬条。');return
        def work():
            app,p=core.connect()
            if p.FullName!=self.deck:raise RuntimeError('当前课件已切换，请刷新当前页。')
            if app.ActiveWindow.View.Slide.SlideID!=self.slide_id:raise RuntimeError('已换页，请先刷新当前页。')
            recolor(p,self.slide_id,chosen,color)
            return ('paint',len(chosen),color,[t['key'] for t in chosen])
        self.run(work)

    def poll(self):
        try:
            kind,result=self.q.get_nowait();self.busy=False;self.host.busy=False;self.host.end_progress(kind=='ok')
            if kind=='error':self.status.set('未完成：'+result)
            elif result[0]=='read':
                _,self.deck,self.slide_id,self.targets=result
                self.tree.delete(*self.tree.get_children())
                for i,t in enumerate(self.targets):self.tree.insert('','end',iid=str(i),values=('✓',t['quote'],'#'+t['color']))
                self.status.set(f'找到 {len(self.targets)} 条。点列表选择，再点颜色。' if self.targets else '当前页未找到独立的填色衬条。')
            else:
                _,count,color,keys=result
                for i,t in enumerate(self.targets):
                    if t['key'] in keys:t['color']=color;self.tree.set(str(i),'color','#'+color)
                self.status.set(f'已换色 {count} 条；位置和透明度保持。')
            self.host.status.set(self.status.get())
        except queue.Empty:pass
        self.window.after(100,self.poll)

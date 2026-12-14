"""Native editable components from the bundled PPT template."""
import json,threading,queue
from math import isfinite
from pathlib import Path
import tkinter as tk
from tkinter import simpledialog,ttk
import pythoncom
import core
from resources import TEMPLATE

ASSETS=Path(__file__).resolve().parent/'assets'/'board_library'
def catalog():return json.loads((ASSETS/'catalog.json').read_text('utf-8'))

def preserve_colors(source,target):
    """Resolve template theme colors before the destination theme can recolor them."""
    def color(a,b):
        if a.Type==2:
            value=a.RGB;b.RGB=value;b.Brightness=0
    def fill(a,b):
        if a.Visible!= -1:return
        if a.Type==3:
            for n in range(1,a.GradientStops.Count+1):color(a.GradientStops(n).Color,b.GradientStops(n).Color)
        elif a.Type in (1,2):
            color(a.ForeColor,b.ForeColor)
            if a.Type==2:color(a.BackColor,b.BackColor)
    if source.Type==6:
        for n in range(1,source.GroupItems.Count+1):
            child=source.GroupItems(n);preserve_colors(child,child if source is target else target.GroupItems(n))
        return
    fill(source.Fill,target.Fill)
    if source.Line.Visible==-1:color(source.Line.ForeColor,target.Line.ForeColor)
    if source.Shadow.Visible==-1:color(source.Shadow.ForeColor,target.Shadow.ForeColor)
    if source.HasTextFrame and source.TextFrame2.HasText:
        a=source.TextFrame2.TextRange;b=target.TextFrame2.TextRange
        for n in range(1,a.GetRuns().Count+1):
            run=a.GetRuns(n);dest=run if source is target else b.GetCharacters(run.Start-a.Start+1,run.Length)
            fill(run.Font.Fill,dest.Font.Fill)
            if run.Font.Line.Visible==-1:color(run.Font.Line.ForeColor,dest.Font.Line.ForeColor)


def _disable_autofit(shape):
    if shape.Type==6:  # msoGroup
        for child in shape.GroupItems:_disable_autofit(child)
    elif shape.HasTextFrame==-1 or shape.Type==15:  # msoTextEffect
        frame=shape.TextFrame2
        if frame.AutoSize in (1,2):frame.AutoSize=0


# Height is adjustable for full boards and the empty frame. Labels keep
# their original row heights. Pictures always keep their size and offset.
HEIGHT_ADJUSTABLE = {'item01','item02','item05','item07','item08','item09','item10','item37'}


def _parts(shape):
    if shape.Type == 6:
        for child in shape.GroupItems:
            yield from _parts(child)
    else:
        yield shape


def _resize_plan(shape, width, height):
    key = shape.Tags.Item('PPTCHECK_COMPONENT').lower()
    if not key or shape.Tags.Item('PPTCHECK_BRUSH') or key in {f'item{n}' for n in range(27,32)}:
        raise ValueError('请选择板库插入的板子或标签。花字可等比缩放，刷条可直接调宽。')
    dw, dh = width-shape.Width, height-shape.Height
    if not all(isfinite(value) and value >= 4 for value in (width,height)):
        raise ValueError('宽度和高度须为至少 4 磅的有限数值。')
    if key not in HEIGHT_ADJUSTABLE and abs(dh) > .05:
        raise ValueError('这个样式保留原有高度，只调整宽度。')
    plan = []
    for index, part in enumerate(_parts(shape), 1):
        if part.Type == 13:  # msoPicture
            continue
        old = (part.Left, part.Top, part.Width, part.Height)
        x,y,w,h = old
        if key == 'item01' and index == 2:
            y += dh/2
        elif key == 'item08' and index in (5,6):
            pass  # The heading badge keeps its size.
        elif key == 'item09' and index == 4:
            x += dw/2  # Keep the title centered.
        elif key == 'item09' and index in (2,3):
            w += dw
            h += dh/2
            if index == 2:
                y += dh/2
        elif key == 'item04' and index == 3:
            pass  # The task heading stays anchored on the left.
        elif key == 'item07' and index == 2:
            w += dw  # Single-line glossary text keeps its height and top margin.
        else:
            w += dw
            h += dh
        if min(w,h) < 4:
            raise ValueError('尺寸过小，板面或文字框放不下。')
        if old != (x,y,w,h):
            plan.append((part,old,(x,y,w,h)))
    return plan


def _set_bounds(part, bounds):
    left,top,width,height = bounds
    lock = part.LockAspectRatio
    try:
        part.LockAspectRatio = 0
        part.Width = width
        part.Height = height
        part.Left = left
        part.Top = top
    finally:
        part.LockAspectRatio = lock


def _text_overflow(shape):
    parts = list(_parts(shape))
    key = shape.Tags.Item('PPTCHECK_COMPONENT').lower()
    # The text box on the pinned board is taller than the green paper.
    paper_index = {'item07':0,'item10':1,'item36':1}.get(key)
    paper = parts[paper_index] if paper_index is not None and len(parts)>paper_index else None
    overflow = []
    for part in parts:
        if part.HasTextFrame != -1 or not part.TextFrame2.HasText:
            continue
        text = part.TextFrame2.TextRange
        right, bottom = part.Left+part.Width, part.Top+part.Height
        if paper is not None:
            right = min(right,paper.Left+paper.Width)
            bottom = min(bottom,paper.Top+paper.Height)
        overflow.append(max(0,text.BoundLeft+text.BoundWidth-right,text.BoundTop+text.BoundHeight-bottom))
    return overflow


def resize_component(app, shape, width, height):
    """Resize individual native parts while preserving the group and its IDs."""
    plan = _resize_plan(shape,width,height)
    if not plan:
        return
    before = _text_overflow(shape)
    app.StartNewUndoEntry()
    changed = []
    try:
        for part, old, bounds in plan:
            changed.append((part,old))
            _set_bounds(part,bounds)
        if any(new > max(old,2)+1 for old,new in zip(before,_text_overflow(shape))):
            raise ValueError('当前文字会超出板面。请调宽、调高，或先缩短文字。')
    except Exception:
        for part, old in reversed(changed):
            _set_bounds(part,old)
        raise


class _SizeDialog(simpledialog.Dialog):
    def __init__(self, parent, app, shape):
        self.app = app
        self.shape = shape
        self.width = tk.StringVar(parent, f'{shape.Width:.2f}')
        self.height = tk.StringVar(parent, f'{shape.Height:.2f}')
        self.feedback = tk.StringVar(parent)
        super().__init__(parent,title='调整组件尺寸')

    def body(self, master):
        ttk.Label(master,text='宽度（磅）').grid(row=0,column=0,sticky='w')
        width_entry = ttk.Entry(master,textvariable=self.width,width=12)
        width_entry.grid(row=0,column=1,padx=8,pady=4)
        ttk.Label(master,text='高度（磅）').grid(row=1,column=0,sticky='w')
        height_entry = ttk.Entry(master,textvariable=self.height,width=12)
        height_entry.grid(row=1,column=1,padx=8,pady=4)
        if self.shape.Tags.Item('PPTCHECK_COMPONENT').lower() not in HEIGHT_ADJUSTABLE:
            height_entry.configure(state='readonly')
        ttk.Label(master,textvariable=self.feedback,wraplength=265).grid(row=2,columnspan=2)
        return width_entry

    def validate(self):
        try:
            width,height = float(self.width.get()),float(self.height.get())
        except ValueError:
            self.feedback.set('请输入数字。')
            return False
        try:
            resize_component(self.app,self.shape,width,height)
        except (ValueError,pythoncom.com_error) as exc:
            self.feedback.set(str(exc))
            return False
        self.result = True
        return True


def copy_component(app,target,slide,item,select=True):
    if str(target.FullName).casefold()==str(TEMPLATE).casefold():raise RuntimeError('请切换到要编辑的课件，不能向素材模板本身插入。')
    created=[]
    # Work in a private untitled copy, even if the user has the template open.
    source=app.Presentations.Open(str(TEMPLATE),True,True,False)
    try:
        source_page=source.Slides.Item(int(item['page']))
        if source_page is None:raise RuntimeError('未能读取素材模板第 %s 页。'%item['page'])
        shapes=source_page.Shapes
        indices=[n for n in range(1,shapes.Count+1) if shapes(n).Id in item['ids']]
        if len(indices)!=len(item['ids']):raise RuntimeError('模板板库与素材版本不匹配，请更新助手。')
        app.StartNewUndoEntry()
        # Resolve colors in the native source theme on temporary copies.
        # Never map template character offsets onto a newly pasted shape.
        copies=shapes.Range(indices).Duplicate()
        try:
            for n,index in enumerate(indices,1):
                part=copies.Item(n);original=shapes.Item(index)
                part.Left=original.Left;part.Top=original.Top
                preserve_colors(part,part)
            copies.Copy()
            pasted=slide.Shapes.Paste();created=list(pasted)
        finally:copies.Delete()
        obj=pasted.Group() if pasted.Count>1 else pasted.Item(1)
        created=[obj]
        _disable_autofit(obj)
        # Preserve aspect ratio; only shrink components that exceed the target page.
        scale=min(1,target.PageSetup.SlideWidth*.90/obj.Width,target.PageSetup.SlideHeight*.90/max(obj.Height,1))
        obj.LockAspectRatio=-1
        if scale<1:obj.Width*=scale
        for part in _parts(obj):
            if part.Type==13:part.LockAspectRatio=-1
        obj.Left=(target.PageSetup.SlideWidth-obj.Width)/2
        obj.Top=(target.PageSetup.SlideHeight-obj.Height)/2
        if item['category']=='高亮条':obj.LockAspectRatio=0;obj.Tags.Add('PPTCHECK_BRUSH','5')
        if item['key']=='item37':obj.LockAspectRatio=0  # Native frame can be dragged by either axis.
        obj.Name='模板｜'+item['name'];obj.Tags.Add('PPTCHECK_COMPONENT',item['key'])
        if select:
            try:
                target.Windows(1).Activate()
                app.ActiveWindow.View.GotoSlide(slide.SlideIndex)
                obj.Select()
            except pythoncom.com_error:pass  # selection is optional after insertion
        return obj
    except Exception:
        for obj in reversed(created):obj.Delete()
        raise
    finally:
        source.Saved=True;source.Close()

class BoardLibrary:
    def __init__(self,host):
        self.host=host;self.busy=False;self.q=queue.Queue();self.images=[];self.hover_job=None;self.preview=None
        self.window=tk.Toplevel(host.root);self.window.title('模板板库');self.window.geometry('780x620');self.window.minsize(740,460)
        self.window.attributes('-topmost',True)
        header=ttk.Frame(self.window,padding=12);header.pack(fill='x')
        ttk.Label(header,text='模板板库',font=('Microsoft YaHei UI',16,'bold')).pack(anchor='w')
        ttk.Label(header,text='悬停看大图，点击插入当前页 · 全部保留可编辑对象',font=('Microsoft YaHei UI',10)).pack(anchor='w',pady=(4,0))
        ttk.Button(header,text='调整所选组件尺寸',command=self.resize_selected).pack(anchor='w',pady=(6,0))
        self.status=tk.StringVar(value='切换到目标 PPT 页后，点击需要的样式。')
        ttk.Label(self.window,textvariable=self.status,padding=10,wraplength=720).pack(side='bottom',fill='x')
        notebook=ttk.Notebook(self.window);notebook.pack(fill='both',expand=True,padx=12,pady=(0,8))
        items=catalog();self.buttons=[]
        for cat in dict.fromkeys(i['category'] for i in items):
            group=[i for i in items if i['category']==cat]
            tab=ttk.Frame(notebook);notebook.add(tab,text=f'{cat}  {len(group)}')
            canvas=tk.Canvas(tab,bg='#f4f5f7',highlightthickness=0)
            scroll=ttk.Scrollbar(tab,orient='vertical',command=canvas.yview)
            canvas.configure(yscrollcommand=scroll.set);scroll.pack(side='right',fill='y');canvas.pack(side='left',fill='both',expand=True)
            frame=ttk.Frame(canvas);canvas.create_window((0,0),window=frame,anchor='nw')
            frame.bind('<Configure>',lambda e,c=canvas:c.configure(scrollregion=c.bbox('all')))
            def wheel(e,c=canvas):c.yview_scroll(-int(e.delta/120),'units');return 'break'
            canvas.bind('<MouseWheel>',wheel)
            for n,item in enumerate(group):
                im=tk.PhotoImage(data=(ASSETS/(item['key']+'.png')).read_bytes());self.images.append(im)
                button=ttk.Button(frame,text=item['name'],image=im,compound='top',command=lambda i=item:self.insert(i))
                button.grid(row=n//3,column=n%3,padx=6,pady=6,sticky='nsew');button.bind('<MouseWheel>',wheel);self.buttons.append(button)
                button.bind('<Enter>',lambda e,i=item,b=button:self.schedule_preview(i,b))
                button.bind('<Leave>',lambda e:self.hide_preview())
        self.window.protocol('WM_DELETE_WINDOW',self.close)
        self.window.after(100,self.poll)
    def close(self):
        if self.busy:self.status.set('正在完成本次插入，请稍候再关闭。');return
        self.hide_preview();self.window.destroy()
    def resize_selected(self):
        if self.busy or self.host.busy:return
        self.hide_preview()
        try:
            app,_ = core.connect()
            selection = app.ActiveWindow.Selection
            if selection.Type != 2 or selection.ShapeRange.Count != 1:
                raise ValueError('请先在 PowerPoint 中选中一整个板库组件。')
            shape = selection.ShapeRange.Item(1)
            _resize_plan(shape,shape.Width,shape.Height)
            if _SizeDialog(self.window,app,shape).result:
                self.status.set('已调整所选组件尺寸。Ctrl+Z 撤销。')
        except Exception as exc:
            self.status.set(str(exc))
    def hide_preview(self):
        if self.hover_job:self.window.after_cancel(self.hover_job);self.hover_job=None
        if self.preview:self.preview.destroy();self.preview=None
    def schedule_preview(self,item,button):
        self.hide_preview()
        self.hover_job=self.window.after(300,lambda:self.show_preview(item,button))
    def show_preview(self,item,button):
        self.hover_job=None
        if self.busy:return
        self.preview=tk.Toplevel(self.window);self.preview.overrideredirect(True);self.preview.attributes('-topmost',True)
        self.preview_image=tk.PhotoImage(data=(ASSETS/(item['key']+'_large.png')).read_bytes())
        ttk.Label(self.preview,text=item['name'],padding=8,font=('Microsoft YaHei UI',12,'bold')).pack(fill='x')
        ttk.Label(self.preview,image=self.preview_image,padding=8).pack()
        self.preview.update_idletasks()
        w=self.preview.winfo_reqwidth();h=self.preview.winfo_reqheight()
        x=button.winfo_rootx()+button.winfo_width()+8
        if x+w>self.window.winfo_screenwidth():x=button.winfo_rootx()-w-8
        y=min(button.winfo_rooty(),self.window.winfo_screenheight()-h-12)
        self.preview.geometry(f'+{max(0,x)}+{max(0,y)}')
    def insert(self,item):
        self.hide_preview()
        if self.busy or self.host.busy:return
        try:
            app,p=core.connect();current=app.ActiveWindow.View.Slide;page=int(current.SlideID);slot=int(current.SlideIndex);deck=p.FullName
        except Exception as e:self.status.set('请先打开课件并切换到目标页面。'+str(e));return
        self.busy=True;self.host.busy=True
        for b in self.buttons:b.configure(state='disabled')
        self.status.set('正在插入：'+item['name']+'…')
        def work():
            pythoncom.CoInitialize()
            try:
                app=core.win32com.client.gencache.EnsureDispatch(core.win32com.client.GetActiveObject('PowerPoint.Application'))
                p=next((x for x in app.Presentations if x.FullName==deck),None)
                if p is None:raise RuntimeError('目标课件已关闭，请重新打开。')
                slides=p.Slides
                # Use the explicit Item method; never paste into an unverified page.
                slide=next((s for i in [slot] if 1<=i<=slides.Count for s in [slides.Item(i)] if s is not None and int(s.SlideID)==page),None)
                if slide is None:
                    for i in range(1,slides.Count+1):
                        candidate=slides.Item(i)
                        if candidate is not None and int(candidate.SlideID)==page:
                            slide=candidate;break
                if slide is None:raise RuntimeError('刚才选中的页面已不可用，请切回目标页再插入。')
                copy_component(app,p,slide,item)
                self.q.put((True,f'已插入「{item["name"]}」到第 {slide.SlideIndex} 页；可直接编辑，Ctrl+Z 撤销。'))
            except Exception as e:
                import traceback
                (core.PRIVATE/'板库插入日志.txt').write_text(item['name']+'\n'+traceback.format_exc(),'utf-8')
                self.q.put((False,'未能插入「'+item['name']+'」。详情已记入板库插入日志。'))
            finally:pythoncom.CoUninitialize()
        threading.Thread(target=work,daemon=True).start()
    def poll(self):
        try:
            ok,msg=self.q.get_nowait();self.busy=False;self.host.busy=False;self.status.set(msg);self.host.status.set(msg)
            for b in self.buttons:b.configure(state='normal')
        except queue.Empty:pass
        if self.window.winfo_exists():self.window.after(100,self.poll)


"""Side-by-side review and saving the verified OfficeCLI revision."""
from pathlib import Path
from tempfile import TemporaryDirectory
import queue
import shutil
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk
import pythoncom
import deck_polish


class PolishPanel:
    def __init__(self,parent,connect,name,instruction):
        self.window = tk.Toplevel(parent)
        self.connect, self.name = connect, name
        self.window.title('整稿美化副本')
        self.window.geometry('940x655')
        self.window.minsize(800,600)
        self.window.protocol('WM_DELETE_WINDOW',self.close)
        self.events = queue.Queue()
        self.cancelled = threading.Event()
        self.work = None
        self.busy = False
        self.result = None
        self.index = 0
        self.images = ()
        frame = ttk.Frame(self.window,padding=14)
        frame.pack(fill='both',expand=True)
        ttk.Label(frame,text='排版要求').pack(anchor='w')
        self.prompt = tk.Text(frame,height=3,wrap='word')
        self.prompt.insert('1.0',instruction or deck_polish.DEFAULT_REQUEST)
        self.prompt.pack(fill='x',pady=(4,8))
        ttk.Label(frame,text='试排会把逐页预览图和相关对象信息发给已配置的模型。最终可另存一份可编辑 PPTX。',
                  wraplength=850).pack(anchor='w')
        actions = ttk.Frame(frame)
        actions.pack(fill='x',pady=10)
        self.run_button = ttk.Button(actions,text='开始试排',command=self.start)
        self.run_button.pack(side='left')
        self.cancel_button = ttk.Button(actions,text='取消试排',command=self.cancel,state='disabled')
        self.cancel_button.pack(side='left',padx=6)
        self.save_button = ttk.Button(actions,text='保存可编辑副本',command=self.save,state='disabled')
        self.save_button.pack(side='right')
        self.status = tk.StringVar(value='试排完成后可逐页对照。')
        ttk.Label(frame,textvariable=self.status,wraplength=875).pack(fill='x',pady=(0,8))

        comparison = ttk.Frame(frame)
        comparison.pack(fill='both',expand=True)
        comparison.columnconfigure((0,1),weight=1)
        comparison.rowconfigure(1,weight=1)
        for col,label in enumerate(('原稿','修订副本')):
            ttk.Label(comparison,text=label).grid(row=0,column=col,pady=(0,4))
        self.previews = tuple(ttk.Label(comparison,anchor='center') for _ in range(2))
        for col,item in enumerate(self.previews):
            item.grid(row=1,column=col,sticky='nsew',padx=5)
        nav = ttk.Frame(frame)
        nav.pack(fill='x',pady=(5,4))
        self.previous = ttk.Button(nav,text='上一页',command=lambda:self.turn(-1),state='disabled')
        self.previous.pack(side='left')
        self.next = ttk.Button(nav,text='下一页',command=lambda:self.turn(1),state='disabled')
        self.next.pack(side='left',padx=6)
        self.page_label = tk.StringVar()
        ttk.Label(nav,textvariable=self.page_label).pack(side='left',padx=6)
        self.reason = tk.StringVar()
        ttk.Label(frame,textvariable=self.reason,wraplength=875).pack(fill='x')
        self.window.after(120,self.poll)

    def start(self):
        text = self.prompt.get('1.0','end-1c').strip()
        if not text:
            self.status.set('请先输入排版要求。')
            return
        if self.work:
            self.work.cleanup()
        self.work = TemporaryDirectory(prefix='ppt-layout-')
        self.result = None
        self.index = 0
        self.images = ()
        for label in self.previews:
            label.configure(image='')
        for button in (self.previous,self.next,self.save_button):
            button.configure(state='disabled')
        self.page_label.set('')
        self.reason.set('')
        self.status.set('正在准备试排…')
        self.busy = True
        self.cancelled.clear()
        self.run_button.configure(state='disabled')
        self.cancel_button.configure(state='normal')
        self.prompt.configure(state='disabled')

        def run():
            pythoncom.CoInitialize()
            try:
                app, deck = self.connect(self.name)
                result = deck_polish.run(app,deck,self.work.name,text,
                                         lambda message:self.events.put(('progress',message)),
                                         self.cancelled.is_set)
                self.events.put(('done',result))
            except InterruptedError:
                self.events.put(('cancelled',None))
            except Exception as error:
                self.events.put(('error',str(error)))
            finally:
                pythoncom.CoUninitialize()

        threading.Thread(target=run,daemon=True).start()

    def poll(self):
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind=='progress':
                    self.status.set(value)
                    continue
                self.busy = False
                self.run_button.configure(state='normal')
                self.cancel_button.configure(state='disabled')
                self.prompt.configure(state='normal')
                if kind=='done':
                    self.result = value
                    self.index = next((i for i,page in enumerate(value.pages) if page.changed),0)
                    changed = sum(page.changed for page in value.pages)
                    self.status.set(f'已检查 {len(value.pages)} 页，保留 {changed} 页改动。')
                    self.save_button.configure(state='normal' if value.output else 'disabled')
                    self.turn(0)
                elif kind=='cancelled':
                    self.status.set('已取消试排。')
                else:
                    self.status.set(value)
                    messagebox.showerror('试排未完成',value,parent=self.window)
        except queue.Empty:
            pass
        self.window.after(120,self.poll)

    def turn(self,direction):
        if not self.result or not self.result.pages:
            return
        count = len(self.result.pages)
        self.index = min(count-1,max(0,self.index+direction))
        page = self.result.pages[self.index]
        images = []
        for path,label in zip((page.before,page.after),self.previews):
            with Image.open(path) as source:
                image = source.convert('RGB')
                image.thumbnail((410,278),Image.Resampling.LANCZOS)
                rendered = ImageTk.PhotoImage(image,master=self.window)
                label.configure(image=rendered)
                images.append(rendered)
        self.images = tuple(images)
        self.page_label.set(f'第 {page.number} / {count} 页 · ' + ('已修改' if page.changed else '原样保留'))
        self.reason.set(page.reason)
        self.previous.configure(state='normal' if self.index else 'disabled')
        self.next.configure(state='normal' if self.index+1<count else 'disabled')

    def save(self):
        if not self.result or not self.result.output:
            return
        original = Path(self.name)
        selected = filedialog.asksaveasfilename(parent=self.window,title='保存可编辑副本',
                                                initialdir=str(original.parent) if original.is_absolute() else None,
                                                initialfile=original.stem+'-排版修订.pptx',
                                                defaultextension='.pptx',filetypes=[('PowerPoint 演示文稿','*.pptx')])
        if not selected:
            return
        target = Path(selected)
        if target.suffix.lower()!='.pptx' or (original.is_absolute() and original.resolve()==target.resolve()):
            messagebox.showerror('无法保存','请选择一个新的 .pptx 文件名。',parent=self.window)
            return
        try:
            with self.result.output.open('rb') as source, target.open('xb') as output:
                try:
                    shutil.copyfileobj(source,output)
                    output.flush()
                except OSError:
                    output.close()
                    target.unlink(missing_ok=True)
                    raise
        except FileExistsError:
            messagebox.showerror('无法保存','该文件名已存在，请选择新的名称。',parent=self.window)
            return
        except OSError as error:
            messagebox.showerror('无法保存',str(error),parent=self.window)
            return
        self.status.set('可编辑副本已保存。')
        messagebox.showinfo('已保存副本',str(target),parent=self.window)

    def cancel(self):
        self.cancelled.set()
        self.cancel_button.configure(state='disabled')
        self.status.set('正在等待当前步骤结束…')

    def close(self):
        if self.busy:
            self.cancel()
            return
        self.window.destroy()
        if self.work:
            self.work.cleanup()

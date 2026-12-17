import tkinter as tk
from tkinter import ttk,messagebox,filedialog
import threading,queue,json,traceback,time,copy
import pythoncom
from dataclasses import asdict
from pathlib import Path
import core

LABEL={'body':'正文缩进','indent':'释义留白','indent_final':'修复终检缩进','replace':'逐词释义','review':'人工检查','align':'左侧对齐','padding':'增加留白','highlight':'补句子衬条','punctuation':'中文标点'}

LABEL['lesson_marks']='篇名与引号'
LABEL['script_marks']='删除脚本标记'
LABEL['notes_script_marks']='删除备注脚本标记'
LABEL['loan_gloss']='通假字格式'
LABEL['summary_layout']='重排总结页'
LABEL['citation']='统一出处排版'
LABEL['placeholder_delete']='清理占位元素'
LABEL['ai_edit']='执行AI方案'
LABEL['highlight_repair']='按模板校准衬条'
COLORS={'body':'#e7f0fc','indent':'#e7f0fc','indent_final':'#e7f0fc','highlight':'#fff2cb','replace':'#eee5fa','summary_layout':'#eee5fa','citation':'#dff2ed','punctuation':'#fce7df','align':'#dff2ed','review':'#eeeeee'}

def resolve_pages(scope,start,end,total,current):
    if scope=='整份课件':return None
    if scope=='当前页':return [current]
    try:a=int(start);b=int(end)
    except (ValueError,TypeError):raise ValueError('起止页必须是整数。')
    if not 1<=a<=b<=total:raise ValueError(f'请输入 1–{total} 之间的页码，起始页不能大于结束页。')
    return list(range(a,b+1))

class App:
    def __init__(self):
        self.root=tk.Tk();self.root.title('PPT 校对助手');self.root.geometry('820x560');self.root.minsize(640,420)
        self.issues=[];self.deck=None;self.q=queue.Queue();self.busy=False;self.applying=False
        self.cancel_event=threading.Event();self.job=0;self.started=0;self.phase="";self.last_progress=0
        self.root.columnconfigure(0,weight=1);self.root.rowconfigure(4,weight=1)
        bar=ttk.Frame(self.root,padding=(8,6));bar.grid(row=0,column=0,sticky='ew')
        self.scope=tk.StringVar(value='当前页')
        ttk.Combobox(bar,textvariable=self.scope,values=['当前页','整份课件','指定页码'],state='readonly',width=8).pack(side='left',padx=(0,4))
        for title,fn in [('规则检查',self.rules),('AI 内容检查',self.ai),('终检缩进',lambda:self.start_scan('indent'))]:
            ttk.Button(bar,text=title,width=11 if title=='AI 内容检查' else 8,command=fn).pack(side='left',padx=2)
        more=ttk.Menubutton(bar,text='更多工具',width=9);more.pack(side='right')
        menu=tk.Menu(more,tearoff=False);more.configure(menu=menu)
        for title,fn in [('模型设置',self.config),('导出检查报告',self.report),('选中文本框：标为正文',lambda:self.tag('BODY')),('选中文本框：保持原样',lambda:self.tag('KEEP')),('清除标记',lambda:self.tag('')),('选中元素：左对齐',lambda:self.align_selection(0)),('选中元素：顶端对齐',lambda:self.align_selection(3)),('选中元素：垂直等距',lambda:self.align_selection(-1))]:menu.add_command(label=title,command=fn)
        menu.add_separator()
        opacity=tk.Menu(menu,tearoff=False)
        self.opacity=tk.IntVar(value=100)
        for percent in (100,90,80,70,60,50):
            opacity.add_radiobutton(label=f'{percent}% 不透明',variable=self.opacity,value=percent,command=self.set_opacity)
        menu.add_cascade(label='窗口透明度',menu=opacity)
        menu.add_command(label='正文检查范围',command=self.region_config)
        selection=ttk.Frame(self.root,padding=(8,0,8,4));selection.grid(row=1,column=0,sticky='ew')
        ttk.Button(selection,text='全选',width=6,command=self.select_all).pack(side='left')
        self.plan_button=ttk.Button(selection,text='应用选中',width=18,command=self.ai_repair,state='disabled');self.plan_button.pack(side='left',padx=3)
        ttk.Button(selection,text='取消选择',width=8,command=lambda:self.tree.selection_remove(self.tree.selection())).pack(side='left',padx=4)
        ttk.Button(selection,text='逐字稿核对',width=12,command=self.transcript_scan).pack(side='left',padx=4)
        ttk.Button(selection,text='文章对比',width=9,command=self.open_article_compare).pack(side='left',padx=2)
        ttk.Button(selection,text='导出 PNG 包',command=self.export_share).pack(side='right')
        rangebar=ttk.Frame(self.root,padding=(8,0,8,4));rangebar.grid(row=2,column=0,sticky='ew')
        self.range_start=tk.StringVar(value='1');self.range_end=tk.StringVar(value='1')
        ttk.Label(rangebar,text='指定范围：第').pack(side='left')
        for var,label in [(self.range_start,'至'),(self.range_end,'页（含起止页）')]:
            entry=ttk.Entry(rangebar,textvariable=var,width=5);entry.pack(side='left',padx=3)
            entry.bind('<FocusIn>',lambda e:self.scope.set('指定页码'))
            ttk.Label(rangebar,text=label).pack(side='left')
        toolsbar=ttk.Frame(self.root,padding=(8,0,8,5));toolsbar.grid(row=3,column=0,sticky='ew')
        for title,fn in [('模板板库',self.open_board_library),('图层命名',self.rename_layers),('衬条换色',self.open_palette),('花字样式',self.open_wordart),('文字转拼音',self.open_pinyin)]:
            ttk.Button(toolsbar,text=title,width=13,command=fn).pack(side='left',padx=(0,6))
        panes=ttk.Panedwindow(self.root,orient='vertical');panes.grid(row=4,column=0,sticky='nsew',padx=8)
        listing=ttk.Frame(panes);listing.columnconfigure(0,weight=1);listing.rowconfigure(0,weight=1)
        self.tree=ttk.Treeview(listing,columns=('slide','kind','source','reason'),show='tree headings',selectmode='extended',height=7)
        self.tree.column('#0',width=22,minwidth=22,stretch=False)
        for kind,color in COLORS.items():self.tree.tag_configure(kind,background=color)
        for c,title,w in [('slide','页',38),('kind','处理',105),('source','来源',50),('reason','问题与依据',530)]:
            self.tree.heading(c,text=title);self.tree.column(c,width=w,minwidth=35,stretch=c=='reason')
        self.tree.grid(row=0,column=0,sticky='nsew')
        ys=ttk.Scrollbar(listing,orient='vertical',command=self.tree.yview);ys.grid(row=0,column=1,sticky='ns')
        xs=ttk.Scrollbar(listing,orient='horizontal',command=self.tree.xview);xs.grid(row=1,column=0,sticky='ew')
        self.tree.configure(yscrollcommand=ys.set,xscrollcommand=xs.set)
        self.tree.bind('<<TreeviewSelect>>',self.detail);self.tree.bind('<Control-a>',lambda e:self.select_all())
        panes.add(listing,weight=3)
        details=ttk.Frame(panes);details.columnconfigure(0,weight=1);details.rowconfigure(1,weight=1)
        detailbar=ttk.Frame(details);detailbar.grid(row=0,column=0,columnspan=2,sticky='ew',pady=3)
        ttk.Label(detailbar,text='问题详情与预计修复').pack(side='left')
        self.example_button=ttk.Button(detailbar,text='查看局部示例',command=self.show_example,state='disabled');self.example_button.pack(side='right',padx=3)
        self.manual_button=ttk.Button(detailbar,text='已人工处理',width=11,command=self.mark_manual,state='disabled');self.manual_button.pack(side='right',padx=3)
        ttk.Button(detailbar,text='定位到PPT',command=self.locate).pack(side='right',padx=3)
        self.text=tk.Text(details,height=5,wrap='word',font=('Microsoft YaHei UI',10));self.text.grid(row=1,column=0,sticky='nsew')
        dy=ttk.Scrollbar(details,orient='vertical',command=self.text.yview);dy.grid(row=1,column=1,sticky='ns');self.text.configure(yscrollcommand=dy.set)
        panes.add(details,weight=2)
        footer=ttk.Frame(self.root,padding=8);footer.grid(row=5,column=0,sticky='ew');footer.columnconfigure(0,weight=1)
        self.status=tk.StringVar(value='请打开课件，选择检查范围。')
        status=ttk.Label(footer,textvariable=self.status,wraplength=500);status.grid(row=0,column=0,sticky='ew')
        footer.bind('<Configure>',lambda e:status.configure(wraplength=max(200,e.width-115)))
        self.cancel_button=ttk.Button(footer,text='停止任务',width=9,command=self.cancel_scan,state='disabled')
        self.cancel_button.grid(row=0,column=1,padx=(8,0))
        self.progress=ttk.Progressbar(footer,mode='indeterminate');self.progress.grid(row=1,column=0,columnspan=2,sticky='ew',pady=(5,0))
        self.root.after(100,self.poll)

    def begin_progress(self,total=None):
        self.last_progress=time.monotonic()
        self.progress.stop()
        self.progress.configure(mode='determinate' if total else 'indeterminate',maximum=total or 100,value=0)
        if not total:self.progress.start(15)
        self.cancel_button.configure(state='normal')
        self.status.set('进行中 · '+self.phase)

    def end_progress(self,complete=False):
        self.progress.stop()
        self.progress.configure(mode='determinate',maximum=100,value=100 if complete else 0)
        self.cancel_button.configure(state='disabled')

    def select_all(self):
        self.tree.selection_set([x for x in self.tree.get_children() if x.isdigit()])
        return 'break'

    def ai_repair(self):
        if self.busy:return
        ready=[]
        for key in self.tree.selection():
            if not key.isdigit():continue
            index=int(key);issue=self.issues[index]
            if issue.applied:continue
            if issue.kind=='review':
                plan=issue.value.get('修复方案') if isinstance(issue.value,dict) else None
                if not plan:continue
                prepared=copy.deepcopy(issue);prepared.kind='ai_edit';prepared.value=copy.deepcopy(plan)
                prepared.value['review_details']={k:v for k,v in issue.value.items() if k!='修复方案'}
                self.issues[index]=prepared
            ready.append(key)
        if not ready:
            self.status.set('选中项没有可执行方案。查看下方预计改法；旧检查结果请重新检查。');return
        self.refresh();self.tree.selection_set(ready);self.apply()

    def mark_manual(self):
        if self.busy:return
        selected=[int(k) for k in self.tree.selection() if k.isdigit() and self.issues[int(k)].kind=='review']
        if not selected:return
        restore=all(self.issues[i].manually_resolved for i in selected)
        changed=0
        for index in selected:
            issue=self.issues[index]
            if restore or not issue.applied:
                issue.applied=not restore;issue.manually_resolved=not restore;changed+=1
        self.refresh()
        self.status.set(f'{changed} 项已'+('恢复待处理。' if restore else '标记为人工处理完成，收入已修复。'))
        self.detail()

    def open_board_library(self):
        if self.busy:return
        if hasattr(self,'board_library') and self.board_library.window.winfo_exists():self.board_library.window.lift();return
        from board_library import BoardLibrary
        self.board_library=BoardLibrary(self)

    def open_palette(self):
        if self.busy:return
        if hasattr(self,'palette') and self.palette.window.winfo_exists():self.palette.window.lift();return
        from palette import Palette
        self.palette=Palette(self)

    def open_wordart(self):
        if self.busy:return
        if hasattr(self,'wordart') and self.wordart.window.winfo_exists():self.wordart.window.lift();return
        from wordart import WordArtPanel
        self.wordart=WordArtPanel(self)

    def region_config(self):
        w=tk.Toplevel(self.root);w.title('正文检查范围')
        ttk.Label(w,text='按页面百分比设置；对象中心在框内才检查。\n占位检查覆盖所选页，不受正文区域限制。').pack(padx=12,pady=8)
        region=core.content_region();enabled=tk.BooleanVar(value=region is not None)
        ttk.Checkbutton(w,text='启用正文区域限制',variable=enabled).pack()
        entries=[]
        for title,value in zip(('左边界 %','上边界 %','右边界 %','下边界 %'),region or [7,13,92,92]):
            row=ttk.Frame(w);row.pack(padx=12,pady=3)
            ttk.Label(row,text=title,width=12).pack(side='left');e=ttk.Entry(row,width=8);e.insert(0,str(value));e.pack(side='left');entries.append(e)
        def save():
            try:
                values=[float(e.get()) for e in entries];l,t,r,b=values
                if not (0<=l<r<=100 and 0<=t<b<=100):raise ValueError()
            except ValueError:messagebox.showerror('范围无效','请输入 0–100，左小于右、上小于下。',parent=w);return
            (core.PRIVATE/'region.json').write_text(json.dumps(values if enabled.get() else None),'utf-8');w.destroy()
            self.status.set('检查范围已更新，请重新检查。')
        ttk.Button(w,text='保存',command=save).pack(pady=10)

    def set_opacity(self):
        self.root.attributes('-alpha',max(.5,min(1,self.opacity.get()/100)))

    def rules(self):
        self.start_scan(False)

    def ai(self):
        self.start_scan(True)

    def transcript_scan(self):
        if self.busy:return
        from tkinter.scrolledtext import ScrolledText
        from review import source_text_lines
        w=tk.Toplevel(self.root);w.title('逐字稿核对');w.geometry('720x520');w.minsize(560,400)
        w.transient(self.root)
        frame=ttk.Frame(w,padding=16);frame.pack(fill='both',expand=True)
        ttk.Label(frame,text='粘贴课堂逐字稿',font=('Microsoft YaHei UI',13,'bold')).pack(anchor='w')
        ttk.Label(frame,text='在下方按 Ctrl+V 粘贴正文。按主界面所选页码报告，课后练习自动排除。',wraplength=650).pack(anchor='w',pady=(6,10))
        editor=ScrolledText(frame,wrap='word',undo=True,font=('Microsoft YaHei UI',11),height=12)
        footer=ttk.Frame(frame);footer.pack(side='bottom',fill='x')
        editor.insert('1.0',getattr(self,'transcript_draft',''))
        count=tk.StringVar()
        def changed(event=None):
            count.set(f'{len(editor.get("1.0","end-1c").strip())} 字符')
            editor.edit_modified(False)
        editor.bind('<<Modified>>',changed);changed()
        ttk.Label(footer,textvariable=count).pack(anchor='w',pady=(6,2))
        ttk.Label(footer,text='核对时，逐字稿和课件文字会发送至你设置的 AI 服务。',wraplength=650).pack(anchor='w',pady=(0,10))
        buttons=ttk.Frame(footer);buttons.pack(fill='x')
        def close():
            self.transcript_draft=editor.get('1.0','end-1c');w.destroy()
        def submit():
            text=editor.get('1.0','end-1c')
            try:source_text_lines(text)
            except ValueError as e:messagebox.showerror('逐字稿为空',str(e),parent=w);return
            close();self.start_scan('transcript',script_text=text)
        def choose_file():
            path=filedialog.askopenfilename(parent=w,title='选择课堂逐字稿',filetypes=[('逐字稿','*.md *.txt')])
            if not path:return
            from review import source_lines
            try:source_lines(path)
            except (OSError,ValueError) as e:messagebox.showerror('无法读取逐字稿',str(e),parent=w);return
            close();self.start_scan('transcript',path)
        ttk.Button(buttons,text='选择本地文件…',command=choose_file).pack(side='left')
        ttk.Button(buttons,text='开始核对',command=submit).pack(side='right')
        ttk.Button(buttons,text='取消',command=close).pack(side='right',padx=8)
        editor.pack(fill='both',expand=True)
        w.protocol('WM_DELETE_WINDOW',close);w.bind('<Escape>',lambda event:close())
        w.grab_set();editor.focus_set()

    def start_scan(self, use_ai, script_path=None, script_text=None):
        if self.busy:return
        scope=self.scope.get()
        start=self.range_start.get();end=self.range_end.get()
        self.busy=True;self.job+=1;job=self.job
        self.cancel_event=threading.Event();cancel=self.cancel_event
        self.partial_ai=None
        self.started=time.monotonic();self.phase='连接 PowerPoint…'
        self.begin_progress()
        def progress(text):self.q.put((job,'progress',text))
        def work():
            pythoncom.CoInitialize()
            try:
                app,p=core.connect();deck=p.FullName
                core.checkpoint(cancel)
                ids=resolve_pages(scope,start,end,p.Slides.Count,app.ActiveWindow.View.Slide.SlideIndex if scope=='当前页' else 1)
                self.q.put((job,'progress','检查范围：'+('整份课件' if ids is None else f'第 {ids[0]}–{ids[-1]} 页')))
                if use_ai=='transcript':
                    from review import source_lines,source_text_lines,live_pages,transcript_audit
                    lines,excluded=source_text_lines(script_text) if script_text is not None else source_lines(script_path)
                    pages=live_pages(p,progress,cancel)
                    def transcript_partial(valid):
                        for issue in valid:
                            if script_text is not None:issue.value['逐字稿来源']='粘贴文本'
                            else:issue.value['逐字稿文件']=str(script_path)
                        self.q.put((job,'partial_ai',(deck,valid,ids,('稿件核对',))))
                    issues=transcript_audit(pages,lines,progress,cancel,slide_ids=ids,on_partial=transcript_partial)
                elif use_ai=='indent':
                    from review import indent_audit
                    data=core.snapshot(p,ids,progress,cancel)
                    issues=indent_audit(data,progress,cancel)
                elif use_ai=='red':
                    from red_review import audit
                    issues=audit(p,ids,progress,cancel)
                elif use_ai:
                    data=core.snapshot(p,ids,progress,cancel)
                    from summary_completion import add_layout_facts
                    add_layout_facts(p,data)
                    context=core.deck_context(p,progress,cancel)
                    core.checkpoint(cancel)
                    progress('等待模型返回分析结果（可以取消等待）…')
                    issues=core.scan_ai(data,context,progress=progress,cancel=cancel,on_partial=lambda valid:self.q.put((job,'partial_ai',(deck,valid,ids,('AI','AI方案')))))

                else:
                    data=core.snapshot(p,ids,progress,cancel)
                    issues=core.scan_rules(p,data,progress,cancel,slide_ids=ids)
                core.checkpoint(cancel)
                self.q.put((job,'result',(deck,issues,use_ai,ids)))
            except InterruptedError:self.q.put((job,'cancelled',None))
            except Exception as e:
                self.q.put((job,'error',str(e)))
            finally:pythoncom.CoUninitialize()
        threading.Thread(target=work,daemon=True).start()

    def export_share(self):
        if self.busy:return
        try:
            _,deck=core.connect()
            name,folder=deck.Name,deck.Path
            dest=filedialog.asksaveasfilename(parent=self.root,title='导出无损 PNG（全部页面）',initialdir=folder or None,
                initialfile=Path(name).stem+'-分享图片.zip',defaultextension='.zip',filetypes=[('图片压缩包','*.zip')])
            if not dest:return
            # Marshal this exact deck, rather than looking up the active deck again.
            token=pythoncom.CoMarshalInterThreadInterfaceInStream(pythoncom.IID_IDispatch,deck._oleobj_)
        except Exception as e:messagebox.showerror('无法导出',str(e));return
        self.busy=True;self.job+=1;job=self.job
        self.started=time.monotonic();self.phase='正在导出全部页面为无损 PNG…';self.begin_progress()
        self.cancel_button.configure(state='disabled')
        def work():
            pythoncom.CoInitialize()
            try:
                from share_export import export
                from win32com.client import Dispatch
                slide_deck=Dispatch(pythoncom.CoGetInterfaceAndReleaseStream(token,pythoncom.IID_IDispatch))
                n,size=export(slide_deck,dest)
                self.q.put((job,'shared',(dest,n,size)))
            except Exception as e:self.q.put((job,'error',str(e)))
            finally:pythoncom.CoUninitialize()
        threading.Thread(target=work,daemon=True).start()

    def cancel_scan(self):
        if not self.busy:return
        if self.applying:
            self.cancel_event.set();self.phase='正在停止：等待当前一项返回，不再应用后续项目…'
            self.cancel_button.configure(state='disabled');return
        self.cancel_event.set();self.job+=1;self.busy=False
        if getattr(self,'partial_ai',None):
            deck,valid,ids,sources=self.partial_ai;self.partial_ai=None
            if self.deck!=deck:self.issues=[]
            self.deck=deck
            self.issues=[i for i in self.issues if i.source not in sources or (ids is not None and i.slide and i.slide not in ids)]+valid
            self.refresh();self.end_progress();self.status.set(f'已停止复核，保留 {len(valid)} 条已生成结果。');return
        self.end_progress();self.status.set('已停止等待 · 本次检查结果将被忽略；检查未修改课件。')

    def poll(self):
        try:
            while True:
                job,kind,data=self.q.get_nowait()
                if job!=self.job:continue
                if kind=='partial_ai':self.partial_ai=data;continue
                if kind=='progress':
                    if not (self.applying and self.cancel_event.is_set()):self.phase=data
                    self.last_progress=time.monotonic();continue
                if kind=='apply_item':
                    index,updated,error=data
                    if error:
                        original=updated.value
                        updated.kind='review';updated.reason='[应用失败待检查] '+str(error)
                        updated.value={'原建议':original,'失败原因':str(error),'说明':'重新检查此对象后再处理。'}
                    self.issues[index]=updated
                    self.tree.item(str(index),values=(updated.slide,('✓ ' if updated.applied else '')+LABEL[updated.kind],updated.source,updated.reason))
                    self.tree.item(str(index),tags=(updated.kind,))
                    if updated.applied:
                        self.tree.move(str(index),'done','end')
                        self.tree.selection_remove(str(index))
                        self.tree.item('done',values=('','','',f'已修复（{sum(i.applied for i in self.issues)} 项，点击左侧箭头展开）'))
                    self.progress['value']=float(self.progress['value'])+1
                    self.last_progress=time.monotonic()
                    continue
                self.partial_ai=None
                self.busy=False;self.end_progress(kind in ('result','renamed'))
                if kind=='result':
                    deck,issues,use_ai,ids=data
                    if not use_ai or self.deck!=deck:self.issues=[]
                    self.deck=deck
                    if use_ai in ('transcript','indent','red'):
                        source={'transcript':'稿件核对','indent':'缩进终检','red':'标红检查'}[use_ai]
                        self.issues=[i for i in self.issues if i.source!=source or (ids is not None and i.slide and i.slide not in ids)]
                    elif use_ai is True:
                        self.issues=[i for i in self.issues if i.source not in ('AI','标红检查') or (ids is not None and i.slide not in ids)]
                    keys={(i.slide,i.shape,i.paragraph,i.kind,i.source,i.reason) for i in self.issues}
                    self.issues.extend(i for i in issues if (i.slide,i.shape,i.paragraph,i.kind,i.source,i.reason) not in keys)
                    scope_label='整份课件' if ids is None else f'第 {ids[0]}–{ids[-1]} 页'
                    pending_count=sum(i.reason.startswith('[待人工确认]') for i in issues)
                    self.refresh();self.status.set(f'{scope_label}检查完成：{len(issues)} 项，用时 {time.monotonic()-self.started:.1f} 秒。'+(f'其中 {pending_count} 项待人工确认。' if use_ai=='transcript' else '明确的缩进问题可应用选中。' if use_ai=='indent' else '标红建议含当页依据，尚未改色。' if use_ai=='red' else ''))
                elif kind=='error':
                    self.status.set('任务未完成，请查看错误详情。');messagebox.showerror('检查失败',data)
                elif kind=='shared':
                    dest,n,size=data
                    self.status.set(f'无损 PNG 已导出：{n} 页 · {size/1000000:.1f} MB · {dest}')
                elif kind=='apply_done':
                    self.applying=False
                    count,failed,remaining,error=data
                    state='未完成' if error else '已停止' if remaining else '处理结束（有失败项）' if failed else '全部完成'
                    self.end_progress(not error and not remaining)
                    self.status.set(f'{state} · 已应用 {count} 项；失败 {failed} 项；未执行 {remaining} 项。用时 {time.monotonic()-self.started:.1f} 秒。'+(f'错误：{error}' if error else ''))
                    self.text.delete('1.0','end')
                    self.text.insert('end',f'批量应用完成\n已应用：{count}；失败：{failed}；未执行：{remaining}\n'+(f'任务错误：{error}\n' if error else '')+'修改尚未自动保存。请在 PowerPoint 查看后保存。')
                elif kind=='renamed':
                    path,count=data
                    self.status.set(f'当前课件「{path}」已命名 {count} 个图层。按 Ctrl+S 保存。')

                else:self.status.set('已取消检查。')
        except queue.Empty:pass
        if self.busy:
            quiet=int(time.monotonic()-self.last_progress)
            waiting=(f' · {quiet} 秒未收到新进展，仍在等待返回' if quiet>=10 else '')
            count=(f' · 已处理 {int(float(self.progress["value"]))}/{int(float(self.progress["maximum"]))}' if self.applying else '')
            self.status.set(f'进行中 · {self.phase}{count} · 总耗时 {int(time.monotonic()-self.started)} 秒{waiting}')
        self.root.after(100,self.poll)

    def refresh(self):
        expanded=self.tree.exists('done') and self.tree.item('done','open')
        self.tree.delete(*self.tree.get_children())
        for j,i in enumerate(self.issues):
            if not i.applied:self.tree.insert('', 'end',iid=str(j),tags=(i.kind,),values=(i.slide or '—','确认后应用' if i.kind=='review' and isinstance(i.value,dict) and i.value.get('修复方案') else LABEL[i.kind],i.source,i.reason))
        self.tree.insert('','end',iid='done',open=expanded,values=('','','',f'已修复（{sum(i.applied for i in self.issues)} 项，点击左侧箭头展开）'))
        for j,i in enumerate(self.issues):
            if i.applied:self.tree.insert('done','end',iid=str(j),tags=(i.kind,),values=(i.slide,('人工✓ ' if i.manually_resolved else '✓ ')+LABEL[i.kind],i.source,i.reason))

    def rename_layers(self):
        if self.busy:return
        self.busy=True;self.job+=1;job=self.job;self.started=time.monotonic();self.phase='正在命名当前课件图层…';self.begin_progress()
        self.cancel_button.configure(state='disabled')
        def work():
            pythoncom.CoInitialize()
            try:
                from layers import rename_live
                _,p=core.connect()
                self.q.put((job,'renamed',rename_live(p,lambda msg:self.q.put((job,'progress',msg)))))
            except Exception as e:self.q.put((job,'error',str(e)))
            finally:pythoncom.CoUninitialize()
        threading.Thread(target=work,daemon=True).start()

    def show_example(self):
        from lite_review import example
        ids=self.tree.selection()
        if len(ids)!=1 or not ids[0].isdigit():return
        item=example(self.issues[int(ids[0])])
        if not item:return
        title,path=item
        try:photo=tk.PhotoImage(master=self.root,file=str(path))
        except tk.TclError:
            messagebox.showwarning('局部示例','未能读取终检 Skill 的示例图：'+str(path),parent=self.root);return
        window=tk.Toplevel(self.root);window.title(title+' · 定稿局部示例');window.transient(self.root)
        ttk.Label(window,text=title,padding=10).pack(anchor='w')
        label=ttk.Label(window,image=photo);label.image=photo;label.pack(padx=10,pady=(0,10))
        window.bind('<Escape>',lambda e:window.destroy())
        return window

    def detail(self,event=None):
        from lite_review import example
        self.example_button.configure(state='disabled')
        ids=[i for i in self.tree.selection() if i.isdigit()]
        self.manual_button.configure(state='disabled',text='已人工处理');self.plan_button.configure(state='disabled',text='应用选中')
        if not ids or not ids[0].isdigit():return
        selected=[self.issues[int(k)] for k in ids if k.isdigit()]
        if len(selected)==1 and example(selected[0]):self.example_button.configure(state='normal')
        reviews=[i for i in selected if i.kind=='review']
        if reviews:self.manual_button.configure(state='normal',text='恢复待处理' if all(i.manually_resolved for i in reviews) else '已人工处理')
        executable=any(not i.applied and (i.kind!='review' or (isinstance(i.value,dict) and i.value.get('修复方案'))) for i in selected)
        count=sum(bool(not i.applied and (i.kind!='review' or (isinstance(i.value,dict) and i.value.get('修复方案')))) for i in selected)
        self.plan_button.configure(text=f'应用选中（{count}项）')
        if executable:self.plan_button.configure(state='normal')
        i=self.issues[int(ids[0])];self.text.delete('1.0','end')
        from ai_repair import preview
        if i.source=='AI' or (isinstance(i.value,dict) and 'review_details' in i.value):
            from content_review import details
            self.text.insert('end',details(i));return
        if i.kind == 'notes_script_marks':
            after = i.value if i.value.strip() else '（清空备注）'
        elif i.kind == 'script_marks':
            after = i.value or '（清空本段）'
        else:
            after = preview(i)
        self.text.insert('end',f'第 {i.slide} 页 · 预计修复\n{after}\n\n问题与依据：\n{i.reason}\n\n原文：\n{i.before}')
        if isinstance(i.value,dict):
            evidence={k:v for k,v in i.value.items() if k not in ('修复方案','snapshot','预计修复','修改建议','建议')}
            if evidence:self.text.insert('end','\n\n依据与详情：\n'+json.dumps(evidence,ensure_ascii=False,indent=2))
        if i.kind=='review' and not (isinstance(i.value,dict) and i.value.get('修复方案')):self.text.insert('end','\n\n此项需人工处理；完成后点右上方“已人工处理”。')

    def active(self):
        app,p=core.connect()
        if p.FullName!=self.deck:raise RuntimeError('当前课件已切换，请重新检查。')
        return app,p

    def apply(self):
        if self.busy:return
        ids=self.tree.selection()
        if not ids:return
        todo=[];skipped=0
        for x in ids:
            if not x.isdigit():continue
            index=int(x);issue=self.issues[index]
            if issue.kind=='padding':
                issue.kind='review';issue.reason='旧版自动增加留白已停用：内边距小不等于画面留白不足。';skipped+=1
            elif not issue.applied and issue.kind!='review':todo.append((index,copy.deepcopy(issue)))
        self.refresh()
        if not todo:
            self.status.set(f'没有可自动应用的项目。跳过 {skipped} 项旧版留白建议；人工检查项请定位处理。');return
        todo.sort(key=lambda pair:(pair[1].slide,pair[1].shape,pair[1].paragraph),reverse=True)
        deck=self.deck;self.busy=True;self.applying=True;self.job+=1;job=self.job
        self.cancel_event=threading.Event();cancel=self.cancel_event
        self.started=time.monotonic();self.phase='准备应用选中项…';self.begin_progress(len(todo))
        def work():
            pythoncom.CoInitialize()
            count=0;failed=0;fatal='';done=0
            try:
                app,p=core.connect()
                if p.FullName!=deck:raise RuntimeError('当前课件已切换，请重新检查。')
                for index,issue in todo:
                    if cancel.is_set():break
                    self.q.put((job,'progress',f'应用 {done+1}/{len(todo)}：第 {issue.slide} 页 · {LABEL[issue.kind]}'))
                    error=''
                    try:core.apply_issue(p,issue);count+=1
                    except Exception as e:error=str(e);failed+=1
                    done+=1;self.q.put((job,'apply_item',(index,issue,error)))
            except Exception as e:fatal=str(e)
            finally:
                pythoncom.CoUninitialize()
                self.q.put((job,'apply_done',(count,failed,len(todo)-done,fatal)))
        threading.Thread(target=work,daemon=True).start()

    def locate(self):
        if self.busy:return
        if not self.tree.selection() or not self.tree.selection()[0].isdigit():return
        try:
            i=self.issues[int(self.tree.selection()[0])]
            if not i.slide:return
            app,p=self.active()
            app.ActiveWindow.View.GotoSlide(i.slide)
            if i.shape and i.kind != 'notes_script_marks':core.get_shape(p,i.slide,i.shape).Select()
        except Exception as e:messagebox.showerror('定位',str(e))

    def tag(self,value):
        if self.busy:return
        try:
            app,p=core.connect();shapes=app.ActiveWindow.Selection.ShapeRange
            for s in shapes:
                if value:s.Tags.Add('PPTCHECK',value)
                else:s.Tags.Delete('PPTCHECK')
            self.status.set('对象标记已更新，请重新检查。')
        except Exception as e:messagebox.showerror('标记失败','请先在 PPT 选中文本框。\n'+str(e))

    def open_article_compare(self):
        panel=getattr(self,'article_compare',None)
        if panel and panel.window.winfo_exists():
            panel.window.deiconify();panel.window.lift();return
        from article_compare import ArticleCompare
        self.article_compare=ArticleCompare(self.root)

    def open_pinyin(self):
        if self.busy:return
        from pinyin_tool import open_panel
        open_panel(self)

    def config(self):
        w=tk.Toplevel(self.root);w.title('模型设置');cfg=core.settings();entries=[]
        for j,(label,value) in enumerate([('API 地址（含 /v1）',cfg['base_url']),('模型 ID',cfg['model']),('API Key（留空保留）',''),('输出上限（token，留空用服务端默认）',cfg.get('output_limit') or '')]):
            ttk.Label(w,text=label).grid(row=j,column=0,padx=10,pady=8);e=ttk.Entry(w,width=52,show='*' if j==2 else '');e.insert(0,value);e.grid(row=j,column=1,padx=10);entries.append(e)
        def save():
            try:core.save_settings(*(e.get().strip() for e in entries))
            except ValueError as exc:messagebox.showerror('模型设置',str(exc),parent=w);return
            w.destroy()
        ttk.Button(w,text='保存到本机',command=save).grid(row=4,column=1,pady=12)

    def align_selection(self,mode):
        if self.busy:return
        try:
            app,p=core.connect();shapes=app.ActiveWindow.Selection.ShapeRange
            if shapes.Count<2:raise RuntimeError('请至少选中两个需要对齐的内容元素。')
            if any(s.Tags.Item('PPTCHECK')=='KEEP' for s in shapes):raise RuntimeError('选区含保持原样的对象，请先取消选择它。')
            if mode==-1:shapes.Distribute(1,0)
            else:shapes.Align(mode,0)
            self.status.set('选中元素已对齐。')
        except Exception as e:messagebox.showerror('对齐失败',str(e))

    def report(self):
        f=filedialog.asksaveasfilename(defaultextension='.json',initialfile='校对报告.json')
        if f:Path(f).write_text(json.dumps([asdict(i) for i in self.issues],ensure_ascii=False,indent=2),'utf-8')

if __name__=='__main__':
    import sys,cloud_sync
    import final_integration
    if '--self-test' not in sys.argv:
        try:final_integration.install()
        except OSError as e:messagebox.showwarning('定稿入口未启用',str(e))
    if len(sys.argv)==3 and sys.argv[1]=='--test-board-insert':
        import board_insert_qa
        board_insert_qa.run(Path(sys.argv[2]),App);sys.exit(0)
    if len(sys.argv)>=2 and sys.argv[1] in ('--deck-ai','--deck-ai-file'):
        import deck_ai
        if sys.argv[1]=='--deck-ai-file' and len(sys.argv)>=3:
            sys.argv=[sys.argv[0],'--file',sys.argv[2]]
        else:
            sys.argv=[sys.argv[0],*sys.argv[2:]]
        deck_ai.main();sys.exit(0)
    if sys.argv[1:]==['--install-integration']:sys.exit(0)
    if len(sys.argv)>2 and sys.argv[1]=='--self-test':
        from resources import TEMPLATE
        import template_bars,wordart,layers,review,red_review,ai_repair
        from pinyin_tool import convert
        assert convert('重庆，鬼') == '(chóng qìng)，(guǐ)'
        from picture_highlights import Image, image_color
        assert image_color(Image.new('RGBA',(8,8),(240,120,0,100)))==0x0078F0
        from summary_completion import uncovered
        import text_readability
        senses=[dict(term='策',definition=v,slide=n,quote='策：'+v) for n,v in enumerate(('马鞭。','用马鞭驱赶。'),1)]
        assert uncovered(senses,'策：马鞭。')==senses[1:]
        from zipfile import ZipFile
        with ZipFile(TEMPLATE) as z:assert 'ppt/slides/slide10.xml' in z.namelist()
        assert len(template_bars.specs())==4
        from board_library import BoardLibrary,catalog,ASSETS
        board_items=catalog()
        assert len(board_items)==38
        test=App();test.root.withdraw();panel=BoardLibrary(test);panel.window.update()
        panel.show_preview(catalog()[0],panel.buttons[0]);assert panel.preview_image.width()==540
        panel.close()
        test.open_article_compare();comparison=test.article_compare
        for editor,sample in zip(comparison.editors,('不亦说乎？','不亦悦乎? ')):
            editor.insert('1.0', sample)
        test.root.update();comparison.go.invoke()
        deadline=time.monotonic()+5
        while comparison.running and time.monotonic()<deadline:
            test.root.update();time.sleep(.01)
        assert len(comparison.groups['正文'])==1 and len(comparison.groups['格式'])==2
        assert comparison.changes[0].left==((2,3),) and comparison.status.get().endswith('替换')
        comparison.filters['格式'].invoke()
        assert comparison.category.get()=='格式' and 'U+FF1F' in comparison.details[0].get()
        from article_compare import modification_list
        checklist=modification_list(*comparison.texts,comparison.groups)
        assert '正文 1 处；格式 2 处' in checklist and 'U+8BF4' in checklist and 'U+60A6' in checklist
        assert str(comparison.copy_button['state'])=='normal'
        comparison.editors[1].delete('1.0','end')
        comparison.editors[1].insert('1.0','学而时\n习之。\n\n下一段')
        test.root.update();comparison.clean_button.invoke()
        assert comparison.editors[1].get('1.0','end-1c')=='学而时习之。\n\n下一段'
        comparison.editors[1].edit_undo()
        assert comparison.editors[1].get('1.0','end-1c')=='学而时\n习之。\n\n下一段'
        test.root.destroy()
        Path(sys.argv[2]).write_text(json.dumps({'ok':True,'template':str(TEMPLATE),'frozen':bool(getattr(sys,'frozen',False)),'board_library':len(board_items),'article_compare':True,'separate_format':True,'pdf_cleanup':True,'change_list':True,'hover_preview':True,'local_revision':'2026-11-19-final-export'}),encoding='utf-8')
    else:
        app=App();app.root.after(1000,lambda:cloud_sync.background(app.root));app.root.mainloop()

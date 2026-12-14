from pathlib import Path
p=Path('.')
def edit(name,old,new):
 f=p/name;s=f.read_text('utf-8');assert old in s,(name,old[:60]);f.write_text(s.replace(old,new),encoding='utf-8')
edit('app.py',"LABEL['citation']='统一出处排版'","LABEL['citation']='统一出处排版'\nLABEL['placeholder_delete']='清理占位元素'")
edit('app.py',"('应用选中',self.apply),('定位',self.locate)","('终检缩进',lambda:self.start_scan('indent'))")
edit('app.py',"        ttk.Button(selection,text='终检缩进',width=10,command=lambda:self.start_scan('indent')).pack(side='left',padx=4)\n",'')
edit('app.py',"        ttk.Button(selection,text='应用建议',width=10,command=self.ai_repair).pack(side='left',padx=4)\n",'')
edit('app.py',"        ttk.Button(rangebar,text='字词标红核对',command=lambda:self.start_scan('red')).pack(side='right')\n",'')
edit('app.py',"text='应用建议',width=10,command=self.ai_repair","text='应用选中',width=18,command=self.ai_repair")
edit('app.py',"        self.text=tk.Text(details", "        ttk.Button(detailbar,text='定位到PPT',command=self.locate).pack(side='right',padx=3)\n        self.text=tk.Text(details")
edit('app.py',"                core.clean_template_fillers(p,ids)\n",'')
edit('app.py',"core.scan_rules(p,data,progress,cancel)","core.scan_rules(p,data,progress,cancel,slide_ids=ids)")
edit('app.py',"已停止等待 · 本次检查结果将被忽略；已完成的占位清理保留，修改前有备份。","已停止等待 · 本次检查结果将被忽略；检查未修改课件。")
edit('app.py',"检查未完成；自动占位清理如已执行，修改前有备份。","任务未完成，请查看错误详情。")
edit('app.py',"        if executable:self.plan_button.configure(state='normal')","        count=sum(not i.applied and (i.kind!='review' or (isinstance(i.value,dict) and i.value.get('修复方案'))) for i in selected)\n        self.plan_button.configure(text=f'应用选中（{count}项）')\n        if executable:self.plan_button.configure(state='normal')")
edit('app.py',"state='disabled');self.plan_button.configure(state='disabled')","state='disabled');self.plan_button.configure(state='disabled',text='应用选中')") if False else None
edit('app.py',"self.plan_button.configure(state='disabled')\n        if not ids", "self.plan_button.configure(state='disabled',text='应用选中')\n        if not ids")
edit('app.py',"模板占位清理仍覆盖整份课件。","占位检查覆盖所选页，不受正文区域限制。")
edit('core.py',"def scan_rules(p, data, progress=None, cancel=None):\n    issues=[]", "def scan_rules(p, data, progress=None, cancel=None, slide_ids=None):\n    import placeholders\n    ids=slide_ids if slide_ids is not None else (sorted({b['slide'] for b in data}) if data else None)\n    issues=placeholders.audit(p,ids,cancel)\n    filler_keys={(t['slide'],t['shape']) for i in issues for t in i.value['targets']}")
edit('core.py',"        if box['protected']:continue\n        n,key=box['slide'],box['shape']", "        if box['protected'] or (box['slide'],box['shape']) in filler_keys:continue\n        n,key=box['slide'],box['shape']")
edit('core.py',"    if issue.kind=='ai_edit':\n", "    if issue.kind=='placeholder_delete':\n        import placeholders\n        placeholders.apply(p,issue);return\n    if issue.kind=='ai_edit':\n")
edit('ai_repair.py',"    if issue.kind=='body':", "    if issue.kind=='placeholder_delete':return '删除下列占位对象（不只是清空文字）；应用前会备份课件。\\n'+ '\\n'.join(f\"第 {t['slide']} 页 · {t['name']} · {t['reason']} · {t['text'] or '空占位框'}\" for t in issue.value['targets'])\n    if issue.kind=='body':")
# Realign both new and legacy geometry through one implementation.
f=p/'template_bars.py';s=f.read_text('utf-8');start=s.index('    height=max',s.index('def geometry('));end=s.index('\n\n\ndef is_brush',start)
s=s[:start]+'''    left,top,width,height=brush_geometry(source,left,top,right,font_height)
    x,y,w,h,_=source['layers'][layer]
    return left+x*width,top+y*height,w*width,h*height
'''+s[end:]
start=s.index('    height=max',s.index('def brush_geometry('));s=s[:start]+'''    # Optical inset: keep the top, extend the bottom instead of hugging the glyphs.
    base=max(source['height']*.85,min(source['height']*1.15,font_height*.9))
    pad=max(1.5,font_height*.07)
    return left-pad,top+(font_height-base)/2,right-left+2*pad,base+font_height*.10
''';f.write_text(s,encoding='utf-8')

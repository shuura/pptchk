"""Readable content-review evidence and before/after comparison."""
def details(issue):
    value=issue.value if isinstance(issue.value,dict) else {}
    info=value.get('review_details',value)
    plan=value if issue.kind=='ai_edit' else value.get('修复方案')
    evidence='\n'.join(f'第 {e["slide"]} 页：「{e["quote"]}」' for e in info.get('具体依据',[]))
    if info.get('layout_only'):
        return f'第 {issue.slide} 页 · {issue.reason}\n\n具体依据\n{evidence}\n\n调整建议\n{info.get("修改建议","")}\n\n点击“查看局部示例”对照版式。'
    candidate=info.get('候选修改后')
    after=plan['text'] if plan and plan.get('action')=='text' else (candidate+'\n\n【候选文字未通过校验，尚未应用】' if candidate else 'AI 未返回可应用的修改后文字。')
    status='已应用。' if issue.applied else ('确认以上对比后，选中这条结果，点击“应用选中”。' if plan else info.get('方案状态','未生成可执行方案，请重新进行 AI 内容检查。'))
    if plan and plan.get('summary_reflow'):status+=' 应用时按总结页规则去重、对齐并重排上下栏；必要时缩小字号并调整分隔线，保留已教义项。'
    return f'第 {issue.slide} 页 · {issue.reason}\n\n具体依据\n{evidence}\n\n修改建议\n{info.get("修改建议","")}\n\n修改前\n{issue.before}\n\n修改后\n{after}\n\n{status}'

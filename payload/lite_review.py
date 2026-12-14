"""Local text shared with the final-review skill. No images enter model requests."""
import os
from pathlib import Path

EXAMPLES = {"ancient":"古今义两行对照", "labels":"词义板的两级标签",
            "summary":"总结页分栏与分类", "fulltext":"全文页标题与正文"}
META = """仅对有文字或位置数据依据的轻量排版问题，在原 issue 增加 example_id：
ancient=研读页古今义两行对照，labels=词义板标签层级，summary=总结页分栏与分类，fulltext=全文页标题与正文。
纯词义错误、总结漏词等不带 example_id。只需人工调整排版时再标 layout_only=true，repair_plan=null。
box_pt 为目标框坐标（磅）。不从纯文字猜遮挡、颜色、边界、动画或讲稿顺序；没有具体异常线索不要生成看图提醒。
本课明确安排优先；待确认的约定不判错。仅报告 target_shapes，整份课件上下文只供引用。"""

def root():
    cfg=Path(__file__).resolve().parent/"assets"/"final-review-source.txt"
    configured=os.getenv("PPTCHECK_FINAL_REVIEW_SKILL")
    if not configured and not cfg.exists():return None
    return Path(configured or cfg.read_text(encoding="utf-8-sig").strip())

def load():
    base=root()
    if not base or not base.is_dir():return ""
    refs=base/"references"
    supplement=(refs/"小古文PPT教研补充与文案速查.md").read_text(encoding="utf-8-sig")
    name="小古文PPT制作排版参考及规范.md"
    spec=refs/"飞书"/name
    if not spec.exists():spec=refs/name[:-3]/name
    keep=False; rules=[]
    for line in spec.read_text(encoding="utf-8-sig").splitlines():
        if line.startswith("# "):
            keep=line[2:].strip() in ("全文页（课文全文展示）","古文通读页","总结页")
        if keep and line.strip() and not any(mark in line for mark in ("![","http","<",">")):
            rules.append(line)
    return supplement+"\n通用规范节选（同一事项优先按上述教研补充区分页型）：\n"+"\n".join(rules)

def example(issue):
    value=issue.value if isinstance(issue.value,dict) else {}
    key=value.get("review_details",value).get("example_id")
    if not isinstance(key,str) or key not in EXAMPLES:return None
    base=root()
    return (EXAMPLES[key], base/"references"/"局部示例"/(key+".png")) if base else None

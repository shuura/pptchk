import time,traceback
from pathlib import Path
import core
from board_library import catalog

def run(output, app_class):
    import tempfile
    p=ui=None
    try:
        ppt=core.win32com.client.Dispatch('PowerPoint.Application')
        p=ppt.Presentations.Add(True);s=p.Slides.Add(1,12)
        d=Path(tempfile.mkdtemp(prefix='ppt-board-qa-'));p.SaveAs(str(d/'测试课件.pptx'))
        ui=app_class();ui.root.withdraw();ui.open_board_library();panel=ui.board_library
        items=catalog()
        for item in items:
            old=s.Shapes.Count;panel.insert(item);end=time.monotonic()+40
            while panel.busy and time.monotonic()<end:ui.root.update();time.sleep(.05)
            assert s.Shapes.Count==old+1 and '已插入' in panel.status.get(),panel.status.get()
            obj=s.Shapes.Item(old+1);assert obj.Tags.Item('PPTCHECK_COMPONENT')==item['key']
            if item['key']=='item02':
                t=next(k for k in obj.GroupItems if k.HasTextFrame and k.TextFrame.HasText)
                t.TextFrame.TextRange.Text='可编辑';assert t.TextFrame.TextRange.Text=='可编辑'
        p.Save();assert not (d/'校对备份').exists()
        output.write_text(f'PASS: {len(items)} components inserted and saved, grouped text edited, no automatic backups','utf8')
    except Exception:output.write_text(traceback.format_exc(),'utf8');raise
    finally:
        if ui:ui.root.destroy()
        if p is not None:p.Saved=True;p.Close()

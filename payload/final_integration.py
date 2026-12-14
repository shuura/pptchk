import os,sys,shutil,winreg
from pathlib import Path

EXTS=('.ppt','.pptx','.pptm','.pps','.ppsx','.ppsm')

def install():
    root=Path(os.environ['LOCALAPPDATA'])/'Programs'/'PPTChecker'
    if not getattr(sys,'frozen',False) or Path(sys.executable).parent not in (root,root/'current'):return
    exe_dir=Path(sys.executable).parent
    exe=exe_dir/'FinalizeCourse.exe'
    if not exe.is_file():
        source=Path(sys._MEIPASS)/'assets'/'final-export-3'
        dest=root/'final-export-3'
        if source.is_dir():
            dest.mkdir(exist_ok=True)
            for f in source.iterdir():
                if f.name=='PPTProofreader.dll':continue
                out=dest/f.name
                if not out.exists() or f.read_bytes()!=out.read_bytes():
                    import tempfile
                    with tempfile.NamedTemporaryFile(dir=dest,delete=False) as t:tmp=Path(t.name)
                    try:shutil.copyfile(f,tmp);os.replace(tmp,out)
                    finally:tmp.unlink(missing_ok=True)
        exe=dest/'FinalizeCourse.exe'
    if not exe.is_file():return
    for ext in EXTS:
        base=rf'Software\Classes\SystemFileAssociations\{ext}\shell\PPTChecker.Finalize'
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER,base) as k:
            winreg.SetValueEx(k,'MUIVerb',0,winreg.REG_SZ,'定稿并导出图片')
            winreg.SetValueEx(k,'MultiSelectModel',0,winreg.REG_SZ,'Single')
            with winreg.CreateKey(k,'command') as c:winreg.SetValueEx(c,'',0,winreg.REG_SZ,f'"{exe}" "%1"')


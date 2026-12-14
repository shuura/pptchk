"""Incremental updater for the installed app. No Office automation."""
import argparse
import getpass
import hashlib
import json
import os
from pathlib import Path, PureWindowsPath
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
from urllib.parse import urlsplit, quote
from urllib.request import Request, urlopen

APP = Path(__file__).resolve().parent
CONFIG = 'sync_config.json'
STATE = '.sync_state.json'
PPAM = 'PPTChecker.ppam'
LIMIT = 10_000_000


def load(path, default):
    try:
        return json.loads(path.read_bytes())
    except (OSError,ValueError):
        return default


def save(path, value):
    with tempfile.NamedTemporaryFile(dir=path.parent,delete=False) as f:
        f.write(json.dumps(value,ensure_ascii=False).encode())
    try:
        os.replace(f.name,path)
    finally:
        Path(f.name).unlink(missing_ok=True)


def valid_url(url):
    u = urlsplit(url)
    return bool(u.hostname and not u.username and not u.query and not u.fragment and
                (u.scheme=='https' or (u.scheme=='http' and u.hostname in ('127.0.0.1','localhost','::1'))))


def version(value):
    if not re.fullmatch(r'\d+(\.\d+){0,3}',value):
        raise ValueError('invalid runtime version')
    parts = list(map(int,value.split('.')))
    return parts+[0]*(4-len(parts))


def managed(app, name):
    if not (re.fullmatch(r'[A-Za-z_]\w*\.py',name) or name=='assets/小古文模板素材.pptx'
            or name.startswith('assets/board_library/')):
        raise ValueError('outside managed scope')
    for part in name.split('/'):
        if (not part or part.startswith('.') or part.endswith((' ','.')) or
            re.search(r'[\\:*?"<>|\x00-\x1f]',part) or PureWindowsPath(part).is_reserved()
            or part.lower() in (CONFIG,'runtime_version.txt','credential.bin','settings.json')):
            raise ValueError('unsafe file')
    target = app/name
    if target.resolve()!=target:
        raise ValueError('linked file')
    return target


def power_point_running():
    try:
        data = subprocess.check_output([str(Path(os.environ['SystemRoot'])/'System32/tasklist.exe'),
            '/FI','IMAGENAME eq POWERPNT.EXE','/FO','CSV','/NH'],timeout=10,
            creationflags=subprocess.CREATE_NO_WINDOW,stderr=subprocess.STDOUT)
        return not data.strip() or b'POWERPNT.EXE' in data.upper() or b'ERROR:' in data.upper()
    except (KeyError,OSError,subprocess.SubprocessError,AttributeError):
        return True


def replace_ppam(src,dst):
    dst.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=dst.parent,delete=False) as f:
        temp = Path(f.name)
    try:
        shutil.copyfile(src,temp)
        if power_point_running():
            raise PermissionError('PowerPoint running')
        os.replace(temp,dst)
        if os.name=='nt':
            Path(str(dst)+':Zone.Identifier').unlink(missing_ok=True)
    finally:
        temp.unlink(missing_ok=True)


def digest(path, cache, name):
    try:
        st = path.stat()
        stamp = [st.st_mtime_ns,st.st_size,st.st_ino]
        if name!=PPAM and cache.get(name,[])[:3]==stamp:
            return cache[name][3]
        sha = hashlib.sha256(path.read_bytes()).hexdigest()
        cache[name] = stamp+[sha]
        return sha
    except FileNotFoundError:
        return None


def fetch(url, timeout, size):
    with urlopen(url,timeout=timeout) as response:
        if not valid_url(response.geturl()):
            raise ValueError('insecure redirect')
        data = response.read(size+1)
    if len(data)>size:
        raise ValueError('response too large')
    return data


def apply(app, base, manifest, state, timeout, addin):
    if not isinstance(manifest['version'],str) or not manifest['version']:
        raise ValueError('missing version')
    files = manifest['files']
    tree = hashlib.sha256(json.dumps(files,sort_keys=True).encode()).hexdigest()
    if tree!=manifest['tree_hash'] or not files or sum(f['size'] for f in files)>=LIMIT:
        raise ValueError('invalid release')
    required = manifest['min_runtime_version']
    runtime = app.parent/'runtime/runtime_version.txt'
    local = runtime.read_text('utf-8-sig').strip() if runtime.exists() else '0'
    state.pop('error',None)
    state.update(locked_skipped=[],downloaded=[],deleted=[])
    if version(local)<version(required):
        state['upgrade_required'] = dict(minimum=required,url=manifest.get('runtime_download_url',''))
        return 'runtime_required'
    state.pop('upgrade_required',None)
    cache = state.setdefault('hash_cache',{})
    seen = set()
    targets = {}
    for f in files:
        name = f['path']
        if name.casefold() in seen or not 0 <= f['size'] < LIMIT or not re.fullmatch('[0-9a-f]{64}',f['sha256']):
            raise ValueError('invalid file')
        seen.add(name.casefold())
        if name==CONFIG:
            continue
        if name==PPAM:
            if manifest.get('ppam_path')!=PPAM:
                raise ValueError('invalid addin')
            targets[name] = addin
        else:
            targets[name] = managed(app,name)
    stale = {n:managed(app,n) for n in state.get('tracked',[])
             if n.casefold() not in seen and n not in (CONFIG,PPAM,'runtime_version.txt',STATE)}
    locked = state['locked_skipped']
    with tempfile.TemporaryDirectory(dir=app,prefix='.sync-stage-') as tmp:
        stage = Path(tmp)
        for f in files:
            name = f['path']
            if name not in targets:
                continue
            try:
                if digest(targets[name],cache,name)==f['sha256']:
                    continue
            except PermissionError:
                locked.append(name)
                continue
            data = fetch(base+'/files/'+quote(name),timeout,f['size'])
            if len(data)!=f['size'] or hashlib.sha256(data).hexdigest()!=f['sha256']:
                raise ValueError('download mismatch')
            if name.endswith('.py'):
                compile(data,name,'exec')
            elif name.endswith('.json'):
                json.loads(data)
            src = stage/name
            src.parent.mkdir(parents=True,exist_ok=True)
            src.write_bytes(data)
            state['downloaded'].append(name)
        for name in state['downloaded']:
            dst = targets[name]
            try:
                if name==PPAM:
                    replace_ppam(stage/name,dst)
                else:
                    dst.parent.mkdir(parents=True,exist_ok=True)
                    os.replace(stage/name,dst)
                cache.pop(name,None)
            except PermissionError:
                locked.append(name)
        for name,dst in stale.items():
            try:
                dst.unlink(missing_ok=True)
                cache.pop(name,None)
                state['deleted'].append(name)
            except PermissionError:
                locked.append(name)
    state['tracked'] = sorted((set(targets)-{PPAM}) | (set(stale)&set(locked)))
    if locked:
        return 'locked_skipped'
    state.update(version=manifest['version'],tree_hash=tree)
    return 'updated' if state['downloaded'] or state['deleted'] else 'up_to_date'


def sync(app, addin):
    cfg = load(app/CONFIG,{})
    state = load(app/STATE,{})
    timeout = max(1,min(float(cfg.get('timeout_seconds',5)),30))
    for url in cfg.get('urls',[]):
        try:
            base = url.rstrip('/')
            if not valid_url(base):
                continue
            manifest = json.loads(fetch(base+'/manifest.json',timeout,1_000_000))
            if not isinstance(manifest.get('files'),list):
                continue
            break
        except Exception:
            continue
    else:
        return {'status':'offline'}
    try:
        state['status'] = apply(app,base,manifest,state,timeout,addin)
        migrate = manifest.get('migrate_urls')
        if isinstance(migrate,list) and migrate and all(valid_url(u) for u in migrate):
            urls = list(dict.fromkeys(migrate+[base]))
            if cfg['urls']!=urls:
                save(app/CONFIG,dict(cfg,urls=urls))
    except Exception as exc:
        state.update(status='error',error=type(exc).__name__)
    save(app/STATE,state)
    try:
        report = {k:state.get(k,'') for k in ('version','status','tree_hash')}
        report.update(host=socket.gethostname(),user=getpass.getuser())
        req = Request(base+'/report',data=json.dumps(report).encode(),headers={'Content-Type':'application/json'})
        with urlopen(req,timeout=timeout):
            pass
    except Exception:
        pass
    return state


def sync_once(app=APP, addin=None, wait=2):
    # Kernel locks automatically expire when a process dies, even if the file remains.
    try:
        app = app.resolve()
        if app.name!='app' or not (app/CONFIG).is_file():
            return {'status':'disabled'}
        if addin is None:
            addin = Path(os.environ['APPDATA'])/'Microsoft/AddIns'/PPAM
        with (app/'.sync.lock').open('a+b') as lock:
            deadline = time.monotonic()+wait
            while True:
                try:
                    lock.seek(0)
                    if os.name=='nt':
                        import msvcrt
                        msvcrt.locking(lock.fileno(),msvcrt.LK_NBLCK,1)
                    else:
                        import fcntl
                        fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
                    break
                except OSError:
                    if time.monotonic()>=deadline:
                        return {'status':'busy'}
                    time.sleep(.1)
            return sync(app,addin)
    except Exception as exc:
        return {'status':'error','error':type(exc).__name__}


def background(root):
    if APP.name!='app':
        return
    def notify():
        from tkinter import messagebox
        import webbrowser
        info = load(APP/STATE,{}).get('upgrade_required')
        if info:
            msg = '新版校对助手需要运行环境 '+info['minimum']+' 或以上版本。请下载完整安装包，关闭助手和 PowerPoint 后覆盖安装。当前版本仍可使用。'
            url = info['url']
            if url.startswith('https://') and valid_url(url):
                if messagebox.askyesno('升级校对助手',msg+'\n现在打开下载页面吗？',parent=root):
                    webbrowser.open(url)
            else:
                messagebox.showinfo('升级校对助手',msg,parent=root)
    worker = threading.Thread(target=sync_once,daemon=True)
    worker.start()
    def poll():
        if worker.is_alive():
            root.after(500,poll)
        else:
            notify()
    poll()


if __name__=='__main__':
    parser = argparse.ArgumentParser()
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--once',action='store_true')
    mode.add_argument('--daemon',action='store_true')
    if parser.parse_args().daemon:
        while True:
            # Each check loads the latest updater.
            subprocess.run([sys.executable,str(APP/'cloud_sync.py'),'--once'])
            time.sleep(1800)
    else:
        result = sync_once()
        sys.exit(int(result['status']=='error'))

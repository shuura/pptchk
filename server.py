"""Single-instance update server. One lock covers snapshots and volume mutations."""
import hashlib
import hmac
import html
import io
import json
import os
import re
import shutil
import stat
import threading
import uuid
import zipfile
import zlib
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path, PureWindowsPath
from urllib.parse import unquote, urlsplit

LIMIT = 10_000_000
VOLUME = 50 * 1024**2
ID = re.compile('[0-9a-f]{32}')


def require(condition):
    if not condition:
        raise ValueError('invalid release')


def safe_path(name):
    require(isinstance(name, str) and len(name) <= 512)
    parts = name.split('/')
    require(len(parts) <= 24)
    for part in parts:
        require(part and not part.endswith((' ', '.')) and
                not re.search(r'[\\:*?"<>|\x00-\x1f]', part) and
                not PureWindowsPath(part).is_reserved() and len(part.encode()) <= 255)
    return name


def usage(data):
    size = allocated = count = 0
    for p in data.rglob('*'):
        n = p.stat().st_size if p.is_file() else 0
        size += n
        allocated += max(4096, (n + 4095) // 4096 * 4096)
        count += 1
    return size, allocated, count


def unpack(raw, stage, data):
    # Limit central directory objects before ZipFile builds its index.
    require(raw.count(b'PK\x01\x02') <= 2400)
    with zipfile.ZipFile(io.BytesIO(raw)) as archive:
        entries = {}
        seen = set()
        dirs = set()
        total = blocks = 0
        for item in archive.infolist():
            name = safe_path(item.orig_filename.removesuffix('/'))
            require(name.casefold() not in seen and not item.flag_bits & 1)
            seen.add(name.casefold())
            require(item.compress_type in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED))
            kind = stat.S_IFMT(item.external_attr >> 16)
            require(kind in (0, stat.S_IFDIR if item.is_dir() else stat.S_IFREG))
            total += item.file_size
            require(total < LIMIT)
            if item.is_dir():
                require(item.file_size == 0 and (name == 'payload' or name.startswith('payload/')))
                continue
            entries[name] = item
            dirs.update(Path(name).parents)
            blocks += (item.file_size + 4095) // 4096 * 4096
        require('manifest.json' in entries and entries['manifest.json'].file_size <= 1_000_000)
        manifest = json.loads(archive.read(entries['manifest.json']))
        require(isinstance(manifest, dict))
        version, files = manifest['version'], manifest['files']
        require(isinstance(version, str) and version.strip() and len(version) <= 128)
        version.encode()
        require(isinstance(files, list) and files)
        if 'tree_hash' in manifest:
            require(manifest['tree_hash'] == hashlib.sha256(
                json.dumps(files, sort_keys=True).encode()).hexdigest())
        expected = {}
        for f in files:
            require(isinstance(f, dict))
            key = 'payload/' + safe_path(f['path'])
            require(key not in expected and key in entries and type(f['size']) is int
                    and entries[key].file_size == f['size'])
            expected[key] = f['sha256']
        require(len(entries) == len(expected) + 1)

        # Include staging, directory blocks, and headroom for atomic status writes.
        _, used, count = usage(data)
        need = blocks + 4096 * len(dirs)
        if (used + need > VOLUME - 2*1024**2 or count + len(entries) + len(dirs) > 9900
                or shutil.disk_usage(data).free < need + 2*1024**2):
            raise OSError('volume capacity')
        for name, item in entries.items():
            dest = stage/name
            dest.parent.mkdir(parents=True, exist_ok=True)
            digest = hashlib.sha256()
            written = 0
            with archive.open(item) as src, dest.open('xb') as out:
                while chunk := src.read(65536):
                    written += len(chunk)
                    require(written <= item.file_size)
                    digest.update(chunk)
                    out.write(chunk)
            require(written == item.file_size)
            if name in expected:
                require(digest.hexdigest() == expected[name])


class Releases:
    def __init__(self, root, data):
        self.root, self.data = root, data
        self.base = data/'releases'
        self.base.mkdir(parents=True, exist_ok=True)
        self.pointer = data/'current.json'
        self.cleanup(self.history())
        self.active()

    def history(self):
        if not self.pointer.exists():
            return []
        state = json.loads(self.pointer.read_bytes())
        ids = [state['current'], *state['history']]
        require(all(ID.fullmatch(i) for i in ids))
        return ids

    def cleanup(self, ids):
        for p in self.base.iterdir():
            if p.name not in ids and ID.fullmatch(p.name.removeprefix('.staging-')):
                shutil.rmtree(p)

    def read(self, directory):
        return json.loads((directory/'manifest.json').read_bytes())

    def active(self):
        ids = self.history()
        directory = self.base/ids[0] if ids else self.root
        return self.read(directory), directory/'payload'

    def status(self):
        ids = self.history()
        kept = [dict(id=i, version=self.read(self.base/i)['version']) for i in ids]
        m = self.read(self.base/ids[0] if ids else self.root)
        return dict(ok=True, version=m['version'], source='data' if ids else 'bundled',
                    files_count=len(m['files']), releases=kept, kept_releases=len(ids),
                    data_bytes=usage(self.data)[0])

    def switch(self, ids):
        tmp = self.pointer.with_suffix('.tmp')
        try:
            with tmp.open('w', encoding='utf8') as out:
                json.dump(dict(current=ids[0], history=ids[1:]), out)
                out.flush()
                os.fsync(out.fileno())
            os.replace(tmp, self.pointer)
        finally:
            tmp.unlink(missing_ok=True)

    def publish(self, raw):
        old = self.history()
        self.cleanup(old)
        rid = uuid.uuid4().hex
        stage = self.base/('.staging-' + rid)
        stage.mkdir()
        try:
            unpack(raw, stage, self.data)
            stage.rename(self.base/rid)
            self.switch([rid, *old[:2]])
        finally:
            self.cleanup(self.history())
        return self.status()

    def rollback(self, raw):
        body = json.loads(raw or b'{}')
        require(isinstance(body, dict) and set(body) <= {'version'})
        ids = self.history()
        if 'version' in body:
            require(isinstance(body['version'], str) and body['version'])
            matches = [i for i in ids if self.read(self.base/i)['version'] == body['version']]
        else:
            matches = ids[1:]
        if not matches:
            return None
        target = matches[0]
        self.switch([target, *(i for i in ids if i != target)])
        return self.status()


def make_server(address, root, data):
    releases = Releases(root, data)
    publisher = os.getenv('PUBLISH_TOKEN', '').strip()
    uploads = threading.Lock()
    db = data/'clients_status.json'
    clients = json.loads(db.read_bytes()) if db.exists() else {}
    lock = threading.Lock()
    token = os.getenv('DASHBOARD_TOKEN')
    fields = ('host','user','version','status','tree_hash')

    class Handler(BaseHTTPRequestHandler):
        def setup(self):
            super().setup()
            self.connection.settimeout(15)

        def send(self, value, mime='application/json', status=200):
            if isinstance(value,str):
                value = value.encode()
            if not isinstance(value,bytes):
                value = json.dumps(value,ensure_ascii=False).encode()
            self.send_response(status)
            self.send_header('Content-Type',mime)
            self.send_header('Cache-Control','no-store')
            self.send_header('Content-Length',str(len(value)))
            self.end_headers()
            self.wfile.write(value)

        def authorized(self, *tokens):
            header = self.headers.get('Authorization', '').encode()
            return any(t and hmac.compare_digest(header, ('Bearer '+t).encode()) for t in tokens)

        def do_GET(self):
            path = unquote(urlsplit(self.path).path)
            content = None
            with lock:
                if path == '/admin/releases':
                    if not self.authorized(publisher, token):
                        result = None
                    else:
                        result = releases.status()
                else:
                    manifest, payload = releases.active()
                    if path.startswith('/files/'):
                        name = path[7:]
                        if any(name == f['path'] for f in manifest['files']):
                            target = (payload/name).resolve()
                            if target.is_relative_to(payload.resolve()) and target.is_file():
                                content = target.read_bytes()
            if path == '/admin/releases':
                if result is None:
                    return self.send_error(401)
                return self.send(result)
            if path == '/healthz':
                return self.send({'version':manifest['version']})
            if path == '/manifest.json':
                return self.send(manifest)
            if content is not None:
                return self.send(content, 'application/octet-stream')
            if path not in ('/','/clients'):
                return self.send_error(404)
            if token and not self.authorized(token):
                return self.send_error(401)
            with lock:
                rows = sorted(clients.values(),key=lambda r:r['seen'],reverse=True)
            if path == '/clients':
                return self.send({'version':manifest['version'],'clients':rows})
            table = ''.join('<tr>'+''.join('<td>'+html.escape(r[k])+'</td>'
                            for k in (*fields,'seen'))+'</tr>' for r in rows)
            return self.send('<!doctype html><meta charset=utf-8><title>PPT 校对助手</title>'
                '<style>body{font:16px system-ui;margin:4%;color:#123}td,th{padding:10px;'
                'border-bottom:1px solid #ddd;text-align:left}td:nth-child(5){max-width:12ch;'
                'overflow:hidden;text-overflow:ellipsis}</style><h2>PPT 校对助手 · '+
                html.escape(manifest['version'])+'</h2><table><tr><th>机器<th>用户<th>版本'
                '<th>状态<th>内容摘要<th>最近上报 (UTC)</tr>'+table+'</table>', 'text/html; charset=utf-8')

        def admin(self):
            if not publisher:
                return self.send({'error':'PUBLISH_TOKEN not configured'}, status=503)
            if not self.authorized(publisher):
                return self.send({'error':'unauthorized'}, status=401)
            publish = self.path == '/admin/publish'
            try:
                lengths = self.headers.get_all('Content-Length', [])
                require(len(lengths) <= 1 and 'Transfer-Encoding' not in self.headers)
                size = int(lengths[0]) if lengths else 0
                if not 0 <= size < (LIMIT if publish else 4097):
                    return self.send({'error':'invalid body size'}, status=413)
                # Bound memory even if several authenticated writers race.
                with uploads:
                    raw = self.rfile.read(size)
                    require(len(raw) == size)
                    with lock:
                        result = releases.publish(raw) if publish else releases.rollback(raw)
            except (ValueError, TypeError, KeyError, RecursionError, OverflowError,
                    zipfile.BadZipFile, NotImplementedError, EOFError, zlib.error):
                return self.send({'error':'invalid archive, manifest or request'}, status=400)
            except OSError:
                return self.send({'error':'storage unavailable, check status'}, status=507)
            if result is None:
                return self.send({'error':'release not retained'}, status=404)
            self.send(result)

        def do_POST(self):
            if self.path in ('/admin/publish', '/admin/rollback'):
                return self.admin()
            if self.path != '/report':
                return self.send_error(404)
            try:
                size = int(self.headers.get('Content-Length','0'))
                if not 0 < size <= 4096:
                    return self.send_error(413)
                obj = json.loads(self.rfile.read(size))
                row = {k:str(obj[k])[:96] for k in fields}
                ''.join(row.values()).encode()
            except (KeyError,TypeError,ValueError):
                return self.send_error(400)
            row['seen'] = datetime.now(timezone.utc).isoformat(timespec='seconds')
            with lock:
                clients[json.dumps([row['host'],row['user']], ensure_ascii=False)] = row
                if len(clients)>2000:
                    del clients[min(clients,key=lambda k:clients[k]['seen'])]
                tmp = db.with_suffix('.tmp')
                # Bound both the database and its atomic replacement on the volume.
                encoded = json.dumps(clients,ensure_ascii=False).encode()
                if len(encoded) > 1_000_000:
                    oldest = sorted(clients, key=lambda k: clients[k]['seen'])
                    for key in oldest[:max(1, len(oldest)//10)]:
                        del clients[key]
                    encoded = json.dumps(clients,ensure_ascii=False).encode()
                tmp.write_bytes(encoded)
                tmp.replace(db)
            self.send({'ok':True})

    return ThreadingHTTPServer(address,Handler)


if __name__ == '__main__':
    with make_server((os.getenv('HOST','0.0.0.0'),int(os.getenv('PORT','8080'))),
                     Path(os.getenv('APP_DIR',Path(__file__).parent)),
                     Path(os.getenv('DATA_DIR','/data'))) as server:
        server.serve_forever()

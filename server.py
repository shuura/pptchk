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
import time
import uuid
import zipfile
import zlib
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path, PureWindowsPath
from urllib.parse import parse_qs, unquote, urlsplit

LIMIT = 10_000_000
CHUNK_LIMIT = 900_000
VOLUME = 50 * 1024**2
ID = re.compile('[0-9a-f]{32}')


def require(condition):
    if not condition:
        raise ValueError('invalid release')


DER_SHA256_PREFIX = bytes.fromhex('3031300d060960864801650304020105000420')


def rsa_key(key):
    require(key['alg'] == 'RSA-2048-SHA256' and key['e'] == 65537 and type(key['e']) is int)
    require(re.fullmatch(r'[A-Za-z0-9_.-]{1,128}', key['key_id']))
    require(re.fullmatch(r'[89a-fA-F][0-9a-fA-F]{511}', key['n_hex']))
    n = int(key['n_hex'], 16)
    require(n % 2 == 1)
    return key['key_id'], n, key['e']


def encoded_message(n, method, path, timestamp, nonce, body):
    body_sha256 = hashlib.sha256(body).hexdigest()
    canonical = f"{method}\n{path}\n{timestamp}\n{nonce}\n{body_sha256}".encode("utf-8")
    der_digest = DER_SHA256_PREFIX + hashlib.sha256(canonical).digest()
    k = (n.bit_length() + 7) // 8
    return b"\x00\x01" + b"\xff" * (k - 3 - len(der_digest)) + b"\x00" + der_digest


class PublishAuth:
    def __init__(self, root, data):
        self.lock = threading.Lock()
        self.cache = data/'publish_nonces.json'
        self.used = json.loads(self.cache.read_bytes()) if self.cache.exists() else {}
        try:
            key = json.loads((root/'publish_public_key.json').read_bytes())
            require(set(key) == {'alg', 'key_id', 'n_hex', 'e'})
            self.public = rsa_key(key)
        except (OSError, ValueError, TypeError, KeyError, RecursionError):
            self.public = None

    def signature(self, headers):
        if not self.public:
            return None
        key_id, n, e = self.public
        values = [headers.get_all('X-Publish-' + h, [])
                  for h in ('KeyId', 'Timestamp', 'Nonce', 'Signature')]
        if any(len(v) != 1 for v in values):
            return None
        kid, stamp, nonce, sig = (v[0] for v in values)
        if (kid != key_id or not re.fullmatch('[0-9]{1,12}', stamp)
                or abs(time.time() - int(stamp)) > 300
                or not re.fullmatch('[!-~]{1,256}', nonce)
                or not re.fullmatch('[0-9a-fA-F]{512}', sig) or int(sig, 16) >= n):
            return None
        return stamp, nonce, int(sig, 16)

    def verify(self, signature, method, path, body):
        if not signature:
            return False
        stamp, nonce, sig = signature
        _, n, e = self.public
        expected = encoded_message(n, method, path, stamp, nonce, body)
        if not hmac.compare_digest(pow(sig, e, n).to_bytes(len(expected), 'big'), expected):
            return False
        # Serialize nonce consumption across GET and POST, including server restarts.
        with self.lock:
            now = time.time()
            if abs(now - int(stamp)) > 300:
                return False
            active = {k:v for k,v in self.used.items() if now - v <= 600}
            if nonce in active:
                return False
            active[nonce] = now
            tmp = self.cache.with_suffix('.tmp')
            tmp.write_bytes(json.dumps(active).encode())
            tmp.replace(self.cache)
            self.used = active
            return True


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
        self.chunks = data/'chunks'
        self.chunks.mkdir(parents=True, exist_ok=True)
        self.pointer = data/'current.json'
        self.cleanup(self.history())
        self.cleanup_chunks(0)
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

    def cleanup_chunks(self, max_age=600):
        now = time.time()
        for p in self.chunks.iterdir():
            if p.is_file() and (max_age <= 0 or now - p.stat().st_mtime > max_age):
                p.unlink(missing_ok=True)

    def append_chunk(self, uid, index, raw):
        require(ID.fullmatch(uid or '') and 0 <= index <= 64 and 0 < len(raw) <= CHUNK_LIMIT)
        self.cleanup_chunks()
        part = self.chunks / f'{uid}.part'
        meta = self.chunks / f'{uid}.json'
        if index == 0:
            part.unlink(missing_ok=True)
            meta.unlink(missing_ok=True)
            expected = 0
            total = 0
        else:
            require(part.is_file() and meta.is_file())
            state = json.loads(meta.read_bytes())
            expected = state['next']
            total = state['size']
            require(part.stat().st_size == total)
        require(index == expected and total + len(raw) < LIMIT)
        _, used, count = usage(self.data)
        if (used + len(raw) + 8192 > VOLUME - 2*1024**2 or count + 4 > 9900
                or shutil.disk_usage(self.data).free < len(raw) + 2*1024**2):
            raise OSError('volume capacity')
        with part.open('ab' if index else 'wb') as out:
            out.write(raw)
        total += len(raw)
        tmp = meta.with_suffix('.tmp')
        tmp.write_bytes(json.dumps({'next': index + 1, 'size': total}).encode())
        tmp.replace(meta)
        return {'ok': True, 'id': uid, 'next': index + 1, 'received_bytes': total}

    def commit_chunks(self, raw):
        body = json.loads(raw or b'{}')
        require(isinstance(body, dict) and set(body) == {'id', 'chunks', 'size', 'sha256'})
        uid, chunks, size, sha = body['id'], body['chunks'], body['size'], body['sha256']
        require(ID.fullmatch(uid or '') and type(chunks) is int and 1 <= chunks <= 65
                and type(size) is int and 0 < size < LIMIT
                and isinstance(sha, str) and re.fullmatch('[0-9a-f]{64}', sha))
        self.cleanup_chunks()
        part = self.chunks / f'{uid}.part'
        meta = self.chunks / f'{uid}.json'
        require(part.is_file() and meta.is_file())
        try:
            state = json.loads(meta.read_bytes())
            require(state['next'] == chunks and state['size'] == size and part.stat().st_size == size)
            archive = part.read_bytes()
            require(len(archive) == size and hashlib.sha256(archive).hexdigest() == sha)
        finally:
            part.unlink(missing_ok=True)
            meta.unlink(missing_ok=True)
        return self.publish(archive)

    def read(self, directory):
        return json.loads((directory/'manifest.json').read_bytes())

    def active(self):
        ids = self.history()
        directory = self.base/ids[0] if ids else self.root
        return self.read(directory), directory/'payload'

    def status(self):
        ids = self.history()
        kept = [dict(version=self.read(self.base/i)['version']) for i in ids]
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
    auth = PublishAuth(root, data)
    uploads = threading.Lock()
    db = data/'clients_status.json'
    clients = json.loads(db.read_bytes()) if db.exists() else {}
    lock = threading.Lock()
    token = os.getenv('DASHBOARD_TOKEN', '').strip()
    fields = ('host','user','version','status')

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
            if path in ('/', '/clients', '/admin/releases') and token and not self.authorized(token):
                if (self.headers.get('Content-Length', '0') != '0' or 'Transfer-Encoding' in self.headers
                        or not auth.verify(auth.signature(self.headers), 'GET', self.path, b'')):
                    return self.send_error(401)
            content = None
            with lock:
                if path == '/admin/releases':
                    result = releases.status()
                else:
                    manifest, payload = releases.active()
                    if path.startswith('/files/'):
                        name = path[7:]
                        if any(name == f['path'] for f in manifest['files']):
                            target = (payload/name).resolve()
                            if target.is_relative_to(payload.resolve()) and target.is_file():
                                content = target.read_bytes()
                    elif path in ('/', '/clients'):
                        rows = [{k:r[k] for k in fields} for r in
                                sorted(clients.values(), key=lambda r:r['seen'], reverse=True)]
                        if path == '/':
                            versions = '、'.join(r['version'] for r in releases.status()['releases'])
            if path == '/admin/releases':
                return self.send(result)
            if path == '/healthz':
                return self.send({'version':manifest['version']})
            if path == '/manifest.json':
                return self.send(manifest)
            if content is not None:
                return self.send(content, 'application/octet-stream')
            if path not in ('/','/clients'):
                return self.send_error(404)
            if path == '/clients':
                return self.send({'version':manifest['version'],'clients':rows})
            table = ''.join('<tr>'+''.join('<td>'+html.escape(r[k])+'</td>'
                            for k in fields)+'</tr>' for r in rows)
            return self.send('<!doctype html><meta charset=utf-8><title>PPT 校对助手</title>'
                '<style>body{font:16px system-ui;margin:4%;color:#123}td,th{padding:10px;'
                'border-bottom:1px solid #ddd;text-align:left}</style><h2>PPT 校对助手 · '+
                html.escape(manifest['version'])+'</h2><p>保留版本 '+html.escape(versions or '无')+'</p><table><tr><th>机器<th>用户<th>版本'
                '<th>状态</tr>'+table+'</table>', 'text/html; charset=utf-8')

        def admin(self):
            if not auth.public and not publisher:
                return self.send({'error':'publishing unavailable'}, status=503)
            bearer = self.authorized(publisher)
            signature = auth.signature(self.headers)
            if not bearer and not signature:
                return self.send({'error':'unauthorized'}, status=401)
            parsed = urlsplit(self.path)
            route = parsed.path
            max_body = (LIMIT if route == '/admin/publish'
                        else (CHUNK_LIMIT + 1 if route == '/admin/publish/chunk' else 4097))
            try:
                lengths = self.headers.get_all('Content-Length', [])
                require(len(lengths) <= 1 and 'Transfer-Encoding' not in self.headers)
                size = int(lengths[0]) if lengths else 0
                if not 0 <= size < max_body:
                    return self.send({'error':'invalid body size'}, status=413)
                # Bound memory even if several authenticated writers race.
                with uploads:
                    raw = self.rfile.read(size)
                    require(len(raw) == size)
                    if not bearer and not auth.verify(signature, 'POST', self.path, raw):
                        return self.send({'error':'unauthorized'}, status=401)
                    with lock:
                        if route == '/admin/publish':
                            result = releases.publish(raw)
                        elif route == '/admin/publish/chunk':
                            qs = parse_qs(parsed.query, strict_parsing=True)
                            require(set(qs) == {'id', 'index'} and len(qs['id']) == 1 and len(qs['index']) == 1
                                    and re.fullmatch('[0-9]{1,2}', qs['index'][0]))
                            result = releases.append_chunk(qs['id'][0], int(qs['index'][0]), raw)
                        elif route == '/admin/publish/commit':
                            require(not parsed.query)
                            result = releases.commit_chunks(raw)
                        else:
                            require(not parsed.query)
                            result = releases.rollback(raw)
            except (ValueError, TypeError, KeyError, RecursionError, OverflowError,
                    zipfile.BadZipFile, NotImplementedError, EOFError, zlib.error):
                return self.send({'error':'invalid archive, manifest or request'}, status=400)
            except OSError:
                return self.send({'error':'storage unavailable, check status'}, status=507)
            if result is None:
                return self.send({'error':'release not retained'}, status=404)
            self.send(result)

        def do_POST(self):
            route = urlsplit(self.path).path
            if route in ('/admin/publish', '/admin/publish/chunk', '/admin/publish/commit', '/admin/rollback'):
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

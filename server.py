"""Immutable release and a single-writer client dashboard."""
import hmac
import html
import json
import os
import threading
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlsplit


def make_server(address, root, data):
    manifest = json.loads((root/'manifest.json').read_bytes())
    payload = (root/'payload').resolve()
    files = {f['path'] for f in manifest['files']}
    data.mkdir(parents=True, exist_ok=True)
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

        def do_GET(self):
            path = unquote(urlsplit(self.path).path)
            if path == '/healthz':
                return self.send({'version':manifest['version']})
            if path == '/manifest.json':
                return self.send(manifest)
            if path.startswith('/files/'):
                name = path[7:]
                if name in files and '\\' not in name and '..' not in name.split('/'):
                    target = (payload/name).resolve()
                    if target.is_relative_to(payload) and target.is_file():
                        return self.send(target.read_bytes(),'application/octet-stream')
            if path not in ('/','/clients'):
                return self.send_error(404)
            if token and not hmac.compare_digest(self.headers.get('Authorization','').encode(),
                                                 ('Bearer '+token).encode()):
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

        def do_POST(self):
            if self.path != '/report':
                return self.send_error(404)
            try:
                size = int(self.headers.get('Content-Length','0'))
                if not 0 < size <= 4096:
                    return self.send_error(413)
                obj = json.loads(self.rfile.read(size))
                row = {k:str(obj[k])[:96] for k in fields}
            except (KeyError,TypeError,ValueError):
                return self.send_error(400)
            row['seen'] = datetime.now(timezone.utc).isoformat(timespec='seconds')
            with lock:
                clients[json.dumps([row['host'],row['user']])] = row
                if len(clients)>2000:
                    del clients[min(clients,key=lambda k:clients[k]['seen'])]
                tmp = db.with_suffix('.tmp')
                tmp.write_text(json.dumps(clients,ensure_ascii=False),'utf-8')
                tmp.replace(db)
            self.send({'ok':True})

    return ThreadingHTTPServer(address,Handler)


if __name__ == '__main__':
    with make_server((os.getenv('HOST','0.0.0.0'),int(os.getenv('PORT','8080'))),
                     Path(os.getenv('APP_DIR',Path(__file__).parent)),
                     Path(os.getenv('DATA_DIR','/data'))) as server:
        server.serve_forever()

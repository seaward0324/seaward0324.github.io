import http.server, subprocess, tempfile, threading, os, sys
HERE = os.path.dirname(os.path.abspath(__file__)); APP = os.path.join(HERE, '..')
DB = os.path.join(HERE, 'db.json'); lock = threading.Lock()
class H(http.server.BaseHTTPRequestHandler):
    def send(self, body, kind):
        self.send_response(200); self.send_header('Content-Type', kind); self.send_header('Cache-Control', 'no-store'); self.send_header('Content-Length', str(len(body))); self.end_headers(); self.wfile.write(body)
    def do_GET(self):
        if self.path.split('?')[0] == '/': return self.send(open(os.path.join(APP, 'index.html'), 'rb').read(), 'text/html; charset=utf-8')
        self.send_error(404)
    def do_POST(self):
        body = self.rfile.read(int(self.headers['Content-Length']))
        with lock, tempfile.NamedTemporaryFile(delete=False) as f:
            f.write(body); f.close()
            r = subprocess.run(['osascript', '-l', 'JavaScript', os.path.join(HERE, 'harness.js'), os.path.join(APP, 'Code.gs'), DB, f.name], capture_output=True)
            os.unlink(f.name)
        if r.returncode: sys.stderr.write(r.stderr.decode()); return self.send_error(500)
        self.send(r.stdout.strip(), 'application/json')
    def log_message(self, *a): pass
http.server.ThreadingHTTPServer(('127.0.0.1', 8765), H).serve_forever()

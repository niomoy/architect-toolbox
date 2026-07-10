"""本地 HTTP 服务器 — 禁用缓存"""
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

class NoCacheHandler(SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
        self.send_header('Pragma', 'no-cache')
        self.send_header('Expires', '0')
        super().end_headers()

if __name__ == '__main__':
    print('Architect Tools: http://localhost:8080')
    ThreadingHTTPServer(('', 8080), NoCacheHandler).serve_forever()

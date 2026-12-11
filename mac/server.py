#!/usr/bin/env python3
import http.server
import os
import ssl
import sys

PORT = 3456
DIR = os.path.dirname(os.path.abspath(__file__))
CERT = os.path.join(DIR, "certs", "localhost.crt")
KEY = os.path.join(DIR, "certs", "localhost.key")

class Handler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=DIR, **kwargs)

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        self.send_header("Access-Control-Allow-Origin", "*")
        super().end_headers()

if not (os.path.exists(CERT) and os.path.exists(KEY)):
    print("SSL certificate not found. Please run Install-Mac.command first.")
    sys.exit(1)

httpd = http.server.ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
ctx.load_cert_chain(certfile=CERT, keyfile=KEY)
httpd.socket = ctx.wrap_socket(httpd.socket, server_side=True)
print(f"E.C.THOEURN-Q-FORMAT server running at https://localhost:{PORT}/taskpane.html")
print("Keep this window open while using the Add-in in Microsoft Word for Mac.")
httpd.serve_forever()

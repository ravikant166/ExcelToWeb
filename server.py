import http.server
import ssl
import json

class UpdateHandler(http.server.SimpleHTTPRequestHandler):
    def do_POST(self):
        if self.path == '/save-html':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data)
            
            # Save the received HTML to a fixed file name
            with open("dashboard.html", "w", encoding="utf-8") as f:
                f.write(data['html'])
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*') # Allow the add-in to talk to the server
            self.end_headers()
            self.wfile.write(json.dumps({"status": "success"}).encode())
        else:
            self.send_error(404)

# Server setup
server_address = ('localhost', 3000)
httpd = http.server.HTTPServer(server_address, UpdateHandler)

context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
context.load_cert_chain(certfile='cert.pem', keyfile='key.pem')
httpd.socket = context.wrap_socket(httpd.socket, server_side=True)

print("🚀 Server running at https://localhost:3000")
print("📁 Updates will save to: dashboard.html")
httpd.serve_forever()
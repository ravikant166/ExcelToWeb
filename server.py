import http.server
import ssl

# Define server address and port
server_address = ('localhost', 3000)

# Create the server
httpd = http.server.HTTPServer(server_address, http.server.SimpleHTTPRequestHandler)

# Create a modern SSL context
# PROTOCOL_TLS_SERVER is the modern standard for servers
context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)

# Load your newly generated certificate and key
try:
    context.load_cert_chain(certfile='cert.pem', keyfile='key.pem')
except FileNotFoundError:
    print("Error: cert.pem or key.pem not found. Did you run the openssl command?")
    exit()

# Wrap the socket using the context
httpd.socket = context.wrap_socket(httpd.socket, server_side=True)

print("🚀 Server running at https://localhost:3000")
print("👉 Important: Visit https://localhost:3000 in your browser and 'Accept Risk' first!")

try:
    httpd.serve_forever()
except KeyboardInterrupt:
    print("\nShutting down server...")
    httpd.server_close()
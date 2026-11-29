import os
import sys
import json
import socket
import webbrowser
import subprocess
import tempfile
from urllib.parse import urlsplit
from http.server import HTTPServer, SimpleHTTPRequestHandler

PORT = 5050
HOST = "localhost"

def is_port_in_use(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        return s.connect_ex((HOST, port)) == 0

class ExpensoSetupHandler(SimpleHTTPRequestHandler):
    def do_GET(self):
        if self.path in ["/", "/index.html", "/setup"]:
            self.serve_setup_wizard()
        elif self.path == "/api/config":
            self.serve_current_config()
        elif self.path in ("/api/download-tracker", "/api/download-tracker?mode=blank"):
            self.serve_download_tracker()
        elif self.path in ("/preview_expenso_web_app.html", "/assets/expenso_app_icon.svg",
                           "/assets/expenso_app_icon.png", "/assets/expenso_app_icon.jpg"):
            super().do_GET()
        else:
            self.send_error(404)

    def do_HEAD(self):
        self.send_error(405)

    def serve_download_tracker(self):
        project_dir = os.path.dirname(os.path.abspath(__file__))
        name = "Expenso_New_Tracker.xlsx" if self.path.endswith("?mode=blank") else "Expenso_Master_Tracker.xlsx"
        file_path = os.path.join(project_dir, name)
        if not os.path.exists(file_path):
            self.send_error(404, "Expenso_Master_Tracker.xlsx not found")
            return
        
        with open(file_path, "rb") as f:
            content = f.read()
        
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{name}"')
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def serve_setup_wizard(self):
        html_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "setup_wizard.html")
        if not os.path.exists(html_file):
            self.send_error(404, "setup_wizard.html not found")
            return
        
        with open(html_file, "rb") as f:
            content = f.read()
        
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def serve_current_config(self):
        config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "expenso_config.json")
        data = {}
        if os.path.exists(config_path):
            try:
                with open(config_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception as e:
                data = {"error": str(e)}
        
        response_body = json.dumps(data, indent=2).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(response_body)))
        self.end_headers()
        self.wfile.write(response_body)

    def do_POST(self):
        if self.path == "/api/save-and-generate":
            self.handle_save_and_generate()
        else:
            self.send_error(404, "Unknown endpoint")

    def handle_save_and_generate(self):
        origin = self.headers.get("Origin")
        host = self.headers.get("Host", "")
        expected = ("localhost", "127.0.0.1")
        if host.split(":")[0] not in expected or (origin and urlsplit(origin).netloc != host):
            self.send_error(403)
            return
        if self.headers.get_content_type() != "application/json":
            self.send_error(415)
            return
        length = self.headers.get("Content-Length", "")
        if not length.isdecimal() or not 0 < int(length) <= 1_000_000:
            self.send_error(400)
            return
        content_length = int(length)
        post_data = self.rfile.read(content_length)
        
        try:
            payload = json.loads(post_data.decode("utf-8"))
            config = payload.get("config", {})
            mode = payload.get("mode", "populated")
            
            project_dir = os.path.dirname(os.path.abspath(__file__))
            config_file = os.path.join(project_dir, "expenso_config.json")
            
            if not isinstance(config, dict) or mode not in ("blank", "populated"):
                raise ValueError("Invalid setup configuration")
            # Execute generate_tracker.py
            py_bin = sys.executable
            venv_py = os.path.join(project_dir, ".venv", "Scripts", "python.exe")
            if os.path.exists(venv_py):
                py_bin = venv_py
            cmd = [py_bin, os.path.join(project_dir, "generate_tracker.py")]
            if mode == "blank":
                cmd.extend(["--blank", "--target", "Expenso_New_Tracker.xlsx"])
                target_file = "Expenso_New_Tracker.xlsx"
            else:
                cmd.append("--populated")
                target_file = "Expenso_Master_Tracker.xlsx"
            
            with tempfile.TemporaryDirectory(dir=project_dir) as temporary:
                staged_config = os.path.join(temporary, "expenso_config.json")
                with open(staged_config, "w", encoding="utf-8") as f:
                    json.dump(config, f, indent=2, ensure_ascii=False)
                process = subprocess.run(
                    [*cmd, "--config", staged_config], cwd=project_dir, capture_output=True,
                    encoding="utf-8", errors="replace", timeout=60,
                    env={**os.environ, "PYTHONUTF8": "1"},
                )
                if process.returncode == 0:
                    os.replace(staged_config, config_file)
            
            if process.returncode == 0:
                resp = {
                    "status": "success",
                    "target_file": target_file,
                    "download_url": "/api/download-tracker?mode=blank" if mode == "blank" else "/api/download-tracker",
                    "mode": mode,
                    "message": f"Successfully compiled {target_file}"
                }
                status_code = 200
            else:
                resp = {
                    "status": "error",
                    "error": process.stderr or process.stdout or "Generation failed"
                }
                status_code = 500
        except Exception as e:
            resp = {
                "status": "error",
                "error": str(e)
            }
            status_code = 500
            
        response_body = json.dumps(resp).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(response_body)))
        self.end_headers()
        self.wfile.write(response_body)

    def log_message(self, format, *args):
        # Clean logging format
        sys.stderr.write(f"⚡ [Expenso Setup Server] {self.address_string()} - {format % args}\n")

def main():
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    port = PORT
    while is_port_in_use(port) and port < 5060:
        port += 1
    
    server_address = (HOST, port)
    httpd = HTTPServer(server_address, ExpensoSetupHandler)
    url = f"http://{HOST}:{port}"
    
    print("=" * 60)
    print("💳 EXPENSO — THE EXPENSE TRACKER: SETUP WIZARD SERVER")
    print("=" * 60)
    print(f"Server is running live at: {url}")
    print("Opening setup wizard in your default browser...")
    print("Press Ctrl + C in this terminal to stop the server anytime.")
    print("=" * 60)
    
    try:
        webbrowser.open(url)
    except Exception:
        pass
        
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n🛑 Expenso Setup Wizard server stopped. Goodbye!")
        httpd.server_close()

if __name__ == "__main__":
    main()

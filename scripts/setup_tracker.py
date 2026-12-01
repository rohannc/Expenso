"""Launch the local Expenso setup wizard or generate a tracker from JSON."""

import argparse
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, HTTPServer
import json
from pathlib import Path
import webbrowser

from tracker_workbook import ROOT, generate_tracker


WIZARD = Path(__file__).with_name("setup_wizard.html")
DOWNLOAD_NAME = "Expenso_New_Tracker.xlsx"
XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_REQUEST_BYTES = 1024 * 1024


class SetupHandler(BaseHTTPRequestHandler):
    def permitted(self):
        host = f"127.0.0.1:{self.server.server_port}"
        origin = self.headers.get("Origin")
        allowed = self.headers.get("Host") == host and (not origin or origin == f"http://{host}")
        if not allowed:
            self.send_error(HTTPStatus.FORBIDDEN)
        return allowed

    def respond(self, body, content_type, *, status=HTTPStatus.OK, download=False):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Content-Security-Policy",
                         "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; "
                         "img-src 'self'; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'none'")
        if download:
            self.send_header("Content-Disposition", f'attachment; filename="{DOWNLOAD_NAME}"')
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if not self.permitted():
            return
        if self.path == "/":
            self.respond(WIZARD.read_bytes(), "text/html; charset=utf-8")
        elif self.path == "/icon.png":
            self.respond((ROOT / "assets" / "expenso_app_icon.png").read_bytes(), "image/png")
        else:
            self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self):
        if not self.permitted():
            return
        if self.path != "/generate":
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        if self.headers.get_content_type() != "application/json":
            self.send_error(HTTPStatus.UNSUPPORTED_MEDIA_TYPE)
            return
        length = self.headers.get("Content-Length", "")
        if not length.isdecimal() or len(length) > 7 or not 0 < int(length) <= MAX_REQUEST_BYTES:
            self.send_error(HTTPStatus.BAD_REQUEST, "Invalid setup request size")
            return
        try:
            payload = json.loads(self.rfile.read(int(length)))
            workbook = generate_tracker(payload)
        except ValueError as error:
            self.respond(json.dumps({"error": str(error)}).encode(), "application/json", status=HTTPStatus.BAD_REQUEST)
            return
        self.respond(workbook, XLSX_TYPE, download=True)


def save_new_workbook(config_path, output):
    output = Path(output)
    if output.suffix.casefold() != ".xlsx":
        raise ValueError("The output filename must end in .xlsx.")
    if output.name.casefold() in {"expenso_master_tracker.xlsx", "expenso_starter.xlsx"}:
        raise ValueError("Choose a new filename for the generated tracker.")
    config = json.loads(Path(config_path).read_text(encoding="utf-8-sig"))
    workbook = generate_tracker(config)
    output.parent.mkdir(parents=True, exist_ok=True)
    file = output.open("xb")
    try:
        with file:
            file.write(workbook)
    except OSError:
        output.unlink(missing_ok=True)
        raise
    return output


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, help="Generate from a local JSON file using the same wizard inputs.")
    parser.add_argument("--output", type=Path, help="Destination for JSON generation. It must be a new filename.")
    parser.add_argument("--no-browser", action="store_true", help="Print the wizard URL without opening it.")
    args = parser.parse_args()
    if args.config:
        try:
            path = save_new_workbook(args.config, args.output or ROOT / "outputs" / DOWNLOAD_NAME)
        except (ValueError, OSError) as error:
            parser.error(str(error))
        print(f"Created {path}")
        return
    if args.output:
        parser.error("--output requires --config.")
    with HTTPServer(("127.0.0.1", 0), SetupHandler) as server:
        url = f"http://127.0.0.1:{server.server_port}/"
        print(f"Expenso setup is available at {url}", flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()

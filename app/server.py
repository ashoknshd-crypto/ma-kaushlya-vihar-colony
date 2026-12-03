import base64
import io
import json
import mimetypes
import os
import re
import socket
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Dict, List, Optional
from urllib.parse import parse_qs, urlparse

from . import db, github_sync
from .excel_sync import MASTER_EXCEL_FILENAME, export_flats_to_excel, load_workspace_excels, parse_excel_workbook

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATIC_DIR = os.path.join(BASE_DIR, "static")
DATA_DIR = os.environ.get("DATA_DIR", BASE_DIR)
DB_PATH = os.path.join(DATA_DIR, "colony.db")

mimetypes.add_type("application/manifest+json", ".webmanifest")
mimetypes.add_type("application/javascript", ".js")
mimetypes.add_type("image/svg+xml", ".svg")


def get_lan_ips() -> List[str]:
    ips: List[str] = []
    try:
        hostname = socket.gethostname()
        for info in socket.getaddrinfo(hostname, None, socket.AF_INET):
            ip = info[4][0]
            if not ip.startswith("127.") and ip not in ips:
                ips.append(ip)
    except OSError:
        pass
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        if not ip.startswith("127.") and ip not in ips:
            ips.insert(0, ip)
    except OSError:
        pass
    return ips


class ColonyRequestHandler(BaseHTTPRequestHandler):
    server_version = "ColonySheet/1.0"

    def log_message(self, format: str, *args: Any) -> None:
        # Clean concise server logs
        print(f"[{self.address_string()}] {format % args}")

    def _send_json(self, status: int, payload: Any) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, X-Admin-Pin")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, PATCH, DELETE, OPTIONS")
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(
        self,
        status: int,
        data: bytes,
        content_type: str,
        filename: Optional[str] = None,
        cache_control: str = "no-cache",
    ) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", cache_control)
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(data)

    def _read_body(self, max_bytes: int = 15 * 1024 * 1024) -> bytes:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length > max_bytes:
            raise ValueError("Payload too large")
        return self.rfile.read(length) if length > 0 else b""

    def _read_json(self) -> Dict[str, Any]:
        raw = self._read_body()
        if not raw:
            return {}
        return json.loads(raw.decode("utf-8"))

    def _require_admin(self) -> bool:
        pin = self.headers.get("X-Admin-Pin", "")
        if not db.verify_pin(DB_PATH, pin):
            self._send_json(403, {"error": "Admin PIN required or invalid."})
            return False
        return True

    def do_OPTIONS(self) -> None:
        self._send_json(204, {})

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path == "/api/health":
            self._send_json(200, {"status": "ok"})
            return

        if path == "/api/bootstrap":
            block = (qs.get("block", ["ALL"])[0] or "ALL").upper()
            port = self.server.server_port
            lan_urls = [f"http://{ip}:{port}" for ip in get_lan_ips()]
            self._send_json(
                200,
                {
                    "settings": db.get_settings(DB_PATH, include_pin=False),
                    "summaries": db.get_block_summaries(DB_PATH),
                    "flats": db.list_flats(DB_PATH, block),
                    "lan_urls": lan_urls,
                    "server_port": port,
                    "excel_sync": db.get_excel_sync_status(DB_PATH),
                    "cloud_sync": github_sync.get_status(),
                },
            )
            return

        if path == "/api/flats":
            block = (qs.get("block", ["ALL"])[0] or "ALL").upper()
            self._send_json(200, {"flats": db.list_flats(DB_PATH, block)})
            return

        if path == "/api/audit":
            limit = int(qs.get("limit", ["80"])[0] or "80")
            self._send_json(200, {"logs": db.get_audit_log(DB_PATH, limit=limit)})
            return

        if path == "/api/export/excel":
            block = (qs.get("block", ["ALL"])[0] or "ALL").upper()
            flats = db.list_flats(DB_PATH, block)
            settings = db.get_settings(DB_PATH, include_pin=False)
            soc = settings.get("society_name", "").strip()
            col = settings.get("colony_name", "Colony Sheet").strip()
            full_title = f"{soc} — {col}" if soc else col
            data = export_flats_to_excel(
                flats, block_filter=block, colony_name=full_title
            )
            fname = f"colony_flats_{block}.xlsx"
            self._send_bytes(
                200,
                data,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=fname,
            )
            return

        # Static file serving
        rel_path = "index.html" if path in ("/", "") else path.lstrip("/")
        safe_path = os.path.normpath(os.path.join(STATIC_DIR, rel_path))
        if not safe_path.startswith(os.path.abspath(STATIC_DIR)) or not os.path.isfile(safe_path):
            # SPA fallback for clean URLs
            index_file = os.path.join(STATIC_DIR, "index.html")
            if os.path.isfile(index_file) and not path.startswith("/api/"):
                safe_path = index_file
            else:
                self._send_json(404, {"error": "Not found"})
                return

        mime, _ = mimetypes.guess_type(safe_path)
        if not mime:
            mime = "application/octet-stream"
        if mime.startswith("text/") or mime in ("application/javascript", "application/json"):
            mime = f"{mime}; charset=utf-8"

        with open(safe_path, "rb") as f:
            content = f.read()
        self._send_bytes(200, content, mime)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path

        try:
            if path == "/api/auth/verify":
                data = self._read_json()
                ok = db.verify_pin(DB_PATH, str(data.get("pin", "")))
                self._send_json(200 if ok else 403, {"ok": ok})
                return

            if not self._require_admin():
                return

            if path == "/api/flats":
                data = self._read_json()
                flat = db.create_flat(DB_PATH, data)
                self._send_json(201, {"flat": flat, "summaries": db.get_block_summaries(DB_PATH)})
                return

            if path == "/api/settings":
                data = self._read_json()
                updated = db.update_settings(DB_PATH, data)
                self._send_json(200, {"settings": updated})
                return

            if path == "/api/bulk/new-month":
                data = self._read_json()
                new_month = str(data.get("month", "")).strip()
                if not new_month:
                    raise ValueError("Month (YYYY-MM) is required.")
                res = db.rollover_new_month(DB_PATH, new_month)
                self._send_json(
                    200,
                    {
                        "result": res,
                        "settings": db.get_settings(DB_PATH),
                        "summaries": db.get_block_summaries(DB_PATH),
                    },
                )
                return

            if path == "/api/bulk/set-rate":
                data = self._read_json()
                amount = int(data.get("amount", 0))
                block = str(data.get("block", "ALL")).upper()
                cnt = db.bulk_set_maintenance_rate(DB_PATH, amount, block)
                self._send_json(
                    200,
                    {
                        "updated": cnt,
                        "settings": db.get_settings(DB_PATH),
                        "summaries": db.get_block_summaries(DB_PATH),
                    },
                )
                return

            if path == "/api/import/excel":
                data = self._read_json()
                b64 = data.get("content_base64", "")
                if not b64:
                    raise ValueError("No Excel file payload provided.")
                if "," in b64:
                    b64 = b64.split(",", 1)[1]
                raw_bytes = base64.b64decode(b64)
                filename = str(data.get("filename", "upload.xlsx"))
                block_hint = str(data.get("block_hint", "")).strip().upper() or None
                preserve = bool(data.get("preserve_maintenance", True))
                settings = db.get_settings(DB_PATH)
                records = parse_excel_workbook(
                    io.BytesIO(raw_bytes),
                    block_hint=block_hint or (None if "ALL" in filename.upper() else None),
                    default_amount=int(settings.get("default_maintenance", 500)),
                    billing_month=settings.get("current_month"),
                )
                if not records:
                    raise ValueError("No valid flat rows found in the uploaded Excel file.")
                stats = db.upsert_flats(DB_PATH, records, preserve_maintenance=preserve)
                self._send_json(
                    200,
                    {
                        "stats": stats,
                        "parsed": len(records),
                        "summaries": db.get_block_summaries(DB_PATH),
                    },
                )
                return

            if path == "/api/import/reseed-workspace":
                settings = db.get_settings(DB_PATH)
                records = load_workspace_excels(
                    BASE_DIR,
                    default_amount=int(settings.get("default_maintenance", 500)),
                    billing_month=settings.get("current_month"),
                )
                stats = db.upsert_flats(DB_PATH, records, preserve_maintenance=True)
                self._send_json(
                    200,
                    {
                        "stats": stats,
                        "parsed": len(records),
                        "summaries": db.get_block_summaries(DB_PATH),
                    },
                )
                return

            if path == "/api/sync/excel-now":
                status = db.sync_excel_now(DB_PATH, DATA_DIR, push_to_cloud=True)
                self._send_json(
                    200,
                    {"excel_sync": status, "cloud_sync": github_sync.get_status()},
                )
                return

            if path == "/api/sync/cloud-now":
                db.sync_excel_now(DB_PATH, DATA_DIR, push_to_cloud=False)
                snapshot = db.get_settings(DB_PATH, include_pin=True)
                c_status = github_sync.push_backup_now(DATA_DIR, MASTER_EXCEL_FILENAME, snapshot)
                self._send_json(200, {"cloud_sync": c_status})
                return

            if path == "/api/sync/reload-master":
                res = db.reload_master_excel(DB_PATH, DATA_DIR)
                self._send_json(
                    200,
                    {
                        **res,
                        "summaries": db.get_block_summaries(DB_PATH),
                        "excel_sync": db.get_excel_sync_status(DB_PATH),
                    },
                )
                return

            self._send_json(404, {"error": "Endpoint not found"})
        except ValueError as exc:
            self._send_json(400, {"error": str(exc)})
        except Exception as exc:
            self._send_json(500, {"error": str(exc)})

    def do_PATCH(self) -> None:
        parsed = urlparse(self.path)
        m = re.fullmatch(r"/api/flats/(\d+)", parsed.path)
        if not m:
            self._send_json(404, {"error": "Not found"})
            return
        if not self._require_admin():
            return
        try:
            flat_id = int(m.group(1))
            data = self._read_json()
            flat = db.update_flat(DB_PATH, flat_id, data)
            self._send_json(200, {"flat": flat, "summaries": db.get_block_summaries(DB_PATH)})
        except KeyError as exc:
            self._send_json(404, {"error": str(exc)})
        except ValueError as exc:
            self._send_json(400, {"error": str(exc)})
        except Exception as exc:
            self._send_json(500, {"error": str(exc)})

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        m = re.fullmatch(r"/api/flats/(\d+)", parsed.path)
        if not m:
            self._send_json(404, {"error": "Not found"})
            return
        if not self._require_admin():
            return
        try:
            flat_id = int(m.group(1))
            db.delete_flat(DB_PATH, flat_id)
            self._send_json(200, {"ok": True, "summaries": db.get_block_summaries(DB_PATH)})
        except KeyError as exc:
            self._send_json(404, {"error": str(exc)})
        except Exception as exc:
            self._send_json(500, {"error": str(exc)})


def run_server(host: Optional[str] = None, port: Optional[int] = None) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    gh_pull = github_sync.pull_backup_on_startup(DATA_DIR, MASTER_EXCEL_FILENAME)
    count = db.init_db(DB_PATH, BASE_DIR, prefer_master=True, master_dir=DATA_DIR)
    sync_status = db.configure_excel_sync(DB_PATH, DATA_DIR)
    bind_host = host or os.environ.get("HOST", "0.0.0.0")
    bind_port = port or int(os.environ.get("PORT", "8080"))

    httpd = ThreadingHTTPServer((bind_host, bind_port), ColonyRequestHandler)
    lan_ips = get_lan_ips()
    print("============================================================")
    print(f" ColonySheet Server running! ({count} flats loaded in DB)")
    print(f" Master Excel  : {sync_status.get('master_path', 'Disabled')}")
    if gh_pull.get("enabled"):
        print(f" Cloud Backup  : GitHub {github_sync.get_config()['repo']} ({github_sync.get_config()['branch']})")
    print(f" Local PC URL  : http://localhost:{bind_port}")
    for ip in lan_ips:
        print(f" Mobile Wi-Fi  : http://{ip}:{bind_port}")
    print(" Admin Auth    : Password protected (changeable in Settings)")
    print(" Press Ctrl+C to stop.")
    print("============================================================")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping ColonySheet Server...")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    run_server()

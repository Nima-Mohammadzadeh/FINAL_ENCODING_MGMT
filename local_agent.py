#!/usr/bin/env python3
"""
Job Manager — Local Agent
=========================
Runs on each coworker's machine (NOT the host server).
Allows the Job Manager web app to open Z: drive folders in the
user's own Windows Explorer, rather than on the host machine.

Usage:
  Double-click start_agent.bat   ← easiest
  OR: python local_agent.py

Requires: Python 3.8+  (no pip installs needed — stdlib only)
Port:     127.0.0.1:5051  (localhost only — safe, not exposed to network)
"""

import subprocess
import sys
import os
import platform
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

PORT = 5051


class AgentHandler(BaseHTTPRequestHandler):

    # ── CORS + Private Network Access headers ──────────────────────────────────
    # Chrome 94+ requires 'Access-Control-Allow-Private-Network: true'
    # when a page at http://10.x.x.x calls http://localhost
    def _cors_headers(self):
        self.send_header("Access-Control-Allow-Origin",          "*")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Access-Control-Allow-Methods",         "GET, OPTIONS")
        self.send_header("Access-Control-Allow-Headers",         "*")

    # Preflight (OPTIONS) — browsers send this before the real GET
    def do_OPTIONS(self):
        self.send_response(200)
        self._cors_headers()
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        qs     = parse_qs(parsed.query)

        if parsed.path == "/ping":
            self._ok("pong")

        elif parsed.path == "/open":
            path = qs.get("path", [None])[0]
            if not path:
                self._err(400, "Missing 'path' parameter")
                return
            if not os.path.isdir(path):
                self._err(404, f"Folder not found: {path}")
                return
            try:
                if platform.system() == "Windows":
                    subprocess.Popen(["explorer", path])
                elif platform.system() == "Darwin":
                    subprocess.Popen(["open", path])
                else:
                    subprocess.Popen(["xdg-open", path])
                self._ok("opened")
            except Exception as e:
                self._err(500, str(e))

        elif parsed.path == "/info":
            import json
            info = {
                "agent":    "Job Manager Local Agent",
                "version":  "1.0",
                "platform": platform.system(),
                "user":     os.getenv("USERNAME") or os.getenv("USER") or "unknown",
            }
            self._ok(json.dumps(info), content_type="application/json")

        else:
            self._err(404, "Unknown endpoint")

    # ── Response helpers ───────────────────────────────────────────────────────
    def _ok(self, body, content_type="text/plain"):
        data = body.encode()
        self.send_response(200)
        self._cors_headers()
        self.send_header("Content-Type",   content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _err(self, code, message):
        data = message.encode()
        self.send_response(code)
        self._cors_headers()
        self.send_header("Content-Type",   "text/plain")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, fmt, *args):
        # Minimal logging: only show non-ping requests
        if "/ping" not in args[0]:
            print(f"[Agent] {self.address_string()} → {args[0]}")


# ── Entry point ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    try:
        server = HTTPServer(("127.0.0.1", PORT), AgentHandler)
    except OSError as e:
        print(f"\n[Agent] ERROR: Could not start on port {PORT}")
        print(f"        {e}")
        print(f"\n        Is another copy of the agent already running?")
        print(f"        Check Task Manager for 'python' processes.")
        input("\nPress Enter to exit...")
        sys.exit(1)

    print("=" * 54)
    print("  Job Manager — Local Agent")
    print("=" * 54)
    print(f"  Running on  : http://127.0.0.1:{PORT}")
    print(f"  Platform    : {platform.system()} {platform.release()}")
    print(f"  User        : {os.getenv('USERNAME') or os.getenv('USER') or 'unknown'}")
    print()
    print("  Keep this window open while using Job Manager.")
    print("  Close it (or press Ctrl+C) to stop the agent.")
    print("=" * 54)

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[Agent] Stopped.")
        server.server_close()

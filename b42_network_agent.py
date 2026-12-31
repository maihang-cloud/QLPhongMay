#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
B42Lab NetAgent (Hybrid Push Collector) — Thu thập 8 Router tại Trường & Đẩy lên PythonAnywhere / Localhost
----------------------------------------------------------------------------------------------------------
Chạy trên 1 máy kỹ thuật tại Trường (VD: 10.29.37.45):
- Tự động đọc cấu hình & mật khẩu đã mã hóa từ CSDL cục bộ (không đẩy mật khẩu lên GitHub/Cloud).
- Quét song song cả 8 Router (2x GCC6010 WebSocket + 6x AirPro SSH Read-Only), lọc PC Phòng theo MAC OUI.
- Đẩy toàn bộ dữ liệu telemetry lên Server đích qua HTTPS POST /api/network-heartbeat.
- Tự đồng bộ lại danh sách IP/Port/Model và pc_mac_ouis nếu Admin thay đổi trên Web Cloud.

Cách sử dụng:
  python b42_network_agent.py --server https://b42lab.pythonanywhere.com --key b42lab-secret-2026
  python b42_network_agent.py --server http://127.0.0.1:5000 --once
"""

import argparse
import gzip
import hmac
import json
import os
import platform
import re
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.request
from collections import Counter
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

# Tự động chuyển về đúng thư mục chứa script để luôn nạp được database.py & grandstream_router_monitor.py
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR and _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)
try:
    os.chdir(_SCRIPT_DIR)
except Exception:
    pass

_LOG_FILE = os.path.join(_SCRIPT_DIR, "b42_network_agent.log")


def _log(msg):
    """In ra console (nếu có) và ghi nối vào b42_network_agent.log để theo dõi khi chạy ngầm pythonw."""
    ts = time.strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    try:
        if sys.stdout:
            print(msg, flush=True)
    except Exception:
        pass
    try:
        if os.path.exists(_LOG_FILE) and os.path.getsize(_LOG_FILE) > 512 * 1024:
            with open(_LOG_FILE, "r", encoding="utf-8", errors="ignore") as f:
                tail = f.readlines()[-1000:]
            with open(_LOG_FILE, "w", encoding="utf-8") as f:
                f.writelines(tail)
        with open(_LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


DEFAULT_SERVER_URL = "https://b42lab.pythonanywhere.com"
DEFAULT_AGENT_KEY = "b42lab-secret-2026"
DEFAULT_PC_AGENT_PORT = 5055
DEFAULT_PC_AGENT_KEY = os.environ.get("B42_PC_AGENT_KEY", "b42lab-pc-2026")
MAX_PC_HEARTBEAT_BYTES = 8192
MAX_PC_AGENT_RECORDS = 500
PC_AGENT_QUEUE_SIZE = 256

_PC_AGENT_LOCK = threading.Lock()
_PC_AGENTS = {}  # key: mac (hoặc hostname) -> dict
_ACTIVE_PC_KEY = DEFAULT_PC_AGENT_KEY

APP_FRIENDLY_NAMES = {
    "winword": "Microsoft Word",
    "excel": "Microsoft Excel",
    "powerpnt": "Microsoft PowerPoint",
    "msaccess": "Microsoft Access",
    "code": "VS Code",
    "devenv": "Visual Studio",
    "pycharm64": "PyCharm",
    "idea64": "IntelliJ IDEA",
    "chrome": "Google Chrome",
    "msedge": "Microsoft Edge",
    "firefox": "Mozilla Firefox",
    "coccoc": "Cốc Cốc",
    "acad": "AutoCAD",
    "photoshop": "Adobe Photoshop",
    "illustrator": "Adobe Illustrator",
    "ssms": "SQL Server Management Studio",
    "safeexambrowser": "Safe Exam Browser",
    "notepad": "Notepad",
    "notepad++": "Notepad++",
    "explorer": "Windows Explorer",
    "cmd": "Command Prompt",
    "powershell": "PowerShell",
    "windowsterminal": "Windows Terminal",
    "mstsc": "Remote Desktop",
    "zalo": "Zalo",
}

ROOM_LAN_PREFIXES = {
    "192.168.51.": "5.1",
    "192.168.54.": "5.2",
    "192.168.53.": "5.3",
    "192.168.60.": "6.1",
    "192.168.62.": "6.2",
    "192.168.63.": "6.3",
    "192.168.64.": "6.3",
    "192.168.65.": "6.5",
    "192.168.66.": "6.6",
}


def _norm_mac(mac_raw):
    clean = re.sub(r"[^0-9A-Fa-f]", "", str(mac_raw or "")).upper()
    if len(clean) == 12:
        return ":".join(clean[i:i + 2] for i in range(0, 12, 2))
    return ""


def _friendly_app_name(proc_name):
    if not proc_name:
        return "-"
    key = str(proc_name).lower().replace(".exe", "").strip()
    return APP_FRIENDLY_NAMES.get(key, str(proc_name).strip())


def _classify_pc_agent_state(item, now_ts, idle_threshold=300, offline_threshold=180):
    age = now_ts - float(item.get("last_seen_ts") or 0)
    if age > offline_threshold:
        return "offline", f"Mất tín hiệu ({int(age)}s trước)"
    if item.get("is_locked"):
        return "locked", "Khóa màn hình"
    idle_sec = int(item.get("idle_sec") or 0)
    if idle_sec >= idle_threshold:
        mins = idle_sec // 60
        return "idle", f"Nhàn rỗi ({mins} phút)"
    return "active", f"Đang dùng (idle {idle_sec}s)"


class _PCAgentHTTPServer(ThreadingHTTPServer):
    """HTTP server chịu tải cao hơn cho 320+ PC (tăng hàng đợi socket lên 256)."""
    request_queue_size = PC_AGENT_QUEUE_SIZE
    allow_reuse_address = True
    daemon_threads = True


_LOCAL_DASHBOARD_HTML = """<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>B42Lab — Giám sát PC Agent (Local :5055)</title>
  <style>
    * { box-sizing: border-box; }
    body { font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; background: #f1f5f9; color: #0f172a; margin: 0; padding: 20px; }
    .wrap { max-width: 1220px; margin: 0 auto; }
    .hdr { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px; margin-bottom: 16px; }
    .hdr h1 { margin: 0; font-size: 21px; color: #0f172a; display: flex; align-items: center; gap: 8px; }
    .dot-live { width: 10px; height: 10px; border-radius: 50%; background: #16a34a; display: inline-block; box-shadow: 0 0 0 4px rgba(22,163,74,0.2); }
    .sub { color: #475569; font-size: 13px; margin-top: 4px; }
    .hdr-actions { display: flex; align-items: center; gap: 8px; }
    .btn { border: 1px solid #cbd5e1; background: #fff; color: #334155; padding: 7px 12px; border-radius: 8px; font-size: 12.5px; font-weight: 600; cursor: pointer; text-decoration: none; }
    .btn:hover { background: #f8fafc; border-color: #94a3b8; }
    .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 12px; margin-bottom: 16px; }
    .kpi { background: #fff; border-radius: 12px; padding: 14px 16px; border: 1px solid #e2e8f0; box-shadow: 0 1px 2px rgba(15,23,42,0.04); }
    .kpi .lbl { font-size: 11.5px; color: #64748b; text-transform: uppercase; font-weight: 600; letter-spacing: 0.4px; }
    .kpi .val { font-size: 28px; font-weight: 700; margin-top: 4px; }
    .bar { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 12px; }
    .search { padding: 8px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 13px; width: 280px; background: #fff; }
    .pills { display: flex; gap: 6px; }
    .pill { border: 1px solid #cbd5e1; background: #fff; color: #475569; padding: 6px 12px; border-radius: 999px; font-size: 12.5px; font-weight: 600; cursor: pointer; }
    .pill.active { background: #0f172a; color: #fff; border-color: #0f172a; }
    .card { background: #fff; border-radius: 12px; border: 1px solid #e2e8f0; overflow: hidden; box-shadow: 0 1px 3px rgba(15,23,42,0.05); }
    table { width: 100%; border-collapse: collapse; }
    th, td { padding: 12px 14px; text-align: left; border-bottom: 1px solid #e2e8f0; vertical-align: middle; font-size: 13.5px; }
    th { background: #0f172a; color: #f8fafc; font-size: 12px; text-transform: uppercase; letter-spacing: 0.3px; }
    tr:last-child td { border-bottom: none; }
    tr:hover td { background: #f8fafc; }
    .mono { font-family: Consolas, 'Courier New', monospace; font-size: 12.5px; }
    .pc-name { font-weight: 700; color: #0f172a; font-size: 14px; }
    .pc-meta { color: #64748b; font-size: 12px; margin-top: 2px; }
    .badge { display: inline-flex; align-items: center; gap: 5px; padding: 4px 10px; border-radius: 999px; font-size: 12px; font-weight: 600; }
    .st-active { background: #dcfce7; color: #166534; }
    .st-idle { background: #fef3c7; color: #92400e; }
    .st-locked { background: #e0e7ff; color: #3730a3; }
    .st-offline { background: #f1f5f9; color: #64748b; }
    .app-main { font-weight: 700; color: #1d4ed8; }
    .app-proc { color: #64748b; font-size: 12px; }
    .tag { display: inline-block; background: #eff6ff; color: #1e40af; border: 1px solid #bfdbfe; border-radius: 6px; padding: 2px 7px; font-size: 11.5px; margin: 2px 4px 2px 0; }
    .empty { text-align: center; color: #64748b; padding: 42px 16px; font-size: 14px; }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hdr">
      <div>
        <h1><span class="dot-live"></span>B42Lab — Giám sát Trạng thái &amp; Ứng dụng PC Agent</h1>
        <div class="sub">Tự động cập nhật mỗi 3 giây • Chỉ hiển thị nội bộ (127.0.0.1:5055) • Cập nhật lúc: <b id="last-ts">--:--:--</b></div>
      </div>
      <div class="hdr-actions">
        <button class="btn" onclick="loadData()">Làm mới ngay</button>
        <a class="btn" href="/api/pc-status" target="_blank">Xem JSON thô</a>
      </div>
    </div>

    <div class="kpis">
      <div class="kpi"><div class="lbl">Tổng PC kết nối</div><div class="val" id="k-total">0</div></div>
      <div class="kpi"><div class="lbl">Đang thao tác</div><div class="val" style="color:#16a34a" id="k-active">0</div></div>
      <div class="kpi"><div class="lbl">Nhàn rỗi / Khóa màn hình</div><div class="val" style="color:#d97706" id="k-idle">0</div></div>
      <div class="kpi"><div class="lbl">Mất tín hiệu (&gt;180s)</div><div class="val" style="color:#64748b" id="k-off">0</div></div>
    </div>

    <div class="bar">
      <input id="q" class="search" type="text" placeholder="Tìm tên máy, IP, MAC, ứng dụng..." oninput="render()" />
      <div class="pills">
        <button class="pill active" data-f="all" onclick="setFilter('all', this)">Tất cả</button>
        <button class="pill" data-f="active" onclick="setFilter('active', this)">Đang dùng</button>
        <button class="pill" data-f="idle" onclick="setFilter('idle', this)">Nhàn rỗi / Khóa</button>
        <button class="pill" data-f="offline" onclick="setFilter('offline', this)">Mất tín hiệu</button>
      </div>
    </div>

    <div class="card">
      <table>
        <thead>
          <tr>
            <th style="width:46px">#</th>
            <th>Máy trạm</th>
            <th>Trạng thái &amp; Idle</th>
            <th>Ứng dụng đang dùng</th>
            <th>Các ứng dụng khác đang mở</th>
            <th style="width:155px">Cập nhật</th>
          </tr>
        </thead>
        <tbody id="tb">
          <tr><td colspan="6" class="empty">Đang tải dữ liệu...</td></tr>
        </tbody>
      </table>
    </div>
  </div>

  <script>
    let allRows = [];
    let curFilter = 'all';
    function esc(s) {
      return String(s || '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
    }
    function fmtIdle(sec) {
      sec = Number(sec || 0);
      if (sec < 60) return sec + ' giây';
      const m = Math.floor(sec / 60), s = sec % 60;
      return s > 0 ? `${m} phút ${s}s` : `${m} phút`;
    }
    function setFilter(f, btn) {
      curFilter = f;
      document.querySelectorAll('.pill').forEach(b => b.classList.remove('active'));
      if (btn) btn.classList.add('active');
      render();
    }
    function render() {
      const kw = (document.getElementById('q').value || '').trim().toLowerCase();
      let list = allRows.filter(r => {
        if (curFilter === 'active' && r.state !== 'active') return false;
        if (curFilter === 'idle' && !(r.state === 'idle' || r.state === 'locked')) return false;
        if (curFilter === 'offline' && r.state !== 'offline') return false;
        if (!kw) return true;
        return [r.hostname, r.ip, r.mac, r.username, r.active_app_friendly, r.active_process, (r.open_apps || []).join(' ')]
          .join(' ').toLowerCase().includes(kw);
      });
      const tb = document.getElementById('tb');
      if (!list.length) {
        tb.innerHTML = '<tr><td colspan="6" class="empty">Chưa có máy trạm nào khớp bộ lọc hiện tại.</td></tr>';
        return;
      }
      tb.innerHTML = list.map((r, i) => {
        const apps = (r.open_apps || []).map(a => `<span class="tag">${esc(a)}</span>`).join('') || '<span style="color:#94a3b8">-</span>';
        const titleHtml = r.active_window_title ? `<div class="pc-meta">${esc(r.active_window_title)}</div>` : '';
        return `<tr>
          <td class="mono" style="color:#64748b">${String(i + 1).padStart(2, '0')}</td>
          <td>
            <div class="pc-name">${esc(r.hostname)}</div>
            <div class="pc-meta mono">IP: ${esc(r.ip)} • User: ${esc(r.username)}</div>
            <div class="pc-meta mono">MAC: ${esc(r.mac)}</div>
          </td>
          <td>
            <span class="badge st-${esc(r.state)}">● ${esc(r.state_label)}</span>
            <div class="pc-meta">Idle: <b>${fmtIdle(r.idle_sec)}</b></div>
          </td>
          <td>
            <div class="app-main">${esc(r.active_app_friendly || '-')}</div>
            <div class="app-proc mono">${esc(r.active_process || '-')}</div>
            ${titleHtml}
          </td>
          <td>${apps}</td>
          <td class="mono" style="color:#475569">${esc(r.updated_at || '-')}</td>
        </tr>`;
      }).join('');
    }
    async function loadData() {
      try {
        const res = await fetch('/api/pc-status');
        const data = await res.json();
        allRows = data.clients || [];
        let active = 0, idle = 0, off = 0;
        allRows.forEach(r => {
          if (r.state === 'active') active++;
          else if (r.state === 'idle' || r.state === 'locked') idle++;
          else off++;
        });
        document.getElementById('k-total').textContent = allRows.length;
        document.getElementById('k-active').textContent = active;
        document.getElementById('k-idle').textContent = idle;
        document.getElementById('k-off').textContent = off;
        document.getElementById('last-ts').textContent = new Date().toLocaleTimeString('vi-VN');
        render();
      } catch (e) { console.error(e); }
    }
    loadData();
    setInterval(loadData, 3000);
  </script>
</body>
</html>
"""


class _PCAgentHTTPHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send_json(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, code, html_str):
        body = html_str.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _is_localhost(self):
        ip = (self.client_address[0] or "").strip()
        return ip in ("127.0.0.1", "::1", "localhost")

    def do_GET(self):
        # Lớp bảo mật 2: Chỉ cho phép xem Dashboard & /api/pc-status từ chính máy chủ (127.0.0.1)
        if not self._is_localhost():
            self._send_json(403, {"error": "Forbidden"})
            return
        if self.path == "/" or self.path.startswith("/?"):
            self._send_html(200, _LOCAL_DASHBOARD_HTML)
            return
        if self.path.startswith("/api/pc-status"):
            now_ts = time.time()
            with _PC_AGENT_LOCK:
                rows = []
                for item in _PC_AGENTS.values():
                    st, lbl = _classify_pc_agent_state(item, now_ts)
                    row = dict(item)
                    row["state"] = st
                    row["state_label"] = lbl
                    rows.append(row)
            rows.sort(key=lambda x: (0 if x["state"] == "active" else 1, x.get("hostname", "")))
            self._send_json(200, {"clients": rows, "count": len(rows)})
            return
        self._send_json(404, {"error": "Not found"})

    def do_POST(self):
        if self.path != "/api/pc-heartbeat":
            self._send_json(404, {"error": "Not found"})
            return

        # Lớp bảo mật 3a: Kiểm tra mã khóa xác thực X-PC-Key
        provided_key = (self.headers.get("X-PC-Key") or "").strip()
        if _ACTIVE_PC_KEY and (not provided_key or not hmac.compare_digest(provided_key, _ACTIVE_PC_KEY)):
            self._send_json(403, {"error": "Invalid X-PC-Key"})
            return

        # Lớp bảo mật 3b: Chặn gói POST lớn bất thường (> 8 KB) chống tràn RAM
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            self._send_json(400, {"error": "Invalid Content-Length"})
            return
        if length <= 0 or length > MAX_PC_HEARTBEAT_BYTES:
            self._send_json(413, {"error": f"Payload size out of bounds (max {MAX_PC_HEARTBEAT_BYTES} bytes)"})
            return

        raw = self.rfile.read(length)
        try:
            payload = json.loads(raw.decode("utf-8", errors="replace"))
        except Exception as ex:
            self._send_json(400, {"error": f"Invalid JSON: {ex}"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"error": "JSON object required"})
            return

        hostname = (payload.get("hostname") or "UNKNOWN-PC").strip()[:64]
        lan_ip = (payload.get("ip") or "").strip()[:45]
        remote_ip = (self.client_address[0] or "").strip()
        mac = _norm_mac(payload.get("mac"))
        active_proc = (payload.get("active_process") or "").strip()[:64]
        # Rút gọn tiêu đề cửa sổ tối đa 60 ký tự & tối đa 5 app chính để giảm dung lượng JSON
        active_title = (payload.get("active_window_title") or "").strip()[:60]
        try:
            idle_sec = max(0, int(payload.get("idle_sec") or 0))
        except (ValueError, TypeError):
            idle_sec = 0
        is_locked = bool(payload.get("is_locked", False))
        open_apps = payload.get("open_apps") or []
        if not isinstance(open_apps, list):
            open_apps = [str(open_apps)]
        open_apps_clean = [str(a).strip()[:40] for a in open_apps[:5] if str(a).strip()]

        now_ts = time.time()
        now_str = datetime.now().strftime("%H:%M:%S %d/%m/%Y")
        key = mac or hostname
        record = {
            "hostname": hostname,
            "username": (payload.get("username") or "-").strip()[:32],
            "ip": lan_ip or remote_ip,
            "remote_ip": remote_ip,
            "mac": mac or "-",
            "idle_sec": idle_sec,
            "is_locked": is_locked,
            "active_process": active_proc,
            "active_app_friendly": _friendly_app_name(active_proc),
            "active_window_title": active_title,
            "open_apps": open_apps_clean,
            "updated_at": now_str,
            "last_seen_ts": now_ts,
        }
        with _PC_AGENT_LOCK:
            # Lớp bảo mật 3c: Giới hạn tối đa 500 bản ghi trong RAM (tự dọn máy hết hạn trước)
            if key not in _PC_AGENTS and len(_PC_AGENTS) >= MAX_PC_AGENT_RECORDS:
                stale_keys = [k for k, v in _PC_AGENTS.items() if (now_ts - float(v.get("last_seen_ts") or 0)) > 180]
                for sk in stale_keys:
                    _PC_AGENTS.pop(sk, None)
                if len(_PC_AGENTS) >= MAX_PC_AGENT_RECORDS:
                    self._send_json(429, {"error": "PC Agent capacity limit reached"})
                    return
            _PC_AGENTS[key] = record

        # Trả 200 OK ngay lập tức cho máy trạm
        self._send_json(200, {"ok": True, "received_at": now_str})


def start_pc_agent_listener(port=DEFAULT_PC_AGENT_PORT, pc_key=DEFAULT_PC_AGENT_KEY):
    """Khởi chạy HTTP server nền nhận heartbeat từ PC Agent các phòng tại cổng 5055."""
    global _ACTIVE_PC_KEY
    _ACTIVE_PC_KEY = (pc_key or "").strip()
    if not port or int(port) <= 0:
        return None
    try:
        server = _PCAgentHTTPServer(("0.0.0.0", int(port)), _PCAgentHTTPHandler)
        t = threading.Thread(target=server.serve_forever, daemon=True, name="PCAgentListener")
        t.start()
        _log(f"-> PC Agent Listener: Đang lắng nghe ngầm tại 0.0.0.0:{int(port)} (queue={PC_AGENT_QUEUE_SIZE}, auth=X-PC-Key, max={MAX_PC_AGENT_RECORDS} PC)")
        return server
    except Exception as ex:
        _log(f"[Cảnh báo] Không mở được cổng PC Agent {port}: {ex}")
        return None


def merge_pc_agents_into_rooms(rooms_payload, room_configs=None):
    """Ghép dữ liệu PC Agent (ứng dụng đang dùng, Idle/Lock) vào đúng phòng và đúng máy trong rooms_payload."""
    now_ts = time.time()
    with _PC_AGENT_LOCK:
        active_records = []
        for item in _PC_AGENTS.values():
            st, lbl = _classify_pc_agent_state(item, now_ts)
            if st == "offline":
                continue
            rec = dict(item)
            rec["state"] = st
            rec["state_label"] = lbl
            active_records.append(rec)

    if not active_records:
        return 0

    # Bản đồ IP WAN router -> room để nhận diện qua NAT remote_ip
    wan_ip_to_room = {}
    for rc in (room_configs or []):
        if rc.get("target_ip") and rc.get("room"):
            wan_ip_to_room[str(rc["target_ip"]).strip()] = str(rc["room"])
    for r_code, ip in ROOM_TARGETS.items():
        wan_ip_to_room.setdefault(ip, r_code)

    # Index thiết bị sẵn có theo MAC & IP LAN để khớp nhanh 1-1
    mac_to_room = {}
    ip_to_room = {}
    for r_code, r_data in rooms_payload.items():
        telem = r_data.get("telemetry") if isinstance(r_data, dict) else None
        if not isinstance(telem, dict):
            continue
        for dev in (telem.get("devices") or []):
            m = _norm_mac(dev.get("mac"))
            if m:
                mac_to_room[m] = r_code
            dip = (dev.get("ip") or "").strip()
            if dip:
                ip_to_room[dip] = r_code

    matched_total = 0
    room_agent_buckets = {}

    for rec in active_records:
        m = _norm_mac(rec.get("mac"))
        lan_ip = (rec.get("ip") or "").strip()
        rem_ip = (rec.get("remote_ip") or "").strip()

        target_room = None
        if m and m in mac_to_room:
            target_room = mac_to_room[m]
        elif lan_ip and lan_ip in ip_to_room:
            target_room = ip_to_room[lan_ip]
        else:
            for pref, r_code in ROOM_LAN_PREFIXES.items():
                if lan_ip.startswith(pref):
                    target_room = r_code
                    break
        if not target_room and rem_ip in wan_ip_to_room:
            target_room = wan_ip_to_room[rem_ip]

        if not target_room or target_room not in rooms_payload:
            continue

        room_agent_buckets.setdefault(target_room, []).append(rec)
        matched_total += 1

    for r_code, recs in room_agent_buckets.items():
        r_data = rooms_payload[r_code]
        telem = r_data.setdefault("telemetry", {})
        devices = telem.setdefault("devices", [])

        dev_by_mac = {_norm_mac(d.get("mac")): d for d in devices if _norm_mac(d.get("mac"))}
        dev_by_ip = {(d.get("ip") or "").strip(): d for d in devices if (d.get("ip") or "").strip()}

        active_cnt = 0
        idle_cnt = 0
        app_counter = Counter()

        for rec in recs:
            if rec["state"] == "active":
                active_cnt += 1
                app_lbl = rec.get("active_app_friendly") or rec.get("active_process") or ""
                if app_lbl and app_lbl != "-":
                    app_counter[app_lbl] += 1
            else:
                idle_cnt += 1

            agent_payload = {
                "state": rec["state"],
                "state_label": rec["state_label"],
                "idle_sec": rec["idle_sec"],
                "is_locked": rec["is_locked"],
                "username": rec["username"],
                "active_process": rec["active_process"],
                "active_app_friendly": rec["active_app_friendly"],
                "active_window_title": rec["active_window_title"],
                "open_apps": rec["open_apps"],
                "updated_at": rec["updated_at"],
            }

            m = _norm_mac(rec.get("mac"))
            lan_ip = (rec.get("ip") or "").strip()
            existing = dev_by_mac.get(m) or dev_by_ip.get(lan_ip)

            if existing:
                existing["pc_agent"] = agent_payload
                existing["is_online"] = True
                # Ưu tiên hostname thật từ Windows nếu router chỉ đặt tên fallback PC-xx-.yy
                cname = (existing.get("computer_name") or "").strip()
                if rec.get("hostname") and (not cname or cname.startswith("PC-")):
                    existing["computer_name"] = rec["hostname"]
            else:
                new_dev = {
                    "mac": rec["mac"],
                    "ip": lan_ip,
                    "computer_name": rec["hostname"],
                    "vlan": "PC Agent",
                    "is_online": True,
                    "is_lab_pc": True,
                    "device_category": "PC Phòng",
                    "source": "PC Agent",
                    "down_rate_bps": 0,
                    "up_rate_bps": 0,
                    "total_bytes": 0,
                    "down_rate_str": "0 B/s",
                    "up_rate_str": "0 B/s",
                    "total_bytes_str": "-",
                    "pc_agent": agent_payload,
                }
                devices.append(new_dev)

        telem["pc_agent_summary"] = {
            "total": len(recs),
            "active": active_cnt,
            "idle": idle_cnt,
            "top_apps": [f"{app} ({cnt})" for app, cnt in app_counter.most_common(3)],
        }

    return matched_total

ROOM_TARGETS = {
    "5.1": "10.29.37.53",
    "5.2": "10.29.37.54",
    "5.3": "10.29.37.52",
    "6.1": "10.29.37.60",
    "6.2": "10.29.37.62",
    "6.3": "10.29.37.64",
    "6.5": "10.29.37.63",
    "6.6": "10.29.37.61",
}

try:
    from database import get_db_connection, decrypt_router_secret
    from grandstream_router_monitor import poll_all_routers_concurrently, DEFAULT_ROOM_MODELS
    HAS_FULL_MONITOR = True
except Exception:
    HAS_FULL_MONITOR = False


def ping_host(target_ip):
    """Đo ping (ms) tới địa chỉ IP trên Windows / Linux / macOS (dự phòng khi chạy độc lập)."""
    target_ip = (target_ip or "8.8.8.8").strip()
    is_win = platform.system().lower().startswith("win")
    cmd = ["ping", "-n", "1", "-w", "1000", target_ip] if is_win else ["ping", "-c", "1", "-W", "1", target_ip]
    try:
        t0 = time.time()
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=2.5)
        elapsed_ms = max(1, int(round((time.time() - t0) * 1000)))
        if res.returncode == 0:
            m = re.search(r"(?:time|thời gian)[=<](\d+)\s*ms", res.stdout, re.IGNORECASE)
            ping_ms = int(m.group(1)) if m else elapsed_ms
            return "online", ping_ms
        return "offline", None
    except Exception:
        return "offline", None


def load_local_collector_config(synced_configs=None, synced_ouis=None):
    """Đọc cấu hình router & mật khẩu giải mã từ DB cục bộ (hoặc biến môi trường)."""
    cfg = {
        "r_user": os.environ.get("GCC_ADMIN_USER", "admin"),
        "r_pass": os.environ.get("GCC_ADMIN_PASS", ""),
        "a_user": os.environ.get("AIRPRO_ADMIN_USER", "admin"),
        "a_pass": os.environ.get("AIRPRO_ADMIN_PASS", ""),
        "pc_mac_ouis": synced_ouis or "4C:D7:17,00:68:EB,80:E8:2C",
        "room_configs": synced_configs or [],
    }
    if not HAS_FULL_MONITOR:
        return cfg

    try:
        conn = get_db_connection()
        rows = conn.execute(
            "SELECT key, value FROM system_settings WHERE key IN ('router_admin_user', 'router_admin_pass', 'airpro_admin_user', 'airpro_admin_pass', 'pc_mac_ouis')"
        ).fetchall()
        smap = {r["key"]: (r["value"] or "") for r in rows}
        cfg["r_user"] = smap.get("router_admin_user") or cfg["r_user"]
        if not cfg["r_pass"]:
            cfg["r_pass"] = decrypt_router_secret(smap.get("router_admin_pass") or "")
        cfg["a_user"] = smap.get("airpro_admin_user") or cfg["a_user"]
        if not cfg["a_pass"]:
            cfg["a_pass"] = decrypt_router_secret(smap.get("airpro_admin_pass") or "")
        if not synced_ouis and smap.get("pc_mac_ouis"):
            cfg["pc_mac_ouis"] = smap["pc_mac_ouis"]

        if not cfg["room_configs"]:
            rc_rows = conn.execute("SELECT room, target_ip, https_port, router_model FROM room_network_status ORDER BY room").fetchall()
            cfg["room_configs"] = [dict(r) for r in rc_rows]
        conn.close()
    except Exception as ex:
        _log(f"[Cảnh báo] Không đọc được cấu hình DB cục bộ: {ex}")

    if not cfg["room_configs"]:
        cfg["room_configs"] = [
            {
                "room": r_code,
                "target_ip": ip,
                "router_model": DEFAULT_ROOM_MODELS.get(r_code, "AIRPRO") if HAS_FULL_MONITOR else "AIRPRO",
                "https_port": 443 if (HAS_FULL_MONITOR and DEFAULT_ROOM_MODELS.get(r_code) == "GCC6010") else 80,
            }
            for r_code, ip in ROOM_TARGETS.items()
        ]
    return cfg


def push_heartbeat(server_url, agent_key, rooms_payload, use_gzip=True):
    """Đẩy dữ liệu trạng thái mạng & telemetry lên B42Lab Server (tự động nén Gzip nếu server hỗ trợ, fallback JSON thường)."""
    url = f"{server_url.rstrip('/')}/api/network-heartbeat"
    raw_body = json.dumps({
        "agent_key": agent_key,
        "rooms": rooms_payload
    }, ensure_ascii=False).encode("utf-8")

    def _send(data_bytes, compressed=False):
        headers = {
            "Content-Type": "application/json; charset=utf-8",
            "User-Agent": "B42Lab-NetAgent/2.2-Hybrid"
        }
        if compressed:
            headers["Content-Encoding"] = "gzip"
        req = urllib.request.Request(url, data=data_bytes, headers=headers, method="POST")
        with urllib.request.urlopen(req, timeout=25) as resp:
            return json.loads(resp.read().decode("utf-8"))

    if use_gzip and len(raw_body) > 2048:
        try:
            gz_body = gzip.compress(raw_body, compresslevel=6)
            return _send(gz_body, compressed=True)
        except urllib.error.HTTPError as http_err:
            # Server cũ chưa hỗ trợ Content-Encoding: gzip -> tự fallback sang JSON thường
            if http_err.code in (400, 403, 415):
                return _send(raw_body, compressed=False)
            raise
    return _send(raw_body, compressed=False)


def main():
    parser = argparse.ArgumentParser(description="B42Lab NetAgent 2.0 - Hybrid Push Collector")
    parser.add_argument("--server", default=DEFAULT_SERVER_URL, help="URL của web B42Lab (VD: https://b42lab.pythonanywhere.com)")
    parser.add_argument("--key", default=DEFAULT_AGENT_KEY, help="Mã khóa bảo mật NetAgent")
    parser.add_argument("--room", default="", help="Chỉ định 1 phòng nếu chạy lẻ (VD: 6.1)")
    parser.add_argument("--interval", type=int, default=30, help="Chu kỳ quét & đẩy tính bằng giây (mặc định: 30s)")
    parser.add_argument("--pc-port", type=int, default=DEFAULT_PC_AGENT_PORT, help="Cổng lắng nghe PC Agent cục bộ (mặc định: 5055, đặt 0 để tắt)")
    parser.add_argument("--pc-key", default=DEFAULT_PC_AGENT_KEY, help="Mã khóa X-PC-Key xác thực máy trạm (mặc định: b42lab-pc-2026)")
    parser.add_argument("--once", action="store_true", help="Chỉ quét và đẩy 1 lần rồi thoát")
    args = parser.parse_args()

    mode_label = "Full Hybrid Collector (GCC6010 WS + AirPro SSH + PC Agent)" if HAS_FULL_MONITOR else "Ping-Only Fallback"
    _log("=== B42Lab NetAgent 2.2 (Hybrid Push + Hardened PC Agent) ===")
    _log(f"-> Server đích : {args.server}")
    _log(f"-> Chế độ      : {mode_label}")
    _log(f"-> Chu kỳ      : {args.interval} giây" + (" (Chạy 1 lần)" if args.once else ""))

    pc_server = None
    if not args.once and args.pc_port > 0:
        pc_server = start_pc_agent_listener(args.pc_port, pc_key=args.pc_key)

    synced_configs = None
    synced_ouis = None

    while True:
        try:
            cfg = None
            if HAS_FULL_MONITOR:
                cfg = load_local_collector_config(synced_configs=synced_configs, synced_ouis=synced_ouis)
                target_rooms = [rc for rc in cfg["room_configs"] if not args.room or rc["room"] == args.room]
                rooms_payload = poll_all_routers_concurrently(
                    target_rooms,
                    username=cfg["r_user"],
                    password=cfg["r_pass"],
                    airpro_user=cfg["a_user"],
                    airpro_pass=cfg["a_pass"],
                    pc_mac_ouis=cfg["pc_mac_ouis"],
                )
            else:
                rooms_payload = {}
                if args.room:
                    status, ping_ms = ping_host(ROOM_TARGETS.get(args.room, "8.8.8.8"))
                    rooms_payload[args.room] = {"status": status, "ping_ms": ping_ms}
                else:
                    for room_code, target_ip in ROOM_TARGETS.items():
                        status, ping_ms = ping_host(target_ip)
                        rooms_payload[room_code] = {"status": status, "ping_ms": ping_ms}

            pc_merged = merge_pc_agents_into_rooms(
                rooms_payload,
                room_configs=(cfg["room_configs"] if cfg else None),
            )

            resp_data = push_heartbeat(args.server, args.key, rooms_payload)
            if isinstance(resp_data.get("room_configs"), list) and resp_data["room_configs"]:
                synced_configs = resp_data["room_configs"]
            if resp_data.get("pc_mac_ouis"):
                synced_ouis = resp_data["pc_mac_ouis"]
            if isinstance(resp_data.get("targets"), dict):
                for r_code, new_ip in resp_data["targets"].items():
                    if r_code in ROOM_TARGETS and new_ip:
                        ROOM_TARGETS[r_code] = new_ip

            online_cnt = sum(1 for v in rooms_payload.values() if v.get("status") == "online")
            total_pc = sum(int(v.get("online_clients") or 0) for v in rooms_payload.values())
            blocked_rooms = [r for r, v in rooms_payload.items() if v.get("room_state") == "lan_wan_blocked"]
            blk_txt = f" • Ngắt LAN→WAN: {','.join(blocked_rooms)}" if blocked_rooms else ""
            ag_txt = f" • PC Agent: {pc_merged} máy" if pc_merged else ""
            _log(f"[{resp_data.get('updated_at', '')}] Đã đẩy {len(rooms_payload)} phòng ({online_cnt} Online • {total_pc} PC phòng đang mở{blk_txt}{ag_txt}).")
        except Exception as err:
            _log(f"[Cảnh báo] Lỗi khi quét/đẩy tới {args.server}: {err}")

        if args.once:
            break
        time.sleep(max(10, args.interval))


if __name__ == "__main__":
    main()

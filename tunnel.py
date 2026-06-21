"""
tunnel.py — Cloudflared / ngrok tunnel manager
"""
import os, re, sys, time, shutil, subprocess, requests
from datetime import datetime
from config import PORT, TUNNEL_FILE, BASE_DIR
from ingest import log_error


def get_tunnel_url() -> str | None:
    if not os.path.exists(TUNNEL_FILE):
        return None
    with open(TUNNEL_FILE, "r", encoding="utf-8") as f:
        for line in f:
            m = re.search(r"https://[^\s\)]+", line)
            if m:
                return m.group(0).rstrip("/")
    return None


def _write_url(url: str):
    with open(TUNNEL_FILE, "w", encoding="utf-8") as f:
        f.write(f"Public URL: {url}\n")
        f.write(f"Time:       {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"\nSample:     {url}/track?id=A290/BM-1\n")
    print(f"\n{'='*58}\n  TUNNEL URL: {url}\n{'='*58}\n")


def _find(name: str) -> str | None:
    found = shutil.which(name)
    if found:
        return found
    local = os.path.join(BASE_DIR, name)
    return local if os.path.isfile(local) else None


def _cloudflared() -> bool:
    exe = _find("cloudflared") or _find("cloudflared.exe")
    if not exe:
        return False
    try:
        kw = dict(stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                  stderr=subprocess.PIPE, text=True)
        if sys.platform == "win32":
            kw["creationflags"] = subprocess.CREATE_NO_WINDOW
        proc = subprocess.Popen([exe, "tunnel", "--url", f"http://localhost:{PORT}"], **kw)
        for line in proc.stderr:
            m = re.search(r"https://[a-zA-Z0-9\-]+\.trycloudflare\.com", line)
            if m:
                _write_url(m.group(0)); return True
    except Exception as e:
        log_error("cloudflared", e)
    return False


def _ngrok() -> bool:
    exe = _find("ngrok") or _find("ngrok.exe")
    if not exe:
        return False
    try:
        kw = dict(stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                  stderr=subprocess.DEVNULL)
        if sys.platform == "win32":
            kw["creationflags"] = subprocess.CREATE_NO_WINDOW
        subprocess.Popen([exe, "http", str(PORT)], **kw)
        for _ in range(20):
            time.sleep(1)
            try:
                data = requests.get("http://127.0.0.1:4040/api/tunnels", timeout=2).json()
                for t in data.get("tunnels", []):
                    if t.get("proto") == "https":
                        _write_url(t["public_url"]); return True
            except Exception:
                pass
    except Exception as e:
        log_error("ngrok", e)
    return False


def _fixed_url() -> str | None:
    """URL công khai CỐ ĐỊNH (nếu có cấu hình) → mã QR bền qua các lần khởi động.
    Ưu tiên: biến môi trường PUBLIC_BASE_URL → file public_url.txt (cạnh .exe)."""
    u = os.environ.get("PUBLIC_BASE_URL", "").strip()
    if u:
        return u.rstrip("/")
    try:
        p = os.path.join(BASE_DIR, "public_url.txt")
        if os.path.isfile(p):
            with open(p, encoding="utf-8") as f:
                for line in f:
                    m = re.search(r"https?://[^\s\)]+", line)
                    if m:
                        return m.group(0).rstrip("/")
    except Exception:
        pass
    return None


def _warn_ephemeral():
    print("\n" + "!" * 64)
    print("  ⚠ CẢNH BÁO: Đang dùng tunnel TẠM (URL NGẪU NHIÊN).")
    print("    URL công khai sẽ ĐỔI sau mỗi lần khởi động lại → MỌI mã QR đã in")
    print("    trỏ vào URL cũ sẽ HỎNG (quét ra trang lỗi).")
    print("    Để mã QR BỀN: đặt PUBLIC_BASE_URL = tên miền cố định (Named Tunnel).")
    print("    Xem hướng dẫn: HUONG_DAN_TUNNEL_CO_DINH.md")
    print("!" * 64 + "\n")


def start_tunnel():
    print("[Tunnel] Starting...")
    # (0) URL CỐ ĐỊNH: nếu đã cấu hình (Named Tunnel + tên miền riêng, hoặc reverse
    #     proxy) → dùng luôn, KHÔNG mở quick tunnel → QR in ra bền qua các lần khởi động.
    fixed = _fixed_url()
    if fixed:
        _write_url(fixed)
        print(f"[Tunnel] Dùng URL CỐ ĐỊNH: {fixed} — mã QR sẽ bền qua các lần khởi động.")
        return
    if _find("cloudflared") or _find("cloudflared.exe"):
        print("[Tunnel] Using cloudflared (quick tunnel)...")
        if _cloudflared():
            _warn_ephemeral()
            return
    if _find("ngrok") or _find("ngrok.exe"):
        print("[Tunnel] Using ngrok...")
        if _ngrok():
            _warn_ephemeral()
            return
    print("[Tunnel] No tunnel tool found. Using localhost.")
    _write_url(f"http://localhost:{PORT}")

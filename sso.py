r"""
sso.py — Đăng nhập một lần (SSO) dùng chung cho nhiều app (Flask & FastAPI).

Cơ chế: JWT ký HS256 bằng một secret CHUNG (đọc từ SSO_SECRET_FILE). Đặt cùng
một secret cho mọi app → app này phát token, app kia verify được, không cần
CSDL chung, không cần gọi qua lại.

Dùng cho mô hình "token hand-off": user đăng nhập ở app cổng (V20), khi bấm
sang app khác sẽ kèm ?sso=<JWT>; app kia verify rồi tự tạo phiên của nó.

Chỉ dùng thư viện chuẩn — không cần cài thêm gì.

QUAN TRỌNG: đặt SSO_SECRET_FILE trỏ tới CÙNG một file cho tất cả app, ví dụ
đặt biến môi trường trong run_all.bat:
    set SSO_SECRET_FILE=D:\amecc_ERP\sso_secret.key
"""
import os, json, hmac, hashlib, base64, time, secrets as _secrets

SSO_SECRET_FILE = os.environ.get(
    "SSO_SECRET_FILE",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "sso_secret.key"),
)
COOKIE_NAME = "sso_token"
DEFAULT_TTL = 86400 * 7      # phiên SSO: 7 ngày
HANDOFF_TTL = 120            # token chuyển giao giữa 2 app: 2 phút (dùng 1 lần, ngắn)


def _secret() -> bytes:
    # 1) Đã có secret → dùng luôn.
    try:
        with open(SSO_SECRET_FILE, "r") as f:
            k = f.read().strip()
            if k:
                return k.encode()
    except Exception:
        pass
    # 2) Chưa có secret: CHỈ tự sinh khi biến môi trường SSO_SECRET_FILE đã được đặt
    #    (chủ ý dùng SSO, trỏ tới CÙNG một file cho mọi app). Nếu CHƯA đặt → KHÔNG
    #    sinh secret ngầm: mỗi app sẽ có secret riêng → hand-off hỏng ÂM THẦM. Thay
    #    vào đó báo lỗi rõ (fail-fast) để lộ ngay cấu hình sai.
    if not os.environ.get("SSO_SECRET_FILE"):
        raise RuntimeError(
            "SSO_SECRET_FILE chưa được đặt. Để dùng đăng nhập một lần (SSO), hãy đặt "
            "biến môi trường SSO_SECRET_FILE trỏ tới CÙNG một file secret cho TẤT CẢ "
            "các app (ví dụ trong run_all.bat). (Nếu không dùng SSO, có thể bỏ qua — "
            "đăng nhập trực tiếp vẫn hoạt động bình thường.)")
    k = _secrets.token_hex(32)
    try:
        os.makedirs(os.path.dirname(SSO_SECRET_FILE) or ".", exist_ok=True)
        with open(SSO_SECRET_FILE, "w") as f:
            f.write(k)
        print(f"[SSO] Đã sinh secret CHUNG mới tại: {SSO_SECRET_FILE}\n"
              f"      → Đảm bảo MỌI app SSO đều trỏ SSO_SECRET_FILE tới đúng file này.")
    except Exception:
        pass
    return k.encode()


def _b64e(b: bytes) -> str:
    return base64.urlsafe_b64encode(b).rstrip(b"=").decode()

def _b64d(s: str) -> bytes:
    return base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))


def issue(payload: dict, ttl: int = DEFAULT_TTL) -> str:
    """Tạo JWT HS256. payload ví dụ: {'sub':'admin','role':'admin','modules':['fab','io']}.

    Tự thêm 'jti' (mã ngẫu nhiên duy nhất) để app nhận có thể CHỐNG DÙNG LẠI token
    chuyển giao (mỗi token chỉ tiêu thụ được 1 lần) — xem /sso trong main.py.
    """
    header = {"alg": "HS256", "typ": "JWT"}
    body = dict(payload)
    body["exp"] = int(time.time()) + ttl
    body["iat"] = int(time.time())
    body.setdefault("jti", _secrets.token_hex(8))
    seg = (_b64e(json.dumps(header, separators=(",", ":")).encode()) + "." +
           _b64e(json.dumps(body, separators=(",", ":")).encode()))
    sig = hmac.new(_secret(), seg.encode(), hashlib.sha256).digest()
    return seg + "." + _b64e(sig)


def verify(token: str) -> dict | None:
    """Trả về payload nếu chữ ký hợp lệ & chưa hết hạn, ngược lại None."""
    if not token or token.count(".") != 2:
        return None
    seg, sig_b64 = token.rsplit(".", 1)
    try:
        expected = hmac.new(_secret(), seg.encode(), hashlib.sha256).digest()
        if not hmac.compare_digest(expected, _b64d(sig_b64)):
            return None
        body = json.loads(_b64d(seg.split(".", 1)[1]))
    except Exception:
        return None
    if body.get("exp", 0) < time.time():
        return None
    return body

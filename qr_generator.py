"""
qr_generator.py — Sinh QR code hàng loạt từ file Mẫu.xlsx
Mỗi assembly → 1 QR card (PNG) + PDF tổng hợp để in

Cài đặt:
    pip install qrcode[pil] pandas openpyxl pillow

Dùng:
    # Tất cả assembly trong file
    python qr_generator.py --ngrok-url https://abc123.ngrok.io

    # Chỉ 1 dự án
    python qr_generator.py --ngrok-url https://abc123.ngrok.io --project M296

    # Chỉ 1 shipment
    python qr_generator.py --ngrok-url https://abc123.ngrok.io --project M296 --shipment 1

Output:
    qr_output/
        M296/
            1A-B-10000.png
            1A-B-10001.png
            ...
            M296_ship1_qr.pdf
        A286/
            ...
"""

import argparse, sys, os
from pathlib import Path
from datetime import datetime

try:
    import qrcode
    from PIL import Image, ImageDraw, ImageFont
    import pandas as pd
    import openpyxl
except ImportError:
    sys.exit("Cài đặt: pip install qrcode[pil] pandas openpyxl pillow")

# ── Quy tắc 1: URL encode an toàn ──────────────────────────────
from urllib.parse import quote as url_quote

from config import (
    PROJECTS_DIR, SHEET_NAME, HEADER_ROW,
    COL_PROJECT, COL_SHIPMENT, COL_ASSEMBLY,
    COL_SIZE, COL_MATERIAL, COL_WEIGHT,
    STAGES, NGROK_DOMAIN_FILE,
)

DEFAULT_PORT = 8000


def read_ngrok_domain() -> str:
    """Đọc ngrok domain đã lưu từ file ngrok_domain.txt."""
    try:
        if NGROK_DOMAIN_FILE.exists():
            return NGROK_DOMAIN_FILE.read_text().strip().rstrip("/")
    except Exception:
        pass
    return ""


def save_ngrok_domain(domain: str):
    """Lưu ngrok domain vào file để dùng lại lần sau."""
    try:
        NGROK_DOMAIN_FILE.write_text(domain.strip().rstrip("/"))
        print(f"[ngrok] Đã lưu domain: {domain}")
    except Exception as e:
        print(f"[ngrok] Không lưu được domain: {e}")


def detect_lan_ip():
    import socket
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"

# ── Card dimensions ───────────────────────────────────────────────
QR_PX     = 280   # QR code size
CARD_W    = 320
CARD_H    = 460   # tăng từ 420 → 460 để chứa thêm dòng DWG
PAD       = 20
BG        = (15, 23, 42)    # dark navy
SURFACE   = (30, 41, 59)    # card surface
ACC_BLUE  = (56, 189, 248)  # #38bdf8
ACC_GREEN = (74, 222, 128)  # #4ade80
DWG_BLUE  = (29, 78, 216)   # #1d4ed8 — nền nút DWG
DWG_SURF  = (239, 246, 255) # #eff6ff — nền strip DWG (trên nền trắng in)
WHITE     = (255, 255, 255)
GRAY      = (100, 116, 139)
DIM       = (71, 85, 105)


def load_font(size, bold=False):
    """Quy tắc 2: Font fallback đảm bảo luôn đọc được — không dùng bitmap default."""
    candidates = [
        "arialbd.ttf" if bold else "arial.ttf",
        "Arial Bold.ttf" if bold else "Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold
            else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold
            else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
        "C:/Windows/Fonts/calibri.ttf",
        "C:/Windows/Fonts/segoeui.ttf",
    ]
    for c in candidates:
        try:
            return ImageFont.truetype(c, size)
        except Exception:
            continue
    # Last resort: scale PIL default (luôn readable ở size >= 10)
    # PIL default font không hỗ trợ size → dùng ImageFont.load_default(size) nếu Pillow >= 10
    try:
        return ImageFont.load_default(size=max(size, 10))
    except TypeError:
        return ImageFont.load_default()


def make_qr_card(url: str, project_id: str, assembly_no: str,
                 size_str: str, material: str, weight: str,
                 shipment: str, stages_done: list[str],
                 dwg_link: str = "") -> Image.Image:
    """Tạo QR card đẹp với thông tin cấu kiện và trạng thái công đoạn."""

    card = Image.new("RGB", (CARD_W, CARD_H), BG)
    draw = ImageDraw.Draw(card)

    # ── Header bar ──
    draw.rectangle([(0, 0), (CARD_W, 44)], fill=SURFACE)
    f_proj = load_font(13, bold=True)
    draw.text((PAD, 14), project_id, font=f_proj, fill=ACC_BLUE)
    ship_txt = f"Ship {shipment}" if shipment else ""
    draw.text((CARD_W - PAD, 14), ship_txt, font=f_proj, fill=GRAY, anchor="ra")

    # ── QR code ──
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M,
                       box_size=7, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    qr_img = qr.make_image(fill_color=(15, 23, 42), back_color=(248, 250, 252)).convert("RGB")
    qr_img = qr_img.resize((QR_PX, QR_PX), Image.LANCZOS)
    # Center QR
    qr_x = (CARD_W - QR_PX) // 2
    card.paste(qr_img, (qr_x, 52))

    # ── Assembly No ──
    y = 52 + QR_PX + 8
    f_asm = load_font(15, bold=True)
    draw.text((CARD_W // 2, y), assembly_no, font=f_asm, fill=WHITE, anchor="mt")

    # ── Info row ──
    y += 24
    f_info = load_font(10)
    info_parts = []
    if size_str:   info_parts.append(size_str[:22])
    if material:   info_parts.append(material[:14])
    if weight:     info_parts.append(f"{weight} kg")
    info_str = "  ·  ".join(info_parts)
    draw.text((CARD_W // 2, y), info_str, font=f_info, fill=GRAY, anchor="mt")

    # ── DWG link strip (chỉ vẽ khi có link) ──
    y += 20
    if dwg_link and dwg_link.lower() not in ("n/a", "na", "none", ""):
        strip_h = 28
        strip_margin = PAD
        sx0, sy0 = strip_margin, y
        sx1, sy1 = CARD_W - strip_margin, y + strip_h

        # Nền strip — dùng màu tối để hòa với card (in trên giấy sẽ thấy contrast)
        draw.rectangle([(sx0, sy0), (sx1, sy1)], fill=(20, 30, 50),
                       outline=(56, 189, 248), width=1)

        # Label "DWG"
        f_dwg_lbl = load_font(8, bold=True)
        draw.text((sx0 + 7, sy0 + 5), "📄 DWG", font=f_dwg_lbl, fill=ACC_BLUE)

        # URL text — cắt ngắn nếu quá dài
        max_chars = 34
        url_display = dwg_link if len(dwg_link) <= max_chars else "…" + dwg_link[-(max_chars - 1):]
        f_dwg_url = load_font(8)
        draw.text((sx0 + 7, sy0 + 17), url_display, font=f_dwg_url, fill=(148, 163, 184))

        y = sy1 + 6  # tiếp tục từ dưới strip
    else:
        pass  # y không đổi, stage dots vẫn ở vị trí cũ

    # ── Stage dots ──
    n = len(STAGES)
    dot_r  = 7
    spacing = (CARD_W - 2 * PAD) // (n - 1)
    x_start = PAD + dot_r

    for i, s in enumerate(STAGES):
        cx = x_start + i * spacing
        done = s["col"] in stages_done
        color = ACC_GREEN if done else DIM

        # connector line
        if i < n - 1:
            draw.line([(cx + dot_r, y + dot_r), (cx + spacing - dot_r, y + dot_r)],
                      fill=DIM, width=1)

        # dot
        draw.ellipse([(cx - dot_r, y), (cx + dot_r, y + dot_r * 2)], fill=color)

        # label
        f_dot = load_font(8)
        short = s["label"][:5]
        draw.text((cx, y + dot_r * 2 + 3), short, font=f_dot, fill=color, anchor="mt")

    # ── Timestamp ──
    y = CARD_H - 16
    f_ts = load_font(8)
    ts = datetime.now().strftime("%Y-%m-%d")
    draw.text((CARD_W // 2, y), f"Generated {ts}", font=f_ts, fill=DIM, anchor="mm")

    return card


def read_data(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=SHEET_NAME, header=HEADER_ROW - 1, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    asm_col = COL_ASSEMBLY.strip()
    df = df.dropna(subset=[asm_col]).reset_index(drop=True)
    df[asm_col] = df[asm_col].str.strip()
    return df


def generate(server_url: str, project_filter: str = None,
             shipment_filter: str = None, out_dir: str = "qr_output"):

    # Find Excel file
    files = list(PROJECTS_DIR.glob("*.xlsx"))
    if not files:
        sys.exit(f"Không có file .xlsx nào trong {PROJECTS_DIR}")
    path = sorted(files, key=lambda f: f.stat().st_mtime, reverse=True)[0]
    print(f"File: {path.name}")

    df = read_data(path)
    print(f"Tổng {len(df)} assembly")

    # Apply filters
    proj_col = COL_PROJECT.strip()
    ship_col = COL_SHIPMENT.strip()
    asm_col  = COL_ASSEMBLY.strip()

    if project_filter:
        df = df[df[proj_col].str.strip() == project_filter]
        print(f"Lọc project={project_filter}: {len(df)} assembly")
    if shipment_filter:
        df = df[df[ship_col].str.strip() == shipment_filter]
        print(f"Lọc shipment={shipment_filter}: {len(df)} assembly")

    if df.empty:
        sys.exit("Không có dữ liệu sau khi lọc.")

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    total = 0

    # Group by project
    for proj_id, grp in df.groupby(proj_col):
        proj_out = out / str(proj_id)
        proj_out.mkdir(parents=True, exist_ok=True)

        # Group by shipment within project
        for ship_id, ship_grp in grp.groupby(ship_col):
            images = []
            print(f"\n  [{proj_id}] Shipment {ship_id} — {len(ship_grp)} assembly")

            for _, row in ship_grp.iterrows():
                assembly_no = str(row.get(asm_col, "")).strip()
                if not assembly_no:
                    continue

                # URL cố định: /track/<project_no>/<assembly_no>
                # Dùng quote giống encodeURIComponent của JS:
                # safe="-_.!~*'()" — giữ các ký tự JS không encode
                # encodeURIComponent JS encode tất cả trừ: A-Z a-z 0-9 - _ . ! ~ * ' ( )
                # Python urllib.parse.quote mặc định safe='/' — phải dùng safe='' hoặc safe giống JS
                # Để nhất quán: dùng quote với safe='' (encode tất cả ký tự đặc biệt)
                # Flask sẽ unquote() đúng với cả 2 cách
                safe_proj = url_quote(str(proj_id), safe="")
                safe_asm  = url_quote(assembly_no, safe="")
                url = f"{server_url.rstrip('/')}/track/{safe_proj}/{safe_asm}"

                # Get stage status
                stages_done = []
                for s in STAGES:
                    val = str(row.get(s["col"], "") or "").strip()
                    if val and val.lower() not in ("nan", "none", ""):
                        stages_done.append(s["col"])

                # Info fields
                size_str = str(row.get(COL_SIZE.strip(), "") or "").strip()
                material = str(row.get(COL_MATERIAL.strip(), "") or "").strip()
                weight   = str(row.get(COL_WEIGHT.strip(), "") or "").strip()
                shipment = str(ship_id).strip()

                # DWG link — bỏ qua N/A
                raw_dwg  = str(row.get("DWG", "") or "").strip()
                dwg_link = "" if raw_dwg.lower() in ("n/a", "na", "none", "") else raw_dwg

                img = make_qr_card(url, str(proj_id), assembly_no,
                                   size_str, material, weight, shipment, stages_done,
                                   dwg_link=dwg_link)

                # Save PNG
                safe_name = assembly_no.replace("/", "_").replace("\\", "_")
                img_path  = proj_out / f"{safe_name}.png"
                img.save(img_path, "PNG")
                images.append(img)
                total += 1
                if total % 50 == 0:
                    print(f"    {total} QR đã tạo...")

            # Quy tắc 3: PDF với page size đồng nhất — resize tất cả về CARD_W x CARD_H
            if images:
                pdf_name = f"{proj_id}_ship{ship_id}_qr.pdf"
                pdf_path = proj_out / pdf_name
                # Đảm bảo tất cả card cùng kích thước trước khi ghép PDF
                std_size = (CARD_W, CARD_H)
                uniform_images = [
                    img.resize(std_size, Image.LANCZOS) if img.size != std_size else img
                    for img in images
                ]
                uniform_images[0].save(
                    pdf_path, save_all=True,
                    append_images=uniform_images[1:],
                    resolution=150,
                )
                print(f"    → PDF: {pdf_path.name} ({len(images)} trang)")

    print(f"\n" + "="*55)
    print(f"✓ Tổng cộng {total} QR code đã tạo")
    print(f"  Output : {out.resolve()}")
    print(f"  Server : {server_url}")
    print("\n📱 Hướng dẫn:")
    print("  1. In file PDF trong từng thư mục project")
    print("  2. Điện thoại và máy chủ phải cùng mạng WiFi")
    print(f"  3. Quét QR → mở {server_url}/track/<assembly_no>")
    print("="*55)


def main():
    parser = argparse.ArgumentParser(description="Sinh QR code hang loat tu file Excel")
    parser.add_argument("--server-url", default=None,
                        help="Ngrok domain co dinh, VD: https://your-name.ngrok-free.app. "
                             "Neu bo trong se dung domain da luu truoc do.")
    parser.add_argument("--port",     default=str(DEFAULT_PORT),
                        help=f"Port server (mac dinh: {DEFAULT_PORT}), chi dung khi khong co ngrok.")
    parser.add_argument("--project",  default=None,
                        help="Loc theo Project No, VD: A286")
    parser.add_argument("--shipment", default=None,
                        help="Loc theo Shipment, VD: 1")
    parser.add_argument("--out",      default="qr_output",
                        help="Thu muc output (mac dinh: qr_output)")
    args = parser.parse_args()

    if args.server_url:
        server_url = args.server_url.rstrip("/")
        if not server_url.startswith("http"):
            server_url = "https://" + server_url
        save_ngrok_domain(server_url)
        print(f"Dung ngrok domain (moi): {server_url}")
    else:
        # Thử đọc domain đã lưu
        saved = read_ngrok_domain()
        if saved:
            server_url = saved
            print(f"Dung ngrok domain (da luu): {server_url}")
            print(f"  -> De thay doi: --server-url https://domain-moi.ngrok-free.app")
        else:
            # Fallback: detect IP LAN
            lan_ip = detect_lan_ip()
            server_url = f"http://{lan_ip}:{args.port}"
            print(f"Chua co ngrok domain. Dung IP LAN: {server_url}")
            print(f"  -> Khuyen nghi dung ngrok: --server-url https://xxx.ngrok-free.app")
            print()

    generate(server_url, args.project, args.shipment, args.out)


if __name__ == "__main__":
    main()

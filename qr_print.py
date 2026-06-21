"""
qr_print.py v2 — Tạo QR card PNG + PDF từ SQLite DB
Tham khảo: qr_generator.py (PIL + qrcode, dark navy style)

Mỗi assembly → 1 QR card PNG (320×460 px)
Mỗi project/shipment → 4 cards/trang A4 → PDF
Tất cả → 1 file ZIP (QR_cards.zip)

pip install qrcode[pil] pillow
"""

import os, zipfile, glob, shutil
from pathlib import Path
from datetime import datetime
from urllib.parse import quote as url_quote

try:
    import qrcode
    from PIL import Image, ImageDraw, ImageFont
    _HAS_PIL = True
except ImportError:
    _HAS_PIL = False

from config import (
    QR_OUT_DIR, QR_ZIP_OUT,
    COL_PROJECT, COL_SHIPMENT, COL_ASSEMBLY,
    COL_SIZE, COL_MATERIAL, COL_WEIGHT, STAGES,
)
from db import get_conn
from ingest import log_error

# ── Card dimensions ────────────────────────────────────────────
QR_PX   = 250        # QR code size
CARD_W  = 310
CARD_H  = 450
PAD     = 16

# Dark navy palette (giống qr_generator.py)
BG        = (13, 21, 38)
SURFACE   = (25, 36, 55)
SURFACE2  = (32, 46, 70)
ACC_CYAN  = (0, 212, 255)
ACC_GREEN = (0, 230, 118)
ACC_AMBER = (245, 197, 66)
ACC_RED   = (255, 71, 87)
WHITE     = (255, 255, 255)
GRAY      = (100, 116, 139)
DIM       = (58, 72, 95)
TEXT_DIM  = (122, 133, 163)

# A4 layout at 150dpi
A4_W, A4_H  = 1240, 1754
CARDS_PER_ROW = 2
CARDS_PER_COL = 2
CARDS_PER_PAGE = CARDS_PER_ROW * CARDS_PER_COL


def _load_font(size: int, bold: bool = False) -> "ImageFont.FreeTypeFont":
    """Font với fallback đảm bảo luôn đọc được."""
    candidates = [
        ("arialbd.ttf" if bold else "arial.ttf"),
        ("Arial Bold.ttf" if bold else "Arial.ttf"),
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
        "C:/Windows/Fonts/seguisb.ttf"  if bold else "C:/Windows/Fonts/segoeui.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold
            else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold
            else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
    ]
    for c in candidates:
        try:
            return ImageFont.truetype(c, size)
        except Exception:
            continue
    try:
        return ImageFont.load_default(size=max(size, 10))
    except TypeError:
        return ImageFont.load_default()


def _text_w(draw: "ImageDraw.ImageDraw", text: str, font) -> int:
    """Chiều rộng text (tương thích Pillow cũ và mới)."""
    try:
        return draw.textlength(text, font=font)
    except Exception:
        return draw.textsize(text, font=font)[0]


def _draw_rounded_rect(draw, xy, radius=6, fill=None, outline=None, width=1):
    """Vẽ rectangle bo góc."""
    x0, y0, x1, y1 = xy
    if fill:
        draw.rectangle([x0 + radius, y0, x1 - radius, y1], fill=fill)
        draw.rectangle([x0, y0 + radius, x1, y1 - radius], fill=fill)
        draw.pieslice([x0, y0, x0 + 2*radius, y0 + 2*radius], 180, 270, fill=fill)
        draw.pieslice([x1 - 2*radius, y0, x1, y0 + 2*radius], 270, 360, fill=fill)
        draw.pieslice([x0, y1 - 2*radius, x0 + 2*radius, y1], 90, 180, fill=fill)
        draw.pieslice([x1 - 2*radius, y1 - 2*radius, x1, y1], 0, 90, fill=fill)
    if outline:
        draw.arc([x0, y0, x0 + 2*radius, y0 + 2*radius], 180, 270, fill=outline, width=width)
        draw.arc([x1 - 2*radius, y0, x1, y0 + 2*radius], 270, 360, fill=outline, width=width)
        draw.arc([x0, y1 - 2*radius, x0 + 2*radius, y1], 90, 180,  fill=outline, width=width)
        draw.arc([x1 - 2*radius, y1 - 2*radius, x1, y1], 0, 90,    fill=outline, width=width)
        draw.line([x0 + radius, y0, x1 - radius, y0], fill=outline, width=width)
        draw.line([x0 + radius, y1, x1 - radius, y1], fill=outline, width=width)
        draw.line([x0, y0 + radius, x0, y1 - radius], fill=outline, width=width)
        draw.line([x1, y0 + radius, x1, y1 - radius], fill=outline, width=width)


def make_qr_card(
    url: str,
    project: str, customer: str, shipment: str,
    item: str,
    qty: str, weight: str, unit: str,
    status: str,
    import_date: str, export_date: str,
    dwg: str = "",
    flow: str = "warehouse",      # v2.6: 'production' | 'painting' | 'warehouse'
    stage_dates: dict = None,     # v2.6: {date_start, date_fitup, date_welding, date_shop_out}
    qc_status: str = "",          # v2.6: PASS | FAIL | ''
) -> "Image.Image":
    """Tạo QR card PNG (310×450). flow xác định màu viền và timeline."""
    # Màu viền theo luồng
    FLOW_COLOR = {
        "production": ACC_GREEN,   # xanh lá = sản xuất
        "painting":   (255, 140, 0),  # cam = painting
        "warehouse":  ACC_CYAN,    # cyan = kho
    }
    accent = FLOW_COLOR.get(flow, ACC_CYAN)

    card = Image.new("RGB", (CARD_W, CARD_H), BG)
    draw = ImageDraw.Draw(card)

    # ── Viền màu theo luồng (3px) ─────────────────────────────
    draw.rectangle([(0, 0), (CARD_W - 1, CARD_H - 1)], outline=accent, width=3)

    # ── 1. Header strip ─────────────────────────────────────────
    hdr_h = 42
    draw.rectangle([(0, 0), (CARD_W, hdr_h)], fill=SURFACE)
    f_brand = _load_font(10, bold=True)
    draw.text((PAD, 7),  "AMECC",      font=f_brand,         fill=accent)
    draw.text((PAD, 21), "ERP SYSTEM", font=_load_font(7),   fill=TEXT_DIM)
    # Flow badge top-right
    flow_label = {"production":"🏭 SX","painting":"🎨 PAINT","warehouse":"📦 KHO"}.get(flow,"")
    if flow_label:
        f_fl = _load_font(8, bold=True)
        tw   = _text_w(draw, flow_label, f_fl)
        sx   = CARD_W - PAD - tw - 8
        _draw_rounded_rect(draw, (sx - 4, 10, sx + tw + 4, 30),
                           radius=4, fill=(0, 30, 20), outline=accent, width=1)
        draw.text((sx, 13), flow_label, font=f_fl, fill=accent)

    # ── 2. Project + Customer bar ────────────────────────────────
    bar_y = hdr_h
    bar_h = 26
    draw.rectangle([(0, bar_y), (CARD_W, bar_y + bar_h)], fill=SURFACE2)
    f_proj = _load_font(11, bold=True)
    draw.text((PAD, bar_y + 7), project, font=f_proj, fill=WHITE)
    cust_short = (customer[:18] + "…") if len(customer) > 18 else customer
    f_cust = _load_font(9)
    cw = _text_w(draw, cust_short, f_cust)
    draw.text((CARD_W - PAD - cw, bar_y + 8), cust_short, font=f_cust, fill=TEXT_DIM)
    draw.line([(0, bar_y + bar_h), (CARD_W, bar_y + bar_h)], fill=DIM, width=1)

    # ── 3. QR code ──────────────────────────────────────────────
    qr_top = bar_y + bar_h + 8
    if url:
        qr = qrcode.QRCode(
            version=None,
            error_correction=qrcode.constants.ERROR_CORRECT_M,
            box_size=6, border=2
        )
        qr.add_data(url)
        qr.make(fit=True)
        qr_img = qr.make_image(
            fill_color=BG, back_color=(245, 248, 252)
        ).convert("RGB")
        qr_img = qr_img.resize((QR_PX, QR_PX), Image.LANCZOS)
        qr_x = (CARD_W - QR_PX) // 2
        frame_pad = 4
        # Frame viền màu theo luồng
        draw.rectangle(
            [qr_x - frame_pad, qr_top - frame_pad,
             qr_x + QR_PX + frame_pad, qr_top + QR_PX + frame_pad],
            fill=(245, 248, 252), outline=accent, width=2
        )
        card.paste(qr_img, (qr_x, qr_top))
    else:
        draw.text((CARD_W // 2, qr_top + QR_PX // 2), "NO URL",
                  font=_load_font(12), fill=GRAY, anchor="mm")

    y = qr_top + QR_PX + 10

    # ── 4. Item / Assembly No ────────────────────────────────────
    f_item = _load_font(14, bold=True)
    item_short = (item[:24] + "…") if len(item) > 24 else item
    draw.text((CARD_W // 2, y), item_short, font=f_item, fill=WHITE, anchor="mt")
    y += 22

    # ── 5. Info row ──────────────────────────────────────────────
    f_info = _load_font(9)
    parts = []
    if qty:    parts.append(f"SL: {qty}")
    if weight: parts.append(f"KL: {weight} kg")
    if unit:   parts.append(unit)
    info_str = "  ·  ".join(parts)
    draw.text((CARD_W // 2, y), info_str, font=f_info, fill=GRAY, anchor="mt")
    y += 16

    # ── 6. DWG strip ─────────────────────────────────────────────
    dwg_val = (dwg or "").strip()
    if dwg_val and dwg_val.lower() not in ("n/a", "na", "none"):
        strip_h = 24
        _draw_rounded_rect(draw, (PAD, y, CARD_W - PAD, y + strip_h),
                           radius=4, fill=(10, 30, 60), outline=ACC_CYAN, width=1)
        f_dwg = _load_font(8, bold=True)
        draw.text((PAD + 6, y + 4), "DWG", font=f_dwg, fill=ACC_CYAN)
        max_chars = 32
        dwg_disp = dwg_val if len(dwg_val) <= max_chars else "…" + dwg_val[-(max_chars-1):]
        draw.text((PAD + 32, y + 4), dwg_disp, font=_load_font(8), fill=(148, 163, 184))
        y += strip_h + 6

    # ── 7. Stage timeline (v2.6) ─────────────────────────────────
    if flow == "production" and stage_dates:
        stages_prod = [
            ("Start",    stage_dates.get("date_start", "")),
            ("Fit-up",   stage_dates.get("date_fitup", "")),
            ("Welding",  stage_dates.get("date_welding", "")),
            ("Shop Out", stage_dates.get("date_shop_out", "")),
        ]
        n = len(stages_prod)
        slot_w = (CARD_W - 2 * PAD) // n
        dot_r  = 5
        line_y = y + dot_r + 2
        for i, (lbl, dt) in enumerate(stages_prod):
            cx    = PAD + i * slot_w + slot_w // 2
            done  = bool(dt)
            color = ACC_GREEN if done else DIM
            if i < n - 1:
                next_cx = PAD + (i + 1) * slot_w + slot_w // 2
                draw.line([(cx + dot_r, line_y), (next_cx - dot_r, line_y)],
                          fill=color, width=1)
            draw.ellipse([(cx - dot_r, y), (cx + dot_r, y + dot_r * 2)],
                         fill=color, outline=ACC_GREEN if done else GRAY, width=1)
            f_lbl = _load_font(7, bold=done)
            lw = _text_w(draw, lbl, f_lbl)
            draw.text((cx - lw // 2, y + dot_r * 2 + 2), lbl,
                      font=f_lbl, fill=ACC_GREEN if done else TEXT_DIM)
        y += dot_r * 2 + 16
    elif flow == "painting":
        # Timeline đơn giản: Nhận → Sơn → Xuất
        stages_paint = [
            ("Nhận",   import_date),
            ("Sơn",    stage_dates.get("paint_date","") if stage_dates else ""),
            ("Xuất",   export_date),
        ]
        n = len(stages_paint)
        slot_w = (CARD_W - 2 * PAD) // n
        dot_r  = 5
        line_y = y + dot_r + 2
        paint_color = (255, 140, 0)
        for i, (lbl, dt) in enumerate(stages_paint):
            cx   = PAD + i * slot_w + slot_w // 2
            done = bool(dt)
            color = paint_color if done else DIM
            if i < n - 1:
                next_cx = PAD + (i + 1) * slot_w + slot_w // 2
                draw.line([(cx + dot_r, line_y), (next_cx - dot_r, line_y)],
                          fill=color, width=1)
            draw.ellipse([(cx - dot_r, y), (cx + dot_r, y + dot_r * 2)],
                         fill=color, outline=paint_color if done else GRAY, width=1)
            f_lbl = _load_font(7, bold=done)
            lw = _text_w(draw, lbl, f_lbl)
            draw.text((cx - lw // 2, y + dot_r * 2 + 2), lbl,
                      font=f_lbl, fill=paint_color if done else TEXT_DIM)
        y += dot_r * 2 + 16
    else:
        # Fallback warehouse
        stages_all = [
            ("PENDING",  ACC_AMBER, status in ("", "PENDING", None)),
            ("IMPORTED", ACC_GREEN, bool(import_date)),
            ("EXPORTED", ACC_CYAN,  bool(export_date)),
        ]
        n = len(stages_all)
        slot_w = (CARD_W - 2 * PAD) // n
        dot_r  = 5
        line_y = y + dot_r + 2
        for i, (label, color, done) in enumerate(stages_all):
            cx = PAD + i * slot_w + slot_w // 2
            if i < n - 1:
                next_cx = PAD + (i + 1) * slot_w + slot_w // 2
                draw.line([(cx + dot_r, line_y), (next_cx - dot_r, line_y)],
                          fill=color if done else DIM, width=1)
            dot_col = color if done else DIM
            draw.ellipse([(cx - dot_r, y), (cx + dot_r, y + dot_r * 2)],
                         fill=dot_col, outline=color, width=1)
            f_lbl = _load_font(7, bold=done)
            lbl_short = label[:8]
            lw = _text_w(draw, lbl_short, f_lbl)
            draw.text((cx - lw // 2, y + dot_r * 2 + 2), lbl_short,
                      font=f_lbl, fill=dot_col)
        y += dot_r * 2 + 16

    # ── 8. QC badge (v2.6) ───────────────────────────────────────
    if qc_status in ("PASS", "FAIL"):
        qc_color = ACC_GREEN if qc_status == "PASS" else ACC_RED
        qc_bg    = (0, 40, 10) if qc_status == "PASS" else (40, 0, 0)
        _draw_rounded_rect(draw, (PAD, y, CARD_W // 2 - 4, y + 18),
                           radius=4, fill=qc_bg, outline=qc_color, width=1)
        f_qc = _load_font(8, bold=True)
        qc_txt = f"QC: {qc_status}"
        draw.text((PAD + 6, y + 2), qc_txt, font=f_qc, fill=qc_color)
        y += 22

    # ── 9. Date row ──────────────────────────────────────────────
    f_date = _load_font(8)
    if import_date:
        draw.text((PAD, y), f"IN: {import_date}", font=f_date, fill=ACC_GREEN)
    if export_date:
        tw = _text_w(draw, f"OUT: {export_date}", f_date)
        draw.text((CARD_W - PAD - tw, y), f"OUT: {export_date}", font=f_date, fill=ACC_CYAN)
    y += 14

    # ── 10. Bottom timestamp ──────────────────────────────────────
    draw.line([(PAD, CARD_H - 18), (CARD_W - PAD, CARD_H - 18)], fill=DIM, width=1)
    ts   = datetime.now().strftime("%d/%m/%Y")
    f_ts = _load_font(7)
    ts_w = _text_w(draw, ts, f_ts)
    draw.text(((CARD_W - ts_w) // 2, CARD_H - 13), ts, font=f_ts, fill=DIM)

    return card
    card = Image.new("RGB", (CARD_W, CARD_H), BG)
    draw = ImageDraw.Draw(card)

    # ── 1. Header strip ─────────────────────────────────────────
    hdr_h = 42
    draw.rectangle([(0, 0), (CARD_W, hdr_h)], fill=SURFACE)
    # Left: AMECC brand
    f_brand = _load_font(10, bold=True)
    draw.text((PAD, 7), "AMECC", font=f_brand, fill=ACC_CYAN)
    draw.text((PAD, 21), "ERP SYSTEM", font=_load_font(7), fill=TEXT_DIM)
    # Right: shipment badge
    ship_txt = f"LOT {shipment}" if shipment else ""
    if ship_txt:
        f_ship = _load_font(9, bold=True)
        tw = _text_w(draw, ship_txt, f_ship)
        sx = CARD_W - PAD - tw - 8
        _draw_rounded_rect(draw, (sx - 4, 12, sx + tw + 4, 30), radius=4,
                           fill=(0, 60, 80), outline=ACC_CYAN, width=1)
        draw.text((sx, 14), ship_txt, font=f_ship, fill=ACC_CYAN)

    # ── 2. Project + Customer bar ────────────────────────────────
    bar_y = hdr_h
    bar_h = 26
    draw.rectangle([(0, bar_y), (CARD_W, bar_y + bar_h)], fill=SURFACE2)
    f_proj = _load_font(11, bold=True)
    draw.text((PAD, bar_y + 7), project, font=f_proj, fill=WHITE)
    cust_short = (customer[:18] + "…") if len(customer) > 18 else customer
    f_cust = _load_font(9)
    cw = _text_w(draw, cust_short, f_cust)
    draw.text((CARD_W - PAD - cw, bar_y + 8), cust_short, font=f_cust, fill=TEXT_DIM)
    # Separator line
    draw.line([(0, bar_y + bar_h), (CARD_W, bar_y + bar_h)], fill=DIM, width=1)

    # ── 3. QR code ──────────────────────────────────────────────
    qr_top = bar_y + bar_h + 8
    if url:
        qr = qrcode.QRCode(
            version=None,
            error_correction=qrcode.constants.ERROR_CORRECT_M,
            box_size=6, border=2
        )
        qr.add_data(url)
        qr.make(fit=True)
        qr_img = qr.make_image(
            fill_color=BG, back_color=(245, 248, 252)
        ).convert("RGB")
        qr_img = qr_img.resize((QR_PX, QR_PX), Image.LANCZOS)
        qr_x = (CARD_W - QR_PX) // 2
        # White border frame
        frame_pad = 4
        draw.rectangle(
            [qr_x - frame_pad, qr_top - frame_pad,
             qr_x + QR_PX + frame_pad, qr_top + QR_PX + frame_pad],
            fill=(245, 248, 252)
        )
        card.paste(qr_img, (qr_x, qr_top))
    else:
        draw.text((CARD_W // 2, qr_top + QR_PX // 2), "NO URL",
                  font=_load_font(12), fill=GRAY, anchor="mm")

    y = qr_top + QR_PX + 10

    # ── 4. Item / Assembly No ────────────────────────────────────
    f_item = _load_font(14, bold=True)
    item_short = (item[:24] + "…") if len(item) > 24 else item
    draw.text((CARD_W // 2, y), item_short, font=f_item, fill=WHITE, anchor="mt")
    y += 22

    # ── 5. Info row (qty · weight · unit) ───────────────────────
    f_info = _load_font(9)
    parts = []
    if qty:     parts.append(f"SL: {qty}")
    if weight:  parts.append(f"KL: {weight} kg")
    if unit:    parts.append(unit)
    info_str = "  ·  ".join(parts)
    draw.text((CARD_W // 2, y), info_str, font=f_info, fill=GRAY, anchor="mt")
    y += 16

    # ── 6. DWG strip (ẩn nếu trống) ─────────────────────────────
    dwg_val = (dwg or "").strip()
    if dwg_val and dwg_val.lower() not in ("n/a", "na", "none"):
        strip_h = 24
        _draw_rounded_rect(draw, (PAD, y, CARD_W - PAD, y + strip_h),
                           radius=4, fill=(10, 30, 60), outline=ACC_CYAN, width=1)
        f_dwg = _load_font(8, bold=True)
        draw.text((PAD + 6, y + 4), "DWG", font=f_dwg, fill=ACC_CYAN)
        max_chars = 32
        dwg_disp = dwg_val if len(dwg_val) <= max_chars else "…" + dwg_val[-(max_chars-1):]
        draw.text((PAD + 32, y + 4), dwg_disp, font=_load_font(8), fill=(148, 163, 184))
        y += strip_h + 6

    # ── 7. Stage indicators ─────────────────────────────────────
    stages_all = [
        ("PENDING",  ACC_AMBER,  status in ("", "PENDING", None)),
        ("IMPORTED", ACC_GREEN,  bool(import_date)),
        ("EXPORTED", ACC_CYAN,   bool(export_date)),
    ]
    n_stages = len(stages_all)
    slot_w = (CARD_W - 2 * PAD) // n_stages
    dot_r = 5
    line_y = y + dot_r + 2

    for i, (label, color, done) in enumerate(stages_all):
        cx = PAD + i * slot_w + slot_w // 2
        # Connector line to next
        if i < n_stages - 1:
            next_cx = PAD + (i + 1) * slot_w + slot_w // 2
            line_col = color if done else DIM
            draw.line([(cx + dot_r, line_y), (next_cx - dot_r, line_y)],
                      fill=line_col, width=1)
        # Dot
        dot_col = color if done else DIM
        draw.ellipse(
            [(cx - dot_r, y), (cx + dot_r, y + dot_r * 2)],
            fill=dot_col,
            outline=color, width=1
        )
        # Label
        f_lbl = _load_font(7, bold=done)
        lbl_short = label[:8]
        lw = _text_w(draw, lbl_short, f_lbl)
        draw.text((cx - lw // 2, y + dot_r * 2 + 2), lbl_short,
                  font=f_lbl, fill=dot_col)

    y += dot_r * 2 + 14

    # ── 8. Date row (nhập/xuất) ──────────────────────────────────
    f_date = _load_font(8)
    if import_date:
        draw.text((PAD, y), f"IN: {import_date}", font=f_date, fill=ACC_GREEN)
    if export_date:
        tw = _text_w(draw, f"OUT: {export_date}", f_date)
        draw.text((CARD_W - PAD - tw, y), f"OUT: {export_date}", font=f_date, fill=ACC_CYAN)
    y += 14

    # ── 9. Bottom separator + timestamp ─────────────────────────
    draw.line([(PAD, CARD_H - 18), (CARD_W - PAD, CARD_H - 18)], fill=DIM, width=1)
    ts = datetime.now().strftime("%d/%m/%Y")
    f_ts = _load_font(7)
    ts_w = _text_w(draw, ts, f_ts)
    draw.text(((CARD_W - ts_w) // 2, CARD_H - 13), ts, font=f_ts, fill=DIM)

    return card


def _cards_to_a4_pdf(cards: list, pdf_path: str):
    """Ghép list cards thành file PDF, 4 cards mỗi trang A4 (2×2)."""
    if not cards:
        return
    pages = []
    margin_x = (A4_W - CARDS_PER_ROW * CARD_W) // (CARDS_PER_ROW + 1)
    margin_y = (A4_H - CARDS_PER_COL * CARD_H) // (CARDS_PER_COL + 1)

    # Positions (row, col) → (x, y)
    positions = []
    for row in range(CARDS_PER_COL):
        for col in range(CARDS_PER_ROW):
            x = margin_x + col * (CARD_W + margin_x)
            y = margin_y + row * (CARD_H + margin_y)
            positions.append((x, y))

    # Chia thành từng trang
    for page_idx in range(0, len(cards), CARDS_PER_PAGE):
        page_cards = cards[page_idx: page_idx + CARDS_PER_PAGE]
        page = Image.new("RGB", (A4_W, A4_H), (20, 30, 50))
        # Subtle grid lines
        draw_p = ImageDraw.Draw(page)
        draw_p.rectangle([(0, 0), (A4_W - 1, A4_H - 1)],
                          outline=(35, 50, 70), width=2)
        for i, card in enumerate(page_cards):
            x, y = positions[i]
            # Drop shadow
            shadow = Image.new("RGBA", (CARD_W + 6, CARD_H + 6), (0, 0, 0, 0))
            shadow_draw = ImageDraw.Draw(shadow)
            shadow_draw.rectangle([(3, 3), (CARD_W + 5, CARD_H + 5)],
                                   fill=(0, 0, 0, 80))
            page.paste(shadow.convert("RGB"), (x + 2, y + 2))
            page.paste(card, (x, y))
        pages.append(page)

    os.makedirs(os.path.dirname(pdf_path) or ".", exist_ok=True)
    pages[0].save(
        pdf_path, "PDF", save_all=True,
        append_images=pages[1:], resolution=150
    )


def generate_qr_cards(base_url: str,
                      project_filter: str = None,
                      shipment_filter: str = None,
                      module: str = "all") -> dict:
    """
    Đọc từ DB → tạo PNG card + PDF → ZIP.
    module: 'production' | 'painting' | 'all'
    Returns: {projects, cards, pdfs, zip_path}
    """
    if not _HAS_PIL:
        raise RuntimeError("Cần cài: pip install qrcode[pil] pillow")

    base_url = base_url.rstrip("/")

    # ── 1. Lấy dữ liệu từ cả 2 bảng ────────────────────────────
    all_rows = []

    def _fetch(tbl, flow):
        sql    = f"SELECT *, '{flow}' AS _flow FROM {tbl} WHERE 1=1"
        params = []
        if project_filter:
            sql += " AND project=?"; params.append(project_filter)
        if shipment_filter:
            sql += " AND shipment=?"; params.append(shipment_filter)
        sql += " ORDER BY project, shipment, item"
        with get_conn() as conn:
            try:
                return [dict(r) for r in conn.execute(sql, params).fetchall()]
            except Exception as e:
                log_error(f"qr_fetch_{tbl}", e)
                return []

    if module in ("all", "production"):
        all_rows += _fetch("production_items", "production")
    if module in ("all", "painting"):
        all_rows += _fetch("painting_items",   "painting")
    # Fallback: bảng items cũ nếu không có gì
    if not all_rows and module == "all":
        all_rows += _fetch("items", "warehouse")

    if not all_rows:
        return {"projects": 0, "cards": 0, "pdfs": [], "zip_path": ""}

    # ── 2. Chuẩn bị thư mục output ──────────────────────────────
    out_root = Path(QR_OUT_DIR)
    out_root.mkdir(parents=True, exist_ok=True)

    total_cards = 0
    pdf_paths   = []
    png_paths   = []

    import shutil as _sh
    try:
        if project_filter:
            for suffix in ("", "_SX", "_PAINT"):
                d = out_root / (project_filter + suffix)
                if d.exists(): _sh.rmtree(d, ignore_errors=True)
        else:
            for child in out_root.iterdir():
                if child.is_dir(): _sh.rmtree(child, ignore_errors=True)
    except Exception as e:
        log_error("qr_clean_out", e)

    # ── 3. Group: project + flow → shipment ─────────────────────
    from collections import defaultdict
    by_proj_flow: dict = defaultdict(lambda: defaultdict(list))
    for r in all_rows:
        proj = r.get("project", "UNKNOWN") or "UNKNOWN"
        flow = r.get("_flow", "warehouse")
        ship = str(r.get("shipment", "") or "").strip() or "N_A"
        by_proj_flow[(proj, flow)][ship].append(r)

    for (proj, flow), ships in by_proj_flow.items():
        # Tên thư mục phân biệt luồng
        dir_suffix = "_SX" if flow == "production" else "_PAINT" if flow == "painting" else ""
        proj_dir   = out_root / (proj + dir_suffix)
        proj_dir.mkdir(exist_ok=True)

        for ship, items in ships.items():
            ship_cards = []
            print(f"  [{proj}|{flow}] Shipment {ship} — {len(items)} items")

            for r in items:
                item_no    = str(r.get("item", "") or "")
                customer   = str(r.get("customer", "") or "")
                qty        = str(r.get("quantity", "") or "")
                weight     = str(r.get("weight", "") or "")
                unit       = str(r.get("unit", "") or "")
                status     = str(r.get("status", "") or "PENDING")
                imp_date   = str(r.get("import_date", "") or "")
                exp_date   = str(r.get("export_date", "") or "")
                dwg        = str(r.get("dwg", "") or "")
                qr_id      = str(r.get("qr_id", "") or "")
                qc_status  = str(r.get("qc_status", "") or "")

                # stage_dates cho production và painting
                stage_dates = {}
                if flow == "production":
                    stage_dates = {
                        "date_start":    str(r.get("date_start", "") or ""),
                        "date_fitup":    str(r.get("date_fitup", "") or ""),
                        "date_welding":  str(r.get("date_welding", "") or ""),
                        "date_shop_out": str(r.get("date_shop_out", "") or ""),
                    }
                elif flow == "painting":
                    stage_dates = {
                        "paint_date": str(r.get("paint_date", "") or ""),
                    }

                # Build URL — qr_id đã có prefix PROD-/PAINT-
                if qr_id:
                    url = f"{base_url}/track?id={url_quote(qr_id, safe='')}"
                else:
                    safe_p = url_quote(proj, safe="")
                    safe_i = url_quote(item_no, safe="")
                    url = f"{base_url}/track?id={safe_p}/{safe_i}"

                try:
                    img = make_qr_card(
                        url=url,
                        project=proj, customer=customer, shipment=ship,
                        item=item_no,
                        qty=qty, weight=weight, unit=unit,
                        status=status,
                        import_date=imp_date, export_date=exp_date,
                        dwg=dwg,
                        flow=flow,
                        stage_dates=stage_dates,
                        qc_status=qc_status,
                    )
                    safe_name = item_no.replace("/", "_").replace("\\", "_")
                    png_path  = proj_dir / f"{safe_name}.png"
                    img.save(str(png_path), "PNG")
                    png_paths.append(png_path)
                    ship_cards.append(img)
                    total_cards += 1
                except Exception as e:
                    log_error(f"qr_card_{proj}_{item_no}", e)

            if ship_cards:
                safe_ship = ship.replace("/", "_")
                pdf_path  = str(proj_dir / f"{proj}{dir_suffix}_ship{safe_ship}.pdf")
                try:
                    _cards_to_a4_pdf(ship_cards, pdf_path)
                    pdf_paths.append(pdf_path)
                except Exception as e:
                    log_error(f"qr_pdf_{proj}_{ship}", e)

    # ── 4. Đóng gói ZIP ─────────────────────────────────────────
    zip_path = QR_ZIP_OUT
    try:
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for pdf in pdf_paths:
                arcname = os.path.relpath(pdf, str(out_root))
                zf.write(pdf, arcname)
            # Chỉ thêm PNG vừa tạo trong lần này (không glob toàn thư mục → tránh
            # lẫn file cũ của dự án khác)
            for png in png_paths:
                arcname = str(Path(png).relative_to(out_root))
                zf.write(str(png), arcname)
        print(f"\n[QR] ZIP: {zip_path} ({total_cards} cards, {len(pdf_paths)} PDFs)")
    except Exception as e:
        log_error("qr_zip", e)
        zip_path = ""

    return {
        "projects": len(by_proj),
        "cards":    total_cards,
        "pdfs":     [os.path.basename(p) for p in pdf_paths],
        "zip_path": zip_path,
    }


# ── Backward-compat stub (routes cũ gọi generate_qr_print) ──
def generate_qr_print(base_url: str, projects: list = None) -> int:
    """Wrapper tương thích ngược — gọi generate_qr_cards và trả về số cards."""
    result = generate_qr_cards(base_url)
    return result.get("cards", 0)

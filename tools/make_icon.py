"""生成「多表合成工具」的 .ico 图标（多尺寸）。

设计：蓝色渐变圆角底 + 层叠表格卡片（后卡半透明、前卡白底带蓝色表头与网格），
表达"多张表格叠合成一张"。每个尺寸单独按比例绘制后再 LANCZOS 缩小，
避免小尺寸（16/20/24）网格线糊死。

输出：
  assets/app.ico   多尺寸图标（16~256，<=128 用 32bpp DIB，256 用 PNG）
  assets/app_256.png  预览用大图
"""
from __future__ import annotations

import io
import os
import struct

from PIL import Image, ImageDraw

SS = 4  # 超采样倍数

# 配色
C_TOP = (0x6E, 0xAA, 0xFC)      # 渐变起点（浅亮蓝）
C_BOT = (0x25, 0x54, 0xC8)      # 渐变终点（深蓝）
C_HEADER = (0x2E, 0x6B, 0xE6)   # 表头蓝
C_GRID = (0x9F, 0xBF, 0xF0)     # 网格线浅蓝
C_MARK = (0x2B, 0xA5, 0x63)     # 合并徽章绿


def _rgba(c, a=255):
    return (c[0], c[1], c[2], a)


def _vertical_gradient(w, h, top, bot):
    img = Image.new("RGBA", (w, h))
    d = ImageDraw.Draw(img)
    for y in range(h):
        t = y / max(1, h - 1)
        d.line(
            [(0, y), (w - 1, y)],
            fill=(
                int(top[0] + (bot[0] - top[0]) * t),
                int(top[1] + (bot[1] - top[1]) * t),
                int(top[2] + (bot[2] - top[2]) * t),
                255,
            ),
        )
    return img


def render(px: int) -> Image.Image:
    """按目标尺寸绘制一张 RGBA 图（内部超采样）。"""
    W = px * SS
    u = lambda v: v * W  # noqa: E731  比例 -> 像素

    # 1. 圆角底色
    margin = u(0.040)
    radius = u(0.235)
    mask = Image.new("L", (W, W), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        [margin, margin, W - 1 - margin, W - 1 - margin], radius=radius, fill=255
    )
    bg = _vertical_gradient(W, W, C_TOP, C_BOT)
    img = Image.composite(bg, Image.new("RGBA", (W, W), (0, 0, 0, 0)), mask)

    simple = px <= 24  # 极小尺寸走简化渲染

    # 2. 后卡（半透明白，向左上错位）
    back = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    ImageDraw.Draw(back).rounded_rectangle(
        [u(0.150), u(0.115), u(0.715), u(0.520)],
        radius=u(0.080),
        fill=(255, 255, 255, 130),
    )
    img.alpha_composite(back)

    # 3. 前卡（白底 + 蓝表头 + 网格）
    x0, y0, x1, y1 = u(0.235), u(0.268), u(0.868), u(0.900)
    cr = u(0.082)
    card_mask = Image.new("L", (W, W), 0)
    ImageDraw.Draw(card_mask).rounded_rectangle([x0, y0, x1, y1], radius=cr, fill=255)

    body = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    bd = ImageDraw.Draw(body)
    bd.rounded_rectangle([x0, y0, x1, y1], radius=cr, fill=(255, 255, 255, 255))

    head = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    hd = ImageDraw.Draw(head)
    head_h = u(0.112)
    hd.rounded_rectangle(
        [x0, y0, x1, y0 + head_h + cr], radius=cr, fill=_rgba(C_HEADER)
    )
    hd.rectangle([x0, y0 + head_h, x1, y0 + head_h + cr], fill=_rgba(C_HEADER))
    # 表头内三段短白条（列标题占位）
    if not simple:
        bar_h = max(SS * 1.4, u(0.021))
        for i in range(3):
            bx = 0.290 + i * 0.205
            hd.rounded_rectangle(
                [u(bx), y0 + head_h * 0.40, u(bx) + u(0.115), y0 + head_h * 0.40 + bar_h],
                radius=bar_h / 2,
                fill=(255, 255, 255, 215),
            )
    body = Image.composite(body, Image.new("RGBA", (W, W), (0, 0, 0, 0)), card_mask)
    body.alpha_composite(Image.composite(head, Image.new("RGBA", (W, W), (0, 0, 0, 0)), card_mask))

    # 网格线：简单版只保留一条横线，避免小尺寸糊死
    gd = ImageDraw.Draw(body)
    lw = max(SS * 1.3, u(0.015))
    body_top = y0 + head_h
    gx = (x0 + x1) / 2 - u(0.012)
    gd.line([(gx, body_top + u(0.014)), (gx, y1 - u(0.028))], fill=_rgba(C_GRID), width=int(lw))
    ys = [0.55] if simple else [0.52, 0.76]
    for rel in ys:
        gy = body_top + (y1 - body_top) * rel
        gd.line([(x0 + u(0.018), gy), (x1 - u(0.018), gy)], fill=_rgba(C_GRID), width=int(lw))
    img.alpha_composite(body)

    # 4. 右下角绿色小徽章（"合成"提示）
    if not simple:
        bx, by, br = u(0.760), u(0.800), u(0.098)
        badge = Image.new("RGBA", (W, W), (0, 0, 0, 0))
        bdd = ImageDraw.Draw(badge)
        bdd.ellipse([bx - br, by - br, bx + br, by + br], fill=(255, 255, 255, 255))
        inner = br * 0.78
        bdd.ellipse([bx - inner, by - inner, bx + inner, by + inner], fill=_rgba(C_MARK))
        # 白色加号
        pw = max(SS * 1.2, inner * 0.30)
        pl = inner * 0.56
        bdd.rounded_rectangle([bx - pl, by - pw / 2, bx + pl, by + pw / 2], radius=pw / 2, fill=(255, 255, 255, 255))
        bdd.rounded_rectangle([bx - pw / 2, by - pl, bx + pw / 2, by + pl], radius=pw / 2, fill=(255, 255, 255, 255))
        img.alpha_composite(badge)

    return img.resize((px, px), Image.LANCZOS)


def dib_bytes(img: Image.Image) -> bytes:
    """把 RGBA 图编码成 ICO 内嵌的 32bpp DIB（含 AND 掩码）。"""
    w, h = img.size
    px = img.load()
    pix_rows = []
    for y in range(h - 1, -1, -1):
        row = bytearray()
        for x in range(w):
            r, g, b, a = px[x, y]
            row += bytes((b, g, r, a))
        while len(row) % 4:
            row.append(0)
        pix_rows.append(bytes(row))
    pix_data = b"".join(pix_rows)

    stride = ((w + 31) // 32) * 4
    mask_rows = []
    for y in range(h - 1, -1, -1):
        bits = bytearray(stride)
        for x in range(w):
            if px[x, y][3] < 128:
                bits[x >> 3] |= 0x80 >> (x & 7)
        mask_rows.append(bytes(bits))
    mask_data = b"".join(mask_rows)

    header = struct.pack(
        "<IiiHHIIiiII",
        40, w, h * 2, 1, 32, 0, len(pix_data) + len(mask_data), 0, 0, 0, 0,
    )
    return header + pix_data + mask_data


def png_bytes(img: Image.Image) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def write_ico(path: str, sizes=(16, 20, 24, 32, 40, 48, 64, 96, 128, 256)):
    blobs = []
    for s in sizes:
        im = render(s)
        blobs.append((s, png_bytes(im) if s >= 256 else dib_bytes(im)))

    offset = 6 + 16 * len(blobs)
    entries = []
    for s, blob in blobs:
        entries.append(
            struct.pack("<BBBBHHII", 0 if s >= 256 else s, 0 if s >= 256 else s, 0, 0, 1, 32, len(blob), offset)
        )
        offset += len(blob)
    data = struct.pack("<HHH", 0, 1, len(blobs)) + b"".join(entries) + b"".join(b for _, b in blobs)
    with open(path, "wb") as f:
        f.write(data)
    return os.path.getsize(path)


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    assets = os.path.abspath(os.path.join(here, "..", "assets"))
    os.makedirs(assets, exist_ok=True)
    ico = os.path.join(assets, "app.ico")
    size = write_ico(ico)
    big = render(256)
    big.save(os.path.join(assets, "app_256.png"))
    render(48).save(os.path.join(assets, "app_48.png"))
    render(16).save(os.path.join(assets, "app_16.png"))
    print(f"OK {ico} {size} bytes")

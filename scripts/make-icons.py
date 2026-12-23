#!/usr/bin/env python3
"""开发时生成应用图标 / 托盘图标（依赖 Pillow）。"""
from pathlib import Path
import subprocess
from PIL import Image, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets"
ASSETS.mkdir(exist_ok=True)
S = 4  # 超采样
N = 1024

def spark(draw, cx, cy, rx, ry, fill, pinch=0.16, points=4):
    """四芒星：菱形边向内凹。"""
    pts = []
    for i in range(points * 2):
        import math
        ang = -math.pi / 2 + i * math.pi / points
        r_x, r_y = (rx, ry)
        # 顶点 / 凹点交替
        if i % 2 == 1:
            r_x *= pinch
            r_y *= pinch
        pts.append((cx + math.cos(ang) * r_x, cy + math.sin(ang) * r_y))
    draw.polygon(pts, fill=fill)

def make_master():
    img = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # 底：深色圆角方块
    d.rounded_rectangle((56, 56, 968, 968), radius=226, fill=(29, 26, 22, 255))
    # 内描边
    d.rounded_rectangle((82, 82, 942, 942), radius=204, outline=(65, 56, 45, 255), width=8)
    # 左上微光
    glow = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    gd = ImageDraw.Draw(glow)
    gd.ellipse((160, 80, 620, 520), fill=(255, 205, 126, 30))
    glow = glow.filter(ImageFilter.GaussianBlur(90))
    mask = Image.new("L", (N, N), 0)
    ImageDraw.Draw(mask).rounded_rectangle((56, 56, 968, 968), radius=226, fill=255)
    img.paste(glow, (0, 0), Image.composite(glow.split()[3], Image.new("L", (N, N), 0), mask))
    d = ImageDraw.Draw(img)
    # 主星芒（暖金）
    spark(d, 486, 492, 300, 330, (255, 205, 122, 255), pinch=0.145)
    spark(d, 486, 492, 216, 240, (255, 229, 170, 255), pinch=0.12)
    spark(d, 486, 492, 150, 160, (255, 246, 216, 255), pinch=0.1)
    # 小星
    spark(d, 742, 300, 60, 66, (255, 224, 164, 245), pinch=0.15)
    spark(d, 770, 706, 44, 48, (255, 224, 164, 220), pinch=0.15)
    spark(d, 282, 748, 36, 40, (255, 224, 164, 200), pinch=0.15)
    # 小圆点
    d.ellipse((732, 712, 748, 728), fill=(255, 224, 164, 200))
    d.ellipse((268, 318, 280, 330), fill=(255, 224, 164, 170))
    d.ellipse((804, 420, 816, 432), fill=(255, 224, 164, 170))
    img.save(ASSETS / "icon.png")
    return img

master = make_master()

# ---- icns ----
iconset = ROOT / "build" / "icon.iconset"
iconset.mkdir(parents=True, exist_ok=True)
sizes = [16, 32, 128, 256, 512]
for s in sizes:
    master.resize((s, s), Image.LANCZOS).save(iconset / f"icon_{s}x{s}.png")
    master.resize((s * 2, s * 2), Image.LANCZOS).save(iconset / f"icon_{s}x{s}@2x.png")
subprocess.run(["iconutil", "-c", "icns", str(iconset), "-o", str(ASSETS / "icon.icns")], check=True)

# ---- ico (Windows 应用图标) ----
master.save(ASSETS / "icon.ico", format="ICO", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])

# ---- 托盘 template（macOS 菜单栏黑透明）----
def make_tray_template(size=32):
    img = Image.new("RGBA", (size * S, size * S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    c = size * S / 2
    spark(d, c, c, size * S * 0.46, size * S * 0.46, (0, 0, 0, 255), pinch=0.17)
    # 中心镂空小菱形，让图标更轻
    spark(d, c, c, size * S * 0.17, size * S * 0.17, (0, 0, 0, 0), pinch=0.18)
    return img.resize((size, size), Image.LANCZOS)

make_tray_template(22).save(ASSETS / "trayTemplate.png")
make_tray_template(44).save(ASSETS / "trayTemplate@2x.png")

# ---- Windows 托盘彩色图标 ----
master.resize((48, 48), Image.LANCZOS).save(ASSETS / "tray.png")
print("icons written to", ASSETS)

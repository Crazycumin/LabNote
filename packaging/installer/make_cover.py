"""Generate the LabNote installer cover image."""

from PIL import Image, ImageDraw, ImageFont

W, H = 720, 230
S = 3
img = Image.new("RGB", (W * S, H * S), "#0f766e")
d = ImageDraw.Draw(img)

# 背景渐变
for y in range(H * S):
    t = y / (H * S)
    r = int(15 + (13 - 15) * t)
    g = int(118 + (148 - 118) * t)
    b = int(110 + (136 - 110) * t)
    d.line([(0, y), (W * S, y)], fill=(r, g, b))

# 右侧装饰圆环与烧瓶线条
d.ellipse([W * S - 230 * S, 26 * S, W * S + 40 * S, 260 * S], outline=(255, 255, 255, 30), width=2 * S)
d.ellipse([W * S - 170 * S, 66 * S, W * S + 20 * S, 230 * S], outline=(255, 255, 255, 30), width=1 * S)

# 烧瓶图标
cx, cy = 78 * S, 104 * S
d.rounded_rectangle([cx - 34 * S, cy - 56 * S, cx + 34 * S, cy + 56 * S], radius=14 * S, fill=(255, 255, 255))
d.polygon([(cx - 18 * S, cy - 28 * S), (cx + 18 * S, cy - 28 * S), (cx + 30 * S, cy + 30 * S),
           (cx - 30 * S, cy + 30 * S)], fill=(15, 118, 110))
d.rectangle([cx - 22 * S, cy + 8 * S, cx + 22 * S, cy + 28 * S], fill=(255, 255, 255))
d.rectangle([cx - 6 * S, cy - 64 * S, cx + 6 * S, cy - 48 * S], fill=(255, 255, 255))


def font(path, size, index=0):
    return ImageFont.truetype(path, size * S, index=index)


f_title = font("C:/Windows/Fonts/msyhbd.ttc", 42)
f_sub = font("C:/Windows/Fonts/msyh.ttc", 19)
f_meta = font("C:/Windows/Fonts/msyh.ttc", 14)

d.text((142 * S, 64 * S), "LabNote", font=f_title, fill=(255, 255, 255))
d.text((145 * S, 128 * S), "本地实验工作台 · Windows 安装程序", font=f_sub, fill=(218, 241, 238))
d.text((145 * S, 168 * S), "数据保存在本机 · 手机/电脑通过浏览器访问 · 零第三方运行时依赖",
       font=f_meta, fill=(190, 227, 222))

img = img.resize((W, H), Image.LANCZOS)
img.save("packaging/installer/cover.png")
print("saved packaging/installer/cover.png")

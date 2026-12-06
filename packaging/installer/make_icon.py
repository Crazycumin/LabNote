"""Generate LabNote app/installer icon."""

from PIL import Image, ImageDraw

S = 4
size = 256
img = Image.new("RGBA", (size * S, size * S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
# 圆角底板
d.rounded_rectangle([8 * S, 8 * S, (size - 8) * S, (size - 8) * S], radius=52 * S,
                    fill=(15, 118, 110, 255))
# 烧瓶轮廓
cx, cy = 128 * S, 132 * S
d.polygon([(cx - 34 * S, cy - 62 * S), (cx + 34 * S, cy - 62 * S),
           (cx + 58 * S, cy + 52 * S), (cx - 58 * S, cy + 52 * S)],
          fill=(255, 255, 255, 255))
d.rectangle([cx - 12 * S, cy - 82 * S, cx + 12 * S, cy - 60 * S], fill=(255, 255, 255, 255))
# 液面
d.rectangle([cx - 44 * S, cy + 10 * S, cx + 44 * S, cy + 44 * S], fill=(15, 118, 110, 255))
d.rectangle([cx - 30 * S, cy + 20 * S, cx + 30 * S, cy + 44 * S], fill=(255, 255, 255, 255))
# 高光
d.ellipse([cx - 22 * S, cy - 36 * S, cx - 6 * S, cy - 16 * S], fill=(255, 255, 255, 210))

img = img.resize((size, size), Image.LANCZOS)
img.save("packaging/installer/labnote.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
img.save("packaging/installer/labnote.png")
print("saved icon")

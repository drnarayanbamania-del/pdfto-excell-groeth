from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

out = Path("assets/tech_bamania.ico")
out.parent.mkdir(parents=True, exist_ok=True)

size = 256
image = Image.new("RGBA", (size, size), (16, 35, 63, 255))
draw = ImageDraw.Draw(image)
draw.rounded_rectangle((12, 12, 244, 244), radius=42, fill=(16, 35, 63, 255), outline=(213, 173, 85, 255), width=10)

font_path = "C:/Windows/Fonts/arialbd.ttf"
try:
    font = ImageFont.truetype(font_path, 104)
except OSError:
    font = ImageFont.load_default()

text = "TB"
bbox = draw.textbbox((0, 0), text, font=font, stroke_width=0)
x = (size - (bbox[2] - bbox[0])) / 2 - bbox[0]
y = (size - (bbox[3] - bbox[1])) / 2 - bbox[1] - 4
draw.text((x, y), text, font=font, fill=(245, 215, 142, 255))

image.save(out, format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
print(f"Generated {out}")

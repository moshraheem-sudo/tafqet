"""Generate Tafqeet Pro's simple, scalable Windows icon."""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent
size = 512
image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
draw = ImageDraw.Draw(image)
draw.rounded_rectangle((24, 24, 488, 488), radius=112, fill="#273B91")
draw.rounded_rectangle((34, 34, 478, 478), radius=102, outline="#5268CA", width=4)
font = ImageFont.truetype("C:/Windows/Fonts/tahoma.ttf", 300)
draw.text((256, 239), "ت", font=font, anchor="mm", fill="#FFFFFF")
draw.rounded_rectangle((156, 391, 356, 409), radius=9, fill="#F2C66D")
image.save(ROOT / "TafqeetProicon.png")
image.save(ROOT / "TafqeetProicon.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])

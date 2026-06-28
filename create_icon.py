"""Generate a simple app icon."""
from PIL import Image, ImageDraw, ImageFont
import os

size = 512
img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
draw = ImageDraw.Draw(img)

# Background circle
draw.ellipse([0, 0, size, size], fill="#1E6FDB")

# House shape
house_color = "white"
# Roof
draw.polygon([(256, 100), (100, 260), (412, 260)], fill=house_color)
# Body
draw.rectangle([150, 255, 362, 400], fill=house_color)
# Door
draw.rectangle([210, 310, 302, 400], fill="#1E6FDB")
# Columns (Excel lines)
draw.rectangle([150, 420, 362, 435], fill="white")
draw.rectangle([150, 445, 300, 455], fill="white")
draw.rectangle([150, 465, 330, 475], fill="white")

img.save("/Users/jano/Desktop/HOA Excel Mapper/icon.png")
print("Icon saved.")

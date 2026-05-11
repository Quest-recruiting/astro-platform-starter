"""Generate WeLaunch logo SVG and PNG."""
from PIL import Image, ImageDraw, ImageFont
import os

W, H = 400, 120
PURPLE = (123, 47, 190)

img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
draw = ImageDraw.Draw(img)

# Try to use a bold font, fall back to default
font_large = None
font_small = None
for font_path in [
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
    "/usr/share/fonts/truetype/ubuntu/Ubuntu-B.ttf",
]:
    if os.path.exists(font_path):
        try:
            font_large = ImageFont.truetype(font_path, 64)
            font_small = ImageFont.truetype(font_path, 20)
            print(f"Using font: {font_path}")
            break
        except Exception:
            pass

if font_large is None:
    font_large = ImageFont.load_default()
    font_small = ImageFont.load_default()
    print("Using default font")

# Draw rocket/sparkle icon on left
rocket_x, rocket_y = 12, 28
draw.ellipse([rocket_x, rocket_y, rocket_x+20, rocket_y+20], fill=PURPLE)
draw.polygon(
    [(rocket_x+10, rocket_y-10), (rocket_x+16, rocket_y+8), (rocket_x+4, rocket_y+8)],
    fill=PURPLE,
)
# sparkle dots
for dx, dy in [(-6, -4), (22, 10), (24, -6), (-4, 22)]:
    draw.ellipse(
        [rocket_x+dx, rocket_y+dy, rocket_x+dx+5, rocket_y+dy+5],
        fill=PURPLE,
    )

# Draw "WeLaunch" text
text = "WeLaunch"
bbox = draw.textbbox((0, 0), text, font=font_large)
tw = bbox[2] - bbox[0]
th = bbox[3] - bbox[1]
tx = 42
ty = (H - th) // 2 - 4
draw.text((tx, ty), text, font=font_large, fill=PURPLE)

img.save("/home/user/astro-platform-starter/welaunch_logo.png")
print("welaunch_logo.png saved (400x120)")

# Also write a simple SVG
svg = f"""<svg xmlns="http://www.w3.org/2000/svg" width="400" height="120" viewBox="0 0 400 120">
  <g fill="#7B2FBE">
    <!-- rocket icon -->
    <ellipse cx="22" cy="48" rx="10" ry="10"/>
    <polygon points="22,18 30,38 14,38"/>
    <circle cx="8" cy="38" r="3"/>
    <circle cx="38" cy="52" r="3"/>
    <circle cx="40" cy="32" r="2.5"/>
    <circle cx="8" cy="58" r="2.5"/>
    <!-- wordmark -->
    <text x="46" y="82" font-family="Georgia, serif" font-size="60"
          font-weight="bold" font-style="italic" fill="#7B2FBE">WeLaunch</text>
  </g>
</svg>"""
with open("/home/user/astro-platform-starter/welaunch_logo.svg", "w") as f:
    f.write(svg)
print("welaunch_logo.svg saved")

from PIL import Image

W, H = 2720, 1530

def px(im, x, y):
    r, g, b = im.getpixel((x, y))[:3]
    return f"#{r:02X}{g:02X}{b:02X}"

def find_card_bounds_y(im, x, y_start, y_end):
    # Find where bright white-ish card starts and ends
    pts = []
    for y in range(y_start, y_end, 4):
        r, g, b = im.getpixel((x, y))[:3]
        lum = (r + g + b) / 3
        if lum > 243:
            pts.append(y)
    if pts:
        return pts[0], pts[-1]
    return None

# Inspect Slide 13
im13 = Image.open("work/slides_img/slide_13.png").convert("RGB")
print("=== Slide 13 ===")
# 6 cards along y=950
xs_13 = [330, 740, 1150, 1560, 1970, 2380]
for i, x in enumerate(xs_13):
    print(f"Card {i} at x={x}: y_bounds={find_card_bounds_y(im13, x, 750, 1200)}")

# Inspect Slide 16 subtitle zoom
im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
im16.crop((2000, 620, 2660, 810)).save("work/scratch/s16_subtitle.png")
print("Saved work/scratch/s16_subtitle.png")

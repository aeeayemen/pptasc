from collections import deque
from PIL import Image

def save_hero_fade(im, box, out_path, fade_top=50, fade_bot=50, fade_lr=0, mask_rect=None):
    crop = im.crop(box).convert("RGBA")
    px = crop.load()
    w, h = crop.size
    if mask_rect:
        # mask_rect is (mx0, my0, mx1, my1) in crop coordinates to fade out completely
        mx0, my0, mx1, my1 = mask_rect
        for y in range(max(0, my0), min(h, my1)):
            for x in range(max(0, mx0), min(w, mx1)):
                r, g, b, _ = px[x, y]
                px[x, y] = (r, g, b, 0)
    for y in range(h):
        ay = 1.0
        if fade_top > 0 and y < fade_top:
            ay = min(ay, y / fade_top)
        if fade_bot > 0 and y >= h - fade_bot:
            ay = min(ay, (h - 1 - y) / fade_bot)
        if ay >= 1.0 and fade_lr == 0:
            continue
        for x in range(w):
            ax = 1.0
            if fade_lr > 0:
                if x < fade_lr:
                    ax = min(ax, x / fade_lr)
                if x >= w - fade_lr:
                    ax = min(ax, (w - 1 - x) / fade_lr)
            r, g, b, a_cur = px[x, y]
            px[x, y] = (r, g, b, int(a_cur * ay * ax))
    crop.save(out_path)

def extract_white_icon_clean(im, box, out_path, lum_thresh=192, soft=42):
    rgb = im.crop(box).convert("RGB")
    w, h = rgb.size
    px_rgb = rgb.load()
    # Flood-fill outer bright card background (lum > 236) from edges
    outer = [[False]*w for _ in range(h)]
    q = deque()
    for x in range(w):
        for y in (0, h-1):
            r, g, b = px_rgb[x, y]
            if (r + g + b) / 3.0 > 236:
                outer[y][x] = True
                q.append((x, y))
    for y in range(h):
        for x in (0, w-1):
            if not outer[y][x]:
                r, g, b = px_rgb[x, y]
                if (r + g + b) / 3.0 > 236:
                    outer[y][x] = True
                    q.append((x, y))
    while q:
        cx, cy = q.popleft()
        for dx, dy in ((1,0),(-1,0),(0,1),(0,-1)):
            nx, ny = cx + dx, cy + dy
            if 0 <= nx < w and 0 <= ny < h and not outer[ny][nx]:
                r, g, b = px_rgb[nx, ny]
                if (r + g + b) / 3.0 > 236:
                    outer[ny][nx] = True
                    q.append((nx, ny))

    rgba = Image.new("RGBA", (w, h), (255, 255, 255, 0))
    px_out = rgba.load()
    minx, miny, maxx, maxy = w, h, 0, 0
    for y in range(h):
        for x in range(w):
            if outer[y][x]:
                continue
            r, g, b = px_rgb[x, y]
            lum = (r + g + b) / 3.0
            if lum >= lum_thresh:
                px_out[x, y] = (255, 255, 255, 255)
                minx, miny = min(minx, x), min(miny, y)
                maxx, maxy = max(maxx, x), max(maxy, y)
            elif lum >= lum_thresh - soft:
                alpha = int(255 * (lum - (lum_thresh - soft)) / soft)
                px_out[x, y] = (255, 255, 255, alpha)
                if alpha > 80:
                    minx, miny = min(minx, x), min(miny, y)
                    maxx, maxy = max(maxx, x), max(maxy, y)
    if maxx > minx and maxy > miny:
        pad = 4
        rgba = rgba.crop((max(0, minx-pad), max(0, miny-pad), min(w, maxx+pad+1), min(h, maxy+pad+1)))
    rgba.save(out_path)

def save_dark_icon_clean(im, box, out_path, lum_thresh=220, soft=25):
    crop = im.crop(box).convert("RGBA")
    px = crop.load()
    for y in range(crop.height):
        for x in range(crop.width):
            r, g, b, _ = px[x, y]
            lum = (r + g + b) / 3.0
            if lum >= lum_thresh:
                px[x, y] = (r, g, b, 0)
            elif lum >= lum_thresh - soft:
                alpha = int(255 * (lum_thresh - lum) / soft)
                px[x, y] = (r, g, b, alpha)
    crop.save(out_path)

# 1. Fix hero images (start below subtitle so no ghost text)
im13 = Image.open("work/slides_img/slide_13.png").convert("RGB")
save_hero_fade(im13, (0, 382, 2720, 790), "work/assets/slide_13_hero.png", fade_top=45, fade_bot=45)

im14 = Image.open("work/slides_img/slide_14.png").convert("RGB")
save_hero_fade(im14, (650, 388, 2070, 1270), "work/assets/slide_14_hero.png", fade_top=50, fade_bot=60, fade_lr=80)

im15 = Image.open("work/slides_img/slide_15.png").convert("RGB")
save_hero_fade(im15, (0, 386, 2720, 775), "work/assets/slide_15_hero.png", fade_top=45, fade_bot=45)

im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
# On slide 16, subtitle is at (2000..2720, 620..800), so mask it out in hero crop
save_hero_fade(im16, (0, 290, 2720, 795), "work/assets/slide_16_hero.png", fade_top=50, fade_bot=45, mask_rect=(1980, 325, 2720, 505))

im17 = Image.open("work/slides_img/slide_17.png").convert("RGB")
save_hero_fade(im17, (0, 378, 2720, 815), "work/assets/slide_17_hero.png", fade_top=45, fade_bot=45)

im18 = Image.open("work/slides_img/slide_18.png").convert("RGB")
save_hero_fade(im18, (0, 412, 2720, 960), "work/assets/slide_18_hero.png", fade_top=45, fade_bot=55)

# 2. Fix white icons with lum_thresh=192, soft=42
for name, box in [
    ("health", (2420, 845, 2575, 1005)),
    ("ind", (1595, 855, 1755, 995)),
    ("car", (735, 855, 900, 995)),
    ("edu", (2425, 1140, 2595, 1275)),
    ("trade", (1595, 1140, 1755, 1275)),
    ("proj", (735, 1140, 900, 1275)),
]:
    extract_white_icon_clean(im15, box, f"work/assets/slide_15_icon_{name}.png", lum_thresh=185, soft=40)

for name, box in [
    ("discover", (2450, 840, 2585, 955)),
    ("design", (1940, 840, 2075, 955)),
    ("build", (1475, 840, 1605, 955)),
    ("verify", (910, 840, 1045, 955)),
    ("operate", (395, 840, 530, 955)),
    ("outcome", (1915, 1260, 2065, 1390)),
]:
    extract_white_icon_clean(im16, box, f"work/assets/slide_16_icon_{name}.png", lum_thresh=185, soft=40)

for name, box in [
    ("under", (2430, 830, 2575, 960)),
    ("design", (1790, 830, 1935, 960)),
    ("impl", (1165, 830, 1310, 960)),
    ("ops", (535, 830, 685, 960)),
]:
    extract_white_icon_clean(im17, box, f"work/assets/slide_17_icon_{name}.png", lum_thresh=185, soft=40)

# 3. Fix slide 18 dark icons (trim left side so no Arabic/English letter fragments)
for name, box in [
    ("health", (2388, 1060, 2535, 1200)),
    ("ind", (1765, 1054, 1915, 1202)),
    ("car", (1132, 1072, 1288, 1192)),
    ("events", (515, 1062, 650, 1202)),
]:
    save_dark_icon_clean(im18, box, f"work/assets/slide_18_icon_{name}.png")

print("All hero & icon assets fixed.")

from collections import deque
from PIL import Image

def extract_white_icon_on_badge(im, box, out_path, lum_thresh=218, soft=35):
    """Crop box, flood-fill outer bright pixels (outside badge) to transparent, then extract white icon."""
    rgb = im.crop(box).convert("RGB")
    w, h = rgb.size
    px_rgb = rgb.load()
    # Identify outer bright pixels connected to edges (where lum > 220)
    outer = [[False]*w for _ in range(h)]
    q = deque()
    for x in range(w):
        for y in (0, h-1):
            r, g, b = px_rgb[x, y]
            if (r + g + b) / 3.0 > 215:
                outer[y][x] = True
                q.append((x, y))
    for y in range(h):
        for x in (0, w-1):
            if not outer[y][x]:
                r, g, b = px_rgb[x, y]
                if (r + g + b) / 3.0 > 215:
                    outer[y][x] = True
                    q.append((x, y))
    while q:
        cx, cy = q.popleft()
        for dx, dy in ((1,0),(-1,0),(0,1),(0,-1)):
            nx, ny = cx + dx, cy + dy
            if 0 <= nx < w and 0 <= ny < h and not outer[ny][nx]:
                r, g, b = px_rgb[nx, ny]
                if (r + g + b) / 3.0 > 215:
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
    if maxx > minx and maxy > miny:
        pad = 4
        rgba = rgba.crop((max(0, minx-pad), max(0, miny-pad), min(w, maxx+pad+1), min(h, maxy+pad+1)))
    rgba.save(out_path)

im13 = Image.open("work/slides_img/slide_13.png").convert("RGB")
extract_white_icon_on_badge(im13, (2200, 1255, 2345, 1375), "work/assets/slide_13_icon_bottom.png", lum_thresh=210)

im14 = Image.open("work/slides_img/slide_14.png").convert("RGB")
for name, box in [
    ("comm", (2450, 440, 2595, 550)),
    ("exec", (2450, 900, 2595, 1010)),
    ("gov", (745, 440, 895, 550)),
    ("fin", (745, 900, 895, 1010)),
]:
    extract_white_icon_on_badge(im14, box, f"work/assets/slide_14_icon_{name}.png", lum_thresh=210)

im15 = Image.open("work/slides_img/slide_15.png").convert("RGB")
for name, box in [
    ("health", (2425, 855, 2585, 995)),
    ("ind", (1595, 855, 1755, 995)),
    ("car", (735, 855, 900, 995)),
    ("edu", (2425, 1140, 2595, 1275)),
    ("trade", (1595, 1140, 1755, 1275)),
    ("proj", (735, 1140, 900, 1275)),
]:
    extract_white_icon_on_badge(im15, box, f"work/assets/slide_15_icon_{name}.png", lum_thresh=215)

im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
for name, box in [
    ("discover", (2450, 840, 2585, 955)),
    ("design", (1940, 840, 2075, 955)),
    ("build", (1425, 840, 1565, 955)),
    ("verify", (910, 840, 1045, 955)),
    ("operate", (395, 840, 530, 955)),
    ("outcome", (1915, 1260, 2065, 1390)),
]:
    extract_white_icon_on_badge(im16, box, f"work/assets/slide_16_icon_{name}.png", lum_thresh=215)

im17 = Image.open("work/slides_img/slide_17.png").convert("RGB")
for name, box in [
    ("under", (2430, 830, 2575, 960)),
    ("design", (1790, 830, 1935, 960)),
    ("impl", (1165, 830, 1310, 960)),
    ("ops", (535, 830, 685, 960)),
]:
    extract_white_icon_on_badge(im17, box, f"work/assets/slide_17_icon_{name}.png", lum_thresh=215)

print("Flood-fill white icons extracted cleanly.")

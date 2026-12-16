from collections import deque
from PIL import Image

def extract_icon_tight(im, box, out_path, lum_thresh=205, soft=35):
    rgb = im.crop(box).convert("RGB")
    w, h = rgb.size
    px_rgb = rgb.load()
    # Flood-fill any bright edge pixels (lum > 195) connected to border -> removes badge specular edges
    outer = [[False]*w for _ in range(h)]
    q = deque()
    for x in range(w):
        for y in (0, h-1):
            r, g, b = px_rgb[x, y]
            if (r + g + b) / 3.0 > 195:
                outer[y][x] = True
                q.append((x, y))
    for y in range(h):
        for x in (0, w-1):
            if not outer[y][x]:
                r, g, b = px_rgb[x, y]
                if (r + g + b) / 3.0 > 195:
                    outer[y][x] = True
                    q.append((x, y))
    while q:
        cx, cy = q.popleft()
        for dx, dy in ((1,0),(-1,0),(0,1),(0,-1)):
            nx, ny = cx + dx, cy + dy
            if 0 <= nx < w and 0 <= ny < h and not outer[ny][nx]:
                r, g, b = px_rgb[nx, ny]
                if (r + g + b) / 3.0 > 195:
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
                if alpha > 90:
                    minx, miny = min(minx, x), min(miny, y)
                    maxx, maxy = max(maxx, x), max(maxy, y)
    if maxx > minx and maxy > miny:
        pad = 4
        rgba = rgba.crop((max(0, minx-pad), max(0, miny-pad), min(w, maxx+pad+1), min(h, maxy+pad+1)))
    rgba.save(out_path)

im15 = Image.open("work/slides_img/slide_15.png").convert("RGB")
for name, box in [
    ("health", (2432, 868, 2558, 982)),
    ("ind", (1605, 868, 1730, 982)),
    ("car", (745, 875, 875, 980)),
    ("edu", (2435, 1152, 2575, 1260)),
    ("trade", (1605, 1152, 1730, 1260)),
    ("proj", (752, 1152, 875, 1265)),
]:
    extract_icon_tight(im15, box, f"work/assets/slide_15_icon_{name}.png", lum_thresh=202, soft=35)

im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
for name, box in [
    ("discover", (2465, 855, 2562, 945)),
    ("design", (1955, 855, 2052, 945)),
    ("build", (1478, 855, 1590, 945)),
    ("verify", (922, 855, 1020, 945)),
    ("operate", (412, 855, 508, 945)),
    ("outcome", (1935, 1272, 2050, 1378)),
]:
    extract_icon_tight(im16, box, f"work/assets/slide_16_icon_{name}.png", lum_thresh=202, soft=35)

im17 = Image.open("work/slides_img/slide_17.png").convert("RGB")
for name, box in [
    ("under", (2448, 850, 2552, 945)),
    ("design", (1808, 850, 1915, 945)),
    ("impl", (1182, 850, 1292, 945)),
    ("ops", (552, 850, 665, 945)),
]:
    extract_icon_tight(im17, box, f"work/assets/slide_17_icon_{name}.png", lum_thresh=202, soft=35)

print("Tightened icons for slides 15-17.")

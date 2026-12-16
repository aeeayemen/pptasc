from collections import deque
from PIL import Image

def crop_badge_rgba(im, box, out_path, bg_lum_thresh=232):
    """Crop the colored badge + white icon, removing outer light bg and any stray text components."""
    rgb = im.crop(box).convert("RGB")
    w, h = rgb.size
    px_rgb = rgb.load()

    outer = [[False]*w for _ in range(h)]
    q = deque()
    for x in range(w):
        for y in (0, h-1):
            r, g, b = px_rgb[x, y]
            if (r + g + b) / 3.0 >= bg_lum_thresh:
                outer[y][x] = True
                q.append((x, y))
    for y in range(h):
        for x in (0, w-1):
            if not outer[y][x]:
                r, g, b = px_rgb[x, y]
                if (r + g + b) / 3.0 >= bg_lum_thresh:
                    outer[y][x] = True
                    q.append((x, y))
    while q:
        cx, cy = q.popleft()
        for dx, dy in ((1,0),(-1,0),(0,1),(0,-1)):
            nx, ny = cx + dx, cy + dy
            if 0 <= nx < w and 0 <= ny < h and not outer[ny][nx]:
                r, g, b = px_rgb[nx, ny]
                if (r + g + b) / 3.0 >= bg_lum_thresh:
                    outer[ny][nx] = True
                    q.append((nx, ny))

    # Keep only the largest connected non-outer component (the badge itself, dropping any stray letters)
    comp_id = [[-1]*w for _ in range(h)]
    best_comp = []
    cid = 0
    for y in range(h):
        for x in range(w):
            if not outer[y][x] and comp_id[y][x] == -1:
                comp = []
                cq = deque([(x, y)])
                comp_id[y][x] = cid
                while cq:
                    cx, cy = cq.popleft()
                    comp.append((cx, cy))
                    for dx, dy in ((1,0),(-1,0),(0,1),(0,-1)):
                        nx, ny = cx + dx, cy + dy
                        if 0 <= nx < w and 0 <= ny < h and not outer[ny][nx] and comp_id[ny][nx] == -1:
                            comp_id[ny][nx] = cid
                            cq.append((nx, ny))
                if len(comp) > len(best_comp):
                    best_comp = comp
                cid += 1

    keep = [[False]*w for _ in range(h)]
    minx, miny, maxx, maxy = w, h, 0, 0
    for x, y in best_comp:
        keep[y][x] = True
        minx, miny = min(minx, x), min(miny, y)
        maxx, maxy = max(maxx, x), max(maxy, y)

    rgba = rgb.convert("RGBA")
    px_out = rgba.load()
    for y in range(h):
        for x in range(w):
            if not keep[y][x]:
                r, g, b, _ = px_out[x, y]
                px_out[x, y] = (r, g, b, 0)
    if maxx > minx and maxy > miny:
        rgba = rgba.crop((minx, miny, maxx + 1, maxy + 1))
    rgba.save(out_path)

im15 = Image.open("work/slides_img/slide_15.png").convert("RGB")
for name, box in [
    ("health", (2395, 818, 2630, 1020)),
    ("ind", (1555, 818, 1785, 1020)),
    ("car", (705, 818, 945, 1020)),
    ("edu", (2405, 1102, 2630, 1304)),
    ("trade", (1560, 1102, 1785, 1304)),
    ("proj", (710, 1102, 945, 1304)),
]:
    crop_badge_rgba(im15, box, f"work/assets/slide_15_icon_{name}.png", bg_lum_thresh=232)

im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
for name, box in [
    ("discover", (2440, 820, 2625, 965)),
    ("design", (1925, 820, 2115, 965)),
    ("build", (1415, 820, 1605, 965)),
    ("verify", (900, 820, 1085, 965)),
    ("operate", (390, 820, 575, 965)),
    ("outcome", (1880, 1235, 2125, 1410)),
]:
    crop_badge_rgba(im16, box, f"work/assets/slide_16_icon_{name}.png", bg_lum_thresh=232)

im17 = Image.open("work/slides_img/slide_17.png").convert("RGB")
for name, box in [
    ("under", (2415, 810, 2610, 975)),
    ("design", (1775, 810, 1975, 975)),
    ("impl", (1145, 810, 1345, 975)),
    ("ops", (520, 810, 720, 975)),
]:
    crop_badge_rgba(im17, box, f"work/assets/slide_17_icon_{name}.png", bg_lum_thresh=232)

print("Cropped full colored badges with largest-component filter.")

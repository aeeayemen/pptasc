from PIL import Image

def find_colored_icon_bbox(im, search_box, is_white_icon=True):
    x0, y0, x1, y1 = search_box
    # If white icon on colored badge, first find colored badge pixels (saturation > 25 and lum < 210)
    # Then find bright pixels (lum > 220) strictly inside the colored badge's x-range
    minx, miny, maxx, maxy = x1, y1, x0, y0
    for y in range(y0, y1):
        for x in range(x0, x1):
            r, g, b = im.getpixel((x, y))[:3]
            if is_white_icon:
                # Check if it's bright white AND has a colored neighbor within 15px (to exclude outer white card)
                lum = (r + g + b) / 3.0
                if lum > 225:
                    # Check 18px left/right/up/down for colored badge pixel
                    has_colored = False
                    for dx, dy in [(-18,0), (18,0), (0,-18), (0,18), (-10,-10), (10,10)]:
                        nx, ny = x + dx, y + dy
                        if 0 <= nx < im.width and 0 <= ny < im.height:
                            nr, ng, nb = im.getpixel((nx, ny))[:3]
                            if (nr + ng + nb) / 3.0 < 195 and max(nr,ng,nb) - min(nr,ng,nb) > 20:
                                has_colored = True
                                break
                    if has_colored:
                        minx, miny = min(minx, x), min(miny, y)
                        maxx, maxy = max(maxx, x), max(maxy, y)
            else:
                # Dark/colored icon on light card: lum < 175
                if (r + g + b) / 3.0 < 175:
                    minx, miny = min(minx, x), min(miny, y)
                    maxx, maxy = max(maxx, x), max(maxy, y)
    pad = 6
    return (max(0, minx - pad), max(0, miny - pad), min(im.width, maxx + pad + 1), min(im.height, maxy + pad + 1))

def save_dark_icon(im, box, out_path, lum_thresh=220, soft=25):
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

def save_white_icon(im, box, out_path, lum_thresh=215, soft=35):
    crop = im.crop(box).convert("RGBA")
    px = crop.load()
    for y in range(crop.height):
        for x in range(crop.width):
            r, g, b, _ = px[x, y]
            lum = (r + g + b) / 3.0
            if lum >= lum_thresh:
                px[x, y] = (255, 255, 255, 255)
            elif lum >= lum_thresh - soft:
                alpha = int(255 * (lum - (lum_thresh - soft)) / soft)
                px[x, y] = (255, 255, 255, alpha)
            else:
                px[x, y] = (255, 255, 255, 0)
    crop.save(out_path)

# Slide 13
im13 = Image.open("work/slides_img/slide_13.png").convert("RGB")
for name, sb in [
    ("opp", (2310, 815, 2480, 950)),
    ("pricing", (1940, 815, 2090, 950)),
    ("approval", (1540, 815, 1700, 950)),
    ("design", (1150, 815, 1310, 950)),
    ("exec", (760, 815, 950, 950)),
    ("eval", (380, 815, 550, 950)),
]:
    b = find_colored_icon_bbox(im13, sb, is_white_icon=False)
    save_dark_icon(im13, b, f"work/assets/slide_13_icon_{name}.png")
    print("s13", name, b)

b = find_colored_icon_bbox(im13, (2180, 1235, 2370, 1390), is_white_icon=True)
save_white_icon(im13, b, "work/assets/slide_13_icon_bottom.png")
print("s13 bottom", b)

# Slide 14
im14 = Image.open("work/slides_img/slide_14.png").convert("RGB")
for name, sb in [
    ("comm", (2430, 420, 2610, 560)),
    ("exec", (2430, 880, 2610, 1020)),
    ("gov", (730, 420, 910, 560)),
    ("fin", (730, 880, 910, 1020)),
]:
    b = find_colored_icon_bbox(im14, sb, is_white_icon=True)
    save_white_icon(im14, b, f"work/assets/slide_14_icon_{name}.png")
    print("s14", name, b)

# Slide 15
im15 = Image.open("work/slides_img/slide_15.png").convert("RGB")
for name, sb in [
    ("health", (2400, 825, 2630, 1015)),
    ("ind", (1560, 825, 1790, 1015)),
    ("car", (700, 825, 940, 1015)),
    ("edu", (2400, 1110, 2630, 1300)),
    ("trade", (1560, 1110, 1790, 1300)),
    ("proj", (700, 1110, 940, 1300)),
]:
    b = find_colored_icon_bbox(im15, sb, is_white_icon=True)
    save_white_icon(im15, b, f"work/assets/slide_15_icon_{name}.png")
    print("s15", name, b)

# Slide 16
im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
for name, sb in [
    ("discover", (2420, 825, 2615, 965)),
    ("design", (1910, 825, 2105, 965)),
    ("build", (1395, 825, 1595, 965)),
    ("verify", (880, 825, 1075, 965)),
    ("operate", (370, 825, 565, 965)),
    ("outcome", (1880, 1245, 2110, 1410)),
]:
    b = find_colored_icon_bbox(im16, sb, is_white_icon=True)
    save_white_icon(im16, b, f"work/assets/slide_16_icon_{name}.png")
    print("s16", name, b)

# Slide 17
im17 = Image.open("work/slides_img/slide_17.png").convert("RGB")
for name, sb in [
    ("under", (2400, 810, 2600, 975)),
    ("design", (1765, 810, 1970, 975)),
    ("impl", (1135, 810, 1340, 975)),
    ("ops", (505, 810, 710, 975)),
]:
    b = find_colored_icon_bbox(im17, sb, is_white_icon=True)
    save_white_icon(im17, b, f"work/assets/slide_17_icon_{name}.png")
    print("s17", name, b)
b = find_colored_icon_bbox(im17, (2090, 1270, 2255, 1405), is_white_icon=False)
save_dark_icon(im17, b, "work/assets/slide_17_icon_handshake.png")
print("s17 handshake", b)

# Slide 18
im18 = Image.open("work/slides_img/slide_18.png").convert("RGB")
for name, sb in [
    ("health", (2340, 1005, 2575, 1215)),
    ("ind", (1720, 1005, 1950, 1215)),
    ("car", (1080, 1005, 1330, 1215)),
    ("events", (470, 1005, 690, 1215)),
]:
    b = find_colored_icon_bbox(im18, sb, is_white_icon=False)
    save_dark_icon(im18, b, f"work/assets/slide_18_icon_{name}.png")
    print("s18", name, b)

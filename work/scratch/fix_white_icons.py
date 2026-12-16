from PIL import Image

def save_white_icon_strict(im, box, out_path, lum_thresh=222, soft=35):
    crop = im.crop(box).convert("RGBA")
    px = crop.load()
    # Find tight bbox of bright pixels
    minx, miny, maxx, maxy = crop.width, crop.height, 0, 0
    for y in range(crop.height):
        for x in range(crop.width):
            r, g, b, _ = px[x, y]
            lum = (r + g + b) / 3.0
            if lum >= lum_thresh:
                px[x, y] = (255, 255, 255, 255)
                minx, miny = min(minx, x), min(miny, y)
                maxx, maxy = max(maxx, x), max(maxy, y)
            elif lum >= lum_thresh - soft:
                alpha = int(255 * (lum - (lum_thresh - soft)) / soft)
                px[x, y] = (255, 255, 255, alpha)
            else:
                px[x, y] = (255, 255, 255, 0)
    if maxx > minx and maxy > miny:
        pad = 4
        crop = crop.crop((
            max(0, minx - pad),
            max(0, miny - pad),
            min(crop.width, maxx + pad + 1),
            min(crop.height, maxy + pad + 1),
        ))
    crop.save(out_path)

def save_dark_icon_strict(im, box, out_path, lum_thresh=220, soft=25):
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

# Slide 13 bottom
im13 = Image.open("work/slides_img/slide_13.png").convert("RGB")
save_white_icon_strict(im13, (2218, 1265, 2322, 1365), "work/assets/slide_13_icon_bottom.png", lum_thresh=210)

# Slide 14
im14 = Image.open("work/slides_img/slide_14.png").convert("RGB")
for name, box in [
    ("comm", (2468, 452, 2574, 540)),
    ("exec", (2468, 910, 2574, 1002)),
    ("gov", (768, 452, 874, 540)),
    ("fin", (768, 910, 874, 1002)),
]:
    save_white_icon_strict(im14, box, f"work/assets/slide_14_icon_{name}.png", lum_thresh=210)

# Slide 15
im15 = Image.open("work/slides_img/slide_15.png").convert("RGB")
for name, box in [
    ("health", (2452, 868, 2575, 982)),
    ("ind", (1615, 868, 1735, 982)),
    ("car", (752, 868, 882, 982)),
    ("edu", (2452, 1152, 2582, 1262)),
    ("trade", (1615, 1152, 1738, 1262)),
    ("proj", (752, 1152, 880, 1262)),
]:
    save_white_icon_strict(im15, box, f"work/assets/slide_15_icon_{name}.png", lum_thresh=215)

# Slide 16
im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
for name, box in [
    ("discover", (2472, 855, 2562, 945)),
    ("design", (1962, 855, 2052, 945)),
    ("build", (1442, 855, 1542, 945)),
    ("verify", (926, 855, 1020, 945)),
    ("operate", (415, 855, 508, 945)),
    ("outcome", (1935, 1272, 2048, 1378)),
]:
    save_white_icon_strict(im16, box, f"work/assets/slide_16_icon_{name}.png", lum_thresh=215)

# Slide 17
im17 = Image.open("work/slides_img/slide_17.png").convert("RGB")
for name, box in [
    ("under", (2448, 845, 2552, 945)),
    ("design", (1808, 845, 1915, 945)),
    ("impl", (1182, 845, 1292, 945)),
    ("ops", (552, 845, 665, 945)),
]:
    save_white_icon_strict(im17, box, f"work/assets/slide_17_icon_{name}.png", lum_thresh=215)

# Slide 18 events fix (exclude 'l' and 's' on the left)
im18 = Image.open("work/slides_img/slide_18.png").convert("RGB")
save_dark_icon_strict(im18, (515, 1062, 650, 1202), "work/assets/slide_18_icon_events.png")

print("Fixed all icons.")

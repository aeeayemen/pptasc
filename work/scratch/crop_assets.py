import os
from PIL import Image

os.makedirs("work/assets", exist_ok=True)

def save_rgba_remove_light_bg(im, box, out_path, lum_thresh=232, soft=20):
    crop = im.crop(box).convert("RGBA")
    px = crop.load()
    w, h = crop.size
    for y in range(h):
        for x in range(w):
            r, g, b, a = px[x, y]
            lum = (r + g + b) / 3.0
            if lum >= lum_thresh:
                px[x, y] = (r, g, b, 0)
            elif lum >= lum_thresh - soft:
                alpha = int(255 * (lum_thresh - lum) / soft)
                px[x, y] = (r, g, b, alpha)
    crop.save(out_path)

def save_rgba_keep_white_icon(im, box, out_path, lum_thresh=210, soft=35):
    """For white icons on colored badges: keep bright pixels, make darker badge bg transparent."""
    crop = im.crop(box).convert("RGBA")
    px = crop.load()
    w, h = crop.size
    for y in range(h):
        for x in range(w):
            r, g, b, a = px[x, y]
            lum = (r + g + b) / 3.0
            if lum >= lum_thresh:
                px[x, y] = (255, 255, 255, 255)
            elif lum >= lum_thresh - soft:
                alpha = int(255 * (lum - (lum_thresh - soft)) / soft)
                px[x, y] = (255, 255, 255, alpha)
            else:
                px[x, y] = (255, 255, 255, 0)
    crop.save(out_path)

def save_hero_fade(im, box, out_path, fade_top=55, fade_bot=55, fade_lr=0):
    crop = im.crop(box).convert("RGBA")
    px = crop.load()
    w, h = crop.size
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
            a = int(255 * ay * ax)
            r, g, b, _ = px[x, y]
            px[x, y] = (r, g, b, a)
    crop.save(out_path)

# 1. ACS Logo from slide 13
im13 = Image.open("work/slides_img/slide_13.png").convert("RGB")
save_rgba_remove_light_bg(im13, (88, 50, 282, 258), "work/assets/slide_13_acs_logo.png", lum_thresh=228, soft=25)

# 2. Slide 13 hero & icons
save_hero_fade(im13, (0, 325, 2720, 790), "work/assets/slide_13_hero.png", fade_top=60, fade_bot=45)
s13_icons = {
    "opp": (2338, 828, 2450, 922),
    "pricing": (1966, 828, 2068, 922),
    "approval": (1558, 828, 1678, 922),
    "design": (1175, 828, 1290, 922),
    "exec": (780, 828, 932, 922),
    "eval": (398, 828, 524, 922),
}
for name, box in s13_icons.items():
    save_rgba_remove_light_bg(im13, box, f"work/assets/slide_13_icon_{name}.png", lum_thresh=215, soft=30)
save_rgba_keep_white_icon(im13, (2218, 1255, 2328, 1365), "work/assets/slide_13_icon_bottom.png", lum_thresh=215, soft=35)

# 3. Slide 14 hero & icons
im14 = Image.open("work/slides_img/slide_14.png").convert("RGB")
save_hero_fade(im14, (650, 330, 2070, 1270), "work/assets/slide_14_hero.png", fade_top=65, fade_bot=65, fade_lr=80)
s14_icons = {
    "comm": (2460, 442, 2580, 540),
    "exec": (2460, 902, 2580, 1002),
    "gov": (758, 442, 878, 540),
    "fin": (758, 902, 878, 1002),
}
for name, box in s14_icons.items():
    save_rgba_keep_white_icon(im14, box, f"work/assets/slide_14_icon_{name}.png", lum_thresh=210, soft=35)

# 4. Slide 15 hero & icons
im15 = Image.open("work/slides_img/slide_15.png").convert("RGB")
save_hero_fade(im15, (0, 335, 2720, 775), "work/assets/slide_15_hero.png", fade_top=60, fade_bot=45)
s15_icons = {
    "health": (2450, 850, 2590, 980),
    "ind": (1605, 850, 1745, 980),
    "car": (740, 850, 885, 980),
    "edu": (2450, 1140, 2590, 1270),
    "trade": (1605, 1140, 1745, 1270),
    "proj": (740, 1140, 885, 1270),
}
for name, box in s15_icons.items():
    save_rgba_keep_white_icon(im15, box, f"work/assets/slide_15_icon_{name}.png", lum_thresh=215, soft=35)

# 5. Slide 16 hero & icons
im16 = Image.open("work/slides_img/slide_16.png").convert("RGB")
save_hero_fade(im16, (0, 290, 2720, 795), "work/assets/slide_16_hero.png", fade_top=55, fade_bot=45)
s16_icons = {
    "discover": (2465, 845, 2575, 945),
    "design": (1955, 845, 2065, 945),
    "build": (1435, 845, 1550, 945),
    "verify": (920, 845, 1030, 945),
    "operate": (410, 845, 520, 945),
    "outcome": (1935, 1268, 2065, 1388),
}
for name, box in s16_icons.items():
    save_rgba_keep_white_icon(im16, box, f"work/assets/slide_16_icon_{name}.png", lum_thresh=215, soft=35)

# 6. Slide 17 hero & icons
im17 = Image.open("work/slides_img/slide_17.png").convert("RGB")
save_hero_fade(im17, (0, 325, 2720, 815), "work/assets/slide_17_hero.png", fade_top=55, fade_bot=45)
s17_icons = {
    "under": (2440, 835, 2565, 945),
    "design": (1800, 835, 1925, 945),
    "impl": (1175, 835, 1300, 945),
    "ops": (545, 835, 675, 945),
}
for name, box in s17_icons.items():
    save_rgba_keep_white_icon(im17, box, f"work/assets/slide_17_icon_{name}.png", lum_thresh=215, soft=35)
save_rgba_remove_light_bg(im17, (2112, 1290, 2232, 1385), "work/assets/slide_17_icon_handshake.png", lum_thresh=215, soft=30)

# 7. Slide 18 hero & icons
im18 = Image.open("work/slides_img/slide_18.png").convert("RGB")
save_hero_fade(im18, (0, 355, 2720, 960), "work/assets/slide_18_hero.png", fade_top=55, fade_bot=55)
s18_icons = {
    "health": (2378, 1020, 2530, 1165),
    "ind": (1760, 1020, 1910, 1165),
    "car": (1120, 1020, 1290, 1165),
    "events": (505, 1020, 650, 1165),
}
for name, box in s18_icons.items():
    save_rgba_remove_light_bg(im18, box, f"work/assets/slide_18_icon_{name}.png", lum_thresh=215, soft=30)

print("All assets cropped successfully.")

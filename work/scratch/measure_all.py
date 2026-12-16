from PIL import Image

W, H = 2720, 1530

def bbox_non_bg(im, box, bg_rgb=(232, 238, 250), thresh=25):
    x0, y0, x1, y1 = box
    minx, miny, maxx, maxy = x1, y1, x0, y0
    for y in range(y0, y1):
        for x in range(x0, x1):
            r, g, b = im.getpixel((x, y))[:3]
            if abs(r - bg_rgb[0]) + abs(g - bg_rgb[1]) + abs(b - bg_rgb[2]) > thresh:
                if x < minx: minx = x
                if y < miny: miny = y
                if x > maxx: maxx = x
                if y > maxy: maxy = y
    return (minx, miny, maxx + 1, maxy + 1)

im13 = Image.open("work/slides_img/slide_13.png").convert("RGB")
logo_bg = im13.getpixel((60, 50))
print("Logo bg:", logo_bg)
print("ACS logo bbox:", bbox_non_bg(im13, (60, 40, 320, 270), logo_bg, thresh=35))

# Page badge bbox (bottom-left)
badge_bg = im13.getpixel((50, 1450))
print("Badge bg:", badge_bg)
print("Page badge bbox:", bbox_non_bg(im13, (50, 1400, 320, 1500), badge_bg, thresh=20))

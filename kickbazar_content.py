"""KickBazar: Excel sheet + Drive folders -> 1080x1080 post + caption.

Setup:  pip install pillow gdown imageio-ffmpeg openpyxl
Run:    python kickbazar_content.py --limit 3 --reel   (test with reels)
        python kickbazar_content.py                (all rows; only Ad = yes if that column exists)
        python kickbazar_content.py --all          (ignore the Ad column)
"""
import argparse, csv, hashlib, re
from pathlib import Path
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont, ImageOps

DATA_FILE = "Kickbazar_Product_Data.xlsx"
SIZE = 1080
LOGO_FILE = "logo.png"
TAGLINE = "Shop Smart. Shop Easy."   # or add a "Tagline" column in Excel
SAGE, CREAM = (213, 226, 206), (251, 249, 241)
INK, BUTTON = (37, 42, 45), (122, 148, 108)
IMAGE_TYPES = {".jpg", ".jpeg", ".png", ".webp"}


def column(row, *names):
    """Find a column by a loose header match, e.g. 'Price (TK)'."""
    for name in names:
        for key, value in row.items():
            if key and key.strip().lower().startswith(name):
                return (value or "").strip()
    return ""


def read_rows():
    """Read the first sheet; a linked cell gives its URL, not its label."""
    import openpyxl
    sheet = openpyxl.load_workbook(DATA_FILE).worksheets[0]
    rows = sheet.iter_rows()
    heads = [str(c.value or "").strip() for c in next(rows)]
    result = []
    for cells in rows:
        row = {}
        for head, cell in zip(heads, cells):
            if not head:
                continue
            if cell.hyperlink and cell.hyperlink.target:
                value = cell.hyperlink.target
            elif isinstance(cell.value, float) and cell.value.is_integer():
                value = int(cell.value)
            else:
                value = cell.value
            row[head] = "" if value is None else str(value)
        result.append(row)
    return result


def font(size):
    for name in ("arialbd.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            pass
    return ImageFont.load_default(size)


def wrap(draw, text, fnt, width, max_lines=2):
    lines, line = [], ""
    for word in text.split():
        test = f"{line} {word}".strip()
        if line and draw.textlength(test, font=fnt) > width:
            lines.append(line)
            line = word
        else:
            line = test
    lines.append(line)
    if len(lines) > max_lines:
        lines = lines[:max_lines]
        lines[-1] += "..."
    return lines


def download_images(link, folder):
    """Download a public Drive folder or file once; return the image paths."""
    import gdown
    done = folder / ".complete"
    if not done.exists():
        folder.mkdir(parents=True, exist_ok=True)
        if "/folders/" in link:
            # list the folder first, then fetch only the images a reel needs
            print("      reading Drive folder...", flush=True)
            listing = gdown.download_folder(url=link, output=str(folder), quiet=True,
                                            skip_download=True)
            wanted = sorted((f for f in listing or []
                             if Path(f.path).suffix.lower() in IMAGE_TYPES),
                            key=lambda f: f.path)[:4]
            if not wanted:
                raise ValueError("no images found in folder")
            for i, item in enumerate(wanted, 1):
                target = Path(item.local_path)
                if target.exists():
                    continue
                print(f"      image {i}/{len(wanted)}...", flush=True)
                target.parent.mkdir(parents=True, exist_ok=True)
                gdown.download(id=item.id, output=str(target), quiet=True)
        else:
            found = re.search(r"(?:/d/|id=)([\w-]+)", link)
            if not found:
                raise ValueError("Drive link not recognised")
            if not gdown.download(id=found.group(1), output=str(folder) + "/", quiet=True):
                raise ValueError("download failed (check sharing permission)")
        done.touch()
    return sorted(p for p in folder.rglob("*") if p.suffix.lower() in IMAGE_TYPES)


def bold_font(size):
    """Return (font, can_draw_taka). Nirmala UI on Windows has the Taka sign."""
    for name in ("NirmalaB.ttf", "Nirmala.ttc", "vrindab.ttf"):
        try:
            return ImageFont.truetype(name, size), True
        except OSError:
            pass
    return font(size), False


def load_photo(path, box):
    """Flatten, whiten the background, trim empty margins and fit into box."""
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im).convert("RGBA")
    white = Image.new("RGBA", im.size, "white")
    white.alpha_composite(im)
    rgb = white.convert("RGB").point(lambda v: 255 if v >= 244 else v)
    bbox = ImageChops.difference(rgb, Image.new("RGB", rgb.size, "white")).getbbox()
    return ImageOps.contain(rgb.crop(bbox) if bbox else rgb, box)


def put_photo(canvas, photo, cx, cy, opacity=1.0):
    """Multiply onto the card, so a white photo background disappears."""
    x, y = cx - photo.width // 2, cy - photo.height // 2
    under = canvas.crop((x, y, x + photo.width, y + photo.height))
    mixed = ImageChops.multiply(under, photo)
    canvas.paste(Image.blend(under, mixed, opacity), (x, y))


def background(width, height):
    canvas = Image.new("RGB", (width, height), SAGE)
    card = (70, 70, width - 70, height - 70)
    shadow = Image.new("L", canvas.size, 0)
    ImageDraw.Draw(shadow).rounded_rectangle(
        (card[0], card[1] + 16, card[2], card[3] + 16), radius=60, fill=55)
    canvas.paste((105, 130, 100), (0, 0), shadow.filter(ImageFilter.GaussianBlur(24)))
    ImageDraw.Draw(canvas).rounded_rectangle(card, radius=60, fill=CREAM)
    return canvas


def add_text(canvas, row_top, name, price, tagline):
    """Name, tagline, price, button and logo, stacked from row_top."""
    draw = ImageDraw.Draw(canvas)
    mid = canvas.width // 2
    size = 80
    while size > 54 and draw.textlength(name, font=font(size)) > 850:
        size -= 2
    lines = wrap(draw, name, font(size), 850)
    y = row_top
    for line in lines:
        draw.text((mid, y), line, font=font(size), fill=INK, anchor="mm")
        y += size + 8
    small = font(36)
    draw.text((mid, y), wrap(draw, tagline, small, 850, 1)[0], font=small, fill=INK, anchor="mm")

    big, taka = bold_font(108)
    amount = f"{int(price):,}" if price.isdigit() else price
    label = ("\u09f3 " if taka else "Tk ") + amount
    draw.text((mid, y + 105), label, font=big, fill=INK, anchor="mm")

    top = y + 185
    draw.rounded_rectangle((mid - 180, top, mid + 180, top + 92), radius=46, fill=BUTTON)
    draw.text((mid, top + 46), "Shop Now", font=font(44), fill="white", anchor="mm")

    if Path(LOGO_FILE).exists():
        with Image.open(LOGO_FILE) as im:
            logo = ImageOps.contain(im.convert("RGBA"), (330, 90))
        canvas.paste(logo, (mid - logo.width // 2, top + 125), logo)
    else:
        draw.text((mid, top + 165), "KickBazar", font=font(52), fill=INK, anchor="mm")


def make_post(photo, name, price, out, tagline=""):
    canvas = background(1080, 1350)
    put_photo(canvas, load_photo(photo, (840, 610)), 540, 425)
    add_text(canvas, 790 if len(name) < 26 else 770, name, price, tagline or TAGLINE)
    canvas.save(out, quality=94)


def make_reel(photos, name, price, out, tagline="", seconds=8, fps=30):
    """9:16 silent reel: up to 4 photos, gentle zoom and soft fade."""
    import imageio_ffmpeg
    base = background(1080, 1920)
    add_text(base, 1215, name, price, tagline or TAGLINE)
    pictures = [load_photo(p, (840, 860)) for p in photos[:4]]

    tmp = out.with_name(out.stem + "_part.mp4")
    writer = imageio_ffmpeg.write_frames(str(tmp), base.size, fps=fps, macro_block_size=8)
    writer.send(None)
    per = seconds * fps // len(pictures)
    for picture in pictures:
        for i in range(per):
            scale = 0.95 + 0.05 * i / per
            zoomed = picture.resize((int(picture.width * scale), int(picture.height * scale)))
            frame = base.copy()
            put_photo(frame, zoomed, 540, 625, min(1.0, (i + 1) / 12))
            writer.send(frame.tobytes())
    writer.close()
    tmp.replace(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--all", action="store_true", help="ignore the Ad column")
    ap.add_argument("--limit", type=int, help="process only N products")
    ap.add_argument("--reel", action="store_true", help="also make a 9:16 video")
    args = ap.parse_args()

    posts, captions = Path("output/posts"), Path("output/captions")
    posts.mkdir(parents=True, exist_ok=True)
    captions.mkdir(parents=True, exist_ok=True)
    reels = Path("output/reels")
    reels.mkdir(parents=True, exist_ok=True)

    rows = read_rows()
    has_ad = any(key.lower() == "ad" for row in rows[:1] for key in row)

    # one folder used by two different products usually means a wrong link
    owners = {}
    for row in rows:
        link = column(row, "drive").split("?")[0]
        if link:
            owners.setdefault(link, set()).add(column(row, "product name", "name"))

    made, skipped, errors = 0, 0, []
    for number, row in enumerate(rows, start=2):
        if args.limit and made >= args.limit:
            break
        name = column(row, "product name", "name")
        price = column(row, "price")
        link = column(row, "drive")
        if not (name or link):
            continue
        if has_ad and not args.all and column(row, "ad").lower() != "yes":
            continue
        if not (name and price and link):
            errors.append((number, name, "missing name, price or Drive link"))
            continue

        if len(owners[link.split("?")[0]]) > 1:
            errors.append((number, name, "same Drive folder as another product, fix the link"))
            continue

        key = hashlib.md5(f"{name}|{price}|{link}".encode()).hexdigest()[:6]
        slug = re.sub(r"[^\w-]+", "_", name)[:50] + "_" + key + "_v2"
        out = posts / f"{slug}.jpg"
        video = reels / f"{slug}.mp4"
        if out.exists() and (video.exists() or not args.reel):
            skipped += 1
            continue
        try:
            images = download_images(link, Path("downloads") / hashlib.md5(link.encode()).hexdigest()[:10])
            if not images:
                raise ValueError("no images found")
            make_post(images[0], name, price, out, column(row, "tagline"))
            shop = column(row, "kickbazar")
            shop_line = f"\n{shop}" if "kickbazar.com/products" in shop else ""
            (captions / f"{slug}.txt").write_text(
                f"{name}\nমূল্য: {price} টাকা\nঅর্ডার করতে ইনবক্স করুন।{shop_line}\n#KickBazar",
                encoding="utf-8")
            if args.reel:
                make_reel(images, name, price, video, column(row, "tagline"))
            made += 1
            print(f"OK    row {number}: {name}")
        except Exception as e:
            errors.append((number, name, str(e)))
            print(f"FAIL  row {number}: {name} - {e}")

    with open("errors.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["row", "product", "problem"])
        w.writerows(errors)
    print(f"\nCreated {made}, already done {skipped}, problems {len(errors)} (see errors.csv)")


if __name__ == "__main__":
    main()

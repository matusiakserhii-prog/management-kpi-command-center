import hashlib
import json
import os
import shutil
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont, ImageFilter

ROOT = Path(__file__).resolve().parents[1]
RENDER = ROOT / "renders"
OUT = ROOT / "portfolio"
OUT.mkdir(parents=True, exist_ok=True)


def find_output_mirror():
    explicit = os.environ.get("KPI_COMMAND_CENTER_OUTPUT_DIR")
    if explicit:
        directory = Path(explicit).expanduser().resolve()
        directory.mkdir(parents=True, exist_ok=True)
        return directory, "environment-override"
    for ancestor in ROOT.parents:
        candidate = ancestor / "outputs" / "demo4"
        if candidate.is_dir():
            return candidate, "existing-ancestor-output-directory"
    return None, "not-found"

W, H = 1000, 750
NAVY = "#081329"
NAVY2 = "#102344"
BLUE = "#2F6BFF"
CYAN = "#38BDF8"
AMBER = "#F59E0B"
WHITE = "#FFFFFF"
TEXT = "#DCE9FF"
MUTED = "#9FB3D5"
GREEN = "#10B981"
RED = "#EF4444"

FONT_DIR = Path(os.environ.get("WINDIR", "")) / "Fonts"
FONT_REG = FONT_DIR / "segoeui.ttf"
FONT_BOLD = FONT_DIR / "segoeuib.ttf"


def font(size, bold=False):
    preferred = FONT_BOLD if bold else FONT_REG
    fallbacks = ["DejaVuSans-Bold.ttf", "DejaVuSans.ttf"] if bold else ["DejaVuSans.ttf"]
    for candidate in [str(preferred), *fallbacks]:
        try:
            return ImageFont.truetype(candidate, size)
        except OSError:
            continue
    return ImageFont.load_default(size=size)


def background():
    img = Image.new("RGB", (W, H), NAVY)
    px = img.load()
    top = (8, 19, 41)
    bottom = (16, 35, 68)
    for y in range(H):
        t = y / (H - 1)
        color = tuple(int(top[i] * (1 - t) + bottom[i] * t) for i in range(3))
        for x in range(W):
            px[x, y] = color
    draw = ImageDraw.Draw(img, "RGBA")
    draw.ellipse((760, -180, 1180, 240), fill=(47, 107, 255, 32))
    draw.ellipse((-180, 560, 260, 980), fill=(56, 189, 248, 16))
    draw.rectangle((0, 0, W, 8), fill=AMBER)
    return img


def demo_label(draw, x=56, y=28):
    label = "INDEPENDENT SYNTHETIC DEMO"
    f = font(16, True)
    bbox = draw.textbbox((0, 0), label, font=f)
    w = bbox[2] - bbox[0] + 28
    draw.rounded_rectangle((x, y, x + w, y + 34), radius=17, fill=AMBER)
    draw.text((x + 14, y + 7), label, font=f, fill="#3B2200")


def title_block(draw, title, subtitle, top=76, size=38):
    draw.text((56, top), title, font=font(size, True), fill=WHITE)
    draw.text((56, top + size + 13), subtitle, font=font(20), fill=TEXT)


def badge(draw, x, y, text, accent=BLUE, width=None):
    f = font(17, True)
    bbox = draw.textbbox((0, 0), text, font=f)
    w = width or (bbox[2] - bbox[0] + 34)
    draw.rounded_rectangle((x, y, x + w, y + 42), radius=13, fill="#162D53", outline=accent, width=2)
    draw.ellipse((x + 12, y + 15, x + 22, y + 25), fill=accent)
    draw.text((x + 30, y + 9), text, font=f, fill=WHITE)
    return x + w


def screenshot_panel(base, source, box, crop=None, contain=True, radius=16):
    x, y, w, h = box
    shot = Image.open(source).convert("RGB")
    if crop:
        l, t, r, b = crop(shot.width, shot.height)
        shot = shot.crop((l, t, r, b))
    if contain:
        shot.thumbnail((w, h), Image.Resampling.LANCZOS)
        frame = Image.new("RGB", (w, h), "#F8FAFC")
        px = (w - shot.width) // 2
        py = (h - shot.height) // 2
        frame.paste(shot, (px, py))
    else:
        ratio = max(w / shot.width, h / shot.height)
        shot = shot.resize((int(shot.width * ratio), int(shot.height * ratio)), Image.Resampling.LANCZOS)
        left = (shot.width - w) // 2
        top = (shot.height - h) // 2
        frame = shot.crop((left, top, left + w, top + h))
    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, w, h), radius=radius, fill=255)
    shadow = Image.new("RGBA", (w + 36, h + 36), (0, 0, 0, 0))
    ImageDraw.Draw(shadow).rounded_rectangle((18, 18, w + 18, h + 18), radius=radius, fill=(0, 0, 0, 130))
    shadow = shadow.filter(ImageFilter.GaussianBlur(10))
    base.paste(shadow, (x - 18, y - 14), shadow)
    base.paste(frame, (x, y), mask)
    draw = ImageDraw.Draw(base)
    draw.rounded_rectangle((x, y, x + w, y + h), radius=radius, outline="#4B78C4", width=2)


def save(img, name):
    img.save(OUT / name, format="PNG", optimize=True)


# 1 — Cover / business outcome
img = background()
draw = ImageDraw.Draw(img)
demo_label(draw)
title_block(draw, "Turn order data into management decisions", "Executive Excel workbook • Google Sheets-ready", top=78, size=38)
x = 56
for text, color in [
    ("8 executive KPI cards", BLUE),
    ("192 source rows", CYAN),
    ("12/12 QA PASS", GREEN),
    ("2 native charts", AMBER),
]:
    x = badge(draw, x, 192, text, color) + 12
screenshot_panel(
    img,
    RENDER / "dashboard.png",
    (48, 268, 904, 432),
    crop=lambda w, h: (0, 0, w, int(h * 0.80)),
    contain=False,
)
save(img, "01-cover-kpi-command-center.png")

# 2 — Executive decision panel
img = background()
draw = ImageDraw.Draw(img)
demo_label(draw)
title_block(draw, "Turn KPI gaps into an executive action list", "See what is on track, what is below target, and where management should act", top=72, size=34)

draw.rounded_rectangle((746, 30, 944, 64), radius=17, fill="#162D53", outline=CYAN, width=2)
draw.text((770, 37), "ALL REGIONS • 2026", font=font(15, True), fill=WHITE)

def decision_card(x, label, value, note, accent):
    draw.rounded_rectangle((x, 174, x + 286, 292), radius=17, fill="#132A4D", outline=accent, width=2)
    draw.text((x + 20, 190), label, font=font(15, True), fill=MUTED)
    draw.text((x + 20, 216), value, font=font(27, True), fill=WHITE)
    draw.text((x + 20, 258), note, font=font(15, True), fill=accent)

decision_card(46, "REVENUE VARIANCE", "+$36.3K", "ON TRACK", GREEN)
decision_card(357, "MARGIN VS TARGET", "+3.0 pp", "ON TRACK", BLUE)
decision_card(668, "DELIVERY GAP", "-9.6 pp", "ACTION REQUIRED", RED)

screenshot_panel(
    img,
    RENDER / "calculations.png",
    (46, 326, 444, 360),
    crop=lambda w, h: (int(w * 0.68), 0, w, h),
    contain=True,
    radius=14,
)
screenshot_panel(
    img,
    RENDER / "dashboard.png",
    (510, 326, 444, 178),
    crop=lambda w, h: (0, int(h * 0.77), int(w * 0.38), int(h * 0.985)),
    contain=True,
    radius=14,
)
draw.rounded_rectangle((510, 524, 954, 686), radius=14, fill="#132A4D", outline=AMBER, width=2)
draw.text((532, 542), "NEXT MANAGEMENT ACTIONS", font=font(16, True), fill=AMBER)
actions = [
    "1  Recover the 9.6 pp on-time delivery gap",
    "2  Diagnose West (-$213K) and East (-$91K)",
    "3  Preserve 41.0% margin while fixing service",
]
for index, action in enumerate(actions):
    draw.text((532, 578 + index * 31), action, font=font(15, True), fill=WHITE)
save(img, "02-executive-dashboard.png")

# 3 — Formula and data model
img = background()
draw = ImageDraw.Draw(img)
demo_label(draw)
title_block(draw, "Trace every KPI back to auditable order rows", "Formula-driven monthly, regional, and channel rollups — no volatile formulas", top=72, size=34)
x = 56
for text, color in [
    ("9 formula columns", BLUE),
    ("3 management rollups", CYAN),
    ("row 300 capacity", AMBER),
    ("filter-driven view", GREEN),
]:
    x = badge(draw, x, 170, text, color) + 12
screenshot_panel(img, RENDER / "calculations.png", (46, 236, 908, 270), contain=True, radius=14)
screenshot_panel(
    img,
    RENDER / "data.png",
    (46, 528, 908, 172),
    crop=lambda w, h: (0, 0, w, min(h, int(h * 0.78))),
    contain=False,
    radius=14,
)
save(img, "03-formula-data-model.png")

# 4 — QA and controls
img = background()
draw = ImageDraw.Draw(img)
demo_label(draw)
title_block(draw, "Know the workbook is internally consistent", "Reconciliation gates surface broken totals, mappings, dates, and duplicate IDs", top=72, size=34)
x = 56
for text, color in [
    ("12/12 checks PASS", GREEN),
    ("0 formula errors", BLUE),
    ("0 duplicate IDs", CYAN),
    ("0 unmapped regions", AMBER),
]:
    x = badge(draw, x, 170, text, color) + 12
screenshot_panel(img, RENDER / "qa.png", (46, 240, 908, 445), contain=True, radius=16)
draw.rounded_rectangle((700, 644, 930, 700), radius=15, fill=GREEN)
draw.text((728, 657), "MODEL STATUS: PASS", font=font(20, True), fill=WHITE)
save(img, "04-controls-and-qa.png")

# 5 — Delivery / guide
img = background()
draw = ImageDraw.Draw(img)
demo_label(draw)
title_block(draw, "Refresh, audit, and hand over with confidence", "A documented six-sheet architecture with a controlled four-step update flow", top=72, size=34)
x = 56
for text, color in [
    ("6 documented sheets", BLUE),
    ("Excel .xlsx", CYAN),
    ("Sheets-ready design", AMBER),
    ("no macros", GREEN),
]:
    x = badge(draw, x, 170, text, color) + 12
screenshot_panel(img, RENDER / "guide.png", (46, 240, 908, 460), contain=True, radius=16)
save(img, "05-delivery-and-guide.png")

files = sorted(OUT.glob("*.png"))
mirror_root, mirror_discovery = find_output_mirror()
mirror_hashes_match = True
if mirror_root:
    mirror_portfolio = mirror_root / "portfolio"
    mirror_portfolio.mkdir(parents=True, exist_ok=True)
    for file in files:
        mirror_file = mirror_portfolio / file.name
        shutil.copy2(file, mirror_file)
        mirror_hashes_match = mirror_hashes_match and (
            hashlib.sha256(file.read_bytes()).hexdigest()
            == hashlib.sha256(mirror_file.read_bytes()).hexdigest()
        )
manifest = {
    "count": len(files),
    "expectedSize": [1000, 750],
    "outputMirror": {
        "updated": mirror_root is not None,
        "discovery": mirror_discovery,
        "hashesMatchPortfolio": mirror_hashes_match,
    },
    "files": [],
}
for file in files:
    with Image.open(file) as check:
        size = list(check.size)
    manifest["files"].append({
        "name": file.name,
        "size": size,
        "bytes": file.stat().st_size,
        "sha256": hashlib.sha256(file.read_bytes()).hexdigest(),
    })
(ROOT / "verification" / "portfolio-manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
print(f"created {len(files)} portfolio images in {OUT}")

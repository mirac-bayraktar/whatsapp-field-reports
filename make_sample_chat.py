"""Create a fictional WhatsApp group export (Android format) with site photos.

The chat covers three working days of a maintenance crew: job starts, photos
with captions, a multi-line message, a material request, a safety note, a
"<Media omitted>" line and the usual system message, the same mix a real export has.

    python make_sample_chat.py --force
"""
import math
import random
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "samples" / "chat_export"
CHAT = OUT / "WhatsApp Chat with North District Crew.txt"
random.seed(11)

FONT_FILES = ["arial.ttf", "DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
              "/Library/Fonts/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf"]


def font(size):
    for f in FONT_FILES:
        try:
            return ImageFont.truetype(f, size)
        except OSError:
            continue
    return ImageFont.load_default()


def stamp(img, text):
    d = ImageDraw.Draw(img)
    f = font(22)
    w = d.textlength(text, font=f)
    d.text((img.width - w - 18, img.height - 40), text, font=f, fill=(255, 196, 0), stroke_width=2, stroke_fill=(0, 0, 0))
    return img


def noise(img, amount=10):
    px = img.load()
    for _ in range(img.width * img.height // 12):
        x, y = random.randrange(img.width), random.randrange(img.height)
        r, g, b = px[x, y]
        n = random.randint(-amount, amount)
        px[x, y] = (max(0, min(255, r + n)), max(0, min(255, g + n)), max(0, min(255, b + n)))
    return img.filter(ImageFilter.GaussianBlur(0.6))


def sky_roof(d, w, h):
    for y in range(int(h * 0.55)):
        t = y / (h * 0.55)
        d.line([(0, y), (w, y)], fill=(int(140 + 60 * t), int(180 + 40 * t), int(220 + 20 * t)))
    d.rectangle([0, int(h * 0.55), w, h], fill=(96, 98, 102))
    for x in range(0, w, 60):
        d.line([(x, int(h * 0.55)), (x - 120, h)], fill=(88, 90, 94), width=2)


def rooftop_unit(dirty):
    img = Image.new("RGB", (800, 600))
    d = ImageDraw.Draw(img)
    sky_roof(d, 800, 600)
    d.rectangle([150, 180, 650, 470], fill=(196, 200, 204), outline=(120, 120, 124), width=4)
    d.rectangle([180, 220, 450, 440], fill=(150, 150, 150) if not dirty else (122, 104, 80))
    for x in range(184, 448, 7):
        d.line([(x, 222), (x, 438)], fill=(205, 208, 212) if not dirty else (95, 80, 60), width=2)
    if dirty:
        for _ in range(140):
            x, y = random.randint(185, 445), random.randint(225, 435)
            r = random.randint(2, 9)
            d.ellipse([x - r, y - r, x + r, y + r], fill=(70, 58, 40))
    d.ellipse([480, 230, 630, 380], fill=(60, 62, 66), outline=(30, 30, 30), width=4)
    for a in range(0, 360, 60):
        x = 555 + 60 * math.cos(math.radians(a))
        y = 305 + 60 * math.sin(math.radians(a))
        d.line([(555, 305), (x, y)], fill=(150, 150, 150), width=10)
    d.ellipse([540, 290, 570, 320], fill=(40, 40, 40))
    d.text((480, 400), "RTU-480", font=font(24), fill=(40, 40, 40))
    return img


def thermal(hot):
    img = Image.new("RGB", (800, 600), (12, 10, 60))
    d = ImageDraw.Draw(img)
    for i in range(6):
        y = 90 + i * 80
        d.rectangle([220, y, 580, y + 55], fill=(40, 30, 120), outline=(70, 60, 170), width=3)
        for j in range(4):
            d.rectangle([240 + j * 85, y + 10, 300 + j * 85, y + 45], fill=(60, 50, 150))
    if hot:
        for r, col in [(120, (120, 30, 140)), (85, (200, 40, 60)), (55, (240, 120, 20)), (30, (255, 220, 60)), (12, (255, 255, 200))]:
            d.ellipse([420 - r, 270 - r, 420 + r, 270 + r], fill=col)
    d.line([(400, 270), (440, 270)], fill=(255, 255, 255), width=2)
    d.line([(420, 250), (420, 290)], fill=(255, 255, 255), width=2)
    d.text((30, 30), "68.0°C" if hot else "31.2°C", font=font(40), fill=(255, 255, 255))
    for i in range(10):
        c = (int(25 * i), int(10 + 20 * i * (i > 5)), int(200 - 18 * i))
        d.rectangle([740, 120 + i * 36, 770, 156 + i * 36], fill=c)
    img = img.filter(ImageFilter.GaussianBlur(4 if hot else 3))
    return img


def panel():
    img = Image.new("RGB", (800, 600), (210, 205, 195))
    d = ImageDraw.Draw(img)
    d.rectangle([200, 60, 600, 560], fill=(130, 134, 140), outline=(80, 80, 84), width=6)
    d.rectangle([230, 90, 570, 530], fill=(40, 42, 46))
    for i in range(10):
        for side in (0, 1):
            x = 250 + side * 170
            y = 105 + i * 42
            color = (30, 30, 34) if not (i == 6 and side == 1) else (245, 245, 240)
            d.rectangle([x, y, x + 130, y + 32], fill=color, outline=(90, 90, 96), width=2)
            d.rectangle([x + 50, y + 8, x + 80, y + 24], fill=(200, 200, 200))
    d.text((430, 360), "NEW", font=font(18), fill=(200, 30, 30))
    return img


def water_heater(leak):
    img = Image.new("RGB", (800, 600), (182, 172, 158))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 470, 800, 600], fill=(150, 146, 140))
    d.rounded_rectangle([270, 60, 530, 500], radius=60, fill=(232, 232, 228), outline=(150, 150, 150), width=4)
    d.rectangle([380, 20, 420, 70], fill=(170, 110, 60))
    d.rectangle([450, 160, 600, 185], fill=(185, 120, 70))
    d.rectangle([585, 150, 615, 195], fill=(200, 40, 40) if not leak else (130, 90, 60))
    if leak:
        for i in range(14):
            x = 600 + random.randint(-12, 12)
            y = 200 + i * 20
            d.ellipse([x - 6, y - 9, x + 6, y + 9], fill=(70, 130, 220))
        d.ellipse([430, 480, 760, 560], fill=(80, 120, 190))
        for _ in range(40):
            x, y = random.randint(590, 615), random.randint(150, 195)
            d.point((x, y), fill=(60, 140, 60))
    d.text((330, 260), "50 GAL", font=font(28), fill=(80, 80, 80))
    return img


def fan(worn):
    img = Image.new("RGB", (800, 600), (225, 225, 222))
    d = ImageDraw.Draw(img)
    d.rectangle([180, 80, 620, 520], fill=(170, 172, 176), outline=(110, 110, 110), width=5)
    d.ellipse([230, 130, 570, 470], fill=(70, 72, 76))
    for a in range(0, 360, 45):
        x = 400 + 150 * math.cos(math.radians(a))
        y = 300 + 150 * math.sin(math.radians(a))
        d.polygon([(400, 300), (x, y), (400 + 150 * math.cos(math.radians(a + 22)), 300 + 150 * math.sin(math.radians(a + 22)))],
                  fill=(150, 154, 160))
    d.ellipse([370, 270, 430, 330], fill=(120, 80, 40) if worn else (200, 200, 205))
    return img


def contactor():
    img = Image.new("RGB", (800, 600), (200, 204, 200))
    d = ImageDraw.Draw(img)
    d.rectangle([250, 120, 550, 480], fill=(235, 235, 230), outline=(90, 90, 90), width=5)
    for i in range(3):
        d.rectangle([290 + i * 80, 140, 330 + i * 80, 190], fill=(190, 160, 60))
        d.rectangle([290 + i * 80, 410, 330 + i * 80, 460], fill=(190, 160, 60))
    for _ in range(260):
        x, y = random.randint(270, 450), random.randint(130, 300)
        r = random.randint(3, 14)
        d.ellipse([x - r, y - r, x + r, y + r], fill=(30 + random.randint(0, 25),) * 3)
    d.text((300, 320), "40A", font=font(40), fill=(60, 60, 60))
    return img


def valve():
    img = Image.new("RGB", (800, 600), (182, 172, 158))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 270, 800, 330], fill=(185, 120, 70))
    d.rectangle([330, 250, 470, 350], fill=(200, 175, 90), outline=(120, 100, 40), width=4)
    d.rectangle([380, 170, 420, 250], fill=(170, 170, 170))
    d.rectangle([300, 150, 560, 185], fill=(220, 30, 30))
    d.text((40, 520), "No leaks - pressure test OK", font=font(30), fill=(30, 30, 30))
    return img


SCRIPT = [
    ("11/18/26", None, None, "Messages and calls are end-to-end encrypted. No one outside of this chat, not even WhatsApp, can read or listen to them."),
    ("11/18/26", "7:02 AM", "Dana Ruiz", "Morning team. Today: WO-24017 Maple Grove Dental (HVAC PM), WO-24019 Copperfield Hotel (generator test), WO-24023 Riverside Auto Body (panel inspection), WO-24026 Summit Ridge Apts (water heater)"),
    ("11/18/26", "7:48 AM", "Alex Morgan", "Arrived on site WO-24017 Maple Grove Dental"),
    ("11/18/26", "8:15 AM", "Alex Morgan", ("rooftop_before", "WO-24017 rooftop unit before cleaning, coil very dirty")),
    ("11/18/26", "8:40 AM", "Jordan Lee", "Starting WO-24019 at Copperfield, generator load test"),
    ("11/18/26", "9:05 AM", "Chris Taylor", "WO-24023 panel inspection started"),
    ("11/18/26", "9:32 AM", "Chris Taylor", ("thermal_hot", "WO-24023 hot spot on breaker 14, 68°C")),
    ("11/18/26", "9:35 AM", "Chris Taylor", "Need 1x 20A breaker for WO-24023, can someone bring one from the warehouse?"),
    ("11/18/26", "9:50 AM", "Dana Ruiz", "Sam can pick it up on the way. Sam?"),
    ("11/18/26", "9:52 AM", "Sam Bailey", "On it, will bring the breaker by 11"),
    ("11/18/26", "10:20 AM", "Alex Morgan", ("rooftop_after", "After cleaning")),
    ("11/18/26", "10:24 AM", "Alex Morgan", "WO-24017 completed. Filters replaced, coils cleaned, belts OK. Moving to next site"),
    ("11/18/26", "10:58 AM", "Jordan Lee", "WO-24019 generator test passed, 45 min at 80% load. Done"),
    ("11/18/26", "11:10 AM", "Sam Bailey", "Breaker delivered to Chris"),
    ("11/18/26", "11:41 AM", "Chris Taylor", ("panel_new", "Breaker 14 replaced")),
    ("11/18/26", "11:45 AM", "Chris Taylor", "WO-24023 thermal scan OK after replacement. Completed"),
    ("11/18/26", "1:15 PM", "Sam Bailey", "Arrived WO-24026 Summit Ridge Apartments"),
    ("11/18/26", "1:40 PM", "Sam Bailey", ("heater_leak", "WO-24026 water leak under the heater, relief valve corroded")),
    ("11/18/26", "1:42 PM", "Sam Bailey", "WO-24026 problem: relief valve leaking and the shutoff is seized.\nNeed a 3/4 in ball valve.\nWater is off for building B until fixed"),
    ("11/18/26", "2:05 PM", "Dana Ruiz", "Ordered, arrives tomorrow 8am. Please make the area safe and tag it out"),
    ("11/18/26", "2:20 PM", "Sam Bailey", "Area tagged out, warning sign placed (safety)"),
    ("11/18/26", "3:30 PM", "Jordan Lee", "<Media omitted>"),
    ("11/18/26", "4:45 PM", "Dana Ruiz", "Thanks all. Tomorrow 8am start, WO-24026 first thing"),
    ("11/19/26", "7:55 AM", "Sam Bailey", "Back at WO-24026, valve arrived"),
    ("11/19/26", "8:30 AM", "Alex Morgan", "Arrived WO-24031 Lakeside Bakery, walk-in cooler alarm"),
    ("11/19/26", "9:10 AM", "Sam Bailey", ("valve_new", "WO-24026 new ball valve installed")),
    ("11/19/26", "9:12 AM", "Sam Bailey", "WO-24026 fixed, water restored to building B. Completed"),
    ("11/19/26", "9:45 AM", "Alex Morgan", ("contactor", "WO-24031 compressor contactor burnt, replacing it")),
    ("11/19/26", "10:30 AM", "Alex Morgan", "WO-24031 cooler back at 36F, done"),
    ("11/19/26", "11:00 AM", "Jordan Lee", "WO-24034 Bluewater Fitness exhaust fan very noisy, bearing worn. Need a 6205-2RS bearing, ordering"),
    ("11/19/26", "11:02 AM", "Jordan Lee", ("fan_worn", "WO-24034 bearing")),
    ("11/19/26", "2:15 PM", "Chris Taylor", "Near miss at WO-24036: ladder slipped on wet floor, nobody hurt. Added a spotter"),
    ("11/19/26", "3:00 PM", "Chris Taylor", "WO-24036 Oakwood Senior Living fire alarm panel test done, all zones OK. Completed"),
    ("11/20/26", "8:05 AM", "Jordan Lee", "WO-24034 bearing arrived, starting"),
    ("11/20/26", "9:20 AM", "Jordan Lee", ("fan_new", "WO-24034 new bearing, fan quiet now")),
    ("11/20/26", "9:22 AM", "Jordan Lee", "WO-24034 completed"),
    ("11/20/26", "10:10 AM", "Chris Taylor", "WO-24039 Pinecrest Elementary, no access to the boiler room, waiting for the custodian"),
    ("11/20/26", "11:30 AM", "Chris Taylor", "WO-24039 got access, boiler inspection started"),
    ("11/20/26", "1:50 PM", "Chris Taylor", "WO-24039 inspection completed, report to follow"),
    ("11/20/26", "4:30 PM", "Dana Ruiz", "Great week team, thank you"),
]

PHOTOS = {
    "rooftop_before": lambda: rooftop_unit(True), "rooftop_after": lambda: rooftop_unit(False),
    "thermal_hot": lambda: thermal(True), "panel_new": panel, "heater_leak": lambda: water_heater(True),
    "valve_new": valve, "contactor": contactor, "fan_worn": lambda: fan(True), "fan_new": lambda: fan(False),
}


def build():
    OUT.mkdir(parents=True, exist_ok=True)
    lines, counter = [], {}
    for day, time, sender, body in SCRIPT:
        if sender is None:
            lines.append(f"{day}, 7:00 AM - {body}")
            continue
        if isinstance(body, tuple):
            key, caption = body
            m, d, y = day.split("/")
            stamp_day = f"20{y}{int(m):02d}{int(d):02d}"
            counter[stamp_day] = counter.get(stamp_day, 0) + 1
            name = f"IMG-{stamp_day}-WA{counter[stamp_day]:04d}.jpg"
            hh, rest = time.split(":")
            mm, ampm = rest.split()
            h24 = int(hh) % 12 + (12 if ampm == "PM" else 0)
            img = noise(PHOTOS[key]())
            stamp(img, f"20{y}-{int(m):02d}-{int(d):02d} {h24:02d}:{mm}")
            img.save(OUT / name, quality=80)
            body = f"{name} (file attached)\n{caption}"
        lines.append(f"{day}, {time} - {sender}: {body}")
    CHAT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Sample chat -> {CHAT.relative_to(ROOT)} ({len(lines)} messages, {sum(counter.values())} photos, fictional)")


if __name__ == "__main__":
    if CHAT.exists() and "--force" not in sys.argv:
        print("Sample chat already exists. Run with --force to recreate it.")
        sys.exit(0)
    build()

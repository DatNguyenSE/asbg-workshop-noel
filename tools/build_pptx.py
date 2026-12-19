"""Dựng lại bộ slide HTML thành file PowerPoint có thể chỉnh sửa (để đưa vào Canva).

Mỗi chữ, khối màu, icon và ảnh meme là một đối tượng riêng nên kéo thả được.
Chạy: python tools/build_pptx.py  ->  slides/ASBG-Workshop-Giang-sinh.pptx
"""

import pathlib
import subprocess

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt
from lxml import etree

ROOT = pathlib.Path(__file__).resolve().parent.parent
SLIDES = ROOT / "slides"
ASSETS = SLIDES / "assets"
MEMES = ASSETS / "memes"
ICON_DIR = ASSETS / "icons-png"
OUT = SLIDES / "ASBG-Workshop-Giang-sinh.pptx"

BG = "0d1626"
CARD = "142039"
CHIP = "1b2a48"
LINE = "222f47"
INK = "f2f5fa"
MUTED = "a3b2ca"
ACCENT = "ff9a1f"
ACCENT_INK = "1a1203"
RED = "ff6b6b"
GHOST = "18213a"
DASH = "4a5670"

DISPLAY = "Anton"
BODY = "Be Vietnam Pro"

ICONS = [
    "snowflake", "users-three", "certificate", "chalkboard-teacher", "briefcase",
    "pencil-simple", "magnifying-glass", "trophy", "camera", "x-circle", "coffee",
    "robot", "qr-code", "alarm", "user-focus", "shield-check", "hourglass-medium",
    "lock-key", "globe-hemisphere-east", "coins", "desktop-tower", "archive-box",
    "lightning", "table", "key", "piggy-bank", "timer", "ranking", "path",
    "hand-waving", "calendar-check", "books", "chats-circle", "tree-evergreen",
    "paint-brush", "cards", "check-circle", "arrows-left-right", "gift", "cloud",
    "caret-right", "image",
]


def px(v: float) -> Emu:
    return Emu(int(round(v * 9525)))


def rgb(hex6: str) -> RGBColor:
    return RGBColor.from_string(hex6)


# ---------- Icons: vẽ bằng font Phosphor trong Chrome, cắt và tô màu bằng Pillow ----------

def render_icons() -> None:
    ICON_DIR.mkdir(parents=True, exist_ok=True)
    cell, cols = 256, 8
    rows = (len(ICONS) + cols - 1) // cols
    cells = "".join(
        f'<div class="c"><i class="ph-bold ph-{n}"></i></div>' for n in ICONS
    )
    html = SLIDES / "_icon_sheet.html"
    html.write_text(
        f"""<!doctype html><html><head><meta charset="utf-8">
<link rel="stylesheet" href="assets/icons/style.css">
<style>html,body{{margin:0;background:transparent}}
.g{{display:grid;grid-template-columns:repeat({cols},{cell}px)}}
.c{{width:{cell}px;height:{cell}px;display:flex;align-items:center;justify-content:center}}
i{{font-size:224px;color:#fff;line-height:1}}</style></head>
<body><div class="g">{cells}</div></body></html>""",
        encoding="utf-8",
    )
    sheet = SLIDES / "_icon_sheet.png"
    chrome = next(
        p for p in [
            pathlib.Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
            pathlib.Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
            pathlib.Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
            pathlib.Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
        ] if p.exists()
    )
    subprocess.run(
        [str(chrome), "--headless=new", "--disable-gpu", "--hide-scrollbars",
         "--default-background-color=00000000", f"--window-size={cols * cell},{rows * cell}",
         "--virtual-time-budget=2000", f"--screenshot={sheet}", html.as_uri()],
        check=True, capture_output=True,
    )
    img = Image.open(sheet).convert("RGBA")
    for i, name in enumerate(ICONS):
        r, c = divmod(i, cols)
        tile = img.crop((c * cell, r * cell, (c + 1) * cell, (r + 1) * cell))
        tile.save(ICON_DIR / f"{name}.png")
    html.unlink()
    sheet.unlink()


def icon_path(name: str, color: str) -> pathlib.Path:
    out = ICON_DIR / f"{name}-{color}.png"
    if not out.exists():
        base = Image.open(ICON_DIR / f"{name}.png").convert("RGBA")
        alpha = base.getchannel("A")
        solid = Image.new("RGBA", base.size, "#" + color)
        solid.putalpha(alpha)
        solid.save(out)
    return out


# ---------- Shape helpers ----------

def set_bg(slide) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(BG)


def rect(slide, x, y, w, h, fill=CARD, line=LINE, radius=22, dash=False, name=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(x), px(y), px(w), px(h))
    shape.adjustments[0] = min(0.5, radius / min(w, h))
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    else:
        shape.fill.background()
    if line:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(2.2 if dash else 0.75)
        if dash:
            shape.line.dash_style = 7  # dash
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    if name:
        shape.name = name
    return shape


def circle(slide, x, y, d, line):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, px(x), px(y), px(d), px(d))
    shape.fill.background()
    shape.line.color.rgb = rgb(line)
    shape.line.width = Pt(2.2)
    shape.line.dash_style = 7
    shape.shadow.inherit = False
    return shape


def text(slide, x, y, w, h, lines, size, font=BODY, color=INK, bold=False,
         align="left", spacing=1.0, anchor="top", outline=None, spacing_pt=None, name=None):
    """lines: chuỗi, hoặc list các dòng; mỗi dòng là chuỗi hoặc list (đoạn, màu, đậm)."""
    box = slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
    if name:
        box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(lines, str):
        lines = [lines]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        p.line_spacing = spacing
        segs = [(line, color, bold)] if isinstance(line, str) else line
        for seg in segs:
            seg = list(seg)
            seg_text = seg[0]
            seg_color = seg[1] if len(seg) > 1 else color
            seg_bold = seg[2] if len(seg) > 2 else bold
            run = p.add_run()
            run.text = seg_text
            f = run.font
            f.name = font
            f.size = Pt(size * 0.75)
            f.bold = seg_bold
            f.color.rgb = rgb(seg_color)
            rpr = run._r.get_or_add_rPr()
            for tag in ("a:latin", "a:ea", "a:cs"):
                el = rpr.find(qn(tag))
                if el is None:
                    el = etree.SubElement(rpr, qn(tag))
                el.set("typeface", font)
            if spacing_pt:
                rpr.set("spc", str(int(spacing_pt * 100)))
            if outline:
                ln = etree.SubElement(rpr, qn("a:ln"), w=str(int(outline * 12700)))
                sf = etree.SubElement(ln, qn("a:solidFill"))
                etree.SubElement(sf, qn("a:srgbClr"), val="0B0B0B")
                rpr.remove(ln)
                rpr.insert(0, ln)
    return box


def icon(slide, name, x, y, size, color=ACCENT):
    return slide.shapes.add_picture(str(icon_path(name, color)), px(x), px(y), px(size), px(size))


def picture(slide, path, x, y, w, h, rotation=0.0, name=None):
    pic = slide.shapes.add_picture(str(path), px(x), px(y), px(w), px(h))
    pic.rotation = rotation
    if name:
        pic.name = name
    return pic


def meme(slide, file, x, y, w, h, rotation, captions, name):
    """captions: list (chữ, top, left, width, cỡ, kiểu) với tọa độ tương đối trong ảnh. kiểu 'ink' = chữ đen."""
    picture(slide, MEMES / file, x, y, w, h, rotation, name=f"Meme {name}")
    for cap, cy, cx, cw, size, style in captions:
        ink = style == "ink"
        box = text(slide, x + cx, y + cy, cw, size * 3, cap.upper(), size, DISPLAY,
                   "111111" if ink else "FFFFFF", align="center", spacing=1.0,
                   outline=None if ink else 1.6, name=f"Chú thích meme {name}")
        box.rotation = rotation


def footer(slide):
    icon(slide, "cloud", 118, 1008, 30)
    text(slide, 156, 1008, 300, 32, "ASBG FPT", 22, BODY, MUTED, bold=True)


def kicker(slide, x, y, s, w=1000):
    text(slide, x, y, w, 40, s.upper(), 26, BODY, ACCENT, bold=True, spacing_pt=3)


def heading(slide, x, y, w, lines, size=104, h=None, align="left"):
    """lines: list dòng; mỗi dòng list (đoạn, màu)."""
    norm = []
    for line in lines:
        segs = [(line, INK)] if isinstance(line, str) else line
        norm.append([(s.upper(), c) for s, c in segs])
    return text(slide, x, y, w, h or size * 1.2 * len(lines), norm, size, DISPLAY, INK,
                align=align, spacing=1.0)


def ticks(slide, x, y, items, icon_color=ACCENT, gap=77, w=720, size=34):
    for i, (ic, content) in enumerate(items):
        yy = y + i * gap
        icon(slide, ic, x, yy + 2, 46, icon_color)
        text(slide, x + 75, yy, w, 60, [content] if isinstance(content, list) else content, size, BODY, INK)


def chip(slide, x, y, w, label, ic=None, h=78):
    rect(slide, x, y, w, h, CHIP, LINE, radius=h / 2)
    tx = x + 32
    if ic:
        icon(slide, ic, x + 30, y + (h - 38) / 2, 38)
        tx = x + 80
    text(slide, tx, y, w - (tx - x) - 20, h, label, 32, BODY, INK, bold=True, anchor="middle")


# ---------- Slides ----------

def build() -> None:
    prs = Presentation()
    prs.slide_width = px(1920)
    prs.slide_height = px(1080)
    blank = prs.slide_layouts[6]

    def new():
        s = prs.slides.add_slide(blank)
        set_bg(s)
        return s

    # 1. Mở đầu
    s = new()
    icon(s, "snowflake", 1380, 160, 680, GHOST)
    kicker(s, 120, 280, "AWS Student Builder Group FPT")
    heading(s, 120, 330, 1500, ["Workshop &", [("Giao lưu Giáng sinh", ACCENT)]], 150)
    text(s, 120, 725, 1500, 60, "16:00, thứ 3, ngày 22/12. Học cloud từ con số 0, chơi game và nhận quà.", 40, BODY, MUTED)
    footer(s)

    # 2. Chương trình
    s = new()
    heading(s, 120, 105, 1500, ["Chiều nay có gì?"])
    agenda = [
        ("16:00", "Khai mạc, giới thiệu CLB"), ("16:25", "Game 1: Hai sự thật, một lời nói dối"),
        ("16:45", "Tạo tài khoản AWS, nhận credit"), ("17:25", "Game 2: Quiz Kahoot"),
        ("17:40", "Mentor chia sẻ"), ("18:00", "Hỏi đáp, kế hoạch kỳ tới"),
        ("18:15", "Game 3: Vẽ đoán dịch vụ AWS"), ("18:30", "Tổng kết điểm và phát quà"),
    ]
    for i, (t, label) in enumerate(agenda):
        r, c = divmod(i, 4)
        x, y = 120 + c * 427, 303 + r * 265
        last = i == 7
        rect(s, x, y, 400, 238, ACCENT if last else CARD, None if last else LINE)
        text(s, x + 36, y + 34, 330, 70, t, 54, DISPLAY, ACCENT_INK if last else ACCENT)
        text(s, x + 36, y + 118, 330, 100, label, 32, BODY, ACCENT_INK if last else INK, bold=True, spacing=1.05)
    footer(s)

    # 3. Hai đội
    s = new()
    heading(s, 120, 295, 700, ["Đội 1", [("vs ", ACCENT), ("Đội 2", INK)]])
    text(s, 120, 580, 680, 200, [[("Mỗi game, mỗi câu trả lời đúng đều có điểm. Cuối buổi, ", MUTED, False),
                                  ("đội nhiều điểm hơn nhận quà lớn.", INK, True)]], 40, BODY, MUTED, spacing=1.2)
    meme(s, "yelling-cat.jpg", 886, 241, 914, 588, 2, [
        ("Đội 1", 18, 30, 400, 50, "ink"), ("Đội 2", 18, 484, 400, 50, "ink"),
    ], "Đội 1 vs Đội 2")
    footer(s)

    # 4. ASBG là gì
    s = new()
    heading(s, 120, 300, 800, ["ASBG FPT", "là gì?"])
    text(s, 120, 590, 800, 200, "Nhóm sinh viên FPT cùng học và thực hành cloud với AWS. Chưa biết gì cũng không sao, mình bắt đầu từ số 0.", 40, BODY, MUTED, spacing=1.2)
    ticks(s, 1125, 345, [
        ("users-three", "Học cùng nhau, làm dự án cùng nhau"),
        ("certificate", [("Mục tiêu kỳ này: chứng chỉ ", INK, False), ("AWS Cloud Practitioner", INK, True)]),
        ("chalkboard-teacher", "Học miễn phí, có mentor hướng dẫn"),
        ("briefcase", "Có dự án thật để đưa vào CV"),
    ], gap=120, w=600)
    footer(s)

    # 5. Core team & mentor
    s = new()
    heading(s, 120, 105, 1600, ["Những người đứng sau", [("ASBG FPT", ACCENT)]])
    for i in range(6):
        x = 120 + i * 285
        mentor = i >= 4
        circle(s, x, 425, 255, ACCENT if mentor else DASH)
        text(s, x, 425, 255, 255, "Ảnh", 24, BODY, MUTED, bold=True, align="center", anchor="middle")
        text(s, x - 10, 700, 275, 45, "[Tên]", 30, BODY, INK, bold=True, align="center")
        text(s, x - 10, 745, 275, 40, "Mentor" if mentor else "[Vai trò]", 24, BODY, ACCENT if mentor else MUTED, align="center")
    footer(s)

    # 6. Game 1
    s = new()
    kicker(s, 120, 238, "Game 1")
    heading(s, 120, 300, 820, ["Hai sự thật,", [("một lời nói dối", ACCENT)]], 92)
    ticks(s, 120, 575, [
        ("pencil-simple", "Viết 3 điều về bản thân: 2 thật, 1 sai"),
        ("magnifying-glass", "Đội bên kia đoán điều nào là nói dối"),
        ("trophy", "Đoán đúng +1 điểm. Đoán sai thì đội người đọc +1"),
    ], w=740)
    meme(s, "monkey-puppet.jpg", 1005, 204, 795, 661, -2, [
        ('Khi nghe bạn kể "mình từng ăn 5 bát phở một lần"', 22, 40, 715, 50, "ink"),
    ], "Hai sự thật")
    footer(s)

    # 7. Chụp ảnh
    s = new()
    icon(s, "camera", 870, 215, 180)
    heading(s, 160, 420, 1600, ["Chụp ảnh chung", "lần 1"], 150, align="center")
    text(s, 160, 815, 1600, 60, "Xong thì về chỗ, mở laptop chuẩn bị workshop nhé.", 40, BODY, MUTED, align="center")
    footer(s)

    # 8. Trước khi biết cloud
    s = new()
    meme(s, "sad-pablo.jpg", 120, 202, 676, 666, -2, [
        ("Có ý tưởng dự án, không có máy để chạy", 500, 30, 616, 52, "white"),
    ], "Trước khi biết Cloud")
    heading(s, 886, 235, 900, ["Trước khi", [("biết ", INK), ("Cloud", ACCENT)]])
    ticks(s, 888, 545, [
        ("x-circle", "Mua máy chủ hết cả tiền học bổng"),
        ("x-circle", "Cúp điện, mất mạng là web sập"),
        ("x-circle", "Máy hỏng thì tự ôm đi sửa"),
        ("x-circle", "Ý tưởng nằm mãi trong note điện thoại"),
    ], icon_color=RED, w=820)
    footer(s)

    # 9. Sau khi biết cloud
    s = new()
    heading(s, 120, 175, 900, ["Sau khi", [("biết ", INK), ("Cloud", ACCENT)]])
    text(s, 120, 468, 820, 130, "Bấm vài nút là có máy chạy. Ý tưởng nào cũng thử được:", 40, BODY, MUTED, spacing=1.2)
    chip(s, 120, 625, 373, "Web bán trà sữa", "coffee")
    chip(s, 512, 625, 414, "Chatbot AI cho lớp", "robot")
    chip(s, 120, 721, 354, "App điểm danh", "qr-code")
    chip(s, 493, 721, 404, "Bot nhắc deadline", "alarm")
    chip(s, 120, 817, 388, "Portfolio cá nhân", "user-focus")
    meme(s, "leo-cheers.jpg", 1124, 310, 676, 450, 2, [
        ("Deploy xong project đầu tiên", 355, 20, 636, 50, "white"),
    ], "Sau khi biết Cloud")
    footer(s)

    # 10. Cloud là gì
    s = new()
    meme(s, "pigeon.jpg", 120, 178, 795, 714, -2, [
        ("Sinh viên năm nhất", 205, 64, 340, 46, "white"),
        ("Đám mây trên trời", 22, 480, 300, 46, "white"),
        ("Đây có phải là Cloud?", 610, 40, 715, 56, "white"),
    ], "Cloud là gì")
    kicker(s, 1005, 252, "Không hẳn", 700)
    text(s, 1005, 315, 800, 300, [
        [("CLOUD LÀ ", INK), ("THUÊ MÁY TÍNH", ACCENT)],
        [("CỦA NGƯỜI KHÁC QUA", INK)],
        [("INTERNET, THAY VÌ TỰ MUA.", INK)],
    ], 72, DISPLAY, INK, spacing=1.05)
    text(s, 1005, 640, 780, 200, [[("Dùng bao nhiêu trả bấy nhiêu, không dùng nữa thì tắt. ", MUTED, False),
                                   ("AWS", INK, True), (" là dịch vụ cloud của Amazon.", MUTED, False)]], 40, BODY, MUTED, spacing=1.2)
    footer(s)

    # 11. Credit
    s = new()
    heading(s, 120, 200, 950, ["AWS tặng tiền", "cho người mới"])
    text(s, 120, 485, 420, 210, "$100", 180, DISPLAY, ACCENT)
    text(s, 120, 700, 330, 90, "ngay khi tạo tài khoản", 28, BODY, MUTED, bold=True, spacing=1.2)
    text(s, 528, 545, 70, 150, "+", 120, DISPLAY, MUTED, align="center")
    text(s, 664, 485, 420, 210, "$100", 180, DISPLAY, ACCENT)
    text(s, 664, 700, 340, 90, "làm hoạt động khám phá, $20 mỗi cái", 28, BODY, MUTED, bold=True, spacing=1.2)
    text(s, 120, 812, 950, 60, [[("Tối đa ", MUTED, False), ("$200 credit", INK, True), (", dùng trong ", MUTED, False),
                                 ("6 tháng", INK, True), (".", MUTED, False)]], 40, BODY, MUTED)
    meme(s, "fry-money.jpg", 1124, 345, 676, 380, 2, [
        ("Nghe AWS cho $200", 24, 28, 620, 44, "white"),
        ("Đưa đây!", 285, 28, 620, 52, "white"),
    ], "AWS tặng credit")
    footer(s)

    # 12. Free plan
    s = new()
    meme(s, "drake.jpg", 120, 138, 795, 795, 0, [
        ("Paid plan khi mới học", 125, 425, 345, 54, "ink"),
        ("Free plan", 510, 425, 345, 54, "ink"),
    ], "Free plan")
    heading(s, 1005, 275, 850, ["Người mới chọn", [("Free plan", ACCENT)]], 92)
    ticks(s, 1005, 545, [
        ("shield-check", "Không bị tính phí cho đến khi tự nâng cấp"),
        ("hourglass-medium", "Kết thúc sau 6 tháng hoặc khi hết credit"),
        ("lock-key", "Chặn sẵn các dịch vụ đắt tiền, khó lỡ tay tiêu hết"),
    ], w=720)
    footer(s)

    # 13. Tạo tài khoản
    s = new()
    heading(s, 120, 105, 1700, [[("Tạo tài khoản ", INK), ("trong 6 bước", ACCENT)]])
    steps = [
        [("Vào ", INK, False), ("aws.amazon.com/free", INK, True), (", chọn ", INK, False), ("Create free account", INK, True)],
        [("Nhập email, nhận mã xác nhận", INK, False)],
        [("Đặt mật khẩu mạnh cho tài khoản root", INK, False)],
        [("Chọn ", INK, False), ("Free plan", INK, True)],
        [("Nhập thông tin, thẻ và xác thực số điện thoại", INK, False)],
        [("Đăng nhập ", ACCENT_INK, False), ("AWS Console", ACCENT_INK, True), (". Xong!", ACCENT_INK, False)],
    ]
    for i, segs in enumerate(steps):
        r, c = divmod(i, 3)
        x, y = 120 + c * 570, 300 + r * 290
        last = i == 5
        rect(s, x, y, 540, 258, ACCENT if last else CARD, None if last else LINE)
        text(s, x + 36, y + 30, 80, 100, str(i + 1), 70, DISPLAY, ACCENT_INK if last else ACCENT)
        text(s, x + 130, y + 42, 375, 200, [segs], 31, BODY, INK, spacing=1.2)
    footer(s)

    # 14. MFA
    s = new()
    meme(s, "roll-safe.jpg", 120, 345, 676, 380, -2, [
        ("Không lo mất tài khoản", 24, 28, 620, 46, "white"),
        ("nếu đã bật MFA", 290, 28, 620, 46, "white"),
    ], "Bật MFA")
    heading(s, 886, 185, 950, ["Việc đầu tiên:", [("bật MFA", ACCENT)]])
    text(s, 886, 490, 800, 200, [[("Đăng nhập 2 lớp: ngoài mật khẩu, nhập thêm ", MUTED, False), ("mã 6 số", INK, True),
                                  (" trên app điện thoại như Google Authenticator.", MUTED, False)]], 40, BODY, MUTED, spacing=1.2)
    chip(s, 886, 703, 278, "Tên tài khoản")
    icon(s, "caret-right", 1174, 724, 36, MUTED)
    chip(s, 1220, 703, 390, "Security credentials")
    chip(s, 886, 799, 365, "Assign MFA device")
    footer(s)

    # 15. Console
    s = new()
    heading(s, 120, 105, 1700, [[("Đi một vòng ", INK), ("AWS Console", ACCENT)]])
    cards = [
        ("magnifying-glass", "Thanh tìm kiếm", [[("Gõ tên dịch vụ để mở, ví dụ \"S3\" hay \"EC2\".", MUTED, False)]], False),
        ("globe-hemisphere-east", "Chọn Region", [[("Ở Việt Nam chọn ", "4a3410", False), ("Asia Pacific (Singapore)", ACCENT_INK, True), (" cho gần.", "4a3410", False)]], True),
        ("coins", "Xem credit", [[("Tìm \"Billing\", vào mục Credits để xem còn bao nhiêu.", MUTED, False)]], False),
    ]
    for i, (ic, title, body, accent) in enumerate(cards):
        x = 120 + i * 570
        rect(s, x, 300, 540, 455, ACCENT if accent else CARD, None if accent else LINE)
        icon(s, ic, x + 40, 342, 80, ACCENT_INK if accent else ACCENT)
        text(s, x + 40, 455, 460, 70, title.upper(), 52, DISPLAY, ACCENT_INK if accent else INK)
        text(s, x + 40, 560, 460, 170, body, 34, BODY, MUTED, spacing=1.2)
    footer(s)

    # 16. Dịch vụ cơ bản
    s = new()
    heading(s, 120, 85, 1100, [[("7 dịch vụ ", INK), ("cần nhớ", ACCENT)]], 92)
    text(s, 1300, 140, 500, 45, "Cuối buổi có game vẽ lại đó!", 30, BODY, MUTED, bold=True, align="right")
    services = [
        ("desktop-tower", "EC2", "Thuê máy chủ ảo để chạy web, ứng dụng", "Máy tính trên mây"),
        ("archive-box", "S3", "Lưu ảnh, video, tài liệu", "Cái xô đựng file"),
        ("lightning", "Lambda", "Chạy code khi có việc, xong tự dừng", "Bật công tắc là chạy"),
        ("table", "RDS", "Lưu dữ liệu thành các bảng liên kết", "Bảng Excel nối nhau"),
        ("key", "IAM", "Phân quyền ai được làm gì", "Chùm chìa khóa, mỗi người một chìa"),
        ("piggy-bank", "AWS Budgets", "Cảnh báo khi chi phí vượt mức", "Heo đất có chuông báo"),
        ("robot", "Amazon Bedrock", "Dùng model AI để chat, viết, tạo ảnh", "Robot biết trả lời"),
    ]
    for i, (ic, name, what, like) in enumerate(services):
        if i < 4:
            x, y, w = 120 + i * 426, 252, 402
        else:
            x, y, w = 120 + (i - 4) * 568, 618, 544
        accent = name == "Lambda"
        rect(s, x, y, w, 341, ACCENT if accent else CARD, None if accent else LINE)
        icon(s, ic, x + 34, y + 34, 60, ACCENT_INK if accent else ACCENT)
        text(s, x + 34, y + 102, w - 68, 60, name.upper(), 46, DISPLAY, ACCENT_INK if accent else INK)
        text(s, x + 34, y + 165, w - 68, 80, what, 27, BODY, "4a3410" if accent else MUTED, spacing=1.15)
        text(s, x + 34, y + 268, w - 68, 50, like, 27, BODY, ACCENT_INK if accent else INK, bold=True)
    footer(s)

    # 17. Nhận thêm credit
    s = new()
    heading(s, 120, 105, 1700, [[("Nhận thêm credit ", INK), ("ngay hôm nay", ACCENT)]])
    for i, (title, body) in enumerate([
        ("AWS Budgets", "Đặt cảnh báo chi phí, ví dụ vượt $1 thì gửi email báo mình."),
        ("Amazon Bedrock", "Vào playground, chọn model AI, gõ thử: \"Viết lời chúc Giáng sinh cho CLB\"."),
    ]):
        x = 120 + i * 855
        accent = i == 0
        rect(s, x, 295, 825, 443, ACCENT if accent else CARD, None if accent else LINE)
        text(s, x + 42, 330, 400, 140, "+$20", 120, DISPLAY, ACCENT_INK if accent else ACCENT)
        text(s, x + 42, 490, 740, 70, title.upper(), 52, DISPLAY, ACCENT_INK if accent else INK)
        text(s, x + 42, 600, 740, 120, body, 34, BODY, "4a3410" if accent else MUTED, spacing=1.2)
    text(s, 120, 785, 540, 78, "Về nhà làm thêm, mỗi cái +$20:", 32, BODY, INK, bold=True, anchor="middle")
    for x, w, label in [(655, 127, "EC2"), (806, 195, "Lambda"), (1025, 130, "RDS"), (1179, 242, "DynamoDB"), (1445, 187, "Amplify")]:
        chip(s, x, 785, w, label)
    footer(s)

    # 18. Nhớ xóa
    s = new()
    heading(s, 120, 300, 850, ["Làm xong", [("nhớ ", INK), ("xóa", ACCENT)]])
    text(s, 120, 590, 830, 200, "Máy chủ EC2, database, bucket còn chạy là còn trừ credit. Thực hành xong thì xóa, và luôn đặt Budget để được báo trước.", 40, BODY, MUTED, spacing=1.2)
    meme(s, "harold.jpg", 1132, 125, 660, 820, 2, [
        ("Quên xóa EC2 sau buổi lab", 22, 24, 612, 44, "white"),
        ("Credit vẫn trừ đều đều", 735, 24, 612, 44, "white"),
    ], "Nhớ xóa tài nguyên")
    footer(s)

    # 19. Kahoot
    s = new()
    kicker(s, 120, 316, "Game 2")
    heading(s, 120, 385, 850, [[("Quiz ", INK), ("Kahoot", ACCENT)]])
    ticks(s, 120, 555, [
        ("qr-code", "Quét mã QR, đặt tên kèm đội: \"An - Đội 1\""),
        ("timer", "Mỗi câu 20 giây"),
        ("ranking", "Điểm đội = tổng điểm 3 người cao nhất"),
    ], w=760)
    meme(s, "pikachu.jpg", 1005, 138, 795, 795, 2, [
        ("Khi Kahoot hỏi đúng phần bạn vừa lướt điện thoại", 60, 40, 715, 56, "ink"),
    ], "Kahoot")
    footer(s)

    # 20. Mentor
    s = new()
    kicker(s, 120, 266, "Mentor chia sẻ")
    heading(s, 120, 335, 900, ["Nghe người", [("đi trước ", INK), ("kể chuyện", ACCENT)]])
    chip(s, 120, 629, 402, "Lộ trình học cloud", "path")
    chip(s, 541, 629, 272, "Chứng chỉ", "certificate")
    chip(s, 120, 725, 412, "Kinh nghiệm đi làm", "briefcase")
    rect(s, 1125, 215, 675, 640, None, DASH, dash=True, name="Khung ảnh mentor")
    icon(s, "image", 1430, 465, 64)
    text(s, 1125, 535, 675, 90, ["Ảnh mentor", "[Tên anh/chị]"], 28, BODY, MUTED, bold=True, align="center")
    footer(s)

    # 21. Hỏi đáp
    s = new()
    icon(s, "hand-waving", 875, 250, 170)
    heading(s, 160, 445, 1600, ["Hỏi gì cũng được"], 150, align="center")
    text(s, 160, 650, 1600, 60, [[("Cứ giơ tay. Câu hỏi hay được ", MUTED, False), ("+1 điểm", INK, True), (" cho đội.", MUTED, False)]],
         40, BODY, MUTED, align="center")
    footer(s)

    # 22. Kỳ tới
    s = new()
    heading(s, 120, 240, 900, ["Kỳ tới", [("ASBG ", INK), ("có gì?", ACCENT)]])
    ticks(s, 120, 545, [
        ("calendar-check", "[Lịch sinh hoạt]"),
        ("books", "[Nhóm học chứng chỉ, dự án thực tế]"),
        ("chats-circle", "[Kênh liên lạc]"),
        ("tree-evergreen", "Nhớ treo điều ước cloud 2027 lên cây thông"),
    ], w=820)
    rect(s, 1183, 255, 558, 558, None, DASH, dash=True, name="Khung mã QR")
    icon(s, "qr-code", 1430, 485, 64)
    text(s, 1183, 555, 558, 45, "Mã QR form đăng ký", 28, BODY, MUTED, bold=True, align="center")
    footer(s)

    # 23. Game 3
    s = new()
    icon(s, "paint-brush", 1300, 500, 640, GHOST)
    kicker(s, 120, 108, "Game 3")
    heading(s, 120, 170, 1200, ["Vẽ đoán", [("dịch vụ AWS", ACCENT)]])
    text(s, 120, 450, 1300, 80, "KHÔNG CHỮ. KHÔNG NÓI. CHỈ VẼ.", 58, DISPLAY, INK)
    chip(s, 120, 581, 601, "Bốc thẻ, vẽ cho đồng đội đoán", "cards")
    chip(s, 740, 581, 343, "Mỗi lượt 1 phút", "timer")
    chip(s, 120, 677, 423, "Đoán đúng +2 điểm", "check-circle")
    chip(s, 562, 677, 587, "Hết giờ, đội kia đoán, đúng +1", "arrows-left-right")
    footer(s)

    # 24. Tổng kết
    s = new()
    icon(s, "gift", 885, 115, 150)
    heading(s, 160, 280, 1600, ["Đội chiến thắng là..."], 150, align="center")
    for i, team in enumerate(["Đội 1", "Đội 2"]):
        x = 520 + i * 460
        rect(s, x, 536, 420, 315)
        text(s, x, 570, 420, 70, team.upper(), 56, DISPLAY, INK, align="center", name=f"Tên {team}")
        text(s, x, 640, 420, 190, "?", 150, DISPLAY, ACCENT, align="center", name=f"Điểm {team}")
    text(s, 160, 895, 1600, 60, "Và không ai về tay không, có quà nhỏ cho tất cả mọi người.", 40, BODY, MUTED, align="center")
    footer(s)

    # 25. Cảm ơn
    s = new()
    icon(s, "snowflake", -120, -80, 560, GHOST)
    icon(s, "snowflake", 1560, 720, 420, GHOST)
    text(s, 160, 200, 1600, 60, "Cảm ơn mọi người đã đến chiều nay", 40, BODY, MUTED, align="center")
    heading(s, 160, 280, 1600, ["AWS Builder", [("2027!", ACCENT)]], 200, align="center")
    text(s, 160, 812, 1600, 60, "Nhớ điền form feedback, rồi ra chụp ảnh chung nhé.", 40, BODY, MUTED, align="center")
    footer(s)

    prs.save(OUT)
    print(f"Saved {OUT} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    if not (ICON_DIR / "cloud.png").exists():
        render_icons()
    build()

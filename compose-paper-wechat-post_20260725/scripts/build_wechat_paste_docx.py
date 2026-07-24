"""Build a WeChat paste-ready Word document from article.md and build-config.json.

The generated DOCX opens in Word's Web Layout, uses large mobile-readable type,
contains no manual page breaks, and embeds all images so the whole article can
be copied into the WeChat Official Accounts editor.
"""

from __future__ import annotations

import json
import hashlib
import re
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


FONT = "Microsoft YaHei"
WECHAT_TEXT_PT = 11.25  # ≈ 15 px after WeChat document import
WECHAT_CAPTION_PT = 10.5  # ≈ 14 px
WECHAT_HEADING_PT = 12.75  # ≈ 17 px
WECHAT_TITLE_PT = WECHAT_TEXT_PT  # same size as body; bold supplies hierarchy
PURPLE = "6B4EC4"
DEEP = "2E2940"
TEXT = "34343B"
TEAL = "257F78"
ORANGE = "C36B3D"
MUTED = "74707C"
ACCENTS = ("7048A8", "C94F7C", "287D78", "C96A2B")
HEADING_PALETTES = (
    ("F4F0FA", "7048A8"),
    ("FFF0F4", "C94F7C"),
    ("EDF8F7", "287D78"),
    ("FFF4E8", "C96A2B"),
)


def set_font(font, size: float | None = None, color: str | None = None) -> None:
    font.name = FONT
    rpr = font._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{key}"), FONT)
    if size is not None:
        font.size = Pt(size)
    if color is not None:
        font.color.rgb = RGBColor.from_string(color)


def set_web_layout(doc: Document) -> None:
    settings = doc.settings._element
    view = settings.find(qn("w:view"))
    if view is None:
        view = OxmlElement("w:view")
        settings.insert(0, view)
    view.set(qn("w:val"), "web")
    zoom = settings.find(qn("w:zoom"))
    if zoom is None:
        zoom = OxmlElement("w:zoom")
        settings.insert(1, zoom)
    zoom.set(qn("w:percent"), "100")


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    name = "msyhbd.ttc" if bold else "msyh.ttc"
    return ImageFont.truetype(str(Path(r"C:\Windows\Fonts") / name), size)


def draw_fruit(draw: ImageDraw.ImageDraw, kind: int, x: int, y: int, s: int) -> None:
    """Draw a small original fruit motif; keep it secondary to academic content."""
    if kind % 6 == 0:  # cherry pair
        draw.line((x, y, x + s // 2, y - s // 2), fill="#557A46", width=max(3, s // 10))
        draw.line((x + s, y, x + s // 2, y - s // 2), fill="#557A46", width=max(3, s // 10))
        draw.ellipse((x - s // 3, y - s // 4, x + s // 3, y + s // 2), fill="#C94F7C")
        draw.ellipse((x + s * 2 // 3, y - s // 4, x + s * 4 // 3, y + s // 2), fill="#A93B67")
    elif kind % 6 == 1:  # blueberry cluster
        for dx, dy, color in ((0, 0, "#5271B8"), (s // 2, s // 4, "#6D58A8"), (s // 4, s // 2, "#3B629B")):
            draw.ellipse((x + dx, y + dy, x + dx + s * 2 // 3, y + dy + s * 2 // 3), fill=color)
    elif kind % 6 == 2:  # lemon slice
        draw.ellipse((x, y, x + s, y + s), fill="#F1C75B", outline="#D49A35", width=max(2, s // 14))
        draw.ellipse((x + s // 7, y + s // 7, x + s * 6 // 7, y + s * 6 // 7), outline="#FFF5C7", width=max(2, s // 12))
        draw.line((x + s // 2, y + s // 7, x + s // 2, y + s * 6 // 7), fill="#FFF5C7", width=max(2, s // 14))
    elif kind % 6 == 3:  # fig
        draw.ellipse((x + s // 5, y + s // 5, x + s * 4 // 5, y + s), fill="#7E4C83")
        draw.polygon(
            ((x + s // 2, y - s // 8), (x + s // 3, y + s // 3), (x + s * 2 // 3, y + s // 3)),
            fill="#66824B",
        )
        draw.ellipse((x + s // 3, y + s // 2, x + s * 2 // 3, y + s * 4 // 5), fill="#D990AA")
    elif kind % 6 == 4:  # apple
        draw.ellipse((x + s // 8, y + s // 4, x + s * 7 // 8, y + s), fill="#D85B52")
        draw.line((x + s // 2, y + s // 4, x + s * 3 // 5, y), fill="#6D593E", width=max(3, s // 12))
        draw.ellipse((x + s * 3 // 5, y, x + s, y + s // 3), fill="#6D9A59")
    else:  # banana
        draw.arc((x, y, x + s, y + s), 20, 165, fill="#E0A82F", width=max(7, s // 6))
        draw.arc((x + s // 8, y + s // 10, x + s * 9 // 8, y + s * 11 // 10), 25, 160, fill="#F3CF55", width=max(6, s // 7))


def add_heading_banner(
    doc: Document, root: Path, heading: str, palette_index: int
) -> None:
    """Rasterize heading styling so WeChat cannot distort cell shading/height."""
    banner_dir = root / "assets" / "heading-banners-v12"
    banner_dir.mkdir(parents=True, exist_ok=True)
    bg, accent = HEADING_PALETTES[palette_index % len(HEADING_PALETTES)]
    digest = hashlib.sha1(f"{heading}|{bg}|{accent}".encode("utf-8")).hexdigest()[:10]
    banner_path = banner_dir / f"heading-{digest}.png"
    if not banner_path.exists():
        width, height = 1500, 150
        image = Image.new("RGB", (width, height), "white")
        draw = ImageDraw.Draw(image)
        # Keep the colored band compact while allowing the badge and fruit to
        # float beyond its top/bottom edges for a lighter editorial look.
        draw.rounded_rectangle((38, 28, width - 38, 122), 30, fill=f"#{bg}")
        draw_fruit(draw, palette_index, width - 128, 40, 62)
        match = re.match(r"^(\d+)\.\s*(.*)$", heading)
        text = match.group(2) if match else heading
        x = 42
        if match:
            draw.ellipse((18, 15, 138, 135), fill=f"#{accent}")
            number = match.group(1).zfill(2)
            number_font = _font(42, True)
            nb = draw.textbbox((0, 0), number, font=number_font)
            draw.text(
                (78 - (nb[2] - nb[0]) / 2, 75 - (nb[3] - nb[1]) / 2 - nb[1]),
                number,
                font=number_font,
                fill="white",
            )
            x = 160
        # Keep section headings close to body-text scale on mobile and shrink
        # long headings until they fit between the number badge and fruit icon.
        font_size = 66
        max_text_width = width - x - 155
        font = _font(font_size, True)
        while draw.textbbox((0, 0), text, font=font)[2] > max_text_width and font_size > 46:
            font_size -= 2
            font = _font(font_size, True)
        if draw.textbbox((0, 0), text, font=font)[2] > max_text_width:
            raise ValueError(f"Section heading does not fit banner: {heading}")
        bbox = draw.textbbox((0, 0), text, font=font)
        text_height = bbox[3] - bbox[1]
        y = (height - text_height) // 2 - bbox[1]
        draw.text((x, y), text, font=font, fill=f"#{accent}")
        image.save(banner_path, optimize=True)
    add_image(doc, root, str(banner_path.relative_to(root)), "", 5.95)


def create_intro_card(root: Path, spec: dict) -> Path:
    out = root / "assets" / "intro-research-snapshot-v4.png"
    width, height = 1500, 620
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle(
        (18, 65, width - 18, height - 35),
        58,
        fill="#F8F3FA",
        outline="#A987C4",
        width=6,
    )
    draw.rounded_rectangle((575, 8, 925, 108), 50, fill="#E2CFF0")
    title = spec.get("title", "研究速览")
    title_font = _font(46, True)
    tb = draw.textbbox((0, 0), title, font=title_font)
    draw.text(
        ((width - (tb[2] - tb[0])) / 2, 55 - (tb[3] - tb[1]) / 2 - tb[1]),
        title,
        font=title_font,
        fill="#513B66",
    )
    stats = spec.get("stats", [])[:3]
    card_colors = (("#F1EAF8", "#7048A8"), ("#FFF0F4", "#C94F7C"), ("#EAF7F6", "#287D78"))
    for index, stat in enumerate(stats):
        x0 = 78 + index * 470
        bg, accent = card_colors[index]
        draw.rounded_rectangle((x0, 150, x0 + 404, 410), 34, fill=bg)
        value = str(stat.get("value", ""))
        value_font = _font(66, True)
        vb = draw.textbbox((0, 0), value, font=value_font)
        draw.text(
            (x0 + 202 - (vb[2] - vb[0]) / 2, 226 - (vb[3] - vb[1]) / 2 - vb[1]),
            value,
            font=value_font,
            fill=accent,
        )
        label = str(stat.get("label", ""))
        label_font = _font(30, True)
        wrapped = "\n".join(
            [label[i : i + 10] for i in range(0, len(label), 10)]
        )
        lb = draw.multiline_textbbox((0, 0), wrapped, font=label_font, spacing=7, align="center")
        draw.multiline_text(
            (
                x0 + 202 - (lb[2] - lb[0]) / 2,
                338 - (lb[3] - lb[1]) / 2 - lb[1],
            ),
            wrapped,
            font=label_font,
            fill="#3B4140",
            spacing=7,
            align="center",
        )
    footer = spec.get("footer", "")
    if footer:
        footer_font = _font(29)
        fb = draw.textbbox((0, 0), footer, font=footer_font)
        draw.text(
            ((width - (fb[2] - fb[0])) / 2, 505),
            footer,
            font=footer_font,
            fill="#59635E",
        )
    draw_fruit(draw, 0, 70, 88, 54)
    draw_fruit(draw, 1, width - 145, 92, 48)
    draw_fruit(draw, 2, width - 120, height - 110, 48)
    image.save(out, optimize=True)
    return out


def create_qr_card(root: Path, qr_path: str, spec: dict) -> Path:
    out = root / "assets" / "qr-follow-card-v5.png"
    width, height = 1500, 1050
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    draw.line((210, 65, 1290, 65), fill="#E4D9EE", width=4)
    box = (325, 115, 1175, 805)
    draw.rounded_rectangle(box, 130, fill="#F1EAF8")
    draw_fruit(draw, 3, 1190, 150, 68)
    draw_fruit(draw, 4, 245, 690, 62)
    draw_fruit(draw, 5, 1205, 700, 70)
    draw_fruit(draw, 1, 245, 165, 55)
    qr = Image.open(root / qr_path).convert("RGB")
    qr.thumbnail((500, 500))
    box_cx = (box[0] + box[2]) // 2
    box_cy = (box[1] + box[3]) // 2
    qr_x = box_cx - qr.width // 2
    qr_y = box_cy - qr.height // 2
    image.paste(qr, (qr_x, qr_y))
    account = spec.get("account", "better饼")
    author = spec.get("author", "fada")
    line = f"微信公众号｜{account}   作者｜{author}"
    line_font = _font(38, True)
    lb = draw.textbbox((0, 0), line, font=line_font)
    draw.text(
        ((width - (lb[2] - lb[0])) / 2, 855),
        line,
        font=line_font,
        fill="#7048A8",
    )
    subtitle = spec.get("subtitle", "城市规划｜土地资源管理｜城市研究")
    subtitle_font = _font(28)
    sb = draw.textbbox((0, 0), subtitle, font=subtitle_font)
    draw.text(
        ((width - (sb[2] - sb[0])) / 2, 930),
        subtitle,
        font=subtitle_font,
        fill="#777080",
    )
    image.save(out, optimize=True)
    return out


def keep_with_next(paragraph) -> None:
    paragraph._p.get_or_add_pPr().append(OxmlElement("w:keepNext"))


def add_markup(paragraph, text: str) -> None:
    for part in re.split(r"(\*\*.*?\*\*)", text):
        if not part:
            continue
        bold = part.startswith("**") and part.endswith("**")
        value = part[2:-2] if bold else part.replace("*", "")
        run = paragraph.add_run(value)
        set_font(run.font)
        if bold:
            run.bold = True
            color = ACCENTS[sum(ord(ch) for ch in value) % len(ACCENTS)]
            run.font.color.rgb = RGBColor.from_string(color)


def add_image(
    doc: Document,
    root: Path,
    image_path: str,
    caption: str = "",
    width: float = 5.95,
) -> None:
    path = root / image_path
    if not path.exists():
        raise FileNotFoundError(path)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    keep_with_next(p)
    # Importers are more reliable when the image is inline, well inside page
    # bounds, and scaled only by width. This preserves the source aspect ratio.
    safe_width = min(width, 5.95)
    p.add_run().add_picture(str(path), width=Inches(safe_width))
    if caption:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.space_after = Pt(9)
        run = cap.add_run(caption)
        set_font(run.font, WECHAT_CAPTION_PT, MUTED)


def build(root: Path) -> Path:
    cfg = json.loads((root / "build-config.json").read_text(encoding="utf-8"))
    article = (root / "article.md").read_text(encoding="utf-8").splitlines()
    doc = Document()
    if cfg.get("web_layout", False):
        set_web_layout(doc)

    section = doc.sections[0]
    section.top_margin = section.bottom_margin = Inches(0.65)
    section.left_margin = section.right_margin = Inches(1.0)

    normal = doc.styles["Normal"]
    set_font(normal.font, WECHAT_TEXT_PT, TEXT)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.5

    h1 = doc.styles["Heading 1"]
    set_font(h1.font, WECHAT_TEXT_PT, PURPLE)
    h1.font.bold = True
    h1.paragraph_format.space_before = Pt(16)
    h1.paragraph_format.space_after = Pt(8)
    h1.paragraph_format.keep_with_next = True

    list_style = doc.styles["List Bullet"]
    set_font(list_style.font, WECHAT_TEXT_PT, TEXT)
    list_style.paragraph_format.space_after = Pt(6)
    list_style.paragraph_format.line_spacing = 1.42

    images_after = cfg.get("images_after", {})
    first_title = True
    first_section = True
    heading_index = 0
    for raw in article:
        line = raw.strip()
        if not line:
            continue
        if line.startswith("# ") and first_title:
            first_title = False
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(6)
            run = p.add_run(line[2:])
            set_font(run.font, WECHAT_TITLE_PT, DEEP)
            run.bold = True
            brand = cfg.get("brand_line")
            if brand:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(10)
                run = p.add_run(brand)
                set_font(run.font, WECHAT_TEXT_PT, PURPLE)
            if cfg.get("intro_card"):
                intro_path = create_intro_card(root, cfg["intro_card"])
                add_image(doc, root, str(intro_path.relative_to(root)), "", 5.95)
            continue
        if line.startswith("## "):
            heading = line[3:]
            if first_section and cfg.get("first_page_image"):
                add_image(
                    doc,
                    root,
                    cfg["first_page_image"],
                    cfg.get("first_page_caption", ""),
                    float(cfg.get("first_page_width", 5.95)),
                )
            first_section = False
            add_heading_banner(doc, root, heading, heading_index)
            heading_index += 1
            if heading == cfg.get("lead_image_heading") and cfg.get("lead_image"):
                add_image(
                    doc,
                    root,
                    cfg["lead_image"],
                    "作者采用 AI 绘制",
                )
            for item in images_after.get(heading, []):
                add_image(
                    doc,
                    root,
                    item["path"],
                    item.get("caption", ""),
                    float(item.get("width", 5.95)),
                )
            continue
        if line.startswith("- "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Inches(0.18)
            p.paragraph_format.first_line_indent = Inches(-0.18)
            bullet = p.add_run("• ")
            set_font(bullet.font, WECHAT_TEXT_PT, TEXT)
            add_markup(p, line[2:])
            for run in p.runs:
                set_font(run.font, WECHAT_TEXT_PT)
            continue
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_markup(p, line)
        for run in p.runs:
            set_font(run.font, WECHAT_TEXT_PT)

    if cfg.get("qr_image") and cfg.get("qr_card"):
        qr_card = create_qr_card(root, cfg["qr_image"], cfg["qr_card"])
        add_image(doc, root, str(qr_card.relative_to(root)), "", 5.75)
    elif cfg.get("qr_image"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(18)
        run = p.add_run(cfg.get("qr_caption", "欢迎关注"))
        set_font(run.font, WECHAT_TEXT_PT, PURPLE)
        run.bold = True
        add_image(doc, root, cfg["qr_image"], "", 1.55)

    for style in doc.styles:
        if hasattr(style, "font"):
            set_font(style.font, WECHAT_TEXT_PT)
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if run.font.size is None:
                set_font(run.font, WECHAT_TEXT_PT)
            else:
                set_font(run.font)

    props = doc.core_properties
    props.title = cfg.get("title", "")
    props.author = cfg.get("author", "fada")
    props.subject = "WeChat paste-ready academic paper sharing post"

    out = root / cfg.get("output_name", "article-wechat-paste.docx")
    doc.save(out)
    return out


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(
            "Usage: python build_wechat_paste_docx.py <article-output-directory>"
        )
    print(build(Path(sys.argv[1]).resolve()))

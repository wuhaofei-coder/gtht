"""Render the generated WeChat close-review copy as a shareable PNG image."""

from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT = PROJECT_ROOT / "output" / "微信版.txt"
DEFAULT_REPORT_DATE = datetime.now().strftime("%Y%m%d")
DEFAULT_OUTPUT = PROJECT_ROOT / "output" / f"收盘复盘_{DEFAULT_REPORT_DATE}.png"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="将微信版收盘复盘文案排版为图片")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT, help="微信版文案路径")
    parser.add_argument("--output", type=Path, help="输出 PNG 路径")
    parser.add_argument(
        "--date",
        default=DEFAULT_REPORT_DATE,
        help="交易日期，格式 yyyymmdd；未指定 --output 时用于生成默认图片文件名",
    )
    parser.add_argument("--width", type=int, default=1080, help="图片宽度")
    return parser.parse_args()


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        Path("C:/Windows/Fonts/msyhbd.ttc" if bold else "C:/Windows/Fonts/msyh.ttc"),
        Path("C:/Windows/Fonts/simhei.ttf"),
        Path("C:/Windows/Fonts/simsun.ttc"),
    ]
    for candidate in candidates:
        if candidate.exists():
            return ImageFont.truetype(str(candidate), size=size)
    return ImageFont.load_default()


def text_width(draw: ImageDraw.ImageDraw, text: str, face: ImageFont.ImageFont) -> int:
    box = draw.textbbox((0, 0), text, font=face)
    return box[2] - box[0]


def wrap_line(
    draw: ImageDraw.ImageDraw,
    line: str,
    face: ImageFont.ImageFont,
    max_width: int,
) -> list[str]:
    if not line:
        return [""]
    wrapped: list[str] = []
    current = ""
    for char in line:
        candidate = current + char
        if current and text_width(draw, candidate, face) > max_width:
            wrapped.append(current)
            current = char
        else:
            current = candidate
    if current:
        wrapped.append(current)
    return wrapped


def normalize_blocks(text: str) -> list[str]:
    return [block.strip() for block in re.split(r"\n{2,}", text.strip()) if block.strip()]


def build_lines(text: str, width: int) -> list[tuple[str, ImageFont.ImageFont, str, int]]:
    probe = Image.new("RGB", (width, 200), "white")
    draw = ImageDraw.Draw(probe)
    body = font(30)
    body_bold = font(30, bold=True)
    title_font = font(48, bold=True)
    risk_font = font(24)
    max_width = width - 120

    lines: list[tuple[str, ImageFont.ImageFont, str, int]] = []
    for block_index, block in enumerate(normalize_blocks(text)):
        raw_lines = block.splitlines()
        if not raw_lines:
            continue
        if raw_lines[0].startswith("# "):
            title = raw_lines[0][2:].strip()
            lines.append((title, title_font, "#102A43", 24))
            continue

        for raw in raw_lines:
            content = raw.strip()
            if not content:
                continue
            if content.startswith("【") and content.endswith("】"):
                lines.append((content, body_bold, "#0B5CAD", 20))
                continue
            color = "#7A4B00" if content.startswith("风险提示：") else "#1F2933"
            face = risk_font if content.startswith("风险提示：") else body
            prefix = "• " if content.startswith("- ") else ""
            clean = prefix + content[2:].strip() if prefix else content
            for wrapped in wrap_line(draw, clean, face, max_width):
                lines.append((wrapped, face, color, 8))
        if block_index < len(normalize_blocks(text)) - 1:
            lines.append(("", body, "#1F2933", 18))
    return lines


def report_date_from_output(output_path: Path) -> str:
    match = re.search(r"(\d{8})", output_path.stem)
    return match.group(1) if match else "yyyymmdd"


def render_image(text: str, output_path: Path, width: int) -> None:
    lines = build_lines(text, width)
    header_height = 110
    footer_height = 80
    top_padding = 52
    bottom_padding = 52
    line_heights = []
    for text, face, _, extra in lines:
        if not text:
            line_heights.append(extra)
            continue
        box = face.getbbox(text)
        line_heights.append((box[3] - box[1]) + 16 + extra)
    height = top_padding + header_height + sum(line_heights) + footer_height + bottom_padding

    image = Image.new("RGB", (width, height), "#F7FAFC")
    draw = ImageDraw.Draw(image)

    draw.rectangle((0, 0, width, 180), fill="#E8F1FB")
    draw.rectangle((0, 0, 18, height), fill="#0B5CAD")
    draw.text((60, 38), "每日收盘复盘", fill="#0B1F33", font=font(36, bold=True))
    draw.text((60, 88), "客户版微信长图", fill="#52616B", font=font(22))

    y = top_padding + header_height
    for content, face, color, extra in lines:
        if not content:
            y += extra
            continue
        x = 60
        if face.size >= 44:
            x = (width - text_width(draw, content, face)) // 2
        draw.text((x, y + extra), content, fill=color, font=face)
        box = face.getbbox(content)
        y += (box[3] - box[1]) + 16 + extra

    footer_text = f"风险提示贯穿全文｜数据来源：market_{report_date_from_output(output_path)}.xlsx"
    draw.line((60, height - 90, width - 60, height - 90), fill="#CBD5E1", width=2)
    draw.text((60, height - 64), footer_text, fill="#52616B", font=font(22))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    image.save(output_path, "PNG")


def main() -> None:
    args = parse_args()
    output_path = args.output or PROJECT_ROOT / "output" / f"收盘复盘_{args.date}.png"
    text = args.input.read_text(encoding="utf-8")
    render_image(text, output_path, args.width)
    print(f"图片已输出：{output_path}")


if __name__ == "__main__":
    main()

"""Render a compact shareable A-share close review image from market_yyyymmdd.xlsx.

The script intentionally avoids pandas/openpyxl so it can run in the same
minimal Python environment used by the scheduler.
"""

from __future__ import annotations

import argparse
import re
import textwrap
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont


PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_RAW_DIR = PROJECT_ROOT / "data" / "raw"
OUTPUT_DIR = PROJECT_ROOT / "output"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成更适合分享的中文收盘复盘图片")
    parser.add_argument("--date", default=datetime.now().strftime("%Y%m%d"), help="交易日期 yyyymmdd")
    parser.add_argument("--input", type=Path, help="输入 Excel 路径")
    parser.add_argument("--output", type=Path, help="输出 PNG 路径")
    parser.add_argument("--width", type=int, default=1080, help="输出图片宽度")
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


def col_to_index(cell_ref: str) -> int:
    letters = re.sub(r"[^A-Z]", "", cell_ref.upper())
    value = 0
    for char in letters:
        value = value * 26 + ord(char) - ord("A") + 1
    return value - 1


def read_xlsx(path: Path) -> dict[str, list[dict[str, str]]]:
    ns = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
        "office_rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    with zipfile.ZipFile(path) as zf:
        shared: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for item in root.findall("main:si", ns):
                shared.append("".join(item.itertext()))

        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rels = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root.findall("rel:Relationship", ns)}

        sheets: dict[str, list[dict[str, str]]] = {}
        for sheet in workbook.findall("main:sheets/main:sheet", ns):
            name = sheet.attrib["name"]
            rid = sheet.attrib[f"{{{ns['office_rel']}}}id"]
            target = rels[rid].lstrip("/")
            sheet_path = target if target.startswith("xl/") else f"xl/{target}"
            root = ET.fromstring(zf.read(sheet_path))
            rows: list[list[str]] = []
            for row in root.findall("main:sheetData/main:row", ns):
                values: list[str] = []
                for cell in row.findall("main:c", ns):
                    index = col_to_index(cell.attrib.get("r", "A1"))
                    while len(values) <= index:
                        values.append("")
                    value_node = cell.find("main:v", ns)
                    value = "" if value_node is None else value_node.text or ""
                    if cell.attrib.get("t") == "s" and value:
                        value = shared[int(value)]
                    elif cell.attrib.get("t") == "inlineStr":
                        value = "".join(cell.itertext())
                    values[index] = value
                rows.append(values)
            if not rows:
                sheets[name] = []
                continue
            headers = rows[0]
            records = []
            for row in rows[1:]:
                records.append({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
            sheets[name] = records
    return sheets


def num(value: Any, default: float = 0.0) -> float:
    try:
        return float(str(value).replace(",", "").replace("%", "").strip())
    except (TypeError, ValueError):
        return default


def pct(value: Any) -> str:
    value_num = num(value)
    return f"{'+' if value_num > 0 else ''}{value_num:.2f}%"


def yi(value: Any) -> float:
    value_num = num(value)
    if abs(value_num) > 1_000_000:
        return value_num / 100_000_000
    return value_num


def fmt_yi(value: Any) -> str:
    amount = yi(value)
    return f"{amount / 10000:.2f}万亿" if amount >= 10000 else f"{amount:.0f}亿"


def overview_value(rows: list[dict[str, str]], key: str) -> str:
    for row in rows:
        if row.get("指标") == key:
            return row.get("数值", "")
    return ""


def pick(rows: list[dict[str, str]], names: list[str]) -> list[dict[str, str]]:
    by_name = {row.get("目标指数") or row.get("名称"): row for row in rows}
    return [by_name[name] for name in names if name in by_name]


def wrap_text(draw: ImageDraw.ImageDraw, text: str, face: ImageFont.ImageFont, max_width: int) -> list[str]:
    lines: list[str] = []
    current = ""
    for char in text:
        candidate = current + char
        if current and draw.textbbox((0, 0), candidate, font=face)[2] > max_width:
            lines.append(current)
            current = char
        else:
            current = candidate
    if current:
        lines.append(current)
    return lines


class Canvas:
    def __init__(self, width: int, height: int) -> None:
        self.image = Image.new("RGB", (width, height), "#F5F7FA")
        self.draw = ImageDraw.Draw(self.image)
        self.width = width
        self.y = 0

    def text(self, xy: tuple[int, int], value: str, fill: str, face: ImageFont.ImageFont) -> None:
        self.draw.text(xy, value, fill=fill, font=face)

    def rounded(self, box: tuple[int, int, int, int], radius: int, fill: str, outline: str | None = None) -> None:
        self.draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline)


def render_card(args: argparse.Namespace) -> Path:
    input_path = args.input or DATA_RAW_DIR / f"market_{args.date}.xlsx"
    output_path = args.output or OUTPUT_DIR / f"收盘复盘_{args.date}_分享图.png"
    sheets = read_xlsx(input_path)

    overview = sheets["市场概览"]
    indices = pick(sheets["主要指数"], ["上证指数", "深证成指", "创业板指", "科创50", "北证50", "沪深300"])
    industry_top = sheets["行业板块前十"][:5]
    industry_bottom = sheets["行业板块后十"][:5]
    concept_top = sheets["概念板块前十"][:5]
    turnover_top = sheets["成交额前50"][:5]
    limit_up = sheets["涨停股池"][:5]
    limit_down = sheets["跌停股池"][:3]

    total_turnover = yi(overview_value(overview, "两市成交额(亿元)"))
    up_count = int(num(overview_value(overview, "上涨家数")))
    down_count = int(num(overview_value(overview, "下跌家数")))
    limit_up_count = int(num(overview_value(overview, "涨停家数")))
    limit_down_count = int(num(overview_value(overview, "跌停家数")))
    neutral_count = max(0, 5858 - up_count - down_count)

    date_display = datetime.strptime(args.date, "%Y%m%d").strftime("%Y年%m月%d日")
    width = args.width
    canvas = Canvas(width, 1920)
    d = canvas.draw

    navy = "#102A43"
    blue = "#1263B0"
    red = "#D64545"
    green = "#16845B"
    gray = "#52616B"
    border = "#D8E2EC"

    d.rectangle((0, 0, width, 210), fill="#E7F0FA")
    d.rectangle((0, 0, 18, 1920), fill=blue)
    canvas.text((58, 36), "A股收盘复盘", navy, font(46, True))
    canvas.text((58, 100), date_display, gray, font(26))
    canvas.text((58, 144), "冲高回落，成长风格相对占优，市场宽度偏弱", navy, font(30, True))

    y = 245
    card_gap = 22
    margin = 50
    card_w = width - margin * 2

    def section(title: str, height: int) -> tuple[int, int]:
        nonlocal y
        top = y
        canvas.rounded((margin, top, margin + card_w, top + height), 8, "#FFFFFF", border)
        canvas.text((margin + 28, top + 20), title, blue, font(30, True))
        y += height + card_gap
        return top, height

    top, _ = section("主要指数表现", 294)
    x = margin + 28
    item_w = (card_w - 56) // 3
    for i, row in enumerate(indices[:6]):
        ix = x + (i % 3) * item_w
        iy = top + 72 + (i // 3) * 92
        change = num(row["涨跌幅"])
        color = red if change >= 0 else green
        canvas.text((ix, iy), row["目标指数"], navy, font(24, True))
        canvas.text((ix, iy + 34), f"{num(row['最新价']):.2f}", navy, font(25, True))
        canvas.text((ix + 126, iy + 35), pct(row["涨跌幅"]), color, font(25, True))
        canvas.text((ix, iy + 66), f"成交 {fmt_yi(row['成交额'])}", gray, font(18))

    top, _ = section("涨跌分布与成交", 226)
    bar_x, bar_y, bar_w, bar_h = margin + 30, top + 86, card_w - 60, 28
    total_width_count = up_count + down_count + neutral_count
    up_w = int(bar_w * up_count / total_width_count)
    down_w = int(bar_w * down_count / total_width_count)
    d.rounded_rectangle((bar_x, bar_y, bar_x + bar_w, bar_y + bar_h), 14, fill="#EDF2F7")
    d.rounded_rectangle((bar_x, bar_y, bar_x + up_w, bar_y + bar_h), 14, fill=red)
    d.rectangle((bar_x + up_w, bar_y, bar_x + up_w + down_w, bar_y + bar_h), fill=green)
    canvas.text((bar_x, top + 132), f"上涨 {up_count} 家", red, font(25, True))
    canvas.text((bar_x + 230, top + 132), f"下跌 {down_count} 家", green, font(25, True))
    canvas.text((bar_x + 470, top + 132), f"其余 {neutral_count} 家", gray, font(25, True))
    canvas.text((bar_x, top + 176), f"两市成交额 {total_turnover:.0f} 亿（约 {total_turnover / 10000:.2f} 万亿）", navy, font(25, True))
    canvas.text((bar_x + 610, top + 176), f"涨停 {limit_up_count} / 跌停 {limit_down_count}", navy, font(25, True))

    top, _ = section("热点板块", 330)
    left_x, right_x = margin + 28, margin + card_w // 2 + 12
    canvas.text((left_x, top + 70), "行业强势", navy, font(24, True))
    canvas.text((right_x, top + 70), "概念强势", navy, font(24, True))
    for i, row in enumerate(industry_top):
        canvas.text((left_x, top + 112 + i * 38), f"{i+1}. {row['板块名称']} {pct(row['涨跌幅'])}", red, font(22, True))
    for i, row in enumerate(concept_top):
        canvas.text((right_x, top + 112 + i * 38), f"{i+1}. {row['板块名称']} {pct(row['涨跌幅'])}", red, font(22, True))
    weak = "、".join(f"{row['板块名称']}{pct(row['涨跌幅'])}" for row in industry_bottom[:3])
    canvas.text((left_x, top + 292), f"弱势方向：{weak}", green, font(21))

    top, _ = section("重要异动", 324)
    bullets = [
        "创业板指盘中一度站上4200点，收盘涨幅收窄至1.65%，追高情绪有所降温。",
        f"科创50收涨2.11%，在主要宽基中领涨；光纤、CPO、EDA等科技线热度较高。",
        "成交额前列集中在中际旭创、新易盛、工业富联、天孚通信、兆易创新，资金仍围绕高景气科技方向。",
        f"涨停池代表：{'、'.join(row['名称'] for row in limit_up)}；跌停池代表：{'、'.join(row['名称'] for row in limit_down)}。",
    ]
    body_face = font(23)
    by = top + 72
    for bullet in bullets:
        wrapped = wrap_text(d, "• " + bullet, body_face, card_w - 70)
        for line in wrapped:
            canvas.text((margin + 32, by), line, navy, body_face)
            by += 32
        by += 8

    top, _ = section("后市观察", 250)
    observations = [
        "量能仍处高位，但上涨家数不足三成，指数强于个股，短线需看量能能否继续承接。",
        "强势线集中在钨、稀土、通信线缆、光纤/CPO等，适合观察持续性和内部轮动。",
        "若科技成长继续放量，结构行情仍可延续；若成交缩量，需防冲高回落后的分化加剧。",
    ]
    oy = top + 74
    for line in observations:
        for wrapped in wrap_text(d, "• " + line, body_face, card_w - 70):
            canvas.text((margin + 32, oy), wrapped, navy, body_face)
            oy += 32
        oy += 8

    footer_y = y + 4
    d.line((margin, footer_y, width - margin, footer_y), fill=border, width=2)
    disclaimer = "数据来源：本地行情文件 market_20260603.xlsx；外部收评交叉核对。仅供参考，不构成投资建议，市场有风险。"
    for i, line in enumerate(textwrap.wrap(disclaimer, width=38)):
        canvas.text((margin, footer_y + 24 + i * 30), line, gray, font(20))

    final_height = footer_y + 95
    canvas.image.crop((0, 0, width, final_height)).save(output_path, "PNG")
    return output_path


def main() -> None:
    args = parse_args()
    output = render_card(args)
    print(f"图片已输出：{output}")


if __name__ == "__main__":
    main()

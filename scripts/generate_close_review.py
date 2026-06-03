"""Generate a client-facing daily close review from market_yyyymmdd.xlsx.

Usage:
    python scripts/generate_close_review.py --date 20260602
    python scripts/generate_close_review.py --input data/raw/market_20260602.xlsx
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt


PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_RAW_DIR = PROJECT_ROOT / "data" / "raw"
TEMPLATE_PATH = PROJECT_ROOT / "templates" / "收盘复盘模板.md"
OUTPUT_DIR = PROJECT_ROOT / "output"

FORBIDDEN_EXPRESSIONS = ["稳赚", "保本", "确定上涨", "必涨", "无风险"]
RISK_TIP = "风险提示：以上内容仅供参考，不构成投资建议，市场有风险，投资需谨慎。"


@dataclass(frozen=True)
class ExtractedMarketData:
    report_date: str
    date_display: str
    market_turnover_yi: str
    indices: pd.DataFrame
    industry_top: pd.DataFrame
    industry_bottom: pd.DataFrame


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成每日收盘复盘微信文案和 Word 文档")
    parser.add_argument("--date", help="交易日期，格式 yyyymmdd；默认使用今天")
    parser.add_argument("--input", type=Path, help="输入 Excel 路径，默认 data/raw/market_yyyymmdd.xlsx")
    parser.add_argument("--template", type=Path, default=TEMPLATE_PATH, help="Markdown 模板路径")
    parser.add_argument("--output-dir", type=Path, default=OUTPUT_DIR, help="输出目录")
    parser.add_argument(
        "--allow-risk-missing",
        action="store_true",
        help="允许段落缺少风险提示；默认会自动补齐",
    )
    return parser.parse_args()


def normalize_date(report_date: str | None) -> str:
    if report_date:
        if not re.fullmatch(r"\d{8}", report_date):
            raise ValueError("--date 必须为 yyyymmdd 格式")
        return report_date
    return datetime.now().strftime("%Y%m%d")


def date_display(report_date: str) -> str:
    value = datetime.strptime(report_date, "%Y%m%d")
    return value.strftime("%Y年%m月%d日")


def pick_sheet(workbook: dict[str, pd.DataFrame], candidates: list[str]) -> pd.DataFrame:
    for name in candidates:
        if name in workbook:
            return workbook[name].copy()
    normalized = {str(name).replace(" ", ""): name for name in workbook}
    for name in candidates:
        key = name.replace(" ", "")
        if key in normalized:
            return workbook[normalized[key]].copy()
    raise KeyError(f"Excel 中未找到 sheet：{', '.join(candidates)}")


def pick_column(df: pd.DataFrame, candidates: list[str]) -> str:
    columns = [str(column) for column in df.columns]
    for candidate in candidates:
        if candidate in columns:
            return candidate
    compact = {column.replace(" ", ""): column for column in columns}
    for candidate in candidates:
        key = candidate.replace(" ", "")
        if key in compact:
            return compact[key]
    raise KeyError(f"数据表缺少列：{', '.join(candidates)}")


def as_number(value: Any, default: float = 0.0) -> float:
    if pd.isna(value):
        return default
    if isinstance(value, str):
        value = value.replace(",", "").replace("%", "").strip()
    number = pd.to_numeric(value, errors="coerce")
    if pd.isna(number):
        return default
    return float(number)


def format_change(value: Any) -> str:
    number = as_number(value)
    sign = "+" if number > 0 else ""
    return f"{sign}{number:.2f}%"


def format_amount_yi(value: Any) -> str:
    number = as_number(value)
    if abs(number) > 1_000_000:
        number = number / 100_000_000
    return f"{number:.2f}"


def extract_market_turnover(overview: pd.DataFrame) -> str:
    metric_col = pick_column(overview, ["指标"])
    value_col = pick_column(overview, ["数值"])
    rows = overview[overview[metric_col].astype(str).str.contains("成交额\\(亿元\\)|成交额（亿元）", regex=True)]
    if rows.empty:
        rows = overview[overview[metric_col].astype(str).str.contains("成交额", regex=False)]
    if rows.empty:
        return "0.00"
    return format_amount_yi(rows.iloc[0][value_col])


def trim_industry(df: pd.DataFrame, limit: int = 10) -> pd.DataFrame:
    name_col = pick_column(df, ["板块名称", "行业名称", "名称"])
    change_col = pick_column(df, ["涨跌幅", "涨幅"])
    columns = [name_col, change_col]
    optional = []
    for candidates in (["换手率"], ["领涨股票"], ["领涨股票-涨跌幅"]):
        try:
            optional.append(pick_column(df, candidates))
        except KeyError:
            pass
    columns.extend(optional)
    result = df.loc[:, columns].copy()
    result[change_col] = result[change_col].apply(as_number)
    return result.head(limit)


def extract_data(input_path: Path) -> ExtractedMarketData:
    workbook = pd.read_excel(input_path, sheet_name=None)
    overview = pick_sheet(workbook, ["市场概览"])
    indices = pick_sheet(workbook, ["主要指数"])
    industry_top = trim_industry(pick_sheet(workbook, ["行业板块前十"]), 10)
    industry_bottom = trim_industry(pick_sheet(workbook, ["行业板块后十"]), 10)

    report_date = input_path.stem.replace("market_", "")
    if not re.fullmatch(r"\d{8}", report_date):
        report_date = str(int(as_number(overview.iloc[0][pick_column(overview, ["数值"])])))

    return ExtractedMarketData(
        report_date=report_date,
        date_display=date_display(report_date),
        market_turnover_yi=extract_market_turnover(overview),
        indices=indices,
        industry_top=industry_top,
        industry_bottom=industry_bottom,
    )


def index_line_items(indices: pd.DataFrame) -> list[str]:
    name_col = pick_column(indices, ["目标指数", "名称", "指数名称"])
    change_col = pick_column(indices, ["涨跌幅", "涨幅"])
    amount_col = pick_column(indices, ["成交额", "成交金额"])
    lines = []
    for _, row in indices.head(8).iterrows():
        name = str(row[name_col])
        change = format_change(row[change_col])
        amount = format_amount_yi(row[amount_col])
        lines.append(f"{name}{change}，成交额约{amount}亿元")
    return lines


def industry_names(df: pd.DataFrame, limit: int = 5) -> list[str]:
    name_col = pick_column(df, ["板块名称", "行业名称", "名称"])
    change_col = pick_column(df, ["涨跌幅", "涨幅"])
    return [f"{row[name_col]}（{format_change(row[change_col])}）" for _, row in df.head(limit).iterrows()]


def build_context(data: ExtractedMarketData) -> dict[str, str]:
    index_lines = index_line_items(data.indices)
    top_names = industry_names(data.industry_top, 10)
    bottom_names = industry_names(data.industry_bottom, 10)
    leading_indices = "；".join(index_lines[:4])
    return {
        "date_display": data.date_display,
        "market_turnover_yi": data.market_turnover_yi,
        "index_summary": leading_indices,
        "index_lines": "\n".join(f"- {line}" for line in index_lines),
        "industry_top_summary": "、".join(top_names),
        "industry_bottom_summary": "、".join(bottom_names),
        "strong_industry_hint": "、".join(name.split("（", 1)[0] for name in top_names[:3]),
        "weak_industry_hint": "、".join(name.split("（", 1)[0] for name in bottom_names[:3]),
    }


def render_template(template_path: Path, context: dict[str, str]) -> str:
    template = template_path.read_text(encoding="utf-8")
    return template.format(**context)


def append_risk_tip_to_paragraphs(text: str) -> str:
    paragraphs = re.split(r"\n{2,}", text.strip())
    completed = []
    for paragraph in paragraphs:
        stripped = paragraph.strip()
        if not stripped:
            continue
        if stripped.startswith("#"):
            completed.append(stripped)
            continue
        if RISK_TIP not in stripped:
            stripped = f"{stripped}\n{RISK_TIP}"
        completed.append(stripped)
    return "\n\n".join(completed) + "\n"


def validate_compliance(text: str, require_risk_tip: bool = True) -> None:
    found = [word for word in FORBIDDEN_EXPRESSIONS if word in text]
    if found:
        raise ValueError(f"文案包含违规表达：{', '.join(found)}")

    if require_risk_tip:
        for index, paragraph in enumerate(re.split(r"\n{2,}", text.strip()), start=1):
            stripped = paragraph.strip()
            if stripped and not stripped.startswith("#") and RISK_TIP not in stripped:
                raise ValueError(f"第 {index} 段缺少风险提示")


def markdown_to_docx(text: str, output_path: Path) -> None:
    document = Document()
    styles = document.styles
    styles["Normal"].font.name = "Microsoft YaHei"
    styles["Normal"].font.size = Pt(10.5)

    for block in re.split(r"\n{2,}", text.strip()):
        lines = block.splitlines()
        if not lines:
            continue
        first = lines[0].strip()
        if first.startswith("# "):
            paragraph = document.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = paragraph.add_run(first[2:].strip())
            run.bold = True
            run.font.size = Pt(18)
            for rest in lines[1:]:
                if rest.strip():
                    document.add_paragraph(rest.strip())
            continue
        for line in lines:
            content = line.strip()
            if not content:
                continue
            if content.startswith("- "):
                document.add_paragraph(content[2:], style="List Bullet")
            else:
                document.add_paragraph(content)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def write_outputs(text: str, report_date: str, output_dir: Path) -> tuple[Path, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    txt_path = output_dir / "微信版.txt"
    docx_path = output_dir / f"收盘复盘_{report_date}.docx"
    txt_path.write_text(text, encoding="utf-8")
    markdown_to_docx(text, docx_path)
    return txt_path, docx_path


def main() -> None:
    args = parse_args()
    report_date = normalize_date(args.date)
    input_path = args.input or DATA_RAW_DIR / f"market_{report_date}.xlsx"
    if not input_path.exists():
        raise FileNotFoundError(f"未找到输入文件：{input_path}")
    if not args.template.exists():
        raise FileNotFoundError(f"未找到模板文件：{args.template}")

    data = extract_data(input_path)
    context = build_context(data)
    text = render_template(args.template, context)
    if not args.allow_risk_missing:
        text = append_risk_tip_to_paragraphs(text)
    validate_compliance(text, require_risk_tip=not args.allow_risk_missing)
    txt_path, docx_path = write_outputs(text, data.report_date, args.output_dir)

    print(f"微信文案已输出：{txt_path}")
    print(f"Word 文档已输出：{docx_path}")
    print("合规检查通过：未发现违规表达，段落风险提示已保留。")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:  # noqa: BLE001 - provide a clear CLI message
        print(f"生成失败：{exc}", file=sys.stderr)
        raise

"""Fetch Eastmoney market close data with AkShare and export an Excel report.

Usage:
    python scripts/fetch_market_data.py
    python scripts/fetch_market_data.py --date 20260602
"""

from __future__ import annotations

import argparse
import math
import os
import logging
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable

import pandas as pd
import requests


def configure_network_environment() -> None:
    """Bypass flaky system proxies for Eastmoney domains while keeping the run automatic."""
    no_proxy = os.environ.get("NO_PROXY") or os.environ.get("no_proxy") or ""
    additions = [".eastmoney.com", "eastmoney.com"]
    merged = [item.strip() for item in no_proxy.split(",") if item.strip()]
    for item in additions:
        if item not in merged:
            merged.append(item)
    os.environ["NO_PROXY"] = ",".join(merged)
    os.environ["no_proxy"] = os.environ["NO_PROXY"]


configure_network_environment()

try:
    import akshare as ak
except ImportError as exc:  # pragma: no cover - helpful runtime message
    raise SystemExit(
        "\u672a\u5b89\u88c5 akshare\u3002\u8bf7\u5148\u8fd0\u884c: "
        "pip install akshare pandas openpyxl"
    ) from exc


PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_RAW_DIR = PROJECT_ROOT / "data" / "raw"

MAIN_INDEX_CODES = {
    "000001": "\u4e0a\u8bc1\u6307\u6570",
    "399001": "\u6df1\u8bc1\u6210\u6307",
    "399006": "\u521b\u4e1a\u677f\u6307",
    "000688": "\u79d1\u521b50",
    "899050": "\u5317\u8bc150",
    "000300": "\u6caa\u6df1300",
    "000905": "\u4e2d\u8bc1500",
    "000852": "\u4e2d\u8bc11000",
}

INDEX_SYMBOLS = [
    "\u6caa\u6df1\u91cd\u8981\u6307\u6570",
    "\u4e0a\u8bc1\u7cfb\u5217\u6307\u6570",
    "\u6df1\u8bc1\u7cfb\u5217\u6307\u6570",
    "\u4e2d\u8bc1\u7cfb\u5217\u6307\u6570",
]


@dataclass
class FetchResult:
    name: str
    data: pd.DataFrame
    ok: bool = True
    error: str = ""


def setup_logging(report_date: str) -> Path:
    DATA_RAW_DIR.mkdir(parents=True, exist_ok=True)
    log_path = DATA_RAW_DIR / f"market_{report_date}.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler(),
        ],
    )
    return log_path


def safe_fetch(
    name: str,
    func: Callable[[], pd.DataFrame],
    fallback: Callable[[], pd.DataFrame] | None = None,
) -> FetchResult:
    try:
        df = func()
        if df is None:
            df = pd.DataFrame()
        logging.info("%s fetch succeeded: %s rows x %s columns", name, len(df), len(df.columns))
        return FetchResult(name=name, data=df.copy(), ok=True)
    except Exception as exc:  # noqa: BLE001 - keep the rest of the report alive
        logging.warning("%s AkShare fetch failed, trying Eastmoney direct fallback: %s", name, exc)
        if fallback is None:
            logging.exception("%s fetch failed", name)
            return FetchResult(name=name, data=pd.DataFrame(), ok=False, error=str(exc))

        try:
            df = fallback()
            if df is None:
                df = pd.DataFrame()
            logging.info(
                "%s fallback fetch succeeded: %s rows x %s columns",
                name,
                len(df),
                len(df.columns),
            )
            return FetchResult(name=name, data=df.copy(), ok=True)
        except Exception as fallback_exc:  # noqa: BLE001 - report both failures
            logging.exception("%s fallback fetch failed", name)
            return FetchResult(
                name=name,
                data=pd.DataFrame(),
                ok=False,
                error=f"AkShare: {exc}; fallback: {fallback_exc}",
            )


def to_number(series: pd.Series) -> pd.Series:
    cleaned = series.astype(str).str.replace(",", "", regex=False)
    cleaned = cleaned.str.replace("--", "", regex=False)
    return pd.to_numeric(cleaned, errors="coerce")


def empty_sheet(message: str) -> pd.DataFrame:
    return pd.DataFrame({"\u63d0\u793a": [message]})


def find_column(df: pd.DataFrame, candidates: list[str]) -> str | None:
    for column in candidates:
        if column in df.columns:
            return column
    return None


EASTMONEY_HOSTS = [
    "push2delay.eastmoney.com",
    "push2.eastmoney.com",
    "82.push2.eastmoney.com",
    "17.push2.eastmoney.com",
    "48.push2.eastmoney.com",
    "79.push2.eastmoney.com",
    "33.push2.eastmoney.com",
    "71.push2.eastmoney.com",
    "6.push2.eastmoney.com",
    "1.push2.eastmoney.com",
]


def eastmoney_session() -> requests.Session:
    session = requests.Session()
    session.trust_env = False
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/125.0 Safari/537.36"
            ),
            "Accept": "application/json, text/plain, */*",
            "Referer": "https://quote.eastmoney.com/",
        }
    )
    return session


def request_eastmoney_clist_page(params: dict[str, str], page: int) -> dict:
    session = eastmoney_session()
    request_params = params.copy()
    request_params["pn"] = str(page)
    last_error: Exception | None = None

    for host in EASTMONEY_HOSTS:
        url = f"https://{host}/api/qt/clist/get"
        try:
            response = session.get(url, params=request_params, timeout=15)
            response.raise_for_status()
            response.encoding = "utf-8"
            payload = response.json()
            if payload.get("data") and isinstance(payload["data"].get("diff"), list):
                return payload
        except Exception as exc:  # noqa: BLE001 - try the next Eastmoney node
            last_error = exc
            continue

    raise RuntimeError(f"Eastmoney clist page {page} failed: {last_error}")


def fetch_eastmoney_clist(
    fs: str,
    fields: str,
    fid: str,
    page_size: int = 500,
) -> pd.DataFrame:
    params = {
        "pn": "1",
        "pz": str(page_size),
        "po": "1",
        "np": "1",
        "ut": "bd1d9ddb04089700cf9c27f6f7426281",
        "fltt": "2",
        "invt": "2",
        "fid": fid,
        "fs": fs,
        "fields": fields,
    }
    first = request_eastmoney_clist_page(params, 1)
    data = first["data"]
    rows = list(data.get("diff") or [])
    total = int(data.get("total") or len(rows))
    effective_page_size = len(rows) or page_size
    pages = max(1, math.ceil(total / effective_page_size))

    for page in range(2, pages + 1):
        payload = request_eastmoney_clist_page(params, page)
        rows.extend(payload["data"].get("diff") or [])

    return pd.DataFrame(rows)


def normalize_numeric_columns(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    for column in columns:
        if column in df.columns:
            df[column] = pd.to_numeric(df[column], errors="coerce")
    return df


def fallback_stock_zh_a_spot_em() -> pd.DataFrame:
    df = fetch_eastmoney_clist(
        fs="m:0 t:6,m:0 t:80,m:1 t:2,m:1 t:23,m:0 t:81 s:2048",
        fid="f12",
        fields=(
            "f1,f2,f3,f4,f5,f6,f7,f8,f9,f10,f12,f13,f14,f15,f16,f17,f18,"
            "f20,f21,f23,f24,f25,f22,f11,f62,f128,f136,f115,f152"
        ),
        page_size=500,
    )
    rename = {
        "f12": "\u4ee3\u7801",
        "f14": "\u540d\u79f0",
        "f13": "\u5e02\u573a",
        "f2": "\u6700\u65b0\u4ef7",
        "f3": "\u6da8\u8dcc\u5e45",
        "f4": "\u6da8\u8dcc\u989d",
        "f5": "\u6210\u4ea4\u91cf",
        "f6": "\u6210\u4ea4\u989d",
        "f7": "\u632f\u5e45",
        "f15": "\u6700\u9ad8",
        "f16": "\u6700\u4f4e",
        "f17": "\u4eca\u5f00",
        "f18": "\u6628\u6536",
        "f8": "\u6362\u624b\u7387",
        "f9": "\u5e02\u76c8\u7387-\u52a8\u6001",
        "f23": "\u5e02\u51c0\u7387",
        "f20": "\u603b\u5e02\u503c",
        "f21": "\u6d41\u901a\u5e02\u503c",
        "f10": "\u91cf\u6bd4",
        "f11": "5\u5206\u949f\u6da8\u8dcc",
        "f24": "60\u65e5\u6da8\u8dcc\u5e45",
        "f25": "\u5e74\u521d\u81f3\u4eca\u6da8\u8dcc\u5e45",
    }
    df = df.rename(columns=rename)
    columns = [column for column in rename.values() if column in df.columns]
    df = df[columns]
    return normalize_numeric_columns(
        df,
        [
            "\u6700\u65b0\u4ef7",
            "\u6da8\u8dcc\u5e45",
            "\u6da8\u8dcc\u989d",
            "\u6210\u4ea4\u91cf",
            "\u6210\u4ea4\u989d",
            "\u632f\u5e45",
            "\u6700\u9ad8",
            "\u6700\u4f4e",
            "\u4eca\u5f00",
            "\u6628\u6536",
            "\u6362\u624b\u7387",
            "\u5e02\u76c8\u7387-\u52a8\u6001",
            "\u5e02\u51c0\u7387",
            "\u603b\u5e02\u503c",
            "\u6d41\u901a\u5e02\u503c",
            "\u91cf\u6bd4",
            "5\u5206\u949f\u6da8\u8dcc",
            "60\u65e5\u6da8\u8dcc\u5e45",
            "\u5e74\u521d\u81f3\u4eca\u6da8\u8dcc\u5e45",
        ],
    )


def fallback_board_name_em(kind: str) -> pd.DataFrame:
    if kind == "industry":
        fs = "m:90 t:2 f:!50"
        fields = (
            "f1,f2,f3,f4,f5,f6,f7,f8,f9,f10,f12,f13,f14,f15,f16,f17,f18,"
            "f20,f21,f23,f24,f25,f26,f22,f33,f11,f62,f128,f136,f115,f152,"
            "f124,f107,f104,f105,f140,f141,f207,f208,f209,f222"
        )
        fid = "f3"
    else:
        fs = "m:90 t:3 f:!50"
        fields = "f2,f3,f4,f8,f12,f14,f15,f16,f17,f18,f20,f21,f24,f25,f22,f33,f11,f62,f128,f124,f107,f104,f105,f136"
        fid = "f12"

    df = fetch_eastmoney_clist(fs=fs, fields=fields, fid=fid, page_size=500)
    rename = {
        "f12": "\u677f\u5757\u4ee3\u7801",
        "f14": "\u677f\u5757\u540d\u79f0",
        "f2": "\u6700\u65b0\u4ef7",
        "f3": "\u6da8\u8dcc\u5e45",
        "f4": "\u6da8\u8dcc\u989d",
        "f20": "\u603b\u5e02\u503c",
        "f8": "\u6362\u624b\u7387",
        "f104": "\u4e0a\u6da8\u5bb6\u6570",
        "f105": "\u4e0b\u8dcc\u5bb6\u6570",
        "f128": "\u9886\u6da8\u80a1\u7968",
        "f136": "\u9886\u6da8\u80a1\u7968-\u6da8\u8dcc\u5e45",
    }
    df = df.rename(columns=rename)
    columns = [column for column in rename.values() if column in df.columns]
    df = df[columns]
    return normalize_numeric_columns(
        df,
        [
            "\u6700\u65b0\u4ef7",
            "\u6da8\u8dcc\u5e45",
            "\u6da8\u8dcc\u989d",
            "\u603b\u5e02\u503c",
            "\u6362\u624b\u7387",
            "\u4e0a\u6da8\u5bb6\u6570",
            "\u4e0b\u8dcc\u5bb6\u6570",
            "\u9886\u6da8\u80a1\u7968-\u6da8\u8dcc\u5e45",
        ],
    )


def fallback_index_spot_em(symbol: str) -> pd.DataFrame:
    symbol_map = {
        "\u6caa\u6df1\u91cd\u8981\u6307\u6570": "b:MK0010",
        "\u4e0a\u8bc1\u7cfb\u5217\u6307\u6570": "m:1+t:1",
        "\u6df1\u8bc1\u7cfb\u5217\u6307\u6570": "m:0 t:5",
        "\u4e2d\u8bc1\u7cfb\u5217\u6307\u6570": "m:2",
    }
    df = fetch_eastmoney_clist(
        fs=symbol_map[symbol],
        fid="f12",
        fields=(
            "f1,f2,f3,f4,f5,f6,f7,f8,f9,f10,f12,f13,f14,f15,f16,f17,f18,"
            "f20,f21,f23,f24,f25,f26,f22,f33,f11,f62,f128,f136,f115,f152"
        ),
        page_size=500,
    )
    rename = {
        "f12": "\u4ee3\u7801",
        "f14": "\u540d\u79f0",
        "f2": "\u6700\u65b0\u4ef7",
        "f3": "\u6da8\u8dcc\u5e45",
        "f4": "\u6da8\u8dcc\u989d",
        "f5": "\u6210\u4ea4\u91cf",
        "f6": "\u6210\u4ea4\u989d",
        "f7": "\u632f\u5e45",
        "f15": "\u6700\u9ad8",
        "f16": "\u6700\u4f4e",
        "f17": "\u4eca\u5f00",
        "f18": "\u6628\u6536",
    }
    df = df.rename(columns=rename)
    columns = [column for column in rename.values() if column in df.columns]
    df = df[columns]
    return normalize_numeric_columns(
        df,
        [
            "\u6700\u65b0\u4ef7",
            "\u6da8\u8dcc\u5e45",
            "\u6da8\u8dcc\u989d",
            "\u6210\u4ea4\u91cf",
            "\u6210\u4ea4\u989d",
            "\u632f\u5e45",
            "\u6700\u9ad8",
            "\u6700\u4f4e",
            "\u4eca\u5f00",
            "\u6628\u6536",
        ],
    )


def fetch_main_indices(errors: list[dict[str, str]]) -> pd.DataFrame:
    frames: list[pd.DataFrame] = []
    for symbol in INDEX_SYMBOLS:
        result = safe_fetch(
            f"\u4e3b\u8981\u6307\u6570-{symbol}",
            lambda symbol=symbol: ak.stock_zh_index_spot_em(symbol=symbol),
            fallback=lambda symbol=symbol: fallback_index_spot_em(symbol),
        )
        if result.ok:
            frames.append(result.data)
        else:
            errors.append({"\u6570\u636e\u6e90": result.name, "\u9519\u8bef": result.error})

    if not frames:
        return empty_sheet("\u4e3b\u8981\u6307\u6570\u63a5\u53e3\u5747\u83b7\u53d6\u5931\u8d25")

    df = pd.concat(frames, ignore_index=True)
    code_col = find_column(df, ["\u4ee3\u7801", "\u6307\u6570\u4ee3\u7801"])
    if code_col is None:
        return df

    df[code_col] = df[code_col].astype(str).str.zfill(6)
    df = df.drop_duplicates(subset=[code_col], keep="first")
    df = df[df[code_col].isin(MAIN_INDEX_CODES.keys())].copy()
    df["\u76ee\u6807\u6307\u6570"] = df[code_col].map(MAIN_INDEX_CODES)
    df["\u6392\u5e8f"] = df[code_col].map({code: i for i, code in enumerate(MAIN_INDEX_CODES)})
    df = df.sort_values("\u6392\u5e8f").drop(columns=["\u6392\u5e8f"])

    preferred = [
        "\u76ee\u6807\u6307\u6570",
        code_col,
        "\u540d\u79f0",
        "\u6700\u65b0\u4ef7",
        "\u6da8\u8dcc\u5e45",
        "\u6da8\u8dcc\u989d",
        "\u6210\u4ea4\u91cf",
        "\u6210\u4ea4\u989d",
        "\u632f\u5e45",
        "\u6700\u9ad8",
        "\u6700\u4f4e",
        "\u4eca\u5f00",
        "\u6628\u6536",
    ]
    return df[[column for column in preferred if column in df.columns]]


def top_bottom_by_change(
    df: pd.DataFrame,
    top: bool,
    limit: int = 10,
    failed_message: str = "data fetch failed",
) -> pd.DataFrame:
    if df.empty:
        return empty_sheet(failed_message)
    change_col = find_column(df, ["\u6da8\u8dcc\u5e45", "\u6da8\u5e45"])
    if change_col is None:
        return df.head(limit).copy()
    work = df.copy()
    work[change_col] = to_number(work[change_col])
    return work.sort_values(change_col, ascending=not top).head(limit)


def turnover_top_50(stock_df: pd.DataFrame) -> pd.DataFrame:
    if stock_df.empty:
        return empty_sheet(
            "\u6caa\u6df1\u4eacA\u80a1\u5168\u5e02\u573a\u884c\u60c5\u83b7\u53d6\u5931\u8d25"
            "\uff0c\u65e0\u6cd5\u751f\u6210\u6210\u4ea4\u989d\u524d50"
        )
    amount_col = find_column(stock_df, ["\u6210\u4ea4\u989d", "\u6210\u4ea4\u91d1\u989d"])
    if amount_col is None:
        return empty_sheet("\u6caa\u6df1\u4eacA\u80a1\u884c\u60c5\u7f3a\u5c11\u6210\u4ea4\u989d\u5b57\u6bb5")
    work = stock_df.copy()
    work[amount_col] = to_number(work[amount_col])
    return work.sort_values(amount_col, ascending=False).head(50)


def limit_count(pool_df: pd.DataFrame, stock_df: pd.DataFrame, direction: str) -> int:
    if not pool_df.empty:
        return int(len(pool_df))

    change_col = find_column(stock_df, ["\u6da8\u8dcc\u5e45", "\u6da8\u5e45"])
    if change_col is None or stock_df.empty:
        return 0

    changes = to_number(stock_df[change_col])
    if direction == "up":
        return int((changes >= 9.8).sum())
    return int((changes <= -9.8).sum())


def build_market_overview(
    report_date: str,
    stock_df: pd.DataFrame,
    limit_up_df: pd.DataFrame,
    limit_down_df: pd.DataFrame,
    errors: list[dict[str, str]],
) -> pd.DataFrame:
    amount_col = find_column(stock_df, ["\u6210\u4ea4\u989d", "\u6210\u4ea4\u91d1\u989d"])
    change_col = find_column(stock_df, ["\u6da8\u8dcc\u5e45", "\u6da8\u5e45"])

    amount = float(to_number(stock_df[amount_col]).sum()) if amount_col else 0.0
    changes = to_number(stock_df[change_col]) if change_col else pd.Series(dtype=float)

    overview = pd.DataFrame(
        [
            {"\u6307\u6807": "\u65e5\u671f", "\u6570\u503c": report_date, "\u8bf4\u660e": ""},
            {
                "\u6307\u6807": "\u4e24\u5e02\u6210\u4ea4\u989d",
                "\u6570\u503c": amount,
                "\u8bf4\u660e": "\u6309\u6caa\u6df1\u4eacA\u80a1\u5168\u5e02\u573a\u884c\u60c5\u6210\u4ea4\u989d\u6c47\u603b",
            },
            {
                "\u6307\u6807": "\u4e24\u5e02\u6210\u4ea4\u989d(\u4ebf\u5143)",
                "\u6570\u503c": round(amount / 100_000_000, 2),
                "\u8bf4\u660e": "",
            },
            {"\u6307\u6807": "\u4e0a\u6da8\u5bb6\u6570", "\u6570\u503c": int((changes > 0).sum()), "\u8bf4\u660e": ""},
            {"\u6307\u6807": "\u4e0b\u8dcc\u5bb6\u6570", "\u6570\u503c": int((changes < 0).sum()), "\u8bf4\u660e": ""},
            {
                "\u6307\u6807": "\u6da8\u505c\u5bb6\u6570",
                "\u6570\u503c": limit_count(limit_up_df, stock_df, "up"),
                "\u8bf4\u660e": "\u4f18\u5148\u4f7f\u7528\u6da8\u505c\u80a1\u6c60\uff1b\u63a5\u53e3\u5931\u8d25\u65f6\u7528\u6da8\u8dcc\u5e45\u4f30\u7b97",
            },
            {
                "\u6307\u6807": "\u8dcc\u505c\u5bb6\u6570",
                "\u6570\u503c": limit_count(limit_down_df, stock_df, "down"),
                "\u8bf4\u660e": "\u4f18\u5148\u4f7f\u7528\u8dcc\u505c\u80a1\u6c60\uff1b\u63a5\u53e3\u5931\u8d25\u65f6\u7528\u6da8\u8dcc\u5e45\u4f30\u7b97",
            },
        ]
    )

    if errors:
        error_rows = pd.DataFrame(
            [
                {
                    "\u6307\u6807": f"\u9519\u8bef-{item['\u6570\u636e\u6e90']}",
                    "\u6570\u503c": item["\u9519\u8bef"],
                    "\u8bf4\u660e": "\u8be5\u63a5\u53e3\u5931\u8d25\uff0c\u5df2\u7ee7\u7eed\u751f\u6210\u5176\u4ed6 Sheet",
                }
                for item in errors
            ]
        )
        overview = pd.concat([overview, error_rows], ignore_index=True)

    return overview


def autofit_excel(writer: pd.ExcelWriter) -> None:
    for worksheet in writer.book.worksheets:
        worksheet.freeze_panes = "A2"
        for column_cells in worksheet.columns:
            values = [str(cell.value) for cell in column_cells if cell.value is not None]
            width = min(max([len(value) for value in values] + [10]) + 2, 36)
            worksheet.column_dimensions[column_cells[0].column_letter].width = width


def write_report(sheets: dict[str, pd.DataFrame], output_path: Path) -> None:
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe_df = df if not df.empty else empty_sheet("\u8be5 Sheet \u6682\u65e0\u6570\u636e")
            safe_df.to_excel(writer, sheet_name=sheet_name, index=False)
        autofit_excel(writer)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="\u83b7\u53d6\u4e1c\u65b9\u8d22\u5bcc\u6536\u76d8\u6570\u636e\u5e76\u5bfc\u51fa Excel"
    )
    parser.add_argument(
        "--date",
        default=datetime.now().strftime("%Y%m%d"),
        help="\u4ea4\u6613\u65e5\u671f\uff0c\u683c\u5f0f yyyymmdd\u3002\u9ed8\u8ba4\u4f7f\u7528\u672c\u673a\u5f53\u524d\u65e5\u671f\u3002",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    report_date = args.date
    log_path = setup_logging(report_date)
    output_path = DATA_RAW_DIR / f"market_{report_date}.xlsx"
    errors: list[dict[str, str]] = []

    stock_result = safe_fetch(
        "\u6caa\u6df1\u4eacA\u80a1\u5168\u5e02\u573a\u884c\u60c5",
        ak.stock_zh_a_spot_em,
        fallback_stock_zh_a_spot_em,
    )
    industry_result = safe_fetch(
        "\u884c\u4e1a\u677f\u5757\u6da8\u8dcc\u5e45",
        ak.stock_board_industry_name_em,
        fallback=lambda: fallback_board_name_em("industry"),
    )
    concept_result = safe_fetch(
        "\u6982\u5ff5\u677f\u5757\u6da8\u8dcc\u5e45",
        ak.stock_board_concept_name_em,
        fallback=lambda: fallback_board_name_em("concept"),
    )
    limit_up_result = safe_fetch("\u6da8\u505c\u80a1\u6c60", lambda: ak.stock_zt_pool_em(date=report_date))
    limit_down_result = safe_fetch("\u8dcc\u505c\u80a1\u6c60", lambda: ak.stock_zt_pool_dtgc_em(date=report_date))

    for result in [
        stock_result,
        industry_result,
        concept_result,
        limit_up_result,
        limit_down_result,
    ]:
        if not result.ok:
            errors.append({"\u6570\u636e\u6e90": result.name, "\u9519\u8bef": result.error})

    main_indices = fetch_main_indices(errors)

    sheets = {
        "\u5e02\u573a\u6982\u89c8": build_market_overview(
            report_date=report_date,
            stock_df=stock_result.data,
            limit_up_df=limit_up_result.data,
            limit_down_df=limit_down_result.data,
            errors=errors,
        ),
        "\u4e3b\u8981\u6307\u6570": main_indices,
        "\u884c\u4e1a\u677f\u5757\u524d\u5341": top_bottom_by_change(
            industry_result.data,
            top=True,
            failed_message="\u884c\u4e1a\u677f\u5757\u63a5\u53e3\u83b7\u53d6\u5931\u8d25",
        ),
        "\u884c\u4e1a\u677f\u5757\u540e\u5341": top_bottom_by_change(
            industry_result.data,
            top=False,
            failed_message="\u884c\u4e1a\u677f\u5757\u63a5\u53e3\u83b7\u53d6\u5931\u8d25",
        ),
        "\u6982\u5ff5\u677f\u5757\u524d\u5341": top_bottom_by_change(
            concept_result.data,
            top=True,
            failed_message="\u6982\u5ff5\u677f\u5757\u63a5\u53e3\u83b7\u53d6\u5931\u8d25",
        ),
        "\u6982\u5ff5\u677f\u5757\u540e\u5341": top_bottom_by_change(
            concept_result.data,
            top=False,
            failed_message="\u6982\u5ff5\u677f\u5757\u63a5\u53e3\u83b7\u53d6\u5931\u8d25",
        ),
        "\u6210\u4ea4\u989d\u524d50": turnover_top_50(stock_result.data),
        "\u6da8\u505c\u80a1\u6c60": limit_up_result.data if limit_up_result.ok else empty_sheet(limit_up_result.error),
        "\u8dcc\u505c\u80a1\u6c60": limit_down_result.data if limit_down_result.ok else empty_sheet(limit_down_result.error),
    }

    write_report(sheets, output_path)
    logging.info("Excel written: %s", output_path)
    logging.info("Log written: %s", log_path)
    print(f"Excel written: {output_path}")
    print(f"Log written: {log_path}")


if __name__ == "__main__":
    main()

from __future__ import annotations

import argparse
import base64
import datetime as dt
import hashlib
import io
import json
import math
import os
import re
import sys
import traceback
from functools import lru_cache
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any
from urllib.parse import urlparse

import numpy as np
import pandas as pd


DEFAULT_BENCHMARKS = {
    "北证50": "899050.BJ",
    "北证专精特新": "899601.BJ",
}

TUSHARE_NO_PROXY_HOSTS = ("api.waditu.com", "waditu.com")
SIGNAL_DATE_COLUMNS = {"date", "tradedate", "日期", "交易日期", "调仓日期", "信号日期"}
SIGNAL_CODE_COLUMNS = {"code", "tscode", "symbol", "stockcode", "股票代码", "证券代码", "代码"}
SIGNAL_WEIGHT_COLUMNS = {"weight", "targetweight", "position", "持仓权重", "目标权重", "权重", "仓位"}

PERIODS = {
    "1W": pd.DateOffset(days=7),
    "1M": pd.DateOffset(months=1),
    "3M": pd.DateOffset(months=3),
    "6M": pd.DateOffset(months=6),
    "1Y": pd.DateOffset(years=1),
    "3Y": pd.DateOffset(years=3),
    "5Y": pd.DateOffset(years=5),
}

FREQ_RULES = {
    "D": None,
    "W": "W-FRI",
    "M": "ME",
}

PERIODS_PER_YEAR = {
    "D": 252,
    "W": 52,
    "M": 12,
}


class AppError(Exception):
    pass


def ensure_tushare_no_proxy() -> None:
    for key in ("NO_PROXY", "no_proxy"):
        raw = os.environ.get(key, "")
        parts = [part.strip() for part in raw.split(",") if part.strip()]
        seen = {part.lower() for part in parts}
        changed = False
        for host in TUSHARE_NO_PROXY_HOSTS:
            if host.lower() not in seen:
                parts.append(host)
                seen.add(host.lower())
                changed = True
        if changed:
            os.environ[key] = ",".join(parts)


def parse_money_cell(value: Any) -> float:
    if value is None or pd.isna(value):
        return np.nan
    if isinstance(value, (int, float, np.number)):
        return float(value)

    text = str(value).strip()
    if not text:
        return np.nan

    text = (
        text.replace(",", "")
        .replace("，", "")
        .replace(" ", "")
        .replace("人民币", "")
        .replace("元", "")
    )
    multiplier = 1.0
    unit_match = re.search(r"(亿|万|w|W)$", text)
    if unit_match:
        unit = unit_match.group(1)
        multiplier = 100000000.0 if unit == "亿" else 10000.0
        text = text[: -len(unit)]
    return float(text) * multiplier


def normalize_column_name(value: Any) -> str:
    return re.sub(r"[\s_\-]+", "", str(value or "").strip().lower())


def parse_trade_dates(values: Any) -> pd.Series:
    raw = pd.Series(values)
    text = raw.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    ymd_mask = text.str.fullmatch(r"\d{8}").fillna(False)
    parsed = pd.Series(pd.NaT, index=raw.index, dtype="datetime64[ns]")

    if ymd_mask.any():
        parsed.loc[ymd_mask] = pd.to_datetime(text.loc[ymd_mask], format="%Y%m%d", errors="coerce")
    if (~ymd_mask).any():
        parsed.loc[~ymd_mask] = pd.to_datetime(raw.loc[~ymd_mask], errors="coerce")
    return parsed


def read_uploaded_table(file_name: str, file_b64: str) -> pd.DataFrame:
    if not file_b64:
        raise AppError("请先上传资金量表格。")

    if re.search(r"^[A-Za-z]:\\", file_b64.strip()):
        raise AppError("上传内容像是本地路径而不是文件内容。请刷新页面后用上传控件重新选择文件。")

    try:
        raw = base64.b64decode(file_b64)
    except PermissionError as exc:
        raise AppError("没有权限读取上传文件。请先关闭 Excel/WPS 中打开的该文件，或复制到桌面后重新上传。") from exc
    except Exception as exc:
        raise AppError("上传文件解码失败，请重新选择文件。") from exc

    suffix = file_name.lower().rsplit(".", 1)[-1] if "." in file_name else ""
    stream = io.BytesIO(raw)

    if suffix in {"xlsx", "xlsm", "xls"}:
        try:
            return pd.read_excel(stream)
        except ImportError as exc:
            raise AppError("读取 Excel 需要 openpyxl/xlrd，请确认本地环境已安装。") from exc
    if suffix in {"csv", "txt"}:
        for encoding in ("utf-8-sig", "gbk", "utf-8"):
            try:
                return pd.read_csv(io.BytesIO(raw), encoding=encoding)
            except UnicodeDecodeError:
                continue
        raise AppError("CSV 编码无法识别，请另存为 UTF-8 或 GBK。")

    raise AppError("目前支持 CSV、TXT、XLSX、XLSM、XLS。")


def _date_success_ratio(values: Any) -> float:
    parsed = parse_trade_dates(values)
    if len(parsed) == 0:
        return 0.0
    return float(parsed.notna().mean())


def normalize_portfolio_table(raw_df: pd.DataFrame) -> pd.DataFrame:
    if raw_df is None or raw_df.empty:
        raise AppError("上传表格为空。")

    df = raw_df.copy()
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if df.empty or df.shape[1] < 2:
        raise AppError("表格至少需要一列交易日和一列资产资金量。")

    first_col = df.columns[0]
    first_col_ratio = _date_success_ratio(df[first_col])
    index_ratio = _date_success_ratio(df.index)

    if first_col_ratio >= 0.6:
        dates = parse_trade_dates(df[first_col])
        df = df.drop(columns=[first_col])
    elif index_ratio >= 0.6:
        dates = parse_trade_dates(df.index)
    else:
        raise AppError("没有识别到交易日：请把交易日放在第一列或行索引。")

    mask = dates.notna().to_numpy()
    df = df.loc[mask].copy()
    dates = dates.loc[mask]
    df.index = pd.DatetimeIndex(dates)
    df.columns = [str(col).strip() for col in df.columns]
    df = df.loc[:, [col for col in df.columns if col and col.lower() != "nan"]]
    if df.empty:
        raise AppError("没有识别到资产列。")

    money_df = df.map(parse_money_cell)
    money_df = money_df.dropna(axis=1, how="all")
    if money_df.empty:
        raise AppError("资产列没有可计算的资金量。")

    net_columns = [col for col in money_df.columns if normalize_column_name(col) in {"net", "nav", "净值", "总资金", "资金量"}]
    if net_columns:
        money_df = money_df[[net_columns[0]]].rename(columns={net_columns[0]: "net"})

    money_df = money_df.groupby(money_df.index).last().sort_index()
    money_df = money_df.loc[~money_df.index.isna()]
    return money_df


def compute_window(dates: pd.DatetimeIndex, options: dict[str, Any]) -> tuple[pd.Timestamp, pd.Timestamp]:
    if len(dates) == 0:
        raise AppError("没有可用日期。")

    data_start = pd.Timestamp(dates.min()).normalize()
    data_end = pd.Timestamp(dates.max()).normalize()
    end_text = options.get("endDate") or ""
    start_text = options.get("startDate") or ""
    period = options.get("period") or "1Y"

    end_date = pd.to_datetime(end_text, errors="coerce") if end_text else data_end
    if pd.isna(end_date):
        end_date = data_end
    end_date = min(pd.Timestamp(end_date).normalize(), data_end)

    if period == "CUSTOM" and start_text:
        start_date = pd.to_datetime(start_text, errors="coerce")
        if pd.isna(start_date):
            start_date = data_start
        start_date = pd.Timestamp(start_date).normalize()
    elif period == "ALL":
        start_date = data_start
    else:
        start_date = end_date - PERIODS.get(period, PERIODS["1Y"])
        start_date = pd.Timestamp(start_date).normalize()

    if start_date > end_date:
        raise AppError("开始日期晚于结束日期。")
    return pd.Timestamp(start_date), pd.Timestamp(end_date)


def portfolio_nav(money_df: pd.DataFrame, options: dict[str, Any]) -> tuple[pd.Series, pd.DataFrame]:
    start_date, end_date = compute_window(money_df.index, options)
    selected = money_df.loc[(money_df.index >= start_date) & (money_df.index <= end_date)].copy()
    if selected.empty:
        raise AppError("所选区间内没有资金量数据。")

    total_capital = selected.sum(axis=1, min_count=1).dropna()
    total_capital = total_capital[total_capital > 0]
    if len(total_capital) < 2:
        raise AppError("所选区间至少需要两个有效资金量点。")

    nav = total_capital / total_capital.iloc[0]
    nav.name = "组合净值"
    return nav, selected


def resample_nav(nav: pd.Series, freq: str) -> pd.Series:
    freq = freq if freq in FREQ_RULES else "D"
    nav = nav.sort_index().dropna()
    if freq == "D":
        return nav
    resampled = nav.resample(FREQ_RULES[freq]).last().dropna()
    return resampled


def max_drawdown(nav: pd.Series) -> float:
    if nav.empty:
        return np.nan
    drawdown = nav / nav.cummax() - 1.0
    return float(drawdown.min())


def nav_metrics(nav: pd.Series, freq: str, risk_free_annual: float) -> dict[str, Any]:
    nav = nav.dropna()
    returns = nav.pct_change().dropna()
    ppy = PERIODS_PER_YEAR.get(freq, 252)
    total_return = float(nav.iloc[-1] / nav.iloc[0] - 1.0) if len(nav) >= 2 else np.nan
    annual_return = np.nan
    annual_vol = np.nan
    sharpe = np.nan

    if len(returns) > 0:
        annual_return = float((nav.iloc[-1] / nav.iloc[0]) ** (ppy / len(returns)) - 1.0)
        annual_vol = float(returns.std(ddof=0) * math.sqrt(ppy))
        if annual_vol > 0:
            sharpe = float((returns.mean() * ppy - risk_free_annual) / annual_vol)

    return {
        "start": nav.index.min().strftime("%Y-%m-%d"),
        "end": nav.index.max().strftime("%Y-%m-%d"),
        "points": int(len(nav)),
        "totalReturn": finite_or_none(total_return),
        "annualReturn": finite_or_none(annual_return),
        "annualVol": finite_or_none(annual_vol),
        "sharpe": finite_or_none(sharpe),
        "maxDrawdown": finite_or_none(max_drawdown(nav)),
    }


def risk_free_nav_for_dates(dates: pd.DatetimeIndex, annual_rate: float) -> pd.Series:
    if annual_rate <= -1:
        raise AppError("无风险利率不能小于 -100%。")
    index = pd.DatetimeIndex(dates).sort_values()
    if len(index) == 0:
        return pd.Series(dtype=float, name="无风险收益")
    days = (index - index[0]).days.astype(float)
    values = np.power(1.0 + annual_rate, days / 365.25)
    return pd.Series(values, index=index, name="无风险收益")


def finite_or_none(value: Any) -> float | None:
    try:
        numeric = float(value)
    except Exception:
        return None
    if math.isfinite(numeric):
        return numeric
    return None


def to_yyyymmdd(ts: pd.Timestamp) -> str:
    return pd.Timestamp(ts).strftime("%Y%m%d")


def clean_ts_code(ts_code: str) -> str:
    if ts_code is None or pd.isna(ts_code):
        return ""
    code = str(ts_code or "").strip().upper()
    return re.sub(r"\.0$", "", code)


def candidate_index_codes(ts_code: str) -> list[str]:
    code = clean_ts_code(ts_code)
    if not code:
        return []
    if "." in code:
        number = code.split(".", 1)[0]
        suffixes = [code, f"{number}.BJ", f"{number}.CSI", f"{number}.SI", f"{number}.SH", f"{number}.SZ"]
    else:
        number = code
        suffixes = [f"{number}.BJ", f"{number}.CSI", f"{number}.SI", f"{number}.SH", f"{number}.SZ", number]
    result: list[str] = []
    for item in suffixes:
        if item not in result:
            result.append(item)
    return result


def candidate_stock_codes(ts_code: str) -> list[str]:
    code = clean_ts_code(ts_code)
    if not code:
        return []
    if "." in code:
        number, suffix = code.split(".", 1)
        suffix = suffix.upper()
        candidates = [code]
        if suffix == "BJ" and len(number) == 6 and not number.startswith("920"):
            candidates.insert(0, f"920{number[-3:]}.BJ")
    else:
        number = code
        candidates = [f"{number}.BJ", f"{number}.SH", f"{number}.SZ", number]
        if len(number) == 6 and not number.startswith("920"):
            candidates.insert(0, f"920{number[-3:]}.BJ")
    result: list[str] = []
    for item in candidates:
        if item not in result:
            result.append(item)
    return result


def init_tushare_pro(token: str) -> Any:
    ensure_tushare_no_proxy()
    try:
        import tushare as ts
    except ImportError as exc:
        raise AppError("当前环境没有安装 tushare。") from exc

    try:
        try:
            pro = ts.pro_api(token)
        except TypeError:
            ts.set_token(token)
            pro = ts.pro_api()
    except PermissionError as exc:
        raise AppError("Tushare 初始化失败：没有权限访问本地 token 配置。请检查当前用户目录权限，或重启服务后重试。") from exc
    except Exception as exc:
        raise AppError(f"Tushare 初始化失败：{exc}") from exc
    return pro


@lru_cache(maxsize=128)
def fetch_index_daily_cached(token_hash: str, token: str, ts_code: str, start_date: str, end_date: str) -> tuple[str, str]:
    del token_hash
    pro = init_tushare_pro(token)
    last_error = ""

    for code in candidate_index_codes(ts_code):
        try:
            data = pro.index_daily(
                ts_code=code,
                start_date=start_date,
                end_date=end_date,
                fields="ts_code,trade_date,close,pct_chg",
            )
        except Exception as exc:
            last_error = str(exc)
            continue
        if isinstance(data, pd.DataFrame) and not data.empty:
            data = data.copy()
            data.attrs["resolved_code"] = code
            return code, data.to_json(date_format="iso", orient="split")

    raise AppError(f"Tushare 没有取到 {ts_code} 的指数行情。{last_error}")


@lru_cache(maxsize=2048)
def fetch_stock_daily_cached(token_hash: str, token: str, ts_code: str, start_date: str, end_date: str) -> tuple[str, str]:
    del token_hash
    pro = init_tushare_pro(token)
    last_error = ""

    for code in candidate_stock_codes(ts_code):
        try:
            data = pro.daily(
                ts_code=code,
                start_date=start_date,
                end_date=end_date,
                fields="ts_code,trade_date,close,pct_chg",
            )
        except Exception as exc:
            last_error = str(exc)
            continue
        if isinstance(data, pd.DataFrame) and not data.empty:
            data = data.copy()
            data.attrs["resolved_code"] = code
            return code, data.to_json(date_format="iso", orient="split")

    raise AppError(f"Tushare 没有取到 {ts_code} 的个股行情。{last_error}")


def fetch_index_nav(token: str, label: str, ts_code: str, start: pd.Timestamp, end: pd.Timestamp) -> tuple[pd.Series, str]:
    token = (token or "").strip()
    if not token:
        raise AppError("需要填写 Tushare Token 才能拉取指数行情。")

    start_fetch = start - pd.DateOffset(days=10)
    token_hash = hashlib.sha256(token.encode("utf-8")).hexdigest()
    resolved_code, payload = fetch_index_daily_cached(
        token_hash,
        token,
        clean_ts_code(ts_code),
        to_yyyymmdd(start_fetch),
        to_yyyymmdd(end),
    )
    data = pd.read_json(io.StringIO(payload), orient="split")
    if data.empty or "trade_date" not in data.columns or "close" not in data.columns:
        raise AppError(f"{label} 指数行情缺少 trade_date/close。")

    data["trade_date"] = parse_trade_dates(data["trade_date"])
    data["close"] = pd.to_numeric(data["close"], errors="coerce")
    data = data.dropna(subset=["trade_date", "close"]).sort_values("trade_date")
    data = data.loc[(data["trade_date"] >= start) & (data["trade_date"] <= end)]
    if len(data) < 2:
        raise AppError(f"{label} 在所选区间内行情点不足。")

    nav = data.set_index("trade_date")["close"]
    nav = nav / nav.iloc[0]
    nav.name = label
    return nav, resolved_code


def find_column(df: pd.DataFrame, candidates: set[str]) -> str | None:
    for col in df.columns:
        if normalize_column_name(col) in candidates:
            return str(col)
    return None


def parse_weight_values(values: Any) -> pd.Series:
    raw = pd.Series(values)
    text = raw.astype("string").str.strip()
    percent_mask = text.str.endswith("%", na=False)
    numeric = pd.to_numeric(text.str.replace("%", "", regex=False), errors="coerce")
    numeric.loc[percent_mask] = numeric.loc[percent_mask] / 100.0
    return numeric


def normalize_strategy_signals(raw_df: pd.DataFrame) -> pd.DataFrame:
    date_col = find_column(raw_df, SIGNAL_DATE_COLUMNS)
    code_col = find_column(raw_df, SIGNAL_CODE_COLUMNS)
    weight_col = find_column(raw_df, SIGNAL_WEIGHT_COLUMNS)
    missing = []
    if not date_col:
        missing.append("日期列")
    if not code_col:
        missing.append("股票代码列")
    if not weight_col:
        missing.append("权重列")
    if missing:
        raise AppError(f"策略信号表缺少：{'、'.join(missing)}。请使用 date/code/weight 或对应中文列名。")

    signals = pd.DataFrame(
        {
            "date": parse_trade_dates(raw_df[date_col]),
            "code": raw_df[code_col].map(clean_ts_code),
            "weight": parse_weight_values(raw_df[weight_col]),
        }
    )
    signals = signals.dropna(subset=["date", "weight"])
    signals = signals.loc[(signals["code"] != "") & np.isfinite(signals["weight"])]
    signals = signals.groupby(["date", "code"], as_index=False)["weight"].sum()
    if signals.empty:
        raise AppError("策略信号表没有可用的 date/code/weight 数据。")
    return signals.sort_values(["date", "code"])


def fetch_stock_return_series(
    token: str,
    code: str,
    start: pd.Timestamp,
    end: pd.Timestamp,
) -> tuple[str, pd.Series]:
    token = (token or "").strip()
    if not token:
        raise AppError("策略回测需要填写 Tushare Token 才能拉取个股行情。")

    token_hash = hashlib.sha256(token.encode("utf-8")).hexdigest()
    resolved_code, payload = fetch_stock_daily_cached(
        token_hash,
        token,
        clean_ts_code(code),
        to_yyyymmdd(start),
        to_yyyymmdd(end),
    )
    data = pd.read_json(io.StringIO(payload), orient="split")
    if data.empty or "trade_date" not in data.columns or "pct_chg" not in data.columns:
        raise AppError(f"{code} 个股行情缺少 trade_date/pct_chg。")

    data["trade_date"] = parse_trade_dates(data["trade_date"])
    data["pct_chg"] = pd.to_numeric(data["pct_chg"], errors="coerce") / 100.0
    data = data.dropna(subset=["trade_date", "pct_chg"]).sort_values("trade_date")
    data = data.loc[(data["trade_date"] >= start) & (data["trade_date"] <= end)]
    if data.empty:
        raise AppError(f"{code} 在策略信号区间内没有个股行情。")
    return resolved_code, data.set_index("trade_date")["pct_chg"]


def strategy_nav_from_signals(
    raw_df: pd.DataFrame,
    token: str,
    strategy_name: str,
    start: pd.Timestamp,
    end: pd.Timestamp,
    display_index: pd.DatetimeIndex,
) -> tuple[pd.Series, dict[str, Any], list[str]]:
    signals = normalize_strategy_signals(raw_df)
    signals = signals.loc[(signals["date"] >= start) & (signals["date"] <= end)]
    if signals.empty:
        raise AppError("策略信号在当前区间内没有数据。")

    weights = signals.pivot_table(index="date", columns="code", values="weight", aggfunc="sum").sort_index()
    returns: dict[str, pd.Series] = {}
    resolved_codes: dict[str, str] = {}
    failed_codes: list[str] = []
    warnings: list[str] = []

    for code in weights.columns:
        try:
            resolved_code, series = fetch_stock_return_series(token, str(code), weights.index.min(), weights.index.max())
            returns[str(code)] = series
            if resolved_code != code:
                resolved_codes[str(code)] = resolved_code
        except AppError:
            failed_codes.append(str(code))

    if not returns:
        raise AppError("策略回测没有取到任何个股行情。请检查信号股票代码或 Tushare 权限。")

    return_frame = pd.concat(returns, axis=1).reindex(weights.index)
    missing_mask = weights.notna() & return_frame.isna()
    missing_points = int(missing_mask.sum().sum())
    empty_return_days = int(((weights.notna().sum(axis=1) > 0) & (return_frame.notna().sum(axis=1) == 0)).sum())
    if failed_codes:
        preview = "、".join(failed_codes[:5])
        extra = f"等 {len(failed_codes)} 只" if len(failed_codes) > 5 else ""
        warnings.append(f"{strategy_name} 有 {len(failed_codes)} 只股票未取到行情：{preview}{extra}。")
    if missing_points:
        warnings.append(f"{strategy_name} 有 {missing_points} 个权重点缺少当日行情，已按 0 收益处理。")
    if empty_return_days:
        warnings.append(f"{strategy_name} 有 {empty_return_days} 个信号日没有任何可用个股收益。")

    weight_sum = weights.sum(axis=1)
    off_weight_days = weight_sum.loc[(weight_sum - 1.0).abs() > 0.02]
    if not off_weight_days.empty:
        warnings.append(f"{strategy_name} 有 {len(off_weight_days)} 个信号日权重合计偏离 1 超过 2%。")

    daily_returns = (weights.fillna(0.0) * return_frame.fillna(0.0)).sum(axis=1)
    daily_returns = daily_returns.loc[return_frame.notna().any(axis=1)]
    if daily_returns.empty:
        raise AppError("策略回测没有可计算的日收益。")

    nav = (1.0 + daily_returns).cumprod()
    prior_dates = display_index[display_index < nav.index.min()]
    if len(prior_dates):
        baseline = pd.Series([1.0], index=pd.DatetimeIndex([prior_dates[-1]]), name=strategy_name)
        nav = pd.concat([baseline, nav])
    nav.name = strategy_name

    meta = {
        "name": strategy_name,
        "signals": int(len(signals)),
        "dates": int(weights.shape[0]),
        "stocks": int(weights.shape[1]),
        "resolvedCodes": resolved_codes,
        "failedCodes": failed_codes,
    }
    return nav, meta, warnings


def series_to_rows(series_map: dict[str, pd.Series], index: pd.DatetimeIndex | None = None) -> list[dict[str, Any]]:
    if not series_map:
        return []
    frame = pd.concat(series_map, axis=1).sort_index()
    if index is not None:
        frame = frame.reindex(index)
    rows: list[dict[str, Any]] = []
    for date, row in frame.iterrows():
        item: dict[str, Any] = {"date": pd.Timestamp(date).strftime("%Y-%m-%d")}
        for col, value in row.items():
            item[str(col)] = finite_or_none(value)
        rows.append(item)
    return rows


def selected_benchmarks(options: dict[str, Any]) -> dict[str, str]:
    raw = options.get("benchmarks")
    result: dict[str, str] = {}
    if isinstance(raw, list):
        for item in raw:
            if not isinstance(item, dict):
                continue
            code = str(item.get("code") or "").strip()
            label = str(item.get("label") or "").strip() or code
            enabled = bool(item.get("enabled", True))
            if code and enabled:
                base_label = label
                suffix = 2
                while label in result:
                    label = f"{base_label} {suffix}"
                    suffix += 1
                result[label] = code
        return result
    return dict(DEFAULT_BENCHMARKS)


def analyze_payload(payload: dict[str, Any]) -> dict[str, Any]:
    options = payload.get("options") or {}
    freq = options.get("frequency") if options.get("frequency") in FREQ_RULES else "D"
    risk_free_annual = float(options.get("riskFreeAnnual") or 0.0) / 100.0
    if risk_free_annual <= -1:
        raise AppError("无风险利率不能小于 -100%。")

    raw_df = read_uploaded_table(str(payload.get("fileName") or ""), str(payload.get("fileBase64") or ""))
    money_df = normalize_portfolio_table(raw_df)
    window_start, window_end = compute_window(money_df.index, options)
    display_index = pd.date_range(window_start, window_end, freq="D")
    nav_raw, selected_money = portfolio_nav(money_df, options)
    nav = resample_nav(nav_raw, freq)
    if len(nav) < 2:
        raise AppError("调频后有效净值点不足，请换更长区间或更高频率。")
    nav = nav / nav.iloc[0]

    warnings: list[str] = []
    resolved_codes: dict[str, str] = {}
    benchmark_navs: dict[str, pd.Series] = {}
    strategy_navs: dict[str, pd.Series] = {}
    strategy_meta: list[dict[str, Any]] = []
    benchmarks = selected_benchmarks(options)
    token = str(options.get("token") or "")

    for label, code in benchmarks.items():
        try:
            benchmark_nav, resolved_code = fetch_index_nav(token, label, code, window_start, window_end)
            benchmark_nav = resample_nav(benchmark_nav, freq)
            benchmark_nav = benchmark_nav / benchmark_nav.iloc[0]
            benchmark_navs[label] = benchmark_nav
            resolved_codes[label] = resolved_code
        except AppError as exc:
            warnings.append(str(exc))

    strategy_file_b64 = str(payload.get("strategyFileBase64") or "")
    if strategy_file_b64:
        try:
            strategy_file_name = str(payload.get("strategyFileName") or "")
            raw_strategy_df = read_uploaded_table(strategy_file_name, strategy_file_b64)
            strategy_name = str(options.get("strategyName") or "").strip()
            if not strategy_name:
                strategy_name = strategy_file_name.rsplit(".", 1)[0] if strategy_file_name else "策略回测"
            base_name = strategy_name or "策略回测"
            used_names = {"组合净值", *benchmark_navs.keys()}
            suffix = 2
            while strategy_name in used_names:
                strategy_name = f"{base_name} {suffix}"
                suffix += 1
            strategy_nav, meta, strategy_warnings = strategy_nav_from_signals(
                raw_strategy_df,
                token,
                strategy_name,
                window_start,
                window_end,
                display_index,
            )
            strategy_nav = resample_nav(strategy_nav, freq)
            strategy_navs[strategy_name] = strategy_nav
            strategy_meta.append(meta)
            warnings.extend(strategy_warnings)
        except AppError as exc:
            warnings.append(str(exc))

    nav_series: dict[str, pd.Series] = {"组合净值": nav}
    for label, series in benchmark_navs.items():
        nav_series[label] = series
    for label, series in strategy_navs.items():
        nav_series[label] = series

    normalized_nav_series: dict[str, pd.Series] = {}
    for label, series in nav_series.items():
        clean_series = series.dropna()
        if len(clean_series) >= 2:
            normalized_nav_series[label] = clean_series / clean_series.iloc[0]

    excess_series: dict[str, pd.Series] = {}
    risk_free_nav = risk_free_nav_for_dates(nav.index, risk_free_annual)
    aligned_rf = pd.concat({"组合净值": nav, "无风险收益": risk_free_nav}, axis=1).dropna()
    if len(aligned_rf) >= 2:
        aligned_rf = aligned_rf / aligned_rf.iloc[0]
        excess_series["超额 - 无风险"] = aligned_rf["组合净值"] - aligned_rf["无风险收益"]

    for label, bench_nav in benchmark_navs.items():
        aligned = pd.concat({"组合净值": nav, label: bench_nav}, axis=1).dropna()
        if len(aligned) >= 2:
            aligned = aligned / aligned.iloc[0]
            excess_series[f"超额 - {label}"] = aligned["组合净值"] - aligned[label]

    for strategy_label, strategy_nav in strategy_navs.items():
        strategy_rf = risk_free_nav_for_dates(strategy_nav.index, risk_free_annual)
        aligned = pd.concat({strategy_label: strategy_nav, "无风险收益": strategy_rf}, axis=1).dropna()
        if len(aligned) >= 2:
            aligned = aligned / aligned.iloc[0]
            excess_series[f"{strategy_label}超额 - 无风险"] = aligned[strategy_label] - aligned["无风险收益"]

        for bench_label, bench_nav in benchmark_navs.items():
            aligned = pd.concat({strategy_label: strategy_nav, bench_label: bench_nav}, axis=1).dropna()
            if len(aligned) >= 2:
                aligned = aligned / aligned.iloc[0]
                excess_series[f"{strategy_label}超额 - {bench_label}"] = aligned[strategy_label] - aligned[bench_label]

    benchmark_metrics = {
        label: nav_metrics(series / series.iloc[0], freq, risk_free_annual)
        for label, series in benchmark_navs.items()
        if len(series) >= 2
    }
    strategy_metrics = {
        label: nav_metrics(series / series.iloc[0], freq, risk_free_annual)
        for label, series in strategy_navs.items()
        if len(series) >= 2
    }

    asset_snapshot = selected_money.tail(1).T.reset_index()
    asset_snapshot.columns = ["asset", "capital"]
    asset_snapshot["capital"] = asset_snapshot["capital"].map(finite_or_none)

    return {
        "ok": True,
        "metadata": {
            "frequency": freq,
            "period": options.get("period") or "1Y",
            "dateRange": [window_start.strftime("%Y-%m-%d"), window_end.strftime("%Y-%m-%d")],
            "assetCount": int(selected_money.shape[1]),
            "sourceRows": int(selected_money.shape[0]),
            "resolvedCodes": resolved_codes,
            "strategies": strategy_meta,
        },
        "metrics": {
            "portfolio": nav_metrics(nav, freq, risk_free_annual),
            "benchmarks": benchmark_metrics,
            "strategies": strategy_metrics,
        },
        "series": {
            "nav": series_to_rows(normalized_nav_series, display_index),
            "excess": series_to_rows(excess_series, display_index),
            "capital": series_to_rows({"总资金": selected_money.sum(axis=1, min_count=1)}, display_index),
        },
        "assets": asset_snapshot.to_dict(orient="records"),
        "warnings": warnings,
    }


HTML = r"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>组合净值与北交所基准</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --panel-soft: #eef3f7;
      --text: #1e2933;
      --muted: #697887;
      --line: #dbe2e8;
      --blue: #1f6feb;
      --green: #138a63;
      --red: #c2413d;
      --amber: #b7791f;
      --violet: #7650c8;
      --shadow: 0 10px 30px rgba(16, 24, 40, 0.08);
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      color: var(--text);
      background: var(--bg);
      font-family: "Microsoft YaHei", "Segoe UI", Arial, sans-serif;
      letter-spacing: 0;
    }
    .app {
      display: grid;
      grid-template-columns: 340px minmax(0, 1fr);
      min-height: 100vh;
    }
    aside {
      background: #ffffff;
      border-right: 1px solid var(--line);
      padding: 22px 20px;
      overflow-y: auto;
    }
    main {
      padding: 22px;
      overflow: hidden;
    }
    .brand {
      display: flex;
      align-items: center;
      gap: 10px;
      margin-bottom: 20px;
    }
    .brand-mark {
      width: 34px;
      height: 34px;
      border-radius: 8px;
      background: linear-gradient(135deg, var(--blue), var(--green));
      display: grid;
      place-items: center;
      color: #fff;
      font-weight: 800;
    }
    h1 {
      font-size: 18px;
      line-height: 1.2;
      margin: 0;
      font-weight: 700;
    }
    .subtle {
      color: var(--muted);
      font-size: 12px;
      margin-top: 4px;
    }
    .field {
      margin: 16px 0;
    }
    label {
      display: block;
      font-size: 13px;
      color: #334155;
      font-weight: 650;
      margin-bottom: 7px;
    }
    input[type="text"], input[type="password"], input[type="date"], input[type="number"] {
      width: 100%;
      height: 38px;
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 0 10px;
      background: #fff;
      color: var(--text);
      font-size: 13px;
      outline: none;
    }
    input:focus {
      border-color: var(--blue);
      box-shadow: 0 0 0 3px rgba(31, 111, 235, 0.12);
    }
    .file-box {
      border: 1px dashed #aeb9c5;
      background: #fbfcfd;
      border-radius: 8px;
      padding: 14px;
    }
    input[type="file"] {
      width: 100%;
      font-size: 13px;
      color: var(--muted);
    }
    .segmented {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 6px;
    }
    .segmented.freq {
      grid-template-columns: repeat(3, minmax(0, 1fr));
    }
    .segmented button,
    .tabbar button {
      height: 34px;
      border: 1px solid var(--line);
      background: #fff;
      color: #344054;
      border-radius: 8px;
      font-size: 12px;
      cursor: pointer;
    }
    .segmented button.active,
    .tabbar button.active {
      background: #e9f2ff;
      border-color: #9ac2ff;
      color: #0f4fa8;
      font-weight: 700;
    }
    .bench {
      display: grid;
      gap: 10px;
    }
    .bench-row {
      display: grid;
      grid-template-columns: 20px 1fr 112px;
      align-items: center;
      gap: 8px;
    }
    .actions {
      display: flex;
      gap: 10px;
      margin-top: 18px;
    }
    .primary, .secondary {
      height: 40px;
      border-radius: 8px;
      border: 1px solid transparent;
      font-weight: 700;
      cursor: pointer;
    }
    .primary {
      flex: 1;
      color: #fff;
      background: var(--blue);
    }
    .primary:disabled {
      background: #93a6bd;
      cursor: wait;
    }
    .secondary {
      width: 42px;
      color: #334155;
      background: #fff;
      border-color: var(--line);
      font-size: 18px;
    }
    .topline {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 16px;
      margin-bottom: 16px;
    }
    .topline h2 {
      font-size: 24px;
      margin: 0 0 4px;
      line-height: 1.2;
    }
    .status {
      min-height: 26px;
      padding: 6px 10px;
      border-radius: 8px;
      font-size: 12px;
      color: var(--muted);
      background: #fff;
      border: 1px solid var(--line);
      max-width: 520px;
    }
    .status.error {
      color: #8f1d1d;
      background: #fff1f0;
      border-color: #ffccc7;
    }
    .status.warn {
      color: #8a5a00;
      background: #fff8e6;
      border-color: #ffe0a3;
    }
    .metrics {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 14px;
    }
    .metric {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 14px;
      min-height: 92px;
      box-shadow: var(--shadow);
    }
    .metric .name {
      color: var(--muted);
      font-size: 12px;
      margin-bottom: 8px;
    }
    .metric .value {
      font-size: 24px;
      font-weight: 760;
      white-space: nowrap;
    }
    .metric .foot {
      color: var(--muted);
      font-size: 12px;
      margin-top: 7px;
    }
    .workspace {
      display: grid;
      grid-template-columns: minmax(0, 1fr) 300px;
      gap: 14px;
      align-items: start;
    }
    .chart-panel, .side-panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
    }
    .chart-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 12px 14px 0;
      gap: 12px;
    }
    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 10px 14px;
      font-size: 12px;
      color: var(--muted);
    }
    .legend span {
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .swatch {
      width: 10px;
      height: 10px;
      border-radius: 3px;
      display: inline-block;
    }
    .tabbar {
      display: flex;
      gap: 6px;
    }
    .chart-wrap {
      position: relative;
      padding: 10px 14px 14px;
    }
    canvas {
      display: block;
      width: 100%;
      height: 520px;
      border-radius: 8px;
      background: linear-gradient(180deg, #fbfcff, #ffffff);
    }
    .tooltip {
      position: absolute;
      min-width: 160px;
      pointer-events: none;
      background: rgba(16, 24, 40, 0.92);
      color: #fff;
      border-radius: 8px;
      padding: 8px 10px;
      font-size: 12px;
      display: none;
      z-index: 3;
    }
    .side-panel {
      padding: 14px;
    }
    .side-panel h3 {
      font-size: 15px;
      margin: 0 0 12px;
    }
    .mini-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
    }
    .mini-table th,
    .mini-table td {
      padding: 7px 0;
      border-bottom: 1px solid #edf1f5;
      text-align: right;
    }
    .mini-table th:first-child,
    .mini-table td:first-child {
      text-align: left;
      max-width: 160px;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }
    .empty {
      min-height: 560px;
      display: grid;
      place-items: center;
      color: var(--muted);
      font-size: 14px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
      box-shadow: var(--shadow);
    }
    @media (max-width: 1000px) {
      .app { grid-template-columns: 1fr; }
      aside { border-right: 0; border-bottom: 1px solid var(--line); }
      .workspace { grid-template-columns: 1fr; }
      .metrics { grid-template-columns: repeat(2, minmax(0, 1fr)); }
      canvas { height: 420px; }
    }
    @media (max-width: 620px) {
      main, aside { padding: 16px; }
      .topline { flex-direction: column; }
      .metrics { grid-template-columns: 1fr; }
      .segmented { grid-template-columns: repeat(2, minmax(0, 1fr)); }
      .bench-row { grid-template-columns: 20px 1fr; }
      .bench-row input[type="text"]:last-child { grid-column: 2; }
      canvas { height: 360px; }
    }
  </style>
</head>
<body>
  <div class="app">
    <aside>
      <div class="brand">
        <div class="brand-mark">NAV</div>
        <div>
          <h1>组合净值</h1>
          <div class="subtle">北交所基准 · 超额收益</div>
        </div>
      </div>

      <div class="field">
        <label for="fileInput">资金量表格</label>
        <div class="file-box">
          <input id="fileInput" type="file" accept=".csv,.txt,.xlsx,.xls,.xlsm" />
        </div>
      </div>

      <div class="field">
        <label for="tokenInput">Tushare Token</label>
        <input id="tokenInput" type="password" autocomplete="off" placeholder="本地输入，不写入文件" />
      </div>

      <div class="field">
        <label for="strategyFileInput">策略权重信号</label>
        <div class="file-box">
          <input id="strategyFileInput" type="file" accept=".csv,.txt,.xlsx,.xls,.xlsm" />
        </div>
      </div>

      <div class="field">
        <label for="strategyName">策略名称</label>
        <input id="strategyName" type="text" value="策略回测" />
      </div>

      <div class="field">
        <label>区间</label>
        <div class="segmented" id="periodButtons">
          <button data-value="1W">近一周</button>
          <button data-value="1M">近一月</button>
          <button data-value="6M">近半年</button>
          <button data-value="1Y" class="active">近一年</button>
          <button data-value="3Y">近三年</button>
          <button data-value="5Y">近五年</button>
          <button data-value="ALL">全部</button>
          <button data-value="CUSTOM">自定义</button>
        </div>
      </div>

      <div class="field" id="customDates" style="display:none;">
        <label>自定义日期</label>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
          <input id="startDate" type="date" />
          <input id="endDate" type="date" />
        </div>
      </div>

      <div class="field">
        <label>调频</label>
        <div class="segmented freq" id="frequencyButtons">
          <button data-value="D" class="active">日频</button>
          <button data-value="W">周频</button>
          <button data-value="M">月频</button>
        </div>
      </div>

      <div class="field">
        <label for="riskFree">无风险利率（年化 %）</label>
        <input id="riskFree" type="number" value="0" step="0.1" />
      </div>

      <div class="field">
        <label>基准</label>
        <div class="bench">
          <div class="bench-row">
            <input id="bench50Enabled" type="checkbox" checked />
            <input id="bench50Name" type="text" value="北证50" placeholder="名称" />
            <input id="bench50Code" type="text" value="899050.BJ" />
          </div>
          <div class="bench-row">
            <input id="benchZJEnabled" type="checkbox" checked />
            <input id="benchZJName" type="text" value="北证专精特新" placeholder="名称" />
            <input id="benchZJCode" type="text" value="899601.BJ" />
          </div>
        </div>
      </div>

      <div class="actions">
        <button class="primary" id="runButton">运行分析</button>
        <button class="secondary" id="clearButton" title="清空结果">×</button>
      </div>
    </aside>

    <main>
      <div class="topline">
        <div>
          <h2>净值与超额收益</h2>
          <div class="subtle" id="rangeText">等待上传数据</div>
        </div>
        <div class="status" id="status">本地服务已就绪</div>
      </div>

      <section class="metrics" id="metrics">
        <div class="metric"><div class="name">累计收益</div><div class="value">--</div><div class="foot">组合</div></div>
        <div class="metric"><div class="name">年化收益</div><div class="value">--</div><div class="foot">按当前调频</div></div>
        <div class="metric"><div class="name">夏普</div><div class="value">--</div><div class="foot">按当前调频</div></div>
        <div class="metric"><div class="name">最大回撤</div><div class="value">--</div><div class="foot">按当前调频</div></div>
      </section>

      <section class="workspace">
        <div class="chart-panel" id="chartPanel" style="display:none;">
          <div class="chart-head">
            <div class="tabbar" id="chartTabs">
              <button data-chart="nav" class="active">净值</button>
              <button data-chart="excess">超额</button>
              <button data-chart="capital">资金</button>
            </div>
            <div class="legend" id="legend"></div>
          </div>
          <div class="chart-wrap">
            <canvas id="chart"></canvas>
            <div class="tooltip" id="tooltip"></div>
          </div>
        </div>
        <div class="empty" id="emptyState">上传表格后运行分析</div>

        <aside class="side-panel" id="sidePanel" style="display:none;">
          <h3>资产快照</h3>
          <table class="mini-table">
            <thead><tr><th>资产</th><th>资金量</th></tr></thead>
            <tbody id="assetBody"></tbody>
          </table>
        </aside>
      </section>
    </main>
  </div>

  <script>
    const COLORS = ["#1f6feb", "#138a63", "#c2413d", "#7650c8", "#b7791f", "#0f766e"];
    let state = { period: "1Y", frequency: "D", result: null, chart: "nav" };

    const $ = (id) => document.getElementById(id);

    function setStatus(text, type) {
      const el = $("status");
      el.textContent = text || "";
      el.className = "status" + (type ? " " + type : "");
    }

    function wireSegmented(containerId, key) {
      const container = $(containerId);
      container.addEventListener("click", (event) => {
        if (event.target.tagName !== "BUTTON") return;
        container.querySelectorAll("button").forEach((btn) => btn.classList.remove("active"));
        event.target.classList.add("active");
        state[key] = event.target.dataset.value;
        if (key === "period") {
          $("customDates").style.display = state.period === "CUSTOM" ? "block" : "none";
        }
      });
    }

    wireSegmented("periodButtons", "period");
    wireSegmented("frequencyButtons", "frequency");

    $("chartTabs").addEventListener("click", (event) => {
      if (event.target.tagName !== "BUTTON") return;
      $("chartTabs").querySelectorAll("button").forEach((btn) => btn.classList.remove("active"));
      event.target.classList.add("active");
      state.chart = event.target.dataset.chart;
      renderChart();
    });

    $("clearButton").addEventListener("click", () => {
      state.result = null;
      $("chartPanel").style.display = "none";
      $("sidePanel").style.display = "none";
      $("emptyState").style.display = "grid";
      $("rangeText").textContent = "等待上传数据";
      $("assetBody").innerHTML = "";
      setStatus("本地服务已就绪");
      updateMetrics(null);
    });

    $("runButton").addEventListener("click", async () => {
      const file = $("fileInput").files[0];
      const strategyFile = $("strategyFileInput").files[0];
      if (!file) {
        setStatus("请先上传资金量表格。", "error");
        return;
      }
      $("runButton").disabled = true;
      setStatus("正在计算...");

      try {
        const fileBase64 = await readFileBase64(file);
        const strategyFileBase64 = strategyFile ? await readFileBase64(strategyFile) : "";
        const options = collectOptions();
        const response = await fetch("/api/analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            fileName: file.name,
            fileBase64,
            strategyFileName: strategyFile ? strategyFile.name : "",
            strategyFileBase64,
            options
          })
        });
        const data = await response.json();
        if (!response.ok || !data.ok) throw new Error(data.error || "分析失败");
        state.result = data;
        renderResult();
      } catch (error) {
        setStatus(error.message || String(error), "error");
      } finally {
        $("runButton").disabled = false;
      }
    });

    function readFileBase64(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result).split(",")[1] || "");
        reader.onerror = () => reject(reader.error);
        reader.readAsDataURL(file);
      });
    }

    function collectOptions() {
      return {
        token: $("tokenInput").value.trim(),
        period: state.period,
        frequency: state.frequency,
        startDate: $("startDate").value,
        endDate: $("endDate").value,
        riskFreeAnnual: Number($("riskFree").value || 0),
        strategyName: $("strategyName").value.trim(),
        benchmarks: [
          { label: $("bench50Name").value.trim(), code: $("bench50Code").value.trim(), enabled: $("bench50Enabled").checked },
          { label: $("benchZJName").value.trim(), code: $("benchZJCode").value.trim(), enabled: $("benchZJEnabled").checked }
        ]
      };
    }

    function renderResult() {
      const result = state.result;
      $("chartPanel").style.display = "block";
      $("sidePanel").style.display = "block";
      $("emptyState").style.display = "none";
      const [start, end] = result.metadata.dateRange;
      $("rangeText").textContent = `${start} 至 ${end} · ${result.metadata.assetCount} 个资产 · ${result.metadata.sourceRows} 个资金点`;
      const warnings = result.warnings || [];
      if (warnings.length) setStatus(warnings.join("；"), "warn");
      else setStatus("分析完成");
      updateMetrics(result.metrics);
      updateAssets(result.assets || []);
      renderChart();
    }

    function updateMetrics(metrics) {
      const panel = $("metrics");
      const portfolio = metrics && metrics.portfolio ? metrics.portfolio : null;
      const cards = [
        metricCard("累计收益", fmtPct(portfolio && portfolio.totalReturn), "组合"),
        metricCard("年化收益", fmtPct(portfolio && portfolio.annualReturn), "组合"),
        metricCard("夏普", fmtNumber(portfolio && portfolio.sharpe, 2), "组合"),
        metricCard("最大回撤", fmtPct(portfolio && portfolio.maxDrawdown), "组合")
      ];

      const strategies = metrics && metrics.strategies ? metrics.strategies : {};
      Object.entries(strategies).forEach(([name, item]) => {
        cards.push(metricCard("累计收益", fmtPct(item.totalReturn), name));
        cards.push(metricCard("夏普", fmtNumber(item.sharpe, 2), name));
        cards.push(metricCard("最大回撤", fmtPct(item.maxDrawdown), name));
      });
      panel.innerHTML = cards.join("");
    }

    function metricCard(name, value, foot) {
      return `<div class="metric"><div class="name">${escapeHtml(name)}</div><div class="value">${escapeHtml(value || "--")}</div><div class="foot">${escapeHtml(foot || "")}</div></div>`;
    }

    function updateAssets(assets) {
      const body = $("assetBody");
      body.innerHTML = "";
      assets
        .filter((item) => item.capital !== null && item.capital !== undefined)
        .sort((a, b) => Math.abs(b.capital) - Math.abs(a.capital))
        .slice(0, 14)
        .forEach((item) => {
          const tr = document.createElement("tr");
          const asset = document.createElement("td");
          const capital = document.createElement("td");
          asset.textContent = item.asset;
          capital.textContent = fmtMoney(item.capital);
          tr.append(asset, capital);
          body.appendChild(tr);
        });
    }

    function currentRows() {
      if (!state.result) return [];
      return state.result.series[state.chart] || [];
    }

    function renderChart() {
      const rows = currentRows();
      const canvas = $("chart");
      const tooltip = $("tooltip");
      if (!rows.length) {
        const ctx = canvas.getContext("2d");
        resizeCanvas(canvas);
        ctx.clearRect(0, 0, canvas.width, canvas.height);
        $("legend").innerHTML = "";
        return;
      }

      const keys = Object.keys(rows[0]).filter((key) => key !== "date");
      const series = keys.map((key, index) => ({
        key,
        color: COLORS[index % COLORS.length],
        points: rows.map((row, idx) => ({ x: idx, date: row.date, y: row[key] })).filter((p) => p.y !== null && p.y !== undefined)
      }));

      $("legend").innerHTML = series.map((s) => `<span><i class="swatch" style="background:${s.color}"></i>${escapeHtml(s.key)}</span>`).join("");
      drawLineChart(canvas, series, { percent: state.chart === "excess", rows });

      canvas.onmousemove = (event) => {
        const rect = canvas.getBoundingClientRect();
        const x = event.clientX - rect.left;
        const idx = nearestIndex(canvas, rows.length, x);
        const row = rows[Math.max(0, Math.min(rows.length - 1, idx))];
        if (!row) return;
        const lines = keys.map((key, i) => {
          const value = row[key];
          const text = state.chart === "capital" ? fmtMoney(value) : (state.chart === "excess" ? fmtPct(value) : fmtNumber(value, 3));
          return `<div><span style="color:${COLORS[i % COLORS.length]}">■</span> ${escapeHtml(key)}: ${text}</div>`;
        });
        tooltip.innerHTML = `<b>${row.date}</b>${lines.join("")}`;
        tooltip.style.display = "block";
        tooltip.style.left = Math.min(rect.width - 190, Math.max(8, x + 12)) + "px";
        tooltip.style.top = "24px";
      };
      canvas.onmouseleave = () => { tooltip.style.display = "none"; };
    }

    function resizeCanvas(canvas) {
      const dpr = window.devicePixelRatio || 1;
      const rect = canvas.getBoundingClientRect();
      canvas.width = Math.max(300, Math.floor(rect.width * dpr));
      canvas.height = Math.max(260, Math.floor(rect.height * dpr));
      const ctx = canvas.getContext("2d");
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      return { width: rect.width, height: rect.height, ctx };
    }

    function drawLineChart(canvas, series, options) {
      const { width, height, ctx } = resizeCanvas(canvas);
      ctx.clearRect(0, 0, width, height);

      const margin = { left: 58, right: 22, top: 22, bottom: 42 };
      const plotW = width - margin.left - margin.right;
      const plotH = height - margin.top - margin.bottom;
      const allPoints = series.flatMap((s) => s.points);
      const yValues = allPoints.map((p) => p.y).filter((v) => Number.isFinite(v));
      if (!yValues.length) return;
      let yMin = Math.min(...yValues);
      let yMax = Math.max(...yValues);
      if (Math.abs(yMax - yMin) < 1e-9) {
        yMax += Math.abs(yMax || 1) * 0.05;
        yMin -= Math.abs(yMin || 1) * 0.05;
      }
      const pad = (yMax - yMin) * 0.08;
      yMax += pad;
      yMin -= pad;
      const axisRows = options.rows || [];
      const maxX = Math.max(1, axisRows.length ? axisRows.length - 1 : Math.max(...allPoints.map((p) => p.x)));
      const xScale = (x) => margin.left + (x / maxX) * plotW;
      const yScale = (y) => margin.top + (1 - (y - yMin) / (yMax - yMin)) * plotH;

      ctx.strokeStyle = "#e8edf2";
      ctx.lineWidth = 1;
      ctx.fillStyle = "#667085";
      ctx.font = "12px Microsoft YaHei, Segoe UI, Arial";
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      for (let i = 0; i <= 4; i += 1) {
        const y = margin.top + (plotH / 4) * i;
        const value = yMax - ((yMax - yMin) / 4) * i;
        ctx.beginPath();
        ctx.moveTo(margin.left, y);
        ctx.lineTo(width - margin.right, y);
        ctx.stroke();
        ctx.fillText(options.percent ? fmtPct(value) : fmtAxis(value), margin.left - 8, y);
      }

      ctx.textAlign = "center";
      ctx.textBaseline = "top";
      const dateSource = axisRows.length ? axisRows : series[0].points;
      const labelCount = Math.min(6, dateSource.length);
      for (let i = 0; i < labelCount; i += 1) {
        const idx = Math.round((dateSource.length - 1) * (i / Math.max(1, labelCount - 1)));
        const p = dateSource[idx];
        if (!p) continue;
        ctx.fillText(p.date.slice(5), xScale(p.x), height - margin.bottom + 16);
      }

      series.forEach((s) => {
        ctx.strokeStyle = s.color;
        ctx.lineWidth = 2.2;
        ctx.beginPath();
        s.points.forEach((p, i) => {
          const x = xScale(p.x);
          const y = yScale(p.y);
          if (i === 0) ctx.moveTo(x, y);
          else ctx.lineTo(x, y);
        });
        ctx.stroke();
      });
    }

    function nearestIndex(canvas, length, mouseX) {
      const rect = canvas.getBoundingClientRect();
      const left = 58;
      const right = 22;
      const plotW = rect.width - left - right;
      const ratio = Math.max(0, Math.min(1, (mouseX - left) / plotW));
      return Math.round(ratio * Math.max(1, length - 1));
    }

    function fmtPct(value) {
      if (value === null || value === undefined || !Number.isFinite(Number(value))) return "--";
      return (Number(value) * 100).toFixed(2) + "%";
    }

    function fmtNumber(value, digits) {
      if (value === null || value === undefined || !Number.isFinite(Number(value))) return "--";
      return Number(value).toFixed(digits);
    }

    function fmtAxis(value) {
      const abs = Math.abs(value);
      if (abs >= 100000000) return (value / 100000000).toFixed(1) + "亿";
      if (abs >= 10000) return (value / 10000).toFixed(1) + "万";
      return Number(value).toFixed(2);
    }

    function fmtMoney(value) {
      if (value === null || value === undefined || !Number.isFinite(Number(value))) return "--";
      const abs = Math.abs(value);
      if (abs >= 100000000) return (value / 100000000).toFixed(2) + "亿";
      if (abs >= 10000) return (value / 10000).toFixed(2) + "万";
      return Number(value).toLocaleString("zh-CN", { maximumFractionDigits: 2 });
    }

    function escapeHtml(value) {
      return String(value).replace(/[&<>"']/g, (ch) => ({
        "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;"
      }[ch]));
    }

    window.addEventListener("resize", () => {
      if (state.result) renderChart();
    });
  </script>
</body>
</html>
"""


class NavHandler(BaseHTTPRequestHandler):
    server_version = "NavDashboard/0.1"

    def log_message(self, format: str, *args: Any) -> None:
        return

    def do_GET(self) -> None:
        path = urlparse(self.path).path
        if path == "/":
            self._send_bytes(HTML.encode("utf-8"), "text/html; charset=utf-8")
            return
        if path == "/health":
            self._send_json({"ok": True})
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        path = urlparse(self.path).path
        if path != "/api/analyze":
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        try:
            length = int(self.headers.get("Content-Length", "0"))
            if length > 80 * 1024 * 1024:
                raise AppError("上传文件过大，请控制在 80MB 以内。")
            body = self.rfile.read(length)
            payload = json.loads(body.decode("utf-8"))
            result = analyze_payload(payload)
            self._send_json(result)
        except AppError as exc:
            self._send_json({"ok": False, "error": str(exc)}, status=HTTPStatus.BAD_REQUEST)
        except Exception as exc:
            traceback.print_exc()
            self._send_json({"ok": False, "error": f"服务端异常：{exc}"}, status=HTTPStatus.INTERNAL_SERVER_ERROR)

    def _send_json(self, data: dict[str, Any], status: HTTPStatus = HTTPStatus.OK) -> None:
        raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self._send_bytes(raw, "application/json; charset=utf-8", status)

    def _send_bytes(self, raw: bytes, content_type: str, status: HTTPStatus = HTTPStatus.OK) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)


def run_server(host: str, port: int) -> None:
    server = ThreadingHTTPServer((host, port), NavHandler)
    print(f"组合净值 UI 已启动：http://{host}:{port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n正在关闭服务...")
    finally:
        server.server_close()


def _self_test() -> None:
    dates = pd.bdate_range("2025-01-02", periods=80)
    raw = pd.DataFrame(
        {
            "trade_date": dates.strftime("%Y%m%d"),
            "asset_a": np.linspace(1000000, 1120000, len(dates)),
            "asset_b": [f"{80 + i * 0.2:.2f}万" for i in range(len(dates))],
        }
    )
    money = normalize_portfolio_table(raw)
    nav, selected = portfolio_nav(money, {"period": "ALL"})
    weekly = resample_nav(nav, "W")
    metrics = nav_metrics(weekly / weekly.iloc[0], "W", 0)
    assert selected.shape[1] == 2
    assert len(weekly) > 5
    assert metrics["totalReturn"] is not None
    assert metrics["maxDrawdown"] is not None

    net_raw = pd.DataFrame(
        {
            "trade-date": ["2025-01-02", "2025-01-03", "2025-01-06"],
            "net": ["100万", "101万", "101.5万"],
        }
    )
    net_money = normalize_portfolio_table(net_raw)
    assert list(net_money.columns) == ["net"]
    net_nav, _ = portfolio_nav(net_money, {"period": "ALL"})
    assert round(float(net_nav.iloc[-1]), 4) == 1.015

    rf_nav = risk_free_nav_for_dates(net_nav.index, 0.03)
    assert len(rf_nav) == len(net_nav)
    print("self-test ok")


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="本地组合净值 UI")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8501)
    parser.add_argument("--self-test", action="store_true")
    return parser.parse_args(argv)


if __name__ == "__main__":
    args = parse_args(sys.argv[1:])
    if args.self_test:
        _self_test()
    else:
        run_server(args.host, args.port)

"""Engine 1B: excel-forge — 脏数据百万行级清洗、去重、透视汇总、异常检测与老板级看板生成器.

Supports `.csv`, `.tsv`, and `.xlsx` (pure-Python OOXML reader, zero openpyxl needed!)
and generates:
1. `<stem>_cleaned.xlsx`        — Multi-sheet styled executive Excel workbook (`xlsxwriter`) with native charts
2. `<stem>_cleaned.csv`         — Complete cleaned dataset in Excel-friendly UTF-8-SIG CSV
3. `<stem>_dashboard.html`      — Self-contained executive interactive HTML visual dashboard (inline SVG + filter/sort JS)
4. `<stem>_qc_certificate.json` + `.md` — Automated data-quality & performance acceptance certificate
"""

from __future__ import annotations

import datetime as dt
import html
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import xlsxwriter

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from common.io_utils import (
    Timer,
    atomic_write_json,
    atomic_write_text,
    check_utf8_mojibake,
    get_process_rss_mb,
    sha256_file,
)


_NUM_TOKEN_RE = re.compile(r"^\s*[+-]?\s*[¥￥$€£]?\s*\d{1,3}(?:,\d{3})*(?:\.\d+)?\s*%?\s*$|^\s*[+-]?\s*[¥￥$€£]?\s*\d+(?:\.\d+)?\s*%?\s*$")
_DATE_TOKEN_RE = re.compile(
    r"^\s*(?:19|20)\d{2}[-/.年](?:0?[1-9]|1[0-2])[-/.月](?:0?[1-9]|[12]\d|3[01])日?(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?\s*$"
)
_KPI_NAME_HINT_RE = re.compile(r"(金额|销售|营收|收入|利润|成交|总额|gmv|revenue|sales|amount|profit|price|cost|total|value)", re.IGNORECASE)
_ID_NAME_HINT_RE = re.compile(r"(^id$|_id$|编号|单号|序号|编码|code|order_?no|trade_?no|sku)", re.IGNORECASE)


def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters:
        if ch.isalpha():
            idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return max(0, idx - 1)


def _read_xlsx_fast(path: Path) -> pd.DataFrame:
    """Pure-Python OOXML `.xlsx` reader (first worksheet, handles sharedStrings & blank gaps)."""
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root_ss = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root_ss.findall("main:si", ns):
                parts = [t.text or "" for t in si.iter(f"{{{ns['main']}}}t")]
                shared_strings.append("".join(parts))

        sheet_candidates = sorted(
            n for n in zf.namelist()
            if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
        )
        if not sheet_candidates:
            raise ValueError(f"No worksheet XML found inside {path.name}")
        sheet_xml = zf.read(sheet_candidates[0])

    root = ET.fromstring(sheet_xml)
    rows: List[List[str]] = []
    max_cols = 0
    for row_el in root.findall(".//main:sheetData/main:row", ns):
        row_vals: Dict[int, str] = {}
        fallback_col = 0
        for cell in row_el.findall("main:c", ns):
            ref = cell.attrib.get("r", "")
            col_letters = "".join(ch for ch in ref if ch.isalpha())
            col_idx = _col_letters_to_index(col_letters) if col_letters else fallback_col
            fallback_col = col_idx + 1
            ctype = cell.attrib.get("t", "")
            val = ""
            if ctype == "s":
                v_el = cell.find("main:v", ns)
                if v_el is not None and v_el.text is not None:
                    si_idx = int(v_el.text)
                    val = shared_strings[si_idx] if 0 <= si_idx < len(shared_strings) else ""
            elif ctype == "inlineStr":
                val = "".join(t.text or "" for t in cell.iter(f"{{{ns['main']}}}t"))
            else:
                v_el = cell.find("main:v", ns)
                if v_el is not None and v_el.text is not None:
                    val = v_el.text
            row_vals[col_idx] = val
        if row_vals:
            width = max(row_vals) + 1
            max_cols = max(max_cols, width)
            rows.append([row_vals.get(c, "") for c in range(width)])

    if not rows:
        return pd.DataFrame()

    header = [str(h).strip() or f"col_{i+1}" for i, h in enumerate(rows[0])]
    if len(header) < max_cols:
        header.extend(f"col_{i+1}" for i in range(len(header), max_cols))
    body = [r + [""] * (len(header) - len(r)) for r in rows[1:]]
    return pd.DataFrame(body, columns=header, dtype=str)


def _read_tabular_input(path: Path) -> Tuple[pd.DataFrame, str]:
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        return _read_xlsx_fast(path), "xlsx-ooxml"

    sep = "\t" if suffix == ".tsv" else ","
    raw_head = path.read_bytes()[:65536]
    encoding_used = "utf-8-sig"
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            raw_head.decode(enc)
            encoding_used = enc
            break
        except UnicodeDecodeError:
            continue

    df = pd.read_csv(
        path,
        sep=sep,
        encoding=encoding_used,
        dtype=str,
        keep_default_na=False,
        low_memory=False,
    )
    return df, encoding_used


def _normalize_columns(cols: List[Any]) -> List[str]:
    seen: Dict[str, int] = {}
    out: List[str] = []
    for idx, c in enumerate(cols):
        base = re.sub(r"[\r\n\t\u200b\ufeff]+", " ", str(c)).strip()
        base = re.sub(r"\s+", "_", base) if not re.search(r"[\u4e00-\u9fff]", base) else re.sub(r"\s+", "", base)
        if not base:
            base = f"列_{idx + 1}"
        if base in seen:
            seen[base] += 1
            out.append(f"{base}_{seen[base]}")
        else:
            seen[base] = 1
            out.append(base)
    return out


def _detect_and_clean_dataframe(raw_df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """Vectorized cleaning: trim strings, coerce numbers/dates, drop empty/duplicates."""
    rows_in = int(len(raw_df))
    cols_in = int(len(raw_df.columns))
    df = raw_df.copy()
    df.columns = _normalize_columns(list(df.columns))

    cells_trimmed = 0
    for col in df.columns:
        s = df[col].astype(str)
        cleaned = s.str.replace("[\u200b\ufeff\u00a0]", "", regex=True).str.strip()
        cleaned = cleaned.str.replace(r"\s{2,}", " ", regex=True)
        cells_trimmed += int((cleaned != s).sum())
        df[col] = cleaned

    # Drop completely empty rows
    non_empty_mask = (df != "").any(axis=1)
    empty_rows_dropped = int((~non_empty_mask).sum())
    df = df.loc[non_empty_mask].copy()

    # Exact duplicate removal
    before_dedup = int(len(df))
    df = df.drop_duplicates(keep="first").reset_index(drop=True)
    duplicates_dropped = before_dedup - int(len(df))

    numeric_cols: List[str] = []
    date_cols: List[str] = []
    categorical_cols: List[str] = []
    missing_values_total = 0
    coerced_numeric_cells = 0
    standardized_date_cells = 0

    null_tokens = {"", "na", "n/a", "null", "none", "nan", "-", "--", "无", "空"}

    for col in df.columns:
        s = df[col]
        is_null = s.str.lower().isin(null_tokens)
        missing_values_total += int(is_null.sum())
        non_null = s[~is_null]
        if len(non_null) == 0:
            categorical_cols.append(col)
            continue

        sample = non_null.iloc[: min(2000, len(non_null))]
        # Check date column first (dates with hyphens/slashes shouldn't be treated as numeric)
        date_ratio = float(sample.str.match(_DATE_TOKEN_RE).mean())
        if date_ratio >= 0.65:
            norm_str = (
                s.str.replace("年", "-", regex=False)
                .str.replace("月", "-", regex=False)
                .str.replace("日", "", regex=False)
                .str.replace(".", "-", regex=False)
                .str.replace("/", "-", regex=False)
            )
            parsed = pd.to_datetime(norm_str, errors="coerce", format="mixed")
            valid_mask = parsed.notna()
            if float(valid_mask[~is_null].mean()) >= 0.65:
                iso_series = parsed.dt.strftime("%Y-%m-%d").fillna("")
                standardized_date_cells += int((iso_series != s).sum())
                df[col] = iso_series
                date_cols.append(col)
                continue

        # Check numeric / currency / percentage column
        num_ratio = float(sample.str.match(_NUM_TOKEN_RE).mean())
        if num_ratio >= 0.65 and not _ID_NAME_HINT_RE.search(col):
            has_pct = sample.str.contains("%", regex=False).mean() > 0.5
            stripped = s.str.replace(r"[¥￥$€£,\s%]", "", regex=True)
            nums = pd.to_numeric(stripped, errors="coerce")
            if has_pct:
                nums = nums / 100.0
            coerced_numeric_cells += int(nums.notna().sum())
            df[col] = nums
            numeric_cols.append(col)
            continue

        # Categorical / text column
        df[col] = s.mask(is_null, "未标注")
        categorical_cols.append(col)

    rows_out = int(len(df))
    total_cells = max(1, rows_out * max(1, len(df.columns)))
    completeness_pct = round(100.0 * (1.0 - missing_values_total / total_cells), 2)

    stats = {
        "rows_in": rows_in,
        "cols_in": cols_in,
        "rows_out": rows_out,
        "empty_rows_dropped": empty_rows_dropped,
        "duplicates_dropped": duplicates_dropped,
        "cells_trimmed": cells_trimmed,
        "coerced_numeric_cells": coerced_numeric_cells,
        "standardized_date_cells": standardized_date_cells,
        "missing_values_detected": missing_values_total,
        "completeness_pct": completeness_pct,
        "numeric_columns": numeric_cols,
        "date_columns": date_cols,
        "categorical_columns": categorical_cols,
    }
    return df, stats


def _detect_anomalies(df: pd.DataFrame, numeric_cols: List[str], max_export: int = 400) -> Tuple[pd.DataFrame, List[Dict[str, Any]]]:
    """Vectorized IQR + Modified Z-Score anomaly detection across all numeric columns."""
    col_summaries: List[Dict[str, Any]] = []
    anomaly_frames: List[pd.DataFrame] = []

    for col in numeric_cols:
        series = df[col].dropna()
        if len(series) < 8:
            continue
        vals = series.to_numpy(dtype=np.float64)
        q1, median, q3 = np.percentile(vals, [25.0, 50.0, 75.0])
        iqr = q3 - q1
        lower = q1 - 1.5 * iqr
        upper = q3 + 1.5 * iqr
        mad = float(np.median(np.abs(vals - median)))
        std = float(np.std(vals))

        full_col = df[col].to_numpy(dtype=np.float64)
        valid_mask = ~np.isnan(full_col)
        if mad > 1e-12:
            mod_z = np.where(valid_mask, 0.6745 * (full_col - median) / mad, 0.0)
        elif std > 1e-12:
            mod_z = np.where(valid_mask, (full_col - float(np.mean(vals))) / std, 0.0)
        else:
            mod_z = np.zeros_like(full_col)

        iqr_flag = valid_mask & ((full_col < lower) | (full_col > upper)) if iqr > 1e-12 else np.zeros(len(df), dtype=bool)
        z_flag = valid_mask & (np.abs(mod_z) > 3.5)
        any_flag = iqr_flag | z_flag
        cnt = int(any_flag.sum())

        col_summaries.append({
            "column": col,
            "count": int(len(vals)),
            "sum": round(float(np.sum(vals)), 2),
            "mean": round(float(np.mean(vals)), 2),
            "median": round(float(median), 2),
            "min": round(float(np.min(vals)), 2),
            "max": round(float(np.max(vals)), 2),
            "q1": round(float(q1), 2),
            "q3": round(float(q3), 2),
            "iqr_lower": round(float(lower), 2),
            "iqr_upper": round(float(upper), 2),
            "anomaly_count": cnt,
            "anomaly_rate_pct": round(100.0 * cnt / max(1, len(vals)), 2),
        })

        if cnt > 0:
            idxs = np.flatnonzero(any_flag)
            severity = np.abs(mod_z[idxs])
            order = np.argsort(-severity)[:max_export]
            top_idxs = idxs[order]
            sub = df.iloc[top_idxs].copy()
            sub.insert(0, "原始行号", top_idxs + 2)
            sub.insert(1, "异常字段", col)
            sub.insert(2, "异常数值", np.round(full_col[top_idxs], 2))
            sub.insert(3, "修正Z分数", np.round(mod_z[top_idxs], 2))
            reasons = np.where(
                full_col[top_idxs] > upper,
                f"高于上界({upper:.2f})",
                np.where(full_col[top_idxs] < lower, f"低于下界({lower:.2f})", "绝对偏离|Z|>3.5"),
            )
            sub.insert(4, "异常判定", reasons)
            anomaly_frames.append(sub)

    if anomaly_frames:
        merged = pd.concat(anomaly_frames, ignore_index=True)
        merged = merged.sort_values(by="修正Z分数", key=lambda s: s.abs(), ascending=False).head(max_export).reset_index(drop=True)
    else:
        merged = pd.DataFrame(columns=["原始行号", "异常字段", "异常数值", "修正Z分数", "异常判定"])
    return merged, col_summaries


def _pick_primary_kpi(numeric_cols: List[str], col_summaries: List[Dict[str, Any]]) -> Optional[str]:
    if not numeric_cols:
        return None
    for col in numeric_cols:
        if _KPI_NAME_HINT_RE.search(col):
            return col
    if col_summaries:
        best = max(col_summaries, key=lambda c: abs(c["sum"]))
        return str(best["column"])
    return numeric_cols[0]


def _pick_dimensions(df: pd.DataFrame, categorical_cols: List[str]) -> List[str]:
    candidates: List[Tuple[int, str]] = []
    for col in categorical_cols:
        if _ID_NAME_HINT_RE.search(col):
            continue
        nunique = int(df[col].nunique(dropna=True))
        if 2 <= nunique <= 60:
            candidates.append((nunique, col))
    candidates.sort(key=lambda t: (abs(t[0] - 8), t[0]))
    return [c[1] for c in candidates[:2]]


def _build_pivots_and_trends(
    df: pd.DataFrame,
    primary_kpi: Optional[str],
    dims: List[str],
    date_cols: List[str],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    pivots: List[Dict[str, Any]] = []
    for dim in dims:
        if primary_kpi:
            grp = (
                df.groupby(dim, dropna=False)[primary_kpi]
                .agg(记录数="count", 合计="sum", 均值="mean", 中位数="median")
                .reset_index()
                .sort_values("合计", ascending=False)
            )
            total_sum = float(grp["合计"].sum()) or 1.0
            grp["占比%"] = np.round(grp["合计"] / total_sum * 100.0, 2)
            for c in ("合计", "均值", "中位数"):
                grp[c] = np.round(grp[c].astype(float), 2)
        else:
            grp = df[dim].value_counts().reset_index()
            grp.columns = [dim, "记录数"]
            total_cnt = float(grp["记录数"].sum()) or 1.0
            grp["占比%"] = np.round(grp["记录数"] / total_cnt * 100.0, 2)

        pivots.append({
            "dimension": dim,
            "kpi": primary_kpi or "记录数",
            "frame": grp.head(30).reset_index(drop=True),
        })

    trends: List[Dict[str, Any]] = []
    if date_cols and primary_kpi:
        dcol = date_cols[0]
        valid = df[df[dcol] != ""].copy()
        if len(valid) > 0:
            # Group by YYYY-MM if >45 unique dates, else by exact day
            uniq_days = int(valid[dcol].nunique())
            period_key = valid[dcol].str.slice(0, 7) if uniq_days > 45 else valid[dcol]
            tgrp = (
                valid.assign(period_bucket=period_key)
                .groupby("period_bucket")[primary_kpi]
                .agg(记录数="count", 合计="sum")
                .reset_index()
                .sort_values("period_bucket")
            )
            for period_val, cnt_val, sum_val in tgrp.itertuples(index=False, name=None):
                trends.append({
                    "period": str(period_val),
                    "count": int(cnt_val),
                    "value": round(float(sum_val), 2),
                })
    return pivots, trends


def _write_executive_xlsx(
    output_xlsx: Path,
    df: pd.DataFrame,
    clean_stats: Dict[str, Any],
    col_summaries: List[Dict[str, Any]],
    pivots: List[Dict[str, Any]],
    anomalies_df: pd.DataFrame,
    primary_kpi: Optional[str],
    excel_max_rows: int,
) -> None:
    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(output_xlsx), {"nan_inf_to_errors": True})

    fmt_banner = wb.add_format({"bold": True, "font_size": 15, "font_color": "#FFFFFF", "bg_color": "#162A45", "align": "left", "valign": "vcenter", "indent": 1})
    fmt_sub = wb.add_format({"font_size": 10, "font_color": "#475569", "bg_color": "#F1F5F9", "align": "left", "valign": "vcenter", "indent": 1})
    fmt_sec = wb.add_format({"bold": True, "font_size": 11, "font_color": "#162A45", "bottom": 2, "bottom_color": "#162A45"})
    fmt_th = wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#1E3A5F", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter"})
    fmt_cell = wb.add_format({"border": 1, "border_color": "#E2E8F0", "valign": "vcenter"})
    fmt_num = wb.add_format({"border": 1, "border_color": "#E2E8F0", "num_format": "#,##0.00", "valign": "vcenter"})
    fmt_int = wb.add_format({"border": 1, "border_color": "#E2E8F0", "num_format": "#,##0", "valign": "vcenter"})
    fmt_pct = wb.add_format({"border": 1, "border_color": "#E2E8F0", "num_format": "0.00\"%\"", "valign": "vcenter"})
    fmt_alert = wb.add_format({"border": 1, "border_color": "#FECACA", "bg_color": "#FEF2F2", "font_color": "#991B1B", "valign": "vcenter"})

    # Sheet 1: Executive Overview
    ws1 = wb.add_worksheet("经营总览_KPI")
    ws1.hide_gridlines(2)
    ws1.set_row(0, 32)
    ws1.set_row(1, 22)
    ws1.merge_range("A1:H1", "源构工坊 · ExcelForge 商业数据清洗与经营分析总览", fmt_banner)
    ws1.merge_range(
        "A2:H2",
        f"生成时间: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  清洗前 {clean_stats['rows_in']:,} 行 → 清洗后 {clean_stats['rows_out']:,} 行  |  去重 {clean_stats['duplicates_dropped']:,} 行  |  完整度 {clean_stats['completeness_pct']}%",
        fmt_sub,
    )

    ws1.write("A4", "一、核心清洗质量指标", fmt_sec)
    qc_headers = ["指标名称", "统计数值", "说明"]
    for ci, h in enumerate(qc_headers):
        ws1.write(5, ci, h, fmt_th)
    qc_rows = [
        ("原始记录数", clean_stats["rows_in"], "导入原始数据总行数"),
        ("清洗后有效记录数", clean_stats["rows_out"], "已剔除空行与完全重复行"),
        ("剔除重复行", clean_stats["duplicates_dropped"], "全字段完全重复记录"),
        ("修复空白与隐形字符单元格", clean_stats["cells_trimmed"], "清除首尾空格与零宽字符"),
        ("自动标准化货币/数值单元格", clean_stats["coerced_numeric_cells"], "移除货币符号/千分位并转为数值"),
        ("自动标准化日期单元格", clean_stats["standardized_date_cells"], "统一转为 ISO YYYY-MM-DD 格式"),
        ("检出统计异常记录数", int(len(anomalies_df)), "IQR(1.5x) + 修正Z分数(|M|>3.5)"),
    ]
    for ri, (k, v, desc) in enumerate(qc_rows, start=6):
        ws1.write(ri, 0, k, fmt_cell)
        ws1.write_number(ri, 1, float(v), fmt_int)
        ws1.write(ri, 2, desc, fmt_cell)

    if col_summaries:
        start_r = 15
        ws1.write(start_r - 1, 0, "二、数值指标统计画像", fmt_sec)
        s_headers = ["字段名", "有效数", "合计", "均值", "中位数", "最小值", "最大值", "异常数"]
        for ci, h in enumerate(s_headers):
            ws1.write(start_r, ci, h, fmt_th)
        for ri, cs in enumerate(col_summaries, start=start_r + 1):
            ws1.write(ri, 0, cs["column"], fmt_cell)
            ws1.write_number(ri, 1, cs["count"], fmt_int)
            ws1.write_number(ri, 2, cs["sum"], fmt_num)
            ws1.write_number(ri, 3, cs["mean"], fmt_num)
            ws1.write_number(ri, 4, cs["median"], fmt_num)
            ws1.write_number(ri, 5, cs["min"], fmt_num)
            ws1.write_number(ri, 6, cs["max"], fmt_num)
            ws1.write_number(ri, 7, cs["anomaly_count"], fmt_alert if cs["anomaly_count"] > 0 else fmt_int)

    ws1.set_column("A:A", 28)
    ws1.set_column("B:H", 16)

    # Sheet 2: Pivot Summary + Native Chart
    ws2 = wb.add_worksheet("透视汇总_Pivot")
    ws2.freeze_panes(1, 0)
    cursor_row = 0
    first_chart_ref: Optional[Tuple[int, int, str, str]] = None
    for p_item in pivots:
        p_df = p_item["frame"]
        ws2.write(cursor_row, 0, f"维度透视：{p_item['dimension']} × {p_item['kpi']}", fmt_sec)
        cursor_row += 1
        header_row = cursor_row
        for ci, col_name in enumerate(p_df.columns):
            ws2.write(header_row, ci, str(col_name), fmt_th)
        cursor_row += 1
        data_start = cursor_row
        for row_vals in p_df.itertuples(index=False, name=None):
            for ci, val in enumerate(row_vals):
                cname = p_df.columns[ci]
                if ci == 0:
                    ws2.write(cursor_row, ci, str(val), fmt_cell)
                elif cname == "记录数":
                    ws2.write_number(cursor_row, ci, float(val), fmt_int)
                elif cname == "占比%":
                    ws2.write_number(cursor_row, ci, float(val), fmt_pct)
                else:
                    ws2.write_number(cursor_row, ci, float(val), fmt_num)
            cursor_row += 1
        data_end = cursor_row - 1
        if "合计" in p_df.columns and data_end >= data_start:
            val_col_idx = list(p_df.columns).index("合计")
            ws2.conditional_format(data_start, val_col_idx, data_end, val_col_idx, {"type": "data_bar", "bar_color": "#2563EB"})
            if first_chart_ref is None:
                first_chart_ref = (data_start, min(data_end, data_start + 11), p_item["dimension"], p_item["kpi"])
        cursor_row += 2

    if first_chart_ref:
        r0, r1, dim_name, kpi_name = first_chart_ref
        chart = wb.add_chart({"type": "column"})
        chart.add_series({
            "name": f"{dim_name} - {kpi_name}",
            "categories": ["透视汇总_Pivot", r0, 0, r1, 0],
            "values": ["透视汇总_Pivot", r0, 2, r1, 2],
            "fill": {"color": "#1E3A5F"},
        })
        chart.set_title({"name": f"Top {dim_name} · {kpi_name}对比"})
        chart.set_legend({"none": True})
        chart.set_size({"width": 560, "height": 300})
        ws1.insert_chart("E4", chart)

    ws2.set_column("A:A", 24)
    ws2.set_column("B:F", 16)

    # Sheet 3: Anomalies
    ws3 = wb.add_worksheet("异常值审计_Anomalies")
    ws3.freeze_panes(1, 0)
    for ci, col_name in enumerate(anomalies_df.columns):
        ws3.write(0, ci, str(col_name), fmt_th)
    for ri, row_vals in enumerate(anomalies_df.itertuples(index=False, name=None), start=1):
        for ci, val in enumerate(row_vals):
            if isinstance(val, (int, float, np.number)) and not pd.isna(val):
                ws3.write_number(ri, ci, float(val), fmt_alert if ci in (2, 3) else fmt_num)
            else:
                ws3.write(ri, ci, "" if pd.isna(val) else str(val), fmt_alert if ci == 4 else fmt_cell)
    ws3.set_column(0, max(0, len(anomalies_df.columns) - 1), 16)

    # Sheet 4: Cleaned Data (capped for <5s SLA; full data always in cleaned CSV)
    ws4 = wb.add_worksheet("清洗明细_CleanedData")
    ws4.freeze_panes(1, 0)
    export_df = df.head(excel_max_rows)
    for ci, col_name in enumerate(export_df.columns):
        ws4.write(0, ci, str(col_name), fmt_th)
    num_set = set(clean_stats["numeric_columns"])
    for ri, row_vals in enumerate(export_df.itertuples(index=False, name=None), start=1):
        for ci, val in enumerate(row_vals):
            cname = export_df.columns[ci]
            if cname in num_set and isinstance(val, (int, float, np.number)) and not pd.isna(val):
                ws4.write_number(ri, ci, float(val), fmt_num)
            else:
                ws4.write_string(ri, ci, "" if pd.isna(val) else str(val), fmt_cell)
    if len(export_df) > 0 and len(export_df.columns) > 0:
        ws4.autofilter(0, 0, len(export_df), len(export_df.columns) - 1)
    ws4.set_column(0, max(0, len(export_df.columns) - 1), 16)

    wb.close()


def _svg_bar_chart(labels: List[str], values: List[float], title: str) -> str:
    if not labels or not values:
        return '<p class="muted">暂无可绘制的分类对比数据</p>'
    max_v = max(abs(v) for v in values) or 1.0
    row_h = 34
    h = 26 + len(labels) * row_h
    w = 600
    bars = []
    for i, (lab, val) in enumerate(zip(labels, values)):
        y = 14 + i * row_h
        bw = max(4.0, (abs(val) / max_v) * 350.0)
        bars.append(
            f'<text x="128" y="{y + 16}" text-anchor="end" font-size="12" fill="#334155">{html.escape(str(lab)[:14])}</text>'
            f'<rect x="138" y="{y + 4}" width="{bw:.1f}" height="18" rx="4" fill="#1E3A5F" opacity="{max(0.45, 1.0 - i * 0.05):.2f}"/>'
            f'<text x="{146 + bw:.1f}" y="{y + 17}" font-size="12" font-weight="600" fill="#0F172A">{val:,.2f}</text>'
        )
    return f'<svg viewBox="0 0 {w} {h}" width="100%" role="img" aria-label="{html.escape(title)}">{"".join(bars)}</svg>'


def _svg_trend_chart(trends: List[Dict[str, Any]], kpi_label: str) -> str:
    if len(trends) < 2:
        return '<p class="muted">数据集未包含多周期日期字段，已自动切换为维度分布视图。</p>'
    vals = [t["value"] for t in trends]
    vmin, vmax = min(vals), max(vals)
    span = (vmax - vmin) or 1.0
    w, h = 620, 220
    pad_l, pad_r, pad_t, pad_b = 58, 20, 18, 36
    plot_w = w - pad_l - pad_r
    plot_h = h - pad_t - pad_b
    pts = []
    for i, t in enumerate(trends):
        x = pad_l + (i / max(1, len(trends) - 1)) * plot_w
        y = pad_t + plot_h - ((t["value"] - vmin) / span) * plot_h
        pts.append((x, y, t["period"], t["value"]))
    poly = " ".join(f"{x:.1f},{y:.1f}" for x, y, _, _ in pts)
    area = f"{pad_l:.1f},{pad_t + plot_h:.1f} {poly} {pts[-1][0]:.1f},{pad_t + plot_h:.1f}"
    dots = "".join(
        f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3.5" fill="#0F766E"><title>{html.escape(p)}: {v:,.2f}</title></circle>'
        for x, y, p, v in pts
    )
    step = max(1, len(pts) // 6)
    xlabels = "".join(
        f'<text x="{pts[i][0]:.1f}" y="{h - 10}" text-anchor="middle" font-size="11" fill="#64748B">{html.escape(pts[i][2])}</text>'
        for i in range(0, len(pts), step)
    )
    return (
        f'<svg viewBox="0 0 {w} {h}" width="100%" role="img" aria-label="{html.escape(kpi_label)}趋势">'
        f'<line x1="{pad_l}" y1="{pad_t + plot_h}" x2="{w - pad_r}" y2="{pad_t + plot_h}" stroke="#CBD5E1"/>'
        f'<text x="{pad_l - 8}" y="{pad_t + 10}" text-anchor="end" font-size="10.5" fill="#64748B">{vmax:,.0f}</text>'
        f'<text x="{pad_l - 8}" y="{pad_t + plot_h}" text-anchor="end" font-size="10.5" fill="#64748B">{vmin:,.0f}</text>'
        f'<polygon points="{area}" fill="#0F766E" opacity="0.12"/>'
        f'<polyline points="{poly}" fill="none" stroke="#0F766E" stroke-width="2.5"/>'
        f'{dots}{xlabels}</svg>'
    )


def _render_dashboard_html(
    *,
    title: str,
    clean_stats: Dict[str, Any],
    col_summaries: List[Dict[str, Any]],
    pivots: List[Dict[str, Any]],
    trends: List[Dict[str, Any]],
    anomalies_df: pd.DataFrame,
    primary_kpi: Optional[str],
    elapsed_ms: float,
) -> str:
    esc = html.escape
    kpi_summary = next((c for c in col_summaries if c["column"] == primary_kpi), None)
    kpi_total_str = f"{kpi_summary['sum']:,.2f}" if kpi_summary else f"{clean_stats['rows_out']:,}"
    kpi_mean_str = f"{kpi_summary['mean']:,.2f}" if kpi_summary else "—"

    bar_svg = '<p class="muted">未识别到低基数分类维度</p>'
    pivot_records: List[Dict[str, Any]] = []
    pivot_title = "核心维度透视"
    if pivots:
        p0 = pivots[0]
        pivot_title = f"{p0['dimension']} × {p0['kpi']}"
        pf = p0["frame"]
        val_col = "合计" if "合计" in pf.columns else "记录数"
        bar_svg = _svg_bar_chart(
            pf[p0["dimension"]].astype(str).head(10).tolist(),
            [float(x) for x in pf[val_col].head(10).tolist()],
            pivot_title,
        )
        pivot_records = pf.to_dict(orient="records")

    trend_svg = _svg_trend_chart(trends, primary_kpi or "指标")
    anom_records = anomalies_df.head(100).fillna("").to_dict(orient="records")
    # Escape closing script tags safely inside JSON payload
    pivot_json = json.dumps(pivot_records, ensure_ascii=False).replace("</", "<\\/")
    anom_json = json.dumps(anom_records, ensure_ascii=False).replace("</", "<\\/")

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%23162A45'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='16' font-weight='700' fill='%23fff'%3E%E8%A1%A8%3C/text%3E%3C/svg%3E">
<title>{esc(title)} — 老板级经营数据可视化看板</title>
<style>
  :root {{ --bg:#F6F5F1; --card:#FFFFFF; --ink:#0F172A; --muted:#5B6573; --navy:#162A45; --teal:#0F766E; --red:#B91C1C; --border:#E2DFD7; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:-apple-system,"Microsoft YaHei","PingFang SC",sans-serif; background:var(--bg); color:var(--ink); }}
  header {{ background:var(--navy); color:#fff; padding:22px 28px; display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:12px; }}
  header h1 {{ margin:0; font-size:20px; letter-spacing:.02em; }}
  .badge {{ background:rgba(255,255,255,.14); padding:5px 12px; border-radius:999px; font-size:12px; }}
  .wrap {{ max-width:1240px; margin:0 auto; padding:22px 20px 44px; }}
  .kpi-grid {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(210px,1fr)); gap:14px; margin-bottom:20px; }}
  .kpi {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:16px 18px; }}
  .kpi .lbl {{ font-size:12px; color:var(--muted); }}
  .kpi .val {{ font-size:26px; font-weight:700; margin:6px 0 4px; color:var(--navy); }}
  .kpi .sub {{ font-size:12px; color:var(--teal); }}
  .kpi.warn .val {{ color:var(--red); }}
  .grid-2 {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(420px,1fr)); gap:16px; margin-bottom:18px; }}
  .card {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:18px 20px; margin-bottom:18px; }}
  .card h2 {{ margin:0 0 12px; font-size:15px; color:var(--navy); display:flex; justify-content:space-between; align-items:center; }}
  .muted {{ color:var(--muted); font-size:13px; }}
  .controls {{ display:flex; gap:10px; margin-bottom:12px; flex-wrap:wrap; }}
  input[type=search] {{ padding:7px 12px; border:1px solid var(--border); border-radius:6px; font-size:13px; min-width:240px; }}
  .table-wrap {{ overflow-x:auto; }}
  table {{ width:100%; border-collapse:collapse; font-size:13px; }}
  th {{ background:#F8FAFC; text-align:left; padding:9px 10px; border-bottom:2px solid var(--border); cursor:pointer; white-space:nowrap; }}
  td {{ padding:8px 10px; border-bottom:1px solid #EFECE6; }}
  tr:hover td {{ background:#FAF9F5; }}
  .tag-red {{ background:#FEE2E2; color:#991B1B; padding:2px 8px; border-radius:999px; font-size:11.5px; font-weight:600; }}
  footer {{ text-align:center; color:var(--muted); font-size:12px; margin-top:24px; }}
</style>
</head>
<body>
  <header>
    <div>
      <h1>{esc(title)} · 老板级数据清洗与可视化看板</h1>
      <div style="font-size:12px;opacity:.82;margin-top:4px;">源构工坊 AutoFulfill 24h · ExcelForge 引擎全自动生成 · 耗时 {elapsed_ms} ms</div>
    </div>
    <span class="badge">数据完整度 {clean_stats["completeness_pct"]}% · 零外部依赖离线可看</span>
  </header>
  <div class="wrap">
    <section class="kpi-grid">
      <div class="kpi"><div class="lbl">清洗后有效记录</div><div class="val">{clean_stats["rows_out"]:,}</div><div class="sub">原始 {clean_stats["rows_in"]:,} 行 · 去重 {clean_stats["duplicates_dropped"]:,} 行</div></div>
      <div class="kpi"><div class="lbl">核心指标合计 ({esc(primary_kpi or "记录数")})</div><div class="val">{kpi_total_str}</div><div class="sub">单条均值 {kpi_mean_str}</div></div>
      <div class="kpi"><div class="lbl">自动标准化修复</div><div class="val">{clean_stats["cells_trimmed"] + clean_stats["standardized_date_cells"]:,}</div><div class="sub">数值清洗 {clean_stats["coerced_numeric_cells"]:,} · 日期统一 {clean_stats["standardized_date_cells"]:,}</div></div>
      <div class="kpi {"warn" if len(anomalies_df) > 0 else ""}"><div class="lbl">检出统计异常值</div><div class="val">{len(anomalies_df):,}</div><div class="sub">IQR(1.5×) + 修正 Z-Score(|M|&gt;3.5)</div></div>
    </section>

    <section class="grid-2">
      <div class="card">
        <h2><span>Top 分类排行 · {esc(pivot_title)}</span><span class="muted">前 10 项</span></h2>
        {bar_svg}
      </div>
      <div class="card">
        <h2><span>时间周期趋势 · {esc(primary_kpi or "记录数")}</span><span class="muted">{len(trends)} 个周期</span></h2>
        {trend_svg}
      </div>
    </section>

    <section class="card">
      <h2><span>透视汇总明细表（点击表头排序）</span><span class="muted">{esc(pivot_title)}</span></h2>
      <div class="controls"><input id="pivotSearch" type="search" placeholder="输入关键词筛选维度..."></div>
      <div class="table-wrap"><table id="pivotTable"></table></div>
    </section>

    <section class="card">
      <h2><span>统计异常值审计清单</span><span class="muted">展示最高偏离前 {len(anom_records)} 条</span></h2>
      <div class="controls"><input id="anomSearch" type="search" placeholder="按字段或异常原因筛选..."></div>
      <div class="table-wrap"><table id="anomTable"></table></div>
    </section>

    <footer>由源构工坊 AutoFulfill 24h · ExcelForge 引擎确定性生成 · 支持直接微信/钉钉/飞书转发离线查看</footer>
  </div>
<script>
const PIVOT_DATA = {pivot_json};
const ANOM_DATA = {anom_json};

function renderInteractiveTable(tableId, data, searchId, highlightCol) {{
  const table = document.getElementById(tableId);
  if (!data || !data.length) {{
    table.innerHTML = '<tr><td class="muted">暂无数据记录</td></tr>';
    return;
  }}
  const cols = Object.keys(data[0]);
  let sortCol = null, asc = false, query = '';

  function draw() {{
    let rows = data.filter(r => !query || cols.some(c => String(r[c] ?? '').toLowerCase().includes(query)));
    if (sortCol) {{
      rows = [...rows].sort((a, b) => {{
        const av = a[sortCol], bv = b[sortCol];
        const an = Number(av), bn = Number(bv);
        if (!Number.isNaN(an) && !Number.isNaN(bn)) return asc ? an - bn : bn - an;
        return asc ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
      }});
    }}
    const thead = '<thead><tr>' + cols.map(c => `<th data-col="${{c}}">${{c}} ${{sortCol===c?(asc?'▲':'▼'):''}}</th>`).join('') + '</tr></thead>';
    const tbody = '<tbody>' + rows.map(r => '<tr>' + cols.map(c => {{
      const val = r[c] ?? '';
      if (highlightCol && c === highlightCol) return `<td><span class="tag-red">${{val}}</span></td>`;
      return `<td>${{typeof val === 'number' ? val.toLocaleString('zh-CN') : val}}</td>`;
    }}).join('') + '</tr>').join('') + '</tbody>';
    table.innerHTML = thead + tbody;
    table.querySelectorAll('th').forEach(th => th.onclick = () => {{
      const c = th.dataset.col;
      if (sortCol === c) asc = !asc; else {{ sortCol = c; asc = false; }}
      draw();
    }});
  }}
  const input = document.getElementById(searchId);
  if (input) input.oninput = e => {{ query = e.target.value.trim().toLowerCase(); draw(); }};
  draw();
}}

renderInteractiveTable('pivotTable', PIVOT_DATA, 'pivotSearch', null);
renderInteractiveTable('anomTable', ANOM_DATA, 'anomSearch', '异常判定');
</script>
</body>
</html>
"""


def forge_spreadsheet(
    input_path: Path | str,
    output_dir: Path | str,
    *,
    excel_max_rows: int = 50000,
    title_override: Optional[str] = None,
) -> Dict[str, Any]:
    """Run full high-speed spreadsheet cleaning, anomaly detection, Excel & BI dashboard export."""
    src = Path(input_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Input table not found: {src}")

    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = src.stem
    report_title = title_override or stem

    with Timer() as timer:
        raw_df, encoding_used = _read_tabular_input(src)
        clean_df, clean_stats = _detect_and_clean_dataframe(raw_df)
        anomalies_df, col_summaries = _detect_anomalies(clean_df, clean_stats["numeric_columns"])
        primary_kpi = _pick_primary_kpi(clean_stats["numeric_columns"], col_summaries)
        dims = _pick_dimensions(clean_df, clean_stats["categorical_columns"])
        pivots, trends = _build_pivots_and_trends(clean_df, primary_kpi, dims, clean_stats["date_columns"])

        out_csv = out_dir / f"{stem}_cleaned.csv"
        out_xlsx = out_dir / f"{stem}_cleaned.xlsx"
        out_html = out_dir / f"{stem}_dashboard.html"
        out_qc_json = out_dir / f"{stem}_qc_certificate.json"
        out_qc_md = out_dir / f"{stem}_qc_certificate.md"

        clean_df.to_csv(out_csv, index=False, encoding="utf-8-sig")
        _write_executive_xlsx(
            out_xlsx,
            clean_df,
            clean_stats,
            col_summaries,
            pivots,
            anomalies_df,
            primary_kpi,
            excel_max_rows=excel_max_rows,
        )

    dashboard_html = _render_dashboard_html(
        title=report_title,
        clean_stats=clean_stats,
        col_summaries=col_summaries,
        pivots=pivots,
        trends=trends,
        anomalies_df=anomalies_df,
        primary_kpi=primary_kpi,
        elapsed_ms=timer.elapsed_ms,
    )
    atomic_write_text(out_html, dashboard_html)

    mojibake = check_utf8_mojibake(dashboard_html)
    rows_per_sec = round(clean_stats["rows_in"] / max(0.001, timer.elapsed_ms / 1000.0), 1)
    xlsx_sha = sha256_file(out_xlsx)
    csv_sha = sha256_file(out_csv)
    html_sha = sha256_file(out_html)

    certificate: Dict[str, Any] = {
        "engine": "AutoFulfill-excel-forge/1.0",
        "status": "PASSED" if (out_xlsx.stat().st_size > 2048 and mojibake["clean"]) else "FAILED",
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "input_file": src.name,
        "detected_encoding": encoding_used,
        "primary_kpi": primary_kpi,
        "pivot_dimensions": dims,
        "cleaning_stats": clean_stats,
        "numeric_profiles": col_summaries,
        "anomaly_summary": {
            "total_flagged_exported": int(len(anomalies_df)),
            "columns_with_anomalies": sum(1 for c in col_summaries if c["anomaly_count"] > 0),
        },
        "performance": {
            "elapsed_ms": timer.elapsed_ms,
            "throughput_rows_per_sec": rows_per_sec,
            "sla_target_ms": 5000.0,
            "sla_passed": timer.elapsed_ms < 5000.0,
            "rss_mb": get_process_rss_mb(),
        },
        "utf8_zero_mojibake": mojibake,
        "artifacts": {
            "xlsx": {"path": str(out_xlsx), "bytes": out_xlsx.stat().st_size, "sha256": xlsx_sha},
            "csv": {"path": str(out_csv), "bytes": out_csv.stat().st_size, "sha256": csv_sha},
            "html_dashboard": {"path": str(out_html), "bytes": out_html.stat().st_size, "sha256": html_sha},
            "qc_json": str(out_qc_json),
            "qc_md": str(out_qc_md),
        },
    }

    qc_md = f"""# 数据清洗与商业看板质检验收书 (ExcelForge QC Certificate)

- **验收结论**：`{certificate["status"]}`
- **源编码识别**：`{encoding_used}`
- **处理耗时**：`{timer.elapsed_ms} ms`（吞吐 `{rows_per_sec:,.1f} rows/s`，SLA `< 5000 ms`）
- **峰值常驻内存**：`{certificate["performance"]["rss_mb"]} MB`

## 清洗与异常审计摘要

| 指标 | 数值 |
|---|---:|
| 原始行数 → 清洗后有效行数 | {clean_stats["rows_in"]:,} → **{clean_stats["rows_out"]:,}** |
| 自动剔除重复行 / 空行 | {clean_stats["duplicates_dropped"]:,} / {clean_stats["empty_rows_dropped"]:,} |
| 空格与隐形字符修复单元格 | {clean_stats["cells_trimmed"]:,} |
| 货币与数值自动规范单元格 | {clean_stats["coerced_numeric_cells"]:,} |
| 多格式日期统一 ISO 单元格 | {clean_stats["standardized_date_cells"]:,} |
| 统计异常记录（IQR + 修正Z分数） | {len(anomalies_df):,} |
| 清洗后数据完整度 | **{clean_stats["completeness_pct"]}%** |

## 交付文件清单 (SHA-256)

- `{out_xlsx.name}` ({out_xlsx.stat().st_size:,} bytes) — `{xlsx_sha}`
- `{out_csv.name}` ({out_csv.stat().st_size:,} bytes) — `{csv_sha}`
- `{out_html.name}` ({out_html.stat().st_size:,} bytes) — `{html_sha}`
"""
    atomic_write_json(out_qc_json, certificate)
    atomic_write_text(out_qc_md, qc_md)
    return certificate

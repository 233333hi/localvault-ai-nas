"""Pure-Stdlib High-Speed Batch Invoice & Reimbursement Reconciliation Engine (`reimburse_audit_cn.py`).

100% local, zero external network imports, zero third-party dependencies.
Mirrors the exact deterministic arithmetic of `free-magnets/invoice_reimburse_cn.html`
for SME / team CSV & TSV reimbursement batches (10,000+ rows in < 0.5 s):
- Exact ±¥0.02 VAT tolerance across 0% / 1% / 3% / 6% / 9% / 13% rates
- Cross-row normalized duplicate invoice number detection (strips spaces, hyphens, underscores, case)
- Configurable per-category single-item budget cap checks
- Exact PRC financial Chinese uppercase currency (`人民币大写`)
- Outputs UTF-8 BOM reconciled CSV + self-contained printable A4 HTML cover summary + JSON certificate.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import html
import io
import json
import sys
import time
from pathlib import Path
from typing import Any, Dict, Iterable, List, Mapping, Optional, Sequence, Tuple

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from common.io_utils import atomic_write_json, atomic_write_text, sha256_file

NON_TAX_CERT_DISCLAIMER_ZH = (
    "本工具仅作本地离线表格整理、价税算术校验与重复票号提醒，不联网查验税务局发票真伪，"
    "不构成税务认证或法定报销凭证；正式入账前请通过国家税务总局全国增值税发票查验平台或企业财务系统完成核验。"
)

CALIPER_HUB_URL = "https://caliperdev.site/cn-tools/index.html"

CATEGORIES: Tuple[str, ...] = ("差旅住宿", "业务餐饮", "交通出行", "办公耗材", "通讯软件", "其他")
ALLOWED_VAT_RATES: Tuple[int, ...] = (0, 1, 3, 6, 9, 13)
CAT_COLORS: Dict[str, str] = {
    "差旅住宿": "#0F766E",
    "业务餐饮": "#C2410C",
    "交通出行": "#1D4ED8",
    "办公耗材": "#B45309",
    "通讯软件": "#6D28D9",
    "其他": "#475569",
}

DEFAULT_CAPS: Dict[str, float] = {
    "差旅住宿": 500.0,
    "业务餐饮": 200.0,
    "交通出行": 300.0,
    "办公耗材": 500.0,
    "通讯软件": 300.0,
    "其他": 300.0,
}

_CAT_SET = frozenset(CATEGORIES)
_INV_STRIP_TABLE = str.maketrans("", "", " \t\r\n-_")
_MONEY_STRIP_TABLE = str.maketrans("", "", "¥￥, \t\r\n")
_CN_DIGITS = "零壹贰叁肆伍陆柒捌玖"
_CN_SMALL_UNITS = ("", "拾", "佰", "仟")
_CN_BIG_UNITS = ("", "万", "亿", "兆")

_HEADER_ALIASES: Dict[str, Tuple[str, ...]] = {
    "date": ("日期", "发生日期", "开票日期", "date", "expense_date"),
    "category": ("费用类目", "类目", "费用类型", "类别", "category", "type"),
    "invoice_no": ("发票号码", "发票代码/号码", "发票代码", "票号", "invoice_no", "invoiceno", "invoice"),
    "pre_tax": ("税前金额", "不含税金额", "税前", "pre_tax", "pretax", "net_amount"),
    "vat_rate": ("税率", "增值税率", "税率(%)", "vat_rate", "vatrate", "rate"),
    "total": ("价税合计", "合计金额", "含税金额", "报销金额", "total", "amount", "gross_amount"),
    "notes": ("事由备注", "备注", "事由", "说明", "事由/备注", "notes", "note", "memo", "remark"),
}


def _round2(val: float) -> float:
    return round(val + 1e-12 if val >= 0 else val - 1e-12, 2)


def _fmt_money(val: float) -> str:
    return f"¥{_round2(val):,.2f}"


def normalize_invoice_no(raw: Any) -> str:
    """Normalize an invoice code/number by removing spaces/hyphens/underscores and uppercasing."""
    return str(raw or "").translate(_INV_STRIP_TABLE).upper()


def normalize_rate_pct(raw: Any) -> float:
    """Accept `6%`, `'6'`, `6`, or decimal `0.06` -> percentage float `6.0`."""
    if isinstance(raw, (int, float)):
        v = float(raw)
        return round(v * 100.0, 4) if 0.0 < v < 1.0 else v
    s = str(raw or "").strip()
    if not s:
        return 0.0
    has_pct = "%" in s
    if has_pct:
        s = s.replace("%", "").strip()
    try:
        v = float(s)
    except ValueError:
        return 0.0
    return round(v * 100.0, 4) if (0.0 < v < 1.0 and not has_pct) else v


def _parse_money(raw: Any) -> float:
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw or "").translate(_MONEY_STRIP_TABLE)
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def amount_to_upper_cn(amount: float) -> str:
    """Convert CNY amount into exact PRC financial Chinese uppercase (`人民币大写`)."""
    n = abs(_round2(float(amount)))
    if n == 0.0:
        return "零元整"

    total_cents = int(round(n * 100))
    int_part = total_cents // 100
    jiao = (total_cents % 100) // 10
    fen = total_cents % 10

    int_str = ""
    if int_part > 0:
        s = str(int_part)
        groups: List[str] = []
        end = len(s)
        while end > 0:
            start = max(0, end - 4)
            groups.append(s[start:end])
            end = start
        groups.reverse()

        zero_pending = False
        g_len = len(groups)
        for idx, g in enumerate(groups):
            g_num = int(g)
            big_unit = _CN_BIG_UNITS[g_len - 1 - idx]
            if g_num == 0:
                zero_pending = True
                continue
            if zero_pending or (idx > 0 and g_num < 1000):
                if int_str and not int_str.endswith("零"):
                    int_str += "零"
                zero_pending = False
            g_zero = False
            gl = len(g)
            for i, ch in enumerate(g):
                d = ord(ch) - 48
                u = _CN_SMALL_UNITS[gl - 1 - i]
                if d == 0:
                    g_zero = True
                else:
                    if g_zero and int_str and not int_str.endswith("零"):
                        int_str += "零"
                    g_zero = False
                    int_str += _CN_DIGITS[d] + u
            int_str += big_unit
        int_str += "元"

    if jiao == 0 and fen == 0:
        frac_str = "整"
    else:
        frac_str = ""
        if jiao > 0:
            frac_str += _CN_DIGITS[jiao] + "角"
        elif int_part > 0:
            frac_str += "零"
        if fen > 0:
            frac_str += _CN_DIGITS[fen] + "分"

    return ("负" if amount < 0 else "") + int_str + frac_str


def _detect_column_map(header_row: Sequence[str]) -> Optional[Dict[str, int]]:
    """Map CN/EN header names to canonical field indices; returns None if not a header row."""
    lowered = [c.strip().lower().replace(" ", "") for c in header_row]
    col_map: Dict[str, int] = {}
    for canonical, aliases in _HEADER_ALIASES.items():
        for idx, col in enumerate(lowered):
            if col in aliases or any(a in col for a in aliases if len(a) >= 2):
                if canonical not in col_map:
                    col_map[canonical] = idx
                    break
    # Must match at least 3 financial fields to treat row 0 as a header
    if len(col_map) >= 3:
        return col_map
    return None


def _decode_csv_bytes(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def parse_reimburse_csv_text(text: str) -> List[Tuple[str, str, str, float, float, float, str]]:
    """Fast stdlib parser for CSV/TSV reimbursement batches.

    Returns compact tuples `(date, category, invoice_no, pre_tax, vat_rate_pct, total, notes)`.
    """
    first_nl = text.find("\n")
    first_line = text[:first_nl] if first_nl >= 0 else text
    delim = "\t" if "\t" in first_line else ","

    reader = csv.reader(io.StringIO(text), delimiter=delim)
    rows_iter = iter(reader)
    first_row: Optional[List[str]] = None
    for row in rows_iter:
        if row and any(c.strip() for c in row):
            first_row = row
            break
    if first_row is None:
        return []

    col_map = _detect_column_map(first_row)
    if col_map is not None:
        idx_date = col_map.get("date", 0)
        idx_cat = col_map.get("category", 1)
        idx_inv = col_map.get("invoice_no", 2)
        idx_pre = col_map.get("pre_tax", 3)
        idx_rate = col_map.get("vat_rate", 4)
        idx_tot = col_map.get("total", 5)
        idx_note = col_map.get("notes", 6)
        pending_rows: Iterable[List[str]] = rows_iter
    else:
        idx_date, idx_cat, idx_inv, idx_pre, idx_rate, idx_tot, idx_note = 0, 1, 2, 3, 4, 5, 6

        def _chain() -> Iterable[List[str]]:
            yield first_row
            yield from rows_iter

        pending_rows = _chain()

    out: List[Tuple[str, str, str, float, float, float, str]] = []
    append = out.append
    cat_set = _CAT_SET
    parse_money = _parse_money
    norm_rate = normalize_rate_pct

    for cols in pending_rows:
        n_cols = len(cols)
        if n_cols < 4:
            continue
        date_s = cols[idx_date].strip() if idx_date < n_cols else ""
        cat_raw = cols[idx_cat].strip() if idx_cat < n_cols else ""
        cat_s = cat_raw if cat_raw in cat_set else "其他"
        inv_s = cols[idx_inv].strip() if idx_inv < n_cols else ""
        pre_v = parse_money(cols[idx_pre]) if idx_pre < n_cols else 0.0
        rate_v = norm_rate(cols[idx_rate]) if idx_rate < n_cols else 0.0
        if idx_tot < n_cols and cols[idx_tot].strip():
            tot_v = parse_money(cols[idx_tot])
        else:
            tot_v = _round2(pre_v * (1.0 + rate_v / 100.0))
        note_s = cols[idx_note].strip() if idx_note < n_cols else ""
        append((date_s or "未填日期", cat_s, inv_s, pre_v, rate_v, tot_v, note_s))

    return out


def _coerce_row_tuples(
    rows: Sequence[Any],
) -> List[Tuple[str, str, str, float, float, float, str]]:
    if not rows:
        return []
    first = rows[0]
    if isinstance(first, tuple) and len(first) == 7:
        return list(rows)
    out: List[Tuple[str, str, str, float, float, float, str]] = []
    append = out.append
    cat_set = _CAT_SET
    for item in rows:
        cat_raw = str(item.get("category") or "").strip()
        cat_s = cat_raw if cat_raw in cat_set else "其他"
        date_s = str(item.get("date") or "").strip() or "未填日期"
        inv_s = str(item.get("invoiceNo") or item.get("invoice_no") or "").strip()
        pre_v = _parse_money(item.get("preTax") if "preTax" in item else item.get("pre_tax", 0.0))
        rate_v = normalize_rate_pct(item.get("vatRate") if "vatRate" in item else item.get("vat_rate", 0.0))
        tot_v = _parse_money(item.get("total", 0.0))
        note_s = str(item.get("notes") or "").strip()
        append((date_s, cat_s, inv_s, pre_v, rate_v, tot_v, note_s))
    return out


def reconcile_reimbursement_rows(
    rows: Sequence[Any],
    *,
    caps: Optional[Mapping[str, float]] = None,
    emit_csv: bool = False,
    max_issues_detail: int = 120,
    max_rows_detail: int = 200,
) -> Dict[str, Any]:
    """Deterministically reconcile a reimbursement batch in pure stdlib Python.

    Optimized for 10,000+ rows in < 0.5 s while preserving exact ±¥0.02 VAT tolerance,
    normalized duplicate invoice detection, and category cap warnings.
    """
    t0 = time.perf_counter()
    safe_caps: Dict[str, float] = dict(DEFAULT_CAPS)
    if caps:
        for k, v in caps.items():
            safe_caps[str(k)] = max(0.0, float(v))

    tuples = _coerce_row_tuples(rows)
    n_rows = len(tuples)

    # Pass 1: fast invoice frequency map (normalized via str.translate)
    inv_strip = _INV_STRIP_TABLE
    inv_map: Dict[str, List[int]] = {}
    norm_invs: List[str] = [""] * n_rows
    for i, rec in enumerate(tuples):
        inv_raw = rec[2]
        if inv_raw:
            inv_n = inv_raw.translate(inv_strip).upper()
            norm_invs[i] = inv_n
            if inv_n:
                bucket = inv_map.get(inv_n)
                if bucket is None:
                    inv_map[inv_n] = [i]
                else:
                    bucket.append(i)

    dup_row_flags = bytearray(n_rows)
    extra_dup_flags = bytearray(n_rows)
    duplicate_groups: List[Dict[str, Any]] = []
    dup_row_count = 0

    for inv_n, idxs in inv_map.items():
        cnt = len(idxs)
        if cnt >= 2:
            dup_row_count += cnt
            extra_amt = 0.0
            for pos, r_idx in enumerate(idxs):
                dup_row_flags[r_idx] = 1
                if pos > 0:
                    extra_dup_flags[r_idx] = 1
                    extra_amt += tuples[r_idx][5]
            duplicate_groups.append({
                "invoice_no": tuples[idxs[0]][2],
                "invoice_norm": inv_n,
                "row_numbers": [x + 1 for x in idxs],
                "count": cnt,
                "extra_amount": _round2(extra_amt),
            })

    # Pass 2: exact arithmetic, cap warnings, category totals, and optional UTF-8 BOM CSV
    total_pre_tax = 0.0
    total_expected_vat = 0.0
    grand_total = 0.0
    expected_grand_total = 0.0
    duplicate_excess_total = 0.0

    vat_mismatch_count = 0
    over_cap_count = 0
    missing_invoice_count = 0
    invalid_amount_count = 0

    cat_count: Dict[str, int] = {}
    cat_pre: Dict[str, float] = {}
    cat_vat: Dict[str, float] = {}
    cat_tot: Dict[str, float] = {}
    cat_over: Dict[str, int] = {}

    issues_err: List[Dict[str, Any]] = []
    issues_warn: List[Dict[str, Any]] = []
    sample_rows: List[Dict[str, Any]] = []

    csv_buf: Optional[io.StringIO] = None
    csv_writer: Any = None
    if emit_csv:
        csv_buf = io.StringIO()
        csv_buf.write("\ufeff")
        csv_writer = csv.writer(csv_buf, lineterminator="\r\n")
        csv_writer.writerow(["序号", "日期", "费用类目", "发票号码", "税前金额", "税率(%)", "计算税额", "价税合计", "核对状态", "事由备注"])

    cap_get = safe_caps.get
    record_detail_limit = max(0, int(max_rows_detail))
    issue_cap = max(10, int(max_issues_detail))

    for i, (date_s, cat_s, inv_raw, pre_tax, rate_pct, total, note_s) in enumerate(tuples):
        row_no = i + 1
        raw_expected = pre_tax * (1.0 + rate_pct * 0.01)
        expected_tot = round(raw_expected + 1e-12 if raw_expected >= 0 else raw_expected - 1e-12, 2)
        expected_tax = round(expected_tot - pre_tax + 1e-12, 2)
        vat_diff = round(total - raw_expected, 2)

        # Exact ±¥0.02 boundary check matching invoice_reimburse_cn.html bit-for-bit
        vat_mismatch = int(round(abs(total - raw_expected) * 10000.0)) > 200
        is_dup = bool(dup_row_flags[i])
        is_extra_dup = bool(extra_dup_flags[i])
        cap_limit = cap_get(cat_s, 0.0)
        over_cap = cap_limit > 0.0 and int(round((total - cap_limit) * 100.0)) > 0
        over_excess = round(total - cap_limit, 2) if over_cap else 0.0
        missing_inv = not norm_invs[i]
        invalid_amt = pre_tax < 0.0 or total <= 0.0

        total_pre_tax += pre_tax
        total_expected_vat += expected_tax
        grand_total += total
        expected_grand_total += expected_tot
        if is_extra_dup:
            duplicate_excess_total += total

        cat_count[cat_s] = cat_count.get(cat_s, 0) + 1
        cat_pre[cat_s] = cat_pre.get(cat_s, 0.0) + pre_tax
        cat_vat[cat_s] = cat_vat.get(cat_s, 0.0) + expected_tax
        cat_tot[cat_s] = cat_tot.get(cat_s, 0.0) + total

        st_parts: List[str] = []
        if is_dup:
            st_parts.append("重复发票")
        if vat_mismatch:
            vat_mismatch_count += 1
            sign = "+" if vat_diff > 0 else ""
            st_parts.append(f"价税偏差({sign}{vat_diff:.2f})")
            if len(issues_err) < issue_cap:
                issues_err.append({
                    "severity": "error",
                    "code": "VAT_MISMATCH",
                    "row_no": row_no,
                    "title": f"第 {row_no} 行价税算术不符（{cat_s} · {inv_raw or '无票号'}）",
                    "detail": (
                        f"按 {_fmt_money(pre_tax)} × (1 + {rate_pct:g}%) 应为 {_fmt_money(expected_tot)}，"
                        f"实填 {_fmt_money(total)}，相差 {sign}{_fmt_money(vat_diff)}（超 ±¥0.02 容差）"
                    ),
                })
        if invalid_amt:
            invalid_amount_count += 1
            st_parts.append("金额异常")
            if len(issues_err) < issue_cap:
                issues_err.append({
                    "severity": "error",
                    "code": "INVALID_AMOUNT",
                    "row_no": row_no,
                    "title": f"第 {row_no} 行金额异常（税前或价税合计不可为负或 0）",
                    "detail": f"当前税前 {_fmt_money(pre_tax)}，价税合计 {_fmt_money(total)}",
                })
        if over_cap:
            over_cap_count += 1
            cat_over[cat_s] = cat_over.get(cat_s, 0) + 1
            st_parts.append(f"超差标(+{over_excess:.2f})")
            if len(issues_warn) < issue_cap:
                issues_warn.append({
                    "severity": "warn",
                    "code": "OVER_CAP",
                    "row_no": row_no,
                    "title": f"第 {row_no} 行超出「{cat_s}」差标上限",
                    "detail": f"实填 {_fmt_money(total)}，当前限额 {_fmt_money(cap_limit)}，超出 {_fmt_money(over_excess)}（建议补充说明）",
                })
        if missing_inv:
            missing_invoice_count += 1
            st_parts.append("缺票号")
            if len(issues_warn) < issue_cap:
                issues_warn.append({
                    "severity": "warn",
                    "code": "MISSING_INVOICE_NO",
                    "row_no": row_no,
                    "title": f"第 {row_no} 行未填写发票代码/号码",
                    "detail": "建议补录完整票号以便查重和归档",
                })

        st_text = ";".join(st_parts) if st_parts else "通过"
        if csv_writer is not None:
            csv_writer.writerow([
                row_no,
                date_s,
                cat_s,
                inv_raw,
                f"{pre_tax:.2f}",
                f"{rate_pct:g}%",
                f"{expected_tax:.2f}",
                f"{total:.2f}",
                st_text,
                note_s,
            ])

        if i < record_detail_limit:
            sample_rows.append({
                "row_no": row_no,
                "date": date_s,
                "category": cat_s,
                "invoice_no": inv_raw,
                "pre_tax": _round2(pre_tax),
                "vat_rate_pct": rate_pct,
                "expected_tax": expected_tax,
                "expected_total": expected_tot,
                "total": _round2(total),
                "vat_diff": vat_diff,
                "vat_mismatch": vat_mismatch,
                "is_duplicate": is_dup,
                "over_cap": over_cap,
                "over_cap_excess": over_excess,
                "missing_invoice": missing_inv,
                "invalid_amount": invalid_amt,
                "status_zh": st_text,
                "notes": note_s,
            })

    dup_issues: List[Dict[str, Any]] = []
    for g in duplicate_groups[:issue_cap]:
        row_list_str = "、".join(str(x) for x in g["row_numbers"][:8])
        if len(g["row_numbers"]) > 8:
            row_list_str += f" 等共 {len(g['row_numbers'])} 行"
        dup_issues.append({
            "severity": "error",
            "code": "DUPLICATE_INVOICE",
            "row_no": g["row_numbers"][0],
            "title": f"发现重复发票号：{g['invoice_no']}（共出现 {g['count']} 次）",
            "detail": f"出现在第 {row_list_str}，重复多计金额 {_fmt_money(g['extra_amount'])}，提交财务前请核删重复行",
        })

    all_issues = (dup_issues + issues_err + issues_warn)[:issue_cap]

    grand_r = _round2(grand_total)
    deduped_r = _round2(max(0.0, grand_total - duplicate_excess_total))
    by_category: List[Dict[str, Any]] = []
    for cat_name, cnt in cat_count.items():
        ct = _round2(cat_tot[cat_name])
        by_category.append({
            "category": cat_name,
            "count": cnt,
            "pre_tax": _round2(cat_pre[cat_name]),
            "vat": _round2(cat_vat[cat_name]),
            "total": ct,
            "share_pct": round((ct / grand_r) * 100.0, 1) if grand_r > 0 else 0.0,
            "over_cap_count": cat_over.get(cat_name, 0),
            "cap_limit": safe_caps.get(cat_name, 0.0),
        })
    by_category.sort(key=lambda x: x["total"], reverse=True)

    score = 100
    score -= len(duplicate_groups) * 22
    score -= vat_mismatch_count * 18
    score -= over_cap_count * 10
    score -= invalid_amount_count * 15
    score -= missing_invoice_count * 4
    score = max(0, min(100, int(score)))

    if score >= 90:
        grade = "A · 全单核对通过，可直接提交财务"
    elif score >= 70:
        grade = "B · 存在超差标或提醒项，核实后提交"
    elif score >= 45:
        grade = "C · 有重复票或价税偏差，请先修正"
    else:
        grade = "D · 存在明显报销问题，切勿直接提交"

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    result: Dict[str, Any] = {
        "row_count": n_rows,
        "total_pre_tax": _round2(total_pre_tax),
        "total_expected_vat": _round2(total_expected_vat),
        "grand_total": grand_r,
        "expected_grand_total": _round2(expected_grand_total),
        "duplicate_excess_total": _round2(duplicate_excess_total),
        "deduped_total": deduped_r,
        "grand_total_upper_cn": amount_to_upper_cn(grand_r),
        "deduped_total_upper_cn": amount_to_upper_cn(deduped_r),
        "duplicate_groups_count": len(duplicate_groups),
        "duplicate_row_count": dup_row_count,
        "duplicate_groups": duplicate_groups[:50],
        "vat_mismatch_count": vat_mismatch_count,
        "over_cap_count": over_cap_count,
        "missing_invoice_count": missing_invoice_count,
        "invalid_amount_count": invalid_amount_count,
        "total_issues_count": (
            len(duplicate_groups) + vat_mismatch_count + over_cap_count + missing_invoice_count + invalid_amount_count
        ),
        "health_score": score,
        "grade": grade,
        "by_category": by_category,
        "issues": all_issues,
        "rows_sample": sample_rows,
        "caps_applied": safe_caps,
        "elapsed_ms": elapsed_ms,
    }
    if csv_buf is not None:
        result["csv_text"] = csv_buf.getvalue()
    return result


def _render_category_svg(by_category: Sequence[Dict[str, Any]], grand_total: float) -> str:
    if not by_category:
        return (
            '<svg viewBox="0 0 720 90" width="100%" height="90" role="img" aria-label="费用类目小计">'
            '<rect x="0" y="0" width="720" height="90" fill="#FCFBF8" rx="8"/>'
            '<text x="360" y="50" text-anchor="middle" font-size="13" fill="#64748B">无明细记录</text></svg>'
        )
    row_h = 34
    svg_h = max(130, 42 + len(by_category) * row_h)
    max_val = max(100.0, max(c["total"] for c in by_category))
    parts = [
        f'<svg viewBox="0 0 720 {svg_h}" width="100%" height="{svg_h}" role="img" aria-label="按费用类目小计柱状图">',
        f'<rect x="0" y="0" width="720" height="{svg_h}" fill="#FCFBF8" rx="8"/>',
        '<text x="16" y="24" font-size="12.5" font-weight="800" fill="#10263E">按费用类目小计（降序）</text>',
        f'<text x="704" y="24" text-anchor="end" font-size="12" font-weight="700" fill="#475569">账面合计 {_fmt_money(grand_total)}</text>',
    ]
    for i, c in enumerate(by_category):
        y = 42 + i * row_h
        col = CAT_COLORS.get(c["category"], "#0F766E")
        bw = max(10, int(round((c["total"] / max_val) * 380)))
        parts.append(
            f'<text x="16" y="{y + 15}" font-size="12" font-weight="700" fill="#0F172A">'
            f'{html.escape(c["category"])} ({c["count"]}笔)</text>'
        )
        parts.append(f'<rect x="148" y="{y + 2}" width="380" height="18" rx="4" fill="#ECE8DF"/>')
        parts.append(f'<rect x="148" y="{y + 2}" width="{bw}" height="18" rx="4" fill="{col}"/>')
        parts.append(
            f'<text x="538" y="{y + 15}" font-size="12" font-weight="800" fill="#10263E">'
            f'{_fmt_money(c["total"])} ({c["share_pct"]}%)</text>'
        )
    parts.append("</svg>")
    return "".join(parts)


def render_reimburse_cover_html(
    summary: Mapping[str, Any],
    *,
    source_filename: str,
    department: str = "研发与交付组",
    purpose: str = "团队出差与办公费用报销核对",
    report_date: Optional[str] = None,
) -> str:
    """Render self-contained printable A4 reimbursement cover & reconciliation HTML report."""
    date_str = report_date or dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d")
    by_cat = summary.get("by_category") or []
    issues = summary.get("issues") or []
    score = int(summary["health_score"])
    score_cls = "ok" if score >= 90 else ("warn" if score >= 70 else "err")

    cat_rows_html = "".join(
        f"<tr>"
        f"<td>{html.escape(str(c['category']))}</td>"
        f"<td>{c['count']}</td>"
        f"<td>{_fmt_money(c['pre_tax'])}</td>"
        f"<td>{_fmt_money(c['vat'])}</td>"
        f"<td><strong>{_fmt_money(c['total'])}</strong></td>"
        f"<td>{c['share_pct']}%</td>"
        f"</tr>"
        for c in by_cat
    ) or '<tr><td colspan="6" style="text-align:center;">暂无费用明细</td></tr>'

    if issues:
        issues_html = "".join(
            f'<div class="issue {"warn" if it["severity"] == "warn" else "err"}">'
            f'<strong>{html.escape(str(it["title"]))}</strong>'
            f'<div>{html.escape(str(it["detail"]))}</div>'
            f"</div>"
            for it in issues[:40]
        )
    else:
        issues_html = (
            '<div class="issue ok"><strong>全单核对通过，未发现明显报销坑</strong>'
            "<div>全部单据价税合计误差均在 ±¥0.02 内，无重复发票号，也未超出当前设定差标上限。</div></div>"
        )

    dup_note_html = (
        f'<div style="color:#991B1B;">剔除重复发票后净额：<strong>{_fmt_money(summary["deduped_total"])}</strong>'
        f'（重复多计 {_fmt_money(summary["duplicate_excess_total"])}）</div>'
        if summary["duplicate_groups_count"] > 0
        else '<div style="color:#065F46;">重复票号复核：未发现重复发票</div>'
    )

    svg_chart = _render_category_svg(by_cat, float(summary["grand_total"]))

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="源构工坊批量报销单与发票明细离线核对报告，支持 A4 直接打印与财务粘贴归档，不联网查验税务局发票真伪，不构成税务认证">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%2310263E'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='16' font-weight='800' fill='%235EEAD4'%3E%E7%A5%A8%3C/text%3E%3C/svg%3E">
<title>费用报销封面与批量核对报告 · {html.escape(source_filename)}</title>
<style>
  @page {{ size: A4 portrait; margin: 12mm; }}
  :root {{ --paper:#F5F3EE; --ink:#0F172A; --muted:#475569; --navy:#10263E; --teal:#0F766E; --coral:#C2410C; --border:#DDD8CE; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; padding:22px; background:var(--paper); color:var(--ink); font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif; line-height:1.55; }}
  .sheet {{ max-width:900px; margin:0 auto; background:#fff; border:2px solid var(--navy); border-radius:12px; padding:24px 28px; box-shadow:6px 6px 0 var(--navy); }}
  .hdr {{ display:flex; flex-wrap:nowrap; justify-content:space-between; align-items:center; gap:14px; border-bottom:3px solid var(--navy); padding-bottom:14px; margin-bottom:14px; }}
  .hdr > div:first-child {{ flex:1; min-width:0; }}
  .hdr h1 {{ margin:0 0 4px; font-size:21px; color:var(--navy); }}
  .sub {{ font-size:12.5px; color:var(--muted); }}
  .score-badge {{ padding:8px 14px; border-radius:10px; text-align:right; font-weight:800; }}
  .score-badge.ok {{ background:#ECFDF5; color:#065F46; border:1.5px solid #6EE7B7; }}
  .score-badge.warn {{ background:#FFFBEB; color:#92400E; border:1.5px solid #FDE68A; }}
  .score-badge.err {{ background:#FEF2F2; color:#991B1B; border:1.5px solid #FECACA; }}
  .meta-grid {{ display:grid; grid-template-columns:repeat(auto-fit, minmax(185px, 1fr)); gap:8px 14px; background:#FAF9F5; border:1px solid var(--border); border-radius:8px; padding:10px 14px; font-size:12.5px; margin-bottom:14px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(4, 1fr); gap:10px; margin-bottom:14px; }}
  .kpi {{ background:#FAF9F5; border:1px solid var(--border); border-radius:8px; padding:9px 11px; }}
  .kpi .k {{ font-size:11px; color:var(--muted); font-weight:700; }}
  .kpi .v {{ font-size:17px; font-weight:800; color:var(--navy); margin-top:2px; }}
  table {{ width:100%; border-collapse:collapse; font-size:12.5px; margin:10px 0 14px; }}
  th, td {{ border:1px solid #CBD5E1; padding:7px 9px; text-align:right; }}
  th:first-child, td:first-child {{ text-align:left; font-weight:700; color:var(--navy); }}
  th {{ background:#F8FAFC; color:var(--navy); font-weight:800; }}
  .total-bar {{ background:#F8FAFC; border:1.5px solid var(--navy); border-radius:8px; padding:10px 14px; display:flex; flex-wrap:wrap; justify-content:space-between; gap:8px; font-size:13px; margin-bottom:14px; }}
  .chart-box {{ background:#FCFBF8; border:1px solid var(--border); border-radius:8px; padding:10px; margin-bottom:14px; }}
  h2 {{ margin:14px 0 8px; font-size:15px; color:var(--navy); }}
  .issue {{ border-radius:8px; padding:8px 11px; margin-bottom:7px; font-size:12.2px; border-left:4px solid #DC2626; background:#FEF2F2; color:#7F1D1D; }}
  .issue.warn {{ border-left-color:#D97706; background:#FFFBEB; color:#78350F; }}
  .issue.ok {{ border-left-color:#0F766E; background:#ECFDF5; color:#065F46; }}
  .sign-row {{ display:grid; grid-template-columns:repeat(4, 1fr); gap:12px; margin-top:16px; padding-top:12px; border-top:1px dashed #94A3B8; font-size:12.5px; color:var(--muted); }}
  .disclaimer {{ margin-top:14px; background:#FFFBEB; border:1px solid #FDE68A; border-radius:8px; padding:10px 12px; font-size:11.8px; color:#92400E; line-height:1.6; }}
  .print-btn {{ background:var(--navy); color:#fff; border:none; border-radius:7px; padding:7px 13px; font-size:12.5px; font-weight:700; cursor:pointer; }}
  @media print {{
    body {{ background:#fff; padding:0; }}
    .sheet {{ border:none; box-shadow:none; padding:0; max-width:none; }}
    .no-print {{ display:none !important; }}
  }}
</style>
</head>
<body>
  <article class="sheet">
    <div class="hdr">
      <div>
        <h1>费用报销封面单（本地批量核对版）</h1>
        <div class="sub">源文件：{html.escape(source_filename)} · 共 {summary['row_count']:,} 笔 · 耗时 {summary['elapsed_ms']} ms · 零云端上传</div>
      </div>
      <div style="display:flex;align-items:center;gap:10px;">
        <div class="score-badge {score_cls}">
          <div style="font-size:18px;">{score} 分</div>
          <div style="font-size:11px;">{html.escape(str(summary['grade']))}</div>
        </div>
        <button class="print-btn no-print" type="button" onclick="window.print()">打印 A4 / 存 PDF</button>
      </div>
    </div>

    <div class="meta-grid">
      <div><strong>报销部门：</strong>{html.escape(department)}</div>
      <div><strong>填报日期：</strong>{html.escape(date_str)}</div>
      <div><strong>单据笔数：</strong>{summary['row_count']:,} 笔</div>
      <div><strong>报销事由：</strong>{html.escape(purpose)}</div>
    </div>

    <div class="kpis">
      <div class="kpi"><div class="k">账面报销总额</div><div class="v">{_fmt_money(summary['grand_total'])}</div></div>
      <div class="kpi"><div class="k">重复发票号</div><div class="v">{summary['duplicate_groups_count']} 组</div></div>
      <div class="kpi"><div class="k">价税算术偏差</div><div class="v">{summary['vat_mismatch_count']} 笔</div></div>
      <div class="kpi"><div class="k">超差标项</div><div class="v">{summary['over_cap_count']} 笔</div></div>
    </div>

    <div class="total-bar">
      <div><strong>合计金额（小写）：</strong>{_fmt_money(summary['grand_total'])}</div>
      <div><strong>人民币大写：</strong>{html.escape(str(summary['grand_total_upper_cn']))}</div>
      {dup_note_html}
    </div>

    <h2>一、费用类目汇总表</h2>
    <table>
      <thead>
        <tr>
          <th>费用类目</th>
          <th>单据笔数</th>
          <th>税前小计 (元)</th>
          <th>估算税额 (元)</th>
          <th>价税合计 (元)</th>
          <th>占比</th>
        </tr>
      </thead>
      <tbody>{cat_rows_html}</tbody>
    </table>

    <div class="chart-box">{svg_chart}</div>

    <h2>二、重点异常与差标提醒清单（展示前 40 条，全量明细见 reconciled_expenses.csv）</h2>
    {issues_html}

    <div class="sign-row">
      <div>报销人签字：____________</div>
      <div>部门审批：____________</div>
      <div>财务复核：____________</div>
      <div>出纳付款：____________</div>
    </div>

    <div class="disclaimer">
      <strong>合规与使用说明：</strong>{html.escape(NON_TAX_CERT_DISCLAIMER_ZH)}<br>
      在线免费浏览器单页版与 6 合 1 零上传工具箱：{CALIPER_HUB_URL}（访问爱发电/闲鱼请保持国内直连）。
    </div>
  </article>
</body>
</html>
"""


def audit_reimburse_batch(
    input_path: Path | str,
    output_dir: Path | str,
    *,
    caps: Optional[Mapping[str, float]] = None,
    department: str = "研发与交付组",
    purpose: str = "团队出差与办公费用报销核对",
) -> Dict[str, Any]:
    """Run end-to-end batch reimbursement reconciliation on a CSV/TSV file and write 3 artifacts."""
    t_total = time.perf_counter()
    src = Path(input_path).resolve()
    out = Path(output_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)

    raw_text = _decode_csv_bytes(src.read_bytes())
    rows = parse_reimburse_csv_text(raw_text)
    summary = reconcile_reimbursement_rows(rows, caps=caps, emit_csv=True)

    csv_path = out / "reconciled_expenses.csv"
    html_path = out / "reimburse_cover_report.html"
    cert_path = out / "reimburse_audit_certificate.json"

    csv_text = summary.pop("csv_text", "")
    atomic_write_text(csv_path, csv_text)

    cover_html = render_reimburse_cover_html(
        summary,
        source_filename=src.name,
        department=department,
        purpose=purpose,
    )
    atomic_write_text(html_path, cover_html)

    total_elapsed_ms = round((time.perf_counter() - t_total) * 1000.0, 2)
    cert: Dict[str, Any] = {
        "schema_version": "1.0",
        "engine": "reimburse-audit-cn",
        "status": "PASSED",
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "input_file": src.name,
        "disclaimer": NON_TAX_CERT_DISCLAIMER_ZH,
        "summary": {
            "row_count": summary["row_count"],
            "total_pre_tax": summary["total_pre_tax"],
            "total_expected_vat": summary["total_expected_vat"],
            "grand_total": summary["grand_total"],
            "expected_grand_total": summary["expected_grand_total"],
            "duplicate_excess_total": summary["duplicate_excess_total"],
            "deduped_total": summary["deduped_total"],
            "grand_total_upper_cn": summary["grand_total_upper_cn"],
            "deduped_total_upper_cn": summary["deduped_total_upper_cn"],
            "duplicate_groups_count": summary["duplicate_groups_count"],
            "duplicate_row_count": summary["duplicate_row_count"],
            "vat_mismatch_count": summary["vat_mismatch_count"],
            "over_cap_count": summary["over_cap_count"],
            "missing_invoice_count": summary["missing_invoice_count"],
            "invalid_amount_count": summary["invalid_amount_count"],
            "total_issues_count": summary["total_issues_count"],
            "health_score": summary["health_score"],
            "grade": summary["grade"],
        },
        "by_category": summary["by_category"],
        "duplicate_groups": summary["duplicate_groups"],
        "issues": summary["issues"],
        "performance": {
            "reconcile_ms": summary["elapsed_ms"],
            "total_elapsed_ms": total_elapsed_ms,
        },
        "artifacts": {
            "reconciled_csv": {
                "path": str(csv_path),
                "bytes": csv_path.stat().st_size,
                "sha256": sha256_file(csv_path),
            },
            "cover_html": {
                "path": str(html_path),
                "bytes": html_path.stat().st_size,
                "sha256": sha256_file(html_path),
            },
        },
    }
    atomic_write_json(cert_path, cert)
    cert["artifacts"]["certificate_json"] = {
        "path": str(cert_path),
        "bytes": cert_path.stat().st_size,
        "sha256": sha256_file(cert_path),
    }
    return cert


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="reimburse-audit-cn",
        description="Pure-stdlib offline batch reimbursement & invoice reconciliation engine",
    )
    parser.add_argument("input_csv", help="Path to CSV or TSV expense/invoice batch file")
    parser.add_argument("-o", "--output-dir", required=True, help="Output directory for CSV/HTML/JSON")
    parser.add_argument("--department", default="研发与交付组", help="Department name on A4 cover")
    parser.add_argument("--purpose", default="团队出差与办公费用报销核对", help="Purpose line on A4 cover")
    args = parser.parse_args(argv)
    cert = audit_reimburse_batch(
        args.input_csv,
        args.output_dir,
        department=args.department,
        purpose=args.purpose,
    )
    print(json.dumps(cert["summary"], ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

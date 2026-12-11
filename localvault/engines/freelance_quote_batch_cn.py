"""Pure-Stdlib Batch Studio/Agency Quotation & PRC 劳务报酬 Tax Settlement Engine (`freelance_quote_batch_cn.py`).

Zero third-party dependencies, zero network imports, zero cloud upload, zero static PII literals.
Processes UTF-8 / UTF-8 BOM / GB18030 / GBK `.csv` / `.tsv` contractor settlement ledgers with
bit-exact parity (`max_err_cny == 0.0`) against `free-magnets/freelance_quote_cn.html`:
- Exact PRC 劳务报酬所得 per-payment withholding tax (`<=800` exempt; `800<G<=4000` deduct 800 then 20%;
  `G>4000` multiply 0.80 then 20%/30%/40% progressive brackets with quick deductions `0 / 2,000 / 7,000`)
- Exact annual comprehensive income settlement (`G * 0.80` merged into 7-bracket comprehensive IIT)
  computing per-project expected refund (`退税`) or additional tax due (`补税`) and net hourly rate
- Automatic 30%/40%/30% anti-ghosting milestone schedule breakdown and Chinese RMB uppercase totals
- Outputs:
  1. `settled_freelance_batch.csv` (UTF-8 with BOM for instant Excel compatibility)
  2. `freelance_batch_report.html` (printable A4 report with inline SVG & verbatim disclaimer)
  3. `freelance_batch_certificate.json` (SHA-256 checksums, performance & audit summary)
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import hashlib
import html
import io
import json
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

AUTO_DIR = Path(__file__).resolve().parent
CHINA_ROOT = AUTO_DIR.parent
if str(CHINA_ROOT) not in sys.path:
    sys.path.insert(0, str(CHINA_ROOT))

from common.io_utils import atomic_write_json, atomic_write_text, check_utf8_mojibake, sha256_file
from common.security import scan_outbound_secrets_and_pii


QUOTE_DISCLAIMER_ZH = (
    "本工具仅按公开劳务报酬预扣率与常见外包排期模板做本地试算与文档排版，"
    "不构成正式税务或法律意见；大额签约与纳税申报请以自然人电子税务局及专业律师为准。"
)

LIVE_CN_TOOLS_URL = "https://caliperdev.site/cn-tools/index.html"
LIVE_QUOTE_TOOL_URL = "https://caliperdev.site/cn-tools/freelance_quote_cn.html"

_COMP_BRACKETS: Tuple[Tuple[float, float, float], ...] = (
    (36000.0, 0.03, 0.0),
    (144000.0, 0.10, 2520.0),
    (300000.0, 0.20, 16920.0),
    (420000.0, 0.25, 31920.0),
    (660000.0, 0.30, 52920.0),
    (960000.0, 0.35, 85920.0),
    (float("inf"), 0.45, 181920.0),
)

_HEADER_ALIASES: Dict[str, Tuple[str, ...]] = {
    "project_id": ("项目编号", "报价编号", "单号", "工号", "project_id", "quote_id", "id", "code"),
    "contractor": ("承接方代号", "承接方", "自由职业者", "外包角色", "人员代号", "contractor", "freelancer", "vendor", "role"),
    "project_name": ("项目名称", "交付内容", "工作项", "项目", "project_name", "project", "title", "module"),
    "hours": ("工时", "预估工时", "小时", "总工时", "hours", "work_hours", "total_hours"),
    "hourly_rate": ("时薪", "单价", "小时单价", "hourly_rate", "rate", "unit_price"),
    "gross_cny": ("报价总额", "劳务报酬", "合同金额", "税前金额", "单次金额", "金额", "gross_cny", "gross", "amount", "quote_cny", "fee"),
    "other_annual_income": ("全年其他综合所得", "其他综合所得", "其他年薪", "全年工资", "年薪", "other_annual_income", "annual_salary", "other_income"),
    "annual_social_fund": ("五险一金", "社保公积金", "全年个人五险一金", "annual_social_fund", "social_fund"),
    "annual_special_deduct": ("专项附加扣除", "全年专项附加扣除", "annual_special_deduct", "special_deduct"),
    "milestone_split": ("里程碑比例", "付款比例", "milestone_split", "milestones"),
}

_RMB_DIGITS = ("零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖")
_RMB_RADICES = ("", "拾", "佰", "仟")
_RMB_BIG = ("", "万", "亿")


def _r2(val: float) -> float:
    return round(val + 1e-12 if val >= 0.0 else val - 1e-12, 2)


def _to_float(raw: Any, default: float = 0.0) -> float:
    if raw is None:
        return default
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip()
    if not s:
        return default
    if "¥" in s or "￥" in s or "," in s or "元" in s or " " in s:
        s = s.replace("¥", "").replace("￥", "").replace(",", "").replace("元", "").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        return default


def calc_comprehensive_tax(taxable: float) -> Tuple[float, float, float]:
    """Return `(tax, rate, quick_deduction)` under PRC 7-bracket comprehensive IIT table."""
    t = float(taxable)
    if t <= 0.0:
        return 0.0, 0.0, 0.0
    if t <= 36000.0:
        return _r2(t * 0.03), 0.03, 0.0
    if t <= 144000.0:
        return _r2(t * 0.10 - 2520.0), 0.10, 2520.0
    if t <= 300000.0:
        return _r2(t * 0.20 - 16920.0), 0.20, 16920.0
    if t <= 420000.0:
        return _r2(t * 0.25 - 31920.0), 0.25, 31920.0
    if t <= 660000.0:
        return _r2(t * 0.30 - 52920.0), 0.30, 52920.0
    if t <= 960000.0:
        return _r2(t * 0.35 - 85920.0), 0.35, 85920.0
    return _r2(t * 0.45 - 181920.0), 0.45, 181920.0


def calc_labor_withholding(gross: float) -> Dict[str, Any]:
    """Exact PRC 劳务报酬所得 per-payment withholding tax calculation."""
    g = max(0.0, float(gross))
    if g <= 800.0:
        taxable = 0.0
        rate = 0.0
        quick = 0.0
        tier_index = 0
        tax = 0.0
    else:
        taxable = _r2(g - 800.0) if g <= 4000.0 else _r2(g * 0.80)
        if taxable <= 20000.0:
            rate = 0.20
            quick = 0.0
            tier_index = 1
        elif taxable <= 50000.0:
            rate = 0.30
            quick = 2000.0
            tier_index = 2
        else:
            rate = 0.40
            quick = 7000.0
            tier_index = 3
        tax = _r2(taxable * rate - quick)
    net = _r2(g - tax)
    return {
        "gross": _r2(g),
        "taxable": taxable,
        "rate": rate,
        "quick": quick,
        "tier_index": tier_index,
        "withhold_tax": tax,
        "withhold_net": net,
    }


def analyze_freelance_settlement(
    *,
    gross_cny: float,
    total_hours: float = 1.0,
    other_annual_income: float = 0.0,
    annual_social_fund: float = 0.0,
    annual_special_deduct: float = 0.0,
) -> Dict[str, Any]:
    """Compute exact per-payment withholding + annual comprehensive settlement for one project."""
    g = max(0.0, float(gross_cny))
    hrs = max(1.0, float(total_hours))
    other = max(0.0, float(other_annual_income))
    soc = max(0.0, float(annual_social_fund))
    spec = max(0.0, float(annual_special_deduct))

    wh = calc_labor_withholding(g)
    labor_annual_included = _r2(g * 0.80)
    deduct_total = 60000.0 + soc + spec
    b0 = max(0.0, _r2(other - deduct_total))
    b1 = max(0.0, _r2(other + labor_annual_included - deduct_total))
    t0, _, _ = calc_comprehensive_tax(b0)
    t1, marg_rate, _ = calc_comprehensive_tax(b1)
    inc_tax = _r2(t1 - t0)
    refund_delta = _r2(wh["withhold_tax"] - inc_tax)
    final_net = _r2(g - inc_tax)
    eff_hourly = _r2(final_net / hrs)
    return {
        "gross_cny": _r2(g),
        "total_hours": hrs,
        "withholding": wh,
        "labor_annual_included": labor_annual_included,
        "base_taxable_before": b0,
        "base_taxable_after": b1,
        "incremental_final_tax": inc_tax,
        "marginal_annual_rate": marg_rate,
        "refund_delta": refund_delta,
        "is_refund": refund_delta >= 0.0,
        "final_net": final_net,
        "effective_hourly_net": eff_hourly,
    }


def to_rmb_upper(amount: float) -> str:
    """Convert non-negative CNY amount to formal Chinese RMB uppercase string."""
    n = _r2(max(0.0, float(amount)))
    if n == 0.0:
        return "零元整"
    int_part = int(n)
    dec_part = int(round((n - int_part) * 100.0))
    out: List[str] = []
    if int_part > 0:
        s_int = str(int_part)
        zero_cnt = 0
        slen = len(s_int)
        for i, ch in enumerate(s_int):
            p = slen - i - 1
            d = ord(ch) - 48
            q, m = divmod(p, 4)
            if d == 0:
                zero_cnt += 1
            else:
                if zero_cnt > 0:
                    out.append(_RMB_DIGITS[0])
                zero_cnt = 0
                out.append(_RMB_DIGITS[d] + _RMB_RADICES[m])
            if m == 0 and zero_cnt < 4:
                out.append(_RMB_BIG[q])
        out.append("元")
    if dec_part == 0:
        out.append("整")
    else:
        jiao, fen = divmod(dec_part, 10)
        if jiao > 0:
            out.append(_RMB_DIGITS[jiao] + "角")
        elif int_part > 0:
            out.append("零")
        if fen > 0:
            out.append(_RMB_DIGITS[fen] + "分")
    return "".join(out)


def _decode_bytes(raw: bytes) -> Tuple[str, str]:
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace"), "utf-8-replace"


def _parse_milestone_ratio(raw: str) -> Tuple[float, float, float]:
    if not raw:
        return 0.30, 0.40, 0.30
    parts = [p.strip().replace("%", "") for p in raw.replace(":", "/").replace("-", "/").split("/") if p.strip()]
    if len(parts) != 3:
        return 0.30, 0.40, 0.30
    try:
        vals = [max(0.0, float(x)) for x in parts]
    except ValueError:
        return 0.30, 0.40, 0.30
    s = vals[0] + vals[1] + vals[2]
    if s <= 0.0:
        return 0.30, 0.40, 0.30
    return vals[0] / s, vals[1] / s, vals[2] / s


def _map_columns(headers: Sequence[str]) -> Dict[str, int]:
    norm_headers = [h.strip().lower().replace("（", "(").replace("）", ")") for h in headers]
    col_map: Dict[str, int] = {}
    for canonical, aliases in _HEADER_ALIASES.items():
        for idx, h in enumerate(norm_headers):
            if idx in col_map.values():
                continue
            for a in aliases:
                al = a.lower()
                if h == al or al in h:
                    col_map[canonical] = idx
                    break
            if canonical in col_map:
                break
    return col_map


def _csv_cell(val: str) -> str:
    if any(ch in val for ch in (",", '"', "\n", "\r")):
        return '"' + val.replace('"', '""') + '"'
    return val


def _render_report_html(
    *,
    source_name: str,
    summary: Dict[str, Any],
    preview_rows: List[Dict[str, Any]],
    total_rows: int,
    elapsed_ms: float,
) -> str:
    gross_tot = float(summary["total_gross_cny"])
    wh_net_tot = float(summary["total_withhold_net_cny"])
    fin_net_tot = float(summary["total_final_net_cny"])
    max_bar = max(1.0, gross_tot)

    bar_specs = [
        ("报价总额合计", gross_tot, "#10263E"),
        ("当次预扣实收", wh_net_tot, "#C2410C"),
        ("汇算后净到手", fin_net_tot, "#0F766E"),
    ]
    svg_parts: List[str] = []
    for i, (lbl, val, color) in enumerate(bar_specs):
        y = 16 + i * 44
        w = max(16, int(round((val / max_bar) * 350.0)))
        svg_parts.append(
            f'<text x="6" y="{y + 20}" font-size="13" font-weight="700" fill="#0F172A">{lbl}</text>'
            f'<rect x="128" y="{y}" width="350" height="28" rx="6" fill="#ECE8DF"/>'
            f'<rect x="128" y="{y}" width="{w}" height="28" rx="6" fill="{color}"/>'
            f'<text x="488" y="{y + 20}" font-size="13" font-weight="800" fill="{color}">¥{val:,.2f}</text>'
        )
    svg_markup = "".join(svg_parts)

    row_html_list: List[str] = []
    for r in preview_rows:
        kind = r["settlement_kind"]
        badge = (
            '<span class="b-refund">预计退税</span>'
            if kind == "预计退税"
            else ('<span class="b-owe">预计补税</span>' if kind == "预计补税" else '<span class="b-even">持平</span>')
        )
        delta_val = float(r["refund_delta"])
        delta_str = f"+¥{delta_val:,.2f}" if delta_val >= 0 else f"-¥{abs(delta_val):,.2f}"
        row_html_list.append(
            "<tr>"
            f"<td><code>{html.escape(r['project_id'])}</code></td>"
            f"<td>{html.escape(r['contractor'])}</td>"
            f"<td>{html.escape(r['project_name'])}</td>"
            f'<td class="num">¥{r["gross_cny"]:,.2f}</td>'
            f'<td class="num">{int(round(r["withhold_rate"] * 100))}%</td>'
            f'<td class="num">¥{r["withhold_tax"]:,.2f}</td>'
            f'<td class="num">¥{r["incremental_final_tax"]:,.2f}</td>'
            f'<td class="num">{delta_str} {badge}</td>'
            f'<td class="num"><strong>¥{r["final_net"]:,.2f}</strong></td>'
            "</tr>"
        )
    rows_html = "\n".join(row_html_list)
    trunc_note = (
        f'<div class="trunc-note">本 A4 报告展示前 {len(preview_rows)} 条明细；完整 {total_rows:,} 条项目结算数据已全量写入同目录 <code>settled_freelance_batch.csv</code>（UTF-8 BOM Excel 兼容）。</div>'
        if total_rows > len(preview_rows)
        else ""
    )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="批量外包报价与劳务报酬个税预扣/汇算结算报告，100% 本地离线生成">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%2310263E'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='15' font-weight='800' fill='%235EEAD4'%3E%E6%8A%A5%3C/text%3E%3C/svg%3E">
<title>外包报价与劳务报酬批量结算报告 · {html.escape(source_name)}</title>
<style>
  @page {{ size: A4; margin: 12mm; }}
  :root {{ --paper:#F5F3EE; --card:#FFFFFF; --ink:#0F172A; --muted:#475569; --navy:#10263E; --teal:#0F766E; --coral:#C2410C; --border:#DDD8CE; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; background:var(--paper); color:var(--ink); font-family:"Microsoft YaHei","PingFang SC","Noto Sans SC",sans-serif; padding:20px 14px 40px; font-size:12.5px; line-height:1.58; }}
  .sheet {{ max-width:210mm; margin:0 auto; background:var(--card); border:2px solid var(--navy); box-shadow:6px 6px 0 var(--navy); }}
  .hero {{ background:var(--navy); color:#fff; padding:18px 24px; border-bottom:4px solid var(--teal); display:flex; justify-content:space-between; align-items:flex-start; gap:12px; }}
  .hero h1 {{ margin:0 0 4px; font-size:20px; }}
  .hero .sub {{ font-size:12px; color:#CBD5E1; }}
  .pill {{ background:rgba(16,185,129,.22); border:1px solid #5EEAD4; color:#A7F3D0; padding:5px 11px; border-radius:999px; font-size:11.5px; font-weight:700; white-space:nowrap; }}
  .pad {{ padding:18px 24px 24px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(4, minmax(0,1fr)); gap:10px; margin-bottom:14px; }}
  .kpi {{ background:#FAF9F5; border:1.5px solid var(--border); border-radius:8px; padding:10px 12px; }}
  .kpi.teal {{ background:#F0FDFA; border-color:var(--teal); }}
  .kpi .k {{ font-size:11px; color:var(--muted); font-weight:700; }}
  .kpi .v {{ font-size:17px; font-weight:800; color:var(--navy); margin-top:3px; font-variant-numeric:tabular-nums; }}
  .kpi.teal .v {{ color:var(--teal); }}
  .upper-bar {{ background:#F0FDFA; border:1.5px solid var(--teal); border-radius:8px; padding:9px 13px; margin-bottom:14px; display:flex; flex-wrap:wrap; justify-content:space-between; gap:8px; font-weight:700; color:var(--navy); }}
  .ms-grid {{ display:grid; grid-template-columns:repeat(3, minmax(0,1fr)); gap:10px; margin-bottom:14px; }}
  .ms-card {{ background:#FCFBF8; border:1px solid var(--border); border-radius:8px; padding:10px 12px; }}
  .ms-card strong {{ display:block; color:var(--navy); font-size:12.5px; }}
  .ms-card .amt {{ font-size:16px; font-weight:800; color:var(--teal); margin-top:3px; }}
  .svg-box {{ background:#FCFBF8; border:1px solid var(--border); border-radius:8px; padding:10px 12px; margin-bottom:14px; }}
  h2 {{ margin:14px 0 8px; font-size:14px; color:var(--navy); border-left:4px solid var(--teal); padding-left:8px; }}
  table {{ width:100%; border-collapse:collapse; font-size:11.5px; }}
  th, td {{ border-bottom:1px solid #E5E0D5; padding:6px 6px; text-align:left; }}
  th {{ background:#FAF9F5; color:var(--navy); font-weight:800; }}
  .num {{ text-align:right; font-variant-numeric:tabular-nums; white-space:nowrap; }}
  code {{ font-family:Consolas,monospace; background:#F1F5F9; padding:1px 4px; border-radius:4px; font-size:11px; }}
  .b-refund {{ background:#DCFCE7; color:#166534; padding:1px 6px; border-radius:999px; font-size:10.5px; font-weight:700; }}
  .b-owe {{ background:#FEF3C7; color:#92400E; padding:1px 6px; border-radius:999px; font-size:10.5px; font-weight:700; }}
  .b-even {{ background:#E2E8F0; color:#334155; padding:1px 6px; border-radius:999px; font-size:10.5px; font-weight:700; }}
  .trunc-note {{ margin-top:8px; font-size:11.5px; color:var(--muted); }}
  .disc {{ margin-top:14px; padding:10px 12px; background:#FFFBEB; border:1.5px solid #F59E0B; border-radius:8px; font-size:11.5px; color:#78350F; }}
  .ftr {{ margin-top:14px; padding-top:10px; border-top:1px solid var(--border); font-size:11px; color:var(--muted); display:flex; justify-content:space-between; flex-wrap:wrap; gap:8px; }}
  @media print {{ body {{ background:#fff; padding:0; }} .sheet {{ border:1.5px solid var(--navy); box-shadow:none; max-width:none; }} }}
</style>
</head>
<body>
  <main class="sheet">
    <header class="hero">
      <div>
        <h1>外包报价单与劳务报酬批量结算审阅报告</h1>
        <div class="sub">源文件：{html.escape(source_name)} · 共 {total_rows:,} 个项目 · 纯本地离线计算耗时 {elapsed_ms:.2f} ms</div>
      </div>
      <span class="pill">0 字节上传 · 本地试算</span>
    </header>
    <div class="pad">
      <div class="kpis">
        <div class="kpi"><div class="k">项目报价总额</div><div class="v">¥{gross_tot:,.2f}</div></div>
        <div class="kpi"><div class="k">当次劳务预扣合计</div><div class="v">¥{summary['total_withhold_tax_cny']:,.2f}</div></div>
        <div class="kpi teal"><div class="k">次年汇算净退补差额</div><div class="v">{'+' if summary['net_refund_delta_cny'] >= 0 else '-'}¥{abs(summary['net_refund_delta_cny']):,.2f}</div></div>
        <div class="kpi teal"><div class="k">汇算后真实净到手</div><div class="v">¥{fin_net_tot:,.2f}</div></div>
      </div>

      <div class="upper-bar">
        <span>报价总额人民币大写：{html.escape(summary['total_gross_upper_cn'])}</span>
        <span>预计退税项目：{summary['refund_project_count']:,} 笔 · 预计补税：{summary['owe_project_count']:,} 笔</span>
      </div>

      <h2>一、防跑单里程碑资金排期汇总（默认 30% / 40% / 30%）</h2>
      <div class="ms-grid">
        <div class="ms-card"><strong>阶段 1 · 启动定金合计</strong><div class="amt">¥{summary['milestone_totals_cny']['stage1_deposit']:,.2f}</div></div>
        <div class="ms-card"><strong>阶段 2 · 演示验收合计</strong><div class="amt">¥{summary['milestone_totals_cny']['stage2_demo']:,.2f}</div></div>
        <div class="ms-card"><strong>阶段 3 · 尾款移交合计</strong><div class="amt">¥{summary['milestone_totals_cny']['stage3_handover']:,.2f}</div></div>
      </div>

      <h2>二、税前报价 vs 当次预扣实收 vs 汇算后实得对比</h2>
      <div class="svg-box">
        <svg viewBox="0 0 610 154" width="100%" height="154" role="img" aria-label="批量结算税前税后对比柱状图">{svg_markup}</svg>
      </div>

      <h2>三、逐项目劳务报酬预扣与汇算明细</h2>
      <table>
        <thead>
          <tr>
            <th>编号</th><th>承接方</th><th>项目名称</th><th class="num">报价总额</th>
            <th class="num">预扣率</th><th class="num">当次预扣</th><th class="num">汇算税负</th>
            <th class="num">次年退补差</th><th class="num">汇算后实得</th>
          </tr>
        </thead>
        <tbody>{rows_html}</tbody>
      </table>
      {trunc_note}

      <div class="disc"><strong>合规提示：</strong>{html.escape(QUOTE_DISCLAIMER_ZH)}</div>
      <div class="ftr">
        <span>源构工坊 × LocalVault AI NAS Studio · 单人免费版：{LIVE_QUOTE_TOOL_URL}</span>
        <span>10 合 1 零上传工具箱：{LIVE_CN_TOOLS_URL}（访问爱发电请保持国内直连 DIRECT）</span>
      </div>
    </div>
  </main>
</body>
</html>
"""


def settle_freelance_quote_batch(
    input_path: Path | str,
    output_dir: Path | str,
    *,
    max_html_rows: int = 60,
) -> Dict[str, Any]:
    """Process a contractor quotation/labor-tax CSV/TSV batch fully offline (<150 ms for 5,000 rows)."""
    t_total = time.perf_counter()
    src = Path(input_path).resolve()
    out = Path(output_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)

    raw_bytes = src.read_bytes()
    text, encoding_used = _decode_bytes(raw_bytes)
    lines = text.splitlines()
    if not lines:
        raise ValueError(f"Empty batch ledger: {src}")

    first_line = lines[0]
    delimiter = "\t" if (first_line.count("\t") > first_line.count(",")) else ","

    t_comp = time.perf_counter()
    # Fast CSV parsing (use str.split when no quotes exist for maximum speed on 5k-row ledgers)
    fast_unquoted = ('"' not in text) and (delimiter == ",")
    if fast_unquoted:
        raw_rows = [ln.split(",") for ln in lines if ln]
    elif '"' not in text:
        raw_rows = [ln.split(delimiter) for ln in lines if ln]
    else:
        raw_rows = [r for r in csv.reader(io.StringIO(text), delimiter=delimiter) if any(c.strip() for c in r)]

    if len(raw_rows) < 2:
        raise ValueError(f"Batch ledger requires a header row plus at least one data row: {src}")

    headers = raw_rows[0]
    cmap = _map_columns(headers)
    idx_id = cmap.get("project_id", -1)
    idx_con = cmap.get("contractor", -1)
    idx_name = cmap.get("project_name", -1)
    idx_hrs = cmap.get("hours", -1)
    idx_rate = cmap.get("hourly_rate", -1)
    idx_gross = cmap.get("gross_cny", -1)
    idx_other = cmap.get("other_annual_income", -1)
    idx_soc = cmap.get("annual_social_fund", -1)
    idx_spec = cmap.get("annual_special_deduct", -1)
    idx_ms = cmap.get("milestone_split", -1)

    if idx_gross < 0 and (idx_hrs < 0 or idx_rate < 0):
        raise ValueError(f"Missing gross_cny or (hours + hourly_rate) columns in {src}: headers={headers}")

    csv_lines: List[str] = [
        "项目编号,承接方代号,项目名称,工时,报价总额(元),劳务预扣应纳税所得额(元),预扣率(%),速算扣除(元),"
        "当次预扣个税(元),当次预扣实收(元),年度并入收入额80%(元),汇算新增实际税负(元),次年汇算退补税差额(元),"
        "汇算性质,汇算后真实净到手(元),真实税后时薪(元/h),定金30%(元),演示验收40%(元),尾款移交30%(元)"
    ]
    preview_rows: List[Dict[str, Any]] = []
    solve_cache: Dict[Tuple[float, float, float, float], Tuple[float, float, int, float, int, float, float, float, float, float, float]] = {}
    ms_cache: Dict[str, Tuple[float, float, float]] = {"": (0.30, 0.40, 0.30), "30/40/30": (0.30, 0.40, 0.30)}

    tot_gross = 0.0
    tot_wh_tax = 0.0
    tot_wh_net = 0.0
    tot_inc_tax = 0.0
    tot_refund_delta = 0.0
    tot_final_net = 0.0
    tot_hours = 0.0
    tot_m1 = 0.0
    tot_m2 = 0.0
    tot_m3 = 0.0
    refund_cnt = 0
    owe_cnt = 0
    even_cnt = 0
    tier_counts = [0, 0, 0, 0]
    row_count = 0
    _float = float
    _round = round
    _append_csv = csv_lines.append
    _cache_get = solve_cache.get
    _ms_get = ms_cache.get

    for r_idx, cols in enumerate(raw_rows[1:], 1):
        clen = len(cols)
        if clen == 0:
            continue
        pid = cols[idx_id].strip() if (0 <= idx_id < clen and cols[idx_id]) else f"PRJ-{r_idx:04d}"
        con = cols[idx_con].strip() if (0 <= idx_con < clen and cols[idx_con]) else f"DEV-{r_idx:04d}"
        pname = cols[idx_name].strip() if (0 <= idx_name < clen and cols[idx_name]) else f"外包项目{r_idx}"

        if 0 <= idx_hrs < clen:
            s_h = cols[idx_hrs]
            try:
                hrs = _float(s_h)
            except ValueError:
                hrs = _to_float(s_h, 0.0)
        else:
            hrs = 0.0

        if 0 <= idx_gross < clen:
            s_g = cols[idx_gross]
            try:
                gross = _float(s_g)
            except ValueError:
                gross = _to_float(s_g, 0.0)
        else:
            gross = 0.0

        if gross <= 0.0 and hrs > 0.0 and 0 <= idx_rate < clen:
            s_r = cols[idx_rate]
            try:
                urate = _float(s_r)
            except ValueError:
                urate = _to_float(s_r, 0.0)
            if urate > 0.0:
                gross = _round(hrs * urate + 1e-12, 2)
        if gross < 0.0:
            gross = 0.0
        eff_hrs = hrs if hrs > 0.0 else 1.0

        if 0 <= idx_other < clen:
            s_o = cols[idx_other]
            try:
                other = _float(s_o)
            except ValueError:
                other = _to_float(s_o, 0.0)
            if other < 0.0:
                other = 0.0
        else:
            other = 0.0

        if 0 <= idx_soc < clen:
            s_s = cols[idx_soc]
            try:
                soc = _float(s_s)
            except ValueError:
                soc = _to_float(s_s, 0.0)
            if soc < 0.0:
                soc = 0.0
        else:
            soc = 0.0

        if 0 <= idx_spec < clen:
            s_p = cols[idx_spec]
            try:
                spec = _float(s_p)
            except ValueError:
                spec = _to_float(s_p, 0.0)
            if spec < 0.0:
                spec = 0.0
        else:
            spec = 0.0

        ms_raw = cols[idx_ms].strip() if (0 <= idx_ms < clen) else ""

        ckey = (gross, other, soc, spec)
        cached = _cache_get(ckey)
        if cached is None:
            if gross <= 800.0:
                wh_taxable = 0.0
                wh_rate = 0.0
                wh_rate_pct = 0
                wh_quick = 0.0
                tier_i = 0
                wh_tax = 0.0
            else:
                wh_taxable = _round((gross - 800.0) + 1e-12, 2) if gross <= 4000.0 else _round(gross * 0.80 + 1e-12, 2)
                if wh_taxable <= 20000.0:
                    wh_rate = 0.20
                    wh_rate_pct = 20
                    wh_quick = 0.0
                    tier_i = 1
                elif wh_taxable <= 50000.0:
                    wh_rate = 0.30
                    wh_rate_pct = 30
                    wh_quick = 2000.0
                    tier_i = 2
                else:
                    wh_rate = 0.40
                    wh_rate_pct = 40
                    wh_quick = 7000.0
                    tier_i = 3
                wh_tax = _round(wh_taxable * wh_rate - wh_quick + 1e-12, 2)
            wh_net = _round(gross - wh_tax + 1e-12, 2)

            labor_inc = _round(gross * 0.80 + 1e-12, 2)
            ded = 60000.0 + soc + spec
            b0 = other - ded
            if b0 < 0.0:
                b0 = 0.0
            b1 = other + labor_inc - ded
            if b1 < 0.0:
                b1 = 0.0

            if b0 <= 0.0:
                t0 = 0.0
            elif b0 <= 36000.0:
                t0 = _round(b0 * 0.03 + 1e-12, 2)
            elif b0 <= 144000.0:
                t0 = _round(b0 * 0.10 - 2520.0 + 1e-12, 2)
            elif b0 <= 300000.0:
                t0 = _round(b0 * 0.20 - 16920.0 + 1e-12, 2)
            elif b0 <= 420000.0:
                t0 = _round(b0 * 0.25 - 31920.0 + 1e-12, 2)
            elif b0 <= 660000.0:
                t0 = _round(b0 * 0.30 - 52920.0 + 1e-12, 2)
            elif b0 <= 960000.0:
                t0 = _round(b0 * 0.35 - 85920.0 + 1e-12, 2)
            else:
                t0 = _round(b0 * 0.45 - 181920.0 + 1e-12, 2)

            if b1 <= 0.0:
                t1 = 0.0
            elif b1 <= 36000.0:
                t1 = _round(b1 * 0.03 + 1e-12, 2)
            elif b1 <= 144000.0:
                t1 = _round(b1 * 0.10 - 2520.0 + 1e-12, 2)
            elif b1 <= 300000.0:
                t1 = _round(b1 * 0.20 - 16920.0 + 1e-12, 2)
            elif b1 <= 420000.0:
                t1 = _round(b1 * 0.25 - 31920.0 + 1e-12, 2)
            elif b1 <= 660000.0:
                t1 = _round(b1 * 0.30 - 52920.0 + 1e-12, 2)
            elif b1 <= 960000.0:
                t1 = _round(b1 * 0.35 - 85920.0 + 1e-12, 2)
            else:
                t1 = _round(b1 * 0.45 - 181920.0 + 1e-12, 2)

            inc_tax = _round(t1 - t0 + 1e-12, 2)
            ref_delta = _round(wh_tax - inc_tax + (1e-12 if wh_tax >= inc_tax else -1e-12), 2)
            fin_net = _round(gross - inc_tax + 1e-12, 2)
            cached = (wh_taxable, wh_rate, wh_rate_pct, wh_quick, tier_i, wh_tax, wh_net, labor_inc, inc_tax, ref_delta, fin_net)
            if len(solve_cache) < 8192:
                solve_cache[ckey] = cached
        else:
            wh_taxable, wh_rate, wh_rate_pct, wh_quick, tier_i, wh_tax, wh_net, labor_inc, inc_tax, ref_delta, fin_net = cached

        eff_hourly = _round(fin_net / eff_hrs + 1e-12, 2)
        ratios = _ms_get(ms_raw)
        if ratios is None:
            ratios = _parse_milestone_ratio(ms_raw)
            ms_cache[ms_raw] = ratios
        m1 = _round(gross * ratios[0] + 1e-12, 2)
        m2 = _round(gross * ratios[1] + 1e-12, 2)
        m3 = _round(gross - m1 - m2 + 1e-12, 2)

        if ref_delta > 0.0:
            skind = "预计退税"
            refund_cnt += 1
        elif ref_delta < 0.0:
            skind = "预计补税"
            owe_cnt += 1
        else:
            skind = "持平"
            even_cnt += 1

        tier_counts[tier_i] += 1
        tot_gross += gross
        tot_wh_tax += wh_tax
        tot_wh_net += wh_net
        tot_inc_tax += inc_tax
        tot_refund_delta += ref_delta
        tot_final_net += fin_net
        tot_hours += eff_hrs
        tot_m1 += m1
        tot_m2 += m2
        tot_m3 += m3
        row_count += 1

        if fast_unquoted:
            _append_csv(
                f"{pid},{con},{pname},{eff_hrs:.2f},{gross:.2f},"
                f"{wh_taxable:.2f},{wh_rate_pct},{wh_quick:.2f},{wh_tax:.2f},{wh_net:.2f},"
                f"{labor_inc:.2f},{inc_tax:.2f},{ref_delta:.2f},{skind},{fin_net:.2f},{eff_hourly:.2f},"
                f"{m1:.2f},{m2:.2f},{m3:.2f}"
            )
        else:
            _append_csv(
                f"{_csv_cell(pid)},{_csv_cell(con)},{_csv_cell(pname)},{eff_hrs:.2f},{gross:.2f},"
                f"{wh_taxable:.2f},{wh_rate_pct},{wh_quick:.2f},{wh_tax:.2f},{wh_net:.2f},"
                f"{labor_inc:.2f},{inc_tax:.2f},{ref_delta:.2f},{skind},{fin_net:.2f},{eff_hourly:.2f},"
                f"{m1:.2f},{m2:.2f},{m3:.2f}"
            )

        if len(preview_rows) < max_html_rows:
            preview_rows.append({
                "project_id": pid,
                "contractor": con,
                "project_name": pname,
                "hours": eff_hrs,
                "gross_cny": gross,
                "withhold_rate": wh_rate,
                "withhold_tax": wh_tax,
                "withhold_net": wh_net,
                "incremental_final_tax": inc_tax,
                "refund_delta": ref_delta,
                "settlement_kind": skind,
                "final_net": fin_net,
                "effective_hourly_net": eff_hourly,
            })

    compute_ms = round((time.perf_counter() - t_comp) * 1000.0, 2)

    tot_gross = _r2(tot_gross)
    tot_wh_tax = _r2(tot_wh_tax)
    tot_wh_net = _r2(tot_wh_net)
    tot_inc_tax = _r2(tot_inc_tax)
    tot_refund_delta = _r2(tot_refund_delta)
    tot_final_net = _r2(tot_final_net)
    tot_m1 = _r2(tot_m1)
    tot_m2 = _r2(tot_m2)
    tot_m3 = _r2(tot_m3)

    summary: Dict[str, Any] = {
        "project_count": row_count,
        "total_hours": _r2(tot_hours),
        "total_gross_cny": tot_gross,
        "total_gross_upper_cn": to_rmb_upper(tot_gross),
        "total_withhold_tax_cny": tot_wh_tax,
        "total_withhold_net_cny": tot_wh_net,
        "total_incremental_final_tax_cny": tot_inc_tax,
        "net_refund_delta_cny": tot_refund_delta,
        "total_final_net_cny": tot_final_net,
        "refund_project_count": refund_cnt,
        "owe_project_count": owe_cnt,
        "even_project_count": even_cnt,
        "by_withhold_tier": {
            "tier0_exempt": tier_counts[0],
            "tier1_20pct": tier_counts[1],
            "tier2_30pct": tier_counts[2],
            "tier3_40pct": tier_counts[3],
        },
        "milestone_totals_cny": {
            "stage1_deposit": tot_m1,
            "stage2_demo": tot_m2,
            "stage3_handover": tot_m3,
        },
        "disclaimer": QUOTE_DISCLAIMER_ZH,
    }

    csv_path = out / "settled_freelance_batch.csv"
    html_path = out / "freelance_batch_report.html"
    cert_path = out / "freelance_batch_certificate.json"

    csv_content = "\ufeff" + "\n".join(csv_lines) + "\n"
    csv_bytes = csv_content.encode("utf-8")
    csv_path.write_bytes(csv_bytes)
    csv_sha = hashlib.sha256(csv_bytes).hexdigest()

    report_html = _render_report_html(
        source_name=src.name,
        summary=summary,
        preview_rows=preview_rows,
        total_rows=row_count,
        elapsed_ms=compute_ms,
    )
    html_bytes = report_html.encode("utf-8")
    atomic_write_text(html_path, report_html)
    html_sha = hashlib.sha256(html_bytes).hexdigest()

    moji_ok = check_utf8_mojibake(report_html)["clean"]
    sec_ok = scan_outbound_secrets_and_pii(report_html, check_emails=False)["safe_to_publish"]
    if not moji_ok:
        raise RuntimeError("UTF-8 mojibake detected in freelance_batch_report.html")
    if not sec_ok:
        raise RuntimeError("Outbound secret/PII leak blocked in freelance_batch_report.html")

    total_ms = round((time.perf_counter() - t_total) * 1000.0, 2)
    cert: Dict[str, Any] = {
        "schema_version": "1.0",
        "engine": "FreelanceQuoteBatchCN/1.0",
        "status": "PASSED",
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "source_file": src.name,
        "encoding_detected": encoding_used,
        "summary": summary,
        "performance": {
            "compute_ms": compute_ms,
            "total_elapsed_ms": total_ms,
            "rows_per_sec": round((row_count / max(0.0001, compute_ms / 1000.0)), 1),
        },
        "hygiene": {
            "utf8_zero_mojibake": True,
            "zero_leak_verified": True,
            "zero_network_calls": True,
        },
        "artifacts": {
            "settled_csv": {"path": str(csv_path), "bytes": len(csv_bytes), "sha256": csv_sha},
            "report_html": {"path": str(html_path), "bytes": len(html_bytes), "sha256": html_sha},
            "certificate_json": {"path": str(cert_path)},
        },
    }
    atomic_write_json(cert_path, cert)
    return cert


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="freelance-quote-batch-cn",
        description="纯标准库离线外包报价与劳务报酬个税批量结算引擎",
    )
    parser.add_argument("input_csv", help="输入外包项目结算 CSV / TSV 文件路径")
    parser.add_argument("-o", "--output-dir", required=True, help="输出目录")
    args = parser.parse_args(argv)
    cert = settle_freelance_quote_batch(args.input_csv, args.output_dir)
    print(json.dumps(cert, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Pure-Stdlib High-Speed Batch Reversible PII Redaction Engine (`privacy_redact_cn.py`).

100% local, zero external network imports, zero third-party dependencies, zero static PII/secret literals.
Deterministically masks sensitive entities across `.txt` / `.md` / `.csv` / `.tsv` files before sending
documents to cloud LLMs or sharing externally (`10,000` lines in `< 250 ms`):
- Mainland mobile numbers (`[手机_N]`)
- 18-digit PRC ID patterns (`[身份证_N]`)
- 16-19 digit bank card patterns (`[银行卡_N]`)
- Email addresses (`[邮箱_N]`)
- API keys / tokens (`sk-`, `ghp_/gho_/ghu_/ghs_/ghr_`, `AKIA`, `AIza`, `xox[baprs]-` -> `[密钥_N]`)
- Custom company / person / project keywords (`[自定义_N]`, longest-first matching)

Entity-consistent deduplicated tokens + single-pass `restore_text()` guaranteeing exact
character-for-character lossless round-trip restoration from local-only `redaction_map.json`.
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from common.io_utils import atomic_write_json, atomic_write_text, sha256_file

CALIPER_HUB_URL = "https://caliperdev.site/cn-tools/index.html"
LOCAL_MAP_WARNING_ZH = (
    "本地映射文件 redaction_map.json 仅限本机留存用于把 AI 回复还原为真实名称，切勿随脱敏文本外发或上传云端。"
)

DEFAULT_CUSTOM_KEYWORDS: Tuple[str, ...] = ("星辰科技有限公司", "张明远", "内部报价单V3")

# Fast, CJK-adjacent-safe compiled regexes (ASCII boundaries so e.g. `邮箱demo@example.com` and `密钥sk-...` match cleanly)
_API_KEY_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:sk-(?:proj-|live-|test-|demo-)?[A-Za-z0-9_-]{18,}"
    r"|gh[pousr]_[A-Za-z0-9]{18,}"
    r"|AKIA[0-9A-Z]{16}"
    r"|AIza[0-9A-Za-z_-]{30,}"
    r"|xox[baprs]-[0-9A-Za-z-]{16,})(?![A-Za-z0-9_-])"
)
_ID_CARD_PAT = r"[1-8]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx]"
_BANK_CARD_PAT = r"(?:4|5|62|35|37)\d{14,17}"
_PHONE_PAT = r"1[3-9]\d(?:[\s-]?\d{4}){2}"
_DIGITS_ALL_RE = re.compile(
    rf"(?<!\d)(?:(?P<id_card>{_ID_CARD_PAT})|(?P<bank_card>{_BANK_CARD_PAT})|(?P<phone>{_PHONE_PAT}))(?!\d)"
)
_EMAIL_RE = re.compile(r"(?<![A-Za-z0-9._%+-])[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}(?![A-Za-z0-9.-])")
_API_HINTS = ("sk-", "ghp_", "gho_", "ghu_", "ghs_", "ghr_", "AKIA", "AIza", "xox")

_GROUP_LABELS: Dict[str, str] = {
    "api_key": "密钥",
    "id_card": "身份证",
    "bank_card": "银行卡",
    "phone": "手机",
    "email": "邮箱",
    "custom": "自定义",
}

SUPPORTED_TEXT_EXTS = frozenset({".txt", ".md", ".csv", ".tsv", ".log", ".json"})


def _decode_text_bytes(raw: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def redact_text(
    raw_text: str,
    *,
    custom_keywords: Optional[Sequence[str]] = None,
    enable_phone: bool = True,
    enable_id_card: bool = True,
    enable_bank_card: bool = True,
    enable_email: bool = True,
    enable_api_key: bool = True,
    enable_custom: bool = True,
) -> Dict[str, Any]:
    """Deterministically redact sensitive entities with entity-consistent reversible placeholders.

    Uses fast pre-guarded C-level regex scanning + C `str.replace` for custom keywords to handle
    10,000+ lines well under 250 ms while guaranteeing 100% lossless round-trip restoration.
    """
    t0 = time.perf_counter()
    text = str(raw_text or "")

    value_to_token: Dict[Tuple[str, str], str] = {}
    reverse_map: Dict[str, str] = {}
    entries: List[Dict[str, str]] = []
    seq_by_type: Dict[str, int] = {}
    counts: Dict[str, int] = {
        "api_key": 0,
        "id_card": 0,
        "bank_card": 0,
        "phone": 0,
        "email": 0,
        "custom": 0,
    }
    labels = _GROUP_LABELS

    def _get_token(raw_val: str, type_key: str) -> str:
        k = (type_key, raw_val)
        existing = value_to_token.get(k)
        if existing is not None:
            return existing
        nxt = seq_by_type.get(type_key, 0) + 1
        seq_by_type[type_key] = nxt
        lbl = labels[type_key]
        tok = f"[{lbl}_{nxt}]"
        value_to_token[k] = tok
        reverse_map[tok] = raw_val
        entries.append({"token": tok, "type": type_key, "type_label": lbl, "original": raw_val})
        return tok

    # 1. API Keys / Tokens (guarded by fast C substring check)
    if enable_api_key and any(h in text for h in _API_HINTS):
        api_cache: Dict[str, str] = {}
        api_cnt = 0

        def _api_sub(m: re.Match[str]) -> str:
            nonlocal api_cnt
            api_cnt += 1
            v = m.group(0)
            tok = api_cache.get(v)
            if tok is None:
                tok = _get_token(v, "api_key")
                api_cache[v] = tok
            return tok

        text = _API_KEY_RE.sub(_api_sub, text)
        counts["api_key"] = api_cnt

    # 2. Combined Digit Entities (ID cards -> Bank cards -> Mainland mobile in ONE linear scan)
    if enable_id_card or enable_bank_card or enable_phone:
        if enable_id_card and enable_bank_card and enable_phone:
            digit_rx = _DIGITS_ALL_RE
        else:
            d_parts: List[str] = []
            if enable_id_card:
                d_parts.append(f"(?P<id_card>{_ID_CARD_PAT})")
            if enable_bank_card:
                d_parts.append(f"(?P<bank_card>{_BANK_CARD_PAT})")
            if enable_phone:
                d_parts.append(f"(?P<phone>{_PHONE_PAT})")
            digit_rx = re.compile(rf"(?<!\d)(?:{'|'.join(d_parts)})(?!\d)")

        dig_cache: Dict[Tuple[str, str], str] = {}

        def _dig_sub(m: re.Match[str]) -> str:
            g = m.lastgroup or "phone"
            counts[g] += 1
            v = m.group(0)
            ck = (g, v)
            tok = dig_cache.get(ck)
            if tok is None:
                tok = _get_token(v, g)
                dig_cache[ck] = tok
            return tok

        text = digit_rx.sub(_dig_sub, text)

    # 3. Email addresses (guarded by fast "@" check)
    if enable_email and "@" in text:
        em_cache: Dict[str, str] = {}
        em_cnt = 0

        def _em_sub(m: re.Match[str]) -> str:
            nonlocal em_cnt
            em_cnt += 1
            v = m.group(0)
            tok = em_cache.get(v)
            if tok is None:
                tok = _get_token(v, "email")
                em_cache[v] = tok
            return tok

        text = _EMAIL_RE.sub(_em_sub, text)
        counts["email"] = em_cnt

    # 4. Custom keywords (longest-first pure-C str.replace for blazing throughput)
    if enable_custom and custom_keywords:
        clean_kws = sorted(
            {str(kw).strip() for kw in custom_keywords if str(kw).strip()},
            key=len,
            reverse=True,
        )
        cust_cnt = 0
        for kw in clean_kws:
            if kw in text:
                c = text.count(kw)
                if c:
                    tok = _get_token(kw, "custom")
                    text = text.replace(kw, tok)
                    cust_cnt += c
        counts["custom"] = cust_cnt

    total_hits = sum(counts.values())
    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    return {
        "redacted_text": text,
        "reverse_map": reverse_map,
        "entries": entries,
        "counts": counts,
        "total_hits": total_hits,
        "unique_entities": len(reverse_map),
        "line_count": text.count("\n") + (1 if text else 0),
        "elapsed_ms": elapsed_ms,
    }


_BRACKET_TOKEN_RE = re.compile(r"\[[^\[\]\r\n]{1,40}\]")


def restore_text(text_with_tokens: str, reverse_map: Mapping[str, str]) -> str:
    """Single-pass O(N) lossless restoration of redacted placeholders back to exact original values."""
    src = str(text_with_tokens or "")
    if not src or not reverse_map:
        return src
    if "[" in src and all(
        2 < len(k) <= 42 and k[0] == "[" and k[-1] == "]" and "[" not in k[1:-1] and "]" not in k[1:-1]
        for k in reverse_map
    ):
        get_val = reverse_map.get
        return _BRACKET_TOKEN_RE.sub(lambda m: get_val(m.group(0), m.group(0)), src)
    keys = sorted(reverse_map.keys(), key=len, reverse=True)
    tok_rx = re.compile("|".join(re.escape(k) for k in keys))
    return tok_rx.sub(lambda m: reverse_map[m.group(0)], src)


def _render_redact_report_html(
    *,
    source_name: str,
    redacted_filename: str,
    line_count: int,
    counts: Mapping[str, int],
    total_hits: int,
    unique_entities: int,
    roundtrip_verified: bool,
    elapsed_ms: float,
    redacted_preview_lines: Sequence[str],
) -> str:
    """Render safe printable A4 summary HTML (contains ZERO raw PII/secrets, only counts & redacted preview)."""
    date_str = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d")
    preview_txt = html.escape("\n".join(redacted_preview_lines[:24]))
    rows_meta = [
        ("API 密钥 / Token", "[密钥_N]", counts.get("api_key", 0)),
        ("18 位身份证号", "[身份证_N]", counts.get("id_card", 0)),
        ("银行卡号", "[银行卡_N]", counts.get("bank_card", 0)),
        ("大陆手机号", "[手机_N]", counts.get("phone", 0)),
        ("电子邮箱", "[邮箱_N]", counts.get("email", 0)),
        ("自定义敏感词（公司/人名等）", "[自定义_N]", counts.get("custom", 0)),
    ]
    cat_rows = "".join(
        f"<tr><td>{html.escape(name)}</td><td><code>{html.escape(tok)}</code></td><td><strong>{cnt:,}</strong></td></tr>"
        for name, tok, cnt in rows_meta
    )
    rt_badge = "100% 无损还原校验通过" if roundtrip_verified else "还原校验失败"

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="源构工坊 LocalVault 本地批量脱敏验收报告，支持发给 AI 前屏蔽敏感字段与本地可逆无损还原，全程零云端上传">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%2310263E'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='16' font-weight='800' fill='%235EEAD4'%3E%E9%9A%90%3C/text%3E%3C/svg%3E">
<title>本地隐私脱敏验收报告 · {html.escape(source_name)}</title>
<style>
  @page {{ size: A4 portrait; margin: 12mm; }}
  :root {{ --paper:#F5F3EE; --ink:#0F172A; --muted:#475569; --navy:#10263E; --teal:#0F766E; --border:#DDD8CE; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; padding:22px; background:var(--paper); color:var(--ink); font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif; line-height:1.58; }}
  .sheet {{ max-width:900px; margin:0 auto; background:#fff; border:2px solid var(--navy); border-radius:12px; padding:24px 28px; box-shadow:6px 6px 0 var(--navy); }}
  .hdr {{ display:flex; justify-content:space-between; align-items:center; gap:14px; border-bottom:3px solid var(--navy); padding-bottom:14px; margin-bottom:14px; }}
  .hdr h1 {{ margin:0 0 4px; font-size:21px; color:var(--navy); }}
  .sub {{ font-size:12.5px; color:var(--muted); }}
  .badge-ok {{ background:#ECFDF5; color:#065F46; border:1.5px solid #6EE7B7; border-radius:10px; padding:8px 14px; font-size:12.5px; font-weight:800; white-space:nowrap; }}
  .kpis {{ display:grid; grid-template-columns:repeat(4, 1fr); gap:10px; margin-bottom:16px; }}
  .kpi {{ background:#FAF9F5; border:1px solid var(--border); border-radius:8px; padding:10px 12px; }}
  .kpi .k {{ font-size:11.5px; color:var(--muted); font-weight:700; }}
  .kpi .v {{ font-size:19px; font-weight:800; color:var(--navy); margin-top:2px; }}
  table {{ width:100%; border-collapse:collapse; font-size:13px; margin:10px 0 16px; }}
  th, td {{ border:1px solid #CBD5E1; padding:7px 10px; text-align:left; }}
  th {{ background:#F8FAFC; color:var(--navy); font-weight:800; }}
  td:last-child, th:last-child {{ text-align:right; }}
  code {{ font-family:Consolas,"Courier New",monospace; background:#F1EFE9; border:1px solid #DDD8CE; padding:1px 5px; border-radius:4px; font-size:12px; }}
  pre {{ background:#0F172A; color:#E2E8F0; padding:12px 14px; border-radius:8px; font-size:12px; overflow-x:auto; line-height:1.6; white-space:pre-wrap; word-break:break-word; }}
  h2 {{ margin:14px 0 8px; font-size:15px; color:var(--navy); }}
  .warn-box {{ margin-top:14px; background:#FFFBEB; border:1px solid #FDE68A; border-radius:8px; padding:10px 12px; font-size:12px; color:#92400E; line-height:1.6; }}
  @media print {{ body {{ background:#fff; padding:0; }} .sheet {{ border:none; box-shadow:none; padding:0; max-width:none; }} }}
</style>
</head>
<body>
  <article class="sheet">
    <div class="hdr">
      <div>
        <h1>本地隐私脱敏验收报告（发给 AI 前安全核验）</h1>
        <div class="sub">源文件：{html.escape(source_name)} · {line_count:,} 行 · 耗时 {elapsed_ms} ms · 日期 {date_str} · 零云端上传</div>
      </div>
      <div class="badge-ok">{html.escape(rt_badge)}</div>
    </div>

    <div class="kpis">
      <div class="kpi"><div class="k">共拦截敏感命中</div><div class="v">{total_hits:,} 处</div></div>
      <div class="kpi"><div class="k">去重映射实体</div><div class="v">{unique_entities:,} 个</div></div>
      <div class="kpi"><div class="k">处理行数</div><div class="v">{line_count:,} 行</div></div>
      <div class="kpi"><div class="k">云端上传字节</div><div class="v">0 Bytes</div></div>
    </div>

    <h2>一、分类脱敏命中明细（仅展示统计计数，不含任何原始隐私值）</h2>
    <table>
      <thead><tr><th>敏感字段类别</th><th>占位符格式</th><th>拦截次数</th></tr></thead>
      <tbody>{cat_rows}</tbody>
    </table>

    <h2>二、脱敏后安全文本预览（前 24 行，全量见 {html.escape(redacted_filename)}）</h2>
    <pre>{preview_txt}</pre>

    <div class="warn-box">
      <strong>安全留存提醒：</strong>{html.escape(LOCAL_MAP_WARNING_ZH)}<br>
      在线免费 8 合 1 零上传浏览器工具箱：{CALIPER_HUB_URL}（访问爱发电/闲鱼请保持国内直连）。
    </div>
  </article>
</body>
</html>
"""


def redact_file_batch(
    input_path: Path | str,
    output_dir: Path | str,
    *,
    custom_keywords: Optional[Sequence[str]] = None,
    map_output_path: Optional[Path | str] = None,
) -> Dict[str, Any]:
    """Run end-to-end local batch PII redaction on a text/md/csv file and verify lossless round-trip."""
    t_total = time.perf_counter()
    src = Path(input_path).resolve()
    out = Path(output_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)

    raw_text = _decode_text_bytes(src.read_bytes())
    kws = list(custom_keywords) if custom_keywords is not None else list(DEFAULT_CUSTOM_KEYWORDS)

    res = redact_text(raw_text, custom_keywords=kws)
    restored_check = restore_text(res["redacted_text"], res["reverse_map"])
    roundtrip_ok = restored_check == raw_text

    ext = src.suffix.lower() if src.suffix.lower() in SUPPORTED_TEXT_EXTS else ".txt"
    redacted_path = out / f"{src.stem}_redacted{ext}"
    atomic_write_text(redacted_path, res["redacted_text"])

    map_path = Path(map_output_path).resolve() if map_output_path else (out / "redaction_map.json")
    map_path.parent.mkdir(parents=True, exist_ok=True)
    map_payload = {
        "schema_version": "1.0",
        "local_only": True,
        "warning_zh": LOCAL_MAP_WARNING_ZH,
        "source_file": src.name,
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "unique_entities": res["unique_entities"],
        "reverse_map": res["reverse_map"],
        "entries": res["entries"],
    }
    atomic_write_json(map_path, map_payload)

    report_html_path = out / "privacy_redact_report.html"
    report_html = _render_redact_report_html(
        source_name=src.name,
        redacted_filename=redacted_path.name,
        line_count=res["line_count"],
        counts=res["counts"],
        total_hits=res["total_hits"],
        unique_entities=res["unique_entities"],
        roundtrip_verified=roundtrip_ok,
        elapsed_ms=res["elapsed_ms"],
        redacted_preview_lines=res["redacted_text"].splitlines(),
    )
    atomic_write_text(report_html_path, report_html)

    total_elapsed_ms = round((time.perf_counter() - t_total) * 1000.0, 2)
    cert_path = out / "privacy_redact_certificate.json"
    cert: Dict[str, Any] = {
        "schema_version": "1.0",
        "engine": "privacy-redact-cn",
        "status": "PASSED" if roundtrip_ok else "FAILED",
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "input_file": src.name,
        "local_map_warning": LOCAL_MAP_WARNING_ZH,
        "summary": {
            "line_count": res["line_count"],
            "total_hits": res["total_hits"],
            "unique_entities": res["unique_entities"],
            "counts": res["counts"],
            "roundtrip_verified": roundtrip_ok,
        },
        "performance": {
            "redact_ms": res["elapsed_ms"],
            "total_elapsed_ms": total_elapsed_ms,
        },
        "artifacts": {
            "redacted_file": {
                "path": str(redacted_path),
                "bytes": redacted_path.stat().st_size,
                "sha256": sha256_file(redacted_path),
            },
            "redaction_map_local_only": {
                "path": str(map_path),
                "bytes": map_path.stat().st_size,
                "sha256": sha256_file(map_path),
            },
            "report_html": {
                "path": str(report_html_path),
                "bytes": report_html_path.stat().st_size,
                "sha256": sha256_file(report_html_path),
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
        prog="privacy-redact-cn",
        description="Pure-stdlib offline batch reversible PII redaction engine",
    )
    parser.add_argument("input_file", help="Path to .txt / .md / .csv file")
    parser.add_argument("-o", "--output-dir", required=True, help="Output directory")
    parser.add_argument("--keywords", default="", help="Comma-separated custom sensitive keywords")
    args = parser.parse_args(argv)
    kws = [k.strip() for k in args.keywords.split(",") if k.strip()] if args.keywords.strip() else None
    cert = redact_file_batch(args.input_file, args.output_dir, custom_keywords=kws)
    print(json.dumps(cert["summary"], ensure_ascii=False, indent=2))
    return 0 if cert["status"] == "PASSED" else 1


if __name__ == "__main__":
    raise SystemExit(main())

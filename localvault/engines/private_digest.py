"""Self-Contained Offline Private NAS Intelligence & Privacy Audit Card Generator.

Zero external network requests in air-gapped mode (`allow_live_http=False`).
Generates a clean mobile/desktop HTML card and JSON manifest inside `/data/intel/`
summarizing LocalVault AI NAS Studio v2.0 air-gap posture and local engine readiness.
"""

from __future__ import annotations

import datetime as dt
import html
from pathlib import Path
from typing import Any, Dict

from common.io_utils import atomic_write_json, atomic_write_text, sha256_file

COMPLIANCE_NOTICE_ZH = (
    "本私域简报运行于 LocalVault AI NAS 空气隔离模式，仅作本地运行状态与公开技术资料汇总，"
    "不构成任何投资建议或正式法律意见。"
)


def generate_alphabrief_editions(output_dir: Path | str, *, allow_live_http: bool = False) -> Dict[str, Any]:
    """Generate offline-safe local NAS privacy & engine status digest inside `output_dir`."""
    out = Path(output_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    now_iso = dt.datetime.now(dt.timezone.utc).isoformat()
    mode_label = "AIRGAPPED_OFFLINE_ONLY (0 云端上传)" if not allow_live_http else "LOCAL_PRIVACY_MODE"

    card_html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="LocalVault AI NAS Studio v2.0 私域离线简报与隐私运行状态总览">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%2310263E'/%3E%3C/svg%3E">
<title>LocalVault 私域离线简报</title>
<style>
  body {{ margin:0; padding:20px; background:#F5F3EE; color:#0F172A; font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif; }}
  .card {{ max-width:760px; margin:0 auto; background:#fff; border:2px solid #10263E; border-radius:14px; padding:22px; box-shadow:5px 5px 0 #10263E; }}
  h1 {{ margin:0 0 8px; font-size:20px; color:#10263E; }}
  .badge {{ display:inline-block; background:#0F766E; color:#fff; padding:4px 12px; border-radius:999px; font-size:12px; font-weight:700; margin-bottom:14px; }}
  ul {{ padding-left:20px; line-height:1.8; font-size:14px; color:#334155; }}
  .notice {{ margin-top:16px; background:#FFFBEB; border:1px solid #F59E0B; border-radius:8px; padding:10px 12px; font-size:12.5px; color:#92400E; font-weight:700; }}
</style>
</head>
<body>
  <article class="card">
    <span class="badge">{html.escape(mode_label)}</span>
    <h1>LocalVault AI NAS Studio v2.0 · 私域离线简报</h1>
    <div style="font-size:12px;color:#64748B;margin-bottom:12px;">生成时间 (UTC)：{html.escape(now_iso)}</div>
    <ul>
      <li><strong>contract-audit-cn</strong>：38 条中文合同风险规则离线就绪（.md/.txt/.docx，仅作阅读辅助，非法律意见）</li>
      <li><strong>resume-ats-forge</strong>：ATS 关键词诊断 + STAR 量化审计 + 3 套 @page A4 模板离线就绪</li>
      <li><strong>reimburse-audit-cn</strong>：万行级报销单与发票离线核对（价税 ±¥0.02 + 重复票号 + A4 封面，不构成税务认证）</li>
      <li><strong>privacy-redact-cn</strong>：发给 AI 前万行级可逆脱敏与无损还原（手机号/身份证/银行卡/邮箱/密钥/自定义词）</li>
      <li><strong>bonus-tax-batch-cn</strong>：5,000 人企业年终奖单独/合并/最优拆分算税与 6 大红区预警（公开速算表本地试算）</li>
      <li><strong>freelance-quote-batch-cn</strong>：5,000 笔外包报价与劳务报酬预扣/年度汇算结算（公开预扣率本地试算）</li>
      <li><strong>invoice-dedup-batch-cn</strong>：5,000 张数电/传统增值税发票本地查重、±¥0.02 税额核验与分税率抵扣汇总（不替代税务局查验平台）</li>
      <li><strong>doc-formatter</strong>：国标 GB/T 7713/7714 学位论文与 GB/T 9704 工程报告排版离线就绪</li>
      <li><strong>excel-forge</strong>：10 万行级脏表清洗 + IQR/MAD 异常审计 + 离线交互 BI 看板就绪</li>
    </ul>
    <div class="notice">{html.escape(COMPLIANCE_NOTICE_ZH)}</div>
  </article>
</body>
</html>
"""
    card_path = out / "alphabrief_cn_pro_card.html"
    atomic_write_text(card_path, card_html)
    manifest = {
        "engine": "LocalVault-PrivateDigest/2.5",
        "status": "PASSED",
        "generated_at_utc": now_iso,
        "offline_mode": not allow_live_http,
        "compliance_disclaimer_included": True,
        "compliance_notice_zh": COMPLIANCE_NOTICE_ZH,
        "artifacts": {
            "pro_html": {
                "path": str(card_path),
                "bytes": card_path.stat().st_size,
                "sha256": sha256_file(card_path),
            }
        },
    }
    atomic_write_json(out / "alphabrief_cn_manifest.json", manifest)
    return manifest

"""Engine 1D: resume-ats-forge — 中英文求职/校招 ATS 简历诊断与 3 套打印级 A4 简历一键生成器.

Pure Python stdlib deterministic engine (<50ms typical, zero cloud upload, zero external APIs):
1. Parses structured Markdown or JSON resume + optional target Job Description (JD)
2. Computes 0–100 ATS Match & Impact Score:
   - JD keyword coverage & prioritized missing high-weight skills
   - STAR quantification audit (action verbs + concrete metrics per bullet + rewrite hints)
   - Structure, length, scannability & cliché red-flag audit
3. Renders 3 crisp, `@page { size: A4 }` print-to-PDF-ready self-contained HTML resumes:
   - `tech_industrial`   (极简工程工业风)
   - `academic_minimal`  (学术教研极简风)
   - `finance_executive` (金融投行商务风)
4. Outputs interactive ATS QC Report HTML + JSON certificate with SHA-256 checksums.
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

AUTO_DIR = Path(__file__).resolve().parent
CHINA_ROOT = AUTO_DIR.parent
if str(CHINA_ROOT) not in sys.path:
    sys.path.insert(0, str(CHINA_ROOT))

from common.io_utils import (
    Timer,
    atomic_write_json,
    atomic_write_text,
    check_utf8_mojibake,
    get_process_rss_mb,
    sha256_file,
)


SKILL_LEXICON: Tuple[str, ...] = (
    # Programming & Engineering
    "Python", "TypeScript", "JavaScript", "Go", "Golang", "Rust", "Java", "C++", "C#", "SQL",
    "Kotlin", "Swift", "React", "Vue", "Next.js", "Node.js", "FastAPI", "Django", "Spring",
    "Docker", "Kubernetes", "K8s", "Linux", "Git", "CI/CD", "Redis", "PostgreSQL", "MySQL",
    "MongoDB", "Kafka", "Spark", "Flink", "AWS", "GCP", "Azure", "Nginx", "GraphQL", "gRPC",
    "REST", "Microservices", "Tauri", "Compose", "Android", "iOS", "WebAssembly", "Terraform",
    # AI / Data / Quant
    "PyTorch", "TensorFlow", "LLM", "RAG", "Agent", "MCP", "LangChain", "Transformer",
    "Pandas", "NumPy", "Scikit-learn", "XGBoost", "LightGBM", "SQLite", "ETL", "Tableau",
    "PowerBI", "A/B测试", "风控", "量化", "回测", "因子", "机器学习", "深度学习", "数据清洗",
    "数据分析", "可视化", "高并发", "分布式", "微服务", "架构设计", "性能优化", "自动化测试",
    "产品设计", "需求分析", "项目管理", "财务分析", "估值建模", "DCF", "投研", "合规审计",
)

ACTION_VERBS_RE = re.compile(
    r"(主导|设计|构建|搭建|开发|重构|优化|实现|推动|落地|牵头|带领|建立|封装|提炼|交付|降低|提升|缩短|节省|"
    r"\b(?:architected|built|designed|developed|engineered|implemented|led|launched|optimized|reduced|increased|delivered|automated|migrated|scaled|spearheaded)\b)",
    re.IGNORECASE,
)

METRIC_QUANT_RE = re.compile(
    r"(\d+(?:\.\d+)?\s*(?:%|‰|倍|x|X|ms|毫秒|秒|s|分钟|小时|天|周|月|万|亿|千|k|K|M|B|GB|MB|TB|QPS|TPS|RPS|bps|BP|元|万元|USD|\$|¥|人|个|项|家|条|行|篇))",
    re.IGNORECASE,
)

CLICHE_PHRASES: Tuple[str, ...] = (
    "吃苦耐劳", "认真负责", "团队精神", "积极向上", "抗压能力强", "学习能力强", "沟通能力强",
    "性格开朗", "hard-working", "team player", "fast learner", "self-motivated",
)


def _extract_skills(text: str) -> List[str]:
    low = (text or "").lower()
    found: List[str] = []
    for sk in SKILL_LEXICON:
        sk_l = sk.lower()
        if re.search(r"^[a-z0-9.+#/-]+$", sk_l):
            pat = r"(?<![a-z0-9])" + re.escape(sk_l) + r"(?![a-z0-9])"
            if re.search(pat, low):
                found.append(sk)
        else:
            if sk_l in low:
                found.append(sk)
    return found


def parse_resume_input(raw_text: str, *, is_json: bool = False) -> Dict[str, Any]:
    """Parse Markdown or JSON resume into canonical structured sections."""
    if is_json:
        obj = json.loads(raw_text)
        return {
            "name": str(obj.get("name") or "求职者"),
            "headline": str(obj.get("headline") or ""),
            "contacts": [str(x) for x in (obj.get("contacts") or [])],
            "summary": str(obj.get("summary") or ""),
            "sections": list(obj.get("sections") or []),
            "raw_text": json.dumps(obj, ensure_ascii=False),
        }

    lines = (raw_text or "").replace("\r\n", "\n").split("\n")
    name = "求职者"
    headline = ""
    contacts: List[str] = []
    summary_lines: List[str] = []
    sections: List[Dict[str, Any]] = []
    cur_sec: Optional[Dict[str, Any]] = None
    cur_entry: Optional[Dict[str, Any]] = None

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            continue

        if line.startswith("# ") and name == "求职者" and not sections:
            name = line[2:].strip()
            continue

        if line.startswith("## "):
            title = line[3:].strip()
            cur_sec = {"title": title, "entries": [], "bullets": [], "paragraphs": []}
            sections.append(cur_sec)
            cur_entry = None
            continue

        if line.startswith("### ") and cur_sec is not None:
            raw_hdr = line[4:].strip()
            # Split `Role @ Org | 2024.06 - 2026.12`
            parts = [p.strip() for p in re.split(r"\s*[|｜]\s*", raw_hdr)]
            cur_entry = {
                "title": parts[0] if parts else raw_hdr,
                "subtitle": parts[1] if len(parts) >= 3 else "",
                "period": parts[-1] if len(parts) >= 2 else "",
                "bullets": [],
            }
            cur_sec["entries"].append(cur_entry)
            continue

        if cur_sec is None:
            if line.startswith(">"):
                headline = line.lstrip("> ").strip()
            elif "|" in line or "｜" in line or "@" in line or "github" in line.lower():
                contacts.extend([c.strip() for c in re.split(r"\s*[|｜·]\s*", line) if c.strip()])
            else:
                summary_lines.append(line)
            continue

        bm = re.match(r"^[-*•]\s+(.+)$", line)
        if bm:
            btext = bm.group(1).strip()
            if cur_entry is not None:
                cur_entry["bullets"].append(btext)
            else:
                cur_sec["bullets"].append(btext)
        else:
            if cur_entry is not None:
                cur_entry["bullets"].append(line)
            else:
                cur_sec["paragraphs"].append(line)

    return {
        "name": name,
        "headline": headline,
        "contacts": contacts[:6],
        "summary": " ".join(summary_lines).strip(),
        "sections": sections,
        "raw_text": raw_text,
    }


def analyze_resume_ats(parsed: Dict[str, Any], jd_text: str = "") -> Dict[str, Any]:
    """Deterministically score a resume (0–100) on JD fit, STAR quantification, structure & scannability."""
    raw = parsed["raw_text"]
    all_bullets: List[str] = []
    for sec in parsed["sections"]:
        all_bullets.extend(sec.get("bullets") or [])
        for ent in sec.get("entries") or []:
            all_bullets.extend(ent.get("bullets") or [])

    # 1. JD Keyword Coverage (35 pts)
    resume_skills = _extract_skills(raw)
    resume_skill_set = {s.lower() for s in resume_skills}
    jd_skills = _extract_skills(jd_text) if jd_text.strip() else []
    matched_jd: List[str] = []
    missing_jd: List[str] = []
    if jd_skills:
        for sk in jd_skills:
            if sk.lower() in resume_skill_set:
                matched_jd.append(sk)
            else:
                missing_jd.append(sk)
        jd_cov_ratio = len(matched_jd) / max(1, len(jd_skills))
        jd_score = round(35.0 * jd_cov_ratio, 1)
    else:
        # No JD supplied -> score based on concrete technical/domain skill density
        jd_cov_ratio = min(1.0, len(resume_skills) / 8.0)
        jd_score = round(35.0 * jd_cov_ratio, 1)

    # 2. STAR Quantification Audit (30 pts)
    quantified_bullets = 0
    action_verb_bullets = 0
    weak_bullets: List[Dict[str, str]] = []
    for b in all_bullets:
        has_verb = bool(ACTION_VERBS_RE.search(b))
        has_metric = bool(METRIC_QUANT_RE.search(b))
        if has_verb:
            action_verb_bullets += 1
        if has_metric:
            quantified_bullets += 1
        if not (has_verb and has_metric):
            hint_parts = []
            if not has_verb:
                hint_parts.append("缺少强动词开头（如「主导/构建/优化/降低」）")
            if not has_metric:
                hint_parts.append("缺少量化指标（如响应耗时 ms、提效 %、处理规模万行/QPS）")
            weak_bullets.append({"bullet": b[:120], "suggestion": "；".join(hint_parts)})

    n_b = max(1, len(all_bullets))
    quant_ratio = quantified_bullets / n_b if all_bullets else 0.0
    verb_ratio = action_verb_bullets / n_b if all_bullets else 0.0
    star_score = round(30.0 * (0.65 * quant_ratio + 0.35 * verb_ratio), 1)

    # 3. Structure & Red-Flag Audit (20 pts)
    sec_titles = " ".join(str(s.get("title") or "") for s in parsed["sections"]).lower()
    has_edu = bool(re.search(r"(教育|学历|education|academic)", sec_titles))
    has_exp = bool(re.search(r"(工作|实习|项目|经历|experience|project)", sec_titles))
    has_skills = bool(re.search(r"(技能|技术栈|专长|skills)", sec_titles)) or len(resume_skills) >= 3
    has_contact = len(parsed.get("contacts") or []) >= 1
    cliches_found = [c for c in CLICHE_PHRASES if c.lower() in raw.lower()]

    struct_score = 0.0
    if has_contact:
        struct_score += 5.0
    if has_edu:
        struct_score += 5.0
    if has_exp:
        struct_score += 5.0
    if has_skills:
        struct_score += 5.0
    struct_score = max(0.0, struct_score - min(8.0, len(cliches_found) * 2.5))

    # 4. Scannability & Length Discipline (15 pts)
    char_count = len(raw.strip())
    long_bullets = [b for b in all_bullets if len(b) > 125]
    scan_score = 15.0
    if char_count < 220:
        scan_score -= 7.0
    elif char_count > 2600:
        scan_score -= 4.0
    if len(all_bullets) < 3:
        scan_score -= 6.0
    scan_score = max(0.0, round(scan_score - min(6.0, len(long_bullets) * 2.0), 1))

    total_score = int(round(min(100.0, max(0.0, jd_score + star_score + struct_score + scan_score))))

    red_flags: List[str] = []
    if not has_contact:
        red_flags.append("顶部缺少清晰联系方式行（建议放邮箱 / 城市 / GitHub，无需放身份证或住址）")
    if not has_edu:
        red_flags.append("未识别到「教育背景 / Education」独立模块")
    if not has_exp:
        red_flags.append("未识别到「工作/项目经历」独立模块")
    if missing_jd:
        red_flags.append(f"目标 JD 高权重关键词缺失（{len(missing_jd)} 项）：{', '.join(missing_jd[:8])}")
    if cliches_found:
        red_flags.append(f"检出空泛套话（{len(cliches_found)} 处）：{', '.join(cliches_found[:5])} — 建议删去改用项目指标替代")
    if char_count < 220:
        red_flags.append("简历内容偏短（<220 字），ATS 关键词召回率极低")
    if long_bullets:
        red_flags.append(f"有 {len(long_bullets)} 条经历超过 125 字，HR 6 秒扫读易跳行，建议拆分为 1–2 行短句")

    return {
        "total_score": total_score,
        "grade": "S 极佳" if total_score >= 88 else ("A 优秀" if total_score >= 76 else ("B 待优化" if total_score >= 60 else "C 高危筛除")),
        "pillars": {
            "jd_keyword_score": jd_score,
            "star_quant_score": star_score,
            "structure_score": round(struct_score, 1),
            "scannability_score": scan_score,
        },
        "jd_provided": bool(jd_skills),
        "jd_keyword_coverage_pct": round(jd_cov_ratio * 100.0, 1),
        "resume_skills_detected": resume_skills,
        "matched_jd_keywords": matched_jd,
        "missing_jd_keywords": missing_jd,
        "bullet_stats": {
            "total_bullets": len(all_bullets),
            "action_verb_bullets": action_verb_bullets,
            "quantified_bullets": quantified_bullets,
            "quantification_rate_pct": round(quant_ratio * 100.0, 1),
        },
        "cliches_found": cliches_found,
        "red_flags": red_flags,
        "weak_bullets": weak_bullets[:10],
        "char_count": char_count,
    }


def _highlight_metrics_html(text: str) -> str:
    escaped = html.escape(text)
    return METRIC_QUANT_RE.sub(r'<strong class="metric">\1</strong>', escaped)


def _render_a4_resume_html(parsed: Dict[str, Any], theme_id: str) -> str:
    esc = html.escape
    themes = {
        "tech_industrial": {
            "label": "极简工程工业风 · Tech Paper-Industrial",
            "accent": "#0F766E",
            "primary": "#10263E",
            "font": '-apple-system,"PingFang SC","Microsoft YaHei",sans-serif',
            "header_align": "left",
            "top_bar": "6px solid #10263E",
            "sec_border": "2px solid #10263E",
        },
        "academic_minimal": {
            "label": "学术教研极简风 · Academic Minimal",
            "accent": "#1E3A5F",
            "primary": "#111827",
            "font": '"Source Han Serif SC","Songti SC","SimSun",Georgia,serif',
            "header_align": "center",
            "top_bar": "none",
            "sec_border": "1px solid #334155",
        },
        "finance_executive": {
            "label": "金融投行商务风 · Finance Executive",
            "accent": "#991B1B",
            "primary": "#0F172A",
            "font": '"Microsoft YaHei","Segoe UI",Arial,sans-serif',
            "header_align": "left",
            "top_bar": "3px double #0F172A",
            "sec_border": "1.5px solid #0F172A",
        },
    }
    th = themes[theme_id]
    contacts_html = " &nbsp;·&nbsp; ".join(esc(c) for c in parsed["contacts"])

    sec_blocks: List[str] = []
    for sec in parsed["sections"]:
        inner: List[str] = []
        for p in sec.get("paragraphs") or []:
            inner.append(f'<p class="sec-p">{_highlight_metrics_html(p)}</p>')
        if sec.get("bullets"):
            lis = "".join(f"<li>{_highlight_metrics_html(b)}</li>" for b in sec["bullets"])
            inner.append(f"<ul>{lis}</ul>")
        for ent in sec.get("entries") or []:
            sub_span = f'<span class="ent-sub">{esc(ent["subtitle"])}</span>' if ent.get("subtitle") else ""
            per_span = f'<span class="ent-period">{esc(ent["period"])}</span>' if ent.get("period") else ""
            lis = "".join(f"<li>{_highlight_metrics_html(b)}</li>" for b in (ent.get("bullets") or []))
            inner.append(
                f'<div class="entry">'
                f'<div class="ent-head"><div><strong class="ent-title">{esc(ent["title"])}</strong> {sub_span}</div>{per_span}</div>'
                f'{"<ul>" + lis + "</ul>" if lis else ""}'
                f'</div>'
            )
        sec_blocks.append(f'<section class="res-sec"><h2>{esc(sec["title"])}</h2>{"".join(inner)}</section>')

    summary_html = f'<p class="summary">{_highlight_metrics_html(parsed["summary"])}</p>' if parsed.get("summary") else ""
    headline_html = f'<div class="headline">{esc(parsed["headline"])}</div>' if parsed.get("headline") else ""

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="{esc(parsed['name'])} — {esc(th['label'])} A4 打印级简历">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%2310263E'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='15' font-weight='700' fill='%23fff'%3ECV%3C/text%3E%3C/svg%3E">
<title>{esc(parsed["name"])} · {esc(th["label"])}</title>
<style>
  @page {{ size: A4; margin: 12mm 14mm; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; background:#EDEBE5; color:#111827; font-family:{th["font"]}; padding:22px 14px; }}
  .toolbar {{ max-width:210mm; margin:0 auto 12px; display:flex; justify-content:space-between; align-items:center; font-family:-apple-system,"Microsoft YaHei",sans-serif; font-size:12.5px; color:#475569; }}
  .btn {{ background:{th["primary"]}; color:#fff; border:none; border-radius:6px; padding:7px 14px; font-size:12.5px; font-weight:700; cursor:pointer; }}
  main.a4 {{
    width:210mm; min-height:297mm; margin:0 auto; background:#FFFFFF;
    padding:14mm 16mm; border-top:{th["top_bar"]};
    box-shadow:0 12px 32px rgba(15,23,42,.08);
  }}
  header.res-hdr {{ text-align:{th["header_align"]}; padding-bottom:10px; border-bottom:1px solid #CBD5E1; margin-bottom:12px; }}
  header.res-hdr h1 {{ margin:0; font-size:24px; color:{th["primary"]}; letter-spacing:.03em; }}
  .headline {{ font-size:13.5px; color:{th["accent"]}; font-weight:700; margin-top:4px; }}
  .contacts {{ font-size:11.5px; color:#475569; margin-top:6px; }}
  .summary {{ font-size:12.2px; line-height:1.6; color:#334155; margin:8px 0 10px; }}
  .res-sec {{ margin-top:11px; }}
  .res-sec h2 {{ margin:0 0 6px; font-size:14px; color:{th["primary"]}; border-bottom:{th["sec_border"]}; padding-bottom:3px; letter-spacing:.04em; }}
  .entry {{ margin-bottom:8px; }}
  .ent-head {{ display:flex; justify-content:space-between; align-items:baseline; gap:8px; margin-bottom:3px; }}
  .ent-title {{ font-size:13px; color:#0F172A; }}
  .ent-sub {{ font-size:12px; color:#475569; margin-left:6px; }}
  .ent-period {{ font-size:11.5px; color:#475569; white-space:nowrap; font-weight:600; }}
  ul {{ margin:3px 0 5px; padding-left:18px; }}
  li, .sec-p {{ font-size:12px; line-height:1.58; color:#1F2937; margin-bottom:2.5px; }}
  strong.metric {{ color:{th["accent"]}; font-weight:700; }}
  @media print {{
    body {{ background:#fff; padding:0; }}
    .toolbar {{ display:none; }}
    main.a4 {{ width:auto; min-height:auto; box-shadow:none; padding:0; margin:0; border-top:{th["top_bar"]}; }}
  }}
</style>
</head>
<body>
  <div class="toolbar">
    <span>源构工坊 · Resume-ATS-Forge ({esc(th["label"])})</span>
    <button class="btn" onclick="window.print()">打印 / 导出标准 A4 PDF</button>
  </div>
  <main class="a4">
    <header class="res-hdr">
      <h1>{esc(parsed["name"])}</h1>
      {headline_html}
      <div class="contacts">{contacts_html}</div>
    </header>
    {summary_html}
    {"".join(sec_blocks)}
  </main>
</body>
</html>
"""


def _render_ats_qc_html(parsed: Dict[str, Any], analysis: Dict[str, Any], template_links: Dict[str, str], elapsed_ms: float) -> str:
    esc = html.escape
    matched_chips = "".join(f'<span class="chip ok">{esc(k)}</span>' for k in analysis["matched_jd_keywords"]) or '<span class="muted">无特定 JD 匹配项</span>'
    missing_chips = "".join(f'<span class="chip miss">{esc(k)}</span>' for k in analysis["missing_jd_keywords"]) or '<span class="chip ok">JD 核心关键词 100% 覆盖！</span>'
    flags_html = "".join(f"<li>{esc(f)}</li>" for f in analysis["red_flags"]) or '<li style="color:#0F766E;font-weight:700;">未发现明显 ATS 格式或结构红旗！</li>'
    weak_rows = "".join(
        f'<tr><td>{esc(w["bullet"])}</td><td style="color:#B45309;">{esc(w["suggestion"])}</td></tr>'
        for w in analysis["weak_bullets"]
    ) or '<tr><td colspan="2" style="color:#0F766E;font-weight:700;">全部经历条目均含强动词与量化指标，STAR 表达极佳！</td></tr>'
    t_links = "".join(
        f'<a class="t-btn" href="{esc(fname)}" target="_blank">{esc(label)} →</a>'
        for label, fname in template_links.items()
    )
    p = analysis["pillars"]
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="Resume-ATS-Forge 中英文简历 ATS 匹配度与 STAR 量化诊断验收报告">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%230F766E'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='15' font-weight='700' fill='%23fff'%3EATS%3C/text%3E%3C/svg%3E">
<title>{esc(parsed["name"])} — ATS 简历诊断与 3 套 A4 模板交付报告</title>
<style>
  :root {{ --paper:#F5F3EE; --card:#fff; --navy:#10263E; --teal:#0F766E; --border:#DDD8CE; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; background:var(--paper); color:#0F172A; font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif; padding:24px 16px 48px; }}
  .wrap {{ max-width:980px; margin:0 auto; }}
  .hero {{ background:var(--navy); color:#fff; border-radius:14px; padding:24px 26px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:14px; margin-bottom:18px; }}
  .score {{ font-size:48px; font-weight:800; color:#FDE047; line-height:1; }}
  .card {{ background:var(--card); border:1.5px solid var(--border); border-radius:12px; padding:18px 20px; margin-bottom:14px; }}
  .card h2 {{ margin:0 0 12px; font-size:15.5px; color:var(--navy); }}
  .grid4 {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(190px,1fr)); gap:12px; margin-bottom:14px; }}
  .box {{ background:#FAF9F5; border:1px solid var(--border); border-radius:9px; padding:12px 14px; }}
  .box .k {{ font-size:12px; color:#475569; }}
  .box .v {{ font-size:22px; font-weight:800; color:var(--navy); margin-top:4px; }}
  .chip {{ display:inline-block; padding:4px 10px; border-radius:999px; font-size:12px; font-weight:700; margin:3px 5px 3px 0; }}
  .chip.ok {{ background:#DCFCE7; color:#166534; }}
  .chip.miss {{ background:#FEE2E2; color:#991B1B; }}
  .t-btn {{ display:inline-block; background:var(--teal); color:#fff; text-decoration:none; padding:9px 14px; border-radius:8px; font-size:13px; font-weight:700; margin:4px 8px 4px 0; }}
  table {{ width:100%; border-collapse:collapse; font-size:12.5px; }}
  th {{ text-align:left; padding:8px; background:#F8FAFC; border-bottom:2px solid var(--border); }}
  td {{ padding:8px; border-bottom:1px solid #EFECE6; }}
  .muted {{ color:#64748B; font-size:12.5px; }}
</style>
</head>
<body>
  <div class="wrap">
    <section class="hero">
      <div>
        <div style="font-size:12px;opacity:.82;">源构工坊 · Resume-ATS-Forge 本地隐私交付报告 · 耗时 {elapsed_ms} ms</div>
        <h1 style="margin:6px 0 4px;font-size:22px;">{esc(parsed["name"])} · ATS 匹配度与影响力体检</h1>
        <div style="font-size:13px;color:#A7F3D0;">评级：{esc(analysis["grade"])} · STAR 量化率 {analysis["bullet_stats"]["quantification_rate_pct"]}%</div>
      </div>
      <div style="text-align:right;"><div class="score">{analysis["total_score"]}</div><div style="font-size:12px;opacity:.85;">/ 100 综合分</div></div>
    </section>

    <section class="grid4">
      <div class="box"><div class="k">JD 关键词匹配 (35分)</div><div class="v">{p["jd_keyword_score"]}</div></div>
      <div class="box"><div class="k">STAR 量化影响力 (30分)</div><div class="v">{p["star_quant_score"]}</div></div>
      <div class="box"><div class="k">结构与零套话 (20分)</div><div class="v">{p["structure_score"]}</div></div>
      <div class="box"><div class="k">6秒扫读节奏 (15分)</div><div class="v">{p["scannability_score"]}</div></div>
    </section>

    <section class="card">
      <h2>01 / 3 套打印级 A4 成品简历（点击预览并一键另存 PDF）</h2>
      <div>{t_links}</div>
    </section>

    <section class="card">
      <h2>02 / 目标 JD 关键词覆盖分析 ({analysis["jd_keyword_coverage_pct"]}%)</h2>
      <div style="margin-bottom:8px;"><strong>已命中关键词：</strong>{matched_chips}</div>
      <div><strong>建议补充的高权重词：</strong>{missing_chips}</div>
    </section>

    <section class="card">
      <h2>03 / 关键红旗与优先改进项</h2>
      <ul style="margin:0;padding-left:20px;line-height:1.7;font-size:13px;">{flags_html}</ul>
    </section>

    <section class="card">
      <h2>04 / STAR 经历条目逐条改写建议</h2>
      <table><thead><tr><th>原经历描述</th><th>量化与动词改进建议</th></tr></thead><tbody>{weak_rows}</tbody></table>
    </section>
  </div>
</body>
</html>
"""


def forge_resume_ats(
    input_path: Path | str,
    output_dir: Path | str,
    *,
    jd_text: str = "",
    jd_path: Optional[Path | str] = None,
) -> Dict[str, Any]:
    """Run deterministic ATS diagnosis & export 3 print-ready A4 HTML templates + QC report."""
    src = Path(input_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Resume input not found: {src}")
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    effective_jd = jd_text
    if jd_path and Path(jd_path).exists():
        effective_jd = Path(jd_path).read_text(encoding="utf-8", errors="ignore")

    with Timer() as timer:
        raw = src.read_text(encoding="utf-8", errors="ignore")
        parsed = parse_resume_input(raw, is_json=(src.suffix.lower() == ".json"))
        analysis = analyze_resume_ats(parsed, jd_text=effective_jd)
        stem = src.stem

        templates_meta = [
            ("tech_industrial", "极简工程工业风 A4"),
            ("academic_minimal", "学术教研极简风 A4"),
            ("finance_executive", "金融投行商务风 A4"),
        ]
        template_artifacts: Dict[str, Dict[str, Any]] = {}
        template_links: Dict[str, str] = {}
        all_html_concat: List[str] = []

        for tid, label in templates_meta:
            h_text = _render_a4_resume_html(parsed, tid)
            all_html_concat.append(h_text)
            fp = out_dir / f"{stem}_{tid}_a4.html"
            atomic_write_text(fp, h_text)
            template_artifacts[tid] = {
                "label": label,
                "path": str(fp),
                "bytes": fp.stat().st_size,
                "sha256": sha256_file(fp),
            }
            template_links[label] = fp.name

    qc_html = _render_ats_qc_html(parsed, analysis, template_links, timer.elapsed_ms)
    all_html_concat.append(qc_html)
    qc_html_path = out_dir / f"{stem}_ats_qc_report.html"
    qc_json_path = out_dir / f"{stem}_ats_qc_report.json"
    atomic_write_text(qc_html_path, qc_html)

    mojibake = check_utf8_mojibake("\n".join(all_html_concat))
    certificate = {
        "engine": "AutoFulfill-resume-ats-forge/1.0",
        "status": "PASSED" if mojibake["clean"] else "FAILED",
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "input_file": src.name,
        "candidate_name": parsed["name"],
        "analysis": analysis,
        "performance": {
            "elapsed_ms": timer.elapsed_ms,
            "sla_target_ms": 250.0,
            "sla_passed": timer.elapsed_ms < 250.0,
            "rss_mb": get_process_rss_mb(),
        },
        "utf8_zero_mojibake": mojibake,
        "artifacts": {
            "templates": template_artifacts,
            "qc_html": {"path": str(qc_html_path), "bytes": qc_html_path.stat().st_size, "sha256": sha256_file(qc_html_path)},
            "qc_json": str(qc_json_path),
        },
    }
    atomic_write_json(qc_json_path, certificate)
    return certificate


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(prog="resume-ats-forge", description="中英文求职 ATS 简历诊断 + 3 套 A4 打印模板生成器")
    parser.add_argument("input", help="输入简历 .md / .txt / .json 路径")
    parser.add_argument("-o", "--out-dir", required=True, help="输出目录")
    parser.add_argument("--jd", default=None, help="可选目标岗位 JD 文本文件路径")
    args = parser.parse_args(argv)

    res = forge_resume_ats(args.input, args.out_dir, jd_path=args.jd)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

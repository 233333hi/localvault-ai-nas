"""LocalVault AI NAS Studio v2.2: 7-in-1 Zero-Cloud-Leak Privacy-First Dockerized NAS Appliance.

Built for the UGREEN AI NAS Hackathon ($46,000 pool, closes Dec 16) & UGOS Pro ARM64/x86 deployment:
- 100% local deterministic processing (<150 MB RAM, zero cloud upload, zero GPU needed)
- 7 integrated privacy-first local engines:
  1. `doc_formatter`     (.md / .txt / .docx -> GB/T 7713/7714 & GB/T 9704 styled .docx + HTML + QC)
  2. `excel_forge`       (.csv / .tsv / .xlsx -> 100k-row cleaning + IQR/MAD anomaly + 4-sheet .xlsx + BI HTML)
  3. `resume_ats_forge`  (.md / .txt / .json + optional JD -> ATS score + STAR audit + 3 print-ready A4 HTMLs)
  4. `contract_audit_cn` (.md / .txt / .docx -> 38 Chinese contract risk rules + balanced redlines;
                          strictly reading-aid only, NOT legal advice!)
  5. `reimburse_audit_cn` (.csv / .tsv -> 10k-row <0.5s batch VAT ±¥0.02 + duplicate invoice + cap audit + A4 cover;
                          offline arithmetic reconciliation only, NOT tax-bureau certification!)
  6. `privacy_redact_cn` (.txt / .md / .csv / .tsv -> 10k-line <250ms reversible PII/secret redaction + local map)
  7. `AlphaBrief CN`     (private local vertical intelligence digest inside `/data/intel/`)
- Live 7-in-1 Drag-and-Drop Web Workspace (`http://<nas-ip>:8410`)
- Automated SMB Watch-Folder Daemon (`/data/inbox` -> `/data/outbox` in <1s + `/data/processed` archive)
  with deterministic auto-routing for flat drops AND dedicated `/data/inbox/{contracts,resumes,reimburse,redact,docs,tables}` subfolders
- Hardened HTTP server: 20 MB upload cap, extension allowlist, strict path traversal guard,
  security headers, inline SVG favicon, SQLite WAL job ledger, clean zero-orphan shutdown.
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import json
import mimetypes
import os
import re
import shutil
import sqlite3
import sys
import threading
import time
import urllib.parse
import zipfile
from email.parser import BytesParser
from email.policy import default as email_default_policy
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

NAS_DIR = Path(__file__).resolve().parent
REPO_ROOT = NAS_DIR.parent
for p in (NAS_DIR, NAS_DIR / "engines"):
    if str(p) not in sys.path:
        sys.path.insert(0, str(p))

from bonus_tax_batch_cn import (
    TAX_DISCLAIMER_ZH as BONUS_TAX_DISCLAIMER_ZH,
    optimize_payroll_bonus_batch,
)
from common.io_utils import (
    Timer,
    atomic_write_json,
    get_process_rss_mb,
    safe_resolve_under,
    sha256_file,
)
from common.security import scan_inbound_prompt_injection
from contract_audit_cn import (
    MANDATORY_DISCLAIMER_ZH as CONTRACT_DISCLAIMER_ZH,
    audit_contract,
    extract_contract_text,
)
from doc_formatter import format_document
from excel_forge import forge_spreadsheet
from freelance_quote_batch_cn import (
    QUOTE_DISCLAIMER_ZH as FREELANCE_QUOTE_DISCLAIMER_ZH,
    settle_freelance_quote_batch,
)
from invoice_dedup_batch_cn import (
    INVOICE_DEDUP_DISCLAIMER_ZH,
    audit_invoice_dedup_batch,
)
from privacy_redact_cn import (
    LOCAL_MAP_WARNING_ZH as REDACT_MAP_WARNING_ZH,
    redact_file_batch,
)
from reimburse_audit_cn import (
    NON_TAX_CERT_DISCLAIMER_ZH as REIMBURSE_DISCLAIMER_ZH,
    audit_reimburse_batch,
)
from resume_ats_forge import forge_resume_ats
from private_digest import generate_alphabrief_editions


DOC_EXTENSIONS = {".md", ".txt", ".docx"}
RESUME_EXTENSIONS = {".md", ".txt", ".json"}
TABLE_EXTENSIONS = {".csv", ".tsv", ".xlsx"}
ALLOWED_EXTENSIONS = DOC_EXTENSIONS | TABLE_EXTENSIONS | RESUME_EXTENSIONS
DEFAULT_MAX_UPLOAD_BYTES = 20 * 1024 * 1024  # 20 MB

INBOX_SUBFOLDER_SERVICES: Dict[str, str] = {
    "contracts": "contract_audit",
    "resumes": "resume_ats",
    "docs": "doc_format",
    "tables": "excel_forge",
    "reimburse": "reimburse_audit",
    "redact": "privacy_redact",
    "bonus_tax": "bonus_tax_batch",
    "quote": "freelance_quote_batch",
    "invoice": "invoice_dedup_batch",
}

_CONTRACT_NAME_RE = re.compile(r"(合同|协议|租房|竞业|外包|劳务|保密|contract|agreement|nda|lease)", re.IGNORECASE)
_RESUME_NAME_RE = re.compile(r"(简历|履历|resume|\bcv\b)", re.IGNORECASE)
_REIMBURSE_NAME_RE = re.compile(r"(报销|差旅|reimburse|expense)", re.IGNORECASE)
_INVOICE_DEDUP_NAME_RE = re.compile(r"(发票|数电|全电|fapiao|invoice)", re.IGNORECASE)
_REDACT_NAME_RE = re.compile(r"(脱敏|打码|redact|anonymize|mask)", re.IGNORECASE)
_BONUS_TAX_NAME_RE = re.compile(r"(年终奖|奖金|算税|payroll|bonus)", re.IGNORECASE)
_FREELANCE_QUOTE_NAME_RE = re.compile(r"(报价|劳务|外包结算|freelance|quote|contractor)", re.IGNORECASE)


def _is_invoice_dedup_table(input_path: Path) -> bool:
    """Detect whether a CSV/TSV file is an electronic VAT invoice ledger (20-digit or 12+8)."""
    if input_path.suffix.lower() not in {".csv", ".tsv"}:
        return False
    fname = input_path.name
    if _INVOICE_DEDUP_NAME_RE.search(fname) and not _REIMBURSE_NAME_RE.search(fname):
        return True
    try:
        head_bytes = input_path.read_bytes()[:640]
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                head = head_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            head = head_bytes.decode("utf-8", errors="ignore")
        first_line = head.splitlines()[0].lower() if head.splitlines() else ""
        return any(
            tok in first_line
            for tok in ("销方税号", "销方名称", "发票代码", "不含税金额", "invoice_code", "seller_tax_id")
        )
    except Exception:
        return False


def _is_freelance_quote_table(input_path: Path) -> bool:
    """Detect whether a CSV/TSV file is a freelance quotation / labor-tax settlement batch."""
    if input_path.suffix.lower() not in {".csv", ".tsv"}:
        return False
    if _FREELANCE_QUOTE_NAME_RE.search(input_path.name):
        return True
    try:
        head_bytes = input_path.read_bytes()[:640]
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                head = head_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            head = head_bytes.decode("utf-8", errors="ignore")
        first_line = head.splitlines()[0].lower() if head.splitlines() else ""
        return any(
            tok in first_line
            for tok in ("报价总额", "劳务报酬", "承接方代号", "里程碑比例", "gross_cny", "milestone_split", "other_annual_income")
        )
    except Exception:
        return False


def _is_bonus_tax_table(input_path: Path) -> bool:
    """Detect whether a CSV/TSV file is a payroll year-end bonus tax batch."""
    if input_path.suffix.lower() not in {".csv", ".tsv"}:
        return False
    if _BONUS_TAX_NAME_RE.search(input_path.name):
        return True
    try:
        head_bytes = input_path.read_bytes()[:640]
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                head = head_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            head = head_bytes.decode("utf-8", errors="ignore")
        first_line = head.splitlines()[0].lower() if head.splitlines() else ""
        return any(tok in first_line for tok in ("bonus_planned", "annual_salary", "拟发年终奖", "全年税前工资", "年终奖"))
    except Exception:
        return False


def _is_reimburse_table(input_path: Path) -> bool:
    """Detect whether a CSV/TSV file is an expense/invoice reimbursement batch."""
    if input_path.suffix.lower() not in {".csv", ".tsv"}:
        return False
    if _REIMBURSE_NAME_RE.search(input_path.name):
        return True
    try:
        head_bytes = input_path.read_bytes()[:640]
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                head = head_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            head = head_bytes.decode("utf-8", errors="ignore")
        first_line = head.splitlines()[0].lower() if head.splitlines() else ""
        return any(tok in first_line for tok in ("发票号码", "发票代码", "价税合计", "税前金额", "invoice_no", "invoiceno", "pre_tax"))
    except Exception:
        return False


def _safe_filename(name: str) -> str:
    base = Path(name or "upload.txt").name
    cleaned = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff._-]+", "_", base).strip("._")
    return cleaned[:96] or "document.txt"


def _parse_multipart_form(content_type: str, body: bytes) -> Tuple[Dict[str, str], Optional[Tuple[str, bytes]]]:
    """Stdlib-only multipart/form-data parser (Python 3.13 compatible, no deprecated cgi)."""
    fields: Dict[str, str] = {}
    uploaded: Optional[Tuple[str, bytes]] = None
    header_blob = f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("utf-8")
    msg = BytesParser(policy=email_default_policy).parsebytes(header_blob + body)
    if not msg.is_multipart():
        return fields, uploaded
    for part in msg.iter_parts():
        name = part.get_param("name", header="content-disposition")
        filename = part.get_filename()
        payload = part.get_payload(decode=True) or b""
        if filename:
            uploaded = (filename, payload)
        elif name:
            fields[str(name)] = payload.decode("utf-8", errors="replace").strip()
    return fields, uploaded


def _zip_directory(src_dir: Path, dest_zip: Path) -> Path:
    tmp_zip = dest_zip.with_suffix(".zip.tmp")
    with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for fp in sorted(src_dir.rglob("*")):
            if fp.is_file() and fp.resolve() != dest_zip.resolve() and fp.resolve() != tmp_zip.resolve():
                zf.write(fp, fp.relative_to(src_dir).as_posix())
    for attempt in range(5):
        try:
            os.replace(tmp_zip, dest_zip)
            break
        except PermissionError:
            if attempt == 4:
                raise
            time.sleep(0.03 * (attempt + 1))
    return dest_zip


def _detect_watch_service(input_path: Path, subfolder_hint: str = "") -> str:
    """Deterministically route an inbox file to contract_audit, resume_ats, reimburse_audit, privacy_redact, excel_forge, or doc_format."""
    ext = input_path.suffix.lower()
    if subfolder_hint in INBOX_SUBFOLDER_SERVICES:
        hinted = INBOX_SUBFOLDER_SERVICES[subfolder_hint]
        if hinted == "privacy_redact" and ext in {".txt", ".md", ".csv", ".tsv"}:
            return "privacy_redact"
        if hinted == "bonus_tax_batch" and ext in {".csv", ".tsv"}:
            return "bonus_tax_batch"
        if hinted == "freelance_quote_batch" and ext in {".csv", ".tsv"}:
            return "freelance_quote_batch"
        if hinted == "invoice_dedup_batch" and ext in {".csv", ".tsv"}:
            return "invoice_dedup_batch"
        if hinted == "reimburse_audit" and ext in {".csv", ".tsv"}:
            return "reimburse_audit"
        if hinted == "excel_forge" and ext in TABLE_EXTENSIONS:
            return "excel_forge"
        if ext not in TABLE_EXTENSIONS:
            return hinted
    fname = input_path.name
    if _REDACT_NAME_RE.search(fname) and ext in {".txt", ".md", ".csv", ".tsv"}:
        return "privacy_redact"
    if ext in TABLE_EXTENSIONS:
        if _is_freelance_quote_table(input_path):
            return "freelance_quote_batch"
        if _is_bonus_tax_table(input_path):
            return "bonus_tax_batch"
        if _is_invoice_dedup_table(input_path):
            return "invoice_dedup_batch"
        if _is_reimburse_table(input_path):
            return "reimburse_audit"
        return "excel_forge"
    if ext == ".json":
        return "resume_ats"

    if _CONTRACT_NAME_RE.search(fname):
        return "contract_audit"
    if _RESUME_NAME_RE.search(fname):
        return "resume_ats"

    # Light content inspection for unnamed .md/.txt/.docx files dropped directly in /data/inbox
    try:
        snippet = extract_contract_text(input_path)[:2500]
    except Exception:
        snippet = ""

    if snippet:
        has_parties = ("甲方" in snippet and "乙方" in snippet)
        has_contract_terms = any(k in snippet for k in ("违约金", "知识产权", "竞业", "连带", "解除本合同", "管辖", "质保金"))
        if has_parties and has_contract_terms:
            return "contract_audit"
        resume_hits = sum(1 for k in ("教育背景", "工作经历", "项目经历", "工作与项目经历", "专业技能", "求职意向") if k in snippet)
        if resume_hits >= 2:
            return "resume_ats"

    return "doc_format"


class LocalVaultEngine:
    """Core state, 5-in-1 job processor, SMB inbox watcher, and scheduled private intel runner."""

    def __init__(
        self,
        *,
        data_root: Path | str,
        offline_only: bool = True,
        watch_interval_s: float = 1.5,
        intel_interval_s: float = 21600.0,
        max_upload_bytes: int = DEFAULT_MAX_UPLOAD_BYTES,
    ) -> None:
        self.data_root = Path(data_root).resolve()
        self.inbox_dir = self.data_root / "inbox"
        self.outbox_dir = self.data_root / "outbox"
        self.processed_dir = self.data_root / "processed"
        self.intel_dir = self.data_root / "intel"
        self.state_dir = self.data_root / "state"
        for d in (self.inbox_dir, self.outbox_dir, self.processed_dir, self.intel_dir, self.state_dir):
            d.mkdir(parents=True, exist_ok=True)
        for sub_name in INBOX_SUBFOLDER_SERVICES:
            (self.inbox_dir / sub_name).mkdir(parents=True, exist_ok=True)

        self.db_path = self.state_dir / "nas_jobs.db"
        self.offline_only = bool(offline_only)
        self.watch_interval_s = max(0.2, float(watch_interval_s))
        self.intel_interval_s = max(60.0, float(intel_interval_s))
        self.max_upload_bytes = int(max_upload_bytes)
        self._lock = threading.Lock()
        self._intel_lock = threading.Lock()
        self._stop_event = threading.Event()
        self._watcher_thread: Optional[threading.Thread] = None
        self._last_intel_epoch = 0.0
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=15.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=NORMAL;")
        return conn

    def _init_db(self) -> None:
        conn = self._connect()
        try:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS nas_jobs (
                    job_id TEXT PRIMARY KEY,
                    source_mode TEXT NOT NULL,
                    input_name TEXT NOT NULL,
                    engine TEXT NOT NULL,
                    status TEXT NOT NULL,
                    summary_zh TEXT NOT NULL,
                    elapsed_ms REAL NOT NULL,
                    outbox_rel TEXT NOT NULL,
                    preview_file TEXT NOT NULL,
                    zip_file TEXT NOT NULL,
                    zip_sha256 TEXT NOT NULL,
                    created_at_utc TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_nas_jobs_created ON nas_jobs(created_at_utc DESC);
                """
            )
            conn.commit()
        finally:
            conn.close()

    def process_file(
        self,
        input_path: Path,
        *,
        source_mode: str = "web_upload",
        doc_profile: str = "gb_thesis",
        service: str = "auto",
        jd_text: str = "",
    ) -> Dict[str, Any]:
        """Deterministically process a document, table, resume, or contract into `/data/outbox/<job_id>/`."""
        ext = input_path.suffix.lower()
        if ext not in ALLOWED_EXTENSIONS:
            raise ValueError(f"Unsupported file type '{ext}'. Allowed: {sorted(ALLOWED_EXTENSIONS)}")

        ts_slug = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%S")
        rand_hex = f"{sha256_file(input_path)[:6]}{os.urandom(2).hex()}"
        safe_stem = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff_-]+", "_", input_path.stem)[:32] or "file"
        job_id = f"nas_{ts_slug}_{rand_hex}"
        out_dir = self.outbox_dir / job_id
        out_dir.mkdir(parents=True, exist_ok=True)

        svc_norm = (service or "auto").strip().lower()
        if svc_norm == "auto":
            if doc_profile == "resume_ats" and ext in RESUME_EXTENSIONS:
                svc_norm = "resume_ats"
            elif doc_profile == "contract_audit" and ext in DOC_EXTENSIONS:
                svc_norm = "contract_audit"
            elif doc_profile == "reimburse_audit" and ext in {".csv", ".tsv"}:
                svc_norm = "reimburse_audit"
            elif doc_profile == "privacy_redact" and ext in {".txt", ".md", ".csv", ".tsv"}:
                svc_norm = "privacy_redact"
            elif doc_profile == "bonus_tax_batch" and ext in {".csv", ".tsv"}:
                svc_norm = "bonus_tax_batch"
            elif doc_profile == "freelance_quote_batch" and ext in {".csv", ".tsv"}:
                svc_norm = "freelance_quote_batch"
            elif doc_profile == "invoice_dedup_batch" and ext in {".csv", ".tsv"}:
                svc_norm = "invoice_dedup_batch"
            elif _REDACT_NAME_RE.search(input_path.name) and ext in {".txt", ".md", ".csv", ".tsv"}:
                svc_norm = "privacy_redact"
            elif ext in TABLE_EXTENSIONS:
                if _is_freelance_quote_table(input_path):
                    svc_norm = "freelance_quote_batch"
                elif _is_bonus_tax_table(input_path):
                    svc_norm = "bonus_tax_batch"
                elif _is_invoice_dedup_table(input_path):
                    svc_norm = "invoice_dedup_batch"
                elif _is_reimburse_table(input_path):
                    svc_norm = "reimburse_audit"
                else:
                    svc_norm = "excel_forge"
            elif ext == ".json":
                svc_norm = "resume_ats"
            else:
                svc_norm = "doc_format"

        extra_meta: Dict[str, Any] = {}
        with Timer() as timer:
            if svc_norm == "contract_audit" and ext in DOC_EXTENSIONS:
                cert = audit_contract(input_path, out_dir)
                engine = "contract-audit-cn"
                sm = cert["summary"]
                summary_zh = (
                    f"合同条款安全分 {sm['safety_score']} / 100（{sm['grade']}）· "
                    f"风险标注 {sm['findings_count']} 项（严重 {sm['by_severity']['CRITICAL']} / 高危 {sm['by_severity']['HIGH']}）· "
                    f"{CONTRACT_DISCLAIMER_ZH}"
                )
                preview_name = Path(cert["artifacts"]["html_report"]["path"]).name
                status = cert["status"]
                extra_meta = {
                    "safety_score": sm["safety_score"],
                    "grade": sm["grade"],
                    "findings_count": sm["findings_count"],
                    "by_severity": sm["by_severity"],
                    "disclaimer": CONTRACT_DISCLAIMER_ZH,
                }
            elif svc_norm == "resume_ats" and ext in RESUME_EXTENSIONS:
                cert = forge_resume_ats(input_path, out_dir, jd_text=jd_text)
                engine = "resume-ats-forge"
                an = cert["analysis"]
                summary_zh = (
                    f"简历 ATS 评分 {an['total_score']} / 100（{an['grade']}）· "
                    f"JD 覆盖率 {an['jd_keyword_coverage_pct']}% · "
                    f"STAR 量化率 {an['bullet_stats']['quantification_rate_pct']}% · 已生成 3 套 A4 打印模板"
                )
                preview_name = Path(cert["artifacts"]["qc_html"]["path"]).name
                status = cert["status"]
                extra_meta = {
                    "total_score": an["total_score"],
                    "grade": an["grade"],
                    "jd_keyword_coverage_pct": an["jd_keyword_coverage_pct"],
                    "templates_count": len(cert["artifacts"]["templates"]),
                }
            elif svc_norm == "reimburse_audit" and ext in {".csv", ".tsv"}:
                cert = audit_reimburse_batch(input_path, out_dir)
                engine = "reimburse-audit-cn"
                sm = cert["summary"]
                summary_zh = (
                    f"报销核对 {sm['row_count']:,} 笔 · 总额 ¥{sm['grand_total']:,.2f} · "
                    f"重复发票 {sm['duplicate_groups_count']} 组 / 价税偏差 {sm['vat_mismatch_count']} 笔 / "
                    f"超差标 {sm['over_cap_count']} 笔 · 体检分 {sm['health_score']}/100 · {REIMBURSE_DISCLAIMER_ZH}"
                )
                preview_name = Path(cert["artifacts"]["cover_html"]["path"]).name
                status = cert["status"]
                extra_meta = {
                    "row_count": sm["row_count"],
                    "grand_total": sm["grand_total"],
                    "grand_total_upper_cn": sm["grand_total_upper_cn"],
                    "duplicate_groups_count": sm["duplicate_groups_count"],
                    "vat_mismatch_count": sm["vat_mismatch_count"],
                    "over_cap_count": sm["over_cap_count"],
                    "health_score": sm["health_score"],
                    "disclaimer": REIMBURSE_DISCLAIMER_ZH,
                }
            elif svc_norm == "privacy_redact" and ext in {".txt", ".md", ".csv", ".tsv"}:
                custom_kws = (
                    [k.strip() for k in re.split(r"[,，\n;；]+", jd_text) if k.strip()]
                    if jd_text.strip()
                    else None
                )
                cert = redact_file_batch(input_path, out_dir, custom_keywords=custom_kws)
                engine = "privacy-redact-cn"
                sm = cert["summary"]
                summary_zh = (
                    f"本地脱敏 {sm['line_count']:,} 行 · 拦截敏感项 {sm['total_hits']:,} 处"
                    f"（去重实体 {sm['unique_entities']:,} 个）· 无损还原校验 {'通过' if sm['roundtrip_verified'] else '失败'}"
                )
                preview_name = Path(cert["artifacts"]["report_html"]["path"]).name
                status = cert["status"]
                extra_meta = {
                    "line_count": sm["line_count"],
                    "total_hits": sm["total_hits"],
                    "unique_entities": sm["unique_entities"],
                    "counts": sm["counts"],
                    "roundtrip_verified": sm["roundtrip_verified"],
                    "local_map_warning": REDACT_MAP_WARNING_ZH,
                }
            elif svc_norm == "bonus_tax_batch" and ext in {".csv", ".tsv"}:
                cert = optimize_payroll_bonus_batch(input_path, out_dir)
                engine = "bonus-tax-batch-cn"
                sm = cert["summary"]
                summary_zh = (
                    f"年终奖批量算税 {sm['employee_count']:,} 人 · 拟发 ¥{sm['total_bonus_planned_cny']:,.0f} · "
                    f"红区 {sm['trapped_employee_count']:,} 人 · 较单独节税 ¥{sm['total_tax_saved_vs_standalone_cny']:,.2f}"
                )
                preview_name = Path(cert["artifacts"]["report_html"]["path"]).name
                status = cert["status"]
                extra_meta = {
                    "employee_count": sm["employee_count"],
                    "total_bonus_planned_cny": sm["total_bonus_planned_cny"],
                    "total_tax_saved_cny": sm["total_tax_saved_cny"],
                    "total_tax_saved_vs_standalone_cny": sm["total_tax_saved_vs_standalone_cny"],
                    "total_tax_saved_vs_merged_cny": sm["total_tax_saved_vs_merged_cny"],
                    "trapped_employee_count": sm["trapped_employee_count"],
                    "disclaimer": BONUS_TAX_DISCLAIMER_ZH,
                }
            elif svc_norm == "freelance_quote_batch" and ext in {".csv", ".tsv"}:
                cert = settle_freelance_quote_batch(input_path, out_dir)
                engine = "freelance-quote-batch-cn"
                sm = cert["summary"]
                summary_zh = (
                    f"外包报价与劳务结算 {sm['project_count']:,} 笔 · 总额 ¥{sm['total_gross_cny']:,.2f} · "
                    f"预扣 ¥{sm['total_withhold_tax_cny']:,.2f} · 汇算净退补 "
                    f"{'+' if sm['net_refund_delta_cny'] >= 0 else '-'}¥{abs(sm['net_refund_delta_cny']):,.2f}"
                )
                preview_name = Path(cert["artifacts"]["report_html"]["path"]).name
                status = cert["status"]
                extra_meta = {
                    "project_count": sm["project_count"],
                    "total_gross_cny": sm["total_gross_cny"],
                    "total_gross_upper_cn": sm["total_gross_upper_cn"],
                    "total_withhold_tax_cny": sm["total_withhold_tax_cny"],
                    "total_withhold_net_cny": sm["total_withhold_net_cny"],
                    "net_refund_delta_cny": sm["net_refund_delta_cny"],
                    "total_final_net_cny": sm["total_final_net_cny"],
                    "refund_project_count": sm["refund_project_count"],
                    "owe_project_count": sm["owe_project_count"],
                    "disclaimer": FREELANCE_QUOTE_DISCLAIMER_ZH,
                }
            elif svc_norm == "invoice_dedup_batch" and ext in {".csv", ".tsv"}:
                cert = audit_invoice_dedup_batch(input_path, out_dir)
                engine = "invoice-dedup-batch-cn"
                sm = cert["summary"]
                summary_zh = (
                    f"电子发票查重 {sm['total_rows']:,} 张 · 净台账 {sm['clean_rows_count']:,} 张 · "
                    f"拦截重复 {sm['duplicate_rows_count']:,} 张 (省 ¥{sm['duplicate_amount_saved']:,.2f}) · "
                    f"税差 {sm['tax_math_errors_count']:,} 笔 · 净额 ¥{sm['clean_total_cny']:,.2f}"
                )
                preview_name = Path(cert["artifacts"]["report_html"]["path"]).name
                status = cert["status"]
                extra_meta = {
                    "total_rows": sm["total_rows"],
                    "clean_rows_count": sm["clean_rows_count"],
                    "duplicate_rows_count": sm["duplicate_rows_count"],
                    "duplicate_amount_saved": sm["duplicate_amount_saved"],
                    "tax_math_errors_count": sm["tax_math_errors_count"],
                    "anomaly_warnings_count": sm["anomaly_warnings_count"],
                    "clean_total_cny": sm["clean_total_cny"],
                    "clean_total_upper_zh": sm["clean_total_upper_zh"],
                    "disclaimer": INVOICE_DEDUP_DISCLAIMER_ZH,
                }
            elif ext in TABLE_EXTENSIONS:
                cert = forge_spreadsheet(input_path, out_dir, excel_max_rows=50000)
                engine = "excel-forge"
                cs = cert["cleaning_stats"]
                summary_zh = (
                    f"清洗 {cs['rows_in']:,}→{cs['rows_out']:,} 行 · 去重 {cs['duplicates_dropped']:,} 行 · "
                    f"检出异常 {cert['anomaly_summary']['total_flagged_exported']:,} 条 · 完整度 {cs['completeness_pct']}%"
                )
                preview_name = Path(cert["artifacts"]["html_dashboard"]["path"]).name
                status = cert["status"]
            else:
                profile = doc_profile if doc_profile in ("gb_thesis", "gb_engineering") else "gb_thesis"
                cert = format_document(input_path, out_dir, profile_name=profile)
                engine = f"doc-formatter ({profile})"
                m = cert["metrics"]
                summary_zh = (
                    f"国标排版评分 {m['score_before']}→{m['score_after']} 分 · "
                    f"修复标点空格 {m['punctuation_and_space_fixes']} 处 · "
                    f"顺排标题 {m['headings_standardized']} 处 · 耗时 {cert['performance']['elapsed_ms']}ms"
                )
                preview_name = Path(cert["artifacts"]["html_preview"]["path"]).name
                status = cert["status"]

            bundle_zip = _zip_directory(out_dir, out_dir / f"{safe_stem}_deliverable.zip")
            zip_sha = sha256_file(bundle_zip)

        created_at = dt.datetime.now(dt.timezone.utc).isoformat()
        record: Dict[str, Any] = {
            "job_id": job_id,
            "source_mode": source_mode,
            "input_name": input_path.name,
            "engine": engine,
            "status": status,
            "summary_zh": summary_zh,
            "elapsed_ms": timer.elapsed_ms,
            "outbox_rel": job_id,
            "preview_file": preview_name,
            "preview_url": f"/files/{job_id}/{urllib.parse.quote(preview_name)}",
            "zip_file": bundle_zip.name,
            "download_url": f"/files/{job_id}/{urllib.parse.quote(bundle_zip.name)}",
            "zip_sha256": zip_sha,
            "artifacts": sorted(p.name for p in out_dir.iterdir() if p.is_file()),
            "created_at_utc": created_at,
        }
        if extra_meta:
            record["engine_detail"] = extra_meta

        conn = self._connect()
        try:
            conn.execute(
                """
                INSERT INTO nas_jobs (
                    job_id, source_mode, input_name, engine, status, summary_zh,
                    elapsed_ms, outbox_rel, preview_file, zip_file, zip_sha256, created_at_utc
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    job_id,
                    source_mode,
                    input_path.name,
                    engine,
                    status,
                    summary_zh,
                    timer.elapsed_ms,
                    job_id,
                    preview_name,
                    bundle_zip.name,
                    zip_sha,
                    created_at,
                ),
            )
            conn.commit()
        finally:
            conn.close()

        atomic_write_json(out_dir / "nas_job_receipt.json", record)
        return record

    def _collect_inbox_candidates(self) -> List[Tuple[Path, str]]:
        """Collect ready files from flat `/data/inbox/*` AND `/data/inbox/{contracts,resumes,docs,tables}/*`."""
        found: List[Tuple[Path, str]] = []
        for p in sorted(self.inbox_dir.iterdir()):
            if p.is_file() and not p.name.startswith(".") and p.suffix.lower() in ALLOWED_EXTENSIONS:
                found.append((p, ""))
            elif p.is_dir() and p.name in INBOX_SUBFOLDER_SERVICES:
                for sub_f in sorted(p.iterdir()):
                    if sub_f.is_file() and not sub_f.name.startswith(".") and sub_f.suffix.lower() in ALLOWED_EXTENSIONS:
                        found.append((sub_f, p.name))
        return found

    def scan_inbox_once(self) -> List[Dict[str, Any]]:
        """Process all ready files in `/data/inbox` (flat + typed subfolders), emit to `/data/outbox`, archive."""
        results: List[Dict[str, Any]] = []
        with self._lock:
            candidates = self._collect_inbox_candidates()
            for fp, subfolder_hint in candidates:
                try:
                    if not fp.exists() or fp.stat().st_size == 0 or fp.stat().st_size > self.max_upload_bytes:
                        continue
                    routed_service = _detect_watch_service(fp, subfolder_hint=subfolder_hint)
                    rec = self.process_file(fp, source_mode="watch_folder", service=routed_service)
                    archived = self.processed_dir / f"{rec['job_id']}_{_safe_filename(fp.name)}"
                    shutil.move(str(fp), str(archived))
                    results.append(rec)
                except Exception as exc:
                    err_dir = self.processed_dir / "failed"
                    err_dir.mkdir(parents=True, exist_ok=True)
                    if fp.exists():
                        shutil.move(str(fp), str(err_dir / _safe_filename(fp.name)))
                    results.append({"input_name": fp.name, "status": "ERROR", "error": str(exc)})
        return results

    def refresh_private_intel(self, *, force_live_http: Optional[bool] = None) -> Dict[str, Any]:
        """Generate private local AlphaBrief CN intelligence digest inside `/data/intel/`."""
        with self._intel_lock:
            allow_http = (not self.offline_only) if force_live_http is None else bool(force_live_http)
            res = generate_alphabrief_editions(self.intel_dir, allow_live_http=allow_http)
            self._last_intel_epoch = time.time()
            return res

    def get_latest_intel(self) -> Dict[str, Any]:
        with self._intel_lock:
            manifest_path = self.intel_dir / "alphabrief_cn_manifest.json"
            if manifest_path.exists():
                return json.loads(manifest_path.read_text(encoding="utf-8"))
        return self.refresh_private_intel(force_live_http=False)

    def list_jobs(self, limit: int = 30) -> List[Dict[str, Any]]:
        conn = self._connect()
        try:
            rows = conn.execute(
                "SELECT * FROM nas_jobs ORDER BY created_at_utc DESC LIMIT ?",
                (int(limit),),
            ).fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["preview_url"] = f"/files/{d['job_id']}/{urllib.parse.quote(d['preview_file'])}"
                d["download_url"] = f"/files/{d['job_id']}/{urllib.parse.quote(d['zip_file'])}"
                out.append(d)
            return out
        finally:
            conn.close()

    def status_snapshot(self) -> Dict[str, Any]:
        inbox_pending = len(self._collect_inbox_candidates())
        jobs = self.list_jobs(limit=100)
        return {
            "service": "LocalVault AI NAS Studio",
            "version": "2.5.0",
            "engines": [
                "doc-formatter",
                "excel-forge",
                "resume-ats-forge",
                "contract-audit-cn",
                "reimburse-audit-cn",
                "privacy-redact-cn",
                "bonus-tax-batch-cn",
                "freelance-quote-batch-cn",
                "invoice-dedup-batch-cn",
                "alphabrief-cn",
            ],
            "contract_disclaimer": CONTRACT_DISCLAIMER_ZH,
            "reimburse_disclaimer": REIMBURSE_DISCLAIMER_ZH,
            "redact_map_warning": REDACT_MAP_WARNING_ZH,
            "bonus_tax_disclaimer": BONUS_TAX_DISCLAIMER_ZH,
            "freelance_quote_disclaimer": FREELANCE_QUOTE_DISCLAIMER_ZH,
            "invoice_dedup_disclaimer": INVOICE_DEDUP_DISCLAIMER_ZH,
            "privacy_mode": "AIRGAPPED_OFFLINE_ONLY" if self.offline_only else "LOCAL_PROCESSING_WITH_PUBLIC_INTEL",
            "cloud_uploads": 0,
            "watcher_running": bool(self._watcher_thread and self._watcher_thread.is_alive()),
            "rss_mb": get_process_rss_mb(),
            "inbox_pending": inbox_pending,
            "jobs_completed": len(jobs),
            "paths": {
                "inbox": str(self.inbox_dir),
                "inbox_contracts": str(self.inbox_dir / "contracts"),
                "inbox_resumes": str(self.inbox_dir / "resumes"),
                "inbox_reimburse": str(self.inbox_dir / "reimburse"),
                "inbox_redact": str(self.inbox_dir / "redact"),
                "inbox_bonus_tax": str(self.inbox_dir / "bonus_tax"),
                "inbox_quote": str(self.inbox_dir / "quote"),
                "inbox_invoice": str(self.inbox_dir / "invoice"),
                "outbox": str(self.outbox_dir),
                "processed": str(self.processed_dir),
                "intel": str(self.intel_dir),
            },
        }

    def start_watcher(self) -> None:
        if self._watcher_thread and self._watcher_thread.is_alive():
            return
        self._stop_event.clear()

        def _loop() -> None:
            while not self._stop_event.is_set():
                try:
                    self.scan_inbox_once()
                    if (time.time() - self._last_intel_epoch) >= self.intel_interval_s:
                        self.refresh_private_intel()
                except Exception:
                    pass
                self._stop_event.wait(self.watch_interval_s)

        self._watcher_thread = threading.Thread(target=_loop, name="localvault-inbox-watcher", daemon=True)
        self._watcher_thread.start()

    def stop_watcher(self) -> None:
        self._stop_event.set()
        if self._watcher_thread and self._watcher_thread.is_alive():
            self._watcher_thread.join(timeout=3.0)
        self._watcher_thread = None


WORKSPACE_HTML = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="LocalVault AI NAS Studio v2.5：面向绿联 AI NAS 的 10 合 1 零云端上传本地隐私工作台，覆盖论文国标排版、10 万行脏表看板、求职 ATS 简历诊断、38 条合同风险体检、批量报销单核对、发 AI 前批量脱敏、年终奖批量算税、外包报价与劳务报酬算税、电子发票台账查重核税和私域情报早报">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%2310263E'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='15' font-weight='700' fill='%235EEAD4'%3E2.5%3C/text%3E%3C/svg%3E">
<title>LocalVault AI NAS Studio v2.5 · 10 合 1 本地隐私工作台</title>
<style>
  :root {{ --bg:#F5F3EE; --card:#FFFFFF; --ink:#0F172A; --muted:#525E6D; --navy:#10263E; --teal:#0F766E; --coral:#C2410C; --amber:#B45309; --border:#DDD8CE; --soft:#ECE8DF; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif; background:var(--bg); color:var(--ink); }}
  header {{ background:var(--navy); color:#fff; padding:20px 28px; border-bottom:4px solid var(--teal); display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:12px; }}
  header h1 {{ margin:0; font-size:21px; }}
  .pill {{ background:rgba(16,185,129,.22); border:1px solid rgba(52,211,153,.45); color:#A7F3D0; padding:6px 13px; border-radius:999px; font-size:12px; font-weight:700; }}
  .wrap {{ max-width:1200px; margin:0 auto; padding:22px 18px 48px; }}
  .stats {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(190px,1fr)); gap:12px; margin-bottom:18px; }}
  .stat {{ background:var(--card); border:2px solid var(--navy); border-radius:11px; padding:14px 16px; box-shadow:4px 4px 0 var(--navy); }}
  .stat .k {{ font-size:12px; color:var(--muted); font-weight:700; }}
  .stat .v {{ font-size:23px; font-weight:800; color:var(--navy); margin-top:4px; }}
  .grid {{ display:grid; grid-template-columns:1.2fr .8fr; gap:16px; margin-bottom:18px; }}
  @media (max-width:920px) {{ .grid {{ grid-template-columns:1fr; }} }}
  .card {{ background:var(--card); border:1.5px solid var(--border); border-radius:12px; padding:18px 20px; margin-bottom:16px; }}
  .card h2 {{ margin:0 0 12px; font-size:16px; color:var(--navy); }}
  .tabs {{ display:flex; flex-wrap:wrap; gap:8px; margin-bottom:12px; }}
  .tab-btn {{ background:var(--soft); color:var(--navy); border:1px solid var(--border); border-radius:999px; padding:6px 13px; font-size:12.5px; font-weight:700; cursor:pointer; }}
  .tab-btn.active {{ background:var(--navy); color:#fff; border-color:var(--navy); }}
  .disclaimer-note {{ display:none; background:#FFFBEB; border:1.5px solid #D97706; color:#92400E; border-radius:8px; padding:9px 12px; font-size:12.5px; font-weight:700; margin-bottom:10px; }}
  .disclaimer-note.show {{ display:block; }}
  .dropzone {{ border:2px dashed #94A3B8; border-radius:10px; padding:24px 18px; text-align:center; background:#FAF9F6; cursor:pointer; transition:border-color .15s; }}
  .dropzone.over {{ border-color:var(--teal); background:#F0FDFA; }}
  .row {{ display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin-top:12px; }}
  select, button {{ padding:8px 14px; border-radius:7px; font-size:13px; }}
  select {{ border:1px solid var(--border); background:#fff; }}
  textarea {{ width:100%; margin-top:10px; padding:9px 11px; border:1px solid var(--border); border-radius:8px; font-family:inherit; font-size:13px; display:none; }}
  textarea.show {{ display:block; }}
  button {{ border:none; background:var(--navy); color:#fff; cursor:pointer; font-weight:700; }}
  button.sec {{ background:var(--teal); }}
  button.ghost {{ background:var(--soft); color:var(--ink); }}
  .result-box {{ margin-top:14px; padding:14px; border-radius:9px; background:#F0FDF4; border:1px solid #BBF7D0; display:none; font-size:13px; }}
  .result-box a {{ color:var(--navy); font-weight:700; margin-right:14px; }}
  table {{ width:100%; border-collapse:collapse; font-size:13px; }}
  th {{ text-align:left; padding:8px; background:#F8FAFC; border-bottom:2px solid var(--border); }}
  td {{ padding:8px; border-bottom:1px solid #EFECE6; }}
  .muted {{ color:var(--muted); font-size:12.5px; }}
  .route-list {{ font-size:12.5px; color:#334155; padding-left:18px; line-height:1.75; margin:8px 0 12px; }}
  iframe.preview-frame {{ width:100%; height:480px; border:1px solid var(--border); border-radius:8px; margin-top:10px; background:#fff; }}
  footer {{ text-align:center; font-size:12px; color:var(--muted); margin-top:14px; }}
</style>
</head>
<body>
  <header>
    <div>
      <h1>LocalVault AI NAS Studio v2.5 · 10 合 1 本地隐私工作台</h1>
      <div style="font-size:12.5px;opacity:.85;margin-top:4px;">UGREEN UGOS Pro ARM64/x86 私有容器 · 论文排版 / 脏表看板 / 简历 ATS / 合同体检 / 报销核对 / 发AI前脱敏 / 年终奖算税 / 外包劳务算税 / 电子发票查重 / 私域情报 · 零云端上传</div>
    </div>
    <span class="pill" id="privacyBadge">AIRGAPPED · 0 字节离开局域网</span>
  </header>
  <div class="wrap">
    <section class="stats">
      <div class="stat"><div class="k">隐私保障</div><div class="v" id="stPrivacy">零云端上传</div></div>
      <div class="stat"><div class="k">内置本地引擎</div><div class="v" id="stEngines">10 合 1</div></div>
      <div class="stat"><div class="k">实时内存占用 (RSS)</div><div class="v" id="stRss">-- MB</div></div>
      <div class="stat"><div class="k">已自动交付任务</div><div class="v" id="stJobs">0</div></div>
      <div class="stat"><div class="k">Inbox 待处理文件</div><div class="v" id="stInbox">0</div></div>
    </section>

    <div class="grid">
      <section class="card">
        <h2>01 / 10 合 1 拖拽本地处理（&lt;1 秒出稿 + 验收清单）</h2>
        <div class="tabs" id="serviceTabs" role="tablist">
          <button type="button" class="tab-btn active" data-svc="doc_format">论文/报告排版</button>
          <button type="button" class="tab-btn" data-svc="excel_forge">10 万行表格看板</button>
          <button type="button" class="tab-btn" data-svc="resume_ats">简历 ATS + 3 套 A4</button>
          <button type="button" class="tab-btn" data-svc="contract_audit">合同风险离线体检</button>
          <button type="button" class="tab-btn" data-svc="reimburse_audit">报销单&amp;发票核对</button>
          <button type="button" class="tab-btn" data-svc="privacy_redact">发AI前本地脱敏</button>
          <button type="button" class="tab-btn" data-svc="bonus_tax_batch">年终奖批量算税</button>
          <button type="button" class="tab-btn" data-svc="freelance_quote_batch">外包报价与劳务算税</button>
          <button type="button" class="tab-btn" data-svc="invoice_dedup_batch">电子发票查重与核税</button>
        </div>
        <div class="disclaimer-note" id="contractDisclaimer">{CONTRACT_DISCLAIMER_ZH}</div>
        <div class="disclaimer-note" id="reimburseDisclaimer">{REIMBURSE_DISCLAIMER_ZH}</div>
        <div class="disclaimer-note" id="redactWarning">{REDACT_MAP_WARNING_ZH}</div>
        <div class="disclaimer-note" id="bonusTaxDisclaimer">{BONUS_TAX_DISCLAIMER_ZH}</div>
        <div class="disclaimer-note" id="freelanceQuoteDisclaimer">{FREELANCE_QUOTE_DISCLAIMER_ZH}</div>
        <div class="disclaimer-note" id="invoiceDedupDisclaimer">{INVOICE_DEDUP_DISCLAIMER_ZH}</div>
        <div class="dropzone" id="dropzone">
          <div id="dzTitle" style="font-size:15px;font-weight:700;margin-bottom:6px;">拖拽文件到此处，或点击选择本地文件</div>
          <div class="muted" id="dzHint">支持论文/报告/合同 (.md / .txt / .docx) · 简历 (.md / .txt / .json) · 表格 (.csv / .tsv / .xlsx) · 最大 20 MB</div>
          <input type="file" id="fileInput" style="display:none" accept=".md,.txt,.docx,.json,.csv,.tsv,.xlsx">
        </div>
        <textarea id="jdInput" rows="3" placeholder="（可选）粘贴目标岗位 JD 文本，用于简历 ATS 关键词覆盖度与缺失技能词诊断…"></textarea>
        <div class="row">
          <label class="muted" id="profileLbl">排版规范：</label>
          <select id="profileSel">
            <option value="gb_thesis">国标高校学位论文 (GB/T 7713/7714)</option>
            <option value="gb_engineering">国标工程技术报告 (GB/T 9704)</option>
          </select>
          <button id="uploadBtn" type="button">开始本地极速处理</button>
        </div>
        <div class="result-box" id="resultBox"></div>
      </section>

      <section class="card">
        <h2>02 / SMB 监听目录自动路由 &amp; 私域情报</h2>
        <p class="muted" style="line-height:1.6;">
          通过 Windows 网上邻居 / Mac Finder 直接将文件拖入 NAS 共享目录，后台 <code>InboxWatcher</code> 1 秒内自动分类处理并写入 <code>/data/outbox</code>：
        </p>
        <ul class="route-list">
          <li><code>/data/inbox/contracts/</code> 或含「合同/协议」文件名 → <strong>合同风险体检 (38 条规则)</strong></li>
          <li><code>/data/inbox/resumes/</code> 或含「简历/resume」文件名 → <strong>简历 ATS + 3 套 A4 模板</strong></li>
          <li><code>/data/inbox/reimburse/</code> 或含「报销/差旅/reimburse」CSV/TSV → <strong>万行级报销单与发票离线核对 + A4 封面</strong></li>
          <li><code>/data/inbox/redact/</code> 或含「脱敏/redact」文本/CSV → <strong>发给 AI 前批量可逆脱敏 + 本地映射表</strong></li>
          <li><code>/data/inbox/bonus_tax/</code> 或含「年终奖/bonus」CSV → <strong>5,000 人年终奖批量算税优化 + 6 大红区预警</strong></li>
          <li><code>/data/inbox/quote/</code> 或含「报价/劳务/quote」CSV → <strong>5,000 笔外包报价与劳务报酬预扣/汇算结算</strong></li>
          <li><code>/data/inbox/invoice/</code> 或含「发票/数电/invoice」CSV → <strong>5,000 张电子发票双格式查重与 ±¥0.02 税额核验</strong></li>
          <li><code>/data/inbox/tables/</code> 或其他 <code>.csv/.xlsx</code> → <strong>10 万行清洗 + 离线 BI 看板</strong></li>
          <li><code>/data/inbox/docs/</code> 或其他 <code>.md/.docx</code> → <strong>国标论文/报告排版</strong></li>
        </ul>
        <div class="row">
          <button class="sec" id="scanBtn" type="button">立即扫描 /data/inbox</button>
          <button class="ghost" id="intelBtn" type="button">查看私域 AlphaBrief 情报</button>
        </div>
        <div id="watchStatus" class="muted" style="margin-top:12px;"></div>
      </section>
    </div>

    <section class="card" id="previewCard" style="display:none;">
      <h2>实时交付结果预览</h2>
      <iframe class="preview-frame" id="previewFrame" title="交付预览"></iframe>
    </section>

    <section class="card">
      <h2>03 / 最近本地处理记录（SQLite WAL 持久化）</h2>
      <div style="overflow-x:auto;">
        <table>
          <thead><tr><th>时间</th><th>来源</th><th>文件名</th><th>引擎</th><th>质检摘要</th><th>耗时</th><th>交付</th></tr></thead>
          <tbody id="jobsBody"><tr><td colspan="7" class="muted">暂无处理记录</td></tr></tbody>
        </table>
      </div>
    </section>
    <footer>LocalVault AI NAS Studio v2.5 · 10 合 1 零云端上传 · 合同免责声明：{CONTRACT_DISCLAIMER_ZH} · 报销声明：{REIMBURSE_DISCLAIMER_ZH} · 个税试算声明：{BONUS_TAX_DISCLAIMER_ZH} · 外包报价声明：{FREELANCE_QUOTE_DISCLAIMER_ZH} · 电子发票查重声明：{INVOICE_DEDUP_DISCLAIMER_ZH}</footer>
  </div>
<script>
const dz = document.getElementById('dropzone');
const fi = document.getElementById('fileInput');
const jdBox = document.getElementById('jdInput');
const discBox = document.getElementById('contractDisclaimer');
const reimbDiscBox = document.getElementById('reimburseDisclaimer');
const redactWarnBox = document.getElementById('redactWarning');
const bonusTaxDiscBox = document.getElementById('bonusTaxDisclaimer');
const freelanceQuoteDiscBox = document.getElementById('freelanceQuoteDisclaimer');
const invoiceDedupDiscBox = document.getElementById('invoiceDedupDisclaimer');
const profileSel = document.getElementById('profileSel');
const profileLbl = document.getElementById('profileLbl');
let selectedFile = null;
let activeService = 'doc_format';

document.getElementById('serviceTabs').addEventListener('click', (ev) => {{
  const btn = ev.target.closest('button[data-svc]');
  if (!btn) return;
  activeService = btn.dataset.svc;
  document.querySelectorAll('#serviceTabs .tab-btn').forEach(b => b.classList.toggle('active', b === btn));
  jdBox.classList.toggle('show', activeService === 'resume_ats' || activeService === 'privacy_redact');
  jdBox.placeholder = activeService === 'privacy_redact'
    ? '（可选）输入需要额外屏蔽的自定义敏感词，用逗号分隔，例如：星辰科技有限公司,张明远'
    : '（可选）粘贴目标岗位 JD 文本，用于简历 ATS 关键词覆盖度与缺失技能词诊断…';
  discBox.classList.toggle('show', activeService === 'contract_audit');
  reimbDiscBox.classList.toggle('show', activeService === 'reimburse_audit');
  redactWarnBox.classList.toggle('show', activeService === 'privacy_redact');
  bonusTaxDiscBox.classList.toggle('show', activeService === 'bonus_tax_batch');
  freelanceQuoteDiscBox.classList.toggle('show', activeService === 'freelance_quote_batch');
  invoiceDedupDiscBox.classList.toggle('show', activeService === 'invoice_dedup_batch');
  const showProf = activeService === 'doc_format';
  profileSel.style.display = showProf ? 'inline-block' : 'none';
  profileLbl.style.display = showProf ? 'inline-block' : 'none';
}});

dz.onclick = () => fi.click();
dz.ondragover = e => {{ e.preventDefault(); dz.classList.add('over'); }};
dz.ondragleave = () => dz.classList.remove('over');
dz.ondrop = e => {{
  e.preventDefault(); dz.classList.remove('over');
  if (e.dataTransfer.files.length) {{ selectedFile = e.dataTransfer.files[0]; document.getElementById('dzTitle').textContent = '已选择：' + selectedFile.name; }}
}};
fi.onchange = () => {{ if (fi.files.length) {{ selectedFile = fi.files[0]; document.getElementById('dzTitle').textContent = '已选择：' + selectedFile.name; }} }};

async function refreshStatus() {{
  const h = await fetch('/health').then(r => r.json());
  document.getElementById('stRss').textContent = h.rss_mb + ' MB';
  document.getElementById('stJobs').textContent = h.jobs_completed;
  document.getElementById('stInbox').textContent = h.inbox_pending;
  document.getElementById('stEngines').textContent = (h.engines ? h.engines.length : 10) + ' 合 1';
  document.getElementById('stPrivacy').textContent = h.cloud_uploads === 0 ? '零云端上传' : '混合';
  document.getElementById('watchStatus').textContent = '监听状态：' + (h.watcher_running ? '运行中' : '按需扫描') + ' · Inbox: ' + h.paths.inbox;

  const j = await fetch('/api/jobs').then(r => r.json());
  const tb = document.getElementById('jobsBody');
  if (!j.jobs || !j.jobs.length) {{ tb.innerHTML = '<tr><td colspan="7" class="muted">暂无处理记录</td></tr>'; return; }}
  tb.innerHTML = j.jobs.map(x => `<tr>
    <td>${{(x.created_at_utc||'').slice(11,19)}}</td>
    <td>${{x.source_mode}}</td>
    <td>${{x.input_name}}</td>
    <td>${{x.engine}}</td>
    <td>${{x.summary_zh}}</td>
    <td>${{x.elapsed_ms}} ms</td>
    <td><a href="${{x.preview_url}}" target="_blank">预览</a> · <a href="${{x.download_url}}">下载ZIP</a></td>
  </tr>`).join('');
}}

document.getElementById('uploadBtn').onclick = async () => {{
  if (!selectedFile) {{ alert('请先选择要处理的本地文件'); return; }}
  const fd = new FormData();
  fd.append('file', selectedFile);
  fd.append('service', activeService);
  fd.append('profile', profileSel.value);
  if ((activeService === 'resume_ats' || activeService === 'privacy_redact') && jdBox.value.trim()) {{
    fd.append('jd_text', jdBox.value.trim());
  }}
  const res = await fetch('/api/process', {{ method:'POST', body:fd }});
  const data = await res.json();
  const box = document.getElementById('resultBox');
  box.style.display = 'block';
  if (!res.ok) {{ box.style.background = '#FEF2F2'; box.textContent = '处理失败：' + (data.error || res.status); return; }}
  box.style.background = '#F0FDF4';
  box.innerHTML = `<div><strong>交付成功 (${{data.elapsed_ms}} ms)</strong> · ${{data.summary_zh}}</div>
    <div style="margin-top:8px;"><a href="${{data.download_url}}">下载完整交付包 (ZIP)</a><a href="${{data.preview_url}}" target="_blank">新窗口打开交互预览</a></div>`;
  document.getElementById('previewCard').style.display = 'block';
  document.getElementById('previewFrame').src = data.preview_url;
  refreshStatus();
}};

document.getElementById('scanBtn').onclick = async () => {{
  const res = await fetch('/api/watcher/scan', {{ method:'POST' }}).then(r => r.json());
  alert('Inbox 扫描完成：处理 ' + res.processed_count + ' 个文件');
  refreshStatus();
}};

document.getElementById('intelBtn').onclick = async () => {{
  await fetch('/api/intel/latest').then(r => r.json());
  document.getElementById('previewCard').style.display = 'block';
  document.getElementById('previewFrame').src = '/intel/alphabrief_cn_pro_card.html';
}};

refreshStatus();
</script>
</body>
</html>
"""


def make_nas_handler(engine: LocalVaultEngine) -> type[BaseHTTPRequestHandler]:
    class NasHandler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def log_message(self, fmt: str, *args: Any) -> None:
            pass

        def _send_headers(self, status: int, content_type: str, content_len: int) -> None:
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(content_len))
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("X-Frame-Options", "SAMEORIGIN")
            self.send_header("Referrer-Policy", "no-referrer")
            self.end_headers()

        def _send_json(self, status: int, obj: Any) -> None:
            raw = (json.dumps(obj, ensure_ascii=False) + "\n").encode("utf-8")
            self._send_headers(status, "application/json; charset=utf-8", len(raw))
            self.wfile.write(raw)

        def _send_bytes(self, status: int, data: bytes, ctype: str) -> None:
            self._send_headers(status, ctype, len(data))
            self.wfile.write(data)

        def do_GET(self) -> None:
            parsed = urllib.parse.urlsplit(self.path)
            path = urllib.parse.unquote(parsed.path)

            if path == "/" or path == "/index.html":
                self._send_bytes(HTTPStatus.OK, WORKSPACE_HTML.encode("utf-8"), "text/html; charset=utf-8")
                return
            if path == "/health":
                self._send_json(HTTPStatus.OK, engine.status_snapshot())
                return
            if path == "/api/jobs":
                self._send_json(HTTPStatus.OK, {"jobs": engine.list_jobs(limit=50)})
                return
            if path == "/api/intel/latest":
                self._send_json(HTTPStatus.OK, engine.get_latest_intel())
                return
            if path.startswith("/intel/"):
                rel = path[len("/intel/"):]
                try:
                    target = safe_resolve_under(engine.intel_dir, rel)
                except ValueError:
                    self._send_json(HTTPStatus.FORBIDDEN, {"error": "path_traversal_blocked"})
                    return
                if not target.is_file():
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "intel_file_not_found"})
                    return
                ctype = mimetypes.guess_type(target.name)[0] or "application/octet-stream"
                if ctype.startswith("text/"):
                    ctype += "; charset=utf-8"
                self._send_bytes(HTTPStatus.OK, target.read_bytes(), ctype)
                return
            if path.startswith("/files/"):
                rel = path[len("/files/"):]
                if ".." in rel or rel.startswith("/") or "\\" in rel:
                    self._send_json(HTTPStatus.FORBIDDEN, {"error": "path_traversal_blocked"})
                    return
                try:
                    target = safe_resolve_under(engine.outbox_dir, rel)
                except ValueError:
                    self._send_json(HTTPStatus.FORBIDDEN, {"error": "path_traversal_blocked"})
                    return
                if not target.is_file():
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "artifact_not_found"})
                    return
                ctype = mimetypes.guess_type(target.name)[0] or "application/octet-stream"
                if ctype.startswith("text/") or ctype == "application/json":
                    ctype += "; charset=utf-8"
                self._send_bytes(HTTPStatus.OK, target.read_bytes(), ctype)
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"error": "not_found"})

        def do_POST(self) -> None:
            parsed = urllib.parse.urlsplit(self.path)
            path = parsed.path
            length = int(self.headers.get("Content-Length") or 0)
            if length > engine.max_upload_bytes:
                drain = min(length, engine.max_upload_bytes + 262144)
                if drain > 0:
                    try:
                        self.rfile.read(drain)
                    except OSError:
                        pass
                self.close_connection = True
                self._send_json(
                    HTTPStatus.REQUEST_ENTITY_TOO_LARGE,
                    {"error": "payload_exceeds_limit", "max_bytes": engine.max_upload_bytes},
                )
                return
            body = self.rfile.read(length) if length > 0 else b""

            if path == "/api/watcher/scan":
                items = engine.scan_inbox_once()
                self._send_json(HTTPStatus.OK, {"processed_count": len(items), "jobs": items})
                return

            if path == "/api/intel/refresh":
                res = engine.refresh_private_intel()
                self._send_json(HTTPStatus.OK, res)
                return

            if path == "/api/process":
                ctype = self.headers.get("Content-Type", "")
                filename = ""
                file_bytes = b""
                profile = "gb_thesis"
                service = "auto"
                jd_text = ""

                if "multipart/form-data" in ctype:
                    fields, uploaded = _parse_multipart_form(ctype, body)
                    profile = fields.get("profile", "gb_thesis")
                    service = fields.get("service", "auto")
                    jd_text = fields.get("jd_text", "")
                    if uploaded:
                        filename, file_bytes = uploaded
                elif "application/json" in ctype:
                    try:
                        payload = json.loads(body.decode("utf-8"))
                        filename = str(payload.get("filename") or "")
                        profile = str(payload.get("profile") or "gb_thesis")
                        service = str(payload.get("service") or "auto")
                        jd_text = str(payload.get("jd_text") or "")
                        b64 = str(payload.get("content_base64") or "")
                        file_bytes = base64.b64decode(b64) if b64 else str(payload.get("content_text") or "").encode("utf-8")
                    except Exception:
                        self._send_json(HTTPStatus.BAD_REQUEST, {"error": "invalid_json_upload"})
                        return
                else:
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": "unsupported_content_type"})
                    return

                safe_name = _safe_filename(filename)
                if not file_bytes or Path(safe_name).suffix.lower() not in ALLOWED_EXTENSIONS:
                    self._send_json(
                        HTTPStatus.BAD_REQUEST,
                        {"error": "invalid_or_unsupported_file", "allowed": sorted(ALLOWED_EXTENSIONS)},
                    )
                    return

                # Sanitize filename against prompt injection patterns
                if scan_inbound_prompt_injection(filename)["is_injection"]:
                    safe_name = f"sanitized_upload{Path(safe_name).suffix.lower()}"

                staging_dir = engine.state_dir / "staging"
                staging_dir.mkdir(parents=True, exist_ok=True)
                tmp_src = staging_dir / f"{int(time.time() * 1000)}_{safe_name}"
                tmp_src.write_bytes(file_bytes)
                try:
                    rec = engine.process_file(
                        tmp_src,
                        source_mode="web_upload",
                        doc_profile=profile,
                        service=service,
                        jd_text=jd_text,
                    )
                finally:
                    tmp_src.unlink(missing_ok=True)

                self._send_json(HTTPStatus.OK, rec)
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"error": "not_found"})

    return NasHandler


class LocalVaultServer:
    """Lifecycle-managed NAS HTTP server + SMB watch-folder daemon (clean shutdown, zero orphans)."""

    def __init__(
        self,
        *,
        host: str = "127.0.0.1",
        port: int = 8410,
        data_root: Path | str,
        offline_only: bool = True,
        start_watcher: bool = True,
        watch_interval_s: float = 1.5,
        max_upload_bytes: int = DEFAULT_MAX_UPLOAD_BYTES,
    ) -> None:
        self.engine = LocalVaultEngine(
            data_root=data_root,
            offline_only=offline_only,
            watch_interval_s=watch_interval_s,
            max_upload_bytes=max_upload_bytes,
        )
        self.httpd = ThreadingHTTPServer((host, port), make_nas_handler(self.engine))
        self.httpd.daemon_threads = True
        self.host, self.port = self.httpd.server_address[:2]
        self._start_watcher = start_watcher
        self._thread: Optional[threading.Thread] = None

    def start_background(self) -> None:
        if self._start_watcher:
            self.engine.start_watcher()
        self._thread = threading.Thread(target=self.httpd.serve_forever, kwargs={"poll_interval": 0.2}, daemon=True)
        self._thread.start()

    def serve_forever(self) -> None:
        if self._start_watcher:
            self.engine.start_watcher()
        try:
            self.httpd.serve_forever(poll_interval=0.2)
        finally:
            self.stop()

    def stop(self) -> None:
        self.engine.stop_watcher()
        self.httpd.shutdown()
        self.httpd.server_close()
        if self._thread and self._thread.is_alive():
            self._thread.join(timeout=3.0)
        self._thread = None


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(prog="localvault-nas", description="LocalVault AI NAS Studio v2.2 Appliance")
    parser.add_argument("--host", default=os.environ.get("LOCALVAULT_HOST", "0.0.0.0"))
    parser.add_argument("--port", type=int, default=int(os.environ.get("LOCALVAULT_PORT", "8410")))
    parser.add_argument("--data-root", default=os.environ.get("LOCALVAULT_DATA_ROOT", str(NAS_DIR / "nas_data")))
    parser.add_argument("--allow-public-intel", action="store_true", help="Allow read-only public intel refresh")
    parser.add_argument("--watch-interval", type=float, default=1.5)
    args = parser.parse_args(argv)

    offline_env = os.environ.get("LOCALVAULT_OFFLINE_ONLY", "true").lower() in ("1", "true", "yes")
    offline_only = False if args.allow_public_intel else offline_env
    srv = LocalVaultServer(
        host=args.host,
        port=args.port,
        data_root=args.data_root,
        offline_only=offline_only,
        watch_interval_s=args.watch_interval,
    )
    print(f"[LocalVault AI NAS Studio v2.2] listening on http://{srv.host}:{srv.port} (data={args.data_root}, offline_only={offline_only})")
    srv.serve_forever()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

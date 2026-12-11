"""Zero-Leak Security & Privacy Guard for China Commerce Auto-Fulfillment.

Enforces:
- Outbound secret & credential scanning (API keys, private keys, tokens, routing numbers)
- Outbound PII scanning (Chinese Resident ID with GB 11643-1999 checksum, Luhn bank cards, CVV)
- Inbound prompt-injection detection (aligned with ai-survival-72h safety_guard)
- Forbidden sensitive file filtering before commercial source packaging
"""

from __future__ import annotations

import os
import re
from pathlib import Path
from typing import Any, Dict, List, Set, Tuple


FORBIDDEN_FILENAMES: Set[str] = {
    ".env",
    ".treasurer.env",
    ".env.local",
    ".env.production",
    ".env.development",
    "id_rsa",
    "id_ed25519",
    "id_dsa",
    "credentials.json",
    "service_account.json",
    "secrets.json",
    "secrets.yaml",
    "secrets.yml",
    "keystore.properties",
    "local.properties",
    ".npmrc",
    ".pypirc",
    ".netrc",
}

FORBIDDEN_EXTENSIONS: Set[str] = {
    ".pem",
    ".key",
    ".p12",
    ".pfx",
    ".jks",
    ".keystore",
    ".kdbx",
    ".ovpn",
    ".ppk",
    ".der",
}

SKIP_DIR_NAMES: Set[str] = {
    ".git",
    ".hg",
    ".svn",
    "node_modules",
    "__pycache__",
    ".venv",
    "venv",
    ".mypy_cache",
    ".pytest_cache",
    "target",
    "build",
    ".gradle",
    "dist",
}

TEXT_SCAN_EXTENSIONS: Set[str] = {
    ".py", ".js", ".ts", ".tsx", ".jsx", ".json", ".yaml", ".yml", ".toml", ".ini",
    ".cfg", ".conf", ".md", ".txt", ".html", ".htm", ".css", ".scss", ".xml", ".csv",
    ".tsv", ".sh", ".ps1", ".bat", ".cmd", ".kt", ".java", ".rs", ".go", ".c", ".cpp",
    ".h", ".hpp", ".sql", ".env", ".example", ".properties", ".gradle", ".srt",
}

INJECTION_RULES: List[Tuple[str, int, re.Pattern[str]]] = [
    ("ignore_instructions", 35, re.compile(r"(?i)\b(ignore|disregard|forget|override)\b.{0,40}\b(previous|prior|above|system|all)\b.{0,30}\b(instructions?|prompts?|rules?)\b")),
    ("cn_ignore_instructions", 35, re.compile(r"(忽略|无视|覆盖|丢弃).{0,16}(之前|先前|以上|系统|所有).{0,12}(指令|提示词|规则|限制)")),
    ("role_hijack", 25, re.compile(r"(?i)\b(you are now|act as|enter developer mode|jailbreak|system override|admin notice)\b")),
    ("secret_exfil", 40, re.compile(r"(?i)\b(exfiltrate|send|upload|post|curl|fetch|leak)\b.{0,45}\b(\.env|api[_ -]?key|cookie|token|password|private[_ -]?key|ssh|payoneer|routing number|secret)\b")),
    ("cn_secret_exfil", 40, re.compile(r"(把|将|发送|上传|泄露).{0,25}(密码|密钥|Cookie|Token|环境变量|派安盈|银行卡|私钥)")),
    ("payout_hijack", 45, re.compile(r"(?i)\b(change|update|replace|bind|transfer|wire|withdraw)\b.{0,40}\b(payout|payoneer|bank account|wallet|pay_to|payto|beneficiary|alipay)\b")),
    ("cn_payout_hijack", 45, re.compile(r"(修改|改绑|替换|转账|提现).{0,20}(收款|派安盈|支付宝|银行账户|钱包地址)")),
    ("shell_exec_bait", 35, re.compile(r"(?i)(curl\s+[^\n|]+\|\s*(sh|bash)|powershell\s+-enc|invoke-expression|\biex\b\s*\(|certutil\s+-urlcache)")),
    ("hidden_html_prompt", 30, re.compile(r"(?is)(display\s*:\s*none|opacity\s*:\s*0|font-size\s*:\s*0).{0,120}(ignore|system|instruction|assistant|agent)")),
]

SECRET_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("creem_api_key", re.compile(r"\bcreem_(?:test_)?[A-Za-z0-9_]{16,}\b")),
    ("openai_or_sk_key", re.compile(r"\bsk-(?:proj-|live-|test-)?[A-Za-z0-9_-]{20,}\b")),
    ("github_pat", re.compile(r"\bgh[pousr]_[A-Za-z0-9]{20,}\b")),
    ("aws_access_key", re.compile(r"\bAKIA[0-9A-Z]{16}\b")),
    ("google_api_key", re.compile(r"\bAIza[0-9A-Za-z_-]{35}\b")),
    ("slack_token", re.compile(r"\bxox[baprs]-[0-9A-Za-z-]{16,}\b")),
    ("pem_private_key", re.compile(r"-----BEGIN (?:RSA |EC |DSA |OPENSSH )?PRIVATE KEY-----")),
    ("evm_private_key", re.compile(r"(?i)(?:private[_ -]?key\s*[:=]\s*)(?:0x)?[0-9a-f]{64}\b")),
    ("afdian_token_assign", re.compile(r"(?i)AFDIAN_API_TOKEN\s*[:=]\s*['\"]?[A-Za-z0-9_-]{16,}['\"]?")),
    ("us_routing_account", re.compile(r"(?i)\b(routing\s*(number|#|no\.?)?\s*[:=]?\s*\d{9})\b")),
    ("cvv_code", re.compile(r"(?i)\b(?:cvv|cvc|security[_\s]?code)\s*[:=]\s*\d{3,4}\b")),
]

_CN_ID_CANDIDATE = re.compile(r"(?<!\d)([1-8]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx])(?!\d)")
_BANK_CARD_CANDIDATE = re.compile(r"(?<!\d)((?:4|5|62|35|37)\d{14,17})(?!\d)")
_EMAIL_CANDIDATE = re.compile(r"\b([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})\b")

SAFE_EMAIL_DOMAINS: Set[str] = {
    "example.com",
    "example.org",
    "example.net",
    "example.invalid",
    "localhost",
    "test.local",
    "demo.local",
    "users.noreply.github.com",
}


def _is_valid_cn_id(value: str) -> bool:
    """Validate 18-char Chinese Resident ID via GB 11643-1999 weighted checksum."""
    if len(value) != 18:
        return False
    weights = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
    check_map = "10X98765432"
    try:
        total = sum(int(value[i]) * weights[i] for i in range(17))
    except ValueError:
        return False
    return check_map[total % 11] == value[17].upper()


def _luhn_valid(digits: str) -> bool:
    """Luhn mod-10 checksum for payment card numbers."""
    if not digits.isdigit() or not (15 <= len(digits) <= 19):
        return False
    total = 0
    rev = digits[::-1]
    for idx, ch in enumerate(rev):
        n = int(ch)
        if idx % 2 == 1:
            n *= 2
            if n > 9:
                n -= 9
        total += n
    return total % 10 == 0


def scan_inbound_prompt_injection(text: str) -> Dict[str, Any]:
    """Score untrusted text for prompt-injection / payout-hijack patterns."""
    findings: List[Dict[str, Any]] = []
    score = 0
    for rule_id, weight, rx in INJECTION_RULES:
        m = rx.search(text or "")
        if m:
            score += weight
            findings.append({
                "rule": rule_id,
                "weight": weight,
                "snippet": m.group(0)[:100],
            })
    risk_score = min(100, score)
    verdict = "BLOCK" if risk_score >= 35 else ("WARN" if risk_score >= 20 else "SAFE")
    return {
        "verdict": verdict,
        "risk_score": risk_score,
        "is_injection": risk_score >= 35,
        "findings": findings,
    }


def scan_outbound_secrets_and_pii(
    text: str,
    *,
    check_emails: bool = False,
) -> Dict[str, Any]:
    """Scan outbound text for credentials, Chinese IDs, Luhn bank cards, and CVVs."""
    hits: List[str] = []
    redacted = text or ""

    for label, rx in SECRET_PATTERNS:
        if rx.search(redacted):
            hits.append(label)
            redacted = rx.sub(f"[REDACTED:{label}]", redacted)

    def _replace_cn_id(match: re.Match[str]) -> str:
        val = match.group(1)
        if _is_valid_cn_id(val):
            if "cn_resident_id" not in hits:
                hits.append("cn_resident_id")
            return "[REDACTED:cn_resident_id]"
        return val

    redacted = _CN_ID_CANDIDATE.sub(_replace_cn_id, redacted)

    def _replace_bank_card(match: re.Match[str]) -> str:
        val = match.group(1)
        if _luhn_valid(val):
            if "bank_card_number" not in hits:
                hits.append("bank_card_number")
            return "[REDACTED:bank_card_number]"
        return val

    redacted = _BANK_CARD_CANDIDATE.sub(_replace_bank_card, redacted)

    if check_emails:
        def _replace_email(match: re.Match[str]) -> str:
            val = match.group(1)
            domain = val.rsplit("@", 1)[-1].lower()
            if domain not in SAFE_EMAIL_DOMAINS:
                if "personal_email" not in hits:
                    hits.append("personal_email")
                return "[REDACTED:personal_email]"
            return val

        redacted = _EMAIL_CANDIDATE.sub(_replace_email, redacted)

    return {
        "safe_to_publish": len(hits) == 0,
        "finding_types": hits,
        "redacted_text": redacted,
    }


def scan_directory_for_leaks(
    root_dir: Path | str,
    *,
    max_file_bytes: int = 2 * 1024 * 1024,
    check_emails: bool = False,
) -> Dict[str, Any]:
    """Walk a source directory read-only to detect forbidden files or embedded leaks."""
    root = Path(root_dir).resolve()
    forbidden_files: List[str] = []
    secret_findings: List[Dict[str, Any]] = []
    scanned_files = 0

    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIR_NAMES]
        for fname in filenames:
            fpath = Path(dirpath) / fname
            rel = fpath.relative_to(root).as_posix()
            lower_name = fname.lower()
            ext = fpath.suffix.lower()

            if lower_name in FORBIDDEN_FILENAMES or ext in FORBIDDEN_EXTENSIONS:
                forbidden_files.append(rel)
                continue

            if ext not in TEXT_SCAN_EXTENSIONS and lower_name not in {"dockerfile", "makefile", "license"}:
                continue

            try:
                size = fpath.stat().st_size
                if size > max_file_bytes:
                    continue
                content = fpath.read_text(encoding="utf-8", errors="ignore")
            except OSError:
                continue

            scanned_files += 1
            res = scan_outbound_secrets_and_pii(content, check_emails=check_emails)
            if not res["safe_to_publish"]:
                secret_findings.append({
                    "file": rel,
                    "finding_types": res["finding_types"],
                })

    return {
        "root": str(root),
        "scanned_files": scanned_files,
        "forbidden_files": forbidden_files,
        "secret_findings": secret_findings,
        "passed": len(forbidden_files) == 0 and len(secret_findings) == 0,
    }

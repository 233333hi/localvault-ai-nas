# LocalVault AI NAS Studio v2.5

[![License: MIT](https://img.shields.io/badge/License-MIT-0F766E.svg)](LICENSE)
[![Python 3.12+](https://img.shields.io/badge/Python-3.12%2B-10263E.svg)](#quick-start)
[![RAM < 150 MB](https://img.shields.io/badge/Peak%20RSS-%3C150%20MB-C2410C.svg)](#verified-benchmarks)
[![Zero Cloud Uploads](https://img.shields.io/badge/Cloud%20Uploads-0%20Bytes-059669.svg)](#privacy-architecture)

> **Nobody should upload private employment contracts, resumes, reimbursement invoices, e-invoice ledgers, payroll bonus tables, contractor labor-tax ledgers, raw LLM prompts, financial spreadsheets, or unpublished theses to third-party cloud services.**  
> **LocalVault AI NAS Studio v2.5** packs **10 deterministic, CPU-only privacy engines** into one lightweight ARM64/x86 Docker appliance for **UGREEN UGOS Pro NAS** (`< 150 MB` RAM, zero GPU required, `LOCALVAULT_OFFLINE_ONLY=true`, **`0` bytes leaving your LAN**).

**在线零上传免费体验版（无需安装，浏览器直接离线运行 12 合 1 工具箱）**：  
👉 **[https://caliperdev.site/cn-tools/index.html](https://caliperdev.site/cn-tools/index.html)**

<p align="center">
  <img src="docs/assets/05_xhs_local_privacy_nas.png" alt="LocalVault AI NAS Privacy Overview" width="32%" />
  <img src="docs/assets/09_xhs_contract_traps_audit.png" alt="38-Rule Offline Contract Risk Audit" width="32%" />
  <img src="docs/assets/10_xhs_4tools_privacy_hub.png" alt="Zero-Upload Local Privacy Hub" width="32%" />
</p>

---

## 10-in-1 Zero-Cloud-Leak Privacy Engines

| # | Engine | Input Formats | Measured Speed | Real-World Output |
|---|---|---|---|---|
| 1 | **`contract-audit-cn`** | `.md` / `.txt` / `.docx` | **`11.14 ms`** | 38 Chinese contract risk rules across 6 categories + balanced redline suggestions + printable HTML report (`0` trap vs `100` fair separation, `0` false positives) |
| 2 | **`resume-ats-forge`** | `.md` / `.txt` / `.json` + JD | **`18.53 ms`** | ATS match score (`>=85` strong vs `<45` weak) + missing JD skills + STAR quantification audit + **3 print-ready `@page A4` templates** |
| 3 | **`privacy-redact-cn`** | `.txt` / `.md` / `.csv` / `.tsv` | **`46.36 ms`** (10k lines) | Pure-stdlib reversible PII/secret redactor before sending docs to LLMs: masks phones, 18-digit IDs, bank cards, emails, API keys & custom company/person names + local-only `redaction_map.json` + exact character-for-character `restore_text()` round-trip |
| 4 | **`invoice-dedup-batch-cn`** | `.csv` / `.tsv` | **`52.93 ms`** (5k invoices) | Pure-stdlib PRC all-electronic (20-digit) & traditional (12-digit code + 8-digit no.) VAT invoice dedup, exact `±¥0.02` tax/total arithmetic check, seller tax ID validation, per-rate VAT summary (`1%/3%/6%/9%/13%/免税`), RMB uppercase, UTF-8 BOM CSV & printable A4 report |
| 5 | **`doc-formatter`** | `.md` / `.txt` / `.docx` | **`57.23 ms`** | GB/T 7713/7714 thesis & GB/T 9704 engineering `.docx` repair (`46 -> 96` score), OOXML three-line tables, dynamic `PAGE/NUMPAGES`, HTML preview & QC cert |
| 6 | **`reimburse-audit-cn`** | `.csv` / `.tsv` | **`79.26 ms`** (10k rows) | Pure-stdlib batch reimbursement & invoice reconciliation: exact `±¥0.02` VAT check (`0/1/3/6/9/13%`), normalized duplicate invoice detection, category budget caps, UTF-8 BOM CSV + printable A4 cover with Chinese financial uppercase |
| 7 | **`bonus-tax-batch-cn`** | `.csv` / `.tsv` | **`55.2 ms`** (5k employees) | Pure-stdlib PRC 2026 payroll annual bonus optimizer: standalone vs merged vs exact global optimal split `(B_standalone*, B_merged*)` + 6 official cliff trap-zone warnings + UTF-8 BOM CSV & printable A4 HR/finance summary report |
| 8 | **`freelance-quote-batch-cn`** | `.csv` / `.tsv` | **`62.10 ms`** (5k rows) | Pure-stdlib studio/agency contractor quotation & PRC 劳务报酬 withholding vs annual comprehensive settlement engine: exact 0/20/30/40% withholding, annual refund/owe delta, 30%/40%/30% milestones, RMB uppercase, UTF-8 BOM CSV & printable A4 report |
| 9 | **`excel-forge`** | `.csv` / `.tsv` / `.xlsx` | **`922.0 ms`** (100k rows) | Vectorized cleaning & dedup (`108,514 rows/s`), IQR + MAD anomaly audit, 4-sheet `.xlsx` with native charts + zero-CDN offline BI HTML dashboard |
| 10 | **`InboxWatcher` + Private Digest** | SMB `/data/inbox` | **`< 1.0 s`** | Automatic SMB drop-folder routing (`/data/inbox/{contracts,resumes,reimburse,redact,bonus_tax,quote,invoice,docs,tables}` + filename/header auto-detection) -> `/data/outbox` + atomic archive to `/data/processed` |

> **合规免责声明（Mandatory Disclaimers）**：  
> - 合同体检：本工具仅基于公开常见条款模式进行自动化风险标注与阅读辅助，不构成正式法律意见；重大金额签约前请咨询执业律师。  
> - 报销核对：本工具仅作本地离线表格整理、价税算术校验与重复票号提醒，不联网查验税务局发票真伪，不构成税务认证或法定报销凭证。  
> - 年终奖试算：本工具依据公开个税速算扣除表做本地试算，不构成正式税务筹划或申报意见，实际扣缴以自然人电子税务局 / 个税 App 为准。  
> - 外包报价与劳务试算：本工具仅按公开劳务报酬预扣率与常见外包排期模板做本地试算与文档排版，不构成正式税务或法律意见；大额签约与纳税申报请以自然人电子税务局及专业律师为准。  
> - 电子发票查重与核税：本工具仅在浏览器本地执行发票号码查重与算术核验，不上传任何票据数据，不替代国家税务总局全国增值税发票查验平台的真伪查验，具体入账与抵扣请以主管财务及税务机关规定为准。

---

## Quick Start (UGREEN UGOS Pro / Any Docker Host / Local Python)

### Option A: One-Command Docker Compose (UGREEN UGOS Pro ARM64 & x86_64)

```bash
git clone https://github.com/233333hi/localvault-ai-nas.git
cd localvault-ai-nas
docker compose up -d
```

Open **`http://<your-nas-ip>:8410`** in any browser on your LAN, or mount `./nas_data/inbox` over SMB and drag files directly into:
- `inbox/contracts/` (or any `.docx`/`.md` with `合同`/`协议`/`contract` in its name) -> **38-Rule Contract Audit**
- `inbox/resumes/` (or any `.md`/`.json` with `简历`/`resume`) -> **ATS Diagnosis + 3 A4 Templates**
- `inbox/reimburse/` (or any `.csv`/`.tsv` with `报销`/`差旅`/`reimburse` or reimburse columns) -> **10k-Row Reimbursement & Invoice Reconciliation**
- `inbox/invoice/` (or any `.csv`/`.tsv` with `发票`/`数电`/`invoice` or seller tax ID columns) -> **5,000-Invoice Batch Dedup & VAT Math Audit**
- `inbox/redact/` (or any `.txt`/`.md`/`.csv` with `脱敏`/`redact`) -> **10k-Line Reversible PII Redaction + Local Map**
- `inbox/bonus_tax/` (or any `.csv`/`.tsv` with `年终奖`/`bonus` or payroll columns) -> **5,000-Employee Annual Bonus Tax Optimization**
- `inbox/quote/` (or any `.csv`/`.tsv` with `报价`/`劳务`/`quote` or contractor ledger columns) -> **5,000-Row Freelance Quote & Labor Tax Settlement**
- `inbox/tables/` (or other `.csv`/`.tsv`/`.xlsx`) -> **Dirty Table Cleaning + Offline BI Dashboard**
- `inbox/docs/` (or other `.md`/`.docx`) -> **GB-Standard Thesis / Engineering `.docx` Formatting**

### Option B: Pure Python Local Run (Windows / macOS / Linux)

```bash
pip install -r requirements.txt
python -m localvault.nas_app --host 127.0.0.1 --port 8410 --data-root ./nas_data
```

### Verify Locally with Zero-Mock E2E Tests

```bash
pip install pytest
pytest -v tests/test_localvault_standalone.py
```

---

## Verified Benchmarks

- **Contract Risk Audit (38 rules, pure-stdlib OOXML `.docx`)**: `11.14–12.75 ms`, `0` trap vs `100` fair (`0` false positives)
- **Resume ATS + 3 A4 Print Templates**: `18.53 ms`, `>=85` strong vs `<45` weak
- **GB Academic/Engineering `.docx` Formatting**: `57.23 ms`, quality score `46 -> 96`
- **5,000-Invoice Batch Dedup & VAT Audit Engine (pure stdlib)**: **`52.93 ms`** compute / **`70.80 ms`** total (`94,464 rows/s`, `< 150 ms` target, `max_err_cny == 0.0`)
- **10,000-Row Batch Reimbursement & Invoice Audit (pure stdlib)**: **`79.26 ms`** (`126k rows/s`)
- **10,000-Line Reversible PII Redaction + Lossless Restore (pure stdlib)**: **`46.36 ms`** (`< 250 ms` target)
- **5,000-Employee Batch Annual Bonus Tax Optimizer (pure stdlib)**: **`55.2 ms`** banded / **`133.0 ms`** all-unique (`< 200 ms` target)
- **5,000-Row Freelance Quote & Labor Tax Settlement Engine (pure stdlib)**: **`62.10 ms`** compute / **`92.02 ms`** total on 5,000 unique rows (`< 150 ms` target, `max_err_cny == 0.0`)
- **100,050-Row Dirty Spreadsheet + BI HTML**: `922.0 ms` (`108,514 rows/s`)
- **Zero-Cloud-Egress Forensic Proof**: **`10/10` engines**, `0` network imports across `7,748` LOC, `0` outbound sockets (`docs/ZERO_EGRESS_AUDIT.json`)
- **Peak Process RSS**: **`< 150 MB`** (`mem_limit: 256m` Docker cap, `0` GPU required, `0` cloud uploads)

---

## Enterprise Offline Packs & Commercial Support (国内直连提示)

<p align="center">
  <img src="docs/assets/03_afdian_enterprise_499_999.png" alt="Team and Enterprise Offline Packs" width="88%" />
</p>

- **Free Browser 12-Tool Hub (Zero Upload)**: [https://caliperdev.site/cn-tools/index.html](https://caliperdev.site/cn-tools/index.html)
- **Commercial Source Packs, VIP Annual & Enterprise Private Editions (`¥19.9` – `¥999`)**: [https://afdian.com/a/caliperdev](https://afdian.com/a/caliperdev)
- **国内访问直连提示（Domestic Direct Routing）**：访问爱发电（`afdian.com`）、绿联云（`ugreen.com`）、闲鱼/小红书/知乎及企业内网推送（飞书/钉钉/企微）时，请务必使用**国内直连网络（关闭或绕过海外代理 / `DIRECT`）**，避免触发风控或 TLS 异常。

---

## License

Released under the [MIT License](LICENSE). See [SUBMISSION_CN_EN.md](SUBMISSION_CN_EN.md), [ARCHITECTURE.md](ARCHITECTURE.md), and [docs/JUDGE_PITCH_DECK.html](docs/JUDGE_PITCH_DECK.html) for full UGREEN AI NAS Hackathon documentation.

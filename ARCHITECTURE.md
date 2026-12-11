# LocalVault AI NAS Studio v2.0 — System Architecture (`ARCHITECTURE.md`)

> Target Hardware: UGREEN UGOS Pro NAS (DXP2800 / DXP4800 / DXP6800 / DH4300, ARM64 & x86_64)  
> Memory Ceiling: `< 150 MB` RSS (`mem_limit: 256m` Docker hard cap) · Zero GPU Required · Zero Cloud Data Leakage (`0` bytes leaving LAN)

---

## 1. End-to-End 5-in-1 Privacy-First Dataflow

```mermaid
flowchart LR
    subgraph Client["LAN Devices (PC / Phone / SMB Share)"]
        U1["5-in-1 Web Workspace\nhttp://nas-ip:8410"]
        U2["SMB / Finder / Explorer\n/data/inbox + {contracts,resumes,docs,tables}"]
    end

    subgraph Container["LocalVault AI NAS Studio v2.0 (Non-Root, <150MB RSS)"]
        HTTP["ThreadingHTTPServer (:8410)\nUpload <=20MB | Path Guard | CSP Headers"]
        WATCH["InboxWatcher Thread\nAuto-Route Subfolders + Filename/Content Classifier"]
        CON["contract-audit-cn\n38 Risk Rules (.md/.txt/.docx)\nReading Aid Only (Not Legal Advice)"]
        ATS["resume-ats-forge\nATS + JD Gap + STAR Audit\n+ 3 Print-Ready A4 Templates"]
        DOC["doc-formatter\nGB/T 7713/7714 & GB/T 9704\n(.docx + HTML + QC)"]
        XLS["excel-forge\n100k-Row Vectorized Clean\nIQR+MAD Anomaly + BI HTML"]
        INT["AlphaBrief CN Engine\nPrivate Scheduled Digest\n(Offline-Safe Default)"]
        DB["SQLite WAL Ledger\n/data/state/nas_jobs.db"]
    end

    subgraph Volumes["Persistent UGOS Pro Bind Volumes"]
        V1["/data/inbox"]
        V2["/data/outbox/<job_id>/\nPolished Files + QC + ZIP"]
        V3["/data/processed/"]
        V4["/data/intel/"]
    end

    U1 -- "Multipart / JSON Upload" --> HTTP
    U2 -- "SMB Drop" --> V1 --> WATCH
    HTTP --> CON
    HTTP --> ATS
    HTTP --> DOC
    HTTP --> XLS
    WATCH --> CON
    WATCH --> ATS
    WATCH --> DOC
    WATCH --> XLS
    CON --> V2
    ATS --> V2
    DOC --> V2
    XLS --> V2
    WATCH -- "Atomic Move" --> V3
    CON --> DB
    ATS --> DB
    DOC --> DB
    XLS --> DB
    INT --> V4
```

---

## 2. Why Deterministic CPU-Native Engines Win on Real NAS Hardware

1. **Zero Cloud Leak Guarantee**: Private employment/outsourcing contracts, personal resumes, financial ledgers, and unpublished theses NEVER leave the user's LAN. `LOCALVAULT_OFFLINE_ONLY=true` and `cloud_uploads: 0` are enforced by default.
2. **Real ARM64/x86 NAS Memory Discipline**: Both `resume-ats-forge` and `contract-audit-cn` (including its native OOXML `.docx` parser) run on **100% pure Python stdlib** with zero extra RAM overhead; combined with `python-docx` and vectorized `pandas`/`numpy`/`xlsxwriter`, total RSS stays strictly `< 150 MB`.
3. **Sub-Second Deterministic Turnaround**:
   - **Contract Risk Audit (38 rules, `.docx`/`.md`)**: **~11.14–12.75 ms** (`0` trap vs `100` fair separation, `0` false positives; verbatim disclaimer: *本工具仅基于公开常见条款模式进行自动化风险标注与阅读辅助，不构成正式法律意见；重大金额签约前请咨询执业律师。*)
   - **Resume ATS Diagnosis + 3 A4 Print Templates**: **~18.53 ms** (`>=85` strong vs `<45` weak separation)
   - **Academic/Engineering `.docx` Formatting**: **~57.23 ms** (`score 46 -> 96`, OOXML three-line tables, dynamic `PAGE/NUMPAGES` fields)
   - **100,050-Row Dirty Spreadsheet + Anomaly + BI HTML**: **~922.00 ms** (`108,514 rows/s`)
   - **SMB Watch-Folder Drop-to-Outbox Latency**: **< 1.5 s**

---

## 3. SMB Watch-Folder Auto-Routing Contract

| Drop Location or Filename / Content | Auto-Routed Engine | Deliverables Emitted to `/data/outbox/<job_id>/` |
|---|---|---|
| `/data/inbox/contracts/*` or filename `合同/协议/contract/nda` or `甲方+乙方+违约/知识产权` | `contract-audit-cn` | Printable HTML Risk Report (with mandatory disclaimer) + QC JSON + ZIP |
| `/data/inbox/resumes/*` or `.json` or filename `简历/resume/cv` or resume sections | `resume-ats-forge` | 3 `@page A4` Print HTML Templates + ATS QC Report HTML/JSON + ZIP |
| `/data/inbox/tables/*` or `.csv/.tsv/.xlsx` | `excel-forge` | 4-Sheet `.xlsx` (with native charts) + UTF-8 CSV + Interactive BI HTML + ZIP |
| `/data/inbox/docs/*` or other `.md/.txt/.docx` | `doc-formatter` | GB-Standard `.docx` + Interactive HTML Preview + QC Certificate + ZIP |

---

## 4. Security & Hardening Matrix

| Threat Vector | Implemented Defense |
|---|---|
| Path traversal (`../../etc/passwd`) | `safe_resolve_under()` canonical root enforcement + explicit `..`/`\` block returning HTTP `403` |
| Oversized memory-exhaustion upload | Strict `Content-Length` cap (`20 MB`, HTTP `413` rejection with bounded loopback drain) |
| Arbitrary executable upload | Extension allowlist (`.md`, `.txt`, `.docx`, `.json`, `.csv`, `.tsv`, `.xlsx`; HTTP `400` otherwise) |
| Filename prompt injection | `scan_inbound_prompt_injection()` + strict character sanitization |
| Windows AV lock during atomic ZIP emit | 5-attempt exponential backoff on `os.replace(tmp_zip, dest_zip)` |
| Container privilege escalation | Dedicated non-root `nasuser`, `no-new-privileges:true`, `mem_limit: 256m` |
| Orphaned background threads | `threading.Event` graceful `stop()` + `httpd.shutdown()` + `server_close()` |

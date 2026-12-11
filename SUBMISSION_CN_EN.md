# LocalVault AI NAS Studio v2.0 — 绿联 AI NAS 创新应用大赛参赛方案 (UGREEN AI NAS Hackathon Submission)

> **赛事目标**：UGREEN AI NAS Hackathon（总奖金池 `$46,000` USD · 截止 `2026-12-16` · 中国开发者友好）  
> **作品名称**：**LocalVault AI NAS Studio v2.0（绿联 NAS 5 合 1 零云端泄露本地隐私智能工坊）**  
> **核心定位**：**0 字节离开局域网** · 无需独立显卡 · `< 150 MB` 内存占用 · ARM64/x86 绿联 UGOS Pro 一键 Docker 私有化部署

---

## 一、中文参赛摘要（Pitch & 不可替代的隐私痛点）

### 1. 为什么每一个绿联 NAS 主人都需要 LocalVault v2.0？
没有人应该把**私人劳动/外包/租房合同、求职简历、公司财务流水表或未发表的学位论文**上传给第三方公有云大模型或在线 SaaS 网站！
- **合同与简历高度涉密**：薪资 Offer、竞业条款、商业外包报价、个人履历一旦上传公有云，即刻丧失控制权；
- **财务与科研数据不可出内网**：销售流水、报销明细、未公开论文手稿必须留在自己的绿联私有云；
- **轻量化跑满主流 NAS 硬件**：绝大多数“AI NAS 应用”动辄吃掉 8–16 GB 内存或强依赖 GPU，导致 DXP2800 / DXP4800 / DH4300 等主流机型根本跑不动。

### 2. LocalVault AI NAS Studio v2.0 的 5 合 1 突破
我们将 **5 套纯 CPU 确定性本地引擎** 打包进同一个轻量级 UGOS Pro 容器（峰值内存 `< 150 MB`，`LOCALVAULT_OFFLINE_ONLY=true` 默认空气隔离，`cloud_uploads: 0`）：
1. **合同常见风险条款离线体检引擎 (`contract-audit-cn`)**：内置纯标准库 OOXML `.docx` 解析器与 **38 条高危中文合同风险规则**（覆盖付款验收、背景 IP 吞并、个人无限连带、单方解约、竞业零补偿、霸王管辖 6 大类），实测 **`11.14 ms`** 出稿（陷阱样本 `0 分` vs 均衡样本 `100 分`），逐条标出原文片段与平衡改写参考。
   > *合规声明：本工具仅基于公开常见条款模式进行自动化风险标注与阅读辅助，不构成正式法律意见；重大金额签约前请咨询执业律师。*
2. **求职简历 ATS 诊断与 3 套打印级 A4 排版 (`resume-ats-forge`)**：离线对比个人简历与目标岗位 JD，实测 **`18.53 ms`** 输出 ATS 评分（强简历 `>=85` vs 弱简历 `<45`）、缺失高权重技能词、STAR 量化审计与 3 套 `@page { size: A4 }` 打印级模板（工程工业风 / 学术极简风 / 金融商务风）。
3. **国标论文与工程报告一键排版引擎 (`doc-formatter`)**：支持 `.md` / `.txt` / `.docx` 按高校国标（GB/T 7713/7714）或工程报告（GB/T 9704）自动修复中英文标点、标题顺排、三线表与页码域（实测 **`57.23 ms`**，规范分 `46 → 96`）。
4. **10 万行脏数据清洗 + 离线老板级 BI 看板 (`excel-forge`)**：自动识别 UTF-8 / GB18030 / `.xlsx`，实测 **100,050 行仅需 `922.0 ms`（`108,514 行/秒`）** 完成去重、IQR+MAD 异常审计与 4 表联动 `.xlsx` + 零外链交互 HTML 看板。
5. **SMB 共享目录自动路由守护 (`InboxWatcher`) + 私域情报 (`AlphaBrief CN`)**：拖入 `/data/inbox`（或专用子目录 `/data/inbox/{contracts,resumes,docs,tables}`）后 `<1s` 自动识别文件类型、完成加工并落盘 `/data/outbox`，原始文件原子归档至 `/data/processed`。

---

## 二、English Executive Summary (For International Judges)

**Nobody should upload private employment contracts, resumes, financial spreadsheets, or unpublished theses to third-party cloud LLMs — LocalVault AI NAS Studio v2.0 runs all 4 deterministic privacy engines + private vertical intelligence locally on UGREEN UGOS Pro in `< 1s` with `0` bytes leaving your LAN!**

- **Why It Wins on Real UGREEN Hardware (ARM64 & x86_64)**:
  - **Strict `< 150 MB` RSS (`mem_limit: 256m`) & Zero GPU Needed**: Runs effortlessly on entry and flagship UGREEN DXP/DH NAS devices where 8–16 GB LLM containers OOM.
  - **True Air-Gap Privacy by Default**: `LOCALVAULT_OFFLINE_ONLY=true`, `cloud_uploads: 0`, zero third-party CDNs, non-root `nasuser`, strict `20 MB` upload cap, extension allowlist, and path-traversal guards.
  - **SMB Watch-Folder Auto-Routing**: Drop `.docx` contracts, `.md`/`.json` resumes, `.csv`/`.xlsx` ledgers, or `.docx` manuscripts into `/data/inbox` (or `/data/inbox/{contracts,resumes,docs,tables}`) from Windows Explorer / macOS Finder and collect audited deliverables + QC certificates from `/data/outbox` in `< 1s`.
- **Measured Real-World Performance (CPU-Only, Zero GPU)**:
  - **Contract Risk Audit (38 rules, `.docx`/`.md`)**: **11.14–12.75 ms** (`0` trap vs `100` fair separation, `0` false positives; strict non-legal-advice disclaimer enforced)
  - **Resume ATS Diagnosis + 3 A4 Print Templates**: **18.53 ms** (`96` strong vs `<45` weak separation)
  - **GB Academic/Engineering `.docx` Repair**: **57.23 ms** (quality score `46 -> 96`)
  - **100,050-Row Dirty Spreadsheet + IQR/MAD Anomaly + BI HTML**: **922.00 ms** (**108,514 rows/s**)
  - **Container / Process Peak RSS**: **< 150 MB** (`0` cloud uploads, `0` external CDN dependencies)

---

## 三、绿联 UGOS Pro 3 步一键部署指南 (3-Step UGOS Pro Deploy)

1. 在绿联 UGOS Pro 打开 **Docker → 项目 → 新建项目**，导入 `hackathon-ugreen-nas/docker-compose.yml`；
2. 挂载共享文件夹 `./nas_data/inbox`（含自动创建的 `contracts/`、`resumes/`、`docs/`、`tables/` 投递子目录）与 `./nas_data/outbox`，点击 **构建并启动**；
3. 浏览器打开 `http://<你的绿联NAS内网IP>:8410` 即可使用 5 合 1 拖拽工作台，或通过 SMB 直接向 `inbox` 拖入合同/简历/表格/论文体验 1 秒全自动本地处理！

---

## 四、3 分钟评审演示脚本 (3-Minute Judge Demo Script)

1. **0:00–0:40（空气隔离与轻量内存验证）**：展示 `GET /health` 中 `version: 2.0.0`、`cloud_uploads: 0`、`privacy_mode: AIRGAPPED_OFFLINE_ONLY`、5 大引擎列表与实测 `<150 MB` 内存占用。
2. **0:40–1:25（高敏合同 `.docx` 零上传扫雷）**：在 Web 工作台切换至「合同风险离线体检」页签（展示顶部非法律意见合规横幅），拖入一份含背靠背付款/无限连带/竞业零补偿的 `.docx` 合同，`12ms` 内现场标出 `CRITICAL` 高危原文与平衡改写参考。
3. **1:25–2:15（SMB 监听目录自动路由简历 + 脏表）**：直接往 `/data/inbox` 拖入一份简历 `candidate_resume.md` 与一份脏表格 `messy_sales_orders.csv`，展示后台 `InboxWatcher` 1 秒内自动识别分流，在 `/data/outbox` 生成 3 套打印级 A4 简历与离线老板看板。
4. **2:15–3:00（论文排版 + 完整自动化测试全绿）**：展示 `57ms` 论文 `46 → 96` 排版对比与 100% 通过的端到端自动化测试集，证明工程可复现与商业私有化落地价值。

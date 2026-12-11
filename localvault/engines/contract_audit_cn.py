"""Engine 1E: contract-audit-cn — 商业/外包/劳动/租房合同常见风险条款本地离线体检器.

Pure Python stdlib deterministic engine (<50ms typical, zero cloud upload, zero external deps):
- Accepts `.md` / `.txt` / `.docx` (pure-stdlib OOXML `word/document.xml` reader!)
- Evaluates 38 high-precision Chinese contract risk rules across 6 canonical categories:
  1. 付款与验收陷阱 (payment_acceptance)
  2. 知识产权越界 (ip_ownership)
  3. 违约与无限连带责任 (liability_penalty)
  4. 单方解约与自动续费 (termination_renewal)
  5. 劳动/竞业补偿缺失 (labor_noncompete)
  6. 保密与管辖/税票条款 (confidentiality_jurisdiction)
- Computes 0–100 Clause Safety Score (fair balanced contract >=85 vs trap contract <=45)
- Extracts exact matched clause snippets, severity (`CRITICAL`/`HIGH`/`MEDIUM`), risk rationale,
  and balanced redline revision suggestions
- Outputs printable paper-industrial HTML Audit Report (with 1-click Copy Revision buttons,
  inline SVG favicon, zero CDN deps) + JSON QC Certificate with SHA-256 checksums.

MANDATORY COMPLIANCE DISCLAIMER:
本工具仅基于公开常见条款模式进行自动化风险标注与阅读辅助，不构成正式法律意见；重大金额签约前请咨询执业律师。
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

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


MANDATORY_DISCLAIMER_ZH = (
    "本工具仅基于公开常见条款模式进行自动化风险标注与阅读辅助，不构成正式法律意见；重大金额签约前请咨询执业律师。"
)

CATEGORY_META: Dict[str, Dict[str, str]] = {
    "payment_acceptance": {"label": "付款与验收陷阱", "color": "#C2410C"},
    "ip_ownership": {"label": "知识产权越界", "color": "#4338CA"},
    "liability_penalty": {"label": "违约与无限连带责任", "color": "#B91C1C"},
    "termination_renewal": {"label": "单方解约与自动续费", "color": "#B45309"},
    "labor_noncompete": {"label": "劳动/竞业补偿缺失", "color": "#0F766E"},
    "confidentiality_jurisdiction": {"label": "保密与管辖/税票条款", "color": "#10263E"},
}

SEVERITY_PENALTY: Dict[str, int] = {
    "CRITICAL": 16,
    "HIGH": 10,
    "MEDIUM": 6,
}

SEVERITY_LABELS_ZH: Dict[str, str] = {
    "CRITICAL": "严重高危",
    "HIGH": "高风险",
    "MEDIUM": "中风险提示",
}


@dataclass(frozen=True)
class ContractRiskRule:
    rule_id: str
    category: str
    severity: str  # CRITICAL | HIGH | MEDIUM
    title: str
    pattern: str
    risk_why: str
    revision_suggestion: str
    negative_guard: str = ""


# 38 high-precision Chinese contract risk rules across 6 canonical categories
RISK_RULES: Tuple[ContractRiskRule, ...] = (
    # --- 1. payment_acceptance (7 rules) ---
    ContractRiskRule(
        rule_id="PAY-01",
        category="payment_acceptance",
        severity="CRITICAL",
        title="背靠背付款 / 绑定第三方回款前提",
        pattern=r"(?:待|在收到|以收到|直至|须待).{0,18}(?:最终客户|业主|终端客户|上游|第三方).{0,14}(?:付款|回款|结算|拨款).{0,10}(?:后|再|方)",
        risk_why="将甲方的下游回款信用风险单方面转嫁给乙方，实务中极易导致无限期拖延结算。",
        revision_suggestion="建议改为：「甲方应按本合同里程碑独立履行付款义务，不得以第三方或最终客户未付款作为迟延或拒绝付款的抗辩事由。」",
        negative_guard=r"不得以.*第三方.*未付款",
    ),
    ContractRiskRule(
        rule_id="PAY-02",
        category="payment_acceptance",
        severity="CRITICAL",
        title="主观无限验收 / 无上限免费返工",
        pattern=r"(?:直至|直到).{0,8}甲方.{0,8}(?:完全满意|满意为止|书面认可为止)|无条件免费.{0,8}(?:修改|返工|重做).{0,10}(?:直至|不限次数)|不限次数.{0,8}(?:免费修改|修改)",
        risk_why="验收标准缺乏客观量化边界，甲方可无限次要求免费返工从而变相卡死尾款。",
        revision_suggestion="建议改为：「验收以双方确认的《需求与验收清单》为唯一客观依据；免费修改限 2 轮且单轮范围不超出原需求文档。」",
    ),
    ContractRiskRule(
        rule_id="PAY-03",
        category="payment_acceptance",
        severity="HIGH",
        title="验收逾期默认不通过（缺默示验收机制）",
        pattern=r"(?:未出具|未签署|未收到).{0,10}书面验收.{0,12}(?:均视为未通过|不得视为验收合格|视为不合格)|逾期未验收.{0,10}不视为.{0,6}(?:通过|合格)",
        risk_why="若甲方故意拖延签署书面验收单，项目将永远停留在“未验收”状态，无法触发付款节点。",
        revision_suggestion="建议改为：「乙方提交交付物后 5 个工作日内，甲方未提出具体书面异议或已实际投入使用的，视为验收合格。」",
    ),
    ContractRiskRule(
        rule_id="PAY-04",
        category="payment_acceptance",
        severity="HIGH",
        title="超长账期（≥90天）或高比例尾款扣留（≥30%）",
        pattern=r"(?:验收|开票|结算).{0,10}(?:90|120|150|180|360)\s*(?:日|天|个工作日).{0,6}(?:内)?付款|(?:预留|扣留|暂扣).{0,8}(?:30%|35%|40%|50%).{0,10}(?:质保金|尾款|保证金)",
        risk_why="超长账期与过高质保金严重占用现金流，且尾款周期越长违约坏账风险越陡增。",
        revision_suggestion="建议改为：「验收合格后 10 个工作日内支付当期款项；如有质保金，比例不超过合同总额 5%–10%，质保期满自动释放。」",
    ),
    ContractRiskRule(
        rule_id="PAY-05",
        category="payment_acceptance",
        severity="HIGH",
        title="零预付款 / 全额交付源码后统一后付",
        pattern=r"(?:无预付款|零预付|零首付|不支付预付款)|(?:全部工作完成|交付全部源码|全部上线验收合格)后.{0,10}(?:一次性支付|统一支付全部)",
        risk_why="缺乏启动定金使乙方先期承担全部人力成本，一旦项目中途叫停将颗粒无收。",
        revision_suggestion="建议改为：「采用 40% 启动预付款 + 30% 中期里程碑 + 30% 验收尾款的分期节点，首付款到账后启动开发。」",
    ),
    ContractRiskRule(
        rule_id="PAY-06",
        category="payment_acceptance",
        severity="MEDIUM",
        title="单方无限制需求变更且合同总价不变",
        pattern=r"甲方有权.{0,10}(?:随时|单方)(?:调整|增加|变更).{0,12}(?:需求|功能|工作量).{0,14}(?:总价不变|不另行增加费用|乙方不得要求加价|免费完成)",
        risk_why="需求蔓延（Scope Creep）无费用和工期重估机制，极易造成项目严重亏损。",
        revision_suggestion="建议改为：「超出原需求清单的新增或重大变更需双方书面签署《变更确认单》，同步调整工期与对应费用。」",
    ),
    ContractRiskRule(
        rule_id="PAY-07",
        category="payment_acceptance",
        severity="MEDIUM",
        title="先开全额发票后付款且付款时间不确定",
        pattern=r"先开具.{0,8}(?:全额|全部).{0,8}发票.{0,20}(?:付款时间另行|视资金情况|待财务审批后再|具体付款日期另议)",
        risk_why="提前开具全额发票即产生纳税义务，且发票可能被用作“已结算”的错误举证。",
        revision_suggestion="建议改为：「按实际收款节点等额开票，或约定开票后明确 5 个工作日内付款，且发票本身不作为已收款凭证。」",
    ),
    # --- 2. ip_ownership (6 rules) ---
    ContractRiskRule(
        rule_id="IP-01",
        category="ip_ownership",
        severity="CRITICAL",
        title="吞并乙方背景知识产权与原有通用组件",
        pattern=r"(?:包括但不限于|涵盖|连同).{0,16}(?:乙方原有|既有|历史|通用组件|底层框架|工具库|背景知识产权).{0,18}(?:全部|均|一并)?归甲方所有",
        risk_why="若将乙方长期积累的通用脚手架与历史代码一并买断，乙方未来承接同类项目将构成侵权。",
        revision_suggestion="建议改为：「乙方在签约前已拥有的背景知识产权及通用工具库仍归乙方所有；甲方获得其在交付物中的永久非独占使用许可。」",
        negative_guard=r"仍归乙方所有|归乙方单独所有",
    ),
    ContractRiskRule(
        rule_id="IP-02",
        category="ip_ownership",
        severity="CRITICAL",
        title="未付清全款即自动转移全部知识产权",
        pattern=r"(?:自创作完成|自开发完成|自提交之日|自本合同签订).{0,14}(?:所有|全部)知识产权.{0,10}(?:自动|即刻|无条件)?归甲方.{0,14}(?:无论费用是否结清|不论是否付款)?",
        risk_why="若在未收到全款前产权已转移，甲方拖欠尾款时乙方丧失知识产权留置与谈判筹码。",
        revision_suggestion="建议改为：「本项目定制交付物的知识产权，自甲方向乙方足额支付本合同项下全部款项之日起正式转移至甲方。」",
        negative_guard=r"足额支付.*后.*转移|付清全款.*转移",
    ),
    ContractRiskRule(
        rule_id="IP-03",
        category="ip_ownership",
        severity="HIGH",
        title="完全剥夺署名权与作品集脱敏展示权",
        pattern=r"(?:永久放弃|不得主张).{0,8}署名权.{0,16}(?:且不得|禁止).{0,12}(?:作品集|案例|简历|个人主页)",
        risk_why="过度限制脱敏案例展示会影响自由职业者/工作室后续获客，且人身署名权依法不可完全转让。",
        revision_suggestion="建议改为：「乙方承诺严守甲方商业秘密，但有权在不泄露机密与源码的前提下，于个人作品集/简历中对项目成果作脱敏展示。」",
    ),
    ContractRiskRule(
        rule_id="IP-04",
        category="ip_ownership",
        severity="HIGH",
        title="第三方开源组件无上限侵权连带担保",
        pattern=r"(?:对包含|就).{0,10}(?:第三方|开源代码|开源组件).{0,16}承担.{0,8}(?:全部|无上限|无限).{0,8}(?:侵权)?赔偿责任",
        risk_why="主流软件均依赖社区开源生态，要求乙方对上游开源许可或未知专利承担无限兜底责任风险极高。",
        revision_suggestion="建议改为：「乙方应列明所用主流 MIT/Apache 开源清单并保证自研部分无故意侵权；第三方组件按其上游开源协议原样提供，且总体责任受合同上限约束。」",
    ),
    ContractRiskRule(
        rule_id="IP-05",
        category="ip_ownership",
        severity="HIGH",
        title="业余时间与离职后个人作品归属过度扩张",
        pattern=r"(?:业余时间|非工作时间|离职后\s*[一二12]\s*年内).{0,16}(?:独立完成|个人开发|创作).{0,14}(?:全部|一切)?(?:成果|代码|作品|知识产权).{0,8}归(?:公司|甲方)所有",
        risk_why="将员工下班后与公司业务无关且未使用公司资源的个人开源项目全部收归公司，严重侵害个人创作权益。",
        revision_suggestion="建议改为：「仅限于执行本职工作或主要利用公司物质技术条件完成的职务作品归公司所有；员工在非工作时间独立完成且不冲突的个人项目归个人所有。」",
        negative_guard=r"个人项目归(?:个人|员工)所有",
    ),
    ContractRiskRule(
        rule_id="IP-06",
        category="ip_ownership",
        severity="MEDIUM",
        title="全球永久排他授权且可任意转授（零额外分成）",
        pattern=r"(?:全球|全世界).{0,6}永久.{0,6}不可撤销.{0,8}(?:排他|独家).{0,10}(?:许可|授权).{0,14}(?:转授权|再许可).{0,14}(?:无需另行支付|不再支付)",
        risk_why="若授权范围与二次转售商业价值远超单次报价，等于以一次性低价买断永久排他权。",
        revision_suggestion="建议改为：「明确限定授权使用主体（仅甲方自身项目）、地域与用途；如需商业转售或子授权，另行协商授权费。」",
    ),
    # --- 3. liability_penalty (7 rules) ---
    ContractRiskRule(
        rule_id="LIAB-01",
        category="liability_penalty",
        severity="CRITICAL",
        title="无赔偿上限且涵盖一切间接/预期利润损失",
        pattern=r"赔偿.{0,8}(?:一切|全部).{0,10}(?:直接及间接损失|间接损失|预期利润|可得利益|商誉损失).{0,16}(?:不设上限|无上限|不受合同金额限制)?|(?:赔偿责任|违约责任).{0,8}(?:不设上限|上不封顶)",
        risk_why="一笔几万元的小合同若承担无限间接/商业利润损失赔偿，一次 Bug 即可拖垮整个工作室。",
        revision_suggestion="建议改为：「除故意侵权或严重违反保密义务外，任何一方累计赔偿责任总额不超过本合同已实际支付的费用总额，且互不承担间接或预期利润损失。」",
        negative_guard=r"不超过本合同.*总额|互不承担间接",
    ),
    ContractRiskRule(
        rule_id="LIAB-02",
        category="liability_penalty",
        severity="CRITICAL",
        title="自然人/创始人/法定代表人无限连带保证责任",
        pattern=r"(?:法定代表人|实际控制人|创始人|负责人|经办人|股东).{0,20}(?:个人)?承担.{0,8}(?:个人)?无限连带(?:保证)?责任|个人无限连带(?:保证)?责任",
        risk_why="击穿有限责任公司有限责任保护伞，将企业商业履约风险直接绑定至个人及家庭资产。",
        revision_suggestion="建议删除自然人无限连带担保条款，明确「本合同项下责任仅由签约法人主体以其自身资产为限独立承担」。",
    ),
    ContractRiskRule(
        rule_id="LIAB-03",
        category="liability_penalty",
        severity="CRITICAL",
        title="单边超高违约金（≥30% 或双倍/三倍返还）",
        pattern=r"违约金.{0,12}(?:30%|40%|50%|80%|100%|200%|300%|合同总额的?\s*[一二三两123]\s*倍)|(?:30%|40%|50%|80%|100%|200%|300%|合同总额的?\s*[一二三两123]\s*倍).{0,8}的?违约金|(?:双倍|三倍|全额)返还.{0,8}(?:全部)?已付款",
        risk_why="远超正常商业比例（通常 10%–20%）的惩罚性违约金与双倍返还条款显失公平。",
        revision_suggestion="建议改为：「违约方应承担守约方实际直接损失，单方违约金总额封顶不超过合同总额的 15%–20%，且双方对等适用。」",
    ),
    ContractRiskRule(
        rule_id="LIAB-04",
        category="liability_penalty",
        severity="HIGH",
        title="高额按日逾期违约金（≥千分之五/日且无封顶）",
        pattern=r"每逾期一日.{0,14}(?:1%|2%|5%|千分之五|万分之五十|0\.5%).{0,14}(?:支付违约金|计收滞纳金)(?:.{0,10}上不封顶)?",
        risk_why="按日 0.5%–2% 相当于年化 180%–730%，且无上限时短期延误即可滚雪球超过本金。",
        revision_suggestion="建议改为：「每逾期一日按未履行部分金额的万分之三（0.03%）计收违约金，累计上限不超过对应里程碑金额的 10%。」",
    ),
    ContractRiskRule(
        rule_id="LIAB-05",
        category="liability_penalty",
        severity="HIGH",
        title="甲方违约免责或权利义务严重不对等",
        pattern=r"甲方(?:逾期付款|延迟验收|违约).{0,10}(?:不承担|免除).{0,8}(?:任何)?(?:违约)?责任|无论任何原因.{0,10}甲方(?:最高)?责任(?:不超过\s*0|为零|予以免除)",
        risk_why="只罚乙方违约而免除甲方逾期付款或违约责任，合同缺乏对等约束力。",
        revision_suggestion="建议改为：「双方违约条款对等适用：甲方逾期付款超 5 个工作日的，同样按日万分之三支付逾期违约金，乙方并有权顺延工期。」",
    ),
    ContractRiskRule(
        rule_id="LIAB-06",
        category="liability_penalty",
        severity="MEDIUM",
        title="押金/保证金任意没收或概不退还",
        pattern=r"(?:押金|履约保证金).{0,10}(?:概不退还|一概不退)|甲方有权单方(?:认定违约并)?(?:全额)?(?:没收|扣除).{0,10}(?:押金|保证金)",
        risk_why="单方认定即没收全部押金缺乏客观核验程序，在租房与外包中是最高发纠纷点。",
        revision_suggestion="建议改为：「合同正常届满且无未结费用后 5 个工作日内原路无息退还押金；如需扣减仅限有书面凭据的实际直接损失。」",
    ),
    ContractRiskRule(
        rule_id="LIAB-07",
        category="liability_penalty",
        severity="MEDIUM",
        title="无论胜败均由乙方单方承担维权律师费",
        pattern=r"因(?:争议|纠纷|履行本合同)产生的一切.{0,12}(?:律师费|诉讼费|仲裁费|公证费|差旅费).{0,12}(?:均|全部)?由乙方(?:无条件)?承担",
        risk_why="应由败诉/违约方承担合理维权费用，不应写死无论谁违约均由乙方兜底。",
        revision_suggestion="建议改为：「因一方违约导致诉讼或仲裁的，守约方为实现债权支出的合理律师费、诉讼费由违约方承担。」",
    ),
    # --- 4. termination_renewal (6 rules) ---
    ContractRiskRule(
        rule_id="TERM-01",
        category="termination_renewal",
        severity="CRITICAL",
        title="甲方随时无故单方解约且零工作量补偿",
        pattern=r"甲方(?:有权|可|可以).{0,10}(?:随时|任意|单方随时|无理由|无需说明理由).{0,8}(?:单方)?(?:解除|终止|解约)(?:本合同|协议)?[，,、]?(?:且)?.{0,18}(?:无需支付|无须支付|无需赔偿|无须赔偿|不承担任何|免予赔偿|且不支付已完成)",
        risk_why="项目做到 80% 时甲方可一句“业务调整”随时解约且一分钱不付，乙方沉没成本无处追偿。",
        revision_suggestion="建议改为：「甲方因自身原因提前终止的，须提前 10 日书面通知，并按乙方已完成工作量据实结算费用（且已付预付款不退）。」",
    ),
    ContractRiskRule(
        rule_id="TERM-02",
        category="termination_renewal",
        severity="HIGH",
        title="静默自动续费且解约提前通知期苛刻（≥60天）",
        pattern=r"(?:到期前未提前\s*(?:60|90)\s*[日天]|未提前两|三个月).{0,14}(?:自动续期|自动续费|自动顺延).{0,14}(?:不可中途退费|不得提前解除)?",
        risk_why="超长提前通知窗口叠加静默自动续约，极易在未察觉时被锁定又一整年刚性支出。",
        revision_suggestion="建议改为：「合同到期前 15 日内需经双方书面确认方可续签；如启用自动续期，续期后任意一方提前 15 日通知即可无违约金终止。」",
    ),
    ContractRiskRule(
        rule_id="TERM-03",
        category="termination_renewal",
        severity="HIGH",
        title="单方最终解释权或随时单方修订条款",
        pattern=r"(?:保留|享有).{0,8}最终解释权|甲方有权单方(?:修改|变更|调整).{0,10}(?:本协议|规则|计费标准).{0,12}(?:自发布|通知)即生效",
        risk_why="允许一方在签约后单方改写规则或解释权，破坏合同确定性，依据民法典格式条款规则亦存在显著失衡。",
        revision_suggestion="建议改为：「本合同的任何修改或补充均须经双方协商一致并签署书面补充协议后方可生效。」",
    ),
    ContractRiskRule(
        rule_id="TERM-04",
        category="termination_renewal",
        severity="HIGH",
        title="禁止乙方在甲方欠款时中止服务或停工",
        pattern=r"(?:即便|即使|无论)甲方.{0,10}(?:逾期付款|欠款|未按期付款).{0,14}乙方(?:亦)?不得.{0,10}(?:中止|暂停|停止|解除)",
        risk_why="剥夺《民法典》赋予乙方的先履行抗辩权与不安抗辩权，迫使乙方在已被欠款情况下继续扩大损失。",
        revision_suggestion="建议改为：「甲方逾期付款超过 10 个工作日且经书面催告仍未支付的，乙方有权暂停后续交付并相应顺延工期，不构成违约。」",
    ),
    ContractRiskRule(
        rule_id="TERM-05",
        category="termination_renewal",
        severity="MEDIUM",
        title="提前退租/退订无条件没收全部预付费用并另赔",
        pattern=r"提前(?:退租|退订|解约).{0,14}(?:已付租金|剩余服务费|押金).{0,10}(?:全部不予退还|概不退还).{0,12}(?:并另赔|另行赔偿)",
        risk_why="既全额没收剩余未消费期费用与押金，又额外叠加高额违约金，存在双重惩罚风险。",
        revision_suggestion="建议改为：「提前解约需提前 30 日通知，按实际使用天数结算费用，违约金最高不超过 1 个月租金/服务费，剩余预付款及无损押金如数退还。」",
    ),
    ContractRiskRule(
        rule_id="TERM-06",
        category="termination_renewal",
        severity="MEDIUM",
        title="将商业资金紧张或市场波动扩大解释为不可抗力",
        pattern=r"(?:资金紧张|融资失败|市场变化|内部重组|业务调整).{0,14}(?:均构成|视为|属于).{0,8}不可抗力",
        risk_why="经营与资金安排属于正常商业风险，若包装为不可抗力，甲方随时可借此合法赖账免责。",
        revision_suggestion="建议改为：「不可抗力严格限定为不能预见、不能避免且不能克服的法定客观事件（如自然灾害、战争等），不含一方资金困难或业务调整。」",
    ),
    # --- 5. labor_noncompete (6 rules) ---
    ContractRiskRule(
        rule_id="LAB-01",
        category="labor_noncompete",
        severity="CRITICAL",
        title="无经济补偿的竞业限制 / 工资已含竞业补偿",
        pattern=r"(?:工资|薪酬|月薪)已包含竞业(?:限制)?补偿|离职后.{0,10}(?:不得进入|禁止从事).{0,14}(?:同行业|竞争).{0,18}(?:不再另行支付|无须支付|不支付).{0,8}补偿",
        risk_why="《劳动合同法》规定竞业限制须在离职后按月支付经济补偿，宣称“在职工资已包含”或零补偿属于高危不公条款。",
        revision_suggestion="建议改为：「如公司启动离职后竞业限制，须明确竞业范围与期限（不超过 2 年），并在离职后按月支付不低于离职前 12 个月平均工资 30% 的经济补偿金。」",
        negative_guard=r"离职后按月支付.*补偿",
    ),
    ContractRiskRule(
        rule_id="LAB-02",
        category="labor_noncompete",
        severity="CRITICAL",
        title="试用期不缴社保或薪酬低于法定 80% 底线",
        pattern=r"试用期.{0,10}(?:不缴纳|暂不缴纳|转正后再缴).{0,8}社保|试用期工资按.{0,8}(?:50%|60%|70%|五折|六折|七折)|试用期.{0,8}(?:随时无条件辞退|可任意解聘且无须理由)",
        risk_why="试用期依法必须缴纳社会保险，且试用期工资不得低于转正工资的 80%，解除需符合法定不符合录用条件证据。",
        revision_suggestion="建议改为：「入职首月起依法足额缴纳社保公积金；试用期薪酬不低于约定正式薪资的 80%，且试用期时长严格遵守法定上限。」",
    ),
    ContractRiskRule(
        rule_id="LAB-03",
        category="labor_noncompete",
        severity="HIGH",
        title="自愿放弃加班费 / 变相强制无偿加班",
        pattern=r"(?:自愿放弃|放弃主张|不计发|不支付).{0,8}加班费|所有加班.{0,10}(?:视为自愿|不计加班工资|均包含在底薪)",
        risk_why="预先要求员工声明放弃法定加班工资，不仅侵害工时权益，也极易埋下长期劳动争议隐患。",
        revision_suggestion="建议改为：「执行标准工时制；确因业务需要经审批加班的，依法安排同等调休或按法定标准足额支付加班工资。」",
    ),
    ContractRiskRule(
        rule_id="LAB-04",
        category="labor_noncompete",
        severity="HIGH",
        title="非专项出资培训却设定高额离职违约金",
        pattern=r"(?:入职|工作|服务).{0,8}\d+\s*年内(?:提前)?离职.{0,14}(?:须赔偿|支付).{0,10}(?:培养费|违约金|赔偿金).{0,8}\d+\s*万",
        risk_why="除法定专项技术培训费用（需有实际出资凭证）与竞业限制外，劳动合同不得违法约定员工提前离职违约金。",
        revision_suggestion="建议删除通用岗位离职违约金；若确有第三方专项付费培训，明确出资凭证金额并按未履行服务期等比例分摊。",
    ),
    ContractRiskRule(
        rule_id="LAB-05",
        category="labor_noncompete",
        severity="HIGH",
        title="单方任意降薪调岗与无条件服从条款",
        pattern=r"公司有权单方(?:任意)?调整.{0,14}(?:岗位|工作地点|薪酬|薪资标准).{0,16}(?:员工须无条件服从|不得异议|薪随岗变且可下调)",
        risk_why="赋予用人单位不受约束的单方降薪或跨城调岗权，极易被滥用于变相逼退员工。",
        revision_suggestion="建议改为：「变更劳动合同约定的工作城市、核心岗位或基本薪酬标准的，应当经双方平等协商一致并书面确认。」",
    ),
    ContractRiskRule(
        rule_id="LAB-06",
        category="labor_noncompete",
        severity="MEDIUM",
        title="自愿放弃社保公积金折现发放",
        pattern=r"(?:自愿放弃|不再要求)缴纳.{0,8}(?:社会保险|社保|住房公积金).{0,14}(?:折算|现金|补贴)",
        risk_why="依法缴纳社保属于强制义务，即便签有“自愿放弃承诺书”亦存在合规风险并导致工伤/医疗保障真空。",
        revision_suggestion="建议删除折现放弃条款，按实际工资基数依法按月足额缴纳社会保险与住房公积金。",
    ),
    # --- 6. confidentiality_jurisdiction (6 rules) ---
    ContractRiskRule(
        rule_id="JUR-01",
        category="confidentiality_jurisdiction",
        severity="HIGH",
        title="永久无限期保密且缺乏公开信息例外豁免",
        pattern=r"(?:永久|无限期)承担.{0,8}保密义务.{0,16}(?:且不设任何例外|对一切信息|无期限限制)?|对接触的(?:一切|全部)信息.{0,8}永久保密",
        risk_why="保密条款未排除已公开信息、独立开发信息及司法强制披露例外，可能使乙方长期处于违约阴影下。",
        revision_suggestion="建议改为：「保密期限为合同终止后 2–3 年（核心商业秘密至公开为止），且明确排除已公开信息、合法第三方获知及司法行政强制披露情形。」",
        negative_guard=r"排除已公开信息|不适用于已公开",
    ),
    ContractRiskRule(
        rule_id="JUR-02",
        category="confidentiality_jurisdiction",
        severity="HIGH",
        title="单边霸王异地管辖（仅限甲方所在地/指定地）",
        pattern=r"(?:仅|独占)?由甲方(?:所在地|注册地|指定地).{0,12}(?:人民法院|法院|仲裁委).{0,8}(?:独占)?管辖",
        risk_why="若双方分处不同省市，约定甲方所在地独占管辖会显著抬高乙方跨省维权的差旅与诉讼成本。",
        revision_suggestion="建议改为：「争议先友好协商；协商不成的，提交原告住所地或合同实际履行地有管辖权的人民法院诉讼解决。」",
    ),
    ContractRiskRule(
        rule_id="JUR-03",
        category="confidentiality_jurisdiction",
        severity="HIGH",
        title="不含税报价却将全部税费单边转嫁乙方",
        pattern=r"(?:不含税价|未含税).{0,16}(?:一切税费|全部税款|增值税).{0,10}由乙方(?:自行)?承担|代扣一切税费.{0,10}不提供完税凭证",
        risk_why="报价口径模糊导致实际到手利润骤降 6%–13%，且不提供完税凭证会影响乙方财务入账与汇算清缴。",
        revision_suggestion="建议改为：「明确写明合同总价是否含税、对应税率（如 1%/3%/6% 增值税专票或普票），双方各自依法承担法定纳税义务。」",
    ),
    ContractRiskRule(
        rule_id="JUR-04",
        category="confidentiality_jurisdiction",
        severity="MEDIUM",
        title="保密条款无司法/税务/律师顾问披露豁免",
        pattern=r"不得向任何第三方(?:以任何方式)?披露本合同.{0,14}(?:含关联方|且无任何例外|包括律师|含税务)",
        risk_why="缺乏向律师、会计师及司法/税务机关必要披露的豁免，会在维权或报税时陷入违约两难。",
        revision_suggestion="建议增加例外条款：「因履行法定义务向税务、司法机关或负有保密义务的执业律师、会计师披露的，不视为违反保密义务。」",
    ),
    ContractRiskRule(
        rule_id="JUR-05",
        category="confidentiality_jurisdiction",
        severity="MEDIUM",
        title="单方电子通知即视为默认同意变更",
        pattern=r"甲方发出.{0,10}(?:邮件|站内信|微信|公告).{0,12}(?:即视为|视为乙方已).{0,10}(?:默认同意|无条件接受|自动生效)",
        risk_why="将单方通知直接等同于乙方同意核心条款变更，跳过双方合意确认程序。",
        revision_suggestion="建议改为：「双方应明确正式送达邮箱；一般通知发出后次日视为送达，但涉及价格、工期或权利义务变更须经双方书面回复确认。」",
    ),
    ContractRiskRule(
        rule_id="JUR-06",
        category="confidentiality_jurisdiction",
        severity="MEDIUM",
        title="跳过协商前置且要求乙方单方预付高额异地仲裁费",
        pattern=r"(?:不经协商|无需协商)直接提交.{0,12}(?:境外|指定).{0,8}仲裁.{0,16}(?:费用|仲裁费).{0,8}(?:全部)?由乙方预付",
        risk_why="高收费异地/境外仲裁机构门槛极高，且要求单方预付费用会实质阻断小额合同救济。",
        revision_suggestion="建议改为：「争议发生后先经 15 日友好协商；协商不成提交双方约定之国内常规仲裁机构或法院，受理费依法由申请人预交、最终由败诉方承担。」",
    ),
)

PROTECTIVE_SIGNALS: Tuple[Tuple[str, str, str], ...] = (
    ("PRO-01", "分期里程碑与启动预付款机制", r"(?:预付款|启动款|首付款).{0,20}(?:30%|35%|40%|50%)|分阶段.*里程碑.*付款"),
    ("PRO-02", "明确验收期限及逾期默示合格条款", r"(?:\d+\s*个工作日内).{0,18}(?:未提出书面异议|未反馈).{0,12}视为验收(?:合格|通过)"),
    ("PRO-03", "保留乙方背景知识产权与通用工具库", r"(?:背景知识产权|原有工具库|既有框架).{0,14}(?:仍归乙方所有|归乙方单独所有)"),
    ("PRO-04", "足额付款后再转移定制交付物知识产权", r"(?:足额支付|付清全部|结清全款).{0,20}(?:转移|归属)甲方|(?:知识产权|著作权).{0,24}(?:足额支付|付清全款).{0,16}(?:转移|归属)"),
    ("PRO-05", "约定双方赔偿责任封顶与排除间接损失", r"(?:赔偿责任|累计赔偿).{0,14}不超过本合同.{0,12}总额|互不承担间接"),
    ("PRO-06", "对等违约金与逾期付款顺延工期保障", r"双方违约.{0,10}对等|甲方逾期付款.{0,16}(?:顺延工期|支付逾期违约金)"),
    ("PRO-07", "明确保密期限与公开信息/司法例外豁免", r"(?:保密期限|保密义务).{0,12}(?:2|3|两|三)\s*年|排除已公开信息|不适用于已公开"),
    ("PRO-08", "合同变更须经双方书面协商一致", r"(?:修改|变更|补充).{0,14}须经双方(?:协商一致|书面确认)"),
)


def extract_contract_text(input_path: Path | str) -> str:
    """Read `.md`, `.txt`, or `.docx` (pure-stdlib OOXML reader, zero external deps)."""
    src = Path(input_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Contract file not found: {src}")
    ext = src.suffix.lower()
    if ext == ".docx":
        with zipfile.ZipFile(src, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                raise ValueError(f"Invalid .docx archive (missing word/document.xml): {src.name}")
            xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs: List[str] = []
        for p in root.findall(".//w:p", ns):
            texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
            line = "".join(texts).strip()
            if line:
                paragraphs.append(line)
        return "\n".join(paragraphs)
    if ext in (".md", ".txt", ".markdown"):
        return src.read_text(encoding="utf-8", errors="ignore")
    raise ValueError(f"Unsupported contract extension '{ext}'. Allowed: .md, .txt, .docx")


def _split_clauses(raw_text: str) -> List[str]:
    """Split contract text into meaningful scannable clause units."""
    lines = (raw_text or "").replace("\r\n", "\n").split("\n")
    clauses: List[str] = []
    for raw in lines:
        cleaned = re.sub(r"^\s*[#>*\-•]+\s*", "", raw).strip()
        if not cleaned or len(cleaned) < 4:
            continue
        clauses.append(cleaned)
    return clauses


def analyze_contract_text(raw_text: str, *, contract_title: str = "") -> Dict[str, Any]:
    """Deterministically audit Chinese contract text against 38 risk rules + 8 balance signals."""
    clauses = _split_clauses(raw_text)
    full_text = "\n".join(clauses)
    inferred_title = contract_title.strip()
    if not inferred_title:
        for c in clauses[:3]:
            if len(c) <= 48:
                inferred_title = c
                break
        inferred_title = inferred_title or "未命名合同文本"

    findings: List[Dict[str, Any]] = []
    seen_rules: set[str] = set()

    for rule in RISK_RULES:
        rx = re.compile(rule.pattern, re.IGNORECASE)
        guard_rx = re.compile(rule.negative_guard, re.IGNORECASE) if rule.negative_guard else None
        for idx, clause in enumerate(clauses, start=1):
            m = rx.search(clause)
            if not m:
                continue
            if guard_rx and guard_rx.search(clause):
                continue
            if rule.rule_id in seen_rules:
                break
            seen_rules.add(rule.rule_id)
            start = max(0, m.start() - 28)
            end = min(len(clause), m.end() + 38)
            excerpt = ("…" if start > 0 else "") + clause[start:end] + ("…" if end < len(clause) else "")
            findings.append({
                "rule_id": rule.rule_id,
                "category": rule.category,
                "category_label": CATEGORY_META[rule.category]["label"],
                "severity": rule.severity,
                "severity_label": SEVERITY_LABELS_ZH[rule.severity],
                "title": rule.title,
                "clause_index": idx,
                "matched_phrase": m.group(0),
                "clause_excerpt": excerpt,
                "risk_why": rule.risk_why,
                "revision_suggestion": rule.revision_suggestion,
            })
            break

    # Sort findings by severity (CRITICAL -> HIGH -> MEDIUM) then clause index
    sev_rank = {"CRITICAL": 0, "HIGH": 1, "MEDIUM": 2}
    findings.sort(key=lambda f: (sev_rank.get(f["severity"], 9), f["clause_index"], f["rule_id"]))

    protective_found: List[Dict[str, str]] = []
    missing_protections: List[Dict[str, str]] = []
    for pid, plabel, ppat in PROTECTIVE_SIGNALS:
        if re.search(ppat, full_text, re.IGNORECASE):
            protective_found.append({"id": pid, "label": plabel})
        else:
            missing_protections.append({"id": pid, "label": plabel})

    by_severity = {
        "CRITICAL": sum(1 for f in findings if f["severity"] == "CRITICAL"),
        "HIGH": sum(1 for f in findings if f["severity"] == "HIGH"),
        "MEDIUM": sum(1 for f in findings if f["severity"] == "MEDIUM"),
    }
    by_category = {
        cat: sum(1 for f in findings if f["category"] == cat)
        for cat in CATEGORY_META
    }

    penalty = sum(SEVERITY_PENALTY[f["severity"]] for f in findings)
    raw_score = max(0, 100 - penalty)
    # Positive balance bonus applies only when zero CRITICAL traps exist
    if by_severity["CRITICAL"] == 0 and protective_found:
        bonus = min(8, len(protective_found) * 2)
        safety_score = min(100, raw_score + bonus)
    else:
        safety_score = raw_score

    if safety_score >= 85 and by_severity["CRITICAL"] == 0:
        grade = "A 较均衡"
        verdict_zh = "未发现明显高危霸王条款，整体权责相对均衡；签约前仍建议逐条核对金额、税率与交付清单。"
    elif safety_score >= 65:
        grade = "B 需修改"
        verdict_zh = "存在若干中/高风险失衡条款，建议在签约前按下方改写建议逐条补充书面修订。"
    elif safety_score >= 46:
        grade = "C 风险偏高"
        verdict_zh = "存在多项不利条款或关键保障缺位，强烈建议修改后再签署。"
    else:
        grade = "D 高危警示"
        verdict_zh = "检出多项严重单边风险条款（如无限责任/背靠背付款/背景IP吞并等），不建议按原文直接签署！"

    return {
        "disclaimer": MANDATORY_DISCLAIMER_ZH,
        "contract_title": inferred_title,
        "char_count": len(full_text),
        "clause_count": len(clauses),
        "total_rules_checked": len(RISK_RULES),
        "safety_score": safety_score,
        "grade": grade,
        "verdict_zh": verdict_zh,
        "findings_count": len(findings),
        "by_severity": by_severity,
        "by_category": by_category,
        "protective_clauses_detected": protective_found,
        "missing_protections": missing_protections,
        "findings": findings,
    }


def render_contract_audit_html(analysis: Dict[str, Any], elapsed_ms: float) -> str:
    """Render printable paper-industrial HTML Contract Risk Audit Report (zero external CDNs)."""
    score = int(analysis["safety_score"])
    score_color = "#059669" if score >= 85 else ("#D97706" if score >= 55 else "#DC2626")
    circumference = 2 * 3.14159265 * 52
    dash_offset = round(circumference * (1.0 - score / 100.0), 2)

    cat_bars_html: List[str] = []
    for cat_key, meta in CATEGORY_META.items():
        cnt = int(analysis["by_category"].get(cat_key, 0))
        pct = min(100, cnt * 22)
        bar_col = meta["color"] if cnt > 0 else "#CBD5E1"
        cat_bars_html.append(
            f"""
            <div class="cat-row">
              <div class="cat-label">{html.escape(meta['label'])}</div>
              <div class="cat-track"><div class="cat-fill" style="width:{pct}%;background:{bar_col};"></div></div>
              <div class="cat-cnt">{cnt} 项</div>
            </div>
            """
        )

    findings_payload = [
        {"rule_id": f["rule_id"], "revision": f["revision_suggestion"]}
        for f in analysis["findings"]
    ]
    embedded_revisions = json.dumps(findings_payload, ensure_ascii=False).replace("</", "<\\/")

    findings_html: List[str] = []
    if not analysis["findings"]:
        findings_html.append(
            '<div class="empty-ok">✓ 经 38 条常见风险规则离线扫描，未检出高危失衡条款。建议仍结合具体商业背景核验交付清单与附件。</div>'
        )
    else:
        for f in analysis["findings"]:
            sev = f["severity"]
            sev_cls = f"sev-{sev.lower()}"
            rid = html.escape(f["rule_id"])
            excerpt_esc = html.escape(f["clause_excerpt"])
            phrase_esc = html.escape(f["matched_phrase"])
            if phrase_esc and phrase_esc in excerpt_esc:
                excerpt_hl = excerpt_esc.replace(phrase_esc, f"<mark>{phrase_esc}</mark>", 1)
            else:
                excerpt_hl = excerpt_esc
            findings_html.append(
                f"""
                <article class="finding-card {sev_cls}" data-severity="{sev}" data-category="{html.escape(f['category'])}">
                  <div class="f-head">
                    <div class="f-title-wrap">
                      <span class="badge-sev {sev_cls}">{html.escape(f['severity_label'])} · {sev}</span>
                      <span class="badge-cat">{html.escape(f['category_label'])}</span>
                      <span class="rule-id">{rid}</span>
                      <h3>{html.escape(f['title'])}</h3>
                    </div>
                    <span class="clause-loc">第 {f['clause_index']} 段</span>
                  </div>
                  <div class="excerpt-box"><strong>命中的原文片段：</strong>{excerpt_hl}</div>
                  <p class="why-line"><strong>风险拆解：</strong>{html.escape(f['risk_why'])}</p>
                  <div class="rev-box">
                    <div><strong>平衡改写参考：</strong><span>{html.escape(f['revision_suggestion'])}</span></div>
                    <button type="button" class="btn-copy-rev" data-rule-id="{rid}">复制改写条款</button>
                  </div>
                </article>
                """
            )

    prot_chips = "".join(
        f'<span class="chip-ok">✓ {html.escape(p["label"])}</span>'
        for p in analysis["protective_clauses_detected"]
    ) or '<span class="chip-muted">暂未检测到显式平衡保护条款</span>'

    miss_chips = "".join(
        f'<span class="chip-miss">+ 建议补充：{html.escape(p["label"])}</span>'
        for p in analysis["missing_protections"]
    ) or '<span class="chip-ok">核心保护条款覆盖完整</span>'

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="源构工坊 AutoFulfill 24h 商业/外包/劳动/租房合同常见风险条款离线体检报告 — 38条规则零云端上传，仅作阅读辅助不构成法律意见。">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%2310263E'/%3E%3Cpath d='M16 6l9 4v6c0 5.5-3.8 9.5-9 11-5.2-1.5-9-5.5-9-11v-6l9-4z' fill='none' stroke='%235EEAD4' stroke-width='2.4'/%3E%3C/svg%3E">
<title>合同风险离线体检报告 · {html.escape(analysis['contract_title'])}</title>
<style>
  :root {{
    --paper:#F5F3EE; --card:#FFFFFF; --ink:#0F172A; --muted:#475569;
    --navy:#10263E; --teal:#0F766E; --coral:#C2410C; --border:#DCD6CA; --soft:#ECE8DF;
  }}
  * {{ box-sizing:border-box; margin:0; padding:0; }}
  body {{
    background:var(--paper); color:var(--ink);
    font-family:"Microsoft YaHei","PingFang SC","Noto Sans SC",system-ui,sans-serif;
    line-height:1.6; padding-bottom:56px;
  }}
  .disclaimer-bar {{
    background:#FFFBEB; border-bottom:2px solid #D97706; color:#92400E;
    padding:12px 24px; font-size:13px; font-weight:700; text-align:center;
  }}
  .hero {{
    background:var(--navy); color:#fff; padding:24px 32px;
    border-bottom:4px solid var(--teal);
  }}
  .hero-in {{
    max-width:1120px; margin:0 auto; display:flex; flex-wrap:wrap;
    justify-content:space-between; align-items:center; gap:14px;
  }}
  .hero h1 {{ font-size:23px; font-weight:800; }}
  .hero-sub {{ font-size:13px; color:#CBD5E1; margin-top:4px; }}
  .btn-print {{
    background:#fff; color:var(--navy); border:none; border-radius:8px;
    padding:8px 16px; font-size:13px; font-weight:800; cursor:pointer;
  }}
  .wrap {{ max-width:1120px; margin:22px auto 0; padding:0 24px; }}

  .summary-grid {{
    display:grid; grid-template-columns:280px 1fr; gap:18px; margin-bottom:20px;
  }}
  @media (max-width:820px) {{ .summary-grid {{ grid-template-columns:1fr; }} }}
  .panel {{
    background:var(--card); border:2px solid var(--navy); border-radius:14px;
    padding:20px 22px; box-shadow:5px 5px 0 var(--navy);
  }}
  .gauge-box {{ display:flex; flex-direction:column; align-items:center; text-align:center; }}
  .grade-pill {{
    margin-top:10px; background:var(--navy); color:#FDE047;
    padding:4px 14px; border-radius:999px; font-size:14px; font-weight:800;
  }}
  .verdict {{ font-size:14px; color:var(--ink); font-weight:600; margin-bottom:14px; }}
  .sev-row {{ display:grid; grid-template-columns:repeat(3,1fr); gap:10px; margin-bottom:14px; }}
  .sev-tile {{ border-radius:10px; padding:10px 12px; text-align:center; border:1.5px solid var(--border); }}
  .sev-tile.crit {{ background:#FEF2F2; border-color:#FCA5A5; color:#991B1B; }}
  .sev-tile.high {{ background:#FFF7ED; border-color:#FDBA74; color:#9A3412; }}
  .sev-tile.med {{ background:#FFFBEB; border-color:#FCD34D; color:#92400E; }}
  .sev-tile .num {{ font-size:26px; font-weight:800; line-height:1.1; }}
  .sev-tile .lbl {{ font-size:12px; font-weight:700; margin-top:2px; }}

  .cat-row {{ display:grid; grid-template-columns:148px 1fr 48px; align-items:center; gap:10px; margin-bottom:7px; font-size:13px; }}
  .cat-label {{ font-weight:700; color:var(--navy); }}
  .cat-track {{ height:10px; background:#E2E8F0; border-radius:999px; overflow:hidden; }}
  .cat-fill {{ height:100%; border-radius:999px; }}
  .cat-cnt {{ text-align:right; font-weight:700; color:var(--muted); }}

  .toolbar {{
    background:var(--card); border:1.5px solid var(--border); border-radius:12px;
    padding:12px 16px; display:flex; flex-wrap:wrap; gap:8px; align-items:center; margin-bottom:16px;
  }}
  .flt-btn {{
    background:var(--soft); color:var(--navy); border:1px solid var(--border);
    border-radius:999px; padding:5px 12px; font-size:12px; font-weight:700; cursor:pointer;
  }}
  .flt-btn.active {{ background:var(--navy); color:#fff; border-color:var(--navy); }}

  .finding-card {{
    background:var(--card); border:1.5px solid var(--border); border-left:6px solid var(--navy);
    border-radius:12px; padding:16px 18px; margin-bottom:14px;
  }}
  .finding-card.sev-critical {{ border-left-color:#DC2626; }}
  .finding-card.sev-high {{ border-left-color:#C2410C; }}
  .finding-card.sev-medium {{ border-left-color:#D97706; }}
  .finding-card.is-hidden {{ display:none; }}

  .f-head {{ display:flex; justify-content:space-between; align-items:center; gap:10px; flex-wrap:wrap; margin-bottom:10px; }}
  .f-title-wrap {{ display:flex; flex-wrap:wrap; align-items:center; gap:8px; }}
  .f-title-wrap h3 {{ font-size:16px; color:var(--navy); }}
  .badge-sev {{ font-size:11px; font-weight:800; padding:3px 9px; border-radius:999px; }}
  .badge-sev.sev-critical {{ background:#FEE2E2; color:#991B1B; }}
  .badge-sev.sev-high {{ background:#FFEDD5; color:#9A3412; }}
  .badge-sev.sev-medium {{ background:#FEF3C7; color:#92400E; }}
  .badge-cat {{ background:#E0F2FE; color:#075985; font-size:11px; font-weight:700; padding:3px 9px; border-radius:999px; }}
  .rule-id {{ font-family:Consolas,monospace; font-size:12px; color:var(--muted); font-weight:700; }}
  .clause-loc {{ font-size:12px; font-weight:700; color:var(--muted); }}

  .excerpt-box {{
    background:#FAF9F5; border:1px solid var(--border); border-radius:8px;
    padding:9px 12px; font-size:13px; margin-bottom:8px;
  }}
  mark {{ background:#FEF08A; color:#713F12; padding:0 3px; border-radius:3px; font-weight:700; }}
  .why-line {{ font-size:13.5px; color:var(--muted); margin-bottom:10px; }}
  .rev-box {{
    background:#F0FDFA; border:1px solid #99F6E4; border-radius:8px; padding:10px 12px;
    display:flex; justify-content:space-between; align-items:center; gap:12px; font-size:13px; color:#115E59;
  }}
  .btn-copy-rev {{
    background:var(--teal); color:#fff; border:none; border-radius:6px;
    padding:6px 12px; font-size:12px; font-weight:700; cursor:pointer; white-space:nowrap;
  }}

  .prot-panel {{
    background:var(--card); border:1.5px solid var(--border); border-radius:12px;
    padding:16px 20px; margin-top:18px;
  }}
  .prot-panel h2 {{ font-size:16px; color:var(--navy); margin-bottom:10px; }}
  .chips {{ display:flex; flex-wrap:wrap; gap:8px; margin-bottom:12px; }}
  .chip-ok {{ background:#ECFDF5; color:#065F46; border:1px solid #A7F3D0; border-radius:999px; padding:4px 11px; font-size:12px; font-weight:700; }}
  .chip-miss {{ background:#FFF7ED; color:#9A3412; border:1px solid #FED7AA; border-radius:999px; padding:4px 11px; font-size:12px; font-weight:700; }}
  .chip-muted {{ background:#F1F5F9; color:#475569; border-radius:999px; padding:4px 11px; font-size:12px; }}
  .empty-ok {{
    background:#ECFDF5; border:2px solid #059669; color:#065F46; border-radius:12px;
    padding:20px; font-size:15px; font-weight:700; text-align:center;
  }}
  footer {{
    margin-top:24px; padding:14px 18px; background:#EAE6DC; border-radius:10px;
    font-size:12.5px; color:var(--navy); text-align:center; font-weight:600;
  }}
  @media print {{
    body {{ background:#fff; padding-bottom:0; }}
    .toolbar, .btn-print, .btn-copy-rev {{ display:none !important; }}
    .panel {{ box-shadow:none; }}
  }}
</style>
</head>
<body>
<div class="disclaimer-bar">{html.escape(MANDATORY_DISCLAIMER_ZH)}</div>
<header class="hero">
  <div class="hero-in">
    <div>
      <h1>源构工坊 · 合同常见风险条款离线体检报告</h1>
      <div class="hero-sub">审阅文档：{html.escape(analysis['contract_title'])} · 共 {analysis['clause_count']} 段 / {analysis['char_count']:,} 字 · 扫描 {analysis['total_rules_checked']} 条风险规则 · 耗时 {elapsed_ms:.2f} ms · 零云端上传</div>
    </div>
    <button type="button" class="btn-print" onclick="window.print()">打印 / 导出 PDF</button>
  </div>
</header>

<main class="wrap">
  <section class="summary-grid">
    <div class="panel gauge-box">
      <svg width="132" height="132" viewBox="0 0 132 132" aria-label="条款安全评分">
        <circle cx="66" cy="66" r="52" fill="none" stroke="#E2E8F0" stroke-width="12"/>
        <circle cx="66" cy="66" r="52" fill="none" stroke="{score_color}" stroke-width="12"
                stroke-dasharray="{circumference:.2f}" stroke-dashoffset="{dash_offset:.2f}"
                stroke-linecap="round" transform="rotate(-90 66 66)"/>
        <text x="66" y="64" text-anchor="middle" font-size="34" font-weight="800" fill="{score_color}">{score}</text>
        <text x="66" y="84" text-anchor="middle" font-size="12" font-weight="700" fill="#475569">条款安全分 / 100</text>
      </svg>
      <span class="grade-pill">{html.escape(analysis['grade'])}</span>
      <div style="font-size:12px;color:var(--muted);margin-top:8px;">共检出 {analysis['findings_count']} 项风险标注</div>
    </div>

    <div class="panel">
      <p class="verdict">{html.escape(analysis['verdict_zh'])}</p>
      <div class="sev-row">
        <div class="sev-tile crit"><div class="num">{analysis['by_severity']['CRITICAL']}</div><div class="lbl">严重高危 CRITICAL</div></div>
        <div class="sev-tile high"><div class="num">{analysis['by_severity']['HIGH']}</div><div class="lbl">高风险 HIGH</div></div>
        <div class="sev-tile med"><div class="num">{analysis['by_severity']['MEDIUM']}</div><div class="lbl">中风险 MEDIUM</div></div>
      </div>
      <div>{"".join(cat_bars_html)}</div>
    </div>
  </section>

  <section class="toolbar" id="sev-filters" aria-label="严重度筛选">
    <strong style="font-size:13px;color:var(--navy);margin-right:4px;">筛选风险级别：</strong>
    <button type="button" class="flt-btn active" data-sev="ALL">全部 ({analysis['findings_count']})</button>
    <button type="button" class="flt-btn" data-sev="CRITICAL">严重高危 ({analysis['by_severity']['CRITICAL']})</button>
    <button type="button" class="flt-btn" data-sev="HIGH">高风险 ({analysis['by_severity']['HIGH']})</button>
    <button type="button" class="flt-btn" data-sev="MEDIUM">中风险 ({analysis['by_severity']['MEDIUM']})</button>
  </section>

  <section id="findings-list">{"".join(findings_html)}</section>

  <section class="prot-panel">
    <h2>平衡保护条款体检（已具备 vs 建议补充）</h2>
    <div class="chips">{prot_chips}</div>
    <div class="chips">{miss_chips}</div>
  </section>

  <footer>{html.escape(MANDATORY_DISCLAIMER_ZH)}</footer>
</main>

<script type="application/json" id="revisions-data">{embedded_revisions}</script>
<script>
(function () {{
  const revs = JSON.parse(document.getElementById("revisions-data").textContent || "[]");
  const revMap = new Map(revs.map(function (r) {{ return [r.rule_id, r.revision]; }}));

  document.getElementById("sev-filters").addEventListener("click", function (ev) {{
    const btn = ev.target.closest("button[data-sev]");
    if (!btn) return;
    const sev = btn.dataset.sev;
    document.querySelectorAll("#sev-filters .flt-btn").forEach(function (b) {{
      b.classList.toggle("active", b === btn);
    }});
    document.querySelectorAll(".finding-card").forEach(function (card) {{
      card.classList.toggle("is-hidden", sev !== "ALL" && card.dataset.severity !== sev);
    }});
  }});

  document.getElementById("findings-list").addEventListener("click", function (ev) {{
    const btn = ev.target.closest("button[data-rule-id]");
    if (!btn) return;
    const rid = btn.dataset.ruleId;
    const txt = revMap.get(rid) || "";
    if (!txt) return;
    const done = function () {{
      document.body.dataset.lastCopiedRule = rid;
      const prev = btn.textContent;
      btn.textContent = "已复制 ✓";
      setTimeout(function () {{ btn.textContent = prev; }}, 1200);
    }};
    if (navigator.clipboard && navigator.clipboard.writeText) {{
      navigator.clipboard.writeText(txt).then(done).catch(function () {{ fallbackCopy(txt); done(); }});
    }} else {{
      fallbackCopy(txt);
      done();
    }}
  }});

  function fallbackCopy(txt) {{
    const ta = document.createElement("textarea");
    ta.value = txt;
    ta.style.position = "fixed";
    ta.style.left = "-9999px";
    document.body.appendChild(ta);
    ta.select();
    try {{ document.execCommand("copy"); }} catch (_e) {{}}
    document.body.removeChild(ta);
  }}
}})();
</script>
</body>
</html>
"""


def audit_contract(
    input_path: Path | str,
    output_dir: Path | str,
    *,
    title_override: Optional[str] = None,
) -> Dict[str, Any]:
    """Run deterministic offline Chinese contract risk audit and export HTML report + JSON QC cert."""
    src = Path(input_path).resolve()
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    with Timer() as timer:
        raw_text = extract_contract_text(src)
        analysis = analyze_contract_text(raw_text, contract_title=title_override or "")
        report_html = render_contract_audit_html(analysis, timer.elapsed_ms)

    stem = src.stem
    html_path = out_dir / f"{stem}_contract_audit_report.html"
    qc_path = out_dir / f"{stem}_contract_audit_qc.json"
    atomic_write_text(html_path, report_html)

    moji = check_utf8_mojibake(report_html)
    certificate: Dict[str, Any] = {
        "engine": "AutoFulfill-contract-audit-cn/1.0",
        "status": "PASSED" if moji["clean"] else "FAILED",
        "disclaimer": MANDATORY_DISCLAIMER_ZH,
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "input_file": src.name,
        "summary": {
            "contract_title": analysis["contract_title"],
            "safety_score": analysis["safety_score"],
            "grade": analysis["grade"],
            "verdict_zh": analysis["verdict_zh"],
            "total_rules_checked": analysis["total_rules_checked"],
            "findings_count": analysis["findings_count"],
            "by_severity": analysis["by_severity"],
            "by_category": analysis["by_category"],
            "protective_clauses_count": len(analysis["protective_clauses_detected"]),
            "missing_protections_count": len(analysis["missing_protections"]),
        },
        "findings": analysis["findings"],
        "protective_clauses_detected": analysis["protective_clauses_detected"],
        "missing_protections": analysis["missing_protections"],
        "performance": {
            "elapsed_ms": timer.elapsed_ms,
            "sla_target_ms": 50.0,
            "sla_passed": timer.elapsed_ms < 50.0,
            "rss_mb": get_process_rss_mb(),
        },
        "utf8_zero_mojibake": moji,
        "artifacts": {
            "html_report": {
                "path": str(html_path),
                "bytes": html_path.stat().st_size,
                "sha256": sha256_file(html_path),
            },
            "qc_json": str(qc_path),
        },
    }
    atomic_write_json(qc_path, certificate)
    return certificate


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="contract-audit-cn",
        description=f"商业/外包/劳动/租房合同常见风险条款离线体检器 — {MANDATORY_DISCLAIMER_ZH}",
    )
    parser.add_argument("input", help="输入合同文件路径 (.md / .txt / .docx)")
    parser.add_argument("-o", "--out-dir", required=True, help="输出目录")
    parser.add_argument("--title", default=None, help="可选自定义合同标题")
    args = parser.parse_args(argv)

    cert = audit_contract(args.input, args.out_dir, title_override=args.title)
    print(json.dumps(cert, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

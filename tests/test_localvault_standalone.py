"""Self-Contained Isolation E2E Tests for LocalVault AI NAS Studio v2.0 MIT Repo.

Runs cleanly in total isolation (copied to any temporary directory with no parent workspace).
"""

from __future__ import annotations

import base64
import json
import sys
import tempfile
import time
import unittest
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

from docx import Document

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from localvault.engines.contract_audit_cn import MANDATORY_DISCLAIMER_ZH
from localvault.nas_app import LocalVaultServer


def _req(url: str, *, method: str = "GET", data: bytes | None = None, headers: dict | None = None):
    req = urllib.request.Request(url, data=data, method=method, headers=headers or {})
    try:
        with urllib.request.urlopen(req, timeout=15.0) as resp:
            return resp.status, resp.read(), dict(resp.headers)
    except urllib.error.HTTPError as err:
        return err.code, err.read(), dict(err.headers)


class TestLocalVaultStandalone(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory(prefix="lv_oss_iso_")
        self.data_root = Path(self._tmp.name) / "nas_data"
        self.server = LocalVaultServer(
            host="127.0.0.1",
            port=0,
            data_root=self.data_root,
            offline_only=True,
            start_watcher=True,
            watch_interval_s=0.2,
            max_upload_bytes=2 * 1024 * 1024,
        )
        self.server.start_background()
        self.base_url = f"http://127.0.0.1:{self.server.port}"

    def tearDown(self) -> None:
        self.server.stop()
        self._tmp.cleanup()

    def test_01_health_airgap_ram_and_private_digest(self) -> None:
        code, body, hdrs = _req(f"{self.base_url}/health")
        self.assertEqual(code, 200)
        h = json.loads(body.decode("utf-8"))
        self.assertEqual(h["version"], "2.5.0")
        self.assertEqual(len(h["engines"]), 10)
        self.assertIn("reimburse-audit-cn", h["engines"])
        self.assertIn("privacy-redact-cn", h["engines"])
        self.assertIn("bonus-tax-batch-cn", h["engines"])
        self.assertIn("freelance-quote-batch-cn", h["engines"])
        self.assertIn("invoice-dedup-batch-cn", h["engines"])
        self.assertEqual(h["privacy_mode"], "AIRGAPPED_OFFLINE_ONLY")
        self.assertEqual(h["cloud_uploads"], 0)
        self.assertTrue(h["watcher_running"])
        self.assertLess(h["rss_mb"], 150.0, h)
        self.assertEqual(h["contract_disclaimer"], MANDATORY_DISCLAIMER_ZH)
        self.assertEqual(hdrs.get("X-Content-Type-Options"), "nosniff")

        c_int, b_int, _ = _req(f"{self.base_url}/api/intel/latest")
        self.assertEqual(c_int, 200)
        intel = json.loads(b_int.decode("utf-8"))
        self.assertEqual(intel["status"], "PASSED")
        self.assertTrue(intel["compliance_disclaimer_included"])

    def test_02_http_all_4_engines_and_security_guards(self) -> None:
        samples = REPO_ROOT / "samples"

        # 1. Contract Audit (.docx trap)
        docx_p = self.data_root / "trap.docx"
        doc = Document()
        doc.add_heading("示例外包协议", level=0)
        doc.add_paragraph("无预付款，须待最终客户付款后再结算，乙方创始人承担个人无限连带责任。")
        doc.add_paragraph("支付合同总额50%的违约金，且甲方可单方随时解约无需赔偿。")
        doc.save(str(docx_p))

        c1, b1, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "contract_audit",
                "filename": "trap.docx",
                "content_base64": base64.b64encode(docx_p.read_bytes()).decode("ascii"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c1, 200)
        r1 = json.loads(b1.decode("utf-8"))
        self.assertEqual(r1["engine"], "contract-audit-cn")
        self.assertLessEqual(r1["engine_detail"]["safety_score"], 45)
        self.assertEqual(r1["engine_detail"]["disclaimer"], MANDATORY_DISCLAIMER_ZH)

        # 2. Resume ATS
        c2, b2, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "resume_ats",
                "filename": "resume.md",
                "content_text": (samples / "sample_resume_zh.md").read_text(encoding="utf-8"),
                "jd_text": "Python FastAPI Docker PostgreSQL Redis Linux 数据清洗 自动化测试",
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c2, 200)
        r2 = json.loads(b2.decode("utf-8"))
        self.assertEqual(r2["engine"], "resume-ats-forge")
        self.assertGreaterEqual(r2["engine_detail"]["total_score"], 85)

        # 3. Doc Formatter
        c3, b3, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "doc_format",
                "profile": "gb_thesis",
                "filename": "thesis.md",
                "content_text": (samples / "messy_thesis_draft.md").read_text(encoding="utf-8"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c3, 200)
        r3 = json.loads(b3.decode("utf-8"))
        self.assertIn("doc-formatter", r3["engine"])
        self.assertEqual(r3["status"], "PASSED")

        # 4. Excel Forge
        csv_txt = "order_date,channel,amount\n2026-12-01,闲鱼,¥120\n2026-12-01,闲鱼,¥120\n2026-12-02,爱发电,¥9900\n"
        for i in range(3, 20):
            csv_txt += f"2026-12-{(i % 20)+1:02d},小红书,¥{100 + i}\n"
        c4, b4, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({"filename": "orders.csv", "content_text": csv_txt}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c4, 200)
        r4 = json.loads(b4.decode("utf-8"))
        self.assertEqual(r4["engine"], "excel-forge")

        # 5. Reimburse Audit (.csv batch)
        c5, b5, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "reimburse_audit",
                "filename": "team_reimburse.csv",
                "content_text": (samples / "messy_reimburse_batch.csv").read_text(encoding="utf-8"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c5, 200)
        r5 = json.loads(b5.decode("utf-8"))
        self.assertEqual(r5["engine"], "reimburse-audit-cn")
        self.assertEqual(r5["engine_detail"]["duplicate_groups_count"], 1)
        self.assertEqual(r5["engine_detail"]["vat_mismatch_count"], 1)

        # 6. Privacy Redact (.md batch)
        c6, b6, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "privacy_redact",
                "filename": "notes_to_llm.md",
                "content_text": (samples / "sample_redact_doc_zh.md").read_text(encoding="utf-8"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c6, 200)
        r6 = json.loads(b6.decode("utf-8"))
        self.assertEqual(r6["engine"], "privacy-redact-cn")
        self.assertTrue(r6["engine_detail"]["roundtrip_verified"])
        self.assertGreaterEqual(r6["engine_detail"]["total_hits"], 5)

        # 7. Bonus Tax Batch (.csv)
        c7, b7, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "bonus_tax_batch",
                "filename": "payroll_bonus.csv",
                "content_text": (samples / "sample_payroll_bonus_cn.csv").read_text(encoding="utf-8"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c7, 200)
        r7 = json.loads(b7.decode("utf-8"))
        self.assertEqual(r7["engine"], "bonus-tax-batch-cn")
        self.assertEqual(r7["engine_detail"]["employee_count"], 12)
        self.assertEqual(r7["engine_detail"]["trapped_employee_count"], 7)

        # 8. Freelance Quote & Labor Tax Batch (.csv)
        c8, b8, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "freelance_quote_batch",
                "filename": "studio_quotes.csv",
                "content_text": (samples / "sample_freelance_batch_cn.csv").read_text(encoding="utf-8"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c8, 200)
        r8 = json.loads(b8.decode("utf-8"))
        self.assertEqual(r8["engine"], "freelance-quote-batch-cn")
        self.assertEqual(r8["engine_detail"]["project_count"], 10)
        self.assertEqual(r8["engine_detail"]["total_withhold_tax_cny"], 54780.0)

        # 9. Batch Invoice Dedup & VAT Math Audit (.csv)
        c9, b9, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({
                "service": "invoice_dedup_batch",
                "filename": "q4_invoices.csv",
                "content_text": (samples / "sample_invoice_batch_cn.csv").read_text(encoding="utf-8"),
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c9, 200)
        r9 = json.loads(b9.decode("utf-8"))
        self.assertEqual(r9["engine"], "invoice-dedup-batch-cn")
        self.assertEqual(r9["engine_detail"]["duplicate_rows_count"], 2)
        self.assertAlmostEqual(r9["engine_detail"]["clean_total_cny"], 8138.90, places=2)

        # 10. Security guards: 403 traversal, 400 disallowed ext
        c_trav, _, _ = _req(f"{self.base_url}/files/..%2Fstate%2Fnas_jobs.db")
        self.assertEqual(c_trav, 403)
        c_ext, _, _ = _req(
            f"{self.base_url}/api/process",
            method="POST",
            data=json.dumps({"filename": "bad.exe", "content_text": "MZ"}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        self.assertEqual(c_ext, 400)

    def test_03_watch_folder_smb_auto_routing_and_zip_download(self) -> None:
        samples = REPO_ROOT / "samples"
        f_con = self.data_root / "inbox" / "contracts" / "fair_deal.md"
        f_res = self.data_root / "inbox" / "candidate_resume.md"
        f_rei = self.data_root / "inbox" / "reimburse" / "dec_expenses.csv"
        f_red = self.data_root / "inbox" / "redact" / "client_brief.md"
        f_bon = self.data_root / "inbox" / "bonus_tax" / "q4_payroll.csv"
        f_quo = self.data_root / "inbox" / "quote" / "agency_settle.csv"
        f_inv = self.data_root / "inbox" / "invoice" / "q4_invoices.csv"
        f_con.write_text((samples / "sample_contract_fair_zh.md").read_text(encoding="utf-8"), encoding="utf-8")
        f_res.write_text((samples / "sample_resume_zh.md").read_text(encoding="utf-8"), encoding="utf-8")
        f_rei.write_text((samples / "messy_reimburse_batch.csv").read_text(encoding="utf-8"), encoding="utf-8")
        f_red.write_text((samples / "sample_redact_doc_zh.md").read_text(encoding="utf-8"), encoding="utf-8")
        f_bon.write_text((samples / "sample_payroll_bonus_cn.csv").read_text(encoding="utf-8"), encoding="utf-8")
        f_quo.write_text((samples / "sample_freelance_batch_cn.csv").read_text(encoding="utf-8"), encoding="utf-8")
        f_inv.write_text((samples / "sample_invoice_batch_cn.csv").read_text(encoding="utf-8"), encoding="utf-8")

        deadline = time.time() + 5.0
        while (f_con.exists() or f_res.exists() or f_rei.exists() or f_red.exists() or f_bon.exists() or f_quo.exists() or f_inv.exists()) and time.time() < deadline:
            time.sleep(0.15)
        self.assertFalse(f_con.exists())
        self.assertFalse(f_res.exists())
        self.assertFalse(f_rei.exists())
        self.assertFalse(f_red.exists())
        self.assertFalse(f_bon.exists())
        self.assertFalse(f_quo.exists())
        self.assertFalse(f_inv.exists())

        _, raw_jobs, _ = _req(f"{self.base_url}/api/jobs")
        jobs = json.loads(raw_jobs.decode("utf-8"))["jobs"]
        by_name = {j["input_name"]: j for j in jobs if j["source_mode"] == "watch_folder"}
        self.assertEqual(by_name["fair_deal.md"]["engine"], "contract-audit-cn")
        self.assertEqual(by_name["candidate_resume.md"]["engine"], "resume-ats-forge")
        self.assertEqual(by_name["dec_expenses.csv"]["engine"], "reimburse-audit-cn")
        self.assertEqual(by_name["client_brief.md"]["engine"], "privacy-redact-cn")
        self.assertEqual(by_name["q4_payroll.csv"]["engine"], "bonus-tax-batch-cn")
        self.assertEqual(by_name["agency_settle.csv"]["engine"], "freelance-quote-batch-cn")
        self.assertEqual(by_name["q4_invoices.csv"]["engine"], "invoice-dedup-batch-cn")

        dl_c, dl_b, _ = _req(f"{self.base_url}{by_name['candidate_resume.md']['download_url']}")
        self.assertEqual(dl_c, 200)
        zp = self.data_root / "out.zip"
        zp.write_bytes(dl_b)
        with zipfile.ZipFile(zp, "r") as zf:
            self.assertEqual(sum(1 for n in zf.namelist() if n.endswith("_a4.html")), 3)


if __name__ == "__main__":
    unittest.main(verbosity=2)

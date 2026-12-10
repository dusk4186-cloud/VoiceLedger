"""
Automated tests for VoiceLedger guardrails, ADK approval gate, Cloud fallback,
sample PDF generation, and Streamlit AppTest smoke check.
"""

from __future__ import annotations

import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from types import SimpleNamespace

APP_DIR = Path(__file__).resolve().parents[1]
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

import agent  # noqa: E402
import sample_bills  # noqa: E402
import sync_masters  # noqa: E402
import tally_engine as te  # noqa: E402


class FakeToolContext:
    def __init__(self) -> None:
        self.state: dict = {}


class TestVoiceLedger(unittest.TestCase):
    def test_date_normalization_edu_mode(self) -> None:
        self.assertEqual(te.normalize_date_for_edu("14-12-2026", True), "20261201")
        self.assertEqual(te.normalize_date_for_edu("18-12-2026", True), "20261202")
        self.assertEqual(te.normalize_date_for_edu("28-12-2026", True), "20261231")
        self.assertEqual(te.normalize_date_for_edu(None, True), "20261201")

    def test_guardrails_math_fuzzy_and_duplicates(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            audit_path = tmp_dir / "audit_log.xlsx"
            xml_path = tmp_dir / "voucher.xml"

            # 1. Missing rate flagged
            bad_rate = te.VoucherDraft(
                voucher_type="Purchase",
                date="18-12-2026",
                invoice_no="MH-2026-204",
                party_name="metro hardwares",
                item_name="copper wire coil",
                qty=20,
                unit="units",
                rate=None,
                amount=9000,
                confidence_flags=["rate"],
            )
            res1 = te.validate_voucher(bad_rate, audit_path=audit_path)
            self.assertFalse(res1.valid)
            self.assertIn("rate", res1.missing_fields)
            self.assertEqual(res1.normalized_voucher.party_name, "Metro Hardware")
            self.assertEqual(res1.normalized_voucher.item_name, "Copper Wire")

            # 2. Math mismatch flagged
            bad_math = te.VoucherDraft(
                voucher_type="Sales",
                date="14-12-2026",
                invoice_no="INV-900",
                party_name="Metro Hardware",
                item_name="Copper Wire",
                qty=20,
                unit="Nos",
                rate=450,
                amount=9500,
            )
            res2 = te.validate_voucher(bad_math, audit_path=audit_path)
            self.assertFalse(res2.valid)
            self.assertIsNotNone(res2.math_mismatch)

            # 3. Clean push to unreachable port -> Cloud Preview Mode fallback + audit log
            good = te.VoucherDraft(
                voucher_type="Sales",
                date="14-12-2026",
                invoice_no="INV-901",
                party_name="Metro Hardware",
                item_name="Copper Wire",
                qty=20,
                unit="Nos",
                rate=450,
                amount=9000,
            )
            push_res = te.push_to_tally(
                good,
                company="TEST2",
                tally_url="http://127.0.0.1:59999",
                xml_out_path=xml_path,
                audit_path=audit_path,
            )
            self.assertEqual(push_res["tally_mode"], "cloud_preview")
            self.assertTrue(xml_path.exists())
            self.assertTrue(audit_path.exists())
            ET.fromstring(push_res["xml"])  # valid XML

            # 4. Duplicate invoice check blocks re-export
            res_dup = te.validate_voucher(good, audit_path=audit_path)
            self.assertFalse(res_dup.valid)
            self.assertIsNotNone(res_dup.duplicate_error)

    def test_adk_approval_gate_blocks_until_confirmed(self) -> None:
        ctx = FakeToolContext()
        ctx.state["approved"] = False
        ctx.state["voucher"] = te.VoucherDraft(
            voucher_type="Purchase",
            date="14-12-2026",
            invoice_no="GATE-001",
            party_name="Sharma Traders",
            item_name="Copper Wire 2mm",
            qty=10,
            unit="Boxes",
            rate=None,
            amount=12500,
            confidence_flags=["rate"],
        ).model_dump()

        # Blocked before approval
        blocked = agent.approve_and_push_tally("TEST2", ctx)
        self.assertTrue(blocked["blocked"])

        # Fix missing rate without approving yet -> still blocked
        r1 = agent.apply_voice_correction('{"rate": 1250}', False, ctx)
        self.assertTrue(r1["validation"]["valid"])
        self.assertFalse(r1["approved"])
        self.assertEqual(r1["fields_corrected"], 1)
        self.assertTrue(agent.approve_and_push_tally("TEST2", ctx)["blocked"])

        # Explicit approval unlocks gate
        r2 = agent.apply_voice_correction("{}", True, ctx)
        self.assertTrue(r2["approved"])

    def test_sample_pdfs_exist_and_readable(self) -> None:
        p1, p2 = sample_bills.ensure_sample_pdfs()
        self.assertTrue(p1.exists() and p1.stat().st_size > 500)
        self.assertTrue(p2.exists() and p2.stat().st_size > 500)

    def test_sync_masters_from_tally_xml(self) -> None:
        sample_xml = """<ENVELOPE><BODY><IMPORTDATA><REQUESTDESC><STATICVARIABLES>
        <SVCURRENTCOMPANY>MyRealCo</SVCURRENTCOMPANY></STATICVARIABLES></REQUESTDESC>
        <REQUESTDATA>
        <TALLYMESSAGE><UNIT NAME="Nos"><NAME>Nos</NAME><ORIGINALNAME>Numbers</ORIGINALNAME></UNIT></TALLYMESSAGE>
        <TALLYMESSAGE><LEDGER NAME="My Broker"><PARENT>Sundry Creditors</PARENT></LEDGER></TALLYMESSAGE>
        <TALLYMESSAGE><LEDGER NAME="Share Purchase"><PARENT>Purchase Accounts</PARENT></LEDGER></TALLYMESSAGE>
        <TALLYMESSAGE><STOCKITEM NAME="BEL"><BASEUNITS>Nos</BASEUNITS><PARTNO>INE263A01024</PARTNO></STOCKITEM></TALLYMESSAGE>
        </REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"""
        with tempfile.TemporaryDirectory() as tmp:
            out_json = Path(tmp) / "masters.json"
            summary = sync_masters.merge_into_masters_json(sample_xml.encode("utf-16"), masters_path=out_json)
            self.assertEqual(summary["company_name"], "MyRealCo")
            self.assertEqual(summary["party_ledgers"], 1)
            self.assertEqual(summary["stock_items"], 1)
            self.assertEqual(summary["trade_ledgers"]["Purchase"], "Share Purchase")

    def test_streamlit_app_renders_cleanly(self) -> None:
        from streamlit.testing.v1 import AppTest

        at = AppTest.from_file(str(APP_DIR / "app.py"), default_timeout=15)
        at.run()
        self.assertFalse(at.exception, f"App raised exception: {at.exception}")
        self.assertGreaterEqual(len(at.metric), 4)
        self.assertGreaterEqual(len(at.button), 3)

    def test_v1_multi_item_pdf_validation_and_xml(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            audit_path = tmp_dir / "audit_log.xlsx"
            xml_path = tmp_dir / "voucher.xml"

            multi = te.VoucherDraft(
                voucher_type="Purchase",
                date="14-12-2026",
                invoice_no="V1-MULTI-01",
                party_name="Sharma Traders",
                charges=180.0,
                amount=3680.0,
                items=[
                    te.LineItem(voucher_type="Purchase", hsn_sac="7318", item_name="Copper Wire", qty=10, unit="Kg", rate=150.0, amount=1500.0),
                    te.LineItem(voucher_type="Purchase", hsn_sac="7318", item_name="PVC Conduit", qty=20, unit="Nos", rate=50.0, amount=1000.0),
                    te.LineItem(voucher_type="Purchase", hsn_sac="7318", item_name="Steel Bolt", qty=10, unit="Nos", rate=100.0, amount=1000.0),
                ],
            )
            val = te.validate_voucher(multi, audit_path=audit_path, edu_mode=True)
            self.assertTrue(val.valid, f"Unexpected alerts: {val.alerts}")
            self.assertEqual(val.normalized_voucher.qty, 40.0)
            self.assertIsNone(val.normalized_voucher.rate)

            res = te.push_to_tally(
                val.normalized_voucher,
                company="TEST2",
                tally_url="http://127.0.0.1:59999",
                xml_out_path=xml_path,
                audit_path=audit_path,
            )
            root = ET.fromstring(res["xml"])
            inv_nodes = root.findall(".//ALLINVENTORYENTRIES.LIST")
            self.assertEqual(len(inv_nodes), 3)
            # 1 Purchase voucher + 1 Charges Journal voucher
            self.assertEqual(len(root.findall(".//VOUCHER")), 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)

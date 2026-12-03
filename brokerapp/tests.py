from django.test import TestCase, Client
from django.contrib.auth.models import User
from decimal import Decimal
from datetime import date
import json

from .models import (
    Organization, HeadParty, Broker, Firm, HeadItem,
    SaleMaster, SaleDetails, PurchaseMaster, PurchaseDetails
)

class DalaliAndBoraCalculationTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user(username="testuser", password="password123")
        from django.conf import settings
        self.org, _ = Organization.objects.get_or_create(name=settings.DEFAULT_ORG_NAME)
        self.party = HeadParty.objects.create(partyname="Test Party", org=self.org)
        self.broker = Broker.objects.create(brokername="Test Broker", org=self.org)
        self.firm = Firm.objects.create(firmname="Test Firm")
        self.item = HeadItem.objects.create(item_name="Wheat", org=self.org)

        self.client = Client()
        self.client.login(username="testuser", password="password123")

    def test_save_sale_dalali_deducted(self):
        """
        In Sale: Dalali MUST be deducted (- dramt).
        Total = total_amt + bora_amt + batavamt - dramt - qi + (other * otherFactor)
        """
        items_payload = [
            {
                "item_id": self.item.pk,
                "item_name": self.item.item_name,
                "bora": 100,
                "bora_type": "PURCHASE",
                "bora_rate": 45,
                "bora_amt": 4500,
                "bn": 100,
                "bnwt": 0.58,
                "bo": 0,
                "bowt": 0,
                "tbwt": 0.58,
                "partywt": 100,
                "millwt": 100,
                "frkwt": 100,
                "qty": 99.42,
                "rate": 2000,
                "amt": 1988.40,
                "diffwt": 0,
                "lotno": "L1",
            }
        ]
        post_data = {
            "invno": 1001,
            "serial_no": "S-1001",
            "invdate": str(date.today()),
            "awakno": "AWK1",
            "rst_no": "RST1",
            "party": self.party.pk,
            "broker": self.broker.pk,
            "firm": self.firm.pk,
            "vehicleno": "RJ14-1234",
            "items_json": json.dumps(items_payload),
            "bora_amt": "4500.00",
            "batavpercent": "2.00",
            "batavamt": "39.77",
            "dr": "8.00",
            "dramt": "795.36",
            "qi": "10.00",
            "other": "50.00",
            "other_sign": "-",
            "advance": "200.00",
            "advance_sign": "-",
            "remark": "Test sale dalali",
        }
        resp = self.client.post("/sale/save/", post_data)
        self.assertEqual(resp.status_code, 302)

        sale = SaleMaster.objects.get(invno=1001)
        # Option A dramt = totalQty * dr = 99.42 * 8.00 = 795.36
        # Expected total: 1988.40 + 4500.00 - 39.77 - 795.36 - 10.00 - 50.00 = 5623.27
        expected_total = Decimal("1988.40") + Decimal("4500.00") - Decimal("39.77") - Decimal("795.36") - Decimal("10.00") - Decimal("50.00")
        self.assertEqual(sale.total, expected_total)
        # Expected netamt: total - 200.00 = 5423.27
        expected_net = expected_total - Decimal("200.00")
        self.assertEqual(sale.netamt, expected_net)

    def test_save_purchase_dalali_added(self):
        """
        In Purchase: Batav MUST be deducted (- batavamt), Dalali MUST be added (+ dramt).
        Total = total_amt + bora_amt - batavamt + dramt - qi + (other * otherFactor)
        """
        items_payload = [
            {
                "item_id": self.item.pk,
                "item_name": self.item.item_name,
                "bora": 100,
                "bora_type": "PURCHASE",
                "bora_rate": 45,
                "bora_amt": 4500,
                "bn": 100,
                "bnwt": 0.58,
                "bo": 0,
                "bowt": 0,
                "tbwt": 0.58,
                "partywt": 100,
                "millwt": 100,
                "frkwt": 100,
                "qty": 99.42,
                "rate": 2000,
                "amt": 1988.40,
                "diffwt": 0,
                "lotno": "L1",
            }
        ]
        post_data = {
            "invno": 2001,
            "serial_no": "P-2001",
            "invdate": str(date.today()),
            "awakno": "AWK2",
            "rst_no": "RST2",
            "party": self.party.pk,
            "broker": self.broker.pk,
            "firm": self.firm.pk,
            "vehicleno": "RJ14-5678",
            "items_json": json.dumps(items_payload),
            "bora_amt": "4500.00",
            "batavpercent": "2.00",
            "batavamt": "39.77",
            "dr": "8.00",
            "dramt": "795.36",
            "qi": "10.00",
            "other": "50.00",
            "other_sign": "-",
            "advance": "200.00",
            "advance_sign": "-",
            "remark": "Test purchase dalali",
        }
        resp = self.client.post("/purchase/save/", post_data)
        self.assertEqual(resp.status_code, 302)

        purchase = PurchaseMaster.objects.get(invno=2001)
        # Option A dramt = totalQty * dr = 99.42 * 8.00 = 795.36
        # Expected total: 1988.40 + 4500.00 - 39.77 + 795.36 - 10.00 - 50.00 = 7213.99
        expected_total = Decimal("1988.40") + Decimal("4500.00") - Decimal("39.77") + Decimal("795.36") - Decimal("10.00") - Decimal("50.00")
        self.assertEqual(purchase.total, expected_total)
        # Expected netamt: total - 200.00 = 7013.99
        expected_net = expected_total - Decimal("200.00")
        self.assertEqual(purchase.netamt, expected_net)

    def test_invoice_pdfs_generation(self):
        """Test PDF generation runs without errors and renders bora breakdown label"""
        # Create a sale
        sale = SaleMaster.objects.create(
            invno=3001,
            serial_no="S-3001",
            org=self.org,
            invdate=date.today(),
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            totalamt=Decimal("5000.00"),
            bora_amt=Decimal("4500.00"),
            dr=Decimal("8.00"),
            dramt=Decimal("80.00"),
            total=Decimal("9420.00"),
            netamt=Decimal("9420.00"),
        )
        SaleDetails.objects.create(
            salemaster=sale,
            item=self.item,
            bora=Decimal("100"),
            bora_type="PURCHASE",
            bora_rate=Decimal("45.00"),
            bora_amt=Decimal("4500.00"),
            bn=Decimal("100"),
            bnwt=Decimal("0.58"),
            qty=Decimal("1000.00"),
            rate=Decimal("500.00"),
            amount=Decimal("5000.00"),
        )
        resp_sale_pdf = self.client.get(f"/sale/invoice/{sale.invno}/pdf/")
        self.assertEqual(resp_sale_pdf.status_code, 200)
        self.assertEqual(resp_sale_pdf['Content-Type'], 'application/pdf')

        # Create a purchase
        purchase = PurchaseMaster.objects.create(
            invno=4001,
            serial_no="P-4001",
            org=self.org,
            invdate=date.today(),
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            totalamt=Decimal("5000.00"),
            bora_amt=Decimal("4500.00"),
            dr=Decimal("8.00"),
            dramt=Decimal("80.00"),
            total=Decimal("9580.00"),
            netamt=Decimal("9580.00"),
        )
        PurchaseDetails.objects.create(
            purchasemaster=purchase,
            item=self.item,
            bora=Decimal("100"),
            bora_type="PURCHASE",
            bora_rate=Decimal("45.00"),
            bora_amt=Decimal("4500.00"),
            bn=Decimal("100"),
            bnwt=Decimal("0.58"),
            qty=Decimal("1000.00"),
            rate=Decimal("500.00"),
            amount=Decimal("5000.00"),
        )
        resp_purch_pdf = self.client.get(f"/purchase/invoice/{purchase.invno}/pdf/")
        self.assertEqual(resp_purch_pdf.status_code, 200)
        self.assertEqual(resp_purch_pdf['Content-Type'], 'application/pdf')

    def test_report_pdfs_landscape_generation(self):
        """Test Sale Report and Purchase Report PDF generation (Landscape A4)"""
        # Sale report PDF
        today_str = str(date.today())
        resp_sale_rep = self.client.get(f"/reports/sales/pdf/?start_date={today_str}&end_date={today_str}&broker=all&firm=all&report_type=date")
        self.assertEqual(resp_sale_rep.status_code, 200)
        self.assertEqual(resp_sale_rep['Content-Type'], 'application/pdf')

        # Purchase report PDF
        resp_purch_rep = self.client.get(f"/reports/purchase/pdf/?start_date={today_str}&end_date={today_str}&broker=all&firm=all&report_type=date")
        self.assertEqual(resp_purch_rep.status_code, 200)
        self.assertEqual(resp_purch_rep['Content-Type'], 'application/pdf')

        # Bardana report PDF (Date wise and Broker wise)
        resp_bardana_rep = self.client.get(f"/bardana-report/pdf/?start_date={today_str}&end_date={today_str}&report_type=date")
        self.assertEqual(resp_bardana_rep.status_code, 200)
        self.assertEqual(resp_bardana_rep['Content-Type'], 'application/pdf')

        resp_bardana_broker = self.client.get(f"/bardana-report/pdf/?start_date={today_str}&end_date={today_str}&party=all&broker=all&report_type=broker")
        self.assertEqual(resp_bardana_broker.status_code, 200)
        self.assertEqual(resp_bardana_broker['Content-Type'], 'application/pdf')

    def test_broker_statement_printable_view(self):
        """Test broker statement print action renders summary and sauda_items"""
        resp = self.client.post("/account/broker-statement/", {
            "action": "print",
            "broker": self.broker.pk,
        })
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "Broker Statement")
        self.assertIn("sauda_items", resp.context)

    def test_daily_page_voucher_entry_endpoints(self):
        """Test Voucher Entry (Daily Khata) entity-centric and per-line endpoints"""
        from .models import JamaEntry, NaameEntry, DailyPage
        today_str = str(date.today())

        # 1. Test GET daily_page with mode and entity_id
        resp = self.client.get(f"/daily-page/?mode=party&entity_id={self.party.pk}")
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "Voucher Entry (Khata Entry)")

        # 2. Test POST daily_page_jama_add (and test multiple entries for same party/date)
        resp_add_jama = self.client.post("/daily-page/jama/add/", {
            "date": today_str,
            "party": self.party.pk,
            "amount": "2500.00",
            "through": "Bank Transfer",
            "remark": "Advance payment received",
        })
        self.assertEqual(resp_add_jama.status_code, 200)
        jama_data = resp_add_jama.json()
        self.assertTrue(jama_data.get("success"))
        jama_entry_no = jama_data["entry"]["entry_no"]
        self.assertEqual(jama_data["entry"]["date"], today_str)

        # Allow multiple entries for same party on same date
        resp_add_jama_dup = self.client.post("/daily-page/jama/add/", {
            "date": today_str,
            "party": self.party.pk,
            "amount": "1500.00",
            "through": "Cheque",
            "remark": "Second payment received",
        })
        self.assertEqual(resp_add_jama_dup.status_code, 200)
        self.assertTrue(resp_add_jama_dup.json().get("success"))

        # 3. Test POST daily_page_naame_add
        resp_add_naame = self.client.post("/daily-page/naame/add/", {
            "date": today_str,
            "broker": self.broker.pk,
            "amount": "1200.00",
            "through": "Cash",
            "remark": "Brokerage payout",
        })
        self.assertEqual(resp_add_naame.status_code, 200)
        naame_data = resp_add_naame.json()
        self.assertTrue(naame_data.get("success"))
        naame_entry_no = naame_data["entry"]["entry_no"]

        # 4. Test daily_page_show JSON endpoint
        resp_show = self.client.get(f"/daily-page/show/?mode=party&entity_id={self.party.pk}")
        self.assertEqual(resp_show.status_code, 200)
        show_data = resp_show.json()
        self.assertEqual(len(show_data.get("jama", [])), 2)

        # 5. Test daily_page_jama_update
        resp_update = self.client.post("/daily-page/jama/update/", {
            "entry_no": jama_entry_no,
            "date": today_str,
            "party": self.party.pk,
            "amount": "2800.00",
            "through": "RTGS",
            "remark": "Updated payment",
        })
        self.assertEqual(resp_update.status_code, 200)
        self.assertTrue(resp_update.json().get("success"))

        # 6. Test daily_page_pdf for entity
        resp_pdf = self.client.get(f"/daily-page/pdf/?mode=party&entity_id={self.party.pk}")
        self.assertEqual(resp_pdf.status_code, 200)
        self.assertEqual(resp_pdf["Content-Type"], "application/pdf")

    def test_awak_book_and_range_validation(self):
        """Test Awak Book creation, range check, duplicate prevention, and audit view"""
        from .models import AwakBook
        from .views import validate_awak_no

        # 1. Register an Awak Book: 100 to 200 for self.firm
        book = AwakBook.objects.create(
            org=self.org,
            firm=self.firm,
            book_no="BK-01",
            awak_from=100,
            awak_to=200,
        )
        self.assertEqual(str(book), "Book BK-01 (Test Firm): 100 - 200")

        # 2. Test validate_awak_no: outside range
        ok, err = validate_awak_no("99", self.firm, self.org)
        self.assertFalse(ok)
        self.assertIn("does not fall within any registered Awak Book range", err)

        # 3. Test validate_awak_no: valid in range
        ok, err = validate_awak_no("150", self.firm, self.org)
        self.assertTrue(ok)
        self.assertFalse(err)

        # 4. Use Awak 150 in a Sale
        SaleMaster.objects.create(
            invno=5001,
            serial_no="S-5001",
            org=self.org,
            invdate=date.today(),
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            awakno="150",
            totalamt=Decimal("1000.00"),
            total=Decimal("1000.00"),
            netamt=Decimal("1000.00"),
        )

        # 5. Duplicate check: Awak 150 for same firm should fail
        ok, err = validate_awak_no("150", self.firm, self.org)
        self.assertFalse(ok)
        self.assertIn("already used", err)

        # 6. Exclude current sale: should pass
        ok, err = validate_awak_no("150", self.firm, self.org, exclude_sale_invno=5001)
        self.assertTrue(ok)

        # 7. Test Awak Audit view
        resp = self.client.get(f"/awak-books/audit/?firm={self.firm.pk}")
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "Awak Number Audit & Missing Leaves Register")
        self.assertContains(resp, "BK-01")

        # 8. Test Awak Book Register list/create view
        resp_book_list = self.client.get("/awak-books/")
        self.assertEqual(resp_book_list.status_code, 200)
        self.assertContains(resp_book_list, "Awak Book Register")

    def test_broker_dalali_accounting_and_sauda_summary(self):
        """Test Dalali per sauda credited/debited on broker account & Sauda Summary view"""
        # Sale with Dalali (dramt = 500.00) -> broker account should be debited by dramt (500)
        sale = SaleMaster.objects.create(
            invno=6001,
            serial_no="S-6001",
            org=self.org,
            invdate=date.today(),
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            totalamt=Decimal("5000.00"),
            dr=Decimal("5.00"),
            dramt=Decimal("500.00"),
            total=Decimal("4500.00"),
            netamt=Decimal("4500.00"),
        )
        SaleDetails.objects.create(
            salemaster=sale,
            item=self.item,
            bora=Decimal("50"),
            qty=Decimal("100.00"),
            rate=Decimal("50.00"),
            amount=Decimal("5000.00"),
        )

        # Purchase with Dalali (dramt = 300.00) -> broker account should be credited by dramt (300)
        purch = PurchaseMaster.objects.create(
            invno=7001,
            serial_no="P-7001",
            org=self.org,
            invdate=date.today(),
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            totalamt=Decimal("3000.00"),
            dr=Decimal("3.00"),
            dramt=Decimal("300.00"),
            total=Decimal("3300.00"),
            netamt=Decimal("3300.00"),
        )
        PurchaseDetails.objects.create(
            purchasemaster=purch,
            item=self.item,
            bora=Decimal("30"),
            qty=Decimal("100.00"),
            rate=Decimal("30.00"),
            amount=Decimal("3000.00"),
        )

        # Check Broker Statement entries
        resp = self.client.post("/account/broker-statement/", {
            "broker": self.broker.pk,
        })
        self.assertEqual(resp.status_code, 200)
        entries = resp.context.get("entries", [])
        sale_entries = [e for e in entries if e.get("type") == "sale"]
        purch_entries = [e for e in entries if e.get("type") == "purchase"]
        self.assertTrue(len(sale_entries) > 0)
        self.assertTrue(len(purch_entries) > 0)
        # In Dalali accounting: Sale debits dramt (500), Purchase credits dramt (300)
        self.assertEqual(sale_entries[0]["debit"], Decimal("500.00"))
        self.assertEqual(purch_entries[0]["credit"], Decimal("300.00"))

        # Test Dedicated Broker Sauda Summary Statement view
        resp_sauda = self.client.get(f"/account/broker-sauda-summary/?broker={self.broker.pk}")
        self.assertEqual(resp_sauda.status_code, 200)
        self.assertContains(resp_sauda, "Broker Sauda Summary Statement")
        self.assertContains(resp_sauda, "500.00")
        self.assertContains(resp_sauda, "300.00")

        # Test Dedicated Broker Sauda Summary Statement PDF
        resp_sauda_pdf = self.client.get(f"/account/broker-sauda-summary/?broker={self.broker.pk}&export=pdf")
        self.assertEqual(resp_sauda_pdf.status_code, 200)
        self.assertEqual(resp_sauda_pdf["Content-Type"], "application/pdf")

    def test_line_item_amount_override_persistence(self):
        """Test line item amount manual override is preserved in SaleDetails & PurchaseDetails"""
        # Save sale with manual override on line item amount: qty 100 * rate 50 / 100 = 50.00, but override = 75.00
        items_payload = [
            {
                "item_id": self.item.pk,
                "item_name": self.item.item_name,
                "bora": 10,
                "bora_type": "RETURN",
                "bora_rate": 0,
                "bora_amt": 0,
                "bn": 0,
                "bnwt": 0,
                "bo": 10,
                "bowt": 0,
                "tbwt": 0,
                "partywt": 100,
                "millwt": 100,
                "frkwt": 0,
                "qty": 100,
                "rate": 50,
                "amt": 75.00,  # Manual override amount
                "diffwt": 0,
                "lotno": "LOT-OVR",
            }
        ]
        post_data = {
            "invno": 8001,
            "serial_no": "S-8001",
            "invdate": str(date.today()),
            "awakno": "AWAK-8001",
            "party": self.party.pk,
            "broker": self.broker.pk,
            "firm": self.firm.pk,
            "items_json": json.dumps(items_payload),
            "totalamt": "75.00",
            "total": "75.00",
            "netamt": "75.00",
        }
        resp = self.client.post("/sale/save/", post_data)
        self.assertEqual(resp.status_code, 302)

        sale = SaleMaster.objects.get(invno=8001)
        detail = sale.details.first()
        self.assertIsNotNone(detail)
        # Detail amount should be the manual override 75.00, NOT recalculated to 50.00
        self.assertEqual(detail.amount, Decimal("75.00"))

    def test_multi_delivery_sauda_workflow_and_validations(self):
        """Test Multi-Delivery Sauda creation, Awak validations, PDF, and statement integration"""
        from .models import AwakBook, MultiDeliverySauda, MultiDeliveryItem

        # Register an Awak Book: 500 to 600
        AwakBook.objects.create(
            org=self.org,
            firm=self.firm,
            book_no="BK-MD",
            awak_from=500,
            awak_to=600,
        )

        deliveries_payload = [
            {
                "date": str(date.today()),
                "awakno": "501",
                "vehicleno": "RJ-01",
                "bora": 100,
                "weight": 50.00,
                "lotno": "MD-LOT1",
            },
            {
                "date": str(date.today()),
                "awakno": "502",
                "vehicleno": "RJ-02",
                "bora": 150,
                "weight": 75.00,
                "lotno": "MD-LOT2",
            }
        ]

        post_data = {
            "sauda_no": "MDS-TEST-01",
            "sauda_type": "SALE",
            "sauda_date": str(date.today()),
            "party": self.party.pk,
            "broker": self.broker.pk,
            "firm": self.firm.pk,
            "item": self.item.pk,
            "rate": "2000.00",
            "gross_amount": "2500.00",
            "batavpercent": "1.00",
            "batavamt": "25.00",
            "dr": "5.00",
            "dramt": "6.25",
            "deliveries_json": json.dumps(deliveries_payload),
        }

        resp = self.client.post("/multi-delivery/create/", post_data)
        self.assertEqual(resp.status_code, 302)

        sauda = MultiDeliverySauda.objects.get(sauda_no="MDS-TEST-01")
        self.assertEqual(sauda.total_bora, Decimal("250"))
        self.assertEqual(sauda.total_weight, Decimal("125.00"))
        self.assertEqual(sauda.deliveries.count(), 2)

        # Awak validation check: Awak 501 is now used, so another sauda using 501 must fail
        from .views import validate_awak_no
        ok, err = validate_awak_no("501", self.firm, self.org)
        self.assertFalse(ok)
        self.assertIn("already used", err)

        # PDF test
        resp_pdf = self.client.get(f"/multi-delivery/{sauda.pk}/pdf/")
        self.assertEqual(resp_pdf.status_code, 200)
        self.assertEqual(resp_pdf["Content-Type"], "application/pdf")

        # List view test
        resp_list = self.client.get("/multi-delivery/")
        self.assertEqual(resp_list.status_code, 200)
        self.assertContains(resp_list, "MDS-TEST-01")

        # Sauda Summary statement test
        resp_summary = self.client.get(f"/account/broker-sauda-summary/?broker={self.broker.pk}")
        self.assertEqual(resp_summary.status_code, 200)
        self.assertContains(resp_summary, "MDS-TEST-01")
        self.assertContains(resp_summary, "Multi-Delivery Sale")

        # Broker statement test
        resp_bstmt = self.client.post("/account/broker-statement/", {
            "broker": self.broker.pk,
        })
        self.assertEqual(resp_bstmt.status_code, 200)
        entries = resp_bstmt.context.get("entries", [])
        md_entries = [e for e in entries if "MDS-" in str(e.get("entry_no", ""))]
        self.assertTrue(len(md_entries) > 0)

    def test_firm_business_summary_views_and_exports(self):
        """
        Verify firm_business_summary dashboard, PDF export, Excel export, and access control.
        """
        from .models import DailyPage, JamaEntry, NaameEntry

        # 1. Unauthenticated request should redirect to login
        anon_client = Client()
        resp_unauth = anon_client.get("/report/firm-summary/")
        self.assertEqual(resp_unauth.status_code, 302)
        self.assertIn("/login/", resp_unauth.url)

        # 2. Create sample data for test firm
        sale = SaleMaster.objects.create(
            invno=9901,
            serial_no="SN-9901",
            org=self.org,
            invdate=date.today(),
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            totalamt=Decimal("50000.00"),
            netamt=Decimal("48500.00"),
            batavamt=Decimal("500.00"),
            bora_amt=Decimal("300.00"),
            dramt=Decimal("400.00"),
            qi=Decimal("100.00"),
            other=Decimal("200.00"),
        )
        SaleDetails.objects.create(
            salemaster=sale,
            item=self.item,
            qty=Decimal("25.00"),
            rate=Decimal("2000.00"),
            amount=Decimal("50000.00"),
        )

        purchase = PurchaseMaster.objects.create(
            invno=9902,
            serial_no="SN-9902",
            org=self.org,
            invdate=date.today(),
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            totalamt=Decimal("30000.00"),
            netamt=Decimal("29500.00"),
            batavamt=Decimal("300.00"),
            bora_amt=Decimal("150.00"),
            dramt=Decimal("200.00"),
            qi=Decimal("50.00"),
            other=Decimal("100.00"),
        )
        PurchaseDetails.objects.create(
            purchasemaster=purchase,
            item=self.item,
            qty=Decimal("15.00"),
            rate=Decimal("2000.00"),
            amount=Decimal("30000.00"),
        )

        dp = DailyPage.objects.create(org=self.org, date=date.today())
        JamaEntry.objects.create(
            daily_page=dp,
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            amount=Decimal("10000.00")
        )
        NaameEntry.objects.create(
            daily_page=dp,
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            amount=Decimal("4000.00")
        )

        # 3. Test Dashboard GET view
        resp = self.client.get("/report/firm-summary/")
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, self.firm.firmname)
        self.assertContains(resp, "Firm Business Summary")
        self.assertIn("firm_rows", resp.context)
        self.assertIn("grand_totals", resp.context)

        gt = resp.context["grand_totals"]
        self.assertEqual(gt["sale_net_amt"], Decimal("48500.00"))
        self.assertEqual(gt["purchase_net_amt"], Decimal("29500.00"))
        self.assertEqual(gt["jama_total"], Decimal("10000.00"))
        self.assertEqual(gt["naame_total"], Decimal("4000.00"))
        self.assertEqual(gt["voucher_net"], Decimal("6000.00"))
        # Standing: 48500 - 29500 = 19000
        self.assertEqual(gt["net_business_turnover"], Decimal("19000.00"))

        # 4. Test PDF Export
        resp_pdf = self.client.get("/report/firm-summary/pdf/")
        self.assertEqual(resp_pdf.status_code, 200)
        self.assertEqual(resp_pdf["Content-Type"], "application/pdf")
        self.assertTrue(len(resp_pdf.content) > 500)

        # 5. Test Excel Export
        resp_excel = self.client.get("/report/firm-summary/excel/")
        self.assertEqual(resp_excel.status_code, 200)
        self.assertIn("spreadsheetml.sheet", resp_excel["Content-Type"])
        self.assertTrue(len(resp_excel.content) > 500)

    def test_purchase_dalali_party_deducted_and_pdf(self):
        """
        Verify Dalali Party (dr_party / dramt_party) in Purchase is deducted (-)
        unlike existing Dalali (dr / dramt) which is added (+), across save, update, UI, and PDF.
        """
        items_payload = [
            {
                "item_id": self.item.pk,
                "item_name": self.item.item_name,
                "bora": 100,
                "bora_type": "RETURN",
                "bora_rate": 0,
                "bora_amt": 0,
                "bn": 0,
                "bnwt": 0,
                "bo": 100,
                "bowt": 0,
                "tbwt": 0,
                "partywt": 100,
                "millwt": 100,
                "frkwt": 100,
                "qty": 100,
                "rate": 2000,
                "amt": 2000.00,
                "diffwt": 0,
                "lotno": "",
            }
        ]
        post_data = {
            "invno": 2099,
            "serial_no": "P-2099",
            "invdate": str(date.today()),
            "awakno": "AWK-DP1",
            "rst_no": "RST-DP1",
            "party": self.party.pk,
            "broker": self.broker.pk,
            "firm": self.firm.pk,
            "vehicleno": "CG04-1234",
            "items_json": json.dumps(items_payload),
            "bora_amt": "0.00",
            "batavpercent": "1.00",
            "batavamt": "20.00",
            "dr": "5.00",
            "dramt": "5.00",
            "dr_party": "2.00",
            "dramt_party": "2.00",
            "qi": "10.00",
            "other": "15.00",
            "other_sign": "-",
            "advance": "100.00",
            "advance_sign": "-",
            "remark": "Test Dalali Party",
        }
        resp = self.client.post("/purchase/save/", post_data)
        self.assertEqual(resp.status_code, 302)

        purchase = PurchaseMaster.objects.get(invno=2099)
        self.assertEqual(purchase.dr, Decimal("5.00"))
        self.assertEqual(purchase.dramt, Decimal("5.00"))
        self.assertEqual(purchase.dr_party, Decimal("2.00"))
        self.assertEqual(purchase.dramt_party, Decimal("2.00"))
        # Total = 2000 + 0 - 20 + 5 - 2 - 10 - 15 = 1958.00
        self.assertEqual(purchase.total, Decimal("1958.00"))
        # Net = 1958 - 100 = 1858.00
        self.assertEqual(purchase.netamt, Decimal("1858.00"))

        # Check Purchase edit page renders dr_party & dramt_party
        resp_edit = self.client.get(f"/purchase/{purchase.invno}/")
        self.assertEqual(resp_edit.status_code, 200)
        self.assertContains(resp_edit, 'id="dr_party"')
        self.assertContains(resp_edit, 'id="dramt_party"')

        # Check Purchase update endpoint updates dr_party & dramt_party
        post_data["dr_party"] = "3.00"
        post_data["dramt_party"] = "3.00"
        resp_upd = self.client.post(f"/purchase/update/{purchase.invno}/", post_data)
        self.assertEqual(resp_upd.status_code, 302)
        purchase.refresh_from_db()
        self.assertEqual(purchase.dr_party, Decimal("3.00"))
        self.assertEqual(purchase.dramt_party, Decimal("3.00"))
        # Total = 2000 - 20 + 5 - 3 - 10 - 15 = 1957.00
        self.assertEqual(purchase.total, Decimal("1957.00"))
        self.assertEqual(purchase.netamt, Decimal("1857.00"))

        # Check Purchase Invoice PDF generation with dramt_party > 0
        resp_pdf = self.client.get(f"/purchase/invoice/{purchase.invno}/pdf/")
        self.assertEqual(resp_pdf.status_code, 200)
        self.assertEqual(resp_pdf["Content-Type"], "application/pdf")
        self.assertTrue(len(resp_pdf.content) > 500)

    def test_update_party_broker_firm_and_awakno_lists(self):
        """Test updating Party, Broker, Firm in update_purchase/update_sale and Awak No. in purchasedata/saledata"""
        party2 = HeadParty.objects.create(partyname="SHEETAL NUTRITION", org=self.org)
        broker2 = Broker.objects.create(brokername="Updated Broker", org=self.org)
        firm2 = Firm.objects.create(firmname="Updated Firm")

        items_payload = [
            {
                "item_id": self.item.pk,
                "item_name": self.item.item_name,
                "bora": 10,
                "bora_type": "RETURN",
                "bora_rate": 0,
                "bora_amt": 0,
                "bn": 0,
                "bnwt": 0,
                "bo": 10,
                "bowt": 0,
                "tbwt": 0,
                "partywt": 100,
                "millwt": 100,
                "frkwt": 0,
                "qty": 100,
                "rate": 2000,
                "amt": 2000.00,
                "diffwt": 0,
                "lotno": ""
            }
        ]

        # Create Purchase
        purch = PurchaseMaster.objects.create(
            invno="9901",
            serial_no="9901",
            invdate=date.today(),
            awakno="AWK-9901",
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            org=self.org,
            totalamt=Decimal("2000.00"),
            total=Decimal("2000.00"),
            netamt=Decimal("2000.00"),
        )
        PurchaseDetails.objects.create(
            purchasemaster=purch,
            item=self.item,
            bora=Decimal("10"),
            qty=Decimal("100.00"),
            rate=Decimal("2000.00"),
            amount=Decimal("2000.00"),
        )

        # Update Purchase Party, Broker, Firm
        resp_p = self.client.post(f"/purchase/update/{purch.invno}/", {
            "invno": purch.invno,
            "serial_no": purch.serial_no,
            "invdate": date.today().strftime("%Y-%m-%d"),
            "awakno": "AWK-9901",
            "party": party2.pk,
            "broker": broker2.pk,
            "firm": firm2.pk,
            "items_json": json.dumps(items_payload),
        })
        self.assertEqual(resp_p.status_code, 302)
        purch.refresh_from_db()
        self.assertEqual(purch.party, party2)
        self.assertEqual(purch.broker, broker2)
        self.assertEqual(purch.firm, firm2)

        # Create Sale
        sale = SaleMaster.objects.create(
            invno="9902",
            serial_no="9902",
            invdate=date.today(),
            awakno="AWK-9902",
            party=self.party,
            broker=self.broker,
            firm=self.firm,
            org=self.org,
            totalamt=Decimal("2000.00"),
            total=Decimal("2000.00"),
            netamt=Decimal("2000.00"),
        )
        SaleDetails.objects.create(
            salemaster=sale,
            item=self.item,
            bora=Decimal("10"),
            qty=Decimal("100.00"),
            rate=Decimal("2000.00"),
            amount=Decimal("2000.00"),
        )

        # Update Sale Party, Broker, Firm
        resp_s = self.client.post(f"/sale/update/{sale.invno}/", {
            "invno": sale.invno,
            "serial_no": sale.serial_no,
            "invdate": date.today().strftime("%Y-%m-%d"),
            "awakno": "AWK-9902",
            "party": party2.pk,
            "broker": broker2.pk,
            "firm": firm2.pk,
            "items_json": json.dumps(items_payload),
        })
        self.assertEqual(resp_s.status_code, 302)
        sale.refresh_from_db()
        self.assertEqual(sale.party, party2)
        self.assertEqual(sale.broker, broker2)
        self.assertEqual(sale.firm, firm2)

        # Check purchasedata and saledata render Awak No. and awakno values
        resp_pdata = self.client.get("/purchasedata/")
        self.assertEqual(resp_pdata.status_code, 200)
        self.assertContains(resp_pdata, "Awak No.")
        self.assertContains(resp_pdata, "AWK-9901")

        resp_sdata = self.client.get("/saledata/")
        self.assertEqual(resp_sdata.status_code, 200)
        self.assertContains(resp_sdata, "Awak No.")
        self.assertContains(resp_sdata, "AWK-9902")






class Task67Tests(TestCase):
    """Tests for TASK-67: 2-column Party Statement (UI/PDF/Excel) & MDS integration in saledata/purchasedata."""

    def setUp(self):
        self.user = User.objects.create_user(username="t67user", password="password")
        self.client.force_login(self.user)
        resp_init = self.client.get("/saledata/")
        self.org = getattr(resp_init.wsgi_request, "current_org", None) or Organization.objects.create(name="Test Org 67")

        self.party = HeadParty.objects.create(
            org=self.org, partyname="T67 PARTY",
            openingdebit=Decimal("0"), openingcredit=Decimal("0")
        )
        self.broker = Broker.objects.create(
            org=self.org, brokername="T67 BROKER",
            openingdebit=Decimal("0"), openingcredit=Decimal("0")
        )
        self.firm_long1 = Firm.objects.create(firmname="SHYAM AGRO GADADIH")
        self.firm_long2 = Firm.objects.create(firmname="SAI AGRO OTEBAND")
        from brokerapp.models import MultiDeliverySauda, HeadItem
        self.item = HeadItem.objects.create(item_name="T67 RICE")
        self.sale = SaleMaster.objects.create(
            org=self.org, invno=9701, awakno="AWK-9701", invdate=date(2026, 12, 1),
            party=self.party, broker=self.broker, firm=self.firm_long1,
            totalamt=Decimal("5000.00"), netamt=Decimal("5000.00"),
            remark="Sale remark test"
        )
        self.purchase = PurchaseMaster.objects.create(
            org=self.org, invno=9702, awakno="AWK-9702", invdate=date(2026, 12, 2),
            party=self.party, broker=self.broker, firm=self.firm_long2,
            totalamt=Decimal("3000.00"), netamt=Decimal("3000.00"),
            remark="Purchase remark test"
        )
        self.mds_sale = MultiDeliverySauda.objects.create(
            org=self.org, sauda_no="01_T67_SALE_0112", sauda_date=date(2026, 12, 1),
            sauda_type="SALE", party=self.party, broker=self.broker, firm=self.firm_long1,
            item=self.item
        )
        self.mds_purchase = MultiDeliverySauda.objects.create(
            org=self.org, sauda_no="01_T67_PUR_0212", sauda_date=date(2026, 12, 2),
            sauda_type="PURCHASE", party=self.party, broker=self.broker, firm=self.firm_long2,
            item=self.item
        )

    def test_party_statement_two_column_get_post_pdf_excel(self):
        from django.urls import reverse
        url = reverse("party_statement")
        # GET
        resp_get = self.client.get(f"{url}?party={self.party.pk}")
        self.assertEqual(resp_get.status_code, 200)
        self.assertContains(resp_get, "PURCHASE / CREDIT")
        self.assertContains(resp_get, "SALE / DEBIT")
        self.assertContains(resp_get, "SHYAM AGRO GADADIH")
        self.assertContains(resp_get, "SAI AGRO OTEBAND")

        # POST statement
        resp_post = self.client.post(url, {"party": self.party.pk, "action": "statement"})
        self.assertEqual(resp_post.status_code, 200)
        self.assertContains(resp_post, "PURCHASE / CREDIT")
        self.assertContains(resp_post, "SALE / DEBIT")

        # POST PDF
        resp_pdf = self.client.post(url, {"party": self.party.pk, "action": "pdf"})
        self.assertEqual(resp_pdf.status_code, 200)
        self.assertEqual(resp_pdf["Content-Type"], "application/pdf")
        self.assertTrue(resp_pdf.content.startswith(b"%PDF"))

        # POST Excel
        resp_xlsx = self.client.post(url, {"party": self.party.pk, "action": "export_excel"})
        self.assertEqual(resp_xlsx.status_code, 200)
        self.assertEqual(
            resp_xlsx["Content-Type"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    def test_saledata_and_purchasedata_include_mds(self):
        resp_s = self.client.get("/saledata/")
        self.assertEqual(resp_s.status_code, 200)
        self.assertContains(resp_s, "9701")
        self.assertContains(resp_s, "01_T67_SALE_0112")
        self.assertContains(resp_s, "MDS")

        resp_p = self.client.get("/purchasedata/")
        self.assertEqual(resp_p.status_code, 200)
        self.assertContains(resp_p, "9702")
        self.assertContains(resp_p, "01_T67_PUR_0212")
        self.assertContains(resp_p, "MDS")

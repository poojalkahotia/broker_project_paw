# invapp/views/party_views.py

from django.shortcuts import render, get_object_or_404, redirect
from brokerapp.forms import PartyForm, BrokerForm, ItemForm, FirmForm, AwakBookForm 
from brokerapp.models import HeadParty, Broker, HeadItem ,SaleMaster, SaleDetails ,PurchaseMaster, PurchaseDetails, DailyPage, JamaEntry, NaameEntry, Firm, AwakBook, MultiDeliverySauda, MultiDeliveryItem
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db import transaction
from django.db.models import Max
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from django.http import JsonResponse
import json
from django.views.decorators.http import require_POST, require_GET
from django.views.decorators.csrf import csrf_exempt
from num2words import num2words
from django.utils import timezone
from django.db.models import Sum, Prefetch, F, FloatField, ExpressionWrapper, Q, Count, Max
from django.utils.dateparse import parse_date
from django.http import HttpResponse
from django.db.models import ProtectedError
from io import BytesIO
from fpdf import FPDF
from django.views.generic import TemplateView
from .forms import AllPartyBalanceForm
from django.urls import reverse
from urllib.parse import quote
import io
from decimal import Decimal, InvalidOperation
from django.core.mail import send_mail
from django.core.mail import EmailMessage

from django.conf import settings


try:
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
except Exception:
    Workbook = None
    get_column_letter = None

class PDF(FPDF):
    def header(self):
        self.set_font("Arial", "B", 14)
        self.cell(0, 10, "Daily Report", ln=1, align="C")
        self.ln(5)

    def table_side(self, title, entries, total, x_pos, max_rows):
        """Side table banane ke liye"""
        start_y = self.get_y()
        self.set_xy(x_pos, start_y)
        self.set_font("Arial", "B", 12)
        self.cell(90, 10, title, ln=1, align="L")

        # header
        self.set_x(x_pos)
        self.set_font("Arial", "B", 10)
        self.cell(20, 8, "No", 1, 0, "C")
        self.cell(40, 8, "Party", 1, 0, "C")
        self.cell(30, 8, "Amount", 1, 1, "C")

        # rows
        self.set_font("Arial", "", 10)
        for e in entries:
            self.set_x(x_pos)
            self.cell(20, 8, str(e.entry_no), 1, 0, "C")
            self.cell(40, 8, e.party.partyname, 1, 0)
            self.cell(30, 8, f"{e.amount:.2f}", 1, 1, "R")

        # padding blank rows
        extra_rows = max_rows - len(entries)
        for _ in range(extra_rows):
            self.set_x(x_pos)
            self.cell(20, 8, "", 1, 0, "C")
            self.cell(40, 8, "", 1, 0)
            self.cell(30, 8, "", 1, 1, "R")

        # total row
        self.set_x(x_pos)
        self.set_font("Arial", "B", 10)
        self.cell(60, 8, "Total", 1, 0, "R")
        self.cell(30, 8, f"{total:.2f}", 1, 1, "R")



# -----------------------
# Helpers
# -----------------------
def get_unicode_pdf(orientation="P", unit="mm", format="A4"):
    from fpdf import FPDF
    from django.conf import settings
    import os
    pdf = FPDF(orientation=orientation, unit=unit, format=format)
    fonts_dir = os.path.join(settings.BASE_DIR, 'brokerapp', 'static', 'fonts')
    arial_path = os.path.join(fonts_dir, 'Arial.ttf')
    arial_b_path = os.path.join(fonts_dir, 'Arial-Bold.ttf')
    deva_path = os.path.join(fonts_dir, 'NotoSansDevanagari-Regular.ttf')

    # Register CustomArial for full Latin/English/Digits rendering
    if os.path.exists(arial_path):
        try:
            pdf.add_font('CustomArial', '', arial_path)
            if os.path.exists(arial_b_path):
                pdf.add_font('CustomArial', 'B', arial_b_path)
            else:
                pdf.add_font('CustomArial', 'B', arial_path)
            pdf.add_font('CustomArial', 'I', arial_path)
            pdf.add_font('CustomArial', 'BI', arial_path)
            pdf.set_font('CustomArial', '', 9)
            pdf.default_font_name = 'CustomArial'
        except Exception:
            pdf.set_font('Helvetica', '', 9)
            pdf.default_font_name = 'Helvetica'
    else:
        pdf.set_font('Helvetica', '', 9)
        pdf.default_font_name = 'Helvetica'

    # Register NotoDeva as secondary font for Devanagari/Hindi if needed
    if os.path.exists(deva_path):
        try:
            pdf.add_font('NotoDeva', '', deva_path)
            pdf.add_font('NotoDeva', 'B', deva_path)
        except Exception:
            pass

    return pdf

def to_decimal(val, default=Decimal('0')):
    """Safe conversion to Decimal."""
    try:
        return Decimal(str(val))
    except (InvalidOperation, TypeError, ValueError):
        return default

def apply_sign(amount, sign):
    return -amount if sign == 'MINUS' else amount


# -----------------------
# Views
# -----------------------

@login_required
def sale_form(request, invno=None):
    """
    Render sale form. If invno provided, load sale and its details (scoped to current org).
    """
    sale = None
    sale_items_json = "[]"
    today_date = date.today().strftime("%Y-%m-%d")

    if invno:
        # sale must belong to current org
        sale = get_object_or_404(SaleMaster, invno=invno, org=request.current_org)
        details = SaleDetails.objects.filter(salemaster=sale)
        items_data = []
        for d in details:
            items_data.append({
                "item_id": d.item.pk,
                "item_name": d.item.item_name,
                "bora": float(d.bora),
                "bora_type": getattr(d, "bora_type", "RETURN") or "RETURN",
                "bora_rate": float(getattr(d, "bora_rate", 0) or 0),
                "bora_amt": float(getattr(d, "bora_amt", 0) or 0),
                "bn": float(d.bn),
                "bnwt": float(d.bnwt),
                "bo": float(d.bo),
                "bowt": float(d.bowt),
                "tbwt": float(getattr(d, "tbwt", 0)),
                "totalbora": float(d.bn*d.bnwt + d.bo*d.bowt),
                "qty": float(d.qty),
                "rate": float(d.rate),
                "amt": float(d.amount),
                "partywt": float(d.partywt),
                "millwt": float(d.millwt),
                "diffwt": float(d.diffwt),
                "frkwt": float(getattr(d, "frkwt", 0)),
                "lotno": d.lotno or "",
            })
        sale_items_json = json.dumps(items_data)

    # next invoice number — per ORG
    next_invno = SaleMaster.objects.filter(org=request.current_org).aggregate(Max("invno"))['invno__max']
    next_invno = (next_invno + 1) if next_invno else 1

    # calculate next suggested serial_no max(serial_no) + 1 if numeric
    next_serial_no = 1
    existing_serials = SaleMaster.objects.filter(org=request.current_org).values_list("serial_no", flat=True)
    numeric_serials = []
    for s_val in existing_serials:
        if s_val and str(s_val).strip().isdigit():
            numeric_serials.append(int(str(s_val).strip()))
    if numeric_serials:
        next_serial_no = max(numeric_serials) + 1

    # Firms: try to scope to current_org if Firm has org FK, otherwise return all firms
    try:
        # if Firm has 'org' field this will work; otherwise it raises FieldDoesNotExist or similar
        firms_qs = Firm.objects.filter(org=request.current_org).order_by('firmname')
    except Exception:
        firms_qs = Firm.objects.all().order_by('firmname')
    
    context = {
        "sale": sale,
        "is_edit": bool(invno),
        "sale_items_json": sale_items_json,
        "next_invno": next_invno,
        "next_serial_no": next_serial_no,
        "today_date": today_date,
        # only current org choices
        "items": HeadItem.objects.filter(org=request.current_org).order_by('item_name'),
        "parties": HeadParty.objects.filter(org=request.current_org).order_by('partyname'),
        "brokers": Broker.objects.filter(org=request.current_org).order_by('brokername'),
        "firms": firms_qs,
        "awak_books": AwakBook.objects.filter(org=request.current_org).select_related('firm').order_by('firm__firmname', 'book_no'),
    }
    return render(request, "brokerapp/sale.html", context)


def render_sale_form_with_preserved_data(request, post_data, error_msg, invno=None, error_field='awakno'):
    """
    Re-renders sale.html with request.POST data and items preserved on validation error,
    preventing user input loss and highlighting error field.
    """
    messages.error(request, error_msg)

    # Reconstruct pseudo sale object from POST
    party_pk = post_data.get("party")
    broker_pk = post_data.get("broker")
    firm_pk = post_data.get("firm")

    party_obj = None
    if party_pk:
        try:
            party_obj = HeadParty.objects.filter(pk=party_pk, org=request.current_org).first()
        except Exception:
            pass

    broker_obj = None
    if broker_pk:
        try:
            broker_obj = Broker.objects.filter(pk=broker_pk, org=request.current_org).first()
        except Exception:
            pass

    firm_obj = None
    if firm_pk:
        try:
            firm_obj = Firm.objects.filter(pk=firm_pk).first()
        except Exception:
            pass

    invdate_val = post_data.get("invdate")
    invdate_obj = None
    if invdate_val:
        try:
            invdate_obj = datetime.strptime(invdate_val, "%Y-%m-%d").date()
        except Exception:
            invdate_obj = None

    class PseudoSale:
        def __init__(self):
            self.invno = invno if invno else post_data.get("invno", "")
            self.serial_no = post_data.get("serial_no", "")
            self.invdate = invdate_obj or date.today()
            self.awakno = post_data.get("awakno", "")
            self.vehicleno = post_data.get("vehicleno", "")
            self.extra = post_data.get("rst_no", "")
            self.party = party_obj
            self.broker = broker_obj
            self.firm = firm_obj
            self.totalamt = to_decimal(post_data.get("totalamt", 0))
            self.bora_amt = to_decimal(post_data.get("bora_amt", 0))
            self.batavpercent = to_decimal(post_data.get("batavpercent", 0))
            self.batavamt = to_decimal(post_data.get("batavamt", 0))
            self.dr = to_decimal(post_data.get("dr", 0))
            self.dramt = to_decimal(post_data.get("dramt", 0))
            self.qi = to_decimal(post_data.get("qi", 0))
            self.other = to_decimal(post_data.get("other", 0))
            self.other_sign = post_data.get("other_sign", "-")
            self.total = to_decimal(post_data.get("total", 0))
            self.advance = to_decimal(post_data.get("advance", 0))
            self.advance_sign = post_data.get("advance_sign", "-")
            self.netamt = to_decimal(post_data.get("netamt", 0))
            self.remark = post_data.get("remark", "")

    pseudo_sale = PseudoSale()
    items_json = post_data.get("items_json") or "[]"

    try:
        firms_qs = Firm.objects.filter(org=request.current_org).order_by('firmname')
    except Exception:
        firms_qs = Firm.objects.all().order_by('firmname')

    context = {
        "sale": pseudo_sale,
        "is_edit": bool(invno),
        "sale_items_json": items_json,
        "next_invno": post_data.get("invno", 1),
        "next_serial_no": post_data.get("serial_no", 1),
        "today_date": post_data.get("invdate", date.today().strftime("%Y-%m-%d")),
        "items": HeadItem.objects.filter(org=request.current_org).order_by('item_name'),
        "parties": HeadParty.objects.filter(org=request.current_org).order_by('partyname'),
        "brokers": Broker.objects.filter(org=request.current_org).order_by('brokername'),
        "firms": firms_qs,
        "awak_books": AwakBook.objects.filter(org=request.current_org).select_related('firm').order_by('firm__firmname', 'book_no'),
        "error_field": error_field,
    }
    return render(request, "brokerapp/sale.html", context)

# ===================== AWAK VALIDATION HELPER =====================
def validate_awak_no(awakno, firm, org, exclude_sale_invno=None, exclude_purchase_invno=None, exclude_multi_delivery_sauda_id=None, entry_type=None, awak_book=None):
    """
    Validates:
    1. Duplicate prevention:
       - Scoped by entry_type ('SALE' vs 'PURCHASE') and, when awak_book is selected,
         scoped to (org, firm, awak_book, awakno) so different books can reuse numbers.
    2. Range validation:
       - If awak_book is selected, validates against awak_book's range.
       - Otherwise if AwakBook ranges are registered for this Firm, validates against any of them.
    Returns (is_valid, error_message).
    """
    if not awakno or not firm:
        return True, ""

    awak_str = str(awakno).strip()
    if not awak_str:
        return True, ""

    book_label = f" in Book '{awak_book.book_no}'" if awak_book else ""

    # 1. Duplicate check in SaleMaster (for SALE or unspecified)
    if entry_type in (None, 'SALE'):
        sale_qs = SaleMaster.objects.filter(org=org, firm=firm, awakno=awak_str)
        if awak_book is not None:
            sale_qs = sale_qs.filter(awak_book=awak_book)
        if exclude_sale_invno:
            sale_qs = sale_qs.exclude(invno=exclude_sale_invno)
        if sale_qs.exists():
            existing = sale_qs.first()
            return False, f"Awak No. '{awak_str}' is already used for firm '{firm}'{book_label} in Sale Invoice #{existing.invno}."

    # 1. Duplicate check in PurchaseMaster (for PURCHASE or unspecified)
    if entry_type in (None, 'PURCHASE'):
        purch_qs = PurchaseMaster.objects.filter(org=org, firm=firm, awakno=awak_str)
        if awak_book is not None:
            purch_qs = purch_qs.filter(awak_book=awak_book)
        if exclude_purchase_invno:
            purch_qs = purch_qs.exclude(invno=exclude_purchase_invno)
        if purch_qs.exists():
            existing = purch_qs.first()
            return False, f"Awak No. '{awak_str}' is already used for firm '{firm}'{book_label} in Purchase Invoice #{existing.invno}."

    # 1. Duplicate check in MultiDeliveryItem (scoped by entry_type if provided)
    md_qs = MultiDeliveryItem.objects.filter(sauda__org=org, sauda__firm=firm, awakno=awak_str)
    if entry_type in ('SALE', 'PURCHASE'):
        md_qs = md_qs.filter(sauda__sauda_type=entry_type)
    if exclude_multi_delivery_sauda_id:
        md_qs = md_qs.exclude(sauda_id=exclude_multi_delivery_sauda_id)
    if md_qs.exists():
        existing_md = md_qs.first()
        return False, f"Awak No. '{awak_str}' is already used for firm '{firm}' in Multi-Delivery Sauda #{existing_md.sauda.sauda_no}."

    # 2. Registered range validation
    if awak_book is not None:
        if not awak_str.isdigit():
            return False, f"Awak No. must be numeric to match Book '{awak_book.book_no}' ({awak_book.awak_from}-{awak_book.awak_to})."
        num_val = int(awak_str)
        if not (awak_book.awak_from <= num_val <= awak_book.awak_to):
            return False, f"Awak No. {num_val} does not fall within Book '{awak_book.book_no}' ({awak_book.awak_from}-{awak_book.awak_to})."
    else:
        books = AwakBook.objects.filter(org=org, firm=firm)
        if books.exists():
            if not awak_str.isdigit():
                return False, f"Awak No. must be numeric to match registered Awak Book ranges for firm '{firm}'."
            num_val = int(awak_str)
            in_range = any(b.awak_from <= num_val <= b.awak_to for b in books)
            if not in_range:
                ranges_str = ", ".join([f"Book {b.book_no} ({b.awak_from}-{b.awak_to})" for b in books])
                return False, f"Awak No. {num_val} does not fall within any registered Awak Book range for firm '{firm}' ({ranges_str})."

    return True, ""

# ===================== SAVE SALE =====================


@transaction.atomic
@login_required
def save_sale(request):
    """
    Save a new SaleMaster and its SaleDetails — scoped to current org.
    """
    if request.method != "POST":
        return redirect("sale_form_new")

    try:
        invno = request.POST.get("invno")
        serial_no = request.POST.get("serial_no", "").strip()
        if not serial_no:
            messages.error(request, "Serial No (S. No.) is mandatory. Please enter the receipt serial number.")
            return redirect("sale_form_new")

        invdate_str = request.POST.get("invdate")
        invdate = datetime.strptime(invdate_str, "%Y-%m-%d").date() if invdate_str else date.today()
        awakno = request.POST.get("awakno", "").strip()
        if not awakno:
            messages.error(request, "Awak Number is mandatory. Please enter Awak Number before saving.")
            return redirect("sale_form_new")
        extra = request.POST.get("rst_no", "").strip()
        party_pk = request.POST.get("party")
        broker_pk = request.POST.get("broker")
        # --- Broker compulsory validation ---
        if not broker_pk:
            messages.error(request, "Broker is compulsory.")
            return redirect("sale_form_new")
        firm_pk = request.POST.get("firm")
        vehicleno = request.POST.get("vehicleno", "").strip()

        items_json = request.POST.get("items_json") or "[]"
        items = json.loads(items_json)
        if not items:
            messages.error(request, "Add at least one item before saving.")
            return redirect("sale_form_new")

        total_amt = Decimal("0")
        for it in items:
            total_amt += to_decimal(it.get("amt", 0))

        batavpercent = to_decimal(request.POST.get("batavpercent", 0))
        batavamt = to_decimal(request.POST.get("batavamt", 0))
        

        # dr = to_decimal(request.POST.get("dr", 0))
        # dramt = (total_amt * dr / Decimal("100")).quantize(Decimal("0.01"))
        dr = to_decimal(request.POST.get("dr", 0))
        dramt = abs(to_decimal(request.POST.get("dramt", 0)))
        
        bora_amt = to_decimal(request.POST.get("bora_amt", 0))
        qi = to_decimal(request.POST.get("qi", 0))
        other = to_decimal(request.POST.get("other", 0))
        other_sign = request.POST.get("other_sign", "-")
        advance = to_decimal(request.POST.get("advance", 0))
        advance_sign = request.POST.get("advance_sign", "-")

        # In Sale: Batav is deducted (- batavamt) & Dalali is deducted (- dramt)
        if other_sign == "+":
            total = (total_amt + bora_amt - batavamt - dramt - qi + other).quantize(Decimal("0.01"))
        else:
            total = (total_amt + bora_amt - batavamt - dramt - qi - other).quantize(Decimal("0.01"))

        if advance_sign == "+":
            netamt = (total + advance).quantize(Decimal("0.01"))
        else:
            netamt = (total - advance).quantize(Decimal("0.01"))


        # Resolve FKs inside same org
        party = get_object_or_404(HeadParty, pk=party_pk, org=request.current_org)
        broker = get_object_or_404(Broker, pk=broker_pk, org=request.current_org)

        # Firm resolve
        firm = None
        if firm_pk:
            firm_fields = [f.name for f in Firm._meta.get_fields()]
            if "org" in firm_fields:
                firm = get_object_or_404(Firm, pk=firm_pk, org=request.current_org)
            else:
                firm = get_object_or_404(Firm, pk=firm_pk)

        # Awak validation
        awak_book_pk = request.POST.get("awak_book")
        awak_book = AwakBook.objects.filter(pk=awak_book_pk, org=request.current_org).first() if awak_book_pk else None
        valid_awak, awak_err = validate_awak_no(awakno, firm, request.current_org, entry_type='SALE', awak_book=awak_book)
        if not valid_awak:
            return render_sale_form_with_preserved_data(request, request.POST, awak_err, error_field='awakno')

        # Create SaleMaster
        sale = SaleMaster.objects.create(
            invno=invno,
            serial_no=serial_no,
            org=request.current_org,
            created_by=request.user,
            invdate=invdate,
            awakno=awakno,
            awak_book=awak_book,
            party=party,
            broker=broker,
            firm=firm,
            vehicleno=vehicleno,
            extra=extra,
            totalamt=total_amt.quantize(Decimal("0.01")),
            bora_amt=bora_amt,
            batavpercent=batavpercent,
            batavamt=batavamt,
            
            dr=dr,
            dramt=dramt,
            
            qi=qi,
            other=other,
            other_sign=other_sign,
            total=total,
            advance=advance,
            advance_sign=advance_sign,
            netamt=netamt,
            remark=request.POST.get("remark", "").strip(),
        )

        # Save Items
        for it in items:
            item_id = it.get("item_id")
            item_obj = get_object_or_404(HeadItem, pk=item_id, org=request.current_org)
            # ✅ SALE WEIGHT RULE (ONLY CHANGE)
            partywt = to_decimal(it.get("partywt", 0))
            millwt = to_decimal(it.get("millwt", 0))

            # Sale: higher weight lena hai
            if partywt and millwt:
                final_wt = max(partywt, millwt)
            else:
                final_wt = partywt or millwt
            bora_val = to_decimal(it.get("bora", 0))
            bn_val = to_decimal(it.get("bn", 0))
            b_type = (it.get("bora_type") or "RETURN").upper()
            if b_type not in ("RETURN", "PURCHASE"):
                b_type = "RETURN"
            b_rate = to_decimal(it.get("bora_rate", 0)) if b_type == "PURCHASE" else Decimal("0")
            b_amt = (bora_val * b_rate) if b_type == "PURCHASE" else Decimal("0")

            item_amount = to_decimal(it.get("amt", 0))

            SaleDetails.objects.create(
                salemaster=sale,
                item=item_obj,
                bora=bora_val,
                bora_type=b_type,
                bora_rate=b_rate,
                bora_amt=b_amt,
                bn=bn_val,
                bnwt=to_decimal(it.get("bnwt", 0)),
                bo=to_decimal(it.get("bo", 0)),
                bowt=to_decimal(it.get("bowt", 0)),
                tbwt=to_decimal(it.get("tbwt", 0)),
                qty=to_decimal(it.get("qty", 0)),
                rate=to_decimal(it.get("rate", 0)),
                amount=item_amount,
                
                partywt=partywt,
                millwt=millwt,
                frkwt=final_wt,
                diffwt=(partywt - millwt) if partywt and millwt else Decimal("0"),
                lotno=it.get("lotno", "").strip(),
            )

        
        # -------------------------
        #  EMAIL + PROFESSIONAL PDF INVOICE
        # -------------------------
        send_email = request.POST.get("send_email") == "on"

        if send_email and party.email:
            # FPDF installed nahin hua to simple warning
            if FPDF is None:
                messages.warning(
                    request,
                    "Invoice email ke liye 'fpdf' package chahiye. Install: pip install fpdf"
                )
            else:
                # helper: UTF-8 -> ascii only
                def safe_text(val, maxlen=None):
                    s = "" if val is None else str(val)
                    s = s.replace("—", "-").replace("–", "-")
                    s = "".join(ch if ord(ch) < 128 else "?" for ch in s)
                    return s[:maxlen] if maxlen else s

                try:
                    # ---------- 1) Professional looking invoice PDF ----------
                    pdf = FPDF("P", "mm", "A4")
                    pdf.set_auto_page_break(auto=True, margin=15)
                    pdf.set_margins(15, 15, 15)
                    pdf.add_page()

                    # Top org name
                    org_name = getattr(sale.org, "name", str(sale.org))
                    pdf.set_font("Helvetica", "B", 16)
                    pdf.cell(0, 8, safe_text(org_name, 60), ln=1)

                    pdf.set_font("Helvetica", "", 10)
                    pdf.cell(0, 6, safe_text("Sale Invoice", 40), ln=1)
                    pdf.ln(2)

                    # Invoice meta (left-right panel)
                    pdf.set_font("Helvetica", "", 10)

                    pdf.cell(28, 6, "Invoice No:", 0, 0)
                    pdf.cell(60, 6, safe_text(sale.invno), 0, 0)
                    pdf.cell(20, 6, "Date:", 0, 0)
                    pdf.cell(0, 6, safe_text(sale.invdate.strftime("%d-%m-%Y")), 0, 1)

                    pdf.cell(28, 6, "Party:", 0, 0)
                    pdf.cell(60, 6, safe_text(sale.party.partyname, 40), 0, 0)
                    pdf.cell(20, 6, "Vehicle:", 0, 0)
                    pdf.cell(0, 6, safe_text(sale.vehicleno or "-", 30), 0, 1)

                    pdf.cell(28, 6, "Firm:", 0, 0)
                    firm_label = getattr(sale.firm, "firmname", "") if sale.firm else ""
                    pdf.cell(60, 6, safe_text(firm_label, 40), 0, 0)
                    pdf.cell(20, 6, "Broker:", 0, 0)
                    pdf.cell(0, 6, safe_text(sale.broker.brokername, 40), 0, 1)

                    pdf.ln(4)

                    # Items table
                    headers = ["Item", "Bora", "TBwt", "Qty", "FrkWt", "Rate", "Amount", "LotNo"]
                    # total width ~ 180mm (A4 width 210 - margins 15+15)
                    widths  = [45,   15,    18,    15,    18,     22,    25,      22]

                    pdf.set_font("Helvetica", "B", 9)
                    for i, h in enumerate(headers):
                        pdf.cell(widths[i], 7, safe_text(h, 20), border=1, align="C")
                    pdf.ln(7)

                    pdf.set_font("Helvetica", "", 9)
                    details_qs = SaleDetails.objects.filter(salemaster=sale).select_related("item")

                    for d in details_qs:
                        row = [
                            safe_text(d.item.item_name, 30),
                            safe_text(f"{d.bora:.0f}", 5),
                            safe_text(f"{d.tbwt:.2f}", 10),
                            safe_text(f"{d.qty:.2f}", 10),
                            safe_text(f"{d.frkwt:.2f}", 10),
                            safe_text(f"{d.rate:.2f}", 10),
                            safe_text(f"{d.amount:.2f}", 12),
                            safe_text(d.lotno or "", 12),
                        ]
                        for i, v in enumerate(row):
                            align = "R" if i in (1, 2, 3, 4, 5, 6) else "L"
                            pdf.cell(widths[i], 7, v, border=1, align=align)
                        pdf.ln(7)

                    pdf.ln(3)

                    # Totals block on right side
                    pdf.set_font("Helvetica", "", 9)
                    right_x = pdf.w - 15 - 60   # 60mm wide totals box
                    pdf.set_xy(right_x, pdf.get_y())

                    lines = [
                        ("Total Amount",    sale.totalamt),
                        (f"Batav ({sale.batavpercent:.2f}%)", sale.batavamt),
                        (f"Dr ({sale.dr:.2f}%)", sale.dramt),
                        ("QI + Other",      sale.qi + sale.other),
                        ("Advance",         sale.advance),
                        ("Net Amount",      sale.netamt),
                    ]
                    for label, val in lines:
                        pdf.cell(35, 6, safe_text(label, 30), border=0, align="R")
                        pdf.cell(25, 6, f"{val:.2f}", border=0, align="R")
                        pdf.ln(6)

                    # footer note
                    pdf.ln(4)
                    pdf.set_x(15)
                    pdf.set_font("Helvetica", "I", 8)
                    pdf.cell(0, 5, "This is a system generated invoice.", 0, 1)

                    buf = io.BytesIO()
                    pdf.output(buf)
                    buf.seek(0)
                    pdf_bytes = buf.read()

                    safe_party = "".join(
                        ch if ord(ch) < 128 else "?" for ch in party.partyname
                    )[:40]

                    # ---------- 2) Email with attached PDF ----------
                    subject = f"Sale Invoice #{sale.invno}"
                    body = (
                        f"Dear {party.partyname},\n\n"
                        "Please find your sale invoice attached as PDF.\n\n"
                        f"Total Amount: {sale.totalamt:.2f}\n"
                        f"Net Amount  : {sale.netamt:.2f}\n\n"
                        "Thank you."
                    )

                    email = EmailMessage(
                        subject,
                        body,
                        settings.DEFAULT_FROM_EMAIL,
                        [party.email],
                    )
                    email.attach(
                        f"invoice_{sale.invno}_{safe_party}.pdf",
                        pdf_bytes,
                        "application/pdf",
                    )
                    email.send(fail_silently=False)

                except Exception as e:
                    messages.warning(request, f"Sale saved but invoice email not sent: {e}")

        messages.success(request, "Sale entry saved successfully!")
        if request.POST.get("save_action") == "save_and_print":
            return redirect("sale_invoice_pdf", invno=sale.invno)
        next_url = request.POST.get("next") or request.GET.get("next")
        if next_url:
            return redirect(next_url)
        return redirect("saledata")
        

    except Exception as e:
        messages.error(request, f"Error saving sale: {e}")
        return redirect("sale_form_new")


@transaction.atomic
@login_required
def update_sale(request, invno):
    sale = get_object_or_404(SaleMaster, invno=invno, org=request.current_org)

    if request.method != "POST":
        return redirect('sale_form_update', invno=invno)

    try:
        # ---------- HEADER FIELDS ----------
        invno = request.POST.get("invno")
        serial_no = request.POST.get("serial_no", "").strip()
        if not serial_no:
            messages.error(request, "Serial No (S. No.) is mandatory. Please enter the receipt serial number.")
            return redirect('sale_form_update', invno=invno)

        invdate_str = request.POST.get("invdate")
        invdate = datetime.strptime(invdate_str, "%Y-%m-%d").date() if invdate_str else sale.invdate
        awakno = request.POST.get("awakno", "").strip()
        if not awakno:
            messages.error(request, "Awak Number is mandatory. Please enter Awak Number before saving.")
            return redirect('sale_form_update', invno=invno)
        party_pk = request.POST.get("party")
        broker_pk = request.POST.get("broker")
        vehicleno = request.POST.get("vehicleno", "").strip()
        extra = request.POST.get("rst_no", "").strip()


        # ---------- ITEMS ----------
        items_json = request.POST.get("items_json") or "[]"
        items = json.loads(items_json)
        if not items:
            messages.error(request, "Add at least one item before saving.")
            return redirect("sale_form_update", invno=invno)

        total_amt = Decimal("0")
        for it in items:
            total_amt += to_decimal(it.get("amt", 0))

        batavpercent = to_decimal(request.POST.get("batavpercent", 0))
        batavamt = to_decimal(request.POST.get("batavamt", 0))
        dr = to_decimal(request.POST.get("dr", 0))
        dramt = abs(to_decimal(request.POST.get("dramt", 0)))
       
        bora_amt = to_decimal(request.POST.get("bora_amt", 0))
        qi = to_decimal(request.POST.get("qi", 0))
        other = to_decimal(request.POST.get("other", 0))
        other_sign = request.POST.get("other_sign", "-")
        advance = to_decimal(request.POST.get("advance", 0))
        advance_sign = request.POST.get("advance_sign", "-")

        # In Sale: Batav is deducted (- batavamt) & Dalali is deducted (- dramt)
        if other_sign == "+":
            total = (total_amt + bora_amt - batavamt - dramt - qi + other).quantize(Decimal("0.01"))
        else:
            total = (total_amt + bora_amt - batavamt - dramt - qi - other).quantize(Decimal("0.01"))

        if advance_sign == "+":
            netamt = (total + advance).quantize(Decimal("0.01"))
        else:
            netamt = (total - advance).quantize(Decimal("0.01"))

        # ---------- FOREIGN KEYS ----------
        party = get_object_or_404(HeadParty, pk=party_pk, org=request.current_org)
        broker = get_object_or_404(Broker, pk=broker_pk, org=request.current_org)

        firm = None
        firm_pk = request.POST.get("firm")
        if firm_pk:
            firm_fields = [f.name for f in Firm._meta.get_fields()]
            if "org" in firm_fields:
                firm = get_object_or_404(Firm, pk=firm_pk, org=request.current_org)
            else:
                firm = get_object_or_404(Firm, pk=firm_pk)

        # Awak validation
        awak_book_pk = request.POST.get("awak_book")
        awak_book = AwakBook.objects.filter(pk=awak_book_pk, org=request.current_org).first() if awak_book_pk else None
        valid_awak, awak_err = validate_awak_no(awakno, firm, request.current_org, exclude_sale_invno=sale.invno, entry_type='SALE', awak_book=awak_book)
        if not valid_awak:
            return render_sale_form_with_preserved_data(request, request.POST, awak_err, invno=sale.invno, error_field='awakno')

        # ---------- UPDATE HEADER ----------
        sale.invno = invno
        sale.serial_no = serial_no
        sale.invdate = invdate
        sale.awakno = awakno
        sale.awak_book = awak_book
        sale.party = party
        sale.broker = broker
        sale.vehicleno = vehicleno
        sale.extra = extra
        sale.totalamt = total_amt.quantize(Decimal("0.01"))
        sale.bora_amt = bora_amt
        sale.batavpercent = batavpercent
        sale.batavamt = batavamt
        sale.dr = dr
        sale.dramt = dramt

        sale.qi = qi
        sale.other = other
        sale.other_sign = other_sign
        sale.advance = advance
        sale.advance_sign = advance_sign
        sale.total = total
        sale.netamt = netamt
        sale.remark = request.POST.get("remark", "").strip()
        if firm:
            sale.firm = firm
        sale.save()

        # ---------- REPLACE ITEM ROWS ----------
        SaleDetails.objects.filter(salemaster=sale).delete()
        for it in items:
            item_obj = get_object_or_404(HeadItem, pk=it.get("item_id"), org=request.current_org)
            # ✅ SALE UPDATE WEIGHT RULE (IMPORTANT)
            partywt = to_decimal(it.get("partywt", 0))
            millwt = to_decimal(it.get("millwt", 0))

            # Sale: higher weight lena hai
            if partywt and millwt:
                final_wt = max(partywt, millwt)
            else:
                final_wt = partywt or millwt

            bora_val = to_decimal(it.get("bora", 0))
            bn_val = to_decimal(it.get("bn", 0))
            b_type = (it.get("bora_type") or "RETURN").upper()
            if b_type not in ("RETURN", "PURCHASE"):
                b_type = "RETURN"
            b_rate = to_decimal(it.get("bora_rate", 0)) if b_type == "PURCHASE" else Decimal("0")
            b_amt = (bora_val * b_rate) if b_type == "PURCHASE" else Decimal("0")

            item_amount = to_decimal(it.get("amt", 0))

            SaleDetails.objects.create(
                salemaster=sale,
                item=item_obj,
                bora=bora_val,
                bora_type=b_type,
                bora_rate=b_rate,
                bora_amt=b_amt,
                bn=bn_val,
                bnwt=to_decimal(it.get("bnwt", 0)),
                bo=to_decimal(it.get("bo", 0)),
                bowt=to_decimal(it.get("bowt", 0)),
                tbwt=to_decimal(it.get("tbwt", 0)),
                qty=to_decimal(it.get("qty", 0)),
                rate=to_decimal(it.get("rate", 0)),
                amount=item_amount,
               
                partywt=partywt,
                millwt=millwt,
                frkwt=final_wt,
                diffwt=(partywt - millwt) if partywt and millwt else Decimal("0"),
                lotno=it.get("lotno", "").strip(),
            )

        # --------------------------------------------------------------------
        # EMAIL + PDF (PROFESSIONAL INVOICE) — CORRECT POSITION, CLEAN INDENT
        # --------------------------------------------------------------------
        send_email = request.POST.get("send_email") == "on"

        if send_email and party.email:
            if FPDF is None:
                messages.warning(request, "PDF library missing: pip install fpdf")
            else:

                def safe_text(v, maxlen=None):
                    s = "" if v is None else str(v)
                    s = "".join(ch if ord(ch) < 128 else "?" for ch in s)
                    return s[:maxlen] if maxlen else s

                try:
                    # Make PDF (same code as save_sale)
                    pdf = FPDF("P", "mm", "A4")
                    pdf.set_auto_page_break(auto=True, margin=15)
                    pdf.set_margins(15, 15, 15)
                    pdf.add_page()

                    # Header
                    org_name = getattr(sale.org, "name", "")
                    pdf.set_font("Helvetica", "B", 16)
                    pdf.cell(0, 8, safe_text(org_name), ln=1)

                    pdf.set_font("Helvetica", "", 10)
                    pdf.cell(0, 6, "Sale Invoice (Updated)", ln=1)
                    pdf.ln(2)

                    # Details
                    pdf.set_font("Helvetica", "", 10)
                    pdf.cell(28, 6, "Invoice No:", 0, 0)
                    pdf.cell(60, 6, safe_text(sale.invno), 0, 0)
                    pdf.cell(20, 6, "Date:", 0, 0)
                    pdf.cell(0, 6, sale.invdate.strftime("%d-%m-%Y"), 0, 1)

                    pdf.cell(28, 6, "Party:", 0, 0)
                    pdf.cell(60, 6, safe_text(party.partyname), 0, 0)
                    pdf.cell(20, 6, "Vehicle:", 0, 0)
                    pdf.cell(0, 6, safe_text(sale.vehicleno or "-"), 0, 1)

                    pdf.ln(4)

                    # Table
                    headers = ["Item", "Bora", "TBwt", "Qty", "FrkWt", "Rate", "Amount", "LotNo"]
                    widths  = [45, 15, 18, 15, 18, 22, 25, 22]

                    pdf.set_font("Helvetica", "B", 9)
                    for i, h in enumerate(headers):
                        pdf.cell(widths[i], 7, safe_text(h), border=1, align="C")
                    pdf.ln(7)

                    pdf.set_font("Helvetica", "", 9)
                    rows = SaleDetails.objects.filter(salemaster=sale)

                    for d in rows:
                        row = [
                            safe_text(d.item.item_name),
                            f"{d.bora:.0f}",
                            f"{d.tbwt:.2f}",
                            f"{d.qty:.2f}",
                            f"{d.frkwt:.2f}",
                            f"{d.rate:.2f}",
                            f"{d.amount:.2f}",
                            safe_text(d.lotno),
                        ]
                        for i, v in enumerate(row):
                            pdf.cell(widths[i], 7, v, border=1, align="R" if i>0 else "L")
                        pdf.ln(7)

                    # Totals
                    pdf.ln(3)
                    right_x = pdf.w - 15 - 60
                    pdf.set_xy(right_x, pdf.get_y())

                    totals = [
                        ("Total Amount", total_amt),
                        (f"Batav ({batavpercent:.2f}%)", batavamt),
                        (f"Dr ({dr:.2f}%)", dramt),
                        ("QI + Other", qi + other),
                        ("Advance", advance),
                        ("Net Amount", netamt),
                    ]

                    for lbl, val in totals:
                        pdf.cell(35, 6, safe_text(lbl), 0, 0, "R")
                        pdf.cell(25, 6, f"{val:.2f}", 0, 1, "R")

                    # Footer
                    pdf.ln(4)
                    pdf.set_x(15)
                    pdf.set_font("Helvetica", "I", 8)
                    pdf.cell(0, 5, "This is a system-generated invoice.")

                    # Output
                    buf = io.BytesIO()
                    pdf.output(buf)
                    buf.seek(0)
                    pdf_bytes = buf.read()

                    safe_party = "".join(ch if ord(ch)<128 else "?" for ch in party.partyname)

                    subject = f"Updated Sale Invoice #{sale.invno}"
                    body = (
                        f"Dear {party.partyname},\n\n"
                        "Your sale invoice has been UPDATED.\n\n"
                        f"Total Amount: {total_amt:.2f}\n"
                        f"Net Amount  : {netamt:.2f}\n\n"
                        "Please find attached updated invoice PDF.\n\n"
                        "Thank you."
                    )

                    email = EmailMessage(
                        subject,
                        body,
                        settings.DEFAULT_FROM_EMAIL,
                        [party.email],
                    )
                    email.attach(
                        f"invoice_{sale.invno}_{safe_party}.pdf",
                        pdf_bytes,
                        "application/pdf"
                    )
                    email.send()

                except Exception as e:
                    messages.warning(request, f"Invoice email not sent: {e}")

        messages.success(request, "Sale entry updated successfully!")
        if request.POST.get("save_action") == "save_and_print":
            return redirect("sale_invoice_pdf", invno=sale.invno)
        next_url = request.POST.get("next") or request.GET.get("next")
        if next_url:
            return redirect(next_url)
        return redirect("saledata")

    except Exception as e:
        messages.error(request, f"Error updating sale: {e}")
        return redirect("sale_form_update", invno=invno)

#def sale_data_view(request):
    """List of sales (scoped to current org)."""
    sales = SaleMaster.objects.filter(org=request.current_org).order_by("-invno")
    return render(request, "brokerapp/saledata.html", {
        "sales": sales,
        "today_date": date.today(),
    })

def _build_unified_register_rows(org, master_model, sauda_type, sort="-invno"):
    """Combine normal Sale/PurchaseMaster rows with MultiDeliverySauda rows for register tables."""
    rows = []
    for obj in master_model.objects.filter(org=org).select_related("party", "broker", "firm"):
        rows.append({
            "is_mds": False,
            "pk": obj.pk,
            "awakno": getattr(obj, "awakno", "") or "",
            "invno": obj.invno,
            "invdate": obj.invdate,
            "party": obj.party,
            "broker": obj.broker,
            "firm": obj.firm,
            "netamt": obj.netamt or Decimal("0"),
        })

    mds_qs = MultiDeliverySauda.objects.filter(
        org=org, sauda_type=sauda_type
    ).select_related("party", "broker", "firm").prefetch_related("deliveries")
    for mds in mds_qs:
        first_del = mds.deliveries.first()
        rows.append({
            "is_mds": True,
            "pk": mds.pk,
            "awakno": (getattr(first_del, "awakno", "") or "") if first_del else "",
            "invno": mds.sauda_no,
            "invdate": mds.sauda_date,
            "party": mds.party,
            "broker": mds.broker,
            "firm": mds.firm,
            "netamt": mds.netamt or Decimal("0"),
        })

    reverse = sort.startswith("-")
    key_field = sort.lstrip("-")

    def _sort_key(r):
        if key_field == "invdate":
            return (r["invdate"] or date.min, str(r["invno"] or ""))
        if key_field == "party__partyname":
            return (getattr(r["party"], "partyname", "") or "").lower()
        if key_field == "broker__brokername":
            return (getattr(r["broker"], "brokername", "") or "").lower()
        if key_field == "firm__firmname":
            return (getattr(r["firm"], "firmname", "") or "").lower()
        if key_field == "netamt":
            return r["netamt"]
        # default: invno (numeric if possible, else string)
        inv_str = str(r["invno"] or "")
        return (0, int(inv_str)) if inv_str.isdigit() else (1, inv_str)

    rows.sort(key=_sort_key, reverse=reverse)
    return rows


@login_required
def sale_data_view(request):
    """List of sales (scoped to current org) with column sorting, including MultiDeliverySauda."""

    sort = request.GET.get("sort", "-invno")  # default sorting

    allowed_sorts = [
        "invno", "-invno",
        "invdate", "-invdate",
        "party__partyname", "-party__partyname",
        "broker__brokername", "-broker__brokername",
        "firm__firmname", "-firm__firmname",
        "netamt", "-netamt",
    ]

    if sort not in allowed_sorts:
        sort = "-invno"

    sales = _build_unified_register_rows(request.current_org, SaleMaster, "SALE", sort=sort)

    return render(request, "brokerapp/saledata.html", {
        "sales": sales,
        "current_sort": sort,
        "today_date": date.today(),
    })


@login_required
def delete_sale(request, invno):
    sale = get_object_or_404(SaleMaster, invno=invno, org=request.current_org)
    sale.delete()
    messages.success(request, "Sale entry deleted successfully!")
    return redirect("saledata")




@login_required
def sale_report(request):
    start_date = request.GET.get("start_date")
    end_date = request.GET.get("end_date")
    broker_id = request.GET.get("broker")
    firm_id = request.GET.get("firm")         # optional firm filter (pk or name)
    report_type = request.GET.get("report_type", "date")

    # Default date = today
    if not start_date:
        start_date = date.today().strftime("%Y-%m-%d")
    if not end_date:
        end_date = date.today().strftime("%Y-%m-%d")

    # Base queryset (ORG SCOPED) + prefetch details (with item) for the template
    sales = (
        SaleMaster.objects
        .filter(org=request.current_org)
        .select_related("broker", "firm")   # firm selected for template access
        .prefetch_related(Prefetch("details", queryset=SaleDetails.objects.select_related("item")))
    )

    if start_date:
        sales = sales.filter(invdate__gte=parse_date(start_date))
    if end_date:
        sales = sales.filter(invdate__lte=parse_date(end_date))

    # Broker filter: allow pk or name, but scoped to org
    if broker_id and broker_id != "all":
        # try as primary key
        if sales.filter(broker__pk=broker_id).exists():
            sales = sales.filter(broker__pk=broker_id)
        else:
            sales = sales.filter(broker__brokername=broker_id)

    # Firm filter: allow pk or name, scoped to org (only apply when provided and not "all")
    if firm_id and firm_id != "all":
        # try pk (firm FK)
        if sales.filter(firm__pk=firm_id).exists():
            sales = sales.filter(firm__pk=firm_id)
        else:
            sales = sales.filter(firm__firmname=firm_id)

    sales = sales.order_by("invdate")

    report_data = []

    # --- Grouping & Aggregates ---
    if report_type == "date":
        grouped = sales.values("invdate").annotate(
            total_totalamt=Sum("totalamt"),
            total_batavamt=Sum("batavamt"),
            total_dramt=Sum("dramt"),
            total_other=Sum("other"),
            total_total=Sum("total"),
            total_advance=Sum("advance"),
            total_netamt=Sum("netamt"),
        ).order_by("invdate")

        for g in grouped:
            group_sales = sales.filter(invdate=g["invdate"])
            # TBWt & FrkWt sum for this group (sum over details)
            tbwt_sum = SaleDetails.objects.filter(salemaster__in=group_sales).aggregate(total_tbwt=Sum("tbwt"))["total_tbwt"] or 0
            frkwt_sum = SaleDetails.objects.filter(salemaster__in=group_sales).aggregate(total_frkwt=Sum("frkwt"))["total_frkwt"] or 0

            g["total_tbwt"] = tbwt_sum
            g["total_frkwt"] = frkwt_sum

            report_data.append({
                "group": g["invdate"],
                "items": group_sales,
                "totals": g
            })

    elif report_type == "broker":
        grouped = sales.values("invdate", "broker__brokername").annotate(
            total_totalamt=Sum("totalamt"),
            total_batavamt=Sum("batavamt"),
            total_dramt=Sum("dramt"),
            total_other=Sum("other"),
            total_total=Sum("total"),
            total_advance=Sum("advance"),
            total_netamt=Sum("netamt"),
        ).order_by("invdate", "broker__brokername")

        for g in grouped:
            group_sales = sales.filter(
                invdate=g["invdate"],
                broker__brokername=g["broker__brokername"]
            )
            tbwt_sum = SaleDetails.objects.filter(salemaster__in=group_sales).aggregate(total_tbwt=Sum("tbwt"))["total_tbwt"] or 0
            frkwt_sum = SaleDetails.objects.filter(salemaster__in=group_sales).aggregate(total_frkwt=Sum("frkwt"))["total_frkwt"] or 0

            g["total_tbwt"] = tbwt_sum
            g["total_frkwt"] = frkwt_sum

            report_data.append({
                "group": f"{g['invdate']} - {g['broker__brokername'] or 'No Broker'}",
                "items": group_sales,
                "totals": g
            })

    elif report_type == "firm":
        # Group by invdate + firm (firm may be null)
        grouped = sales.values("invdate", "firm__firmname").annotate(
            total_totalamt=Sum("totalamt"),
            total_batavamt=Sum("batavamt"),
            total_dramt=Sum("dramt"),
            total_other=Sum("other"),
            total_total=Sum("total"),
            total_advance=Sum("advance"),
            total_netamt=Sum("netamt"),
        ).order_by("invdate", "firm__firmname")

        for g in grouped:
            firm_name = g.get("firm__firmname")  # may be None
            if firm_name is None:
                # sales with NULL firm for that date
                group_sales = sales.filter(invdate=g["invdate"], firm__isnull=True)
                label_firm = "No Firm"
            else:
                group_sales = sales.filter(invdate=g["invdate"], firm__firmname=firm_name)
                label_firm = firm_name

            tbwt_sum = SaleDetails.objects.filter(salemaster__in=group_sales).aggregate(total_tbwt=Sum("tbwt"))["total_tbwt"] or 0
            frkwt_sum = SaleDetails.objects.filter(salemaster__in=group_sales).aggregate(total_frkwt=Sum("frkwt"))["total_frkwt"] or 0

            g["total_tbwt"] = tbwt_sum
            g["total_frkwt"] = frkwt_sum

            report_data.append({
                "group": f"{g['invdate']} - {label_firm}",
                "items": group_sales,
                "totals": g
            })

    # Overall Totals (header-level) + TBWt + FrkWt across all details in the filtered set
    overall_totals = sales.aggregate(
        total_totalamt=Sum("totalamt"),
        total_batavamt=Sum("batavamt"),
        total_dramt=Sum("dramt"),
        total_other=Sum("other"),
        total_total=Sum("total"),
        total_advance=Sum("advance"),
        total_netamt=Sum("netamt"),
    )
    overall_tbwt = SaleDetails.objects.filter(salemaster__in=sales).aggregate(total_tbwt=Sum("tbwt"))["total_tbwt"] or 0
    overall_frkwt = SaleDetails.objects.filter(salemaster__in=sales).aggregate(total_frkwt=Sum("frkwt"))["total_frkwt"] or 0

    overall_totals["total_tbwt"] = overall_tbwt
    overall_totals["total_frkwt"] = overall_frkwt

    # Dropdowns also ORG SCOPED
    brokers = Broker.objects.filter(org=request.current_org).order_by("brokername")
    
    try:
        firm_field_names = [f.name for f in Firm._meta.get_fields()]
        if 'org' in firm_field_names:
            firms = Firm.objects.filter(org=request.current_org).order_by('firmname')
        else:
            firms = Firm.objects.all().order_by('firmname')
    except Exception:
        # defensive fallback: return all firms if meta inspection fails
        firms = Firm.objects.all().order_by('firmname')

    context = {
        "report_data": report_data,
        "overall_totals": overall_totals,
        "start_date": start_date,
        "end_date": end_date,
        "brokers": brokers,
        "firms": firms,
        "selected_broker": broker_id if broker_id != "all" else None,
        "selected_firm": firm_id if firm_id != "all" else None,
        "report_type": report_type,
    }
    return render(request, "brokerapp/sale_report.html", context)

# ===================== PDF (FPDF) =====================
@login_required
def sale_report_pdf(request):
    """
    Generate Sale Report PDF (FPDF) using current filters.
    Includes per-invoice detail rows with TBWt and FrkWt.
    Numbers are right-aligned with thousand separators.
    """
    # --- build same filtered queryset as HTML report ---
    start_date = request.GET.get("start_date") or date.today().strftime("%Y-%m-%d")
    end_date = request.GET.get("end_date") or date.today().strftime("%Y-%m-%d")
    broker_id = request.GET.get("broker")
    firm_id = request.GET.get("firm")          # NEW: firm filter
    report_type = request.GET.get("report_type", "date")

    sales = (
        SaleMaster.objects
        .filter(org=request.current_org)
        .select_related("party", "broker", "firm")   # party and firm selected for template/pdf access
        .prefetch_related(Prefetch("details", queryset=SaleDetails.objects.select_related("item")))
    )
    if start_date:
        sales = sales.filter(invdate__gte=parse_date(start_date))
    if end_date:
        sales = sales.filter(invdate__lte=parse_date(end_date))

    if broker_id and broker_id != "all":
        if sales.filter(broker__pk=broker_id).exists():
            sales = sales.filter(broker__pk=broker_id)
        else:
            sales = sales.filter(broker__brokername=broker_id)

    # APPLY FIRM FILTER (same behavior as in HTML view)
    if firm_id and firm_id != "all":
        if sales.filter(firm__pk=firm_id).exists():
            sales = sales.filter(firm__pk=firm_id)
        else:
            sales = sales.filter(firm__firmname=firm_id)

    sales = sales.order_by("invdate", "invno")

    # group-key helpers (just for headings)
    if report_type == "date":
        def group_key(s): return (s.invdate,)
    elif report_type == "broker":
        def group_key(s): return (s.invdate, s.broker.brokername if s.broker else "")
    else:  # report_type == "firm" (or others) -> use firm as second key
        def group_key(s): return (s.invdate, s.firm.firmname if s.firm else "")

    # --- FPDF setup ---
    pdf = get_unicode_pdf(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 13)
    pdf.cell(0, 8, "Sale Report", ln=1, align="C")
    pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 9)
    hdr = f"From {start_date} To {end_date} | Generated: {timezone.now().strftime('%d-%m-%Y %I:%M %p')}"
    pdf.cell(0, 6, hdr, ln=1, align="C")
    pdf.ln(2)

    # --------- MICRO-POLISH HELPERS ----------
    def fmt2(v):
        """format number with commas & 2 decimals"""
        try:
            return f"{float(v):,.2f}"
        except Exception:
            return "0.00"

    def cellR(w, h, txt, **kw):
        """right-aligned numeric cell"""
        pdf.cell(w, h, txt, align="R", **kw)

    def fit_text(txt, max_w, padding=2.0):
        """Ensure text never overflows max_w in FPDF by trimming and appending ellipsis"""
        s = "" if txt is None else str(txt).strip()
        target_w = max_w - padding
        if pdf.get_string_width(s) <= target_w:
            return s
        while len(s) > 1 and pdf.get_string_width(s + "...") > target_w:
            s = s[:-1]
        return s + "..." if s else ""
    # -----------------------------------------

    # headers
    def draw_invoice_header():
        pdf.set_fill_color(225, 235, 250)
        pdf.set_draw_color(180, 195, 215)
        pdf.set_line_width(0.2)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 8.5)
        # Landscape A4 width: 297mm - 20mm margins = 277mm printable width
        # Invoice No (14), S.No (14), Date (18), Party (50), Broker (45), Firm (45), Total (18), Batav (15), DR (15), Other (15), Adv (14), Net (19) = 277mm
        cols = [
            ("Inv No", 14), ("S.No", 14), ("Date", 18), ("Party", 50), ("Broker", 45), ("Firm", 45),
            ("Total Amt", 18), ("Batav", 15), ("DR", 15),
            ("Other", 15), ("Adv", 14), ("Net", 19),
        ]
        for text, w in cols:
            pdf.cell(w, 7, text, border=1, align="C", fill=True)
        pdf.ln(7)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 8.5)

    # Pre-scan details to dynamically determine which detail columns are actually needed
    all_details = []
    for s in sales:
        all_details.extend(list(s.details.all()))

    has_tbwt = any(float(getattr(d, 'tbwt', 0) or 0) > 0 for d in all_details)
    has_frk = any(float(getattr(d, 'frkwt', 0) or 0) > 0 for d in all_details)
    has_diff = any(float(getattr(d, 'diffwt', 0) or 0) > 0 for d in all_details)
    has_lot = any(bool(getattr(d, 'lotno', None) and str(d.lotno).strip()) for d in all_details)

    # Build dynamic detail columns based on actual data
    detail_cols = []
    fixed_detail_cols = [("Bora", 26, "R")]
    if has_tbwt:
        fixed_detail_cols.append(("TBWt", 22, "R"))
    fixed_detail_cols.extend([
        ("Net Qty", 28, "R"),
        ("Rate", 26, "R"),
        ("Amount", 32, "R")
    ])
    if has_frk:
        fixed_detail_cols.append(("FrkWt", 24, "R"))
    if has_diff:
        fixed_detail_cols.append(("Diff Wt", 22, "R"))
    if has_lot:
        fixed_detail_cols.append(("Lot No", 24, "C"))

    sum_fixed_w = sum(w for _, w, _ in fixed_detail_cols)
    item_col_w = 277 - sum_fixed_w
    detail_cols.append(("Item", item_col_w, "L"))
    detail_cols.extend(fixed_detail_cols)

    def draw_detail_header():
        pdf.set_fill_color(240, 244, 250)
        pdf.set_draw_color(200, 212, 228)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 8)
        for text, w, align in detail_cols:
            pdf.cell(w, 6, text, border=1, align=align if align != "L" else "C", fill=True)
        pdf.ln(6)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 8)

    current_group = None
    draw_invoice_header()

    for s in sales:
        key = group_key(s)
        if current_group is None or key != current_group:
            # group band
            pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 9)
            if report_type == "date":
                grp_txt = f"Group: {key[0].strftime('%d-%m-%Y')}"
            elif report_type == "broker":
                grp_txt = f"Group: {key[0].strftime('%d-%m-%Y')}  |  Broker: {key[1] or 'No Broker'}"
            else:  # firm grouping
                grp_txt = f"Group: {key[0].strftime('%d-%m-%Y')}  |  Firm: {key[1] or 'No Firm'}"
            pdf.ln(2)
            pdf.set_fill_color(230, 235, 245)
            pdf.cell(0, 6, f"  {grp_txt}", ln=1, fill=True)
            pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 8.5)
            current_group = key

        # invoice header row: text left, numbers right (sum: 277mm)
        pdf.set_draw_color(180, 195, 215)
        pdf.cell(14, 7, str(s.invno), border=1, align="C")
        pdf.cell(14, 7, str(getattr(s, 'serial_no', '') or ''), border=1, align="C")
        pdf.cell(18, 7, s.invdate.strftime("%d-%m-%Y"), border=1, align="C")
        party_name = fit_text(s.party.partyname if getattr(s, "party", None) else "", 50)
        broker_name = fit_text(s.broker.brokername if s.broker else "", 45)
        firm_name = fit_text(s.firm.firmname if getattr(s, "firm", None) else "", 45)
        pdf.cell(50, 7, f" {party_name}", border=1, align="L")
        pdf.cell(45, 7, f" {broker_name}", border=1, align="L")
        pdf.cell(45, 7, f" {firm_name}", border=1, align="L")
        cellR(18, 7, fmt2(s.totalamt), border=1)
        cellR(15, 7, fmt2(s.batavamt), border=1)
        cellR(15, 7, fmt2(s.dramt), border=1)
        cellR(15, 7, fmt2(s.other), border=1)
        cellR(14, 7, fmt2(s.advance), border=1)
        cellR(19, 7, fmt2(s.netamt), border=1)

        pdf.ln(7)

        # details (sum: 277mm)
        draw_detail_header()
        pdf.set_draw_color(215, 220, 230)
        for d in s.details.all():
            for text, w, align in detail_cols:
                if text == "Item":
                    item_lbl = fit_text(d.item.item_name if getattr(d, 'item', None) else '', w)
                    pdf.cell(w, 6, f" {item_lbl}", border=1, align="L")
                elif text == "Bora":
                    cellR(w, 6, fmt2(d.bora), border=1)
                elif text == "TBWt":
                    cellR(w, 6, fmt2(d.tbwt), border=1)
                elif text == "Net Qty":
                    cellR(w, 6, fmt2(d.qty), border=1)
                elif text == "Rate":
                    cellR(w, 6, fmt2(d.rate), border=1)
                elif text == "Amount":
                    cellR(w, 6, fmt2(d.amount), border=1)
                elif text == "FrkWt":
                    cellR(w, 6, fmt2(getattr(d, "frkwt", 0)), border=1)
                elif text == "Diff Wt":
                    cellR(w, 6, fmt2(d.diffwt), border=1)
                elif text == "Lot No":
                    lot_lbl = fit_text(d.lotno or "", w)
                    pdf.cell(w, 6, lot_lbl, border=1, align="C")
            pdf.ln(6)

    # overall totals - Formatted in an executive grid card container
    sales_list = list(sales)
    overall = sales.aggregate(
        total_totalamt=Sum("totalamt"),
        total_batavamt=Sum("batavamt"),
        total_dramt=Sum("dramt"),
        total_netamt=Sum("netamt"),
    )
    tot_other = sum((s.other if getattr(s, 'other_sign', '-') == '+' else -s.other) for s in sales_list)
    tot_advance = sum((s.advance if getattr(s, 'advance_sign', '-') == '+' else -s.advance) for s in sales_list)

    overall_tbwt = SaleDetails.objects.filter(salemaster__in=sales).aggregate(
        total_tbwt=Sum("tbwt")
    )["total_tbwt"] or 0
    overall_frkwt = SaleDetails.objects.filter(salemaster__in=sales).aggregate(
        total_frkwt=Sum("frkwt")
    )["total_frkwt"] or 0

    # Ensure page break if bottom summary cards cannot fit
    if pdf.get_y() > 165:
        pdf.add_page()
    else:
        pdf.ln(4)

    # Summary Container
    pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 10)
    pdf.cell(0, 6, "Report Financial & Weight Summary", ln=1)
    pdf.ln(1)

    cards = [
        ("Gross Total Amount", fmt2(overall['total_totalamt'] or 0)),
        ("Batav Deduction", fmt2(overall['total_batavamt'] or 0)),
        ("DR / Brokerage", fmt2(overall['total_dramt'] or 0)),
        ("Net Amount Payable/Receivable", fmt2(overall['total_netamt'] or 0)),
        ("Other Charges (+/-)", fmt2(tot_other)),
        ("Advance Paid / Recd", fmt2(tot_advance)),
        ("Total TBWt (Tare Wt)", fmt2(overall_tbwt)),
        ("Total FrkWt (Freight Wt)", fmt2(overall_frkwt)),
    ]

    card_w = 69.25
    card_h = 13
    y_start_cards = pdf.get_y()
    for idx, (label, val) in enumerate(cards):
        r_i = idx // 4
        c_i = idx % 4
        bx = 10 + c_i * card_w
        by = y_start_cards + r_i * (card_h + 2)

        pdf.set_xy(bx, by)
        is_net = (idx == 3)
        if is_net:
            pdf.set_fill_color(235, 245, 255)
            pdf.set_draw_color(120, 160, 220)
        else:
            pdf.set_fill_color(248, 250, 252)
            pdf.set_draw_color(210, 220, 235)

        pdf.rect(bx, by, card_w - 2, card_h, style='DF')

        # Label
        pdf.set_xy(bx + 2, by + 1.5)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 7.5)
        pdf.set_text_color(100, 115, 130)
        pdf.cell(card_w - 6, 4, label, 0, 0, "L")

        # Value
        pdf.set_xy(bx + 2, by + 6)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 9.5)
        if is_net:
            pdf.set_text_color(10, 70, 160)
        else:
            pdf.set_text_color(20, 30, 45)
        pdf.cell(card_w - 6, 5, val, 0, 0, "R")

    pdf.set_text_color(0, 0, 0)
    pdf.set_xy(10, y_start_cards + 2 * (card_h + 2) + 2)

    # finalize (bytes -> HttpResponse)
        # finalize (bytes/str -> HttpResponse) — robust for different fpdf versions
    pdf.alias_nb_pages()
    filename = f"sale_report_{start_date}_{end_date}.pdf"

    out = pdf.output(dest="S")  # may return str, bytes or bytearray
    if isinstance(out, str):
        pdf_bytes = out.encode("latin-1", "replace")
    elif isinstance(out, bytearray):
        pdf_bytes = bytes(out)
    else:
        # already bytes
        pdf_bytes = out

    resp = HttpResponse(pdf_bytes, content_type="application/pdf")
    resp["Content-Disposition"] = f'inline; filename="{filename}"'
    return resp


@login_required
def sale_invoice_pdf(request, invno):
    """
    Generate professional printable A4 PDF for SaleMaster #invno and its items.
    """
    sale = get_object_or_404(
        SaleMaster.objects.select_related("party", "broker", "firm", "org"),
        invno=invno,
        org=request.current_org
    )
    details = SaleDetails.objects.filter(salemaster=sale).select_related("item")

    pdf = get_unicode_pdf(orientation="P", unit="mm", format="A4")
    font_name = getattr(pdf, "default_font_name", "Helvetica")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_margins(15, 15, 15)
    pdf.add_page()

    # Top org / header
    org_name = getattr(sale.org, "name", str(sale.org)) if sale.org else "INVOICE"
    pdf.set_font(font_name, "B", 16)
    pdf.cell(0, 8, str(org_name), ln=1)

    pdf.set_font(font_name, "B", 11)
    pdf.cell(0, 6, "SALE INVOICE", ln=1)
    pdf.ln(2)

    # Invoice meta box
    pdf.set_font(font_name, "", 9)
    pdf.cell(24, 6, "Invoice No:", 0, 0)
    pdf.set_font(font_name, "B", 9)
    pdf.cell(66, 6, str(sale.invno), 0, 0)
    pdf.set_font(font_name, "", 9)
    pdf.cell(20, 6, "Date:", 0, 0)
    pdf.set_font(font_name, "B", 9)
    pdf.cell(0, 6, sale.invdate.strftime("%d-%m-%Y") if sale.invdate else "-", 0, 1)

    def draw_meta_row(label_left, val_left, label_right, val_right, left_val_w=66, right_lbl_w=20):
        start_y = pdf.get_y()
        start_x = 15
        lbl_w = 24

        # Left label
        pdf.set_xy(start_x, start_y)
        pdf.set_font(font_name, "", 9)
        pdf.cell(lbl_w, 5, label_left, 0, 0)

        # Left value (multi-line dynamic wrapping)
        pdf.set_font(font_name, "B", 9)
        x_val = start_x + lbl_w
        pdf.set_xy(x_val, start_y)
        pdf.multi_cell(left_val_w, 4.5, str(val_left or "-"), border=0, align="L")
        end_y_left = pdf.get_y()

        # Right label & value
        x_right = x_val + left_val_w + 2
        pdf.set_xy(x_right, start_y)
        pdf.set_font(font_name, "", 9)
        pdf.cell(right_lbl_w, 5, label_right, 0, 0)
        pdf.set_font(font_name, "B", 9)
        val_right_w = pdf.w - 15 - (x_right + right_lbl_w)
        pdf.multi_cell(val_right_w, 4.5, str(val_right or "-"), border=0, align="L")
        end_y_right = pdf.get_y()

        next_y = max(end_y_left, end_y_right, start_y + 5.5) + 0.8
        pdf.set_xy(start_x, next_y)
        return next_y

    party_name = sale.party.partyname if sale.party else "-"
    veh_no = sale.vehicleno or "-"
    firm_name = sale.firm.firmname if sale.firm else "-"
    broker_name = sale.broker.brokername if sale.broker else "-"

    draw_meta_row("Party:", party_name, "Vehicle:", veh_no)
    draw_meta_row("Firm:", firm_name, "Broker:", broker_name)

    if getattr(sale, "awakno", None):
        pdf.set_font(font_name, "", 9)
        pdf.cell(24, 6, "Awak No:", 0, 0)
        pdf.set_font(font_name, "B", 9)
        pdf.cell(40, 6, str(sale.awakno), 0, 0)
    if getattr(sale, "extra", None):
        pdf.set_font(font_name, "", 9)
        pdf.cell(20, 6, "RST No:", 0, 0)
        pdf.set_font(font_name, "B", 9)
        pdf.cell(0, 6, str(sale.extra), 0, 1)
    elif getattr(sale, "awakno", None):
        pdf.ln(6)

    pdf.ln(2)

    # Pre-scan details to determine column visibility
    details_list = list(details)
    has_lot = any(bool(getattr(d, 'lotno', None) and str(d.lotno).strip() and str(d.lotno).strip() != '-') for d in details_list)
    has_bn = any(float(getattr(d, 'bn', 0) or 0) > 0 for d in details_list)
    has_bo = any(float(getattr(d, 'bo', 0) or 0) > 0 for d in details_list)
    has_tbwt = any(float(getattr(d, 'tbwt', 0) or 0) > 0 for d in details_list)

    # Base printable width: 180mm (A4 width 210 - 30 margins)
    # Dynamically build columns and allocate width cleanly
    col_defs = []
    if has_lot:
        col_defs.append(("Lot No", 22, "L", lambda d: str(d.lotno or "-")))
    col_defs.append(("Item", 45, "L", lambda d: str(d.item.item_name if d.item else "")))
    col_defs.append(("Bora", 18, "R", lambda d: (f"{d.bora:.0f} (0.58)" if getattr(d, 'bora_type', 'RETURN') == 'PURCHASE' and float(getattr(d, 'bnwt', 0) or 0.58) == 0.58 else (f"{d.bora:.0f} ({float(getattr(d, 'bnwt', 0)):.2f})" if getattr(d, 'bora_type', 'RETURN') == 'PURCHASE' else f"{d.bora:.0f}"))))
    if has_bn:
        col_defs.append(("BN", 15, "R", lambda d: f"{d.bn:.0f}"))
    if has_bo:
        col_defs.append(("BO", 15, "R", lambda d: f"{d.bo:.0f}"))
    if has_tbwt:
        col_defs.append(("TBWt", 18, "R", lambda d: f"{d.tbwt:.2f}"))
    col_defs.append(("Net Qty", 25, "R", lambda d: f"{d.qty:.2f}"))
    col_defs.append(("Rate", 22, "R", lambda d: f"{d.rate:.2f}"))
    col_defs.append(("Amount", 28, "R", lambda d: f"{d.amount:.2f}"))

    # Scale column widths proportionally to exactly 180mm
    total_w = sum(w for _, w, _, _ in col_defs)
    widths = [round((w / total_w) * 180.0, 1) for _, w, _, _ in col_defs]
    diff = 180.0 - sum(widths)
    widths[-1] = round(widths[-1] + diff, 1)

    pdf.set_fill_color(230, 240, 255)
    pdf.set_draw_color(180, 195, 215)
    pdf.set_line_width(0.2)
    pdf.set_font(font_name, "B", 8.5)
    for i, (h, _, _, _) in enumerate(col_defs):
        pdf.cell(widths[i], 7, h, border=1, align="C", fill=True)
    pdf.ln(7)

    # Table rows
    pdf.set_font(font_name, "", 8.5)
    for d in details_list:
        for i, (_, _, align, val_func) in enumerate(col_defs):
            pdf.cell(widths[i], 6, val_func(d), border=1, align=align)
        pdf.ln(6)

    pdf.ln(4)

    # Totals block on right side
    right_x = pdf.w - 15 - 85
    pdf.set_x(right_x)

    lines = [
        ("Gross Amount", f"{sale.totalamt:.2f}"),
    ]
    batav_val = getattr(sale, 'batavamt', 0) or 0
    if batav_val:
        lines.append((f"Batav ({sale.batavpercent:.2f}%) (-)", f"{batav_val:.2f}"))
    if getattr(sale, 'bora_amt', 0):
        # Build breakdown text if available
        purchase_items = [d for d in details if getattr(d, 'bora_type', 'RETURN') == 'PURCHASE' and getattr(d, 'bora_amt', 0)]
        if len(purchase_items) == 1:
            pi = purchase_items[0]
            bora_label = f"Bora Amount ({pi.bora_rate:.2f} x {pi.bn:.0f}) (+)"
        elif len(purchase_items) > 1:
            tot_bn = sum(getattr(d, 'bn', 0) for d in purchase_items)
            avg_rate = (sale.bora_amt / tot_bn) if tot_bn else Decimal('0')
            bora_label = f"Bora Amount ({avg_rate:.2f} x {tot_bn:.0f}) (+)"
        else:
            bora_label = "Bora Amount (+)"
        lines.append((bora_label, f"{sale.bora_amt:.2f}"))
    dr_val = getattr(sale, 'dramt', 0) or 0
    if dr_val:
        lines.append((f"Dalali ({sale.dr:.2f}/Q) (-)", f"{dr_val:.2f}"))
    qi_val = getattr(sale, 'qi', 0) or 0
    if qi_val:
        lines.append(("Per Lot Expenses (-)", f"{qi_val:.2f}"))
    other_val = getattr(sale, 'other', 0) or 0
    if other_val:
        lines.append((f"Other ({getattr(sale, 'other_sign', '-')})", f"{other_val:.2f}"))
    adv_val = getattr(sale, 'advance', 0) or 0
    if adv_val:
        lines.append((f"Advance ({getattr(sale, 'advance_sign', '-')})", f"{adv_val:.2f}"))
    lines.append(("Net Amount", f"{sale.netamt:.2f}"))

    for label, val in lines:
        pdf.set_x(right_x)
        is_net = (label == "Net Amount")
        pdf.set_font(font_name, "B" if is_net else "", 9)
        pdf.cell(56, 6, label, border=0, align="R")
        pdf.cell(29, 6, val, border=0, align="R")
        pdf.ln(6)

    # Footer note
    pdf.ln(4)
    pdf.set_x(15)
    pdf.set_font(font_name, "I", 8)
    pdf.cell(0, 5, "This is a system generated invoice.", 0, 1)

    buf = io.BytesIO()
    pdf.output(buf)
    buf.seek(0)
    resp = HttpResponse(buf.read(), content_type="application/pdf")
    from django.utils.text import slugify
    party_slug = slugify(sale.party.partyname if sale.party else "party") or "party"
    resp["Content-Disposition"] = f'inline; filename="sale_invoice_{sale.invno}_{party_slug}.pdf"'
    return resp


@login_required
def sale_search_view(request):
    """
    SaleDetails search (UPDATED as per new UI).

    GET params supported:
      - lotno
      - partyname   (SaleMaster.party.partyname)
      - invno       (SaleMaster.invno)

    Results show:
      Lot No, Party Name, Broker, Firm, Invoice No

    Ordered by SaleMaster.invdate desc.
    Limited to 500 records.
    """

    qs = SaleDetails.objects.select_related(
        'salemaster',
        'salemaster__party',
        'salemaster__broker',
        'salemaster__firm'
    )

   

    # S. No. filter
    sno = request.GET.get('sno') or request.GET.get('serial_no')
    if sno:
        qs = qs.filter(salemaster__serial_no__icontains=sno)

    # Awak No. / Jawak No. filter
    awakno = request.GET.get('awakno') or request.GET.get('jawakno')
    if awakno:
        qs = qs.filter(
            Q(salemaster__awakno__icontains=awakno) |
            Q(salemaster__extra__icontains=awakno)
        )
        from django.db.models import Case, When, IntegerField
        qs = qs.annotate(
            awak_rank=Case(
                When(salemaster__awakno=awakno, then=0),
                When(salemaster__awakno__istartswith=awakno, then=1),
                default=2,
                output_field=IntegerField()
            )
        )

    # Party Name filter (MAIN SEARCH)
    partyname = request.GET.get('partyname')
    if partyname:
        qs = qs.filter(
            salemaster__party__partyname__icontains=partyname
        )

    brokername = request.GET.get('brokername')
    if brokername:
        qs = qs.filter(
            salemaster__broker__brokername__icontains=brokername
        )

    firmname = request.GET.get('firmname')
    if firmname:
        qs = qs.filter(
            salemaster__firm__firmname__icontains=firmname
        )

    
    # Final ordering & limit
    if awakno:
        sales = qs.order_by('awak_rank', '-salemaster__invdate')[:500]
    else:
        sales = qs.order_by('-salemaster__invdate')[:500]

    return render(
        request,
        'brokerapp/sale_search.html',
        {'sales': sales}
    )
    

@login_required
def purchase_search_view(request):
    """
    PurchaseDetails search (UPDATED as per new UI).

    GET params supported:
      - partyname   (PurchaseMaster.party.partyname)
      - brokername  (PurchaseMaster.broker.brokername)
      - firmname    (PurchaseMaster.firm.firmname)

    Results show:
      Lot No, Party Name, Broker, Firm, Invoice No

    Ordered by PurchaseMaster.invdate desc.
    Limited to 500 records.
    """

    qs = PurchaseDetails.objects.select_related(
        'purchasemaster',
        'purchasemaster__party',
        'purchasemaster__broker',
        'purchasemaster__firm'
    )

    # S. No. filter
    sno = request.GET.get('sno') or request.GET.get('serial_no')
    if sno:
        qs = qs.filter(purchasemaster__serial_no__icontains=sno)

    # Awak No. / Jawak No. filter
    awakno = request.GET.get('awakno') or request.GET.get('jawakno')
    if awakno:
        qs = qs.filter(
            Q(purchasemaster__awakno__icontains=awakno) |
            Q(purchasemaster__extra__icontains=awakno)
        )
        from django.db.models import Case, When, IntegerField
        qs = qs.annotate(
            awak_rank=Case(
                When(purchasemaster__awakno=awakno, then=0),
                When(purchasemaster__awakno__istartswith=awakno, then=1),
                default=2,
                output_field=IntegerField()
            )
        )

    # Party filter
    partyname = request.GET.get('partyname')
    if partyname:
        qs = qs.filter(
            purchasemaster__party__partyname__icontains=partyname
        )

    # Broker filter
    brokername = request.GET.get('brokername')
    if brokername:
        qs = qs.filter(
            purchasemaster__broker__brokername__icontains=brokername
        )

    # Firm filter
    firmname = request.GET.get('firmname')
    if firmname:
        qs = qs.filter(
            purchasemaster__firm__firmname__icontains=firmname
        )

    # Final ordering & limit
    if awakno:
        purchases = qs.order_by('awak_rank', '-purchasemaster__invdate')[:500]
    else:
        purchases = qs.order_by('-purchasemaster__invdate')[:500]

    return render(
        request,
        'brokerapp/purchase_search.html',
        {'purchases': purchases}
    )



@login_required
def bardana_report(request):
    start_date = request.GET.get("start_date")
    end_date = request.GET.get("end_date")
    party_id = request.GET.get("party")
    broker_id = request.GET.get("broker")
    report_type = request.GET.get("report_type", "date")  # date / party / broker

    # Default date = today
    if not start_date:
        start_date = date.today().strftime("%Y-%m-%d")
    if not end_date:
        end_date = date.today().strftime("%Y-%m-%d")

    # Base queryset (ORG SCOPED via salemaster__org)
    details = (
        SaleDetails.objects
        .select_related('salemaster', 'item', 'salemaster__party', 'salemaster__broker')
        .filter(
            salemaster__org=request.current_org,
            salemaster__invdate__gte=parse_date(start_date),
            salemaster__invdate__lte=parse_date(end_date)
        )
        .order_by('salemaster__invdate')
    )

    # Party / Broker filters (within org)
    if party_id and party_id != "all":
        details = details.filter(salemaster__party__pk=party_id)
    if broker_id and broker_id != "all":
        # allow pk or name
        if details.filter(salemaster__broker__pk=broker_id).exists():
            details = details.filter(salemaster__broker__pk=broker_id)
        else:
            details = details.filter(salemaster__broker__brokername=broker_id)

    # Prepare grouped data
    report_data = []

    if report_type == "date":
        group_values = details.values_list('salemaster__invdate', flat=True).distinct()
        for g in group_values:
            group_details = details.filter(salemaster__invdate=g)
            totals = group_details.aggregate(
                total_bn=Sum('bn'),
                total_bo=Sum('bo'),
                total_return_bags=Sum('bora', filter=Q(bora_type='RETURN')),
            )
            report_data.append({
                "group": g.strftime("%d-%m-%Y"),
                "items": group_details,
                "total_bn": totals["total_bn"] or 0,
                "total_bo": totals["total_bo"] or 0,
                "total_return_bags": totals["total_return_bags"] or 0,
            })

    elif report_type == "party":
        group_values = details.values_list('salemaster__party__partyname', flat=True).distinct()
        for g in group_values:
            group_details = details.filter(salemaster__party__partyname=g)
            totals = group_details.aggregate(
                total_bn=Sum('bn'),
                total_bo=Sum('bo'),
                total_return_bags=Sum('bora', filter=Q(bora_type='RETURN')),
            )
            report_data.append({
                "group": g,
                "items": group_details,
                "total_bn": totals["total_bn"] or 0,
                "total_bo": totals["total_bo"] or 0,
                "total_return_bags": totals["total_return_bags"] or 0,
            })

    elif report_type == "broker":
        group_values = details.values_list('salemaster__broker__brokername', flat=True).distinct()
        for g in group_values:
            group_details = details.filter(salemaster__broker__brokername=g)
            totals = group_details.aggregate(
                total_bn=Sum('bn'),
                total_bo=Sum('bo'),
                total_return_bags=Sum('bora', filter=Q(bora_type='RETURN')),
            )
            report_data.append({
                "group": g or "No Broker",
                "items": group_details,
                "total_bn": totals["total_bn"] or 0,
                "total_bo": totals["total_bo"] or 0,
                "total_return_bags": totals["total_return_bags"] or 0,
            })

    # ORG-scoped dropdown lists
    parties = HeadParty.objects.filter(org=request.current_org).order_by("partyname")
    brokers = Broker.objects.filter(org=request.current_org).order_by("brokername")

    context = {
        "report_data": report_data,
        "parties": parties,
        "brokers": brokers,
        "start_date": start_date,
        "end_date": end_date,
        "selected_party": party_id if party_id != "all" else None,
        "selected_broker": broker_id if broker_id != "all" else None,
        "report_type": report_type,
    }
    return render(request, "brokerapp/bardana_report.html", context)


@login_required
def bardana_report_pdf(request):
    """
    Generate professional printable Landscape A4 PDF for Bardana Report.
    Includes grouped items (Date, Party, Broker) with BN, BO, Return Bags, Item name,
    and displays group totals.
    """
    start_date = request.GET.get("start_date") or date.today().strftime("%Y-%m-%d")
    end_date = request.GET.get("end_date") or date.today().strftime("%Y-%m-%d")
    party_id = request.GET.get("party")
    broker_id = request.GET.get("broker")
    report_type = request.GET.get("report_type", "date")

    details = (
        SaleDetails.objects
        .select_related('salemaster', 'item', 'salemaster__party', 'salemaster__broker')
        .filter(
            salemaster__org=request.current_org,
            salemaster__invdate__gte=parse_date(start_date),
            salemaster__invdate__lte=parse_date(end_date)
        )
        .order_by('salemaster__invdate')
    )

    if party_id and party_id != "all":
        details = details.filter(salemaster__party__pk=party_id)
    if broker_id and broker_id != "all":
        if details.filter(salemaster__broker__pk=broker_id).exists():
            details = details.filter(salemaster__broker__pk=broker_id)
        else:
            details = details.filter(salemaster__broker__brokername=broker_id)

    report_data = []

    if report_type == "date":
        group_values = details.values_list('salemaster__invdate', flat=True).distinct()
        for g in group_values:
            group_details = details.filter(salemaster__invdate=g)
            totals = group_details.aggregate(
                total_bn=Sum('bn'),
                total_bo=Sum('bo'),
                total_return_bags=Sum('bora', filter=Q(bora_type='RETURN')),
            )
            report_data.append({
                "group": g.strftime("%d-%m-%Y"),
                "items": group_details,
                "total_bn": totals["total_bn"] or 0,
                "total_bo": totals["total_bo"] or 0,
                "total_return_bags": totals["total_return_bags"] or 0,
            })

    elif report_type == "party":
        group_values = details.values_list('salemaster__party__partyname', flat=True).distinct()
        for g in group_values:
            group_details = details.filter(salemaster__party__partyname=g)
            totals = group_details.aggregate(
                total_bn=Sum('bn'),
                total_bo=Sum('bo'),
                total_return_bags=Sum('bora', filter=Q(bora_type='RETURN')),
            )
            report_data.append({
                "group": g,
                "items": group_details,
                "total_bn": totals["total_bn"] or 0,
                "total_bo": totals["total_bo"] or 0,
                "total_return_bags": totals["total_return_bags"] or 0,
            })

    elif report_type == "broker":
        group_values = details.values_list('salemaster__broker__brokername', flat=True).distinct()
        for g in group_values:
            group_details = details.filter(salemaster__broker__brokername=g)
            totals = group_details.aggregate(
                total_bn=Sum('bn'),
                total_bo=Sum('bo'),
                total_return_bags=Sum('bora', filter=Q(bora_type='RETURN')),
            )
            report_data.append({
                "group": g or "No Broker",
                "items": group_details,
                "total_bn": totals["total_bn"] or 0,
                "total_bo": totals["total_bo"] or 0,
                "total_return_bags": totals["total_return_bags"] or 0,
            })

    pdf = get_unicode_pdf(orientation="L", unit="mm", format="A4")
    font_name = getattr(pdf, "default_font_name", "Helvetica")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    # Title & Subtitle
    pdf.set_font(font_name, "B", 14)
    org_name = getattr(request.current_org, "name", "") if hasattr(request, "current_org") else ""
    if org_name:
        pdf.cell(0, 7, str(org_name), ln=1, align="C")
    pdf.cell(0, 8, "Bardana Report", ln=1, align="C")
    pdf.set_font(font_name, "", 9)
    hdr = f"From {start_date} To {end_date} | Type: {report_type.title()} Wise | Generated: {timezone.now().strftime('%d-%m-%Y %I:%M %p')}"
    pdf.cell(0, 6, hdr, ln=1, align="C")
    pdf.ln(3)

    def fit_text(txt, max_w, padding=2.0):
        s = "" if txt is None else str(txt).strip()
        target_w = max_w - padding
        if pdf.get_string_width(s) <= target_w:
            return s
        while len(s) > 1 and pdf.get_string_width(s + "...") > target_w:
            s = s[:-1]
        return s + "..." if s else ""

    # Column widths budget: 20 + 55 + 50 + 25 + 25 + 25 + 28 + 49 = 277mm Landscape
    cols = [
        ("Date", 20, "C"),
        ("Party", 55, "L"),
        ("Broker", 50, "L"),
        ("Bora Type", 25, "C"),
        ("BN", 25, "R"),
        ("BO", 25, "R"),
        ("Return Bags", 28, "R"),
        ("Item", 49, "L"),
    ]

    def draw_table_header():
        pdf.set_fill_color(225, 235, 250)
        pdf.set_draw_color(180, 195, 215)
        pdf.set_line_width(0.2)
        pdf.set_font(font_name, "B", 9)
        for name, w, align in cols:
            pdf.cell(w, 7, name, border=1, align="C", fill=True)
        pdf.ln(7)
        pdf.set_font(font_name, "", 8.5)

    grand_bn = Decimal("0")
    grand_bo = Decimal("0")
    grand_return = Decimal("0")

    if not report_data:
        pdf.ln(10)
        pdf.set_font(font_name, "I", 11)
        pdf.cell(0, 8, "No records found for selected filters.", ln=1, align="C")
    else:
        for group in report_data:
            # Group banner
            if pdf.get_y() > 175:
                pdf.add_page()

            pdf.set_font(font_name, "B", 9.5)
            pdf.set_fill_color(230, 235, 245)
            pdf.set_draw_color(180, 195, 215)
            pdf.cell(0, 7, f"  Group: {group['group']}", border=1, ln=1, fill=True)

            draw_table_header()

            pdf.set_font(font_name, "", 8.5)
            for d in group["items"]:
                if pdf.get_y() > 185:
                    pdf.add_page()
                    draw_table_header()

                date_str = d.salemaster.invdate.strftime("%d-%m-%Y") if d.salemaster and d.salemaster.invdate else "-"
                party_str = fit_text(d.salemaster.party.partyname if d.salemaster and d.salemaster.party else "-", 55)
                broker_str = fit_text(d.salemaster.broker.brokername if d.salemaster and d.salemaster.broker else "-", 50)
                type_str = "Purchase" if d.bora_type == "PURCHASE" else "Return"
                bn_str = f"{float(d.bn or 0):,.2f}"
                bo_str = f"{float(d.bo or 0):,.2f}"
                ret_val = float(d.bora or 0) if d.bora_type == "RETURN" else 0.0
                ret_str = f"{ret_val:,.0f}"
                item_str = fit_text(d.item.item_name if d.item else "-", 49)

                pdf.cell(20, 6, date_str, border=1, align="C")
                pdf.cell(55, 6, f" {party_str}", border=1, align="L")
                pdf.cell(50, 6, f" {broker_str}", border=1, align="L")
                pdf.cell(25, 6, type_str, border=1, align="C")
                pdf.cell(25, 6, bn_str, border=1, align="R")
                pdf.cell(25, 6, bo_str, border=1, align="R")
                pdf.cell(28, 6, ret_str, border=1, align="R")
                pdf.cell(49, 6, f" {item_str}", border=1, align="L")
                pdf.ln(6)

            # Group Total Row
            pdf.set_font(font_name, "B", 8.5)
            pdf.set_fill_color(245, 247, 250)
            pdf.cell(150, 6, "Group Total:", border=1, align="R", fill=True)
            pdf.cell(25, 6, f"{float(group['total_bn']):,.2f}", border=1, align="R", fill=True)
            pdf.cell(25, 6, f"{float(group['total_bo']):,.2f}", border=1, align="R", fill=True)
            pdf.cell(28, 6, f"{float(group['total_return_bags']):,.0f}", border=1, align="R", fill=True)
            pdf.cell(49, 6, "", border=1, fill=True)
            pdf.ln(9)

            grand_bn += Decimal(str(group['total_bn']))
            grand_bo += Decimal(str(group['total_bo']))
            grand_return += Decimal(str(group['total_return_bags']))

        # Overall Grand Total Box
        if pdf.get_y() > 170:
            pdf.add_page()
        pdf.set_font(font_name, "B", 9)
        pdf.set_fill_color(225, 235, 250)
        pdf.cell(150, 7, "OVERALL TOTAL:", border=1, align="R", fill=True)
        pdf.cell(25, 7, f"{float(grand_bn):,.2f}", border=1, align="R", fill=True)
        pdf.cell(25, 7, f"{float(grand_bo):,.2f}", border=1, align="R", fill=True)
        pdf.cell(28, 7, f"{float(grand_return):,.0f}", border=1, align="R", fill=True)
        pdf.cell(49, 7, "", border=1, fill=True)
        pdf.ln(7)

    buf = io.BytesIO()
    pdf.output(buf)
    buf.seek(0)
    resp = HttpResponse(buf.read(), content_type="application/pdf")
    filename = f"bardana_report_{start_date}_{end_date}.pdf"
    resp["Content-Disposition"] = f'inline; filename="{filename}"'
    return resp


@login_required
def purchase_form(request, invno=None):
    """
    Render purchase form. If invno provided, load purchase + details (scoped to current org).
    """
    assert getattr(request, "current_org", None) is not None, "current_org missing"
    purchase = None
    purchase_items_json = "[]"
    today_date = date.today().strftime("%Y-%m-%d")

    if invno:
        # must belong to current org
        purchase = get_object_or_404(PurchaseMaster, invno=invno, org=request.current_org)
        details = PurchaseDetails.objects.filter(purchasemaster=purchase)
        items_data = []
        for d in details:
            items_data.append({
                "item_id": d.item.pk,
                "item_name": d.item.item_name,
                "bora": float(d.bora),
                "bora_type": getattr(d, "bora_type", "RETURN") or "RETURN",
                "bora_rate": float(getattr(d, "bora_rate", 0) or 0),
                "bora_amt": float(getattr(d, "bora_amt", 0) or 0),
                "bn": float(d.bn),
                "bnwt": float(d.bnwt),
                "bo": float(d.bo),
                "bowt": float(d.bowt),
                "tbwt": float(getattr(d, "tbwt", 0)),          # NEW: TBWt like sale
                "totalbora": float(d.bn * d.bnwt + d.bo * d.bowt),
                "qty": float(d.qty),
                "rate": float(d.rate),
                "amt": float(d.amount),
                "partywt": float(d.partywt),
                "millwt": float(d.millwt),
                "diffwt": float(d.diffwt),
                "frkwt": float(getattr(d, "frkwt", 0)),        # NEW: FrkWt like sale
                "lotno": d.lotno or "",
            })
        purchase_items_json = json.dumps(items_data)

    # next invoice number — per ORG
    next_invno = PurchaseMaster.objects.filter(org=request.current_org).aggregate(Max("invno"))['invno__max']
    next_invno = (next_invno + 1) if next_invno else 1

    # calculate next suggested serial_no max(serial_no) + 1 if numeric
    next_serial_no = 1
    existing_serials = PurchaseMaster.objects.filter(org=request.current_org).values_list("serial_no", flat=True)
    numeric_serials = []
    for s_val in existing_serials:
        if s_val and str(s_val).strip().isdigit():
            numeric_serials.append(int(str(s_val).strip()))
    if numeric_serials:
        next_serial_no = max(numeric_serials) + 1

    # Firms: try to scope to current_org if Firm has org FK, otherwise return all firms
    try:
        firms_qs = Firm.objects.filter(org=request.current_org).order_by('firmname')
    except Exception:
        firms_qs = Firm.objects.all().order_by('firmname')

    context = {
        "purchase": purchase,
        "is_edit": bool(invno),
        "purchase_items_json": purchase_items_json,
        "next_invno": next_invno,
        "next_serial_no": next_serial_no,
        "today_date": today_date,
        # only current org choices
        "items": HeadItem.objects.filter(org=request.current_org).order_by('item_name'),
        "parties": HeadParty.objects.filter(org=request.current_org).order_by('partyname'),
        "brokers": Broker.objects.filter(org=request.current_org).order_by('brokername'),
        "firms": firms_qs,
        "awak_books": AwakBook.objects.filter(org=request.current_org).select_related('firm').order_by('firm__firmname', 'book_no'),
    }
    return render(request, "brokerapp/purchase.html", context)


def render_purchase_form_with_preserved_data(request, post_data, error_msg, invno=None, error_field='awakno'):
    """
    Re-renders purchase.html with request.POST data and items preserved on validation error,
    preventing user input loss and highlighting error field.
    """
    messages.error(request, error_msg)

    party_pk = post_data.get("party")
    broker_pk = post_data.get("broker")
    firm_pk = post_data.get("firm")

    party_obj = None
    if party_pk:
        try:
            party_obj = HeadParty.objects.filter(pk=party_pk, org=request.current_org).first()
        except Exception:
            pass

    broker_obj = None
    if broker_pk:
        try:
            broker_obj = Broker.objects.filter(pk=broker_pk, org=request.current_org).first()
        except Exception:
            pass

    firm_obj = None
    if firm_pk:
        try:
            firm_obj = Firm.objects.filter(pk=firm_pk).first()
        except Exception:
            pass

    invdate_val = post_data.get("invdate")
    invdate_obj = None
    if invdate_val:
        try:
            invdate_obj = datetime.strptime(invdate_val, "%Y-%m-%d").date()
        except Exception:
            invdate_obj = None

    class PseudoPurchase:
        def __init__(self):
            self.invno = invno if invno else post_data.get("invno", "")
            self.serial_no = post_data.get("serial_no", "")
            self.invdate = invdate_obj or date.today()
            self.awakno = post_data.get("awakno", "")
            self.vehicleno = post_data.get("vehicleno", "")
            self.extra = post_data.get("rst_no", "")
            self.party = party_obj
            self.broker = broker_obj
            self.firm = firm_obj
            self.totalamt = to_decimal(post_data.get("totalamt", 0))
            self.bora_amt = to_decimal(post_data.get("bora_amt", 0))
            self.batavpercent = to_decimal(post_data.get("batavpercent", 0))
            self.batavamt = to_decimal(post_data.get("batavamt", 0))
            self.dr = to_decimal(post_data.get("dr", 0))
            self.dramt = to_decimal(post_data.get("dramt", 0))
            self.dr_party = to_decimal(post_data.get("dr_party", 0))
            self.dramt_party = to_decimal(post_data.get("dramt_party", 0))
            self.qi = to_decimal(post_data.get("qi", 0))
            self.other = to_decimal(post_data.get("other", 0))
            self.other_sign = post_data.get("other_sign", "-")
            self.total = to_decimal(post_data.get("total", 0))
            self.advance = to_decimal(post_data.get("advance", 0))
            self.advance_sign = post_data.get("advance_sign", "-")
            self.netamt = to_decimal(post_data.get("netamt", 0))
            self.remark = post_data.get("remark", "")

    pseudo_purchase = PseudoPurchase()
    items_json = post_data.get("items_json") or "[]"

    try:
        firms_qs = Firm.objects.filter(org=request.current_org).order_by('firmname')
    except Exception:
        firms_qs = Firm.objects.all().order_by('firmname')

    context = {
        "purchase": pseudo_purchase,
        "is_edit": bool(invno),
        "purchase_items_json": items_json,
        "next_invno": post_data.get("invno", 1),
        "next_serial_no": post_data.get("serial_no", 1),
        "today_date": post_data.get("invdate", date.today().strftime("%Y-%m-%d")),
        "items": HeadItem.objects.filter(org=request.current_org).order_by('item_name'),
        "parties": HeadParty.objects.filter(org=request.current_org).order_by('partyname'),
        "brokers": Broker.objects.filter(org=request.current_org).order_by('brokername'),
        "firms": firms_qs,
        "awak_books": AwakBook.objects.filter(org=request.current_org).select_related('firm').order_by('firm__firmname', 'book_no'),
        "error_field": error_field,
    }
    return render(request, "brokerapp/purchase.html", context)

def apply_sign(amount, sign):
    return -amount if sign == 'MINUS' else amount


@transaction.atomic
@login_required
def save_purchase(request):
    """
    Save a new PurchaseMaster and its PurchaseDetails — scoped to current org.
    Also sends invoice email with attached PDF (like Sale).
    """
    assert getattr(request, "current_org", None) is not None, "current_org missing"

    if request.method != "POST":
        return redirect("purchase_form_new")

    try:
        # -------- Header fields --------
        invno = request.POST.get("invno", "").strip()
        serial_no = request.POST.get("serial_no", "").strip()
        if not serial_no:
            messages.error(request, "Serial No (S. No.) is mandatory. Please enter the receipt serial number.")
            return redirect("purchase_form_new")

        invdate_str = request.POST.get("invdate")
        invdate = (
            datetime.strptime(invdate_str, "%Y-%m-%d").date()
            if invdate_str else date.today()
        )
        awakno = request.POST.get("awakno", "").strip()
        if not awakno:
            messages.error(request, "Awak Number is mandatory. Please enter Awak Number before saving.")
            return redirect("purchase_form_new")
        extra = request.POST.get("rst_no", "").strip()
        party_pk = request.POST.get("party")
        broker_pk = request.POST.get("broker")
        firm_pk = request.POST.get("firm")
        vehicleno = request.POST.get("vehicleno", "").strip()

        # -------- Items JSON --------
        items_json = request.POST.get("items_json") or "[]"
        items = json.loads(items_json)
        if not items:
            messages.error(request, "Add at least one item before saving.")
            return redirect("purchase_form_new")

        # -------- Totals (same style as Sale) --------
        total_amt = Decimal("0")
        for it in items:
            total_amt += to_decimal(it.get("amt", 0))

        batavpercent = to_decimal(request.POST.get("batavpercent", 0))
        batavamt = to_decimal(request.POST.get("batavamt", 0))
        

        dr = to_decimal(request.POST.get("dr", 0))
        dramt = abs(to_decimal(request.POST.get("dramt", 0)))
        dr_party = to_decimal(request.POST.get("dr_party", 0))
        dramt_party = abs(to_decimal(request.POST.get("dramt_party", 0)))
        
        bora_amt = to_decimal(request.POST.get("bora_amt", 0))
        qi = to_decimal(request.POST.get("qi", 0))
        other = to_decimal(request.POST.get("other", 0))    
        other_sign = request.POST.get("other_sign", "-")
        advance = to_decimal(request.POST.get("advance", 0))
        advance_sign = request.POST.get("advance_sign", "-")

        # In Purchase: Batav is deducted (- batavamt), Dalali is added (+ dramt), Dalali Party is deducted (- dramt_party)
        if other_sign == "+":
            total = (total_amt + bora_amt - batavamt + dramt - dramt_party - qi + other).quantize(Decimal("0.01"))
        else:
            total = (total_amt + bora_amt - batavamt + dramt - dramt_party - qi - other).quantize(Decimal("0.01"))

        if advance_sign == "+":
            netamt = (total + advance).quantize(Decimal("0.01"))
        else:
            netamt = (total - advance).quantize(Decimal("0.01"))


        # -------- Resolve FKs within same org --------
        party = get_object_or_404(HeadParty, pk=party_pk, org=request.current_org)
        broker = get_object_or_404(Broker, pk=broker_pk, org=request.current_org)

        firm = None
        if firm_pk:
            firm_fields = [f.name for f in Firm._meta.get_fields()]
            if "org" in firm_fields:
                firm = get_object_or_404(Firm, pk=firm_pk, org=request.current_org)
            else:
                firm = get_object_or_404(Firm, pk=firm_pk)

        # Awak validation
        awak_book_pk = request.POST.get("awak_book")
        awak_book = AwakBook.objects.filter(pk=awak_book_pk, org=request.current_org).first() if awak_book_pk else None
        valid_awak, awak_err = validate_awak_no(awakno, firm, request.current_org, entry_type='PURCHASE', awak_book=awak_book)
        if not valid_awak:
            return render_purchase_form_with_preserved_data(request, request.POST, awak_err, error_field='awakno')

        # -------- Create PurchaseMaster --------
        purchase = PurchaseMaster.objects.create(
            org=request.current_org,
            created_by=request.user,
            invno=invno,
            serial_no=serial_no,
            invdate=invdate,
            awakno=awakno,
            awak_book=awak_book,
            party=party,
            broker=broker,
            firm=firm,
            vehicleno=vehicleno,
            extra=extra,
            totalamt=total_amt.quantize(Decimal("0.01")),
            bora_amt=bora_amt,
            batavpercent=batavpercent,
            batavamt=batavamt,
            
            dr=dr,
            dramt=dramt,
            dr_party=dr_party,
            dramt_party=dramt_party,
            
            qi=qi,
            other=other,
            other_sign=other_sign,
            total=total,
            advance=advance,
            advance_sign=advance_sign,
            netamt=netamt,
            remark=request.POST.get("remark", "").strip(),
        )

        # -------- Create PurchaseDetails (per item) --------
        for it in items:
            item_id = it.get("item_id")
            item_obj = get_object_or_404(HeadItem, pk=item_id, org=request.current_org)
            # ✅ PURCHASE WEIGHT RULE (ONLY CHANGE)
            partywt = to_decimal(it.get("partywt", 0))
            millwt = to_decimal(it.get("millwt", 0))

            # Purchase: lower weight lena hai
            if partywt and millwt:
                final_wt = min(partywt, millwt)
            else:
                final_wt = partywt or millwt

            bora_val = to_decimal(it.get("bora", 0))
            bn_val = to_decimal(it.get("bn", 0))
            b_type = (it.get("bora_type") or "RETURN").upper()
            if b_type not in ("RETURN", "PURCHASE"):
                b_type = "RETURN"
            b_rate = to_decimal(it.get("bora_rate", 0)) if b_type == "PURCHASE" else Decimal("0")
            b_amt = (bora_val * b_rate) if b_type == "PURCHASE" else Decimal("0")

            item_amount = to_decimal(it.get("amt", 0))

            PurchaseDetails.objects.create(
                purchasemaster=purchase,
                item=item_obj,
                bora=bora_val,
                bora_type=b_type,
                bora_rate=b_rate,
                bora_amt=b_amt,
                bn=bn_val,
                bnwt=to_decimal(it.get("bnwt", 0)),
                bo=to_decimal(it.get("bo", 0)),
                bowt=to_decimal(it.get("bowt", 0)),
                tbwt=to_decimal(it.get("tbwt", 0)),      # TBWt field in model
                qty=to_decimal(it.get("qty", 0)),
                rate=to_decimal(it.get("rate", 0)),
                amount=item_amount,
                
                partywt=partywt,
                millwt=millwt,
                frkwt=final_wt,
                diffwt=(partywt - millwt) if partywt and millwt else Decimal("0"),
                lotno=it.get("lotno", "").strip(),
            )

        # -------------------------
        #  EMAIL + PROFESSIONAL PDF INVOICE (like Sale)
        # -------------------------
        send_email = request.POST.get("send_email") == "on"

        if send_email and party.email:
            if FPDF is None:
                messages.warning(
                    request,
                    "Invoice email ke liye 'fpdf' package chahiye. Install: pip install fpdf"
                )
            else:
                def safe_text(val, maxlen=None):
                    s = "" if val is None else str(val)
                    s = s.replace("—", "-").replace("–", "-")
                    s = "".join(ch if ord(ch) < 128 else "?" for ch in s)
                    return s[:maxlen] if maxlen else s

                try:
                    # ---------- 1) PDF ----------
                    pdf = FPDF("P", "mm", "A4")
                    pdf.set_auto_page_break(auto=True, margin=15)
                    pdf.set_margins(15, 15, 15)
                    pdf.add_page()

                    # Top org name
                    org_name = getattr(purchase.org, "name", str(purchase.org))
                    pdf.set_font("Helvetica", "B", 16)
                    pdf.cell(0, 8, safe_text(org_name, 60), ln=1)

                    pdf.set_font("Helvetica", "", 10)
                    pdf.cell(0, 6, safe_text("Purchase Invoice", 40), ln=1)
                    pdf.ln(2)

                    # Invoice meta
                    pdf.set_font("Helvetica", "", 10)
                    pdf.cell(28, 6, "Invoice No:", 0, 0)
                    pdf.cell(60, 6, safe_text(purchase.invno), 0, 0)
                    pdf.cell(20, 6, "Date:", 0, 0)
                    pdf.cell(0, 6, safe_text(purchase.invdate.strftime("%d-%m-%Y")), 0, 1)

                    pdf.cell(28, 6, "Party:", 0, 0)
                    pdf.cell(60, 6, safe_text(purchase.party.partyname, 40), 0, 0)
                    pdf.cell(20, 6, "Vehicle:", 0, 0)
                    pdf.cell(0, 6, safe_text(purchase.vehicleno or "-", 30), 0, 1)

                    pdf.cell(28, 6, "Firm:", 0, 0)
                    firm_label = getattr(purchase.firm, "firmname", "") if purchase.firm else ""
                    pdf.cell(60, 6, safe_text(firm_label, 40), 0, 0)
                    pdf.cell(20, 6, "Broker:", 0, 0)
                    pdf.cell(0, 6, safe_text(purchase.broker.brokername, 40), 0, 1)

                    pdf.ln(4)

                    # Items table
                    headers = ["Item", "Bora", "TBWt", "Qty", "FrkWt", "Rate", "Amount", "LotNo"]
                    widths  = [45,   15,    18,    15,    18,     22,    25,      22]

                    pdf.set_font("Helvetica", "B", 9)
                    for i, h in enumerate(headers):
                        pdf.cell(widths[i], 7, safe_text(h, 20), border=1, align="C")
                    pdf.ln(7)

                    pdf.set_font("Helvetica", "", 9)
                    details_qs = PurchaseDetails.objects.filter(purchasemaster=purchase).select_related("item")

                    for d in details_qs:
                        row = [
                            safe_text(d.item.item_name, 30),
                            safe_text(f"{d.bora:.0f}", 5),
                            safe_text(f"{d.tbwt:.2f}", 10),
                            safe_text(f"{d.qty:.2f}", 10),
                            safe_text(f"{d.frkwt:.2f}", 10),
                            safe_text(f"{d.rate:.2f}", 10),
                            safe_text(f"{d.amount:.2f}", 12),
                            safe_text(d.lotno or "", 12),
                        ]
                        for i, v in enumerate(row):
                            align = "R" if i in (1, 2, 3, 4, 5, 6) else "L"
                            pdf.cell(widths[i], 7, v, border=1, align=align)
                        pdf.ln(7)

                    pdf.ln(3)

                    # Totals on right side
                    pdf.set_font("Helvetica", "", 9)
                    right_x = pdf.w - 15 - 60   # 60mm wide totals box
                    pdf.set_xy(right_x, pdf.get_y())

                    lines = [
                        ("Total Amount",    purchase.totalamt),
                        (f"Batav ({purchase.batavpercent:.2f}%)", purchase.batavamt),
                        (f"Dr ({purchase.dr:.2f}%)", purchase.dramt),
                        (f"Dalali Party ({purchase.dr_party:.2f}%) (-)", purchase.dramt_party),
                        ("QI + Other",      purchase.qi + purchase.other),
                        ("Advance",         purchase.advance),
                        ("Net Amount",      purchase.netamt),
                    ]
                    for label, val in lines:
                        pdf.cell(35, 6, safe_text(label, 30), border=0, align="R")
                        pdf.cell(25, 6, f"{val:.2f}", border=0, align="R")
                        pdf.ln(6)

                    # Footer
                    pdf.ln(4)
                    pdf.set_x(15)
                    pdf.set_font("Helvetica", "I", 8)
                    pdf.cell(0, 5, "This is a system generated invoice.", 0, 1)

                    buf = io.BytesIO()
                    pdf.output(buf)
                    buf.seek(0)
                    pdf_bytes = buf.read()

                    safe_party = "".join(
                        ch if ord(ch) < 128 else "?" for ch in party.partyname
                    )[:40]

                    # ---------- 2) Email with attached PDF ----------
                    subject = f"Purchase Invoice #{purchase.invno}"
                    body = (
                        f"Dear {party.partyname},\n\n"
                        "Please find your purchase invoice attached as PDF.\n\n"
                        f"Total Amount: {purchase.totalamt:.2f}\n"
                        f"Net Amount  : {purchase.netamt:.2f}\n\n"
                        "Thank you."
                    )

                    email = EmailMessage(
                        subject,
                        body,
                        settings.DEFAULT_FROM_EMAIL,
                        [party.email],
                    )
                    email.attach(
                        f"purchase_{purchase.invno}_{safe_party}.pdf",
                        pdf_bytes,
                        "application/pdf",
                    )
                    email.send(fail_silently=False)

                except Exception as e:
                    messages.warning(request, f"Purchase saved but invoice email not sent: {e}")

        messages.success(request, "Purchase entry saved successfully!")
        if request.POST.get("save_action") == "save_and_print":
            return redirect("purchase_invoice_pdf", invno=purchase.invno)
        next_url = request.POST.get("next") or request.GET.get("next")
        if next_url:
            return redirect(next_url)
        return redirect("purchasedata")

    except Exception as e:
        messages.error(request, f"Error saving purchase: {e}")
        return redirect("purchase_form_new")


@transaction.atomic
@login_required
def update_purchase(request, invno):
    """
    Update an existing PurchaseMaster and its PurchaseDetails — with email + PDF.
    """
    assert getattr(request, "current_org", None) is not None, "current_org missing"
    purchase = get_object_or_404(PurchaseMaster, invno=invno, org=request.current_org)

    if request.method != "POST":
        return redirect("purchase_form_update", invno=invno)

    try:
        # ---------- HEADER ----------
        invno = request.POST.get("invno", "").strip()
        serial_no = request.POST.get("serial_no", "").strip()
        if not serial_no:
            messages.error(request, "Serial No (S. No.) is mandatory. Please enter the receipt serial number.")
            return redirect("purchase_form_update", invno=invno)

        invdate_str = request.POST.get("invdate")
        invdate = (
            datetime.strptime(invdate_str, "%Y-%m-%d").date()
            if invdate_str else purchase.invdate
        )
        awakno = request.POST.get("awakno", "").strip()
        if not awakno:
            messages.error(request, "Awak Number is mandatory. Please enter Awak Number before saving.")
            return redirect("purchase_form_update", invno=invno)
        party_pk = request.POST.get("party")
        broker_pk = request.POST.get("broker")
        vehicleno = request.POST.get("vehicleno", "").strip()
        extra = request.POST.get("rst_no", "").strip()

        # ---------- ITEMS ----------
        items_json = request.POST.get("items_json") or "[]"
        items = json.loads(items_json)
        if not items:
            messages.error(request, "Add at least one item before saving.")
            return redirect("purchase_form_update", invno=invno)

        total_amt = Decimal("0")
        for it in items:
            total_amt += to_decimal(it.get("amt", 0))

        batavpercent = to_decimal(request.POST.get("batavpercent", 0))
        batavamt = to_decimal(request.POST.get("batavamt", 0))
        

        dr = to_decimal(request.POST.get("dr", 0))
        dramt = abs(to_decimal(request.POST.get("dramt", 0)))
        dr_party = to_decimal(request.POST.get("dr_party", 0))
        dramt_party = abs(to_decimal(request.POST.get("dramt_party", 0)))
        

        bora_amt = to_decimal(request.POST.get("bora_amt", 0))
        qi = to_decimal(request.POST.get("qi", 0))
        other = to_decimal(request.POST.get("other", 0))
        other_sign = request.POST.get("other_sign", "-")
        advance = to_decimal(request.POST.get("advance", 0))
        advance_sign = request.POST.get("advance_sign", "-")

        # In Purchase: Batav is deducted (- batavamt), Dalali is added (+ dramt), Dalali Party is deducted (- dramt_party)
        if other_sign == "+":
            total = (total_amt + bora_amt - batavamt + dramt - dramt_party - qi + other).quantize(Decimal("0.01"))
        else:
            total = (total_amt + bora_amt - batavamt + dramt - dramt_party - qi - other).quantize(Decimal("0.01"))

        if advance_sign == "+":
            netamt = (total + advance).quantize(Decimal("0.01"))
        else:
            netamt = (total - advance).quantize(Decimal("0.01"))


        # ---------- FOREIGN KEYS ----------
        party = get_object_or_404(HeadParty, pk=party_pk, org=request.current_org)
        broker = get_object_or_404(Broker, pk=broker_pk, org=request.current_org)

        firm = None
        firm_pk = request.POST.get("firm")
        if firm_pk:
            firm_fields = [f.name for f in Firm._meta.get_fields()]
            if "org" in firm_fields:
                firm = get_object_or_404(Firm, pk=firm_pk, org=request.current_org)
            else:
                firm = get_object_or_404(Firm, pk=firm_pk)

        # Awak validation
        awak_book_pk = request.POST.get("awak_book")
        awak_book = AwakBook.objects.filter(pk=awak_book_pk, org=request.current_org).first() if awak_book_pk else None
        valid_awak, awak_err = validate_awak_no(awakno, firm, request.current_org, exclude_purchase_invno=purchase.invno, entry_type='PURCHASE', awak_book=awak_book)
        if not valid_awak:
            return render_purchase_form_with_preserved_data(request, request.POST, awak_err, invno=purchase.invno, error_field='awakno')

        # ---------- UPDATE HEADER ----------
        purchase.invno = invno
        purchase.serial_no = serial_no
        purchase.invdate = invdate
        purchase.awakno = awakno
        purchase.awak_book = awak_book
        purchase.party = party
        purchase.broker = broker
        purchase.vehicleno = vehicleno
        purchase.extra = extra
        purchase.totalamt = total_amt.quantize(Decimal("0.01"))
        purchase.bora_amt = bora_amt
        purchase.batavpercent = batavpercent
        purchase.batavamt = batavamt

        purchase.dr = dr
        purchase.dramt = dramt
        purchase.dr_party = dr_party
        purchase.dramt_party = dramt_party
        purchase.qi = qi
        purchase.other = other
        purchase.other_sign = other_sign
        purchase.advance = advance
        purchase.advance_sign = advance_sign
        purchase.total = total
        purchase.netamt = netamt
        purchase.remark = request.POST.get("remark", "").strip()
        purchase.firm = firm
        purchase.save()

        # ---------- REPLACE DETAILS ----------
        PurchaseDetails.objects.filter(purchasemaster=purchase).delete()

        for it in items:
            item_obj = get_object_or_404(
                HeadItem, pk=it.get("item_id"), org=request.current_org)
                # ✅ PURCHASE UPDATE WEIGHT RULE
            partywt = to_decimal(it.get("partywt", 0))
            millwt = to_decimal(it.get("millwt", 0))

            # Purchase: lower weight lena hai
            if partywt and millwt:
                final_wt = min(partywt, millwt)
            else:
                final_wt = partywt or millwt
           
            bora_val = to_decimal(it.get("bora", 0))
            bn_val = to_decimal(it.get("bn", 0))
            b_type = (it.get("bora_type") or "RETURN").upper()
            if b_type not in ("RETURN", "PURCHASE"):
                b_type = "RETURN"
            b_rate = to_decimal(it.get("bora_rate", 0)) if b_type == "PURCHASE" else Decimal("0")
            b_amt = (bora_val * b_rate) if b_type == "PURCHASE" else Decimal("0")

            item_amount = to_decimal(it.get("amt", 0))

            PurchaseDetails.objects.create(
                purchasemaster=purchase,
                item=item_obj,
                bora=bora_val,
                bora_type=b_type,
                bora_rate=b_rate,
                bora_amt=b_amt,
                bn=bn_val,
                bnwt=to_decimal(it.get("bnwt", 0)),
                bo=to_decimal(it.get("bo", 0)),
                bowt=to_decimal(it.get("bowt", 0)),
                tbwt=to_decimal(it.get("tbwt", 0)),
                qty=to_decimal(it.get("qty", 0)),
                rate=to_decimal(it.get("rate", 0)),
                amount=item_amount,
                
                partywt=partywt,
                millwt=millwt,
                frkwt=final_wt,
                diffwt=(partywt - millwt) if partywt and millwt else Decimal("0"),
                lotno=it.get("lotno", "").strip(),
            )

        # ==========================================================
        #  EMAIL + PDF AFTER UPDATE (Same as save_purchase)
        # ==========================================================
        send_email = request.POST.get("send_email") == "on"

        if send_email and party.email:
            if FPDF is None:
                messages.warning(
                    request, "Invoice email ke liye FPDF install kare: pip install fpdf"
                )
            else:
                def safe_text(v, maxlen=None):
                    s = "" if v is None else str(v)
                    s = "".join(ch if ord(ch) < 128 else "?" for ch in s)
                    return s[:maxlen] if maxlen else s

                try:
                    # --- PDF ---
                    pdf = FPDF("P", "mm", "A4")
                    pdf.set_auto_page_break(auto=True, margin=15)
                    pdf.set_margins(15, 15, 15)
                    pdf.add_page()

                    # Header
                    pdf.set_font("Helvetica", "B", 16)
                    pdf.cell(0, 8, safe_text(purchase.org.name), ln=1)

                    pdf.set_font("Helvetica", "", 10)
                    pdf.cell(0, 6, "Purchase Invoice (Updated)", ln=1)

                    pdf.ln(2)

                    # Meta
                    pdf.cell(30, 6, "Invoice No:", 0, 0)
                    pdf.cell(50, 6, safe_text(purchase.invno), 0, 0)
                    pdf.cell(20, 6, "Date:", 0, 0)
                    pdf.cell(0, 6, purchase.invdate.strftime("%d-%m-%Y"), 0, 1)

                    pdf.cell(30, 6, "Party:", 0, 0)
                    pdf.cell(50, 6, safe_text(party.partyname), 0, 0)
                    pdf.cell(20, 6, "Vehicle:", 0, 0)
                    pdf.cell(0, 6, safe_text(purchase.vehicleno or "-"), 0, 1)

                    pdf.cell(30, 6, "Firm:", 0, 0)
                    pdf.cell(50, 6, safe_text(purchase.firm.firmname if purchase.firm else ""), 0, 0)
                    pdf.cell(20, 6, "Broker:", 0, 0)
                    pdf.cell(0, 6, safe_text(broker.brokername), 0, 1)

                    pdf.ln(4)

                    # Items table
                    headers = ["Item", "Bora", "TBWt", "Qty", "FrkWt", "Rate", "Amt", "Lot"]
                    widths  = [45, 15, 18, 15, 18, 22, 25, 22]

                    pdf.set_font("Helvetica", "B", 9)
                    for i, h in enumerate(headers):
                        pdf.cell(widths[i], 7, h, border=1, align="C")
                    pdf.ln(7)

                    pdf.set_font("Helvetica", "", 9)
                    for d in purchase.details.all():
                        row = [
                            safe_text(d.item.item_name, 30),
                            f"{d.bora:.0f}",
                            f"{d.tbwt:.2f}",
                            f"{d.qty:.2f}",
                            f"{d.frkwt:.2f}",
                            f"{d.rate:.2f}",
                            f"{d.amount:.2f}",
                            safe_text(d.lotno),
                        ]
                        for i, v in enumerate(row):
                            align = "R" if i > 0 else "L"
                            pdf.cell(widths[i], 7, v, border=1, align=align)
                        pdf.ln(7)

                    # Totals
                    pdf.ln(4)
                    pdf.set_x(pdf.w - 75)
                    pairs = [
                        ("Total", purchase.totalamt),
                        (f"Batav {purchase.batavpercent}%", purchase.batavamt),
                        (f"DR {purchase.dr}%", purchase.dramt),
                        (f"Dalali Party {purchase.dr_party}% (-)", purchase.dramt_party),
                        ("QI + Other", purchase.qi + purchase.other),
                        ("Advance", purchase.advance),
                        ("Net Amount", purchase.netamt),
                    ]
                    for label, val in pairs:
                        pdf.cell(35, 6, label, 0, 0, "R")
                        pdf.cell(25, 6, f"{val:.2f}", 0, 1, "R")

                    # Convert to bytes
                    buf = io.BytesIO()
                    pdf.output(buf)
                    buf.seek(0)
                    pdf_bytes = buf.read()

                    # Email
                    subject = f"Updated Purchase Invoice #{purchase.invno}"
                    body = (
                        f"Dear {party.partyname},\n\n"
                        "Your updated purchase invoice is attached.\n\n"
                        f"Net Amount: {purchase.netamt:.2f}\n\n"
                        "Thank you."
                    )

                    email = EmailMessage(
                        subject,
                        body,
                        settings.DEFAULT_FROM_EMAIL,
                        [party.email],
                    )
                    email.attach(
                        f"purchase_{purchase.invno}.pdf",
                        pdf_bytes,
                        "application/pdf",
                    )
                    email.send()

                except Exception as e:
                    messages.warning(request, f"Invoice updated but email not sent: {e}")

        messages.success(request, "Purchase entry updated successfully!")
        if request.POST.get("save_action") == "save_and_print":
            return redirect("purchase_invoice_pdf", invno=purchase.invno)
        next_url = request.POST.get("next") or request.GET.get("next")
        if next_url:
            return redirect(next_url)
        return redirect("purchasedata")

    except Exception as e:
        messages.error(request, f"Error updating purchase: {e}")
        return redirect("purchase_form_update", invno=invno)

#def purchase_data_view(request):
    """List of purchases (scoped to current org)."""
    assert getattr(request, "current_org", None) is not None, "current_org missing"
    purchases = PurchaseMaster.objects.filter(org=request.current_org).order_by("-invno")
    return render(request, "brokerapp/purchasedata.html", {
        "purchases": purchases,
        "today_date": date.today(),
    })

@login_required
def purchase_data_view(request):
    """List of purchases (scoped to current org) with column sorting."""

    assert getattr(request, "current_org", None) is not None, "current_org missing"

    sort = request.GET.get("sort", "-invno")

    allowed_sorts = [
        "invno", "-invno",
        "invdate", "-invdate",
        "party__partyname", "-party__partyname",
        "broker__brokername", "-broker__brokername",
        "firm__firmname", "-firm__firmname",
        "netamt", "-netamt",
    ]

    if sort not in allowed_sorts:
        sort = "-invno"

    purchases = _build_unified_register_rows(request.current_org, PurchaseMaster, "PURCHASE", sort=sort)

    return render(request, "brokerapp/purchasedata.html", {
        "purchases": purchases,
        "current_sort": sort,
        "today_date": date.today(),
    })


@login_required
def delete_purchase(request, invno):
    assert getattr(request, "current_org", None) is not None, "current_org missing"
    purchase = get_object_or_404(PurchaseMaster, invno=invno, org=request.current_org)
    purchase.delete()
    messages.success(request, "Purchase entry deleted successfully!")
    return redirect("purchasedata")

@login_required
def purchase_report(request):
    start_date = request.GET.get("start_date")
    end_date = request.GET.get("end_date")
    broker_id = request.GET.get("broker")
    firm_id = request.GET.get("firm")         # optional firm filter (pk or name)
    report_type = request.GET.get("report_type", "date")

    # Default date = today
    if not start_date:
        start_date = date.today().strftime("%Y-%m-%d")
    if not end_date:
        end_date = date.today().strftime("%Y-%m-%d")

    # Base queryset (ORG SCOPED) + prefetch details (with item) for the template
    purchases = (
        PurchaseMaster.objects
        .filter(org=request.current_org)
        .select_related("party", "broker", "firm")   # party, broker, firm for template/pdf access
        .prefetch_related(Prefetch("details", queryset=PurchaseDetails.objects.select_related("item")))
    )

    if start_date:
        purchases = purchases.filter(invdate__gte=parse_date(start_date))
    if end_date:
        purchases = purchases.filter(invdate__lte=parse_date(end_date))

    # Broker filter: allow pk or name, but scoped to org
    if broker_id and broker_id != "all":
        # try as primary key
        if purchases.filter(broker__pk=broker_id).exists():
            purchases = purchases.filter(broker__pk=broker_id)
        else:
            purchases = purchases.filter(broker__brokername=broker_id)

    # Firm filter: allow pk or name, scoped to org (only apply when provided and not "all")
    if firm_id and firm_id != "all":
        # try pk (firm FK)
        if purchases.filter(firm__pk=firm_id).exists():
            purchases = purchases.filter(firm__pk=firm_id)
        else:
            purchases = purchases.filter(firm__firmname=firm_id)

    purchases = purchases.order_by("invdate")

    report_data = []

    # --- Grouping & Aggregates ---
    if report_type == "date":
        grouped = purchases.values("invdate").annotate(
            total_totalamt=Sum("totalamt"),
            total_batavamt=Sum("batavamt"),
            total_dramt=Sum("dramt"),
            total_other=Sum("other"),
            total_total=Sum("total"),
            total_advance=Sum("advance"),
            total_netamt=Sum("netamt"),
        ).order_by("invdate")

        for g in grouped:
            group_purchases = purchases.filter(invdate=g["invdate"])
            # TBWt & FrkWt sum for this group (sum over details)
            tbwt_sum = PurchaseDetails.objects.filter(purchasemaster__in=group_purchases).aggregate(
                total_tbwt=Sum("tbwt")
            )["total_tbwt"] or 0
            frkwt_sum = PurchaseDetails.objects.filter(purchasemaster__in=group_purchases).aggregate(
                total_frkwt=Sum("frkwt")
            )["total_frkwt"] or 0

            g["total_tbwt"] = tbwt_sum
            g["total_frkwt"] = frkwt_sum

            report_data.append({
                "group": g["invdate"],
                "items": group_purchases,
                "totals": g
            })

    elif report_type == "broker":
        grouped = purchases.values("invdate", "broker__brokername").annotate(
            total_totalamt=Sum("totalamt"),
            total_batavamt=Sum("batavamt"),
            total_dramt=Sum("dramt"),
            total_other=Sum("other"),
            total_total=Sum("total"),
            total_advance=Sum("advance"),
            total_netamt=Sum("netamt"),
        ).order_by("invdate", "broker__brokername")

        for g in grouped:
            group_purchases = purchases.filter(
                invdate=g["invdate"],
                broker__brokername=g["broker__brokername"]
            )
            tbwt_sum = PurchaseDetails.objects.filter(purchasemaster__in=group_purchases).aggregate(
                total_tbwt=Sum("tbwt")
            )["total_tbwt"] or 0
            frkwt_sum = PurchaseDetails.objects.filter(purchasemaster__in=group_purchases).aggregate(
                total_frkwt=Sum("frkwt")
            )["total_frkwt"] or 0

            g["total_tbwt"] = tbwt_sum
            g["total_frkwt"] = frkwt_sum

            report_data.append({
                "group": f"{g['invdate']} - {g['broker__brokername'] or 'No Broker'}",
                "items": group_purchases,
                "totals": g
            })

    elif report_type == "firm":
        # Group by invdate + firm (firm may be null)
        grouped = purchases.values("invdate", "firm__firmname").annotate(
            total_totalamt=Sum("totalamt"),
            total_batavamt=Sum("batavamt"),
            total_dramt=Sum("dramt"),
            total_other=Sum("other"),
            total_total=Sum("total"),
            total_advance=Sum("advance"),
            total_netamt=Sum("netamt"),
        ).order_by("invdate", "firm__firmname")

        for g in grouped:
            firm_name = g.get("firm__firmname")  # may be None
            if firm_name is None:
                # purchases with NULL firm for that date
                group_purchases = purchases.filter(invdate=g["invdate"], firm__isnull=True)
                label_firm = "No Firm"
            else:
                group_purchases = purchases.filter(invdate=g["invdate"], firm__firmname=firm_name)
                label_firm = firm_name

            tbwt_sum = PurchaseDetails.objects.filter(purchasemaster__in=group_purchases).aggregate(
                total_tbwt=Sum("tbwt")
            )["total_tbwt"] or 0
            frkwt_sum = PurchaseDetails.objects.filter(purchasemaster__in=group_purchases).aggregate(
                total_frkwt=Sum("frkwt")
            )["total_frkwt"] or 0

            g["total_tbwt"] = tbwt_sum
            g["total_frkwt"] = frkwt_sum

            report_data.append({
                "group": f"{g['invdate']} - {label_firm}",
                "items": group_purchases,
                "totals": g
            })

    # Overall Totals (header-level) + TBWt + FrkWt across all details in the filtered set
    overall_totals = purchases.aggregate(
        total_totalamt=Sum("totalamt"),
        total_batavamt=Sum("batavamt"),
        total_dramt=Sum("dramt"),
        total_other=Sum("other"),
        total_total=Sum("total"),
        total_advance=Sum("advance"),
        total_netamt=Sum("netamt"),
    )
    overall_tbwt = PurchaseDetails.objects.filter(purchasemaster__in=purchases).aggregate(
        total_tbwt=Sum("tbwt")
    )["total_tbwt"] or 0
    overall_frkwt = PurchaseDetails.objects.filter(purchasemaster__in=purchases).aggregate(
        total_frkwt=Sum("frkwt")
    )["total_frkwt"] or 0

    overall_totals["total_tbwt"] = overall_tbwt
    overall_totals["total_frkwt"] = overall_frkwt

    # Dropdowns also ORG SCOPED
    brokers = Broker.objects.filter(org=request.current_org).order_by("brokername")

    try:
        firm_field_names = [f.name for f in Firm._meta.get_fields()]
        if 'org' in firm_field_names:
            firms = Firm.objects.filter(org=request.current_org).order_by('firmname')
        else:
            firms = Firm.objects.all().order_by('firmname')
    except Exception:
        firms = Firm.objects.all().order_by('firmname')

    context = {
        "report_data": report_data,
        "overall_totals": overall_totals,
        "start_date": start_date,
        "end_date": end_date,
        "brokers": brokers,
        "firms": firms,
        "selected_broker": broker_id if broker_id != "all" else None,
        "selected_firm": firm_id if firm_id != "all" else None,
        "report_type": report_type,
    }
    return render(request, "brokerapp/purchase_report.html", context)

# ===================== PDF (FPDF) =====================
@login_required
def purchase_report_pdf(request):
    """
    Generate Purchase Report PDF (FPDF) using current filters.
    Includes per-invoice detail rows with TBWt and FrkWt.
    Numbers are right-aligned with thousand separators.
    """
    # --- build same filtered queryset as HTML purchase report ---
    start_date = request.GET.get("start_date") or date.today().strftime("%Y-%m-%d")
    end_date = request.GET.get("end_date") or date.today().strftime("%Y-%m-%d")
    broker_id = request.GET.get("broker")
    firm_id = request.GET.get("firm")          # firm filter
    report_type = request.GET.get("report_type", "date")

    purchases = (
        PurchaseMaster.objects
        .filter(org=request.current_org)
        .select_related("party", "broker", "firm")   # party and firm selected for template/pdf access
        .prefetch_related(Prefetch("details", queryset=PurchaseDetails.objects.select_related("item")))
    )
    if start_date:
        purchases = purchases.filter(invdate__gte=parse_date(start_date))
    if end_date:
        purchases = purchases.filter(invdate__lte=parse_date(end_date))

    if broker_id and broker_id != "all":
        if purchases.filter(broker__pk=broker_id).exists():
            purchases = purchases.filter(broker__pk=broker_id)
        else:
            purchases = purchases.filter(broker__brokername=broker_id)

    # APPLY FIRM FILTER (same behavior as in HTML view)
    if firm_id and firm_id != "all":
        if purchases.filter(firm__pk=firm_id).exists():
            purchases = purchases.filter(firm__pk=firm_id)
        else:
            purchases = purchases.filter(firm__firmname=firm_id)

    purchases = purchases.order_by("invdate", "invno")

    # group-key helpers (just for headings)
    if report_type == "date":
        def group_key(p): return (p.invdate,)
    elif report_type == "broker":
        def group_key(p): return (p.invdate, p.broker.brokername if p.broker else "")
    else:  # report_type == "firm"
        def group_key(p): return (p.invdate, p.firm.firmname if p.firm else "")

    # --- FPDF setup ---
    pdf = get_unicode_pdf(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 13)
    pdf.cell(0, 8, "Purchase Report", ln=1, align="C")
    pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 9)
    hdr = f"From {start_date} To {end_date} | Generated: {timezone.now().strftime('%d-%m-%Y %I:%M %p')}"
    pdf.cell(0, 6, hdr, ln=1, align="C")
    pdf.ln(2)

    # --------- MICRO-POLISH HELPERS ----------
    def fmt2(v):
        """format number with commas & 2 decimals"""
        try:
            return f"{float(v):,.2f}"
        except Exception:
            return "0.00"

    def cellR(w, h, txt, **kw):
        """right-aligned numeric cell"""
        pdf.cell(w, h, txt, align="R", **kw)

    def fit_text(txt, max_w, padding=2.0):
        """Ensure text never overflows max_w in FPDF by trimming and appending ellipsis"""
        s = "" if txt is None else str(txt).strip()
        target_w = max_w - padding
        if pdf.get_string_width(s) <= target_w:
            return s
        while len(s) > 1 and pdf.get_string_width(s + "...") > target_w:
            s = s[:-1]
        return s + "..." if s else ""
    # -----------------------------------------

    # headers
    def draw_invoice_header():
        pdf.set_fill_color(225, 235, 250)
        pdf.set_draw_color(180, 195, 215)
        pdf.set_line_width(0.2)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 8.5)
        # Landscape A4 width: 297mm - 20mm margins = 277mm printable width
        # Invoice No (14), S.No (14), Date (18), Party (50), Broker (45), Firm (45), Total (18), Batav (15), DR (15), Other (15), Adv (14), Net (19) = 277mm
        cols = [
            ("Inv No", 14), ("S.No", 14), ("Date", 18), ("Party", 50), ("Broker", 45), ("Firm", 45),
            ("Total Amt", 18), ("Batav", 15), ("DR", 15),
            ("Other", 15), ("Adv", 14), ("Net", 19),
        ]
        for text, w in cols:
            pdf.cell(w, 7, text, border=1, align="C", fill=True)
        pdf.ln(7)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 8.5)

    # Pre-scan details to dynamically determine which detail columns are actually needed
    all_details = []
    for p in purchases:
        all_details.extend(list(p.details.all()))

    has_tbwt = any(float(getattr(d, 'tbwt', 0) or 0) > 0 for d in all_details)
    has_frk = any(float(getattr(d, 'frkwt', 0) or 0) > 0 for d in all_details)
    has_diff = any(float(getattr(d, 'diffwt', 0) or 0) > 0 for d in all_details)
    has_lot = any(bool(getattr(d, 'lotno', None) and str(d.lotno).strip()) for d in all_details)

    # Build dynamic detail columns based on actual data
    detail_cols = []
    fixed_detail_cols = [("Bora", 26, "R")]
    if has_tbwt:
        fixed_detail_cols.append(("TBWt", 22, "R"))
    fixed_detail_cols.extend([
        ("Net Qty", 28, "R"),
        ("Rate", 26, "R"),
        ("Amount", 32, "R")
    ])
    if has_frk:
        fixed_detail_cols.append(("FrkWt", 24, "R"))
    if has_diff:
        fixed_detail_cols.append(("Diff Wt", 22, "R"))
    if has_lot:
        fixed_detail_cols.append(("Lot No", 24, "C"))

    sum_fixed_w = sum(w for _, w, _ in fixed_detail_cols)
    item_col_w = 277 - sum_fixed_w
    detail_cols.append(("Item", item_col_w, "L"))
    detail_cols.extend(fixed_detail_cols)

    def draw_detail_header():
        pdf.set_fill_color(240, 244, 250)
        pdf.set_draw_color(200, 212, 228)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 8)
        for text, w, align in detail_cols:
            pdf.cell(w, 6, text, border=1, align=align if align != "L" else "C", fill=True)
        pdf.ln(6)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 8)

    current_group = None
    draw_invoice_header()

    for p in purchases:
        key = group_key(p)
        if current_group is None or key != current_group:
            # group band
            pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 9)
            if report_type == "date":
                grp_txt = f"Group: {key[0].strftime('%d-%m-%Y')}"
            elif report_type == "broker":
                grp_txt = f"Group: {key[0].strftime('%d-%m-%Y')}  |  Broker: {key[1] or 'No Broker'}"
            else:  # firm grouping
                grp_txt = f"Group: {key[0].strftime('%d-%m-%Y')}  |  Firm: {key[1] or 'No Firm'}"
            pdf.ln(2)
            pdf.set_fill_color(230, 235, 245)
            pdf.cell(0, 6, f"  {grp_txt}", ln=1, fill=True)
            pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 8.5)
            current_group = key

        # invoice header row: text left, numbers right (sum: 277mm)
        pdf.set_draw_color(180, 195, 215)
        pdf.cell(14, 7, str(p.invno), border=1, align="C")
        pdf.cell(14, 7, str(getattr(p, 'serial_no', '') or ''), border=1, align="C")
        pdf.cell(18, 7, p.invdate.strftime("%d-%m-%Y"), border=1, align="C")
        party_name = fit_text(p.party.partyname if getattr(p, "party", None) else "", 50)
        broker_name = fit_text(p.broker.brokername if p.broker else "", 45)
        firm_name = fit_text(p.firm.firmname if getattr(p, "firm", None) else "", 45)
        pdf.cell(50, 7, f" {party_name}", border=1, align="L")
        pdf.cell(45, 7, f" {broker_name}", border=1, align="L")
        pdf.cell(45, 7, f" {firm_name}", border=1, align="L")
        cellR(18, 7, fmt2(p.totalamt), border=1)
        cellR(15, 7, fmt2(p.batavamt), border=1)
        cellR(15, 7, fmt2(p.dramt), border=1)
        cellR(15, 7, fmt2(p.other), border=1)
        cellR(14, 7, fmt2(p.advance), border=1)
        cellR(19, 7, fmt2(p.netamt), border=1)
        pdf.ln(7)

        # details (sum: 277mm)
        draw_detail_header()
        pdf.set_draw_color(215, 220, 230)
        for d in p.details.all():
            for text, w, align in detail_cols:
                if text == "Item":
                    item_lbl = fit_text(d.item.item_name if getattr(d, 'item', None) else '', w)
                    pdf.cell(w, 6, f" {item_lbl}", border=1, align="L")
                elif text == "Bora":
                    cellR(w, 6, fmt2(d.bora), border=1)
                elif text == "TBWt":
                    cellR(w, 6, fmt2(d.tbwt), border=1)
                elif text == "Net Qty":
                    cellR(w, 6, fmt2(d.qty), border=1)
                elif text == "Rate":
                    cellR(w, 6, fmt2(d.rate), border=1)
                elif text == "Amount":
                    cellR(w, 6, fmt2(d.amount), border=1)
                elif text == "FrkWt":
                    cellR(w, 6, fmt2(getattr(d, "frkwt", 0)), border=1)
                elif text == "Diff Wt":
                    cellR(w, 6, fmt2(d.diffwt), border=1)
                elif text == "Lot No":
                    lot_lbl = fit_text(d.lotno or "", w)
                    pdf.cell(w, 6, lot_lbl, border=1, align="C")
            pdf.ln(6)

    # overall totals - Formatted in an executive grid card container
    purchases_list = list(purchases)
    overall = purchases.aggregate(
        total_totalamt=Sum("totalamt"),
        total_batavamt=Sum("batavamt"),
        total_dramt=Sum("dramt"),
        total_netamt=Sum("netamt"),
    )
    tot_other = sum((p.other if getattr(p, 'other_sign', '-') == '+' else -p.other) for p in purchases_list)
    tot_advance = sum((p.advance if getattr(p, 'advance_sign', '-') == '+' else -p.advance) for p in purchases_list)

    overall_tbwt = PurchaseDetails.objects.filter(purchasemaster__in=purchases).aggregate(
        total_tbwt=Sum("tbwt")
    )["total_tbwt"] or 0
    overall_frkwt = PurchaseDetails.objects.filter(purchasemaster__in=purchases).aggregate(
        total_frkwt=Sum("frkwt")
    )["total_frkwt"] or 0

    # Ensure page break if bottom summary cards cannot fit
    if pdf.get_y() > 165:
        pdf.add_page()
    else:
        pdf.ln(4)

    # Summary Container
    pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 10)
    pdf.cell(0, 6, "Report Financial & Weight Summary", ln=1)
    pdf.ln(1)

    cards = [
        ("Gross Total Amount", fmt2(overall['total_totalamt'] or 0)),
        ("Batav Deduction", fmt2(overall['total_batavamt'] or 0)),
        ("DR / Brokerage", fmt2(overall['total_dramt'] or 0)),
        ("Net Amount Payable/Receivable", fmt2(overall['total_netamt'] or 0)),
        ("Other Charges (+/-)", fmt2(tot_other)),
        ("Advance Paid / Recd", fmt2(tot_advance)),
        ("Total TBWt (Tare Wt)", fmt2(overall_tbwt)),
        ("Total FrkWt (Freight Wt)", fmt2(overall_frkwt)),
    ]

    card_w = 69.25
    card_h = 13
    y_start_cards = pdf.get_y()
    for idx, (label, val) in enumerate(cards):
        r_i = idx // 4
        c_i = idx % 4
        bx = 10 + c_i * card_w
        by = y_start_cards + r_i * (card_h + 2)

        pdf.set_xy(bx, by)
        is_net = (idx == 3)
        if is_net:
            pdf.set_fill_color(235, 245, 255)
            pdf.set_draw_color(120, 160, 220)
        else:
            pdf.set_fill_color(248, 250, 252)
            pdf.set_draw_color(210, 220, 235)

        pdf.rect(bx, by, card_w - 2, card_h, style='DF')

        # Label
        pdf.set_xy(bx + 2, by + 1.5)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "", 7.5)
        pdf.set_text_color(100, 115, 130)
        pdf.cell(card_w - 6, 4, label, 0, 0, "L")

        # Value
        pdf.set_xy(bx + 2, by + 6)
        pdf.set_font(getattr(pdf, "default_font_name", "Helvetica"), "B", 9.5)
        if is_net:
            pdf.set_text_color(10, 70, 160)
        else:
            pdf.set_text_color(20, 30, 45)
        pdf.cell(card_w - 6, 5, val, 0, 0, "R")

    pdf.set_text_color(0, 0, 0)
    pdf.set_xy(10, y_start_cards + 2 * (card_h + 2) + 2)

    # finalize (bytes/str/bytearray -> HttpResponse) — robust for different fpdf versions
    pdf.alias_nb_pages()
    filename = f"purchase_report_{start_date}_{end_date}.pdf"

    out = pdf.output(dest="S")  # may return str, bytes or bytearray
    if isinstance(out, str):
        pdf_bytes = out.encode("latin-1", "replace")
    elif isinstance(out, bytearray):
        pdf_bytes = bytes(out)
    else:
        pdf_bytes = out  # already bytes

    resp = HttpResponse(pdf_bytes, content_type="application/pdf")
    resp["Content-Disposition"] = f'inline; filename="{filename}"'
    return resp


@login_required
def purchase_invoice_pdf(request, invno):
    """
    Generate professional printable A4 PDF for PurchaseMaster #invno and its items.
    """
    purchase = get_object_or_404(
        PurchaseMaster.objects.select_related("party", "broker", "firm", "org"),
        invno=invno,
        org=request.current_org
    )
    details = PurchaseDetails.objects.filter(purchasemaster=purchase).select_related("item")

    pdf = get_unicode_pdf(orientation="P", unit="mm", format="A4")
    font_name = getattr(pdf, "default_font_name", "Helvetica")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_margins(15, 15, 15)
    pdf.add_page()

    # Top org / header
    org_name = getattr(purchase.org, "name", str(purchase.org)) if purchase.org else "INVOICE"
    pdf.set_font(font_name, "B", 16)
    pdf.cell(0, 8, str(org_name), ln=1)

    pdf.set_font(font_name, "B", 11)
    pdf.cell(0, 6, "PURCHASE INVOICE", ln=1)
    pdf.ln(2)

    # Invoice meta box
    pdf.set_font(font_name, "", 9)
    pdf.cell(24, 6, "Invoice No:", 0, 0)
    pdf.set_font(font_name, "B", 9)
    pdf.cell(66, 6, str(purchase.invno), 0, 0)
    pdf.set_font(font_name, "", 9)
    pdf.cell(20, 6, "Date:", 0, 0)
    pdf.set_font(font_name, "B", 9)
    pdf.cell(0, 6, purchase.invdate.strftime("%d-%m-%Y") if purchase.invdate else "-", 0, 1)

    def draw_meta_row(label_left, val_left, label_right, val_right, left_val_w=66, right_lbl_w=20):
        start_y = pdf.get_y()
        start_x = 15
        lbl_w = 24

        # Left label
        pdf.set_xy(start_x, start_y)
        pdf.set_font(font_name, "", 9)
        pdf.cell(lbl_w, 5, label_left, 0, 0)

        # Left value (multi-line dynamic wrapping)
        pdf.set_font(font_name, "B", 9)
        x_val = start_x + lbl_w
        pdf.set_xy(x_val, start_y)
        pdf.multi_cell(left_val_w, 4.5, str(val_left or "-"), border=0, align="L")
        end_y_left = pdf.get_y()

        # Right label & value
        x_right = x_val + left_val_w + 2
        pdf.set_xy(x_right, start_y)
        pdf.set_font(font_name, "", 9)
        pdf.cell(right_lbl_w, 5, label_right, 0, 0)
        pdf.set_font(font_name, "B", 9)
        val_right_w = pdf.w - 15 - (x_right + right_lbl_w)
        pdf.multi_cell(val_right_w, 4.5, str(val_right or "-"), border=0, align="L")
        end_y_right = pdf.get_y()

        next_y = max(end_y_left, end_y_right, start_y + 5.5) + 0.8
        pdf.set_xy(start_x, next_y)
        return next_y

    party_name = purchase.party.partyname if purchase.party else "-"
    veh_no = purchase.vehicleno or "-"
    firm_name = purchase.firm.firmname if purchase.firm else "-"
    broker_name = purchase.broker.brokername if purchase.broker else "-"

    draw_meta_row("Party:", party_name, "Vehicle:", veh_no)
    draw_meta_row("Firm:", firm_name, "Broker:", broker_name)

    if getattr(purchase, "awakno", None):
        pdf.set_font(font_name, "", 9)
        pdf.cell(24, 6, "Awak No:", 0, 0)
        pdf.set_font(font_name, "B", 9)
        pdf.cell(40, 6, str(purchase.awakno), 0, 0)
    if getattr(purchase, "extra", None):
        pdf.set_font(font_name, "", 9)
        pdf.cell(20, 6, "RST No:", 0, 0)
        pdf.set_font(font_name, "B", 9)
        pdf.cell(0, 6, str(purchase.extra), 0, 1)
    elif getattr(purchase, "awakno", None):
        pdf.ln(6)

    pdf.ln(2)

    # Pre-scan details to determine column visibility
    details_list = list(details)
    has_lot = any(bool(getattr(d, 'lotno', None) and str(d.lotno).strip() and str(d.lotno).strip() != '-') for d in details_list)
    has_bn = any(float(getattr(d, 'bn', 0) or 0) > 0 for d in details_list)
    has_bo = any(float(getattr(d, 'bo', 0) or 0) > 0 for d in details_list)
    has_tbwt = any(float(getattr(d, 'tbwt', 0) or 0) > 0 for d in details_list)

    # Base printable width: 180mm (A4 width 210 - 30 margins)
    # Dynamically build columns and allocate width cleanly
    col_defs = []
    if has_lot:
        col_defs.append(("Lot No", 22, "L", lambda d: str(d.lotno or "-")))
    col_defs.append(("Item", 45, "L", lambda d: str(d.item.item_name if d.item else "")))
    col_defs.append(("Bora", 18, "R", lambda d: (f"{d.bora:.0f} (0.58)" if getattr(d, 'bora_type', 'RETURN') == 'PURCHASE' and float(getattr(d, 'bnwt', 0) or 0.58) == 0.58 else (f"{d.bora:.0f} ({float(getattr(d, 'bnwt', 0)):.2f})" if getattr(d, 'bora_type', 'RETURN') == 'PURCHASE' else f"{d.bora:.0f}"))))
    if has_bn:
        col_defs.append(("BN", 15, "R", lambda d: f"{d.bn:.0f}"))
    if has_bo:
        col_defs.append(("BO", 15, "R", lambda d: f"{d.bo:.0f}"))
    if has_tbwt:
        col_defs.append(("TBWt", 18, "R", lambda d: f"{d.tbwt:.2f}"))
    col_defs.append(("Net Qty", 25, "R", lambda d: f"{d.qty:.2f}"))
    col_defs.append(("Rate", 22, "R", lambda d: f"{d.rate:.2f}"))
    col_defs.append(("Amount", 28, "R", lambda d: f"{d.amount:.2f}"))

    # Scale column widths proportionally to exactly 180mm
    total_w = sum(w for _, w, _, _ in col_defs)
    widths = [round((w / total_w) * 180.0, 1) for _, w, _, _ in col_defs]
    diff = 180.0 - sum(widths)
    widths[-1] = round(widths[-1] + diff, 1)

    pdf.set_fill_color(230, 240, 255)
    pdf.set_draw_color(180, 195, 215)
    pdf.set_line_width(0.2)
    pdf.set_font(font_name, "B", 8.5)
    for i, (h, _, _, _) in enumerate(col_defs):
        pdf.cell(widths[i], 7, h, border=1, align="C", fill=True)
    pdf.ln(7)

    # Table rows
    pdf.set_font(font_name, "", 8.5)
    for d in details_list:
        for i, (_, _, align, val_func) in enumerate(col_defs):
            pdf.cell(widths[i], 6, val_func(d), border=1, align=align)
        pdf.ln(6)

    pdf.ln(4)

    # Totals block on right side
    right_x = pdf.w - 15 - 85
    pdf.set_x(right_x)

    lines = [
        ("Gross Amount", f"{purchase.totalamt:.2f}"),
    ]
    batav_val = getattr(purchase, 'batavamt', 0) or 0
    if batav_val:
        lines.append((f"Batav ({purchase.batavpercent:.2f}%) (-)", f"{batav_val:.2f}"))
    if getattr(purchase, 'bora_amt', 0):
        purchase_items = [d for d in details if getattr(d, 'bora_type', 'RETURN') == 'PURCHASE' and getattr(d, 'bora_amt', 0)]
        if len(purchase_items) == 1:
            pi = purchase_items[0]
            bora_label = f"Bora Amount ({pi.bora_rate:.2f} x {pi.bn:.0f}) (+)"
        elif len(purchase_items) > 1:
            tot_bn = sum(getattr(d, 'bn', 0) for d in purchase_items)
            avg_rate = (purchase.bora_amt / tot_bn) if tot_bn else Decimal('0')
            bora_label = f"Bora Amount ({avg_rate:.2f} x {tot_bn:.0f}) (+)"
        else:
            bora_label = "Bora Amount (+)"
        lines.append((bora_label, f"{purchase.bora_amt:.2f}"))
    dr_val = getattr(purchase, 'dramt', 0) or 0
    if dr_val:
        lines.append((f"Dalali ({purchase.dr:.2f}/Q) (+)", f"{dr_val:.2f}"))
    dr_party_val = getattr(purchase, 'dramt_party', 0) or 0
    if dr_party_val:
        lines.append((f"Dalali Party ({purchase.dr_party:.2f}/Q) (-)", f"{dr_party_val:.2f}"))
    qi_val = getattr(purchase, 'qi', 0) or 0
    if qi_val:
        lines.append(("Per Lot Expenses (-)", f"{qi_val:.2f}"))
    other_val = getattr(purchase, 'other', 0) or 0
    if other_val:
        lines.append((f"Other ({getattr(purchase, 'other_sign', '-')})", f"{other_val:.2f}"))
    adv_val = getattr(purchase, 'advance', 0) or 0
    if adv_val:
        lines.append((f"Advance ({getattr(purchase, 'advance_sign', '-')})", f"{adv_val:.2f}"))
    lines.append(("Net Amount", f"{purchase.netamt:.2f}"))

    for label, val in lines:
        pdf.set_x(right_x)
        is_net = (label == "Net Amount")
        pdf.set_font(font_name, "B" if is_net else "", 9)
        pdf.cell(56, 6, label, border=0, align="R")
        pdf.cell(29, 6, val, border=0, align="R")
        pdf.ln(6)

    # Footer note
    pdf.ln(4)
    pdf.set_x(15)
    pdf.set_font(font_name, "I", 8)
    pdf.cell(0, 5, "This is a system generated invoice.", 0, 1)

    buf = io.BytesIO()
    pdf.output(buf)
    buf.seek(0)
    resp = HttpResponse(buf.read(), content_type="application/pdf")
    from django.utils.text import slugify
    party_slug = slugify(purchase.party.partyname if purchase.party else "party") or "party"
    resp["Content-Disposition"] = f'inline; filename="purchase_invoice_{purchase.invno}_{party_slug}.pdf"'
    return resp


@login_required
def party_view(request, pk=None):
    # Only fetch inside current org
    assert getattr(request, "current_org", None) is not None, "current_org missing"
    instance = None
    if pk:
        instance = get_object_or_404(HeadParty, pk=pk, org=request.current_org)

    if request.method == 'POST':
        # ⬇️ current_org पास करें
        form = PartyForm(request.POST, instance=instance, current_org=request.current_org)

        if form.is_valid():
            obj = form.save(commit=False)

            # Ensure party always belongs to selected org
            obj.org = request.current_org
            obj.save()

            if pk:
                messages.success(request, '✅ Party updated successfully!')
            else:
                messages.success(request, '✅ Party added successfully!')

            # ✅ Redirect logic simplified for Sale return
            next_page = request.GET.get('next')
            if next_page == 'sale':
                # user came from Sale page → go back to Sale after saving
                return redirect(reverse('sale_form_new'))
            elif next_page == 'purchase':
                return redirect(reverse('purchase_form_new'))
            elif next_page == 'daily':
                return redirect(reverse('daily_page'))

            # Default: stay on Party list (existing behavior)
            return redirect(f"{reverse('party')}?created_id={obj.pk}&created_name={quote(obj.partyname)}")

    else:
        # ⬇️ current_org पास करें
        form = PartyForm(instance=instance, current_org=request.current_org)

    # Show only current org parties
    # Base queryset (current org only)
    # Base queryset (current org only)
    parties = HeadParty.objects.filter(org=request.current_org)

    # -------- Sorting Only For Party Name & City --------
    sort = request.GET.get('sort', 'partyname')   # default sorting
    direction = request.GET.get('dir', 'asc')

    allowed_fields = ['partyname', 'city']   # ONLY these two allowed

    if sort not in allowed_fields:
        sort = 'partyname'

    if direction == 'desc':
        parties = parties.order_by(f'-{sort}')
    else:
        parties = parties.order_by(sort)
    # ----------- SORTING LOGIC END -----------

    return render(request, 'brokerapp/party.html', {
        'form': form,
        'parties': parties,
        'editing': pk is not None,
        'editing_id': pk,
        'current_sort': sort,
        'current_direction': direction,
    })



@login_required
def party_delete(request, pk):
    """Safely delete a Party — show message if linked to transactions."""
    party = get_object_or_404(HeadParty, pk=pk)
    party_name = party.partyname  # ✅ Save name before deleting
    try:
        party.delete()
        messages.success(request, f"✅ Party '{party_name}' deleted successfully!")
    except ProtectedError:
        messages.error(
            request,
            f"⚠️ Cannot delete '{party_name}' — it is linked to existing Jama or other entries."
        )
    return redirect('party')


@login_required
def broker_view(request, pk=None):
    # Only fetch inside current org (same as party_view)
    assert getattr(request, "current_org", None) is not None, "current_org missing"
    instance = None
    if pk:
        instance = get_object_or_404(Broker, pk=pk, org=request.current_org)

    if request.method == 'POST':
        # ⬇️ pass current_org into form
        form = BrokerForm(request.POST, instance=instance, current_org=request.current_org)

        if form.is_valid():
            obj = form.save(commit=False)

            # Ensure broker always belongs to selected org
            obj.org = request.current_org
            obj.save()

            if pk:
                messages.success(request, '✅ Broker updated successfully!')
            else:
                messages.success(request, '✅ Broker added successfully!')

            # ✅ Redirect logic simplified for Sale return
            next_page = request.GET.get('next')
            if next_page == 'sale':
                # user came from Sale page → go back to Sale after saving
                return redirect(reverse('sale_form_new'))
            elif next_page == 'purchase':
                return redirect(reverse('purchase_form_new'))
            elif next_page == 'daily':
                return redirect(reverse('daily_page'))

            # Default: stay on Broker list (existing behavior)
            return redirect(f"{reverse('broker')}?created_id={obj.pk}&created_name={quote(obj.brokername)}")

    else:
        # ⬇️ pass current_org into form
        form = BrokerForm(instance=instance, current_org=request.current_org)

    # Show only current org brokers
    # Base queryset
    brokers = Broker.objects.filter(org=request.current_org)

    # ---- Sorting (Broker Name only) ----
    sort = request.GET.get('sort', 'brokername')
    direction = request.GET.get('dir', 'asc')

    allowed_fields = ['brokername']

    if sort not in allowed_fields:
        sort = 'brokername'

    if direction == 'desc':
        brokers = brokers.order_by(f'-{sort}')
    else:
        brokers = brokers.order_by(sort)

    return render(request, 'brokerapp/broker.html', {
        'form': form,
        'brokers': brokers,
        'editing': pk is not None,
        'editing_id': pk,
        'current_sort': sort,
        'current_dir': direction,

    })
# Delete Broker
@login_required
def broker_delete(request, pk):
    """Safely delete a Broker — show warning if linked to transactions."""
    broker = get_object_or_404(Broker, pk=pk)
    broker_name = broker.brokername  # ✅ store name before delete

    try:
        broker.delete()
        messages.success(request, f"✅ Broker '{broker_name}' deleted successfully!")
    except ProtectedError:
        messages.error(
            request,
            f"⚠️ Cannot delete '{broker_name}' — it is linked to existing Jama or Naame entries."
        )

    return redirect('broker')

@login_required
def firm_view(request, pk=None):
    """
    Manage firms. Supports `?next=sale|purchase|daily` to return to calling form after save.
    """
    form = FirmForm()
    # Base queryset
    firms = Firm.objects.all()

    # ---- Sorting (Firm name only) ----
    sort = request.GET.get('sort', 'firmname')
    direction = request.GET.get('dir', 'asc')

    allowed_fields = ['firmname']

    if sort not in allowed_fields:
        sort = 'firmname'

    if direction == 'desc':
        firms = firms.order_by(f'-{sort}')
    else:
        firms = firms.order_by(sort)

    if request.method == 'POST':
        form = FirmForm(request.POST)

        if request.POST.get('action') == 'save':
            if form.is_valid():
                # keep behavior similar to other masters: allow attaching org if present
                obj = form.save(commit=False)
                if hasattr(obj, 'org') and getattr(request, 'current_org', None) is not None:
                    obj.org = request.current_org
                obj.save()

                messages.success(request, "Firm saved successfully!")

                # check return target
                next_page = request.GET.get('next')
                if next_page == 'sale':
                    return redirect(reverse('sale_form_new'))
                elif next_page == 'purchase':
                    return redirect(reverse('purchase_form_new'))
                elif next_page == 'daily':
                    return redirect(reverse('daily_page'))

                # default: stay on firm list but provide created_id/name for JS
                created_name = getattr(obj, 'firmname', getattr(obj, 'name', ''))
                return redirect(f"{reverse('firm')}?created_id={obj.pk}&created_name={quote(created_name)}")

        elif request.POST.get('action') == 'delete':
            name = request.POST.get('firmname') or request.POST.get('firm')
            if not name:
                messages.error(request, "No firm specified to delete.")
                return redirect('firm')

            try:
                obj = Firm.objects.get(firmname=name)
                obj.delete()
                messages.success(request, "Firm deleted successfully!")
                return redirect('firm')
            except Firm.DoesNotExist:
                messages.error(request, "Firm not found!")

    return render(request, 'brokerapp/firm.html', {
        'form': form,
        'firms': firms,
        'current_sort': sort,
        'current_dir': direction,
    })



@require_POST
@login_required
def firm_delete(request, pk):
    firm = get_object_or_404(Firm, pk=pk)
    firm.delete()
    messages.success(request, f"✅ Firm '{pk}' deleted.")
    return redirect(reverse('firm_list'))

@login_required
def dashboard(request):
    return render(request, 'brokerapp/dashboard.html')


@login_required
def item_view(request, pk=None):
    # Only fetch inside current org (same as party_view / broker_view)
    assert getattr(request, "current_org", None) is not None, "current_org missing"
    instance = None
    if pk:
        instance = get_object_or_404(HeadItem, pk=pk, org=request.current_org)

    if request.method == 'POST':
        action = request.POST.get('action')

        # ---- DELETE action ----
        if action == 'delete':
            # item_pk may be item_name (string PK) or provided via URL pk
            item_pk = request.POST.get('item_pk') or pk
            if not item_pk:
                messages.error(request, '❌ No item selected to delete.')
                return redirect(reverse('item'))

            try:
                obj_to_delete = get_object_or_404(HeadItem, pk=item_pk, org=request.current_org)
                obj_to_delete.delete()
                messages.success(request, '✅ Item deleted successfully!')
            except Exception as e:
                # catch FK/constraint errors or unexpected issues
                messages.error(request, f'❌ Could not delete item: {e}')
            return redirect(reverse('item'))

        # ---- SAVE / CREATE / UPDATE ----
        form = ItemForm(request.POST, instance=instance, current_org=request.current_org)

        if form.is_valid():
            obj = form.save(commit=False)
            # Ensure item always belongs to selected org
            obj.org = request.current_org
            obj.save()

            if pk:
                messages.success(request, '✅ Item updated successfully!')
            else:
                messages.success(request, '✅ Item added successfully!')

            # Redirect back to Sale if requested
            next_page = request.GET.get('next')
            if next_page == 'sale':
                return redirect(reverse('sale_form_new'))
            elif next_page == 'purchase':
                return redirect(reverse('purchase_form_new'))
            elif next_page == 'daily':
                return redirect(reverse('daily_page'))

            # Default: stay on Item list and pass created id/name for JS
            return redirect(f"{reverse('item')}?created_id={obj.pk}&created_name={quote(obj.item_name)}")
        else:
            messages.error(request, f"❌ Could not save item:\n{form.errors.as_text()}")
    else:
        # pass current_org into form on GET as well
        form = ItemForm(instance=instance, current_org=request.current_org)

    # Show only current org items
    # Base queryset (current org only)
    items = HeadItem.objects.filter(org=request.current_org)

    # ---- Sorting (Item Name only) ----
    sort = request.GET.get('sort', 'item_name')
    direction = request.GET.get('dir', 'asc')

    allowed_fields = ['item_name']

    if sort not in allowed_fields:
        sort = 'item_name'

    if direction == 'desc':
        items = items.order_by(f'-{sort}')
    else:
        items = items.order_by(sort)

    return render(request, 'brokerapp/item.html', {
        'form': form,
        'items': items,
        'editing': pk is not None,
        'editing_id': pk,
         'current_sort': sort,
        'current_dir': direction,


    })




@require_GET

@login_required
def daily_page_view(request):
    """
    Show Voucher Entry (Khata Entry) / Daily Page.
    Supports 3 modes:
      - mode: 'date', 'party', or 'broker' (default 'date' if not specified or unrecognized)
      - entity_id: party primary key or broker primary key
      - date: YYYY-MM-DD
    """
    mode = request.GET.get('mode', 'date').strip().lower()
    if mode not in ('date', 'party', 'broker'):
        mode = 'date'

    entity_id = request.GET.get('entity_id', '').strip()

    date_str = request.GET.get('date', '').strip()
    if date_str:
        try:
            selected_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            selected_date = timezone.localdate()
    else:
        selected_date = timezone.localdate()

    # Choices scoped to current org
    parties = HeadParty.objects.filter(org=request.current_org).order_by('partyname')
    brokers = Broker.objects.filter(org=request.current_org).order_by('brokername')

    # Firms for dropdown
    try:
        firm_field_names = [f.name for f in Firm._meta.get_fields()]
        if 'org' in firm_field_names:
            firms = Firm.objects.filter(org=request.current_org).order_by('firmname')
        else:
            firms = Firm.objects.all().order_by('firmname')
    except Exception:
        firms = Firm.objects.all().order_by('firmname')

    def serialize_entry(e):
        entry_date = None
        if getattr(e, 'daily_page', None) and getattr(e.daily_page, 'date', None):
            entry_date = e.daily_page.date.strftime('%Y-%m-%d')
        elif getattr(e, 'created_at', None):
            entry_date = e.created_at.strftime('%Y-%m-%d')

        party_name = ''
        if getattr(e, 'party', None):
            party_name = getattr(getattr(e, 'party', None), 'partyname', None) or str(e.party)
        else:
            party_name = getattr(e, 'party_name', '') or ''

        broker_name = ''
        if getattr(e, 'broker', None):
            broker_name = getattr(getattr(e, 'broker', None), 'brokername', None) or str(e.broker)
        else:
            broker_name = getattr(e, 'broker_name', '') or ''

        firm_name = ''
        if getattr(e, 'firm', None):
            firm_name = getattr(getattr(e, 'firm', None), 'firmname', None) or str(e.firm)
        else:
            firm_name = getattr(e, 'firm_name', '') or ''

        party_id_val = getattr(getattr(e, 'party', None), 'pk', '') or ''
        broker_id_val = getattr(getattr(e, 'broker', None), 'pk', '') or ''
        firm_id_val = getattr(getattr(e, 'firm', None), 'pk', '') or ''

        return {
            'entry_no': e.entry_no,
            'date': entry_date or (selected_date.strftime('%Y-%m-%d') if selected_date else ''),
            'party_id': party_id_val,
            'party_name': party_name,
            'broker_id': broker_id_val,
            'broker_name': broker_name,
            'firm_id': firm_id_val,
            'firm_name': firm_name,
            'through': getattr(e, 'through', '') or '',
            'amount': e.amount,
            'remark': e.remark or '',
        }

    jama_entries = []
    naame_entries = []
    selected_entity = None
    balance_info = None

    if mode == 'party' and entity_id:
        selected_entity = HeadParty.objects.filter(org=request.current_org, pk=entity_id).first()
        if selected_entity:
            jama_qs = JamaEntry.objects.filter(
                daily_page__org=request.current_org,
                party=selected_entity
            ).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')

            naame_qs = NaameEntry.objects.filter(
                daily_page__org=request.current_org,
                party=selected_entity
            ).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')

            jama_entries = [serialize_entry(j) for j in jama_qs]
            naame_entries = [serialize_entry(n) for n in naame_qs]

            # Calculate quick balance for party
            # Party Balance = (OpeningDr - OpeningCr) + Sales - Purchases + Naame - Jama
            op_dr = Decimal(str(getattr(selected_entity, 'openingdebit', 0) or 0))
            op_cr = Decimal(str(getattr(selected_entity, 'openingcredit', 0) or 0))
            opening = op_dr - op_cr
            sales_amt = SaleMaster.objects.filter(org=request.current_org, party=selected_entity).aggregate(t=Sum('netamt'))['t'] or Decimal('0')
            purchases_amt = PurchaseMaster.objects.filter(org=request.current_org, party=selected_entity).aggregate(t=Sum('netamt'))['t'] or Decimal('0')
            tot_jama = sum(Decimal(str(j['amount'] or 0)) for j in jama_entries)
            tot_naame = sum(Decimal(str(n['amount'] or 0)) for n in naame_entries)
            current_bal = opening + sales_amt - purchases_amt + tot_naame - tot_jama

            balance_info = {
                'entity_name': selected_entity.partyname,
                'mode': 'party',
                'tot_jama': tot_jama,
                'tot_naame': tot_naame,
                'current_balance': current_bal,
                'balance_type': 'Dr' if current_bal >= 0 else 'Cr',
                'abs_balance': abs(current_bal),
            }

    elif mode == 'broker' and entity_id:
        selected_entity = Broker.objects.filter(org=request.current_org, pk=entity_id).first()
        if selected_entity:
            jama_qs = JamaEntry.objects.filter(
                daily_page__org=request.current_org,
                broker=selected_entity
            ).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')

            naame_qs = NaameEntry.objects.filter(
                daily_page__org=request.current_org,
                broker=selected_entity
            ).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')

            jama_entries = [serialize_entry(j) for j in jama_qs]
            naame_entries = [serialize_entry(n) for n in naame_qs]

            # Quick balance for broker:
            # Opening + Naame + Sales(brokerage) - Jama - Purchases(brokerage)
            op_dr = Decimal(str(getattr(selected_entity, 'openingdebit', 0) or 0))
            op_cr = Decimal(str(getattr(selected_entity, 'openingcredit', 0) or 0))
            opening = op_dr - op_cr
            sales_dr = SaleMaster.objects.filter(org=request.current_org, broker=selected_entity).aggregate(t=Sum('netamt'))['t'] or Decimal('0')
            purch_cr = PurchaseMaster.objects.filter(org=request.current_org, broker=selected_entity).aggregate(t=Sum('netamt'))['t'] or Decimal('0')
            tot_jama = sum(Decimal(str(j['amount'] or 0)) for j in jama_entries)
            tot_naame = sum(Decimal(str(n['amount'] or 0)) for n in naame_entries)
            current_bal = opening + tot_naame + sales_dr - tot_jama - purch_cr

            balance_info = {
                'entity_name': selected_entity.brokername,
                'mode': 'broker',
                'tot_jama': tot_jama,
                'tot_naame': tot_naame,
                'current_balance': current_bal,
                'balance_type': 'Dr' if current_bal >= 0 else 'Cr',
                'abs_balance': abs(current_bal),
            }

    # If mode == 'date' or no entity is selected, load all entries for selected_date
    if mode == 'date' or not selected_entity:
        daily_page = DailyPage.objects.filter(
            org=request.current_org,
            date=selected_date
        ).first()

        if daily_page:
            try:
                jama_model = daily_page.jama_entries.model
                naame_model = daily_page.naame_entries.model

                def safe_select_qs(qs, model):
                    field_names = [f.name for f in model._meta.get_fields()]
                    rels = [name for name in ('party', 'broker', 'firm') if name in field_names]
                    if rels:
                        return qs.select_related(*rels).all()
                    return qs.all()

                jama_qs = safe_select_qs(daily_page.jama_entries, jama_model).order_by('entry_no')
                naame_qs = safe_select_qs(daily_page.naame_entries, naame_model).order_by('entry_no')
            except Exception:
                jama_qs = daily_page.jama_entries.all().order_by('entry_no')
                naame_qs = daily_page.naame_entries.all().order_by('entry_no')

            jama_entries = [serialize_entry(j) for j in jama_qs]
            naame_entries = [serialize_entry(n) for n in naame_qs]

    no_entries = not (jama_entries or naame_entries)

    context = {
        'selected_date': selected_date,
        'mode': mode,
        'entity_id': entity_id,
        'selected_entity': selected_entity,
        'balance_info': balance_info,
        'parties': parties,
        'brokers': brokers,
        'firms': firms,
        'jama_entries': jama_entries,
        'naame_entries': naame_entries,
        'no_entries': no_entries,
    }
    return render(request, 'brokerapp/daily_page.html', context)

    no_entries = not (jama_entries or naame_entries)

    context = {
        'selected_date': selected_date,
        'mode': mode,
        'entity_id': entity_id,
        'selected_entity': selected_entity,
        'balance_info': balance_info,
        'parties': parties,
        'brokers': brokers,
        'firms': firms,
        'jama_entries': jama_entries,
        'naame_entries': naame_entries,
        'no_entries': no_entries,
    }
    return render(request, 'brokerapp/daily_page.html', context)

@require_GET
@login_required
def daily_page_show(request):
    """
    JSON endpoint:
    Supports:
      - mode: 'party' or 'broker'
      - entity_id: party_id or broker_id
      - date: YYYY-MM-DD (optional; if missing -> today)
    Response: { "date": "...", "mode": "...", "entity_id": "...", "jama": [...], "naame": [...] }
    """
    mode = request.GET.get('mode', 'party').strip()
    entity_id = request.GET.get('entity_id', '').strip()
    d = request.GET.get('date', '').strip()

    def serialize_entry(entry):
        entry_date = None
        if getattr(entry, 'daily_page', None) and getattr(entry.daily_page, 'date', None):
            entry_date = entry.daily_page.date.strftime('%Y-%m-%d')
        elif getattr(entry, 'created_at', None):
            entry_date = entry.created_at.strftime('%Y-%m-%d')

        if getattr(entry, 'party', None):
            party_name = getattr(getattr(entry, 'party', None), 'partyname', None) or str(entry.party)
        else:
            party_name = getattr(entry, 'party_name', '') or ''

        if getattr(entry, 'broker', None):
            broker_name = getattr(getattr(entry, 'broker', None), 'brokername', None) or str(entry.broker)
        else:
            broker_name = getattr(entry, 'broker_name', '') or ''

        if getattr(entry, 'firm', None):
            firm_name = getattr(getattr(entry, 'firm', None), 'firmname', None) or str(entry.firm)
        else:
            firm_name = getattr(entry, 'firm_name', '') or ''

        return {
            'entry_no': entry.entry_no,
            'date': entry_date or '',
            'party_name': party_name,
            'broker_name': broker_name,
            'firm_name': firm_name,
            'through': getattr(entry, 'through', '') or '',
            'amount': float(entry.amount or 0),
            'remark': entry.remark or '',
            'created_at': entry.created_at.isoformat() if getattr(entry, 'created_at', None) else None,
        }

    jama = []
    naame = []

    if entity_id:
        if mode == 'party':
            party_obj = HeadParty.objects.filter(org=request.current_org, pk=entity_id).first()
            if party_obj:
                jama_qs = JamaEntry.objects.filter(daily_page__org=request.current_org, party=party_obj).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')
                naame_qs = NaameEntry.objects.filter(daily_page__org=request.current_org, party=party_obj).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')
                jama = [serialize_entry(j) for j in jama_qs]
                naame = [serialize_entry(n) for n in naame_qs]
        elif mode == 'broker':
            broker_obj = Broker.objects.filter(org=request.current_org, pk=entity_id).first()
            if broker_obj:
                jama_qs = JamaEntry.objects.filter(daily_page__org=request.current_org, broker=broker_obj).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')
                naame_qs = NaameEntry.objects.filter(daily_page__org=request.current_org, broker=broker_obj).select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no')
                jama = [serialize_entry(j) for j in jama_qs]
                naame = [serialize_entry(n) for n in naame_qs]

        return JsonResponse({
            'mode': mode,
            'entity_id': entity_id,
            'jama': jama,
            'naame': naame,
        })

    # Default to date lookup
    if not d:
        date_obj = timezone.localdate()
    else:
        try:
            date_obj = datetime.strptime(d, '%Y-%m-%d').date()
        except ValueError:
            return JsonResponse({'error': 'invalid date format, expected YYYY-MM-DD'}, status=400)

    daily_page = DailyPage.objects.filter(org=request.current_org, date=date_obj).first()
    if daily_page:
        jama_qs = daily_page.jama_entries.select_related('daily_page', 'party', 'broker', 'firm').order_by('entry_no')
        naame_qs = daily_page.naame_entries.select_related('daily_page', 'party', 'broker', 'firm').order_by('entry_no')
        jama = [serialize_entry(j) for j in jama_qs]
        naame = [serialize_entry(n) for n in naame_qs]

    return JsonResponse({
        'date': date_obj.strftime('%Y-%m-%d'),
        'jama': jama,
        'naame': naame,
    })

    
@require_POST
@login_required
def daily_page_jama_add(request):
    # expects: date (per-line), party (pk), broker (pk), firm (pk, optional), amount, through (optional), remark (optional)
    date_str = (request.POST.get('date') or '').strip()
    party_id = request.POST.get('party')
    broker_id = request.POST.get('broker')
    firm_id = request.POST.get('firm')   # optional
    through = (request.POST.get('through') or '').strip()
    amount = request.POST.get('amount')
    remark = (request.POST.get('remark') or '').strip()

    if not (amount and (party_id or broker_id)):
        return JsonResponse({'error': 'Missing required fields (amount and party or broker)'}, status=400)

    try:
        if date_str:
            date_obj = datetime.strptime(date_str, '%Y-%m-%d').date()
        else:
            date_obj = timezone.localdate()
        amt = float(amount)
    except Exception:
        return JsonResponse({'error': 'Invalid input date or amount'}, status=400)

    # Party/Broker must belong to current org
    party = None
    if party_id:
        party = get_object_or_404(HeadParty, pk=party_id, org=request.current_org)
    broker = None
    if broker_id:
        broker = get_object_or_404(Broker, pk=broker_id, org=request.current_org)

    # Resolve firm (optional)
    firm_obj = None
    firm_name_text = ''
    if firm_id:
        try:
            firm_field_names = [f.name for f in Firm._meta.get_fields()]
            if 'org' in firm_field_names:
                firm_obj = get_object_or_404(Firm, pk=firm_id, org=request.current_org)
            else:
                firm_obj = get_object_or_404(Firm, pk=firm_id)
            firm_name_text = getattr(firm_obj, 'firmname', str(firm_obj))
        except Exception:
            firm_obj = None
            firm_name_text = firm_id  # fallback to posted value

    with transaction.atomic():
        daily_page, _ = DailyPage.objects.get_or_create(org=request.current_org, date=date_obj)

        entry_kwargs = {
            'daily_page': daily_page,
            'party': party,
            'through': through,
            'amount': amt,
            'remark': remark,
        }
        if broker is not None:
            entry_kwargs['broker'] = broker

        try:
            entry_field_names = [f.name for f in JamaEntry._meta.get_fields()]
        except Exception:
            entry_field_names = []

        if firm_id:
            if 'firm' in entry_field_names:
                entry_kwargs['firm'] = firm_obj
            elif 'firm_name' in entry_field_names:
                entry_kwargs['firm_name'] = firm_name_text

        entry = JamaEntry.objects.create(**entry_kwargs)

    data = {
        'entry_no': entry.entry_no,
        'date': date_obj.strftime('%Y-%m-%d'),
        'party_name': party.partyname if party else '',
        'broker_name': broker.brokername if broker else '',
        'firm_name': firm_name_text,
        'through': entry.through or '',
        'amount': f"{entry.amount:.2f}",
        'remark': entry.remark or '',
    }
    return JsonResponse({'success': True, 'entry': data})


@require_POST
@login_required
def daily_page_naame_add(request):
    # expects: date (per-line), party (pk), broker (pk), firm (pk, optional), amount, through (optional), remark (optional)
    date_str = (request.POST.get('date') or '').strip()
    party_id = request.POST.get('party')
    broker_id = request.POST.get('broker')
    firm_id = request.POST.get('firm')   # optional
    through = (request.POST.get('through') or '').strip()
    amount = request.POST.get('amount')
    remark = (request.POST.get('remark') or '').strip()

    if not (amount and (party_id or broker_id)):
        return JsonResponse({'error': 'Missing required fields (amount and party or broker)'}, status=400)

    try:
        if date_str:
            date_obj = datetime.strptime(date_str, '%Y-%m-%d').date()
        else:
            date_obj = timezone.localdate()
        amt = float(amount)
    except Exception:
        return JsonResponse({'error': 'Invalid input date or amount'}, status=400)

    # Scoped lookups
    party = None
    if party_id:
        party = get_object_or_404(HeadParty, pk=party_id, org=request.current_org)
    broker = None
    if broker_id:
        broker = get_object_or_404(Broker, pk=broker_id, org=request.current_org)

    # Resolve firm (optional)
    firm_obj = None
    firm_name_text = ''
    if firm_id:
        try:
            firm_field_names = [f.name for f in Firm._meta.get_fields()]
            if 'org' in firm_field_names:
                firm_obj = get_object_or_404(Firm, pk=firm_id, org=request.current_org)
            else:
                firm_obj = get_object_or_404(Firm, pk=firm_id)
            firm_name_text = getattr(firm_obj, 'firmname', str(firm_obj))
        except Exception:
            firm_obj = None
            firm_name_text = firm_id

    with transaction.atomic():
        daily_page, _ = DailyPage.objects.get_or_create(org=request.current_org, date=date_obj)

        entry_kwargs = {
            'daily_page': daily_page,
            'party': party,
            'through': through,
            'amount': amt,
            'remark': remark,
        }
        if broker is not None:
            entry_kwargs['broker'] = broker

        try:
            entry_field_names = [f.name for f in NaameEntry._meta.get_fields()]
        except Exception:
            entry_field_names = []

        if firm_id:
            if 'firm' in entry_field_names:
                entry_kwargs['firm'] = firm_obj
            elif 'firm_name' in entry_field_names:
                entry_kwargs['firm_name'] = firm_name_text

        entry = NaameEntry.objects.create(**entry_kwargs)

    data = {
        'entry_no': entry.entry_no,
        'date': date_obj.strftime('%Y-%m-%d'),
        'party_name': party.partyname if party else '',
        'broker_name': broker.brokername if broker else '',
        'firm_name': firm_name_text,
        'through': entry.through or '',
        'amount': f"{entry.amount:.2f}",
        'remark': entry.remark or '',
    }
    return JsonResponse({'success': True, 'entry': data})

@require_POST
@login_required
def daily_page_jama_delete(request, entry_no):
    entry = get_object_or_404(JamaEntry, entry_no=entry_no, daily_page__org=request.current_org)
    entry.delete()
    return JsonResponse({'success': True, 'entry_no': entry_no})

@require_POST
@login_required
def daily_page_jama_update(request):
    entry_no = request.POST.get("entry_no")
    if not entry_no:
        return JsonResponse({"error": "entry_no required"}, status=400)

    entry = get_object_or_404(JamaEntry, entry_no=entry_no, daily_page__org=request.current_org)

    try:
        with transaction.atomic():
            # basic fields
            if request.POST.get("amount") not in (None, ''):
                entry.amount = request.POST.get("amount")
            entry.remark = request.POST.get("remark", "") or ""
            if "through" in request.POST:
                entry.through = (request.POST.get("through") or "").strip()

            # party: use get_object_or_404 to ensure org consistency, similar to Add
            party_val = request.POST.get("party")
            if party_val:
                entry.party = get_object_or_404(HeadParty, pk=party_val, org=request.current_org)
                # clear fallback name since we have a valid FK
                entry.party_name = ""
            elif "party" in request.POST and request.POST.get("party") == "":
                entry.party = None
                entry.party_name = ""

            # broker: use FK. Broker PK is brokername string.
            broker_val = request.POST.get("broker")
            print(f"DEBUG: Update Jama Entry {entry_no}, broker_val='{broker_val}'")
            if broker_val:
                brk = get_object_or_404(Broker, pk=broker_val, org=request.current_org)
                entry.broker = brk
                print(f"DEBUG: Set entry.broker to {brk}")
            elif "broker" in request.POST and request.POST.get("broker") == "":
                # allow clearing broker if explicitly sent as empty
                entry.broker = None
                print("DEBUG: Cleared entry.broker")

            # firm: accept id or textual; try to treat as id first
            firm_val = request.POST.get("firm")
            if firm_val:
                try:
                    entry.firm_id = int(firm_val)
                    # refresh firm_name from FK if available
                    entry.firm_name = getattr(entry.firm, 'firmname', '') or entry.firm_name
                except Exception:
                    entry.firm = None
                    entry.firm_id = None
                    entry.firm_name = firm_val or entry.firm_name

            # date update if provided
            date_val = (request.POST.get("date") or "").strip()
            if date_val:
                try:
                    d_obj = datetime.strptime(date_val, "%Y-%m-%d").date()
                    dp_obj, _ = DailyPage.objects.get_or_create(org=request.current_org, date=d_obj)
                    entry.daily_page = dp_obj
                except Exception:
                    pass

            entry.save()
            print("DEBUG: Jama Entry saved.")
    except Exception as exc:
        print(f"DEBUG: Exception in jama_update: {exc}")
        return JsonResponse({"error": "exception saving entry: " + str(exc)}, status=500)

    # Correctly resolve broker_name from the relationship or fallback
    if entry.broker:
        saved_broker_name = entry.broker.brokername
    else:
        saved_broker_name = getattr(entry, 'broker_name', '') or ""

    entry_date = entry.daily_page.date.strftime('%Y-%m-%d') if getattr(entry, 'daily_page', None) else ''

    return JsonResponse({
        "success": True,
        "entry": {
            "entry_no": entry.entry_no,
            "date": entry_date,
            "amount": str(entry.amount),
            "party_name": entry.party_name or (entry.party.partyname if entry.party else ""),
            "broker_name": saved_broker_name,
            "firm_name": entry.firm_name or "",
            "through": entry.through or "",
            "remark": entry.remark or "",
        }
    })

    
@require_POST
@login_required
def daily_page_naame_delete(request, entry_no):
    entry = get_object_or_404(NaameEntry, entry_no=entry_no, daily_page__org=request.current_org)
    entry.delete()
    return JsonResponse({'success': True, 'entry_no': entry_no})


@require_POST
@login_required
def daily_page_naame_update(request):
    entry_no = request.POST.get("entry_no")
    if not entry_no:
        return JsonResponse({"error": "entry_no required"}, status=400)

    entry = get_object_or_404(NaameEntry, entry_no=entry_no, daily_page__org=request.current_org)

    try:
        with transaction.atomic():
            if request.POST.get("amount") not in (None, ''):
                entry.amount = request.POST.get("amount")
            entry.remark = request.POST.get("remark", "") or ""
            if "through" in request.POST:
                entry.through = (request.POST.get("through") or "").strip()

            party_val = request.POST.get("party")
            if party_val:
                entry.party = get_object_or_404(HeadParty, pk=party_val, org=request.current_org)
                entry.party_name = ""
            elif "party" in request.POST and request.POST.get("party") == "":
                entry.party = None
                entry.party_name = ""

            broker_val = request.POST.get("broker")
            print(f"DEBUG: Update Naame Entry {entry_no}, broker_val='{broker_val}'")
            if broker_val:
                brk = get_object_or_404(Broker, pk=broker_val, org=request.current_org)
                entry.broker = brk
                print(f"DEBUG: Set entry.broker to {brk}")
            elif "broker" in request.POST and request.POST.get("broker") == "":
                entry.broker = None
                print("DEBUG: Cleared entry.broker")

            firm_val = request.POST.get("firm")
            if firm_val:
                try:
                    entry.firm_id = int(firm_val)
                    entry.firm_name = getattr(entry.firm, 'firmname', '') or entry.firm_name
                except Exception:
                    entry.firm = None
                    entry.firm_id = None
                    entry.firm_name = firm_val or entry.firm_name

            # date update if provided
            date_val = (request.POST.get("date") or "").strip()
            if date_val:
                try:
                    d_obj = datetime.strptime(date_val, "%Y-%m-%d").date()
                    dp_obj, _ = DailyPage.objects.get_or_create(org=request.current_org, date=d_obj)
                    entry.daily_page = dp_obj
                except Exception:
                    pass

            entry.save()
            print("DEBUG: Naame Entry saved.")
    except Exception as exc:
        print(f"DEBUG: Exception in naame_update: {exc}")
        return JsonResponse({"error": "exception saving entry: " + str(exc)}, status=500)

    if entry.broker:
        saved_broker_name = entry.broker.brokername
    else:
        saved_broker_name = getattr(entry, 'broker_name', '') or ""

    entry_date = entry.daily_page.date.strftime('%Y-%m-%d') if getattr(entry, 'daily_page', None) else ''

    return JsonResponse({
        "success": True,
        "entry": {
            "entry_no": entry.entry_no,
            "date": entry_date,
            "amount": str(entry.amount),
            "party_name": entry.party_name or (entry.party.partyname if entry.party else ""),
            "broker_name": saved_broker_name,
            "firm_name": entry.firm_name or "",
            "through": entry.through or "",
            "remark": entry.remark or "",
        }
    })
    
@login_required
def daily_page_pdf(request):
    mode = request.GET.get('mode', 'date').strip().lower()
    entity_id = request.GET.get('entity_id', '').strip()
    date = request.GET.get('date', '').strip()

    title_text = f"Daily Report - {date}"
    jama_qs = JamaEntry.objects.filter(daily_page__org=request.current_org)
    naame_qs = NaameEntry.objects.filter(daily_page__org=request.current_org)

    if mode == 'party' and entity_id:
        party_obj = HeadParty.objects.filter(org=request.current_org, pk=entity_id).first()
        party_label = party_obj.partyname if party_obj else entity_id
        jama_qs = jama_qs.filter(party__pk=entity_id)
        naame_qs = naame_qs.filter(party__pk=entity_id)
        title_text = f"Voucher Statement (Party: {party_label})"
    elif mode == 'broker' and entity_id:
        broker_obj = Broker.objects.filter(org=request.current_org, pk=entity_id).first()
        broker_label = broker_obj.brokername if broker_obj else entity_id
        jama_qs = jama_qs.filter(broker__pk=entity_id)
        naame_qs = naame_qs.filter(broker__pk=entity_id)
        title_text = f"Voucher Statement (Broker: {broker_label})"
    elif date:
        jama_qs = jama_qs.filter(daily_page__date=date)
        naame_qs = naame_qs.filter(daily_page__date=date)
        title_text = f"Daily Report - {date}"
    else:
        today_date = timezone.localdate()
        jama_qs = jama_qs.filter(daily_page__date=today_date)
        naame_qs = naame_qs.filter(daily_page__date=today_date)
        title_text = f"Daily Report - {today_date}"

    # Query entries
    jama_entries = list(jama_qs.select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no'))
    naame_entries = list(naame_qs.select_related('daily_page', 'party', 'broker', 'firm').order_by('daily_page__date', 'entry_no'))

    total_jama = sum(float(j.amount or 0) for j in jama_entries)
    total_naame = sum(float(n.amount or 0) for n in naame_entries)
    diff = total_jama - total_naame

    # --- PDF setup (landscape A4: 297mm x 210mm) ---
    pdf = get_unicode_pdf(orientation='L', unit='mm', format='A4')
    font_name = getattr(pdf, 'default_font_name', 'Helvetica')
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_margins(12, 12, 12)
    pdf.add_page()

    # Title header
    pdf.set_font(font_name, "B", 14)
    pdf.cell(0, 8, title_text, ln=True, align="C")
    pdf.ln(3)

    # Column layout (left and right table)
    left_x = 12
    right_x = 153  # left_x (12) + panel_width (134) + 7mm gap = 153
    panel_width = 134  # each table panel is 134mm. 12 + 134 + 7 + 134 = 287mm (fits within 297mm - 10mm right margin)

    # Column widths inside a panel (sum = 134mm):
    # No: 9, Date: 18, Party: 26, Broker: 24, Firm: 20, Through: 15, Amount: 22 = 134mm
    w_no = 9
    w_date = 18
    w_party = 26
    w_broker = 24
    w_firm = 20
    w_through = 15
    w_amount = 22

    hdr_h = 7
    row_h = 6

    def txt_party(e):
        return getattr(getattr(e, 'party', None), 'partyname', None) or getattr(e, 'party_name', None) or (str(e.party) if getattr(e, 'party', None) else '')

    def txt_broker(e):
        return getattr(getattr(e, 'broker', None), 'brokername', None) or getattr(e, 'broker_name', None) or (str(e.broker) if getattr(e, 'broker', None) else '')

    def txt_firm(e):
        return getattr(getattr(e, 'firm', None), 'firmname', None) or getattr(e, 'firm_name', None) or (str(e.firm) if getattr(e, 'firm', None) else '')

    def txt_through(e):
        return getattr(e, 'through', '') or ''

    def fit_str(txt, maxlen):
        s = str(txt or '').strip()
        if len(s) > maxlen:
            return s[:maxlen-2] + ".."
        return s

    # Function to draw a single panel (list of entries) and return ending Y position
    def draw_panel(x, start_y, title, entries):
        pdf.set_xy(x, start_y)
        pdf.set_font(font_name, "B", 11)
        pdf.cell(panel_width, 6, title, ln=1)

        # table header
        pdf.set_fill_color(230, 235, 245)
        pdf.set_font(font_name, "B", 8)
        pdf.set_xy(x, pdf.get_y())
        pdf.cell(w_no, hdr_h, "No", border=1, align="C", fill=True)
        pdf.cell(w_date, hdr_h, "Date", border=1, align="C", fill=True)
        pdf.cell(w_party, hdr_h, "Party", border=1, align="L", fill=True)
        pdf.cell(w_broker, hdr_h, "Broker", border=1, align="L", fill=True)
        pdf.cell(w_firm, hdr_h, "Firm", border=1, align="L", fill=True)
        pdf.cell(w_through, hdr_h, "Through", border=1, align="L", fill=True)
        pdf.cell(w_amount, hdr_h, "Amount", border=1, align="R", fill=True)
        pdf.ln(hdr_h)

        # rows
        pdf.set_font(font_name, "", 7.5)
        for e in entries:
            pdf.set_x(x)
            pdf.cell(w_no, row_h, str(e.entry_no), border=1, align="C")
            e_date = e.daily_page.date.strftime('%d/%m/%y') if getattr(e, 'daily_page', None) else ''
            pdf.cell(w_date, row_h, e_date, border=1, align="C")
            pdf.cell(w_party, row_h, fit_str(txt_party(e), 17), border=1)
            pdf.cell(w_broker, row_h, fit_str(txt_broker(e), 15), border=1)
            pdf.cell(w_firm, row_h, fit_str(txt_firm(e), 13), border=1)
            pdf.cell(w_through, row_h, fit_str(txt_through(e), 9), border=1)
            pdf.cell(w_amount, row_h, f"{float(e.amount or 0):.2f}", border=1, align="R")
            pdf.ln(row_h)

        # Totals row
        pdf.set_x(x)
        span_width = w_no + w_date + w_party + w_broker + w_firm + w_through
        pdf.set_font(font_name, "B", 8)
        pdf.cell(span_width, hdr_h, "Total", border=1, align="R")
        panel_total = sum(float(ent.amount or 0) for ent in entries)
        pdf.cell(w_amount, hdr_h, f"{panel_total:.2f}", border=1, align="R")
        pdf.ln(hdr_h)

        return pdf.get_y()

    start_y = pdf.get_y()
    jama_end_y = draw_panel(left_x, start_y, "Jama", jama_entries)
    naame_end_y = draw_panel(right_x, start_y, "Naame", naame_entries)

    # Position summary block cleanly below whichever table is taller
    bottom_y = max(jama_end_y, naame_end_y) + 6
    pdf.set_xy(left_x, bottom_y)

    # Summary box
    pdf.set_fill_color(248, 249, 250)
    pdf.rect(left_x, bottom_y, 275, 12, style='DF')
    pdf.set_xy(left_x + 3, bottom_y + 2)

    pdf.set_font(font_name, "B", 10)
    pdf.cell(70, 7, f"Jama Total: Rs. {total_jama:.2f}", 0, 0, "L")
    pdf.cell(70, 7, f"Naame Total: Rs. {total_naame:.2f}", 0, 0, "L")

    diff_str = f"Difference (Jama - Naame): Rs. {diff:.2f}"
    pdf.cell(125, 7, diff_str, 0, 1, "R")

    # Output and return
    try:
        pdf_bytes = pdf.output()
        response = HttpResponse(bytes(pdf_bytes), content_type='application/pdf')
        safe_tag = date or (entity_id if entity_id else mode)
        response['Content-Disposition'] = f'inline; filename="DailyReport_{safe_tag}.pdf"'
        return response
    except Exception as e:
        print(f"DEBUG: Error generating PDF: {e}")
        return HttpResponse(f"Error generating PDF: {e}", status=500)





class AllPartyBalanceView(TemplateView):
    """
    Simplified AllPartyBalanceView matching compact template (no filters).
    Supports POST actions via buttons with name="action":
      - balance       : show table in page
      - print         : render printable HTML (user can browser-print)
      - export_excel  : return .xlsx (requires openpyxl)
      - pdf           : return PDF generated with fpdf2
    """
    template_name = "brokerapp/account/all_party_balance.html"
    printable_template = "brokerapp/account/all_party_balance_printable.html"

    # ---------- helpers ----------
    def _org_filter(self, qs):
        org_id = self.request.session.get("org_id")
        if not org_id:
            return qs
        field_names = [f.attname for f in qs.model._meta.fields]
        if "org_id" in field_names:
            return qs.filter(org_id=org_id)
        return qs

    def _sum(self, qs, field):
        """Safe sum returning Decimal(0) when None."""
        return qs.aggregate(t=Sum(field))["t"] or Decimal("0")

    # ---------- GET ----------
    def get(self, request, *args, **kwargs):
        today = date.today()
        sort_by = request.GET.get("sort", "party")
        order = request.GET.get("order", "asc")

        ctx = self._build_context(
            start=today,
            end=today,
            party=None,
            sort_by=sort_by,
            order=order
        )

        ctx["sort_by"] = sort_by
        ctx["order"] = order
        ctx["show_table"] = True if request.GET.get("sort") else False
        return self.render_to_response(ctx)

    # ---------- POST ----------
    def post(self, request, *args, **kwargs):
        action = request.POST.get("action")
        today = date.today()

        # Build rows/totals (same data used by all actions)
        sort_by = request.GET.get("sort", "party")
        order = request.GET.get("order", "asc")

        ctx = self._build_context(
            start=today,
            end=today,
            party=None,
            sort_by=sort_by,
            order=order
        )

        ctx["sort_by"] = sort_by
        ctx["order"] = order

        # Balance -> show table in same template
        if action == "balance" or not action:
            ctx["show_table"] = True
            return self.render_to_response(ctx)

        # Print -> render printable HTML (no buttons)
        if action == "print":
            ctx["show_table"] = True
            return render(request, self.printable_template, ctx)

        # Export Excel -> create .xlsx (requires openpyxl)
        if action == "export_excel":
            try:
                from openpyxl import Workbook
                from openpyxl.utils import get_column_letter
            except Exception:
                return HttpResponse(
                    "Required package 'openpyxl' not installed. Install with: pip install openpyxl",
                    content_type="text/plain",
                    status=500
                )

            wb = Workbook()
            ws = wb.active
            ws.title = "All Party Balance"

            headers = ["Party", "Op Dr", "Op Cr", "Opening", "Sale", "Purchase", "Naame", "Jama", "Balance"]
            ws.append(headers)

            for r in ctx["rows"]:
                pname = getattr(r["party"], "partyname", str(r["party"]))
                ws.append([
                    pname,
                    float(r["op_dr"]), float(r["op_cr"]),
                    float(r["opening"]), float(r["sale"]),
                    float(r["purchase"]), float(r["naame"]),
                    float(r["jama"]), float(r["balance"])
                ])

            # auto column width (simple)
            for i, col in enumerate(ws.columns, start=1):
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[get_column_letter(i)].width = max_len + 2

            out = io.BytesIO()
            wb.save(out)
            out.seek(0)
            resp = HttpResponse(
                out.read(),
                content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            resp["Content-Disposition"] = f'attachment; filename="all_party_balance_{today}.xlsx"'
            return resp

        # PDF -> generate using fpdf2
        if action == "pdf":
            pdf = FPDF()
            pdf.add_page()
            pdf.set_auto_page_break(auto=True, margin=10)

            # Header
            pdf.set_font("Helvetica", "B", 14)
            pdf.cell(0, 10, "All Party Balance", ln=True, align="C")
            pdf.set_font("Helvetica", "", 10)
            pdf.cell(0, 6, f"Generated on: {today.strftime('%d-%m-%Y')}", ln=True, align="C")
            pdf.ln(4)

            # Table headers
            headers = ["Party", "Op Dr", "Op Cr", "Opening", "Sale", "Purchase", "Naame", "Jama", "Balance"]
            col_widths = [45, 16, 16, 22, 16, 20, 16, 16, 20]  # total should fit A4 width with margins

            pdf.set_font("Helvetica", "B", 9)
            for i, h in enumerate(headers):
                pdf.cell(col_widths[i], 8, h, border=1, align="C")
            pdf.ln(8)

            # Rows
            pdf.set_font("Helvetica", "", 9)
            for r in ctx["rows"]:
                vals = [
                    getattr(r["party"], "partyname", str(r["party"])),
                    f"{r['op_dr']:.2f}", f"{r['op_cr']:.2f}",
                    f"{r['opening']:.2f}", f"{r['sale']:.2f}",
                    f"{r['purchase']:.2f}", f"{r['naame']:.2f}",
                    f"{r['jama']:.2f}", f"{r['balance']:.2f}"
                ]
                for i, v in enumerate(vals):
                    align = "L" if i == 0 else "R"
                    pdf.cell(col_widths[i], 7, v, border=1, align=align)
                pdf.ln(7)

            # Totals row
            pdf.set_font("Helvetica", "B", 9)
            pdf.cell(col_widths[0], 8, "TOTAL", border=1, align="L")
            totals = ctx["totals"]
            total_vals = [
                totals["opdr"], totals["opcr"], totals["sale"], totals["purchase"],
                totals["naame"], totals["jama"], totals["balance"]
            ]
            # place totals aligned under numeric columns (skip party col)
            # mapping to header indices: 1(OpDr),2(OpCr),3(Opening) etc. We'll print totals aligned with numeric columns.
            # For simplicity, print totals under Op Dr onward; keep Opening blank since it's derived per-party.
            pdf.cell(col_widths[1], 8, f"{totals['opdr']:.2f}", border=1, align="R")
            pdf.cell(col_widths[2], 8, f"{totals['opcr']:.2f}", border=1, align="R")
            pdf.cell(col_widths[3], 8, "", border=1, align="R")  # Opening total left blank
            pdf.cell(col_widths[4], 8, f"{totals['sale']:.2f}", border=1, align="R")
            pdf.cell(col_widths[5], 8, f"{totals['purchase']:.2f}", border=1, align="R")
            pdf.cell(col_widths[6], 8, f"{totals['naame']:.2f}", border=1, align="R")
            pdf.cell(col_widths[7], 8, f"{totals['jama']:.2f}", border=1, align="R")
            pdf.cell(col_widths[8], 8, f"{totals['balance']:.2f}", border=1, align="R")
            pdf.ln(10)

            buf = io.BytesIO()
            pdf.output(buf)
            buf.seek(0)
            resp = HttpResponse(buf.read(), content_type="application/pdf")
            resp["Content-Disposition"] = f'inline; filename="all_party_balance_{today}.pdf"'
            return resp

        # Unknown action -> render without table
        ctx["show_table"] = False
        return self.render_to_response(ctx)

    # ---------- core calculation ----------
    def _build_context(self, start, end, party, sort_by="party", order="asc"):
        # parties
        parties = HeadParty.objects.all().order_by("partyname")
        if party:
            parties = parties.filter(partyname=party.partyname)

        rows = []
        totals = {
            "opdr": Decimal("0"), "opcr": Decimal("0"),
            "sale": Decimal("0"), "purchase": Decimal("0"),
            "naame": Decimal("0"), "jama": Decimal("0"),
            "balance": Decimal("0")
        }

        dp_before = DailyPage.objects.filter(date__lt=start)
        dp_range = DailyPage.objects.filter(date__range=(start, end))

        org_id = self.request.session.get("org_id")
        if org_id:
            dp_before = dp_before.filter(org_id=org_id)
            dp_range = dp_range.filter(org_id=org_id)
            parties = parties.filter(org_id=org_id)

        for p in parties:
            op_dr = Decimal(getattr(p, "openingdebit", 0) or 0)
            op_cr = Decimal(getattr(p, "openingcredit", 0) or 0)

            sale_before = self._sum(self._org_filter(SaleMaster.objects.filter(party=p, invdate__lt=start)), "netamt")
            purch_before = self._sum(self._org_filter(PurchaseMaster.objects.filter(party=p, invdate__lt=start)), "netamt")
            naame_before = self._sum(NaameEntry.objects.filter(daily_page__in=dp_before, party=p), "amount")
            jama_before = self._sum(JamaEntry.objects.filter(daily_page__in=dp_before, party=p), "amount")

            opening = (op_dr - op_cr) + (sale_before - purch_before + naame_before - jama_before)

            sale = self._sum(self._org_filter(SaleMaster.objects.filter(party=p, invdate__range=(start, end))), "netamt")
            purchase = self._sum(self._org_filter(PurchaseMaster.objects.filter(party=p, invdate__range=(start, end))), "netamt")
            naame = self._sum(NaameEntry.objects.filter(daily_page__in=dp_range, party=p), "amount")
            jama = self._sum(JamaEntry.objects.filter(daily_page__in=dp_range, party=p), "amount")

            balance = opening + sale - purchase + naame - jama

            rows.append({
                "party": p, "op_dr": op_dr, "op_cr": op_cr, "opening": opening,
                "sale": sale, "purchase": purchase, "naame": naame,
                "jama": jama, "balance": balance
            })

            totals["opdr"] += op_dr
            totals["opcr"] += op_cr
            totals["sale"] += sale
            totals["purchase"] += purchase
            totals["naame"] += naame
            totals["jama"] += jama
            totals["balance"] += balance

        # ---------- Sorting ----------
        reverse = True if order == "desc" else False

        if sort_by == "party":
            rows.sort(key=lambda x: x["party"].partyname.lower(), reverse=reverse)
        elif sort_by in ["opening", "sale", "purchase", "naame", "jama", "balance"]:
            rows.sort(key=lambda x: x[sort_by], reverse=reverse)
        return {"rows": rows, "totals": totals, "start": start, "end": end}


# ==============================================================================
# AWAK BOOK REGISTER & AUDIT VIEWS
# ==============================================================================

@login_required
def awak_book_list_create(request):
    """
    Master Awak Book Register: List existing books and create a new book.
    """
    org = request.current_org
    if request.method == "POST":
        form = AwakBookForm(request.POST, current_org=org)
        if form.is_valid():
            book = form.save(commit=False)
            book.org = org
            book.save()
            messages.success(request, f"Awak Book '{book.book_no}' for firm '{book.firm}' registered successfully.")
            return redirect('awak_books')
        else:
            messages.error(request, "Please correct the errors below.")
    else:
        form = AwakBookForm(current_org=org)

    books = AwakBook.objects.filter(org=org).select_related('firm').order_by('firm__firmname', 'awak_from')
    return render(request, 'brokerapp/awak_book.html', {
        'form': form,
        'books': books,
    })


@login_required
@require_POST
def awak_book_delete(request, pk):
    """
    Delete a registered Awak Book.
    """
    org = request.current_org
    book = get_object_or_404(AwakBook, pk=pk, org=org)
    book_desc = f"{book.book_no} ({book.firm})"
    book.delete()
    messages.success(request, f"Awak Book '{book_desc}' deleted successfully.")
    return redirect('awak_books')


@login_required
def awak_audit_view(request):
    """
    Missing/Unused Awak numbers audit view per registered book.
    Cross-references SaleMaster.awakno and PurchaseMaster.awakno against [awak_from, awak_to].
    """
    org = request.current_org
    firm_pk = request.GET.get('firm')
    selected_firm = None

    firms_qs = Firm.objects.all().order_by('firmname')
    books_qs = AwakBook.objects.filter(org=org).select_related('firm').order_by('firm__firmname', 'awak_from')

    if firm_pk:
        books_qs = books_qs.filter(firm_id=firm_pk)
        try:
            selected_firm = Firm.objects.get(pk=firm_pk)
        except Firm.DoesNotExist:
            pass

    audit_data = []

    for book in books_qs:
        expected_range = set(range(book.awak_from, book.awak_to + 1))
        total_capacity = len(expected_range)

        # Used numbers in Sale
        sale_entries = SaleMaster.objects.filter(org=org, firm=book.firm).exclude(awakno__isnull=True).exclude(awakno='')
        # Used numbers in Purchase
        purch_entries = PurchaseMaster.objects.filter(org=org, firm=book.firm).exclude(awakno__isnull=True).exclude(awakno='')

        used_map = {} # num -> list of descriptions

        for s in sale_entries:
            val_str = str(s.awakno).strip()
            if val_str.isdigit():
                num = int(val_str)
                if num in expected_range:
                    used_map.setdefault(num, []).append({
                        'type': 'Sale',
                        'invno': s.invno,
                        'date': s.invdate,
                        'party': s.party.partyname if s.party else '-',
                        'serial_no': s.serial_no,
                    })

        for p in purch_entries:
            val_str = str(p.awakno).strip()
            if val_str.isdigit():
                num = int(val_str)
                if num in expected_range:
                    used_map.setdefault(num, []).append({
                        'type': 'Purchase',
                        'invno': p.invno,
                        'date': p.invdate,
                        'party': p.party.partyname if p.party else '-',
                        'serial_no': p.serial_no,
                    })

        # Used numbers in Multi-Delivery items
        md_items = MultiDeliveryItem.objects.filter(sauda__org=org, sauda__firm=book.firm).exclude(awakno__isnull=True).exclude(awakno='').select_related('sauda', 'sauda__party')
        for md in md_items:
            val_str = str(md.awakno).strip()
            if val_str.isdigit():
                num = int(val_str)
                if num in expected_range:
                    used_map.setdefault(num, []).append({
                        'type': f'Multi-Delivery {md.sauda.get_sauda_type_display()}',
                        'invno': md.sauda.sauda_no,
                        'date': md.delivery_date,
                        'party': md.sauda.party.partyname if md.sauda and md.sauda.party else '-',
                        'serial_no': md.sauda.sauda_no if md.sauda else '-',
                    })

        used_nums = set(used_map.keys())
        missing_nums = sorted(list(expected_range - used_nums))

        # Format missing numbers into compact ranges (e.g., "1-10, 14, 20-25")
        def format_ranges(nums):
            if not nums:
                return "None (All used)"
            ranges = []
            start = nums[0]
            end = nums[0]
            for n in nums[1:]:
                if n == end + 1:
                    end = n
                else:
                    ranges.append(f"{start}-{end}" if start != end else f"{start}")
                    start = end = n
            ranges.append(f"{start}-{end}" if start != end else f"{start}")
            return ", ".join(ranges)

        audit_data.append({
            'book': book,
            'total_capacity': total_capacity,
            'used_count': len(used_nums),
            'missing_count': len(missing_nums),
            'missing_nums': missing_nums,
            'missing_ranges_display': format_ranges(missing_nums),
            'used_map': used_map,
        })

    return render(request, 'brokerapp/awak_audit.html', {
        'firms': firms_qs,
        'selected_firm': selected_firm,
        'audit_data': audit_data,
    })


# ==============================================================================
# BROKER SAUDA SUMMARY STATEMENT VIEW
# ==============================================================================

@login_required
def broker_sauda_summary(request):
    """
    Dedicated Broker Sauda Summary Statement view & table.
    Columns: Date of sauda | Final weight | Dalali calculated | Party with which sauda is done
    Supports full multi-dimensional filtering: Sauda Type (Sale / Purchase / Multi-Delivery),
    Party, Firm, Date range (From Date, To Date), and quick search.
    """
    org = request.current_org
    brokers = Broker.objects.filter(org=org).order_by('brokername')
    parties = HeadParty.objects.filter(org=org).order_by('partyname')
    firms = Firm.objects.all().order_by('firmname')

    broker_id = request.GET.get('broker') or request.POST.get('broker')
    sauda_type_filter = (request.GET.get('sauda_type') or request.POST.get('sauda_type') or '').strip().upper()
    party_filter = (request.GET.get('party') or request.POST.get('party') or '').strip()
    firm_filter = (request.GET.get('firm') or request.POST.get('firm') or '').strip()
    start_date_str = (request.GET.get('start_date') or request.POST.get('start_date') or '').strip()
    end_date_str = (request.GET.get('end_date') or request.POST.get('end_date') or '').strip()

    start_date = None
    end_date = None
    if start_date_str:
        try:
            start_date = datetime.strptime(start_date_str, '%Y-%m-%d').date()
        except ValueError:
            pass
    if end_date_str:
        try:
            end_date = datetime.strptime(end_date_str, '%Y-%m-%d').date()
        except ValueError:
            pass

    selected_broker = None
    records = []

    total_weight = Decimal('0.00')
    total_dalali = Decimal('0.00')

    if broker_id:
        selected_broker = get_object_or_404(Broker, pk=broker_id, org=org)

        # 1. Sales for this broker (Include if sauda_type is ALL or SALE)
        if sauda_type_filter in ('', 'ALL', 'SALE'):
            sales = SaleMaster.objects.filter(org=org, broker=selected_broker)
            if start_date:
                sales = sales.filter(invdate__gte=start_date)
            if end_date:
                sales = sales.filter(invdate__lte=end_date)
            if party_filter and party_filter != 'all':
                sales = sales.filter(party_id=party_filter)
            if firm_filter and firm_filter != 'all':
                sales = sales.filter(firm_id=firm_filter)

            sales = sales.prefetch_related('details').select_related('party', 'firm').order_by('invdate')
            for s in sales:
                weight = sum((d.qty for d in s.details.all()), Decimal('0.00'))
                records.append({
                    'date': s.invdate,
                    'sauda_type': 'Sale',
                    'invno': s.invno,
                    'serial_no': s.serial_no,
                    'party': s.party.partyname if s.party else '-',
                    'firm': s.firm.firmname if s.firm else '-',
                    'final_weight': weight,
                    'dalali': s.dramt or Decimal('0.00'),
                    'dr_rate': s.dr or Decimal('0.00'),
                })

        # 2. Purchases for this broker (Include if sauda_type is ALL or PURCHASE)
        if sauda_type_filter in ('', 'ALL', 'PURCHASE'):
            purchases = PurchaseMaster.objects.filter(org=org, broker=selected_broker)
            if start_date:
                purchases = purchases.filter(invdate__gte=start_date)
            if end_date:
                purchases = purchases.filter(invdate__lte=end_date)
            if party_filter and party_filter != 'all':
                purchases = purchases.filter(party_id=party_filter)
            if firm_filter and firm_filter != 'all':
                purchases = purchases.filter(firm_id=firm_filter)

            purchases = purchases.prefetch_related('details').select_related('party', 'firm').order_by('invdate')
            for p in purchases:
                weight = sum((d.qty for d in p.details.all()), Decimal('0.00'))
                records.append({
                    'date': p.invdate,
                    'sauda_type': 'Purchase',
                    'invno': p.invno,
                    'serial_no': p.serial_no,
                    'party': p.party.partyname if p.party else '-',
                    'firm': p.firm.firmname if p.firm else '-',
                    'final_weight': weight,
                    'dalali': p.dramt or Decimal('0.00'),
                    'dr_rate': p.dr or Decimal('0.00'),
                })

        # 3. Multi-Delivery Saudas for this broker
        if sauda_type_filter in ('', 'ALL', 'MULTI', 'SALE', 'PURCHASE'):
            md_saudas = MultiDeliverySauda.objects.filter(org=org, broker=selected_broker)
            if sauda_type_filter in ('SALE', 'PURCHASE'):
                md_saudas = md_saudas.filter(sauda_type=sauda_type_filter)
            if start_date:
                md_saudas = md_saudas.filter(sauda_date__gte=start_date)
            if end_date:
                md_saudas = md_saudas.filter(sauda_date__lte=end_date)
            if party_filter and party_filter != 'all':
                md_saudas = md_saudas.filter(party_id=party_filter)
            if firm_filter and firm_filter != 'all':
                md_saudas = md_saudas.filter(firm_id=firm_filter)

            md_saudas = md_saudas.select_related('party', 'firm', 'item').order_by('sauda_date')
            for md in md_saudas:
                records.append({
                    'date': md.sauda_date,
                    'sauda_type': f"Multi-Delivery {md.get_sauda_type_display()}",
                    'invno': md.sauda_no,
                    'serial_no': md.sauda_no,
                    'is_multi_delivery': True,
                    'md_id': md.id,
                    'party': md.party.partyname if md.party else '-',
                    'firm': md.firm.firmname if md.firm else '-',
                    'final_weight': md.total_weight or Decimal('0.00'),
                    'dalali': md.dramt or Decimal('0.00'),
                    'dr_rate': md.dr or Decimal('0.00'),
                })

        # Sort records by date
        records.sort(key=lambda r: r['date'] or date.min)

        for r in records:
            total_weight += r['final_weight']
            total_dalali += r['dalali']

    # Handle Print / PDF export
    action = request.POST.get('action') or request.GET.get('action') or request.GET.get('export')
    if action == 'pdf' and selected_broker:
        try:
            pdf = get_unicode_pdf(orientation="P", unit="mm", format="A4")
            font_name = getattr(pdf, "default_font_name", "Helvetica")
            pdf.set_margins(15, 15, 15)
            pdf.add_page()

            org_name = getattr(org, "name", str(org)) if org else ""
            if org_name:
                pdf.set_font(font_name, "B", 14)
                pdf.cell(0, 7, str(org_name), ln=True, align="C")

            pdf.set_font(font_name, "B", 12)
            pdf.cell(0, 7, f"Broker Sauda Summary - {selected_broker.brokername}", ln=True, align="C")
            pdf.set_font(font_name, "", 9)
            pdf.cell(0, 5, f"Date: {date.today().strftime('%d-%m-%Y')}", ln=True, align="C")
            pdf.ln(4)

            # Table header
            headers = ["Date of Sauda", "Type", "Party (Counterparty)", "Firm", "Final Weight (Qtl)", "Dalali (Rs)"]
            widths = [26, 22, 52, 35, 25, 20]
            pdf.set_fill_color(230, 240, 255)
            pdf.set_font(font_name, "B", 9)
            for i, h in enumerate(headers):
                pdf.cell(widths[i], 8, h, border=1, align="C", fill=True)
            pdf.ln(8)

            pdf.set_font(font_name, "", 9)
            for r in records:
                pdf.cell(widths[0], 7, r['date'].strftime('%d-%m-%Y') if r['date'] else "-", border=1, align="C")
                pdf.cell(widths[1], 7, r['sauda_type'], border=1, align="C")
                pdf.cell(widths[2], 7, str(r['party'])[:28], border=1, align="L")
                pdf.cell(widths[3], 7, str(r['firm'])[:20], border=1, align="L")
                pdf.cell(widths[4], 7, f"{r['final_weight']:.2f}", border=1, align="R")
                pdf.cell(widths[5], 7, f"{r['dalali']:.2f}", border=1, align="R")
                pdf.ln(7)

            # Totals
            pdf.set_font(font_name, "B", 9)
            pdf.cell(widths[0] + widths[1] + widths[2] + widths[3], 8, "Total", border=1, align="R")
            pdf.cell(widths[4], 8, f"{total_weight:.2f}", border=1, align="R")
            pdf.cell(widths[5], 8, f"{total_dalali:.2f}", border=1, align="R")
            pdf.ln(8)

            buf = io.BytesIO()
            pdf.output(buf)
            buf.seek(0)
            resp = HttpResponse(buf.read(), content_type="application/pdf")
            from django.utils.text import slugify
            safe_name = slugify(selected_broker.brokername) or "broker"
            resp["Content-Disposition"] = f'inline; filename="sauda_summary_{safe_name}.pdf"'
            return resp
        except Exception as e:
            messages.error(request, f"Error generating PDF: {e}")

    return render(request, 'brokerapp/account/broker_sauda_summary.html', {
        'brokers': brokers,
        'parties': parties,
        'firms': firms,
        'selected_broker': selected_broker,
        'records': records,
        'total_weight': total_weight,
        'total_dalali': total_dalali,
        'sauda_type_filter': sauda_type_filter,
        'party_filter': party_filter,
        'firm_filter': firm_filter,
        'start_date': start_date_str,
        'end_date': end_date_str,
    })


# ==============================================================================
# MULTI-DELIVERY SAUDA MODULE VIEWS
    sauda_label = f"MULTI-DELIVERY {sauda.get_sauda_type_display().upper()} SAUDA CONTRACT"
    pdf.cell(0, 7, sauda_label, ln=True, align="C")
    pdf.set_font(font_name, "", 9)
    pdf.cell(0, 5, f"Date: {sauda.sauda_date.strftime('%d-%m-%Y')}  |  Sauda No: {sauda.sauda_no}", ln=True, align="C")
    pdf.ln(3)

    # Metadata Grid
    pdf.set_fill_color(245, 245, 245)
    pdf.set_font(font_name, "B", 9)
    pdf.cell(90, 6, f"Party: {sauda.party.partyname if sauda.party else '-'}", border=1, fill=True)
    pdf.cell(90, 6, f"Broker: {sauda.broker.brokername if sauda.broker else '-'}", border=1, ln=True, fill=True)

    pdf.cell(90, 6, f"Firm: {sauda.firm.firmname if sauda.firm else '-'}", border=1)
    pdf.cell(90, 6, f"Commodity / Item: {sauda.item.item_name if sauda.item else '-'}", border=1, ln=True)

    pdf.cell(90, 6, f"Contract Rate: Rs. {sauda.rate:.2f} per Qtl", border=1, fill=True)
    pdf.cell(90, 6, f"Contract Type: {sauda.get_sauda_type_display()}", border=1, ln=True, fill=True)
    pdf.ln(4)

    # Deliveries Table
    headers = ["#", "Delivery Date", "Awak No", "Vehicle No", "Bora", "Weight (Qtl)", "Lot No"]
    widths = [10, 28, 25, 32, 22, 28, 35]

    pdf.set_fill_color(230, 240, 255)
    pdf.set_font(font_name, "B", 9)
    for i, h in enumerate(headers):
        pdf.cell(widths[i], 7, h, border=1, align="C", fill=True)
    pdf.ln(7)

    pdf.set_font(font_name, "", 8)
    for idx, d in enumerate(sauda.deliveries.all(), start=1):
        pdf.cell(widths[0], 6, str(idx), border=1, align="C")
        pdf.cell(widths[1], 6, d.delivery_date.strftime('%d-%m-%Y') if d.delivery_date else "-", border=1, align="C")
        pdf.cell(widths[2], 6, str(d.awakno or "-"), border=1, align="C")
        pdf.cell(widths[3], 6, str(d.vehicleno or "-"), border=1, align="L")
        pdf.cell(widths[4], 6, f"{d.bora:.0f}", border=1, align="R")
        pdf.cell(widths[5], 6, f"{d.weight:.2f}", border=1, align="R")
        pdf.cell(widths[6], 6, str(d.lotno or "-"), border=1, align="L")
        pdf.ln(6)

    # Totals Row
    pdf.set_font(font_name, "B", 9)
    pdf.cell(widths[0] + widths[1] + widths[2] + widths[3], 7, "Total Deliveries", border=1, align="R")
    pdf.cell(widths[4], 7, f"{sauda.total_bora:.0f}", border=1, align="R")
    pdf.cell(widths[5], 7, f"{sauda.total_weight:.2f}", border=1, align="R")
    pdf.cell(widths[6], 7, "", border=1)
    pdf.ln(8)

    # Deductions Summary Box
    ded_box_x = pdf.w - 15 - 90
    ded_lines = [
        ("Gross Commodity Amount", f"{sauda.gross_amount:.2f}"),
    ]
    if sauda.batavamt:
        ded_lines.append((f"Batav ({sauda.batavpercent:.2f}%) (-)", f"{sauda.batavamt:.2f}"))
    if sauda.dramt:
        sign = "(-)" if sauda.sauda_type == "SALE" else "(+)"
        ded_lines.append((f"Dalali ({sauda.dr:.2f}/Q) {sign}", f"{sauda.dramt:.2f}"))
    if sauda.qi:
        ded_lines.append(("Per Lot Expenses (-)", f"{sauda.qi:.2f}"))
    if sauda.other:
        ded_lines.append((f"Other ({sauda.other_sign})", f"{sauda.other:.2f}"))
    if sauda.advance:
        ded_lines.append((f"Advance ({sauda.advance_sign})", f"{sauda.advance:.2f}"))
    ded_lines.append(("Net Sauda Payable / Receivable", f"{sauda.netamt:.2f}"))

    for lbl, v in ded_lines:
        pdf.set_x(ded_box_x)
        is_net = (lbl == "Net Sauda Payable / Receivable")
        pdf.set_font(font_name, "B" if is_net else "", 9)
        pdf.cell(55, 6, lbl, border=0, align="R")
        pdf.cell(35, 6, v, border=0, align="R")
        pdf.ln(6)

    if sauda.remark:
        pdf.ln(3)
        pdf.set_font(font_name, "I", 8)
        pdf.cell(0, 5, f"Remark: {sauda.remark}", ln=True)

    buf = io.BytesIO()
    pdf.output(buf)
    buf.seek(0)
    resp = HttpResponse(buf.read(), content_type="application/pdf")
    from django.utils.text import slugify
    safe_name = slugify(sauda.sauda_no) or "sauda"
    resp["Content-Disposition"] = f'inline; filename="multi_delivery_{safe_name}.pdf"'
    return resp



# ==============================================================================
# AWAK BOOK REGISTER & AUDIT VIEWS
# ==============================================================================

@login_required
def awak_book_list_create(request):
    """
    Master Awak Book Register: List existing books and create a new book.
    """
    org = request.current_org
    if request.method == "POST":
        form = AwakBookForm(request.POST, current_org=org)
        if form.is_valid():
            book = form.save(commit=False)
            book.org = org
            book.save()
            messages.success(request, f"Awak Book '{book.book_no}' for firm '{book.firm}' registered successfully.")
            return redirect('awak_books')
        else:
            messages.error(request, "Please correct the errors below.")
    else:
        form = AwakBookForm(current_org=org)

    books = AwakBook.objects.filter(org=org).select_related('firm').order_by('firm__firmname', 'awak_from')
    return render(request, 'brokerapp/awak_book.html', {
        'form': form,
        'books': books,
    })


@login_required
@require_POST
def awak_book_delete(request, pk):
    """
    Delete a registered Awak Book.
    """
    org = request.current_org
    book = get_object_or_404(AwakBook, pk=pk, org=org)
    book_desc = f"{book.book_no} ({book.firm})"
    book.delete()
    messages.success(request, f"Awak Book '{book_desc}' deleted successfully.")
    return redirect('awak_books')


@login_required
def awak_audit_view(request):
    """
    Missing/Unused Awak numbers audit view per registered book.
    Cross-references SaleMaster.awakno and PurchaseMaster.awakno against [awak_from, awak_to].
    """
    org = request.current_org
    firm_pk = request.GET.get('firm')
    selected_firm = None

    firms_qs = Firm.objects.all().order_by('firmname')
    books_qs = AwakBook.objects.filter(org=org).select_related('firm').order_by('firm__firmname', 'awak_from')

    if firm_pk:
        books_qs = books_qs.filter(firm_id=firm_pk)
        try:
            selected_firm = Firm.objects.get(pk=firm_pk)
        except Firm.DoesNotExist:
            pass

    audit_data = []

    for book in books_qs:
        expected_range = set(range(book.awak_from, book.awak_to + 1))
        total_capacity = len(expected_range)

        # Used numbers in Sale
        sale_entries = SaleMaster.objects.filter(org=org, firm=book.firm).exclude(awakno__isnull=True).exclude(awakno='')
        # Used numbers in Purchase
        purch_entries = PurchaseMaster.objects.filter(org=org, firm=book.firm).exclude(awakno__isnull=True).exclude(awakno='')

        used_map = {} # num -> list of descriptions

        for s in sale_entries:
            val_str = str(s.awakno).strip()
            if val_str.isdigit():
                num = int(val_str)
                if num in expected_range:
                    used_map.setdefault(num, []).append({
                        'type': 'Sale',
                        'invno': s.invno,
                        'date': s.invdate,
                        'party': s.party.partyname if s.party else '-',
                        'serial_no': s.serial_no,
                    })

        for p in purch_entries:
            val_str = str(p.awakno).strip()
            if val_str.isdigit():
                num = int(val_str)
                if num in expected_range:
                    used_map.setdefault(num, []).append({
                        'type': 'Purchase',
                        'invno': p.invno,
                        'date': p.invdate,
                        'party': p.party.partyname if p.party else '-',
                        'serial_no': p.serial_no,
                    })

        # Used numbers in Multi-Delivery items
        md_items = MultiDeliveryItem.objects.filter(sauda__org=org, sauda__firm=book.firm).exclude(awakno__isnull=True).exclude(awakno='').select_related('sauda', 'sauda__party')
        for md in md_items:
            val_str = str(md.awakno).strip()
            if val_str.isdigit():
                num = int(val_str)
                if num in expected_range:
                    used_map.setdefault(num, []).append({
                        'type': f'Multi-Delivery {md.sauda.get_sauda_type_display()}',
                        'invno': md.sauda.sauda_no,
                        'date': md.delivery_date,
                        'party': md.sauda.party.partyname if md.sauda and md.sauda.party else '-',
                        'serial_no': md.sauda.sauda_no if md.sauda else '-',
                    })

        used_nums = set(used_map.keys())
        missing_nums = sorted(list(expected_range - used_nums))

        # Format missing numbers into compact ranges (e.g., "1-10, 14, 20-25")
        def format_ranges(nums):
            if not nums:
                return "None (All used)"
            ranges = []
            start = nums[0]
            end = nums[0]
            for n in nums[1:]:
                if n == end + 1:
                    end = n
                else:
                    ranges.append(f"{start}-{end}" if start != end else f"{start}")
                    start = end = n
            ranges.append(f"{start}-{end}" if start != end else f"{start}")
            return ", ".join(ranges)

        audit_data.append({
            'book': book,
            'total_capacity': total_capacity,
            'used_count': len(used_nums),
            'missing_count': len(missing_nums),
            'missing_nums': missing_nums,
            'missing_ranges_display': format_ranges(missing_nums),
            'used_map': used_map,
        })

    return render(request, 'brokerapp/awak_audit.html', {
        'firms': firms_qs,
        'selected_firm': selected_firm,
        'audit_data': audit_data,
    })


# ==============================================================================
# BROKER SAUDA SUMMARY STATEMENT VIEW
# ==============================================================================

@login_required
def broker_sauda_summary(request):
    """
    Dedicated Broker Sauda Summary Statement view & table.
    Columns: Date of sauda | Final weight | Dalali calculated | Party with which sauda is done
    Supports full multi-dimensional filtering: Sauda Type (Sale / Purchase / Multi-Delivery),
    Party, Firm, Date range (From Date, To Date), and quick search.
    """
    org = request.current_org
    brokers = Broker.objects.filter(org=org).order_by('brokername')
    parties = HeadParty.objects.filter(org=org).order_by('partyname')
    firms = Firm.objects.all().order_by('firmname')

    broker_id = request.GET.get('broker') or request.POST.get('broker')
    sauda_type_filter = (request.GET.get('sauda_type') or request.POST.get('sauda_type') or '').strip().upper()
    party_filter = (request.GET.get('party') or request.POST.get('party') or '').strip()
    firm_filter = (request.GET.get('firm') or request.POST.get('firm') or '').strip()
    start_date_str = (request.GET.get('start_date') or request.POST.get('start_date') or '').strip()
    end_date_str = (request.GET.get('end_date') or request.POST.get('end_date') or '').strip()

    start_date = None
    end_date = None
    if start_date_str:
        try:
            start_date = datetime.strptime(start_date_str, '%Y-%m-%d').date()
        except ValueError:
            pass
    if end_date_str:
        try:
            end_date = datetime.strptime(end_date_str, '%Y-%m-%d').date()
        except ValueError:
            pass

    selected_broker = None
    records = []

    total_weight = Decimal('0.00')
    total_dalali = Decimal('0.00')

    if broker_id:
        selected_broker = get_object_or_404(Broker, pk=broker_id, org=org)

        # 1. Sales for this broker (Include if sauda_type is ALL or SALE)
        if sauda_type_filter in ('', 'ALL', 'SALE'):
            sales = SaleMaster.objects.filter(org=org, broker=selected_broker)
            if start_date:
                sales = sales.filter(invdate__gte=start_date)
            if end_date:
                sales = sales.filter(invdate__lte=end_date)
            if party_filter and party_filter != 'all':
                sales = sales.filter(party_id=party_filter)
            if firm_filter and firm_filter != 'all':
                sales = sales.filter(firm_id=firm_filter)

            sales = sales.prefetch_related('details').select_related('party', 'firm').order_by('invdate')
            for s in sales:
                weight = sum((d.qty for d in s.details.all()), Decimal('0.00'))
                records.append({
                    'date': s.invdate,
                    'sauda_type': 'Sale',
                    'invno': s.invno,
                    'serial_no': s.serial_no,
                    'party': s.party.partyname if s.party else '-',
                    'firm': s.firm.firmname if s.firm else '-',
                    'final_weight': weight,
                    'dalali': s.dramt or Decimal('0.00'),
                    'dr_rate': s.dr or Decimal('0.00'),
                })

        # 2. Purchases for this broker (Include if sauda_type is ALL or PURCHASE)
        if sauda_type_filter in ('', 'ALL', 'PURCHASE'):
            purchases = PurchaseMaster.objects.filter(org=org, broker=selected_broker)
            if start_date:
                purchases = purchases.filter(invdate__gte=start_date)
            if end_date:
                purchases = purchases.filter(invdate__lte=end_date)
            if party_filter and party_filter != 'all':
                purchases = purchases.filter(party_id=party_filter)
            if firm_filter and firm_filter != 'all':
                purchases = purchases.filter(firm_id=firm_filter)

            purchases = purchases.prefetch_related('details').select_related('party', 'firm').order_by('invdate')
            for p in purchases:
                weight = sum((d.qty for d in p.details.all()), Decimal('0.00'))
                records.append({
                    'date': p.invdate,
                    'sauda_type': 'Purchase',
                    'invno': p.invno,
                    'serial_no': p.serial_no,
                    'party': p.party.partyname if p.party else '-',
                    'firm': p.firm.firmname if p.firm else '-',
                    'final_weight': weight,
                    'dalali': p.dramt or Decimal('0.00'),
                    'dr_rate': p.dr or Decimal('0.00'),
                })

        # 3. Multi-Delivery Saudas for this broker
        if sauda_type_filter in ('', 'ALL', 'MULTI', 'SALE', 'PURCHASE'):
            md_saudas = MultiDeliverySauda.objects.filter(org=org, broker=selected_broker)
            if sauda_type_filter in ('SALE', 'PURCHASE'):
                md_saudas = md_saudas.filter(sauda_type=sauda_type_filter)
            if start_date:
                md_saudas = md_saudas.filter(sauda_date__gte=start_date)
            if end_date:
                md_saudas = md_saudas.filter(sauda_date__lte=end_date)
            if party_filter and party_filter != 'all':
                md_saudas = md_saudas.filter(party_id=party_filter)
            if firm_filter and firm_filter != 'all':
                md_saudas = md_saudas.filter(firm_id=firm_filter)

            md_saudas = md_saudas.select_related('party', 'firm', 'item').order_by('sauda_date')
            for md in md_saudas:
                records.append({
                    'date': md.sauda_date,
                    'sauda_type': f"Multi-Delivery {md.get_sauda_type_display()}",
                    'invno': md.sauda_no,
                    'serial_no': md.sauda_no,
                    'is_multi_delivery': True,
                    'md_id': md.id,
                    'party': md.party.partyname if md.party else '-',
                    'firm': md.firm.firmname if md.firm else '-',
                    'final_weight': md.total_weight or Decimal('0.00'),
                    'dalali': md.dramt or Decimal('0.00'),
                    'dr_rate': md.dr or Decimal('0.00'),
                })

        # Sort records by date
        records.sort(key=lambda r: r['date'] or date.min)

        for r in records:
            total_weight += r['final_weight']
            total_dalali += r['dalali']

    # Handle Print / PDF export
    action = request.POST.get('action') or request.GET.get('action') or request.GET.get('export')
    if action == 'pdf' and selected_broker:
        try:
            pdf = get_unicode_pdf(orientation="P", unit="mm", format="A4")
            font_name = getattr(pdf, "default_font_name", "Helvetica")
            pdf.set_margins(15, 15, 15)
            pdf.add_page()

            org_name = getattr(org, "name", str(org)) if org else ""
            if org_name:
                pdf.set_font(font_name, "B", 14)
                pdf.cell(0, 7, str(org_name), ln=True, align="C")

            pdf.set_font(font_name, "B", 12)
            pdf.cell(0, 7, f"Broker Sauda Summary - {selected_broker.brokername}", ln=True, align="C")
            pdf.set_font(font_name, "", 9)
            pdf.cell(0, 5, f"Date: {date.today().strftime('%d-%m-%Y')}", ln=True, align="C")
            pdf.ln(4)

            # Table header
            headers = ["Date of Sauda", "Type", "Party (Counterparty)", "Firm", "Final Weight (Qtl)", "Dalali (Rs)"]
            widths = [26, 22, 52, 35, 25, 20]
            pdf.set_fill_color(230, 240, 255)
            pdf.set_font(font_name, "B", 9)
            for i, h in enumerate(headers):
                pdf.cell(widths[i], 8, h, border=1, align="C", fill=True)
            pdf.ln(8)

            pdf.set_font(font_name, "", 9)
            for r in records:
                pdf.cell(widths[0], 7, r['date'].strftime('%d-%m-%Y') if r['date'] else "-", border=1, align="C")
                pdf.cell(widths[1], 7, r['sauda_type'], border=1, align="C")
                pdf.cell(widths[2], 7, str(r['party'])[:28], border=1, align="L")
                pdf.cell(widths[3], 7, str(r['firm'])[:20], border=1, align="L")
                pdf.cell(widths[4], 7, f"{r['final_weight']:.2f}", border=1, align="R")
                pdf.cell(widths[5], 7, f"{r['dalali']:.2f}", border=1, align="R")
                pdf.ln(7)

            # Totals
            pdf.set_font(font_name, "B", 9)
            pdf.cell(widths[0] + widths[1] + widths[2] + widths[3], 8, "Total", border=1, align="R")
            pdf.cell(widths[4], 8, f"{total_weight:.2f}", border=1, align="R")
            pdf.cell(widths[5], 8, f"{total_dalali:.2f}", border=1, align="R")
            pdf.ln(8)

            buf = io.BytesIO()
            pdf.output(buf)
            buf.seek(0)
            resp = HttpResponse(buf.read(), content_type="application/pdf")
            from django.utils.text import slugify
            safe_name = slugify(selected_broker.brokername) or "broker"
            resp["Content-Disposition"] = f'inline; filename="sauda_summary_{safe_name}.pdf"'
            return resp
        except Exception as e:
            messages.error(request, f"Error generating PDF: {e}")

    return render(request, 'brokerapp/account/broker_sauda_summary.html', {
        'brokers': brokers,
        'parties': parties,
        'firms': firms,
        'selected_broker': selected_broker,
        'records': records,
        'total_weight': total_weight,
        'total_dalali': total_dalali,
        'sauda_type_filter': sauda_type_filter,
        'party_filter': party_filter,
        'firm_filter': firm_filter,
        'start_date': start_date_str,
        'end_date': end_date_str,
    })


# ==============================================================================
# MULTI-DELIVERY SAUDA MODULE VIEWS
# ==============================================================================

@login_required
def multi_delivery_list(request):
    """
    List all Multi-Delivery Saudas with filtering and quick search.
    """
    org = request.current_org
    saudas = MultiDeliverySauda.objects.filter(org=org).select_related('party', 'broker', 'firm', 'item').prefetch_related('deliveries').order_by('-sauda_date', '-id')

    # Optional filters
    q_party = request.GET.get('party')
    q_broker = request.GET.get('broker')
    q_type = request.GET.get('sauda_type')
    start_date = request.GET.get('start_date')
    end_date = request.GET.get('end_date')

    if q_party and q_party != 'all':
        saudas = saudas.filter(party_id=q_party)
    if q_broker and q_broker != 'all':
        saudas = saudas.filter(broker_id=q_broker)
    if q_type and q_type in ('SALE', 'PURCHASE'):
        saudas = saudas.filter(sauda_type=q_type)
    if start_date:
        saudas = saudas.filter(sauda_date__gte=start_date)
    if end_date:
        saudas = saudas.filter(sauda_date__lte=end_date)

    parties = HeadParty.objects.filter(org=org).order_by('partyname')
    brokers = Broker.objects.filter(org=org).order_by('brokername')

    return render(request, 'brokerapp/multi_delivery_list.html', {
        'saudas': saudas,
        'parties': parties,
        'brokers': brokers,
        'selected_party': q_party,
        'selected_broker': q_broker,
        'selected_type': q_type,
        'start_date': start_date,
        'end_date': end_date,
    })


def generate_suggested_sauda_no(org, party=None, broker=None, sauda_date=None, exclude_sauda_id=None):
    """
    Generate intuitive, human-readable sauda_no: 01_Party_Broker_DDMM
    Auto-increments 01_, 02_, etc. if multiple exist for this party/date.
    """
    import re
    date_obj = sauda_date or date.today()
    if isinstance(date_obj, str):
        try:
            date_obj = datetime.strptime(date_obj, "%Y-%m-%d").date()
        except Exception:
            date_obj = date.today()

    date_str = date_obj.strftime("%d%m")

    party_slug = "PARTY"
    if party:
        p_name = getattr(party, "partyname", str(party)).strip()
        if p_name:
            words = p_name.split()
            first = re.sub(r'[^A-Za-z0-9]', '', words[0]) if words else ""
            party_slug = first.upper()[:12] if first else "PARTY"

    broker_slug = "DIRECT"
    if broker:
        b_name = getattr(broker, "brokername", str(broker)).strip()
        if b_name:
            words = b_name.split()
            first = re.sub(r'[^A-Za-z0-9]', '', words[0]) if words else ""
            broker_slug = first.upper()[:10] if first else "DIRECT"

    base_suffix = f"{party_slug}_{broker_slug}_{date_str}"

    # Find highest serial prefix for this suffix
    existing_qs = MultiDeliverySauda.objects.filter(org=org, sauda_no__endswith=base_suffix)
    if exclude_sauda_id:
        existing_qs = existing_qs.exclude(pk=exclude_sauda_id)

    max_serial = 0
    for s in existing_qs:
        s_no = s.sauda_no or ""
        parts = s_no.split("_")
        if len(parts) >= 2 and parts[0].isdigit():
            val = int(parts[0])
            if val > max_serial:
                max_serial = val

    next_serial = max_serial + 1
    return f"{next_serial:02d}_{base_suffix}"


@login_required
def multi_delivery_suggest_no(request):
    """
    AJAX endpoint to return an intuitive suggested sauda_no when Party, Broker, or Date changes.
    """
    org = request.current_org
    party_id = request.GET.get("party")
    broker_id = request.GET.get("broker")
    sauda_date = request.GET.get("date")

    party = HeadParty.objects.filter(pk=party_id, org=org).first() if party_id else None
    broker = Broker.objects.filter(pk=broker_id, org=org).first() if broker_id else None

    suggested = generate_suggested_sauda_no(org, party, broker, sauda_date)
    return JsonResponse({"suggested_no": suggested})


def render_multi_delivery_form_with_preserved_data(request, post_data, error_msg, sauda_id=None):
    """
    Re-renders multi_delivery_form.html with request.POST data and delivery items preserved
    on validation error, preventing data wipe and double entry for the user.
    """
    messages.error(request, error_msg)
    org = request.current_org

    party_pk = post_data.get("party")
    broker_pk = post_data.get("broker")
    firm_pk = post_data.get("firm")
    item_pk = post_data.get("item")

    party_obj = HeadParty.objects.filter(pk=party_pk, org=org).first() if party_pk else None
    broker_obj = Broker.objects.filter(pk=broker_pk, org=org).first() if broker_pk else None
    firm_obj = Firm.objects.filter(pk=firm_pk).first() if firm_pk else None
    item_obj = HeadItem.objects.filter(pk=item_pk, org=org).first() if item_pk else None

    sauda_date_str = post_data.get("sauda_date")
    sauda_date_obj = None
    if sauda_date_str:
        try:
            sauda_date_obj = datetime.strptime(sauda_date_str, "%Y-%m-%d").date()
        except Exception:
            sauda_date_obj = None

    class PseudoMultiDeliverySauda:
        def __init__(self):
            self.id = sauda_id
            self.pk = sauda_id
            self.sauda_no = post_data.get("sauda_no", "")
            self.sauda_type = post_data.get("sauda_type", "SALE").upper()
            self.sauda_date = sauda_date_obj or date.today()
            self.party = party_obj
            self.broker = broker_obj
            self.firm = firm_obj
            self.item = item_obj
            self.rate = to_decimal(post_data.get("rate", 0))
            self.total_bora = to_decimal(post_data.get("total_bora", 0))
            self.total_weight = to_decimal(post_data.get("total_weight", 0))
            self.gross_amount = to_decimal(post_data.get("gross_amount", 0))
            self.batavpercent = to_decimal(post_data.get("batavpercent", 0))
            self.batavamt = to_decimal(post_data.get("batavamt", 0))
            self.dr = to_decimal(post_data.get("dr", 0))
            self.dramt = to_decimal(post_data.get("dramt", 0))
            self.qi = to_decimal(post_data.get("qi", 0))
            self.other = to_decimal(post_data.get("other", 0))
            self.other_sign = post_data.get("other_sign", "-")
            self.total = to_decimal(post_data.get("total", 0))
            self.advance = to_decimal(post_data.get("advance", 0))
            self.advance_sign = post_data.get("advance_sign", "-")
            self.netamt = to_decimal(post_data.get("netamt", 0))
            self.remark = post_data.get("remark", "")

    pseudo_sauda = PseudoMultiDeliverySauda()
    deliveries_json = post_data.get("deliveries_json") or "[]"

    parties = HeadParty.objects.filter(org=org).order_by('partyname')
    brokers = Broker.objects.filter(org=org).order_by('brokername')
    items = HeadItem.objects.filter(org=org).order_by('item_name')
    firms = Firm.objects.all().order_by('firmname')

    return render(request, 'brokerapp/multi_delivery_form.html', {
        'next_sauda_no': pseudo_sauda.sauda_no or generate_suggested_sauda_no(org, party=party_obj, broker=broker_obj, sauda_date=pseudo_sauda.sauda_date),
        'today_date': pseudo_sauda.sauda_date,
        'parties': parties,
        'brokers': brokers,
        'items': items,
        'firms': firms,
        'sauda': pseudo_sauda,
        'deliveries_json': deliveries_json,
    })


@login_required
def multi_delivery_create(request):
    """
    Create a new Multi-Delivery Sauda contract with delivery parts.
    """
    org = request.current_org

    if request.method == "POST":
        sauda_no = request.POST.get("sauda_no", "").strip()
        sauda_type = request.POST.get("sauda_type", "SALE").upper()
        sauda_date_str = request.POST.get("sauda_date")
        sauda_date = datetime.strptime(sauda_date_str, "%Y-%m-%d").date() if sauda_date_str else date.today()

        party_pk = request.POST.get("party")
        broker_pk = request.POST.get("broker")
        firm_pk = request.POST.get("firm")
        item_pk = request.POST.get("item")

        if not party_pk or not broker_pk or not item_pk:
            return render_multi_delivery_form_with_preserved_data(request, request.POST, "Party, Broker, and Item are mandatory.")

        party = get_object_or_404(HeadParty, pk=party_pk, org=org)
        broker = get_object_or_404(Broker, pk=broker_pk, org=org)
        item = get_object_or_404(HeadItem, pk=item_pk, org=org)
        firm = get_object_or_404(Firm, pk=firm_pk) if firm_pk else None

        rate = to_decimal(request.POST.get("rate", 0))
        deliveries_json = request.POST.get("deliveries_json") or "[]"
        try:
            deliveries = json.loads(deliveries_json)
        except Exception:
            deliveries = []

        if not deliveries:
            return render_multi_delivery_form_with_preserved_data(request, request.POST, "Add at least one delivery part to save this sauda.")

        # Validate each delivery's Awak No. for duplicates and registered range
        seen_awaks = set()
        for idx, d in enumerate(deliveries, start=1):
            awk = str(d.get("awakno", "")).strip()
            if awk and firm:
                if awk in seen_awaks:
                    return render_multi_delivery_form_with_preserved_data(request, request.POST, f"Duplicate Awak No. '{awk}' entered multiple times in delivery parts!")
                seen_awaks.add(awk)

                is_valid, err_msg = validate_awak_no(awk, firm, org, entry_type=sauda_type)
                if not is_valid:
                    return render_multi_delivery_form_with_preserved_data(request, request.POST, f"Delivery Part #{idx}: {err_msg}")

        # Sum delivery totals
        calc_total_bora = sum((to_decimal(d.get("bora", 0)) for d in deliveries), Decimal("0"))
        calc_total_weight = sum((to_decimal(d.get("weight", 0)) for d in deliveries), Decimal("0"))

        # Financials
        gross_amount = to_decimal(request.POST.get("gross_amount", 0))
        if gross_amount == Decimal("0") and calc_total_weight > 0 and rate > 0:
            gross_amount = (calc_total_weight * rate) / Decimal("100")

        batavpercent = to_decimal(request.POST.get("batavpercent", 0))
        batavamt = to_decimal(request.POST.get("batavamt", 0))
        dr = to_decimal(request.POST.get("dr", 0))
        dramt = to_decimal(request.POST.get("dramt", 0))
        if dramt == Decimal("0") and dr > 0 and calc_total_weight > 0:
            dramt = (calc_total_weight * dr) / Decimal("100")

        qi = to_decimal(request.POST.get("qi", 0))
        other = to_decimal(request.POST.get("other", 0))
        other_sign = request.POST.get("other_sign", "-")
        advance = to_decimal(request.POST.get("advance", 0))
        advance_sign = request.POST.get("advance_sign", "-")

        # Calculations
        other_factor = 1 if other_sign == "+" else -1
        advance_factor = 1 if advance_sign == "+" else -1

        if sauda_type == "SALE":
            total = gross_amount - batavamt - dramt - qi + (other * other_factor)
        else:
            total = gross_amount - batavamt + dramt - qi + (other * other_factor)

        netamt = total + (advance * advance_factor)
        remark = request.POST.get("remark", "").strip()

        with transaction.atomic():
            if not sauda_no:
                count_saudas = MultiDeliverySauda.objects.filter(org=org).count()
                sauda_no = f"MDS-{count_saudas + 1:04d}"

            sauda = MultiDeliverySauda.objects.create(
                sauda_no=sauda_no,
                sauda_type=sauda_type,
                org=org,
                created_by=request.user,
                sauda_date=sauda_date,
                party=party,
                broker=broker,
                firm=firm,
                item=item,
                rate=rate,
                total_bora=calc_total_bora,
                total_weight=calc_total_weight,
                gross_amount=gross_amount,
                batavpercent=batavpercent,
                batavamt=batavamt,
                dr=dr,
                dramt=dramt,
                qi=qi,
                other=other,
                other_sign=other_sign,
                total=total,
                advance=advance,
                advance_sign=advance_sign,
                netamt=netamt,
                remark=remark,
            )

            for d in deliveries:
                d_date_str = d.get("date")
                d_date = datetime.strptime(d_date_str, "%Y-%m-%d").date() if d_date_str else sauda_date
                MultiDeliveryItem.objects.create(
                    sauda=sauda,
                    delivery_date=d_date,
                    awakno=d.get("awakno", "").strip() or None,
                    vehicleno=d.get("vehicleno", "").strip() or None,
                    bora=to_decimal(d.get("bora", 0)),
                    weight=to_decimal(d.get("weight", 0)),
                    lotno=d.get("lotno", "").strip() or None,
                    remark=d.get("remark", "").strip() or None,
                )

        messages.success(request, f"Multi-Delivery Sauda {sauda.sauda_no} saved successfully!")
        return redirect("multi_delivery_list")

    # GET: next sauda no (01_Party_Broker_DDMM)
    next_sauda_no = generate_suggested_sauda_no(org, sauda_date=date.today())

    parties = HeadParty.objects.filter(org=org).order_by('partyname')
    brokers = Broker.objects.filter(org=org).order_by('brokername')
    items = HeadItem.objects.filter(org=org).order_by('item_name')
    firms = Firm.objects.all().order_by('firmname')

    return render(request, 'brokerapp/multi_delivery_form.html', {
        'next_sauda_no': next_sauda_no,
        'today_date': date.today(),
        'parties': parties,
        'brokers': brokers,
        'items': items,
        'firms': firms,
        'sauda': None,
        'deliveries_json': '[]',
    })


@login_required
def multi_delivery_edit(request, pk):
    """
    Edit an existing Multi-Delivery Sauda contract.
    """
    org = request.current_org
    sauda = get_object_or_404(MultiDeliverySauda, pk=pk, org=org)

    if request.method == "POST":
        sauda_no = request.POST.get("sauda_no", sauda.sauda_no).strip()
        sauda_type = request.POST.get("sauda_type", sauda.sauda_type).upper()
        sauda_date_str = request.POST.get("sauda_date")
        sauda_date = datetime.strptime(sauda_date_str, "%Y-%m-%d").date() if sauda_date_str else sauda.sauda_date

        party_pk = request.POST.get("party")
        broker_pk = request.POST.get("broker")
        firm_pk = request.POST.get("firm")
        item_pk = request.POST.get("item")

        party = get_object_or_404(HeadParty, pk=party_pk, org=org)
        broker = get_object_or_404(Broker, pk=broker_pk, org=org)
        item = get_object_or_404(HeadItem, pk=item_pk, org=org)
        firm = get_object_or_404(Firm, pk=firm_pk) if firm_pk else None

        rate = to_decimal(request.POST.get("rate", 0))
        deliveries_json = request.POST.get("deliveries_json") or "[]"
        try:
            deliveries = json.loads(deliveries_json)
        except Exception:
            deliveries = []

        if not deliveries:
            return render_multi_delivery_form_with_preserved_data(request, request.POST, "Add at least one delivery part to save this sauda.", sauda_id=pk)

        # Validate each delivery's Awak No.
        seen_awaks = set()
        for idx, d in enumerate(deliveries, start=1):
            awk = str(d.get("awakno", "")).strip()
            if awk and firm:
                if awk in seen_awaks:
                    return render_multi_delivery_form_with_preserved_data(request, request.POST, f"Duplicate Awak No. '{awk}' entered multiple times in delivery parts!", sauda_id=pk)
                seen_awaks.add(awk)

                is_valid, err_msg = validate_awak_no(awk, firm, org, exclude_multi_delivery_sauda_id=sauda.pk, entry_type=sauda_type)
                if not is_valid:
                    return render_multi_delivery_form_with_preserved_data(request, request.POST, f"Delivery Part #{idx}: {err_msg}", sauda_id=pk)

        calc_total_bora = sum((to_decimal(d.get("bora", 0)) for d in deliveries), Decimal("0"))
        calc_total_weight = sum((to_decimal(d.get("weight", 0)) for d in deliveries), Decimal("0"))

        gross_amount = to_decimal(request.POST.get("gross_amount", 0))
        if gross_amount == Decimal("0") and calc_total_weight > 0 and rate > 0:
            gross_amount = (calc_total_weight * rate) / Decimal("100")

        batavpercent = to_decimal(request.POST.get("batavpercent", 0))
        batavamt = to_decimal(request.POST.get("batavamt", 0))
        dr = to_decimal(request.POST.get("dr", 0))
        dramt = to_decimal(request.POST.get("dramt", 0))
        if dramt == Decimal("0") and dr > 0 and calc_total_weight > 0:
            dramt = (calc_total_weight * dr) / Decimal("100")

        qi = to_decimal(request.POST.get("qi", 0))
        other = to_decimal(request.POST.get("other", 0))
        other_sign = request.POST.get("other_sign", "-")
        advance = to_decimal(request.POST.get("advance", 0))
        advance_sign = request.POST.get("advance_sign", "-")

        other_factor = 1 if other_sign == "+" else -1
        advance_factor = 1 if advance_sign == "+" else -1

        if sauda_type == "SALE":
            total = gross_amount - batavamt - dramt - qi + (other * other_factor)
        else:
            total = gross_amount - batavamt + dramt - qi + (other * other_factor)

        netamt = total + (advance * advance_factor)
        remark = request.POST.get("remark", "").strip()

        with transaction.atomic():
            sauda.sauda_no = sauda_no
            sauda.sauda_type = sauda_type
            sauda.sauda_date = sauda_date
            sauda.party = party
            sauda.broker = broker
            sauda.firm = firm
            sauda.item = item
            sauda.rate = rate
            sauda.total_bora = calc_total_bora
            sauda.total_weight = calc_total_weight
            sauda.gross_amount = gross_amount
            sauda.batavpercent = batavpercent
            sauda.batavamt = batavamt
            sauda.dr = dr
            sauda.dramt = dramt
            sauda.qi = qi
            sauda.other = other
            sauda.other_sign = other_sign
            sauda.total = total
            sauda.advance = advance
            sauda.advance_sign = advance_sign
            sauda.netamt = netamt
            sauda.remark = remark
            sauda.save()

            sauda.deliveries.all().delete()
            for d in deliveries:
                d_date_str = d.get("date")
                d_date = datetime.strptime(d_date_str, "%Y-%m-%d").date() if d_date_str else sauda_date
                MultiDeliveryItem.objects.create(
                    sauda=sauda,
                    delivery_date=d_date,
                    awakno=d.get("awakno", "").strip() or None,
                    vehicleno=d.get("vehicleno", "").strip() or None,
                    bora=to_decimal(d.get("bora", 0)),
                    weight=to_decimal(d.get("weight", 0)),
                    lotno=d.get("lotno", "").strip() or None,
                    remark=d.get("remark", "").strip() or None,
                )

        messages.success(request, f"Multi-Delivery Sauda {sauda.sauda_no} updated successfully!")
        return redirect("multi_delivery_list")

    # GET: Existing deliveries json
    existing_deliveries = []
    for d in sauda.deliveries.all():
        existing_deliveries.append({
            "date": d.delivery_date.strftime("%Y-%m-%d") if d.delivery_date else "",
            "awakno": d.awakno or "",
            "vehicleno": d.vehicleno or "",
            "bora": float(d.bora or 0),
            "weight": float(d.weight or 0),
            "lotno": d.lotno or "",
            "remark": d.remark or "",
        })

    parties = HeadParty.objects.filter(org=org).order_by('partyname')
    brokers = Broker.objects.filter(org=org).order_by('brokername')
    items = HeadItem.objects.filter(org=org).order_by('item_name')
    firms = Firm.objects.all().order_by('firmname')

    return render(request, 'brokerapp/multi_delivery_form.html', {
        'next_sauda_no': sauda.sauda_no,
        'today_date': sauda.sauda_date,
        'parties': parties,
        'brokers': brokers,
        'items': items,
        'firms': firms,
        'sauda': sauda,
        'deliveries_json': json.dumps(existing_deliveries),
    })


@login_required
def multi_delivery_delete(request, pk):
    """
    Delete a Multi-Delivery Sauda and its deliveries.
    """
    org = request.current_org
    sauda = get_object_or_404(MultiDeliverySauda, pk=pk, org=org)
    s_no = sauda.sauda_no
    sauda.delete()
    messages.success(request, f"Multi-Delivery Sauda {s_no} deleted successfully.")
    return redirect("multi_delivery_list")


@login_required
def multi_delivery_pdf(request, pk):
    """
    Generate professional printable PDF for Multi-Delivery Sauda invoice.
    """
    org = request.current_org
    sauda = get_object_or_404(MultiDeliverySauda, pk=pk, org=org)

    pdf = get_unicode_pdf(orientation="P", unit="mm", format="A4")
    font_name = getattr(pdf, "default_font_name", "Helvetica")
    pdf.set_margins(15, 15, 15)
    pdf.add_page()

    # Header
    org_name = getattr(org, "name", str(org)) if org else ""
    if org_name:
        pdf.set_font(font_name, "B", 16)
        pdf.cell(0, 8, str(org_name), ln=True, align="C")

    pdf.set_font(font_name, "B", 12)
    sauda_label = f"MULTI-DELIVERY {sauda.get_sauda_type_display().upper()} SAUDA CONTRACT"
    pdf.cell(0, 7, sauda_label, ln=True, align="C")
    pdf.set_font(font_name, "", 9)
    pdf.cell(0, 5, f"Date: {sauda.sauda_date.strftime('%d-%m-%Y')}  |  Sauda No: {sauda.sauda_no}", ln=True, align="C")
    pdf.ln(3)

    # Metadata Grid
    pdf.set_fill_color(245, 245, 245)
    pdf.set_font(font_name, "B", 9)
    pdf.cell(90, 6, f"Party: {sauda.party.partyname if sauda.party else '-'}", border=1, fill=True)
    pdf.cell(90, 6, f"Broker: {sauda.broker.brokername if sauda.broker else '-'}", border=1, ln=True, fill=True)

    pdf.cell(90, 6, f"Firm: {sauda.firm.firmname if sauda.firm else '-'}", border=1)
    pdf.cell(90, 6, f"Commodity / Item: {sauda.item.item_name if sauda.item else '-'}", border=1, ln=True)

    pdf.cell(90, 6, f"Contract Rate: Rs. {sauda.rate:.2f} per Qtl", border=1, fill=True)
    pdf.cell(90, 6, f"Contract Type: {sauda.get_sauda_type_display()}", border=1, ln=True, fill=True)
    pdf.ln(4)

    # Deliveries Table
    headers = ["#", "Delivery Date", "Awak No", "Vehicle No", "Bora", "Weight (Qtl)", "Lot No"]
    widths = [10, 28, 25, 32, 22, 28, 35]

    pdf.set_fill_color(230, 240, 255)
    pdf.set_font(font_name, "B", 9)
    for i, h in enumerate(headers):
        pdf.cell(widths[i], 7, h, border=1, align="C", fill=True)
    pdf.ln(7)

    pdf.set_font(font_name, "", 8)
    for idx, d in enumerate(sauda.deliveries.all(), start=1):
        pdf.cell(widths[0], 6, str(idx), border=1, align="C")
        pdf.cell(widths[1], 6, d.delivery_date.strftime('%d-%m-%Y') if d.delivery_date else "-", border=1, align="C")
        pdf.cell(widths[2], 6, str(d.awakno or "-"), border=1, align="C")
        pdf.cell(widths[3], 6, str(d.vehicleno or "-"), border=1, align="L")
        pdf.cell(widths[4], 6, f"{d.bora:.0f}", border=1, align="R")
        pdf.cell(widths[5], 6, f"{d.weight:.2f}", border=1, align="R")
        pdf.cell(widths[6], 6, str(d.lotno or "-"), border=1, align="L")
        pdf.ln(6)

    # Totals Row
    pdf.set_font(font_name, "B", 9)
    pdf.cell(widths[0] + widths[1] + widths[2] + widths[3], 7, "Total Deliveries", border=1, align="R")
    pdf.cell(widths[4], 7, f"{sauda.total_bora:.0f}", border=1, align="R")
    pdf.cell(widths[5], 7, f"{sauda.total_weight:.2f}", border=1, align="R")
    pdf.cell(widths[6], 7, "", border=1)
    pdf.ln(8)

    # Deductions Summary Box
    ded_box_x = pdf.w - 15 - 90
    ded_lines = [
        ("Gross Commodity Amount", f"{sauda.gross_amount:.2f}"),
    ]
    if sauda.batavamt:
        ded_lines.append((f"Batav ({sauda.batavpercent:.2f}%) (-)", f"{sauda.batavamt:.2f}"))
    if sauda.dramt:
        sign = "(-)" if sauda.sauda_type == "SALE" else "(+)"
        ded_lines.append((f"Dalali ({sauda.dr:.2f}/Q) {sign}", f"{sauda.dramt:.2f}"))
    if sauda.qi:
        ded_lines.append(("Per Lot Expenses (-)", f"{sauda.qi:.2f}"))
    if sauda.other:
        ded_lines.append((f"Other ({sauda.other_sign})", f"{sauda.other:.2f}"))
    if sauda.advance:
        ded_lines.append((f"Advance ({sauda.advance_sign})", f"{sauda.advance:.2f}"))
    ded_lines.append(("Net Sauda Payable / Receivable", f"{sauda.netamt:.2f}"))

    for lbl, v in ded_lines:
        pdf.set_x(ded_box_x)
        is_net = (lbl == "Net Sauda Payable / Receivable")
        pdf.set_font(font_name, "B" if is_net else "", 9)
        pdf.cell(55, 6, lbl, border=0, align="R")
        pdf.cell(35, 6, v, border=0, align="R")
        pdf.ln(6)

    if sauda.remark:
        pdf.ln(3)
        pdf.set_font(font_name, "I", 8)
        pdf.cell(0, 5, f"Remark: {sauda.remark}", ln=True)

    buf = io.BytesIO()
    pdf.output(buf)
    buf.seek(0)
    resp = HttpResponse(buf.read(), content_type="application/pdf")
    from django.utils.text import slugify
    safe_name = slugify(sauda.sauda_no) or "sauda"
    resp["Content-Disposition"] = f'inline; filename="multi_delivery_{safe_name}.pdf"'
    return resp


# ---------- original party_statement (uses helper) ----------
class PartyStatementView(TemplateView):
    """
    Single URL Party Statement view. Buttons POST with name="action":
     - statement      : show table
     - print          : render printable HTML
     - export_excel   : return .xlsx
     - pdf            : return PDF (fpdf)
    """
    template_name = "brokerapp/account/party_statement.html"
    printable_template = "brokerapp/account/party_statement_printable.html"

    def get(self, request, *args, **kwargs):
        parties = HeadParty.objects.order_by("partyname")

        party_id = request.GET.get("party")
        sort_by = request.GET.get("sort", "date")
        direction = request.GET.get("dir", "asc")

        # If no party selected → show blank page
        if not party_id:
            return self.render_to_response({
                "parties": parties,
                "selected": None,
                "entries": [],
                "total_debit": Decimal("0"),
                "total_credit": Decimal("0"),
                "balance": Decimal("0"),
                "sort_by": sort_by,
                "direction": direction,
            })

        # Load selected party safely
        try:
            head = HeadParty.objects.get(pk=party_id)
        except HeadParty.DoesNotExist:
            return self.render_to_response({
                "parties": parties,
                "selected": None,
                "entries": [],
                "total_debit": Decimal("0"),
                "total_credit": Decimal("0"),
                "balance": Decimal("0"),
                "sort_by": sort_by,
                "direction": direction,
            })

        entries, total_debit, total_credit, balance = self._build_entries(
            head,
            sort_by=sort_by,
            direction=direction
        )
        left_entries, right_entries = self._split_entries(entries)

        return self.render_to_response({
            "parties": parties,
            "selected": head,
            "entries": entries,
            "left_entries": left_entries,
            "right_entries": right_entries,
            "total_debit": total_debit,
            "total_credit": total_credit,
            "balance": balance,
            "sort_by": sort_by,
            "direction": direction,
        })

    def post(self, request, *args, **kwargs):
        """
        Process POST actions. Always returns an HttpResponse.
        """
        action = request.POST.get("action")
        # handle both header POST (party in POST) or fallback to GET param
        party_id = request.POST.get("party") or request.GET.get("party")
        parties = HeadParty.objects.order_by("partyname")

        # if no party selected and action requires party -> show page with message
        if not party_id:
            # For actions that do not require a party, still return page (here all require a party)
            ctx = {
                "parties": parties,
                "selected": None,
                "entries": [],
                "total_debit": Decimal("0"),
                "total_credit": Decimal("0"),
                "balance": Decimal("0"),
            }
            return self.render_to_response(ctx)

        # load party and compute entries
        head = get_object_or_404(HeadParty, pk=party_id)
        sort_by = request.GET.get("sort", "date")
        direction = request.GET.get("dir", "asc")

        entries, total_debit, total_credit, balance = self._build_entries(
            head,
            sort_by=sort_by,
            direction=direction
        )
        left_entries, right_entries = self._split_entries(entries)

        sauda_items = []
        for e in entries:
            obj = e.get("obj")
            etype = e.get("type")
            if etype in ("sale", "purchase") and obj:
                sauda_items.append((etype, obj))

        ctx = {
            "parties": parties,
            "selected": head,
            "entries": entries,
            "left_entries": left_entries,
            "right_entries": right_entries,
            "sauda_items": sauda_items,
            "total_debit": total_debit,
            "total_credit": total_credit,
            "balance": balance,
            "today": date.today(),
            "sort_by": sort_by,
            "direction": direction,
        }

        # ---------- show statement ----------
        if action in (None, "statement"):
            return self.render_to_response(ctx)

        
        # ---------- email (PDF attachment via FPDF) ----------
        if action == "email":
            # party ke paas email na ho to warning
            if not getattr(head, "email", None):
                messages.warning(request, "Selected party has no email address.")
                return self.render_to_response(ctx)

            if FPDF is None:
                messages.warning(
                    request,
                    "PDF package 'fpdf' not installed. Install with: pip install fpdf",
                )
                return self.render_to_response(ctx)

            # helper to avoid FPDF unicode errors (keeps ascii only)
            def safe_text(val, maxlen=None):
                s = "" if val is None else str(val)
                s = s.replace("—", "-").replace("–", "-")
                s = "".join(ch if ord(ch) < 128 else "?" for ch in s)
                return s[:maxlen] if maxlen else s

            try:
                # --- 1) FPDF PDF generate (same style as pdf action) ---
                pdf = FPDF()
                pdf.add_page()
                pdf.set_auto_page_break(auto=True, margin=10)

                # Header
                pdf.set_font("Helvetica", "B", 14)
                pdf.cell(0, 10, safe_text(f"Party Statement - {head.partyname}", 140), ln=True, align="C")
                pdf.set_font("Helvetica", "", 10)
                pdf.cell(0, 6, safe_text(f"Generated on: {date.today().strftime('%d-%m-%Y')}", 80), ln=True, align="C")
                pdf.ln(4)

                headers = ["Entry No", "Date", "Debit", "Credit", "Firm", "Remark", "Balance"]
                widths = widths = [18, 20, 22, 22, 24, 60, 24]


                pdf.set_font("Helvetica", "B", 9)
                for i, h in enumerate(headers):
                    pdf.cell(widths[i], 8, safe_text(h, 40), border=1, align="C")
                pdf.ln(8)

                pdf.set_font("Helvetica", "", 9)
                for e in entries:
                    vals = [
                        safe_text(e.get("entry_no", ""), 20),
                        safe_text(e["date"].strftime("%Y-%m-%d") if e["date"] else "", 20),
                        safe_text(f"{(e.get('debit') or Decimal('0')):.2f}", 20),
                        safe_text(f"{(e.get('credit') or Decimal('0')):.2f}", 20),
                        safe_text(e.get("firm_name", ""), 28),
                        safe_text(e.get("remark", ""), 120),
                        safe_text(f"{(e.get('balance') or Decimal('0')):.2f}", 20),
                    ]
                    for i, v in enumerate(vals):
                        pdf.cell(widths[i], 7, v, border=1, align="L" if i in (0, 1, 4) else "R")
                    pdf.ln(7)

                pdf.set_font("Helvetica", "B", 9)
                pdf.cell(widths[0] + widths[1], 8, safe_text("TOTAL", 40), border=1, align="L")
                pdf.cell(widths[2], 8, safe_text(f"{total_debit:.2f}", 20), border=1, align="R")
                pdf.cell(widths[3], 8, safe_text(f"{total_credit:.2f}", 20), border=1, align="R")
                pdf.cell(widths[4], 8, "", border=1, align="R")   # Firm blank
                pdf.cell(widths[5], 8, "", border=1, align="R")   # Remark blank
                pdf.cell(widths[6], 8, safe_text(f"{balance:.2f}", 20), border=1, align="R")  # Balance total


                buf = io.BytesIO()
                pdf.output(buf)
                buf.seek(0)
                pdf_bytes = buf.read()

                safe_name = "".join(ch if ord(ch) < 128 else "?" for ch in head.partyname)[:40]

                # --- 2) Email with PDF attachment ---
                subject = f"Party Statement - {head.partyname}"
                body = (
                    f"Dear {head.partyname},\n\n"
                    "Please find your detailed party statement attached as PDF.\n\n"
                    f"Total Debit : {total_debit:.2f}\n"
                    f"Total Credit: {total_credit:.2f}\n"
                    f"Balance     : {balance:.2f}\n\n"
                    "Thank you."
                )

                email = EmailMessage(
                    subject,
                    body,
                    settings.DEFAULT_FROM_EMAIL,
                    [head.email],
                )
                email.attach(
                    f"party_statement_{safe_name}.pdf",
                    pdf_bytes,
                    "application/pdf",
                )
                email.send(fail_silently=False)

                messages.success(request, f"Party statement PDF emailed to {head.email}.")

            except Exception as e:
                messages.warning(request, f"Statement PDF ready but email not sent: {e}")

            return self.render_to_response(ctx)

        
        # ---------- printable ----------
        if action == "print":
            return render(request, self.printable_template, ctx)

        # ---------- excel ----------
        if action == "export_excel":
            if Workbook is None:
                return HttpResponse(
                    "Required package 'openpyxl' not installed. Install with: pip install openpyxl",
                    content_type="text/plain",
                    status=500
                )
            try:
                from itertools import zip_longest
                wb = Workbook()
                ws = wb.active
                ws.title = "Party Statement"
                ws.append([f"Party Statement - {head.partyname}"])
                ws.append(["PURCHASE / CREDIT", "", "", "", "", "", "SALE / DEBIT", "", "", "", ""])
                headers = [
                    "Entry No", "Date", "Firm", "Remark", "Purchase / Cr",
                    "",
                    "Entry No", "Date", "Firm", "Remark", "Sale / Dr",
                ]
                ws.append(headers)
                for le, re_item in zip_longest(left_entries, right_entries, fillvalue=None):
                    l_vals = [
                        le.get("entry_no") if le else "",
                        le["date"].strftime("%Y-%m-%d") if (le and le.get("date")) else "",
                        (le.get("firm_name") or "") if le else "",
                        (le.get("remark") or "") if le else "",
                        float(le.get("amount") or 0) if le else "",
                    ]
                    r_vals = [
                        re_item.get("entry_no") if re_item else "",
                        re_item["date"].strftime("%Y-%m-%d") if (re_item and re_item.get("date")) else "",
                        (re_item.get("firm_name") or "") if re_item else "",
                        (re_item.get("remark") or "") if re_item else "",
                        float(re_item.get("amount") or 0) if re_item else "",
                    ]
                    ws.append(l_vals + [""] + r_vals)
                ws.append([])
                ws.append([
                    "", "Total Purchase / Cr", "", "", float(total_credit),
                    "",
                    "", "Total Sale / Dr", "", "", float(total_debit),
                ])
                ws.append(["", "Net Balance (Dr - Cr)", "", "", float(balance)])

                if get_column_letter:
                    for i, col in enumerate(ws.columns, start=1):
                        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                        ws.column_dimensions[get_column_letter(i)].width = max_len + 2

                out = io.BytesIO()
                wb.save(out)
                out.seek(0)
                resp = HttpResponse(
                    out.read(),
                    content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                safe_name = "".join(ch if ord(ch) < 128 else "?" for ch in head.partyname)[:40]
                resp["Content-Disposition"] = f'attachment; filename="party_statement_{safe_name}.xlsx"'
                return resp
            except Exception as exc:
                return HttpResponse(f"Excel export failed: {exc}", content_type="text/plain", status=500)

        # ---------- pdf ----------
        if action == "pdf":
            try:
                from itertools import zip_longest
                pdf = get_unicode_pdf()
                font_name = getattr(pdf, "default_font_name", "Helvetica")
                pdf.add_page(orientation="L")
                pdf.set_auto_page_break(auto=True, margin=12)

                # Page 1: Executive 2-Column Ledger Summary (Landscape A4: 277mm printable width)
                org_name = getattr(request.current_org, "name", "") if hasattr(request, "current_org") else ""
                if org_name:
                    pdf.set_font(font_name, "B", 14)
                    pdf.cell(0, 7, str(org_name), ln=True, align="C")

                pdf.set_font(font_name, "B", 13)
                pdf.cell(0, 8, f"Party Statement - {head.partyname}", ln=True, align="C")
                pdf.set_font(font_name, "", 9)
                pdf.cell(0, 5, f"Generated on: {date.today().strftime('%d-%m-%Y')}", ln=True, align="C")
                pdf.ln(3)

                def _fit_text(text, max_w):
                    s = str(text or "")
                    if pdf.get_string_width(s) <= max_w:
                        return s
                    while len(s) > 1 and pdf.get_string_width(s + "..") > max_w:
                        s = s[:-1]
                    return s + ".." if len(s) > 0 else ""

                def _calc_side_widths(side_entries):
                    pdf.set_font(font_name, "", 8)
                    max_firm = pdf.get_string_width("Firm") + 4
                    for item in side_entries:
                        fw = pdf.get_string_width(str(item.get("firm_name") or "")) + 4
                        if fw > max_firm:
                            max_firm = fw
                    firm_w = max(24, min(44, round(max_firm, 1)))
                    # Total per side = 136mm (16 + 18 + firm_w + remark_w + 24 = 136)
                    remark_w = 136 - (16 + 18 + firm_w + 24)
                    return [16, 18, firm_w, remark_w, 24]

                l_widths = _calc_side_widths(left_entries)
                r_widths = _calc_side_widths(right_entries)
                gap_w = 5

                # Side-by-side section banners
                pdf.set_font(font_name, "B", 9)
                pdf.set_fill_color(220, 245, 225)
                pdf.cell(136, 7, "PURCHASE / CREDIT", border=1, align="C", fill=True)
                pdf.cell(gap_w, 7, "", border=0)
                pdf.set_fill_color(225, 235, 255)
                pdf.cell(136, 7, "SALE / DEBIT", border=1, align="C", fill=True)
                pdf.ln(7)

                side_headers = ["Entry No", "Date", "Firm", "Remark", "Amount"]
                pdf.set_fill_color(240, 244, 248)
                pdf.set_font(font_name, "B", 8)
                for i, h in enumerate(side_headers):
                    pdf.cell(l_widths[i], 7, h, border=1, align="C", fill=True)
                pdf.cell(gap_w, 7, "", border=0)
                for i, h in enumerate(side_headers):
                    pdf.cell(r_widths[i], 7, h, border=1, align="C", fill=True)
                pdf.ln(7)

                pdf.set_font(font_name, "", 8)
                for le, re_item in zip_longest(left_entries, right_entries, fillvalue=None):
                    if le:
                        l_vals = [
                            _fit_text(le.get("entry_no", ""), l_widths[0] - 2),
                            le["date"].strftime("%d-%m-%y") if le.get("date") else "",
                            _fit_text(le.get("firm_name", ""), l_widths[2] - 2),
                            _fit_text(le.get("remark", ""), l_widths[3] - 2),
                            f"{(le.get('amount') or Decimal('0')):.2f}",
                        ]
                    else:
                        l_vals = ["", "", "", "", ""]

                    if re_item:
                        r_vals = [
                            _fit_text(re_item.get("entry_no", ""), r_widths[0] - 2),
                            re_item["date"].strftime("%d-%m-%y") if re_item.get("date") else "",
                            _fit_text(re_item.get("firm_name", ""), r_widths[2] - 2),
                            _fit_text(re_item.get("remark", ""), r_widths[3] - 2),
                            f"{(re_item.get('amount') or Decimal('0')):.2f}",
                        ]
                    else:
                        r_vals = ["", "", "", "", ""]

                    for i, v in enumerate(l_vals):
                        align = "R" if i == 4 else ("C" if i in (0, 1) else "L")
                        pdf.cell(l_widths[i], 6, v, border=1, align=align)
                    pdf.cell(gap_w, 6, "", border=0)
                    for i, v in enumerate(r_vals):
                        align = "R" if i == 4 else ("C" if i in (0, 1) else "L")
                        pdf.cell(r_widths[i], 6, v, border=1, align=align)
                    pdf.ln(6)

                pdf.set_font(font_name, "B", 9)
                pdf.cell(sum(l_widths[:4]), 7, "TOTAL PURCHASE / CREDIT", border=1, align="L")
                pdf.cell(l_widths[4], 7, f"{total_credit:.2f}", border=1, align="R")
                pdf.cell(gap_w, 7, "", border=0)
                pdf.cell(sum(r_widths[:4]), 7, "TOTAL SALE / DEBIT", border=1, align="L")
                pdf.cell(r_widths[4], 7, f"{total_debit:.2f}", border=1, align="R")
                pdf.ln(9)

                pdf.set_fill_color(245, 245, 245)
                pdf.cell(277, 8, f"NET BALANCE (Sale/Dr - Purchase/Cr): {balance:.2f}", border=1, align="C", fill=True)
                pdf.ln(8)

                # Page 2+: Detailed Sauda & Invoice Audit Trail (Backside sheets)
                sauda_items = []
                for e in entries:
                    obj = e.get("obj")
                    etype = e.get("type")
                    if etype in ("sale", "purchase") and obj:
                        sauda_items.append((etype, obj))

                if sauda_items:
                    pdf.add_page()
                    pdf.set_font(font_name, "B", 12)
                    pdf.cell(0, 8, "DETAILED SAUDA & INVOICE CALCULATION AUDIT TRAIL", ln=True, align="C")
                    pdf.set_font(font_name, "I", 9)
                    pdf.cell(0, 5, f"Complete Item & Deduction Breakdown for {head.partyname}", ln=True, align="C")
                    pdf.ln(5)

                    for etype, master in sauda_items:
                        # Ensure space for header + rows + deductions (approx 65mm minimum)
                        if pdf.get_y() > 220:
                            pdf.add_page()

                        is_sale = (etype == "sale")
                        label_type = "SALE INVOICE" if is_sale else "PURCHASE INVOICE"
                        sno_val = getattr(master, "serial_no", "-") or "-"
                        inv_val = getattr(master, "invno", "-") or "-"
                        date_val = master.invdate.strftime("%d-%m-%Y") if master.invdate else "-"
                        firm_name = getattr(master.firm, "firmname", "-") if getattr(master, "firm", None) else "-"
                        broker_name = getattr(master.broker, "brokername", "-") if getattr(master, "broker", None) else "-"
                        veh_val = getattr(master, "vehicleno", "-") or "-"
                        rst_val = getattr(master, "extra", "-") or "-"

                        # Sauda Card Header Banner
                        pdf.set_fill_color(240, 240, 240)
                        pdf.set_font(font_name, "B", 9)
                        pdf.cell(0, 6, f"[{label_type}] Inv No: {inv_val}  |  Date: {date_val}  |  Firm: {firm_name}", border=1, ln=True, fill=True)

                        pdf.set_font(font_name, "", 8)
                        meta_info = f"Broker: {broker_name}   |   Vehicle: {veh_val}   |   RST: {rst_val}"
                        pdf.cell(0, 5, meta_info, border="LR", ln=True)

                        # Item breakdown table
                        item_headers = ["Lot No", "Item", "Bora", "BN", "BO", "TBWt", "FrkWt", "Net Qty", "Rate", "Amount"]
                        item_widths  = [18, 36, 15, 14, 14, 16, 15, 18, 16, 18]

                        pdf.set_font(font_name, "B", 8)
                        for idx, h in enumerate(item_headers):
                            pdf.cell(item_widths[idx], 6, h, border=1, align="C")
                        pdf.ln(6)

                        pdf.set_font(font_name, "", 8)
                        details = master.details.all()
                        for d in details:
                            if pdf.get_y() > 260:
                                pdf.add_page()
                            d_row = [
                                str(getattr(d, "lotno", "-") or "-"),
                                str(d.item.item_name if getattr(d, "item", None) else ""),
                                f"{getattr(d, 'bora', 0):.0f}",
                                f"{getattr(d, 'bn', 0):.0f}",
                                f"{getattr(d, 'bo', 0):.0f}",
                                f"{getattr(d, 'tbwt', 0):.2f}",
                                f"{getattr(d, 'frkwt', 0):.2f}",
                                f"{getattr(d, 'qty', 0):.2f}",
                                f"{getattr(d, 'rate', 0):.2f}",
                                f"{getattr(d, 'amount', 0):.2f}",
                            ]
                            for idx, val in enumerate(d_row):
                                align = "L" if idx in (0, 1) else "R"
                                pdf.cell(item_widths[idx], 5, val, border=1, align=align)
                            pdf.ln(5)

                        # Deductions & Net Block
                        if pdf.get_y() > 240:
                            pdf.add_page()

                        ded_lines = [("Gross Commodity Amount", f"{master.totalamt:.2f}")]
                        if getattr(master, "bora_amt", 0):
                            ded_lines.append(("Bora Amount (+)", f"{master.bora_amt:.2f}"))
                        if getattr(master, "batavamt", 0):
                            ded_lines.append((f"Batav ({master.batavpercent:.2f}%) (-)", f"{master.batavamt:.2f}"))
                        if getattr(master, "dramt", 0):
                            sign_str = "(-)" if is_sale else "(+)"
                            ded_lines.append((f"Dalali ({master.dr:.2f}/Q) {sign_str}", f"{master.dramt:.2f}"))
                        if not is_sale and getattr(master, "dramt_party", 0):
                            ded_lines.append((f"Dalali Party ({master.dr_party:.2f}/Q) (-)", f"{master.dramt_party:.2f}"))
                        if getattr(master, "qi", 0):
                            ded_lines.append(("Per Lot Expenses (-)", f"{master.qi:.2f}"))
                        if getattr(master, "other", 0):
                            ded_lines.append((f"Other ({getattr(master, 'other_sign', '-')})", f"{master.other:.2f}"))
                        if getattr(master, "advance", 0):
                            ded_lines.append((f"Advance ({getattr(master, 'advance_sign', '-')})", f"{master.advance:.2f}"))
                        ded_lines.append(("Net Sauda Amount", f"{master.netamt:.2f}"))

                        ded_box_x = pdf.w - 15 - 90
                        for lbl, v in ded_lines:
                            pdf.set_x(ded_box_x)
                            is_net = (lbl == "Net Sauda Amount")
                            pdf.set_font(font_name, "B" if is_net else "", 8)
                            pdf.cell(55, 5, lbl, border=0, align="R")
                            pdf.cell(35, 5, v, border=0, align="R")
                            pdf.ln(5)

                        pdf.ln(4)

                buf = io.BytesIO()
                pdf.output(buf)
                buf.seek(0)
                resp = HttpResponse(buf.read(), content_type="application/pdf")
                from django.utils.text import slugify
                safe_name = slugify(head.partyname) or f"party_{head.pk}"
                resp["Content-Disposition"] = f'inline; filename="party_statement_{safe_name}.pdf"'
                return resp
            except Exception as exc:
                return HttpResponse(f"PDF generation failed: {exc}", content_type="text/plain", status=500)

        # fallback: ensure a response always returned
        return self.render_to_response(ctx)

    # ---------- helper ----------
    def _split_entries(self, entries):
        """Split unified ledger entries into Left (Purchase/Credit) and Right (Sale/Debit) lists."""
        left_entries = []
        right_entries = []
        for e in entries:
            cr = Decimal(str(e.get("credit") or 0))
            dr = Decimal(str(e.get("debit") or 0))
            etype = e.get("type")
            if etype == "open":
                if cr > 0:
                    left_entries.append({**e, "amount": cr})
                if dr > 0:
                    right_entries.append({**e, "amount": dr})
            elif cr > 0 or etype in ("purchase", "jama"):
                left_entries.append({**e, "amount": cr})
            else:
                right_entries.append({**e, "amount": dr})
        return left_entries, right_entries

    def _build_entries(self, head, sort_by="date", direction="asc"):
        entries = []
        
        # helper: safely get firm label from different models
        def firm_label_from(obj):
            # try firm_name field
            name = getattr(obj, "firm_name", "") or ""
            firm_obj = getattr(obj, "firm", None)
            if not name and firm_obj:
                name = getattr(firm_obj, "firmname", str(firm_obj))
            return name or ""
        
        # 0) Opening Balance
        opening_dr = Decimal(str(getattr(head, "openingdebit", 0) or 0))
        opening_cr = Decimal(str(getattr(head, "openingcredit", 0) or 0))

        if opening_dr or opening_cr:
            entries.append({
                "entry_no": "OPEN", 
                "date": None,
                "debit": opening_dr,
                "credit": opening_cr,
                "remark": "Opening Balance",
                "firm_name": "",
                "type": "open",
            })

        for s in SaleMaster.objects.filter(party=head).prefetch_related('details__item').select_related('broker', 'firm').order_by("invdate"):
            entries.append({"entry_no": s.invno, 
                            "date": s.invdate,
                            "debit": s.netamt, 
                            "credit": Decimal("0"),
                            "remark": f"Sale - {s.remark}" if s.remark else f"Sale Inv#{s.invno}",
                            "firm_name": firm_label_from(s),
                            "type": "sale",
                            "obj": s,
                           })
        for p in PurchaseMaster.objects.filter(party=head).prefetch_related('details__item').select_related('broker', 'firm').order_by("invdate"):
            entries.append({"entry_no": p.invno,
                            "date": p.invdate,
                            "debit": Decimal("0"),
                            "credit": p.netamt,
                            "remark": f"Purchase - {p.remark}" if p.remark else f"Purchase Inv#{p.invno}",
                            "firm_name": firm_label_from(p),
                            "type": "purchase",
                            "obj": p,
                        })
        for n in NaameEntry.objects.filter(party=head).order_by('daily_page__date'):
            entries.append({"entry_no": n.entry_no,
                            "date": n.daily_page.date,
                            "debit": n.amount, 
                            "credit": Decimal("0"),
                            "remark": f"Naame - {n.remark}" if n.remark else "Naame",
                            "firm_name": firm_label_from(n),
                            "type": "naame",
                          })
        for j in JamaEntry.objects.filter(party=head).order_by('daily_page__date'):
            entries.append({"entry_no": j.entry_no, 
                            "date": j.daily_page.date,
                            "debit": Decimal("0"), 
                            "credit": j.amount,
                            "remark": f"Jama - {j.remark}" if j.remark else "Jama",
                            "firm_name": firm_label_from(j),
                            "type": "jama",
                        })
        for md in MultiDeliverySauda.objects.filter(party=head).prefetch_related('deliveries').select_related('broker', 'firm', 'item').order_by("sauda_date"):
            is_sale = (md.sauda_type == "SALE")
            entries.append({
                "entry_no": f"MDS-{md.sauda_no}",
                "date": md.sauda_date,
                "debit": md.netamt if is_sale else Decimal("0"),
                "credit": Decimal("0") if is_sale else md.netamt,
                "remark": f"Multi-Delivery {md.get_sauda_type_display()} - {md.remark}" if md.remark else f"Multi-Delivery {md.get_sauda_type_display()} #{md.sauda_no}",
                "firm_name": md.firm.firmname if md.firm else "-",
                "type": "multi_delivery",
                "raw_entry_no": md.id,
                "obj": md,
            })
        # sort + totals + running balance
        # sort entries: "OPEN" first, then by date
        from datetime import datetime

        # First calculate running balance in default date order
        entries = sorted(entries, key=lambda x: (
            0 if x.get("entry_no") == "OPEN" else 1,
            x["date"] or datetime.max.date()
        ))

        bal = Decimal("0")
        for e in entries:
            bal += (e["debit"] or Decimal("0")) - (e["credit"] or Decimal("0"))
            e["balance"] = bal

        # Now apply user sorting (except OPEN)
        reverse = True if direction == "desc" else False

        normal_entries = [e for e in entries if e.get("entry_no") != "OPEN"]
        open_entries = [e for e in entries if e.get("entry_no") == "OPEN"]

        if sort_by == "date":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x["date"] or datetime.max.date(),
                reverse=reverse
            )

        elif sort_by == "debit":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x.get("debit") or Decimal("0"),
                reverse=reverse
            )

        elif sort_by == "credit":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x.get("credit") or Decimal("0"),
                reverse=reverse
            )

        elif sort_by == "balance":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x.get("balance") or Decimal("0"),
                reverse=reverse
            )

        entries = open_entries + normal_entries

        total_debit = sum(e["debit"] for e in entries)
        total_credit = sum(e["credit"] for e in entries)
        balance = total_debit - total_credit

        return entries, total_debit, total_credit, balance 

class BrokerStatementView(TemplateView):
    """
    Single-URL Broker Statement view. POST name="action":
      - statement
      - print
      - export_excel
      - pdf
    """
    template_name = "brokerapp/account/broker_statement.html"
    printable_template = "brokerapp/account/broker_statement_printable.html"

    def get(self, request, *args, **kwargs):
        brokers = Broker.objects.filter(org=request.current_org).order_by("brokername")

        broker_id = request.GET.get("broker")
        sort_by = request.GET.get("sort", "date")
        direction = request.GET.get("dir", "asc")

        if not broker_id:
            return self.render_to_response({
                "brokers": brokers,
                "selected": None,
                "entries": [],
                "total_debit": Decimal("0"),
                "total_credit": Decimal("0"),
                "balance": Decimal("0"),
                "sort_by": sort_by,
                "direction": direction,
            })

        selected = get_object_or_404(Broker, pk=broker_id, org=request.current_org)

        entries, total_debit, total_credit, balance = self._build_entries(
            selected,
            sort_by=sort_by,
            direction=direction
        )

        return self.render_to_response({
            "brokers": brokers,
            "selected": selected,
            "entries": entries,
            "total_debit": total_debit,
            "total_credit": total_credit,
            "balance": balance,
            "sort_by": sort_by,
            "direction": direction,
        })

    def post(self, request, *args, **kwargs):
        print("DEBUG: BrokerStatementView POST called")
        action = request.POST.get("action")
        broker_id = request.POST.get("broker") or request.GET.get("broker")
        print(f"DEBUG: action={action}, broker_id={broker_id}")

        # Filter by current org
        brokers = Broker.objects.filter(org=request.current_org).order_by("brokername")

        if not broker_id:
            print("DEBUG: No broker_id provided")
            ctx = {
                "brokers": brokers,
                "selected": None,
                "entries": [],
                "total_debit": Decimal("0"),
                "total_credit": Decimal("0"),
                "balance": Decimal("0"),
            }
            return self.render_to_response(ctx)

        # Filter by current org
        selected = get_object_or_404(Broker, pk=broker_id, org=request.current_org)
        print(f"DEBUG: Selected broker: {selected}")
        entries, total_debit, total_credit, balance = self._build_entries(selected)

        sauda_items = []
        for e in entries:
            obj = e.get("obj")
            etype = e.get("type")
            if etype in ("sale", "purchase") and obj:
                sauda_items.append((etype, obj))

        ctx = {
            "brokers": brokers, # list for dropdown
            "selected": selected,
            "entries": entries,
            "sauda_items": sauda_items,
            "total_debit": total_debit,
            "total_credit": total_credit,
            "balance": balance,
            "today": date.today(),
        }

        # show statement in page
        if action in (None, "statement"):
            print(f"DEBUG: Rendering statement with {len(entries)} entries")
            return self.render_to_response(ctx)

        # printable HTML
        if action in ("print", "print_detailed"):
            ctx["print_details"] = (action == "print_detailed")
            return render(request, self.printable_template, ctx)

        # excel export
        if action == "export_excel":
            if Workbook is None:
                return HttpResponse(
                    "Required package 'openpyxl' not installed. Install with: pip install openpyxl",
                    content_type="text/plain",
                    status=500
                )
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Broker Statement"
                headers = ["Entry No", "Date", "Debit", "Credit", "Remark", "Balance"]
                ws.append(headers)
                for e in entries:
                    ws.append([
                        e.get("entry_no"),
                        e["date"].strftime("%Y-%m-%d") if e["date"] else "",
                        float(e.get("debit") or 0),
                        float(e.get("credit") or 0),
                        e.get("remark") or "",
                        float(e.get("balance") or 0),
                    ])
                ws.append([])
                ws.append(["", "Total", float(total_debit), float(total_credit), "", float(balance)])

                if get_column_letter:
                    for i, col in enumerate(ws.columns, start=1):
                        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                        ws.column_dimensions[get_column_letter(i)].width = max_len + 2

                out = io.BytesIO()
                wb.save(out)
                out.seek(0)
                resp = HttpResponse(
                    out.read(),
                    content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                safe_name = "".join(ch if ord(ch) < 128 else "?" for ch in selected.brokername)[:40]
                resp["Content-Disposition"] = f'attachment; filename="broker_statement_{safe_name}.xlsx"'
                return resp
            except Exception as exc:
                return HttpResponse(f"Excel export failed: {exc}", content_type="text/plain", status=500)

        # pdf export
        if action == "pdf":
            try:
                pdf = get_unicode_pdf()
                font_name = getattr(pdf, "default_font_name", "Helvetica")
                pdf.add_page()
                pdf.set_auto_page_break(auto=True, margin=15)

                # Page 1: Executive Ledger Summary
                org_name = getattr(request.current_org, "name", "") if hasattr(request, "current_org") else ""
                if org_name:
                    pdf.set_font(font_name, "B", 14)
                    pdf.cell(0, 7, str(org_name), ln=True, align="C")

                pdf.set_font(font_name, "B", 13)
                pdf.cell(0, 8, f"Broker Statement - {selected.brokername}", ln=True, align="C")
                pdf.set_font(font_name, "", 9)
                pdf.cell(0, 5, f"Generated on: {date.today().strftime('%d-%m-%Y')}", ln=True, align="C")
                pdf.ln(4)

                headers = ["Entry No", "Date", "Debit", "Credit", "Remark", "Balance"]
                widths = [22, 22, 28, 28, 60, 30]

                pdf.set_fill_color(230, 240, 255)
                pdf.set_font(font_name, "B", 9)
                for i, h in enumerate(headers):
                    pdf.cell(widths[i], 8, str(h), border=1, align="C", fill=True)
                pdf.ln(8)

                pdf.set_font(font_name, "", 8)
                for e in entries:
                    remark_txt = str(e.get("remark", ""))
                    while len(remark_txt) > 1 and pdf.get_string_width(remark_txt + "...") > (widths[4] - 2):
                        remark_txt = remark_txt[:-1]
                    if remark_txt and remark_txt != str(e.get("remark", "")):
                        remark_txt += "..."

                    vals = [
                        str(e.get("entry_no", "")),
                        e["date"].strftime("%Y-%m-%d") if e.get("date") else "",
                        f"{(e.get('debit') or Decimal('0')):.2f}",
                        f"{(e.get('credit') or Decimal('0')):.2f}",
                        remark_txt,
                        f"{(e.get('balance') or Decimal('0')):.2f}",
                    ]
                    for i, v in enumerate(vals):
                        pdf.cell(widths[i], 6, v, border=1, align="L" if i in (0, 1, 4) else "R")
                    pdf.ln(6)

                pdf.set_font(font_name, "B", 9)
                pdf.cell(widths[0] + widths[1], 8, "TOTAL", border=1, align="L")
                pdf.cell(widths[2], 8, f"{total_debit:.2f}", border=1, align="R")
                pdf.cell(widths[3], 8, f"{total_credit:.2f}", border=1, align="R")
                pdf.cell(widths[4], 8, "", border=1, align="R")
                pdf.cell(widths[5], 8, f"{balance:.2f}", border=1, align="R")

                # Page 2+: Detailed Sauda & Invoice Audit Trail (Backside sheets)
                sauda_items = []
                for e in entries:
                    obj = e.get("obj")
                    etype = e.get("type")
                    if etype in ("sale", "purchase") and obj:
                        sauda_items.append((etype, obj))

                if sauda_items:
                    pdf.add_page()
                    pdf.set_font(font_name, "B", 12)
                    pdf.cell(0, 8, "DETAILED SAUDA & INVOICE CALCULATION AUDIT TRAIL", ln=True, align="C")
                    pdf.set_font(font_name, "I", 9)
                    pdf.cell(0, 5, f"Complete Item & Deduction Breakdown for Broker {selected.brokername}", ln=True, align="C")
                    pdf.ln(5)

                    for etype, master in sauda_items:
                        if pdf.get_y() > 220:
                            pdf.add_page()

                        is_sale = (etype == "sale")
                        label_type = "SALE INVOICE" if is_sale else "PURCHASE INVOICE"
                        sno_val = getattr(master, "serial_no", "-") or "-"
                        inv_val = getattr(master, "invno", "-") or "-"

                        date_val = master.invdate.strftime("%d-%m-%Y") if master.invdate else "-"
                        firm_name = getattr(master.firm, "firmname", "-") if getattr(master, "firm", None) else "-"
                        party_name = getattr(master.party, "partyname", "-") if getattr(master, "party", None) else "-"
                        veh_val = getattr(master, "vehicleno", "-") or "-"
                        rst_val = getattr(master, "extra", "-") or "-"

                        # Sauda Card Header Banner
                        pdf.set_fill_color(240, 240, 240)
                        pdf.set_font(font_name, "B", 9)
                        pdf.cell(0, 6, f"[{label_type}] Inv No: {inv_val}  |  Date: {date_val}  |  Firm: {firm_name}", border=1, ln=True, fill=True)

                        pdf.set_font(font_name, "", 8)
                        meta_info = f"Party: {party_name}   |   Vehicle: {veh_val}   |   RST: {rst_val}"
                        pdf.cell(0, 5, meta_info, border="LR", ln=True)

                        # Item breakdown table
                        item_headers = ["Lot No", "Item", "Bora", "BN", "BO", "TBWt", "FrkWt", "Net Qty", "Rate", "Amount"]
                        item_widths  = [18, 36, 15, 14, 14, 16, 15, 18, 16, 18]

                        pdf.set_font(font_name, "B", 8)
                        for idx, h in enumerate(item_headers):
                            pdf.cell(item_widths[idx], 6, h, border=1, align="C")
                        pdf.ln(6)

                        pdf.set_font(font_name, "", 8)
                        details = master.details.all()
                        for d in details:
                            if pdf.get_y() > 260:
                                pdf.add_page()
                            d_row = [
                                str(getattr(d, "lotno", "-") or "-"),
                                str(d.item.item_name if getattr(d, "item", None) else ""),
                                f"{getattr(d, 'bora', 0):.0f}",
                                f"{getattr(d, 'bn', 0):.0f}",
                                f"{getattr(d, 'bo', 0):.0f}",
                                f"{getattr(d, 'tbwt', 0):.2f}",
                                f"{getattr(d, 'frkwt', 0):.2f}",
                                f"{getattr(d, 'qty', 0):.2f}",
                                f"{getattr(d, 'rate', 0):.2f}",
                                f"{getattr(d, 'amount', 0):.2f}",
                            ]
                            for idx, val in enumerate(d_row):
                                align = "L" if idx in (0, 1) else "R"
                                pdf.cell(item_widths[idx], 5, val, border=1, align=align)
                            pdf.ln(5)

                        # Deductions & Net Block
                        if pdf.get_y() > 240:
                            pdf.add_page()

                        ded_lines = [("Gross Commodity Amount", f"{master.totalamt:.2f}")]
                        if getattr(master, "bora_amt", 0):
                            ded_lines.append(("Bora Amount (+)", f"{master.bora_amt:.2f}"))
                        if getattr(master, "batavamt", 0):
                            ded_lines.append((f"Batav ({master.batavpercent:.2f}%) (-)", f"{master.batavamt:.2f}"))
                        if getattr(master, "dramt", 0):
                            sign_str = "(-)" if is_sale else "(+)"
                            ded_lines.append((f"Dalali ({master.dr:.2f}/Q) {sign_str}", f"{master.dramt:.2f}"))
                        if not is_sale and getattr(master, "dramt_party", 0):
                            ded_lines.append((f"Dalali Party ({master.dr_party:.2f}/Q) (-)", f"{master.dramt_party:.2f}"))
                        if getattr(master, "qi", 0):
                            ded_lines.append(("Per Lot Expenses (-)", f"{master.qi:.2f}"))
                        if getattr(master, "other", 0):
                            ded_lines.append((f"Other ({getattr(master, 'other_sign', '-')})", f"{master.other:.2f}"))
                        if getattr(master, "advance", 0):
                            ded_lines.append((f"Advance ({getattr(master, 'advance_sign', '-')})", f"{master.advance:.2f}"))
                        ded_lines.append(("Net Sauda Amount", f"{master.netamt:.2f}"))

                        ded_box_x = pdf.w - 15 - 90
                        for lbl, v in ded_lines:
                            pdf.set_x(ded_box_x)
                            is_net = (lbl == "Net Sauda Amount")
                            pdf.set_font(font_name, "B" if is_net else "", 8)
                            pdf.cell(55, 5, lbl, border=0, align="R")
                            pdf.cell(35, 5, v, border=0, align="R")
                            pdf.ln(5)

                        pdf.ln(4)

                buf = io.BytesIO()
                pdf.output(buf)
                buf.seek(0)
                resp = HttpResponse(buf.read(), content_type="application/pdf")
                from django.utils.text import slugify
                safe_name = slugify(selected.brokername) or f"broker_{selected.pk}"
                resp["Content-Disposition"] = f'inline; filename="broker_statement_{safe_name}.pdf"'
                return resp
            except Exception as exc:
                return HttpResponse(f"PDF generation failed: {exc}", content_type="text/plain", status=500)

        # fallback
        return self.render_to_response(ctx)

    def _build_entries(self, selected, sort_by="date", direction="asc"):
   
        entries = []

        # helper to decide order_by field name for a model
        def _order_field(model_cls, preferred):
            fields = {f.name for f in model_cls._meta.get_fields()}
            return preferred if preferred in fields else 'id'            # return preferred if model has it, otherwise fallback to 'id'
            #return preferred if hasattr(model_cls, preferred) else 'id'

        # 0) Opening Balance
        opening_dr = Decimal(str(getattr(selected, "openingdebit", 0) or 0))
        opening_cr = Decimal(str(getattr(selected, "openingcredit", 0) or 0))

        if opening_dr or opening_cr:
            entries.append({
                "entry_no": "OPEN",
                "date": None,  # opening balance has no date
                "debit": opening_dr,
                "credit": opening_cr,
                "remark": "Opening Balance",
                "type": "open",
            })

        # 1) JamaEntry -> credit
        jama_order = _order_field(JamaEntry, 'created_at')
        jama_qs = JamaEntry.objects.filter(broker=selected).order_by(jama_order)
        for j in jama_qs:
            date_val = j.daily_page.date if getattr(j, 'daily_page', None) else None
            amt = Decimal(str(j.amount or 0))
            entries.append({
                "entry_no": f"J-{j.entry_no}",
                "date": date_val,
                "debit": Decimal("0"),
                "credit": amt,
                "remark": (j.remark or "") + " (Jama)",
                "type": "jama",
                "raw_entry_no": j.entry_no,
            })

        # 2) NaameEntry -> debit
        naame_order = _order_field(NaameEntry, 'created_at')
        naame_qs = NaameEntry.objects.filter(broker=selected).order_by(naame_order)
        for n in naame_qs:
            date_val = n.daily_page.date if getattr(n, 'daily_page', None) else None
            amt = Decimal(str(n.amount or 0))
            entries.append({
                "entry_no": f"N-{n.entry_no}",
                "date": date_val,
                "debit": amt,
                "credit": Decimal("0"),
                "remark": (n.remark or "") + " (Naame)",
                "type": "naame",
                "raw_entry_no": n.entry_no,
            })

        # 3) SaleMaster -> Dalali (dramt) debited on broker account
        sale_order = _order_field(SaleMaster, 'invdate')
        sale_qs = SaleMaster.objects.filter(broker=selected).prefetch_related('details__item').select_related('party', 'firm').order_by(sale_order)
        for s in sale_qs:
            date_val = getattr(s, "invdate", None)
            amt = Decimal(str(getattr(s, "dramt", 0) or 0))
            entries.append({
                "entry_no": f"S-{getattr(s, 'invno', '')}",
                "date": date_val,
                "debit": amt,
                "credit": Decimal("0"),
                "remark": (getattr(s, "remark", "") or "") + " (Sale Dalali)",
                "type": "sale",
                "raw_entry_no": getattr(s, 'invno', ''),
                "obj": s,
            })

        # 4) PurchaseMaster -> Dalali (dramt) credited on broker account
        purchase_order = _order_field(PurchaseMaster, 'invdate')
        purchase_qs = PurchaseMaster.objects.filter(broker=selected).prefetch_related('details__item').select_related('party', 'firm').order_by(purchase_order)
        for p in purchase_qs:
            date_val = getattr(p, "invdate", None)
            amt = Decimal(str(getattr(p, "dramt", 0) or 0))
            entries.append({
                "entry_no": f"P-{getattr(p, 'invno', '')}",
                "date": date_val,
                "debit": Decimal("0"),
                "credit": amt,
                "remark": (getattr(p, "remark", "") or "") + " (Purchase Dalali)",
                "type": "purchase",
                "raw_entry_no": getattr(p, 'invno', ''),
                "obj": p,
            })

        # 5) MultiDeliverySauda -> Dalali (dramt)
        md_order = _order_field(MultiDeliverySauda, 'sauda_date')
        md_qs = MultiDeliverySauda.objects.filter(broker=selected).prefetch_related('deliveries').select_related('party', 'firm', 'item').order_by(md_order)
        for md in md_qs:
            date_val = getattr(md, "sauda_date", None)
            amt = Decimal(str(getattr(md, "dramt", 0) or 0))
            is_sale = (md.sauda_type == "SALE")
            entries.append({
                "entry_no": f"MDS-{md.sauda_no}",
                "date": date_val,
                "debit": amt if is_sale else Decimal("0"),
                "credit": Decimal("0") if is_sale else amt,
                "remark": (getattr(md, "remark", "") or "") + f" (Multi-Delivery {md.get_sauda_type_display()} Dalali)",
                "type": "multi_delivery",
                "raw_entry_no": md.id,
                "obj": md,
            })

        # sort entries: "OPEN" first, then by date (None treated as last if mostly non-OPEN? actually we put OPEN first explicitly)
        from datetime import datetime

    # First sort by date for correct running balance calculation
        entries = sorted(entries, key=lambda x: (
            0 if x.get("entry_no") == "OPEN" else 1,
            x["date"] or datetime.max.date()
        ))

        # Calculate running balance
        bal = Decimal("0")
        for e in entries:
            bal += (e["credit"] - e["debit"])
            e["balance"] = bal

        # Now apply user sorting (OPEN always first)
        reverse = True if direction == "desc" else False

        open_entries = [e for e in entries if e.get("entry_no") == "OPEN"]
        normal_entries = [e for e in entries if e.get("entry_no") != "OPEN"]

        if sort_by == "date":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x["date"] or datetime.max.date(),
                reverse=reverse
            )

        elif sort_by == "debit":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x.get("debit") or Decimal("0"),
                reverse=reverse
            )

        elif sort_by == "credit":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x.get("credit") or Decimal("0"),
                reverse=reverse
            )

        elif sort_by == "balance":
            normal_entries = sorted(
                normal_entries,
                key=lambda x: x.get("balance") or Decimal("0"),
                reverse=reverse
            )

        entries = open_entries + normal_entries

        total_debit = sum(e["debit"] for e in entries)
        total_credit = sum(e["credit"] for e in entries)
        balance = total_credit - total_debit

        return entries, total_debit, total_credit, balance

# --- AllBrokerBalanceView ---
class AllBrokerBalanceView(TemplateView):
    """
    Broker version of All Party Balance.
    Supports POST actions via buttons with name="action":
      - balance       : show table in page
      - print         : render printable HTML (user can browser-print)
      - export_excel  : return .xlsx (requires openpyxl)
      - pdf           : return PDF generated with fpdf2 (if installed)
    """
    template_name = "brokerapp/account/all_broker_balance.html"
    printable_template = "brokerapp/account/all_broker_balance_printable.html"

    # ---------- helpers ----------
    def _org_filter(self, qs):
        org_id = self.request.session.get("org_id")
        if not org_id:
            return qs
        field_names = [f.attname for f in qs.model._meta.fields]
        if "org_id" in field_names:
            return qs.filter(org_id=org_id)
        return qs

    def _sum(self, qs, field):
        """Safe sum returning Decimal(0) when None."""
        return qs.aggregate(t=Sum(field))["t"] or Decimal("0")

    # ---------- GET ----------
    def get(self, request, *args, **kwargs):
        today = date.today()

        sort_by = request.GET.get("sort", "broker")
        order = request.GET.get("order", "asc")

        ctx = self._build_context(
            start=today,
            end=today,
            broker=None,
            sort_by=sort_by,
            order=order
        )

        ctx["sort_by"] = sort_by
        ctx["order"] = order

        # show table if sorting
        ctx["show_table"] = True if request.GET.get("sort") else False

        return self.render_to_response(ctx)

    # ---------- POST ----------
    def post(self, request, *args, **kwargs):
        action = request.POST.get("action")
        today = date.today()

        # Build rows/totals (same data used by all actions)
        sort_by = request.GET.get("sort", "broker")
        order = request.GET.get("order", "asc")

        ctx = self._build_context(
            start=today,
            end=today,
            broker=None,
            sort_by=sort_by,
            order=order
        )

        ctx["sort_by"] = sort_by
        ctx["order"] = order

        # Balance -> show table in same template
        if action == "balance" or not action:
            ctx["show_table"] = True
            return self.render_to_response(ctx)

        # Print -> render printable HTML (no buttons)
        if action == "print":
            ctx["show_table"] = True
            return render(request, self.printable_template, ctx)

        # Export Excel -> create .xlsx (requires openpyxl)
        if action == "export_excel":
            try:
                from openpyxl import Workbook
                from openpyxl.utils import get_column_letter
            except Exception:
                return HttpResponse(
                    "Required package 'openpyxl' not installed. Install with: pip install openpyxl",
                    content_type="text/plain",
                    status=500
                )

            wb = Workbook()
            ws = wb.active
            ws.title = "All Broker Balance"

            headers = ["Broker", "Op Dr", "Op Cr", "Opening", "Sale", "Purchase", "Naame", "Jama", "Balance"]
            ws.append(headers)

            for r in ctx["rows"]:
                bname = getattr(r["broker"], "brokername", str(r["broker"]))
                ws.append([
                    bname,
                    float(r["op_dr"]), float(r["op_cr"]),
                    float(r["opening"]), float(r["sale"]),
                    float(r["purchase"]), float(r["naame"]),
                    float(r["jama"]), float(r["balance"])
                ])

            # auto column width (simple)
            for i, col in enumerate(ws.columns, start=1):
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[get_column_letter(i)].width = max_len + 2

            out = io.BytesIO()
            wb.save(out)
            out.seek(0)
            resp = HttpResponse(
                out.read(),
                content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            resp["Content-Disposition"] = f'attachment; filename="all_broker_balance_{today}.xlsx"'
            return resp

        # PDF -> generate using fpdf2
        if action == "pdf":
            if FPDF is None:
                return HttpResponse(
                    "Required package 'fpdf2' not installed. Install with: pip install fpdf2",
                    content_type="text/plain",
                    status=500
                )

            pdf = FPDF()
            pdf.add_page()
            pdf.set_auto_page_break(auto=True, margin=10)

            # Header
            pdf.set_font("Helvetica", "B", 14)
            pdf.cell(0, 10, "All Broker Balance", ln=True, align="C")
            pdf.set_font("Helvetica", "", 10)
            pdf.cell(0, 6, f"Generated on: {today.strftime('%d-%m-%Y')}", ln=True, align="C")
            pdf.ln(4)

            # Table headers
            headers = ["Broker", "Op Dr", "Op Cr", "Opening", "Sale", "Purchase", "Naame", "Jama", "Balance"]
            col_widths = [45, 16, 16, 22, 16, 20, 16, 16, 20]

            pdf.set_font("Helvetica", "B", 9)
            for i, h in enumerate(headers):
                pdf.cell(col_widths[i], 8, h, border=1, align="C")
            pdf.ln(8)

            # Rows
            pdf.set_font("Helvetica", "", 9)
            for r in ctx["rows"]:
                vals = [
                    getattr(r["broker"], "brokername", str(r["broker"])),
                    f"{r['op_dr']:.2f}", f"{r['op_cr']:.2f}",
                    f"{r['opening']:.2f}", f"{r['sale']:.2f}",
                    f"{r['purchase']:.2f}", f"{r['naame']:.2f}",
                    f"{r['jama']:.2f}", f"{r['balance']:.2f}"
                ]
                for i, v in enumerate(vals):
                    align = "L" if i == 0 else "R"
                    pdf.cell(col_widths[i], 7, v, border=1, align=align)
                pdf.ln(7)

            # Totals row
            pdf.set_font("Helvetica", "B", 9)
            pdf.cell(col_widths[0], 8, "TOTAL", border=1, align="L")
            totals = ctx["totals"]
            # print totals aligned with numeric columns (skip Opening total)
            pdf.cell(col_widths[1], 8, f"{totals['opdr']:.2f}", border=1, align="R")
            pdf.cell(col_widths[2], 8, f"{totals['opcr']:.2f}", border=1, align="R")
            pdf.cell(col_widths[3], 8, "", border=1, align="R")
            pdf.cell(col_widths[4], 8, f"{totals['sale']:.2f}", border=1, align="R")
            pdf.cell(col_widths[5], 8, f"{totals['purchase']:.2f}", border=1, align="R")
            pdf.cell(col_widths[6], 8, f"{totals['naame']:.2f}", border=1, align="R")
            pdf.cell(col_widths[7], 8, f"{totals['jama']:.2f}", border=1, align="R")
            pdf.cell(col_widths[8], 8, f"{totals['balance']:.2f}", border=1, align="R")
            pdf.ln(10)

            buf = io.BytesIO()
            pdf.output(buf)
            buf.seek(0)
            resp = HttpResponse(buf.read(), content_type="application/pdf")
            resp["Content-Disposition"] = f'inline; filename="all_broker_balance_{today}.pdf"'
            return resp

        # Unknown action -> render without table
        ctx["show_table"] = False
        return self.render_to_response(ctx)

    # ---------- core calculation ----------
    def _build_context(self, start, end, broker, sort_by="broker", order="asc"):
        # brokers
        from .models import Broker, HeadParty, SaleMaster, PurchaseMaster, NaameEntry, JamaEntry, DailyPage

        brokers = Broker.objects.all().order_by("brokername")
        if broker:
            brokers = brokers.filter(brokername=broker.brokername)

        rows = []
        totals = {
            "opdr": Decimal("0"), "opcr": Decimal("0"),
            "sale": Decimal("0"), "purchase": Decimal("0"),
            "naame": Decimal("0"), "jama": Decimal("0"),
            "balance": Decimal("0")
        }

        dp_before = DailyPage.objects.filter(date__lt=start)
        dp_range = DailyPage.objects.filter(date__range=(start, end))

        org_id = self.request.session.get("org_id")
        if org_id:
            dp_before = dp_before.filter(org_id=org_id)
            dp_range = dp_range.filter(org_id=org_id)
            brokers = brokers.filter(org_id=org_id)

        for b in brokers:
            op_dr = Decimal(getattr(b, "openingdebit", 0) or 0)
            op_cr = Decimal(getattr(b, "openingcredit", 0) or 0)

            sale_before = self._sum(self._org_filter(SaleMaster.objects.filter(broker=b, invdate__lt=start)), "dramt")
            purch_before = self._sum(self._org_filter(PurchaseMaster.objects.filter(broker=b, invdate__lt=start)), "dramt")
            naame_before = self._sum(NaameEntry.objects.filter(daily_page__in=dp_before, broker=b), "amount")
            jama_before = self._sum(JamaEntry.objects.filter(daily_page__in=dp_before, broker=b), "amount")

            opening = (op_dr - op_cr) + (sale_before - purch_before + naame_before - jama_before)

            sale = self._sum(self._org_filter(SaleMaster.objects.filter(broker=b, invdate__range=(start, end))), "dramt")
            purchase = self._sum(self._org_filter(PurchaseMaster.objects.filter(broker=b, invdate__range=(start, end))), "dramt")
            naame = self._sum(NaameEntry.objects.filter(daily_page__in=dp_range, broker=b), "amount")
            jama = self._sum(JamaEntry.objects.filter(daily_page__in=dp_range, broker=b), "amount")

            balance = opening + sale - purchase + naame - jama

            rows.append({
                "broker": b, "op_dr": op_dr, "op_cr": op_cr, "opening": opening,
                "sale": sale, "purchase": purchase, "naame": naame,
                "jama": jama, "balance": balance
            })

            totals["opdr"] += op_dr
            totals["opcr"] += op_cr
            totals["sale"] += sale
            totals["purchase"] += purchase
            totals["naame"] += naame
            totals["jama"] += jama
            totals["balance"] += balance
# ---------- Sorting ----------
        reverse = True if order == "desc" else False

        if sort_by == "broker":
            rows.sort(key=lambda x: x["broker"].brokername.lower(), reverse=reverse)
        elif sort_by in ["opening", "sale", "purchase", "naame", "jama", "balance"]:
            rows.sort(key=lambda x: x[sort_by], reverse=reverse)
        return {"rows": rows, "totals": totals, "start": start, "end": end}


def get_firm_summary_data(request):
    """
    Helper function to aggregate firm business summary data scoped to current organization and date/firm filters.
    """
    from_date = request.GET.get("from_date", "").strip()
    to_date = request.GET.get("to_date", "").strip()
    firm_filter = request.GET.get("firm", "").strip()

    # Base querysets scoped to current_org
    sales_qs = SaleMaster.objects.filter(org=request.current_org)
    purchases_qs = PurchaseMaster.objects.filter(org=request.current_org)
    jama_qs = JamaEntry.objects.filter(daily_page__org=request.current_org)
    naame_qs = NaameEntry.objects.filter(daily_page__org=request.current_org)

    # Date filtering
    if from_date:
        sales_qs = sales_qs.filter(invdate__gte=from_date)
        purchases_qs = purchases_qs.filter(invdate__gte=from_date)
        jama_qs = jama_qs.filter(daily_page__date__gte=from_date)
        naame_qs = naame_qs.filter(daily_page__date__gte=from_date)
    if to_date:
        sales_qs = sales_qs.filter(invdate__lte=to_date)
        purchases_qs = purchases_qs.filter(invdate__lte=to_date)
        jama_qs = jama_qs.filter(daily_page__date__lte=to_date)
        naame_qs = naame_qs.filter(daily_page__date__lte=to_date)

    all_firms = list(Firm.objects.all().order_by("firmname"))

    if firm_filter and firm_filter != "all":
        target_firms = [f for f in all_firms if str(f.pk) == firm_filter]
        if not target_firms:
            target_firms = [Firm(firmname=firm_filter)]
    else:
        target_firms = all_firms

    firm_rows = []
    grand_totals = {
        "sale_count": 0,
        "sale_qty": Decimal("0.00"),
        "sale_total_amt": Decimal("0.00"),
        "sale_net_amt": Decimal("0.00"),
        "sale_batav": Decimal("0.00"),
        "sale_bora": Decimal("0.00"),
        "sale_dalali": Decimal("0.00"),
        "sale_qi": Decimal("0.00"),
        "sale_other": Decimal("0.00"),
        "purchase_count": 0,
        "purchase_qty": Decimal("0.00"),
        "purchase_total_amt": Decimal("0.00"),
        "purchase_net_amt": Decimal("0.00"),
        "purchase_batav": Decimal("0.00"),
        "purchase_bora": Decimal("0.00"),
        "purchase_dalali": Decimal("0.00"),
        "purchase_qi": Decimal("0.00"),
        "purchase_other": Decimal("0.00"),
        "total_expenses": Decimal("0.00"),
        "total_batav": Decimal("0.00"),
        "total_bora": Decimal("0.00"),
        "total_dalali": Decimal("0.00"),
        "total_qi": Decimal("0.00"),
        "total_other": Decimal("0.00"),
        "jama_total": Decimal("0.00"),
        "naame_total": Decimal("0.00"),
        "voucher_net": Decimal("0.00"),
        "net_business_turnover": Decimal("0.00"),
    }

    for f in target_firms:
        fname = f.firmname
        f_sales = sales_qs.filter(firm=f)
        f_purchases = purchases_qs.filter(firm=f)

        s_agg = f_sales.aggregate(
            cnt=Count("invno"),
            tot_amt=Sum("totalamt"),
            net_amt=Sum("netamt"),
            batav=Sum("batavamt"),
            bora=Sum("bora_amt"),
            dalali=Sum("dramt"),
            qi=Sum("qi"),
            other=Sum("other"),
        )
        s_qty = SaleDetails.objects.filter(salemaster__in=f_sales).aggregate(tot_qty=Sum("qty"))["tot_qty"] or Decimal("0.00")

        p_agg = f_purchases.aggregate(
            cnt=Count("invno"),
            tot_amt=Sum("totalamt"),
            net_amt=Sum("netamt"),
            batav=Sum("batavamt"),
            bora=Sum("bora_amt"),
            dalali=Sum("dramt"),
            dalali_party=Sum("dramt_party"),
            qi=Sum("qi"),
            other=Sum("other"),
        )
        p_qty = PurchaseDetails.objects.filter(purchasemaster__in=f_purchases).aggregate(tot_qty=Sum("qty"))["tot_qty"] or Decimal("0.00")

        # Jama / Naame entries (check both foreign key and textual fallback)
        f_jama = jama_qs.filter(Q(firm=f) | Q(firm_name=fname))
        f_naame = naame_qs.filter(Q(firm=f) | Q(firm_name=fname))

        jama_sum = f_jama.aggregate(tot=Sum("amount"))["tot"] or Decimal("0.00")
        naame_sum = f_naame.aggregate(tot=Sum("amount"))["tot"] or Decimal("0.00")
        voucher_net = jama_sum - naame_sum

        s_cnt = s_agg["cnt"] or 0
        s_tot = s_agg["tot_amt"] or Decimal("0.00")
        s_net = s_agg["net_amt"] or Decimal("0.00")
        s_batav = s_agg["batav"] or Decimal("0.00")
        s_bora = s_agg["bora"] or Decimal("0.00")
        s_dalali = s_agg["dalali"] or Decimal("0.00")
        s_qi = s_agg["qi"] or Decimal("0.00")
        s_other = s_agg["other"] or Decimal("0.00")

        p_cnt = p_agg["cnt"] or 0
        p_tot = p_agg["tot_amt"] or Decimal("0.00")
        p_net = p_agg["net_amt"] or Decimal("0.00")
        p_batav = p_agg["batav"] or Decimal("0.00")
        p_bora = p_agg["bora"] or Decimal("0.00")
        p_dalali = (p_agg["dalali"] or Decimal("0.00")) + (p_agg["dalali_party"] or Decimal("0.00"))
        p_qi = p_agg["qi"] or Decimal("0.00")
        p_other = p_agg["other"] or Decimal("0.00")

        f_batav = s_batav + p_batav
        f_bora = s_bora + p_bora
        f_dalali = s_dalali + p_dalali
        f_qi = s_qi + p_qi
        f_other = s_other + p_other
        f_expenses = f_batav + f_bora + f_dalali + f_qi + f_other

        # Net Business Balance / Financial standing for the firm
        # Sale Net - Purchase Net
        net_standing = s_net - p_net

        firm_row = {
            "firm": f,
            "firmname": fname,
            "sale_count": s_cnt,
            "sale_qty": s_qty,
            "sale_total_amt": s_tot,
            "sale_net_amt": s_net,
            "sale_batav": s_batav,
            "sale_bora": s_bora,
            "sale_dalali": s_dalali,
            "sale_qi": s_qi,
            "sale_other": s_other,
            "purchase_count": p_cnt,
            "purchase_qty": p_qty,
            "purchase_total_amt": p_tot,
            "purchase_net_amt": p_net,
            "purchase_batav": p_batav,
            "purchase_bora": p_bora,
            "purchase_dalali": p_dalali,
            "purchase_qi": p_qi,
            "purchase_other": p_other,
            "exp_batav": f_batav,
            "exp_bora": f_bora,
            "exp_dalali": f_dalali,
            "exp_qi": f_qi,
            "exp_other": f_other,
            "total_expenses": f_expenses,
            "jama_amount": jama_sum,
            "naame_amount": naame_sum,
            "voucher_net": voucher_net,
            "net_standing": net_standing,
        }
        firm_rows.append(firm_row)

        grand_totals["sale_count"] += s_cnt
        grand_totals["sale_qty"] += s_qty
        grand_totals["sale_total_amt"] += s_tot
        grand_totals["sale_net_amt"] += s_net
        grand_totals["sale_batav"] += s_batav
        grand_totals["sale_bora"] += s_bora
        grand_totals["sale_dalali"] += s_dalali
        grand_totals["sale_qi"] += s_qi
        grand_totals["sale_other"] += s_other

        grand_totals["purchase_count"] += p_cnt
        grand_totals["purchase_qty"] += p_qty
        grand_totals["purchase_total_amt"] += p_tot
        grand_totals["purchase_net_amt"] += p_net
        grand_totals["purchase_batav"] += p_batav
        grand_totals["purchase_bora"] += p_bora
        grand_totals["purchase_dalali"] += p_dalali
        grand_totals["purchase_qi"] += p_qi
        grand_totals["purchase_other"] += p_other

        grand_totals["total_batav"] += f_batav
        grand_totals["total_bora"] += f_bora
        grand_totals["total_dalali"] += f_dalali
        grand_totals["total_qi"] += f_qi
        grand_totals["total_other"] += f_other
        grand_totals["total_expenses"] += f_expenses

        grand_totals["jama_total"] += jama_sum
        grand_totals["naame_total"] += naame_sum
        grand_totals["voucher_net"] += voucher_net
        grand_totals["net_business_turnover"] += net_standing

    return {
        "from_date": from_date,
        "to_date": to_date,
        "selected_firm": firm_filter,
        "all_firms": all_firms,
        "firm_rows": firm_rows,
        "grand_totals": grand_totals,
    }


@login_required
def firm_business_summary(request):
    """
    Firm-wise centralized business summary dashboard & report.
    """
    data = get_firm_summary_data(request)
    return render(request, "brokerapp/firm_business_summary.html", data)


@login_required
def firm_business_summary_pdf(request):
    """
    Export professional PDF statement for firm business summary.
    """
    data = get_firm_summary_data(request)
    firm_rows = data["firm_rows"]
    gt = data["grand_totals"]
    from_date = data["from_date"]
    to_date = data["to_date"]

    pdf = get_unicode_pdf(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=10)
    pdf.add_page()

    font_name = getattr(pdf, "default_font_name", "Helvetica")

    # Header Title
    pdf.set_font(font_name, "B", 15)
    pdf.set_text_color(24, 43, 73)
    pdf.cell(0, 8, "Firm Business Summary Report", ln=1, align="C")

    # Sub-header meta
    pdf.set_font(font_name, "", 9)
    pdf.set_text_color(80, 80, 80)
    org_name = getattr(request.current_org, "orgname", str(request.current_org or ""))
    date_range_str = f"Date Range: {from_date or 'Beginning'} to {to_date or 'Present'}"
    meta_str = f"Organization: {org_name}  |  {date_range_str}  |  Generated: {timezone.now().strftime('%d-%m-%Y %I:%M %p')}"
    pdf.cell(0, 5, meta_str, ln=1, align="C")
    pdf.ln(3)

    # Executive KPI Cards (6 mini cards in landscape)
    kpis = [
        ("Total Sales (Net)", f"{gt['sale_net_amt']:,.2f}", (40, 167, 69)),
        ("Total Purchases (Net)", f"{gt['purchase_net_amt']:,.2f}", (220, 53, 69)),
        ("Total Expenses", f"{gt['total_expenses']:,.2f}", (255, 140, 0)),
        ("Net Standing", f"{gt['net_business_turnover']:,.2f}", (13, 110, 253)),
        ("Total Jama", f"{gt['jama_total']:,.2f}", (25, 135, 84)),
        ("Total Naame", f"{gt['naame_total']:,.2f}", (108, 117, 125)),
    ]
    card_w = 44.5
    card_h = 13
    start_x = 10
    start_y = pdf.get_y()

    for i, (title, val, (cr, cg, cb)) in enumerate(kpis):
        x = start_x + (i * 46)
        pdf.set_xy(x, start_y)
        pdf.set_fill_color(248, 249, 250)
        pdf.set_draw_color(210, 215, 225)
        pdf.rect(x, start_y, card_w, card_h, "DF")
        
        # Color bar top
        pdf.set_fill_color(cr, cg, cb)
        pdf.rect(x, start_y, card_w, 1.5, "F")

        pdf.set_xy(x, start_y + 2)
        pdf.set_font(font_name, "B", 7.5)
        pdf.set_text_color(100, 100, 100)
        pdf.cell(card_w, 4, title, align="C")

        pdf.set_xy(x, start_y + 6.5)
        pdf.set_font(font_name, "B", 9)
        pdf.set_text_color(cr, cg, cb)
        pdf.cell(card_w, 5, f"INR {val}", align="C")

    pdf.set_y(start_y + card_h + 4)

    # Comparison Table Headers
    # Total printable width = 277mm (297 - 20)
    cols = [
        ("Firm Name", 50, "L"),
        ("Sale Net", 32, "R"),
        ("Purchase Net", 32, "R"),
        ("Total Expenses", 33, "R"),
        ("Total Jama", 32, "R"),
        ("Total Naame", 32, "R"),
        ("Voucher Net", 32, "R"),
        ("Net Standing", 34, "R"),
    ]

    pdf.set_fill_color(30, 41, 59)
    pdf.set_text_color(255, 255, 255)
    pdf.set_draw_color(200, 200, 200)
    pdf.set_font(font_name, "B", 8.5)

    for col_name, w, align in cols:
        pdf.cell(w, 7, col_name, border=1, align=align, fill=True)
    pdf.ln(7)

    # Rows
    pdf.set_text_color(20, 20, 20)
    pdf.set_font(font_name, "", 8)
    row_alt = False

    for r in firm_rows:
        if row_alt:
            pdf.set_fill_color(245, 248, 252)
        else:
            pdf.set_fill_color(255, 255, 255)
        row_alt = not row_alt

        fname_display = r["firmname"]
        if len(fname_display) > 28:
            fname_display = fname_display[:26] + ".."

        pdf.cell(50, 6.5, f"  {fname_display}", border=1, align="L", fill=True)
        pdf.cell(32, 6.5, f"{r['sale_net_amt']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(32, 6.5, f"{r['purchase_net_amt']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(33, 6.5, f"{r['total_expenses']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(32, 6.5, f"{r['jama_amount']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(32, 6.5, f"{r['naame_amount']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(32, 6.5, f"{r['voucher_net']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(34, 6.5, f"{r['net_standing']:,.2f}", border=1, align="R", fill=True)
        pdf.ln(6.5)

    # Grand Totals Row
    pdf.set_fill_color(230, 235, 245)
    pdf.set_text_color(10, 10, 10)
    pdf.set_font(font_name, "B", 8.5)
    pdf.cell(50, 7.5, "  Total Across Firms", border=1, align="L", fill=True)
    pdf.cell(32, 7.5, f"{gt['sale_net_amt']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(32, 7.5, f"{gt['purchase_net_amt']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(33, 7.5, f"{gt['total_expenses']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(32, 7.5, f"{gt['jama_total']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(32, 7.5, f"{gt['naame_total']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(32, 7.5, f"{gt['voucher_net']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(34, 7.5, f"{gt['net_business_turnover']:,.2f}", border=1, align="R", fill=True)
    pdf.ln(9)

    # Sub-breakdown of Expenses Table
    pdf.set_font(font_name, "B", 9.5)
    pdf.set_text_color(24, 43, 73)
    pdf.cell(0, 6, "Expense Breakdown Details (Batav, Bora, Dalali, Per Lot QI, Other)", ln=1, align="L")

    exp_cols = [
        ("Firm Name", 50, "L"),
        ("Batav Amt", 37, "R"),
        ("Bora Amt", 37, "R"),
        ("Dalali (DR)", 37, "R"),
        ("Per Lot / QI", 37, "R"),
        ("Other Charges", 37, "R"),
        ("Total Expenses", 42, "R"),
    ]
    pdf.set_fill_color(71, 85, 105)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font(font_name, "B", 8)
    for col_name, w, align in exp_cols:
        pdf.cell(w, 6.5, col_name, border=1, align=align, fill=True)
    pdf.ln(6.5)

    pdf.set_text_color(20, 20, 20)
    pdf.set_font(font_name, "", 7.5)
    row_alt = False
    for r in firm_rows:
        if row_alt:
            pdf.set_fill_color(248, 250, 252)
        else:
            pdf.set_fill_color(255, 255, 255)
        row_alt = not row_alt

        fname_display = r["firmname"]
        if len(fname_display) > 28:
            fname_display = fname_display[:26] + ".."

        pdf.cell(50, 6, f"  {fname_display}", border=1, align="L", fill=True)
        pdf.cell(37, 6, f"{r['exp_batav']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(37, 6, f"{r['exp_bora']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(37, 6, f"{r['exp_dalali']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(37, 6, f"{r['exp_qi']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(37, 6, f"{r['exp_other']:,.2f}", border=1, align="R", fill=True)
        pdf.cell(42, 6, f"{r['total_expenses']:,.2f}", border=1, align="R", fill=True)
        pdf.ln(6)

    # Exp grand totals
    pdf.set_fill_color(230, 235, 245)
    pdf.set_text_color(10, 10, 10)
    pdf.set_font(font_name, "B", 8)
    pdf.cell(50, 6.5, "  Total Expenses", border=1, align="L", fill=True)
    pdf.cell(37, 6.5, f"{gt['total_batav']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(37, 6.5, f"{gt['total_bora']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(37, 6.5, f"{gt['total_dalali']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(37, 6.5, f"{gt['total_qi']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(37, 6.5, f"{gt['total_other']:,.2f}", border=1, align="R", fill=True)
    pdf.cell(42, 6.5, f"{gt['total_expenses']:,.2f}", border=1, align="R", fill=True)
    pdf.ln(6.5)

    try:
        pdf_bytes = pdf.output(dest="S")
        if isinstance(pdf_bytes, str):
            pdf_bytes = pdf_bytes.encode("latin-1")
        resp = HttpResponse(pdf_bytes, content_type="application/pdf")
        resp["Content-Disposition"] = 'inline; filename="firm_business_summary.pdf"'
        return resp
    except Exception:
        buf = io.BytesIO()
        pdf.output(buf)
        buf.seek(0)
        resp = HttpResponse(buf.read(), content_type="application/pdf")
        resp["Content-Disposition"] = 'inline; filename="firm_business_summary.pdf"'
        return resp


@login_required
def firm_business_summary_excel(request):
    """
    Export firm business summary to Excel (.xlsx) using openpyxl.
    """
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return HttpResponse("openpyxl library not installed.", status=500)

    data = get_firm_summary_data(request)
    firm_rows = data["firm_rows"]
    gt = data["grand_totals"]
    from_date = data["from_date"]
    to_date = data["to_date"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Firm Summary"

    # Styling helpers
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    subhead_fill = PatternFill(start_color="475569", end_color="475569", fill_type="solid")
    subhead_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    total_font = Font(name="Calibri", size=10, bold=True)
    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    # Title & Subtitle
    ws.merge_cells("A1:I1")
    title_cell = ws["A1"]
    title_cell.value = "FIRM BUSINESS SUMMARY REPORT"
    title_cell.font = Font(name="Calibri", size=16, bold=True, color="1E3A8A")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:I2")
    org_name = getattr(request.current_org, "orgname", str(request.current_org or ""))
    date_str = f"Date Range: {from_date or 'Beginning'} to {to_date or 'Present'}"
    sub_cell = ws["A2"]
    sub_cell.value = f"Organization: {org_name} | {date_str} | Generated: {timezone.now().strftime('%d-%m-%Y %H:%M')}"
    sub_cell.font = Font(name="Calibri", size=10, italic=True, color="555555")
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.append([])  # blank row 3

    # Main Firm Summary Comparison Table
    headers = [
        "Firm Name", "Sale Invoices", "Sale Qty", "Sale Net (INR)",
        "Purchase Invoices", "Purchase Qty", "Purchase Net (INR)",
        "Total Expenses (INR)", "Jama (INR)", "Naame (INR)",
        "Net Voucher (INR)", "Net Standing (INR)"
    ]
    ws.append(headers)
    header_row_num = ws.max_row
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=header_row_num, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left", vertical="center")

    for r in firm_rows:
        ws.append([
            r["firmname"],
            r["sale_count"],
            float(r["sale_qty"]),
            float(r["sale_net_amt"]),
            r["purchase_count"],
            float(r["purchase_qty"]),
            float(r["purchase_net_amt"]),
            float(r["total_expenses"]),
            float(r["jama_amount"]),
            float(r["naame_amount"]),
            float(r["voucher_net"]),
            float(r["net_standing"]),
        ])
        curr_row = ws.max_row
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=curr_row, column=col_idx)
            c.border = thin_border
            if col_idx > 1:
                c.alignment = Alignment(horizontal="right")
                if col_idx in [3, 4, 6, 7, 8, 9, 10, 11, 12]:
                    c.number_format = "#,##0.00"

    # Grand Totals Row
    ws.append([
        "TOTAL ACROSS FIRMS",
        gt["sale_count"],
        float(gt["sale_qty"]),
        float(gt["sale_net_amt"]),
        gt["purchase_count"],
        float(gt["purchase_qty"]),
        float(gt["purchase_net_amt"]),
        float(gt["total_expenses"]),
        float(gt["jama_total"]),
        float(gt["naame_total"]),
        float(gt["voucher_net"]),
        float(gt["net_business_turnover"]),
    ])
    tot_row_num = ws.max_row
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=tot_row_num, column=col_idx)
        c.fill = total_fill
        c.font = total_font
        c.border = thin_border
        if col_idx > 1:
            c.alignment = Alignment(horizontal="right")
            if col_idx in [3, 4, 6, 7, 8, 9, 10, 11, 12]:
                c.number_format = "#,##0.00"

    # Expense Breakdown Sheet / Section
    ws.append([])
    ws.append([])
    ws.append(["DETAILED EXPENSE BREAKDOWN PER FIRM"])
    exp_title_row = ws.max_row
    ws.cell(row=exp_title_row, column=1).font = Font(name="Calibri", size=12, bold=True, color="1E3A8A")

    exp_headers = [
        "Firm Name", "Batav Amt (INR)", "Bora Amt (INR)", "Dalali Amt (INR)",
        "Per Lot QI (INR)", "Other Amt (INR)", "Total Expenses (INR)"
    ]
    ws.append(exp_headers)
    exp_hrow = ws.max_row
    for col_idx in range(1, len(exp_headers) + 1):
        cell = ws.cell(row=exp_hrow, column=col_idx)
        cell.fill = subhead_fill
        cell.font = subhead_font
        cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left", vertical="center")

    for r in firm_rows:
        ws.append([
            r["firmname"],
            float(r["exp_batav"]),
            float(r["exp_bora"]),
            float(r["exp_dalali"]),
            float(r["exp_qi"]),
            float(r["exp_other"]),
            float(r["total_expenses"]),
        ])
        curr_row = ws.max_row
        for col_idx in range(1, len(exp_headers) + 1):
            c = ws.cell(row=curr_row, column=col_idx)
            c.border = thin_border
            if col_idx > 1:
                c.alignment = Alignment(horizontal="right")
                c.number_format = "#,##0.00"

    # Expense Grand Totals
    ws.append([
        "TOTAL EXPENSES",
        float(gt["total_batav"]),
        float(gt["total_bora"]),
        float(gt["total_dalali"]),
        float(gt["total_qi"]),
        float(gt["total_other"]),
        float(gt["total_expenses"]),
    ])
    exp_tot_row = ws.max_row
    for col_idx in range(1, len(exp_headers) + 1):
        c = ws.cell(row=exp_tot_row, column=col_idx)
        c.fill = total_fill
        c.font = total_font
        c.border = thin_border
        if col_idx > 1:
            c.alignment = Alignment(horizontal="right")
            c.number_format = "#,##0.00"

    # Auto-adjust column widths
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            if len(val_str) > max_len and cell.row > 2:  # ignore merged banner
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 14)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)

    filename = f"firm_business_summary_{timezone.now().strftime('%Y%m%d_%H%M')}.xlsx"
    resp = HttpResponse(
        out.read(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    resp["Content-Disposition"] = f'attachment; filename="{filename}"'
    return resp


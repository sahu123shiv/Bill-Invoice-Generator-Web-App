# ...existing code...
from django.conf import settings
from django.http import HttpResponse
import io
import os
import pandas as pd

from invoice.models import Invoice, InvoiceDetail, Product


def download_all(request):
    """
    Return an Excel file (in-memory) containing all invoice details.
    """
    all_invoice_details = InvoiceDetail.objects.all()
    invoice_and_product = {
        "invoice_id": [],
        "invoice_date": [],
        "invoice_customer": [],
        "invoice_contact": [],
        "invoice_email": [],
        "invoice_comments": [],
        "product_name": [],
        "product_price": [],
        "product_unit": [],
        "product_amount": [],
        "invoice_total": [],
    }

    for curr in all_invoice_details:
        invoice = Invoice.objects.get(id=curr.invoice_id)
        product = Product.objects.get(id=curr.product_id)
        invoice_and_product["invoice_id"].append(invoice.id)
        invoice_and_product["invoice_date"].append(invoice.date)
        invoice_and_product["invoice_customer"].append(invoice.customer)
        invoice_and_product["invoice_contact"].append(invoice.contact)
        invoice_and_product["invoice_email"].append(invoice.email)
        invoice_and_product["invoice_comments"].append(invoice.comments)
        invoice_and_product["product_name"].append(product.product_name)
        invoice_and_product["product_price"].append(product.product_price)
        invoice_and_product["product_unit"].append(product.product_unit)
        invoice_and_product["product_amount"].append(curr.amount)
        invoice_and_product["invoice_total"].append(invoice.total)

    df = pd.DataFrame(invoice_and_product)

    buffer = io.BytesIO()
    # write excel to in-memory buffer
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Invoices")
    buffer.seek(0)

    response = HttpResponse(
        buffer.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response["Content-Disposition"] = 'attachment; filename="allInvoices.xlsx"'
    return response


def handle_file_upload(f):
    """
    Save uploaded file to static/excel/masterfile.xlsx
    """
    static_dirs = getattr(settings, "STATICFILES_DIRS", None)
    if not static_dirs:
        raise RuntimeError("STATICFILES_DIRS is not configured in settings.")
    static_dir = static_dirs[0]
    excel_dir = os.path.join(static_dir, "excel")
    os.makedirs(excel_dir, exist_ok=True)
    file_path = os.path.join(excel_dir, "masterfile.xlsx")
    with open(file_path, "wb+") as destination:
        for chunk in f.chunks():
            destination.write(chunk)
# ...existing code...from django.conf import settings


import os


def handle_file_upload(f):
    static_dir = settings.STATICFILES_DIRS[0]
    file_path = os.path.join(static_dir, "excel", "masterfile.xlsx")
    with open(file_path, 'wb+') as destination:
        for chunk in f.chunks():
            destination.write(chunk)

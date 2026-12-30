import oracledb
import decimal
import datetime
import pandas as pd
from xml.sax.saxutils import escape
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, Image
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.text import MIMEText
import os
import pymupdf as fitz  # PyMuPDF

# --------------------------
# Oracle connection
dsn = oracledb.makedsn("1323.332.435.342", 1532, service_name="HelloWorld")    # Live Connection
conn = oracledb.connect(user="Hello", password="HelloWorld", dsn=dsn)
# dsn = oracledb.makedsn("10.5.1.144", 1540, service_name="MBLPRIM") # Dummy Connection
# conn = oracledb.connect(user="ultimus", password="ultimus123", dsn=dsn)
cursor = conn.cursor()

# --------------------------
# Fetch input parameters dynamically from a table
# --------------------------

try:
    p_param_cursor = cursor.var(oracledb.CURSOR)
    cursor.execute("""
        BEGIN
            rsp_get_params_for_mail(pbranch_id => :pbranch_id,
                          ptrans_date => :ptrans_date,
                          presult_set_cur => :presult_set_cur);
        END;
    """, {"pbranch_id": None, "ptrans_date": None, "presult_set_cur": p_param_cursor})
    param_cur = p_param_cursor.getvalue()
    param_rows = param_cur.fetchall()
    print(f"✅ Total parameter rows fetched: {len(param_rows)}")
except Exception as e:
    print(f"❌ Failed to fetch parameters: {e}")
    #traceback.print_exc()
    cursor.close()
    conn.close()
    exit()

# --------------------------
# Convert Oracle types
def convert(val):
    if isinstance(val, decimal.Decimal):
        return float(val)
    if isinstance(val, datetime.datetime):
        return val.strftime("%d-%b-%Y")
    return val

# --------------------------
# PDF generation function
def generate_voucher_pdf(transactions, pdf_filename):
    if not transactions:
        print(f"No transactions to display for {pdf_filename}")
        return

    doc = SimpleDocTemplate(pdf_filename, pagesize=A4)
    elements = []
    header = transactions[0]

    wrap_style = ParagraphStyle(
        name='WrapStyle', fontName='Courier', fontSize=9, leading=11, alignment=TA_LEFT
    )
    title_style = ParagraphStyle(
        name='TitleStyle', fontName='Helvetica-Bold', fontSize=10, leading=14, alignment=TA_CENTER
    )

    def safe_paragraph(val, bold=False):
        val = "" if val is None else str(val)
        text = f"<b>{escape(val)}</b>" if bold else escape(val)
        return Paragraph(text, wrap_style)

    # Logo
    logo_path = r"E:\Customer_Voucher_lc_automation\logo.png"
    if os.path.exists(logo_path):
        elements.append(Image(logo_path, width=120, height=60))
        elements.append(Spacer(1, 6))

    # Title
    elements.append(Paragraph("Meghna Bank PLC", title_style))
    elements.append(Paragraph("Transaction Voucher (Customer Copy)", title_style))
    elements.append(Spacer(1, 12))

    # Customer Info
    customer_info = [
        [safe_paragraph("Branch Name :", True), safe_paragraph(header.get("BRANCH_NAME"))],
        [safe_paragraph("Customer Name :", True), safe_paragraph(header.get("CUSTOMER_FULL_NM"))],
        [safe_paragraph("Customer Address :", True), safe_paragraph(header.get("CUSTOMER_ADDRESS"))],
        [safe_paragraph("Transaction Date :", True), safe_paragraph(header.get("TRANS_DT"))],
        [safe_paragraph("Batch No:", True), safe_paragraph(header.get("BATCH_NO"))],
        [safe_paragraph("Event:", True), safe_paragraph(header.get("EVENT_ID"))]
    ]
    elements.append(Table(customer_info, colWidths=[120, 300]))
    elements.append(Spacer(1, 12))

    # LC Details
    lc_details = [[
        safe_paragraph("L/C No:", True), safe_paragraph(header.get("LC_NO")),
        safe_paragraph("Bill Amount (FC):", True), safe_paragraph(header.get("BILL_AMOUNT_FC")),
        safe_paragraph("Exchange Rate:", True), safe_paragraph(header.get("CUSTOMER_EXC_RATE"))
    ]]
    elements.append(Table(lc_details, colWidths=[80, 80, 100, 80, 100, 80]))
    elements.append(Spacer(1, 12))

    # Transaction Table
    table_data = [[
        safe_paragraph("Particulars", True),
        safe_paragraph("A/C No.", True),
        safe_paragraph("FC Amount", True),
        safe_paragraph("Dr. Amount", True),
        safe_paragraph("Cr. Amount", True)
    ]]
    total_fc = total_dr = total_cr = 0.0

    for t in transactions:
        fc = t.get("FC_AMOUNT") or 0.0
        dr = t.get("DR") or 0.0
        cr = t.get("CR") or 0.0
        total_fc += fc
        total_dr += dr
        total_cr += cr

        table_data.append([
            safe_paragraph(t.get("NARRATION")),
            safe_paragraph(t.get("AC_NO")),
            safe_paragraph(f"{fc:.2f}" if fc else ""),
            safe_paragraph(f"{dr:.2f}" if dr else ""),
            safe_paragraph(f"{cr:.2f}" if cr else "")
        ])

    table_data.append([
        safe_paragraph("Total", True), "",
        safe_paragraph(f"{total_fc:.2f}"),
        safe_paragraph(f"{total_dr:.2f}"),
        safe_paragraph(f"{total_cr:.2f}")
    ])

    txn_table = Table(table_data, colWidths=[180, 80, 70, 80, 80])
    txn_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black)
    ]))
    elements.append(txn_table)
    elements.append(Spacer(1, 20))

    elements.append(safe_paragraph(
        "This is a computer-generated statement. No Sign required. If you have any inquiry, please contact the concerned Division."
    ))

    doc.build(elements)
    print(f"✅ Customer PDF generated successfully -> {pdf_filename}")

# --------------------------
# Encrypt PDF with password
def encrypt_pdf(input_pdf, output_pdf, password):
    """Encrypt a PDF with a password using PyMuPDF."""
    doc = fitz.open(input_pdf)
    doc.save(
        output_pdf,
        encryption=fitz.PDF_ENCRYPT_AES_256,
        owner_pw=password,
        user_pw=password
    )
    doc.close()
    print(f"🔒 PDF password-protected -> {output_pdf}")

# --------------------------
# Directory to save PDFs
output_dir = r"D:\CBS_EMAIL_AUTOMATION\EMAIL_AUTOMATION_DIR"
os.makedirs(output_dir, exist_ok=True)

# --------------------------
# MAIN LOOP
for param in param_rows:
    pbranch, pbatch, preference_no, pdate, puserid, customer_email, Customer_email_cc, Customer_email_bcc, event, status = param
    presult = cursor.var(oracledb.CURSOR)

    plsql = """
    BEGIN
        rsp_tfn_voucher_cust_for_mail(
            pbranch => :pbranch,
            pbatch  => :pbatch,
            pdate   => :pdate,
            puserid => :puserid,
            presult => :presult
        );
    END;
    """

    cursor.execute(plsql, {
        "pbranch": pbranch,
        "pbatch": pbatch,
        "pdate": pdate,
        "puserid": puserid,
        "presult": presult
    })

    cur = presult.getvalue()
    cols = [d[0] for d in cur.description]
    rows = cur.fetchall()
    rows_clean = [[convert(v) for v in row] for row in rows]
    transactions = [dict(zip(cols, row)) for row in rows_clean]

    if transactions:
        lc_no = transactions[0].get("LC_NO", "UNKNOWN_LC")
        bill_no = transactions[0].get("BILL_NUMBER", "UNKNOWN_LC")
        mobile = transactions[0].get("CUSTOMER_MOBILE_NUMBER", "")  
        if mobile: 
            password = mobile[-4:]  # last 4 digits as password
            email_to = customer_email
            email_cc = Customer_email_cc
            email_bcc = Customer_email_bcc

            if mobile.startswith('88'): 
                masking_mobile_no = mobile[:7] + "******" 
            else:
                masking_mobile_no = mobile[:5] + "******"
        else:
            password = "INVALID_MOBILE"
            email_to = "abc.aba@mgbl.com"
            masking_mobile_no = "INVALID_MOBILE"        

        # --------------------------
        # Create date-based folder (YYYYMMDD)
        # --------------------------

        trans_date_str = transactions[0].get("TRANS_DT", "")
        if trans_date_str:
            try:
                # Parse the string to datetime object (assuming format 'DD-MON-YYYY' from Oracle)
                trans_date = datetime.datetime.strptime(trans_date_str, "%d-%b-%Y")
                today_folder_name = trans_date.strftime("%Y%m%d")
            except Exception:
                # fallback to current date if parsing fails
                today_folder_name = datetime.datetime.now().strftime("%Y%m%d")
        else:
            today_folder_name = datetime.datetime.now().strftime("%Y%m%d")

        #today_folder_name = datetime.datetime.transactions[0].get("TRANS_DT", "").strftime("%Y%m%d")
        daily_output_dir = os.path.join(output_dir, today_folder_name)
        os.makedirs(daily_output_dir, exist_ok=True)

        # Build PDF file paths inside the date folder
        safe_lc_no = "".join(c for c in str(lc_no) if c.isalnum() or c in ("_", "-"))
        safe_bill_no = "".join(c for c in str(bill_no) if c.isalnum() or c in ("_", "-"))
        pdf_filename = os.path.join(daily_output_dir, f"voucher_{safe_bill_no}.pdf")
        #pdf_filename = os.path.join(output_dir, f"voucher_{safe_bill_no}.pdf")
        protected_pdf = pdf_filename.replace(".pdf", "_protected.pdf")
        value_date = transactions[0].get("TRANS_DT", "")
        amount = transactions[0].get("BILL_AMOUNT_FC", "0.00")
        print(masking_mobile_no)
        # Generate and protect the PDF
        generate_voucher_pdf(transactions, pdf_filename)
        encrypt_pdf(pdf_filename, protected_pdf, password)

        # (Optional) Delete unencrypted file
        os.remove(pdf_filename)
        
        # Prepare for email
        attachments = [protected_pdf]
        #email_to = customer_email
        subject = f"Transaction Voucher - LC {lc_no}, Bill {bill_no}, Amount {amount}"
        email_body = transactions[0].get("MAIL_BODY", "")
        event_id = transactions[0].get("EVENT_ID", "")
        unique_key = f"{preference_no}_{event}"
        print("Unique key:", unique_key)
        # Insert record into automate_mail_mgbl
        try:
            cursor.execute("""
                INSERT INTO automate_mail_mgbl (
                    RECIPIENT_EMAIL, EMAIL_BODY, EMAIL_SUBJECT, ATTACHMENT_FILE_PATH,
                    SENT_STATUS, CC_EMAILS, BCC_EMAILS, EMAIL_DATE, EMAIL_TYPE
                ) VALUES (:email_to, :body, :subject, :file_path, 0, :email_cc, :email_bcc, '', :unique_key)
            """, {
                "email_to": email_to,
                "email_cc": email_cc,
                "email_bcc": email_bcc,
                "body" : email_body,
                "subject": subject,
                "file_path": protected_pdf,
                "unique_key": unique_key
            })
            conn.commit()
            print(f"✅ Record inserted into automate_mail_mgbl for LC {lc_no}")
        except Exception as e:
            print(f"⚠️ Failed to insert into automate_mail_mgbl: {e}")    

cursor.close()
conn.close()
print("✅ Process completed successfully.")

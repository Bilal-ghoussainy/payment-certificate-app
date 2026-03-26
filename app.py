import zipfile
from io import BytesIO
from pathlib import Path
import shutil

import pandas as pd
import streamlit as st
from docxtpl import DocxTemplate, RichText
from docx2pdf import convert

# ---------- CONFIG ----------
APP_DIR = Path(__file__).parent
TEMPLATE_PATH = APP_DIR / "Payment Certificate 25032026 - Copy.docx"
LOGO_PATH = APP_DIR / "logo.png"
OUTPUT_DIR = APP_DIR / "temp_streamlit_output"

st.set_page_config(
    page_title="Payment Certificate Generator",
    page_icon="📄",
    layout="wide",
)

# ---------- LOGO ----------
if LOGO_PATH.exists():
    st.logo(str(LOGO_PATH))
    st.image(str(LOGO_PATH), width=180)

st.title("Payment Certificate Generator")
st.caption("Upload the Excel file and generate DOCX + PDF certificates.")

with st.expander("Expected Excel columns"):
    st.write([
        "contract_no",
        "project_name",
        "certificate_date",
        "no",
        "event",
        "entitlement",
        "status",
        "amount",
        "invoice_no",
    ])

excel_file = st.file_uploader("Upload Excel file", type=["xlsx"])
output_name = st.text_input("ZIP file name", value="payment_certificates.zip")

def validate_columns(df):
    required = {
        "contract_no",
        "project_name",
        "certificate_date",
        "no",
        "event",
        "entitlement",
        "status",
        "amount",
    }
    missing = required - set(df.columns)
    return sorted(missing)

def build_row(row):
    raw_status = str(row["status"]).strip()
    amount_text = f"{row['amount']:,.2f}"

    payment_status = RichText()
    if raw_status == "مدفوع":
        payment_status.add("مدفوع", color="008000")

    if raw_status == "مدفوع":
        status_text = "تم إصدار الفاتورة"
    elif raw_status == "تم إصدار الفاتورة":
        status_text = "تم إصدار الفاتورة"
    elif raw_status == "لم يتم إصدار الفاتورة":
        status_text = "لم يتم إصدار الفاتورة"
    else:
        status_text = raw_status

    invoice_no = row.get("invoice_no")
    if status_text == "تم إصدار الفاتورة" and pd.notna(invoice_no) and str(invoice_no).strip() != "":
        try:
            status_text += f"\nرقم: {int(invoice_no)}"
        except Exception:
            status_text += f"\nرقم: {invoice_no}"

    return {
        "no": row["no"],
        "event": row["event"],
        "entitlement": row["entitlement"],
        "status": status_text,
        "amount": amount_text,
        "payment_status": payment_status,
    }

if st.button("Generate certificates", type="primary", disabled=not excel_file):
    try:
        if not TEMPLATE_PATH.exists():
            st.error(f"Template not found: {TEMPLATE_PATH.name}")
            st.stop()

        # Clean output folder
        if OUTPUT_DIR.exists():
            shutil.rmtree(OUTPUT_DIR)
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        df = pd.read_excel(excel_file)
        df.columns = df.columns.str.strip()

        missing = validate_columns(df)
        if missing:
            st.error(f"Missing required columns: {', '.join(missing)}")
            st.stop()

        if "invoice_no" not in df.columns:
            df["invoice_no"] = ""

        grouped = list(df.groupby("contract_no"))
        progress = st.progress(0, text="Generating certificates...")

        docx_files = []

        for idx, (contract_no, group) in enumerate(grouped, start=1):
            doc = DocxTemplate(str(TEMPLATE_PATH))

            table_data = [build_row(row) for _, row in group.iterrows()]

            status_series = group["status"].astype(str).str.strip()

            issued_total = group[
                status_series.eq("مدفوع") | status_series.eq("تم إصدار الفاتورة")
            ]["amount"].sum()

            paid_total = group[
                status_series.eq("مدفوع")
            ]["amount"].sum()

            not_issued_total = group[
                status_series.eq("لم يتم إصدار الفاتورة")
            ]["amount"].sum()

            context = {
                "project_name": group.iloc[0]["project_name"],
                "certificate_date": group.iloc[0]["certificate_date"],
                "contract_no": contract_no,
                "table": table_data,
                "issued_total": f"{issued_total:,.2f}",
                "paid_total": f"{paid_total:,.2f}",
                "not_issued_total": f"{not_issued_total:,.2f}",
            }

            doc.render(context)

            docx_path = OUTPUT_DIR / f"certificate_{contract_no}.docx"
            doc.save(docx_path)
            docx_files.append(docx_path)

            progress.progress(idx / len(grouped), text=f"Generated {idx} of {len(grouped)}")

        # Convert all DOCX to PDF
        pdf_ok = True
        pdf_error = None
        try:
            convert(str(OUTPUT_DIR), str(OUTPUT_DIR))
        except Exception as e:
            pdf_ok = False
            pdf_error = str(e)

        # Build ZIP
        zip_buffer = BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for file_path in OUTPUT_DIR.iterdir():
                if file_path.suffix.lower() in [".docx", ".pdf"]:
                    zf.write(file_path, arcname=file_path.name)

        if pdf_ok:
            st.success("Done. DOCX and PDF files were generated.")
        else:
            st.warning(f"DOCX files were generated, but PDF conversion failed: {pdf_error}")

        st.download_button(
            label="Download ZIP",
            data=zip_buffer.getvalue(),
            file_name=output_name,
            mime="application/zip",
        )

    except Exception as e:
        st.error(f"Error: {e}")
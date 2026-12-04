import io
import os
import re
import zipfile
from typing import Dict, List, Tuple

import openpyxl
import pandas as pd
import pdfplumber
import streamlit as st

# --- Page Configuration ---
st.set_page_config(page_title="Meta Invoice Extractor", layout="wide")
st.title("Meta / Facebook India Tax Invoice Extractor")
st.markdown(
    "Upload a `.zip` file containing nested `.zip` archives, folders, or individual Meta Tax Invoice PDFs "
    "to extract line-item billing details into Excel."
)


def extract_pdfs_from_zip(
    zip_bytes: bytes, current_path: str = ""
) -> List[Tuple[str, bytes]]:
  """Recursively traverses a ZIP archive (including nested ZIPs and folders)

  and returns a list of (virtual_filepath, pdf_bytes).
  """
  pdf_files = []
  with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
    for info in zf.infolist():
      # Skip directories and macOS hidden resource fork files
      if info.is_dir() or "__MACOSX" in info.filename:
        continue

      full_path = os.path.join(current_path, info.filename)
      lower_name = info.filename.lower()

      if lower_name.endswith(".pdf"):
        pdf_files.append((full_path, zf.read(info.filename)))
      elif lower_name.endswith(".zip"):
        nested_bytes = zf.read(info.filename)
        pdf_files.extend(extract_pdfs_from_zip(nested_bytes, full_path))

  return pdf_files


def clean_currency(val_str: str) -> float:
  """Converts formatted currency strings like '5,983.30' to float."""
  if not val_str:
    return 0.0
  cleaned = re.sub(r"[^\d.]", "", val_str)
  try:
    return float(cleaned)
  except ValueError:
    return 0.0


def parse_meta_invoice(pdf_bytes: bytes, source_file: str) -> List[Dict]:
  """Extracts header fields and line-item table rows from a Meta India Tax Invoice PDF."""
  rows_output = []

  with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
    full_text = ""
    all_tables = []

    for page in pdf.pages:
      page_text = page.extract_text() or ""
      full_text += page_text + "\n"
      tables = page.extract_tables()
      if tables:
        all_tables.extend(tables)

    # 1. Extract Vendor Name
    vendor_name = "Facebook India Online Services Pvt. Ltd."
    if "Facebook India Online Services Pvt. Ltd." not in full_text:
      first_line = full_text.splitlines()[0].strip() if full_text else "Unknown"
      vendor_name = first_line.rstrip(",")

    # 2. Extract Invoice Number
    inv_num_match = re.search(r"Invoice\s*#:\s*([A-Za-z0-9-]+)", full_text)
    invoice_number = inv_num_match.group(1).strip() if inv_num_match else ""

    # 3. Extract Invoice Date (e.g., 01-Dec-2026)
    inv_date_match = re.search(
        r"Invoice Date:\s*(\d{2}-[A-Za-z]{3}-\d{4})", full_text
    )
    invoice_date = inv_date_match.group(1).strip() if inv_date_match else ""

    # 4. Extract Billing Period (e.g., Nov-26)
    bill_period_match = re.search(
        r"Billing Period:\s*([A-Za-z]{3}-\d{2,4})", full_text
    )
    billing_period = (
        bill_period_match.group(1).strip() if bill_period_match else ""
    )

    # 5. Extract IGST & Invoice Total
    igst_match = re.search(
        r"IGST\s*@\s*\d+%:\s*([\d,]+\.\d{2})", full_text
    )
    igst_amount = clean_currency(igst_match.group(1)) if igst_match else 0.0

    total_match = re.search(
        r"Invoice Total:\s*([\d,]+\.\d{2})", full_text
    )
    invoice_total = (
        clean_currency(total_match.group(1)) if total_match else 0.0
    )

    # 6. Extract Line Items from Tables
    line_items = []
    for table in all_tables:
      for row in table:
        if not row:
          continue
        cleaned_row = [
            cell.replace("\n", " ").strip() if cell else "" for cell in row
        ]

        # Match rows starting with a numeric Line# (e.g., '1', '2', ...)
        if cleaned_row[0].isdigit():
          # Description is typically index 1; Total/Amount is the last non-empty column
          description = cleaned_row[1] if len(cleaned_row) > 1 else ""
          amount_str = ""
          for cell in reversed(cleaned_row[2:]):
            if re.match(r"^[\d,]+\.\d{2}$", cell):
              amount_str = cell
              break

          if description and amount_str:
            line_items.append({
                "Description": description,
                "Amount": clean_currency(amount_str),
            })
def merge_common_rows(records: List[Dict]) -> List[Dict]:
  """Merges rows with the same Invoice Number and Description by summing Amount.

  Keeps IGST and Invoice Total on the first row of each Invoice Number so
  summing columns in Excel does not double-count invoice-level tax or totals.
  """
  if not records:
    return []

  df = pd.DataFrame(records)

  # Combine source files if the same invoice/description appears across multiple files
  grouped = df.groupby(
      ["Vendor Name", "Invoice Number", "Invoice Date", "Billing Period", "Description"],
      as_index=False,
      sort=False,
  ).agg({
      "Amount": "sum",
      "IGST": "first",
      "Invoice Total": "first",
      "Source File": lambda s: ", ".join(sorted(set(s.dropna()))),
  })

  # Deduplicate invoice-level IGST and Invoice Total across rows of the same Invoice Number
  seen_invoices = set()
  for idx, row in grouped.iterrows():
    inv_no = row["Invoice Number"]
    if inv_no and inv_no in seen_invoices:
      grouped.at[idx, "IGST"] = 0.0
      grouped.at[idx, "Invoice Total"] = 0.0
    elif inv_no:
      seen_invoices.add(inv_no)

  # Restore expected column order
  ordered_cols = [
      "Vendor Name",
      "Invoice Number",
      "Invoice Date",
      "Billing Period",
      "Description",
      "Amount",
      "IGST",
      "Invoice Total",
      "Source File",
  ]
  return grouped[ordered_cols].to_dict(orient="records")
    # Fallback regex if pdfplumber table detection misses lines
    if not line_items:
      fallback_pattern = re.findall(
          r"^\d+\s+(.+?)\s+([\d,]+\.\d{2})$", full_text, re.MULTILINE
      )
      for desc, amt in fallback_pattern:
        line_items.append({
            "Description": desc.strip(),
            "Amount": clean_currency(amt),
        })

    # Build final records (one row per line item)
    if line_items:
      for idx, item in enumerate(line_items):
        rows_output.append({
            "Vendor Name": vendor_name,
            "Invoice Number": invoice_number,
            "Invoice Date": invoice_date,
            "Billing Period": billing_period,
            "Description": item["Description"],
            "Amount": item["Amount"],
            # Invoice-level totals included on every row for flat-table filtering;
            # change to (igst_amount if idx == 0 else 0.0) if you prefer once-per-invoice
            "IGST": igst_amount,
            "Invoice Total": invoice_total,
            "Source File": source_file,
        })
    else:
      # Record header even if no line items were parsed
      rows_output.append({
          "Vendor Name": vendor_name,
          "Invoice Number": invoice_number,
          "Invoice Date": invoice_date,
          "Billing Period": billing_period,
          "Description": "NO LINE ITEMS PARSED",
          "Amount": 0.0,
          "IGST": igst_amount,
          "Invoice Total": invoice_total,
          "Source File": source_file,
      })

  return rows_output


def generate_excel_bytes(df: pd.DataFrame) -> bytes:
  """Exports the DataFrame to a styled Excel file in memory."""
  output = io.BytesIO()
  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="Extracted Invoices")
    ws = writer.sheets["Extracted Invoices"]

    # Style header row
    header_fill = openpyxl.styles.PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    header_font = openpyxl.styles.Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
      cell.fill = header_fill
      cell.font = header_font
      cell.alignment = openpyxl.styles.Alignment(
          horizontal="center", vertical="center"
      )

    # Format currency columns (Amount, IGST, Invoice Total -> Columns F, G, H)
    currency_cols = ["F", "G", "H"]
    for col_letter in currency_cols:
      for row_idx in range(2, ws.max_row + 1):
        ws[f"{col_letter}{row_idx}"].number_format = "#,##0.00"

    # Auto-fit column widths
    for col in ws.columns:
      max_len = 0
      col_letter = col[0].column_letter
      for cell in col:
        val = str(cell.value or "")
        if len(val) > max_len:
          max_len = len(val)
      ws.column_dimensions[col_letter].width = min(max_len + 4, 55)

    ws.freeze_panes = "A2"

  return output.getvalue()


# --- UI Upload & Processing ---
uploaded_files = st.file_uploader(
    "Upload ZIP file(s) or PDF file(s)",
    type=["zip", "pdf"],
    accept_multiple_files=True,
)

if uploaded_files:
  all_pdfs: List[Tuple[str, bytes]] = []

  with st.spinner("Unpacking archives and locating PDFs..."):
    for up_file in uploaded_files:
      file_bytes = up_file.read()
      if up_file.name.lower().endswith(".zip"):
        all_pdfs.extend(extract_pdfs_from_zip(file_bytes, up_file.name))
      elif up_file.name.lower().endswith(".pdf"):
        all_pdfs.append((up_file.name, file_bytes))

  if not all_pdfs:
    st.warning("No PDF files were found inside the uploaded archive(s).")
  else:
    st.info(f"Found **{len(all_pdfs)}** PDF invoice(s). Extracting data...")
    progress_bar = st.progress(0)
    extracted_records = []
    errors = []

    for idx, (filepath, pdf_bytes) in enumerate(all_pdfs):
      try:
        records = parse_meta_invoice(pdf_bytes, filepath)
        extracted_records.extend(records)
      except Exception as e:
        errors.append((filepath, str(e)))
      progress_bar.progress((idx + 1) / len(all_pdfs))

    if extracted_records:
      df = pd.DataFrame(extracted_records)

      # Display Summary Metrics
      col1, col2, col3 = st.columns(3)
      col1.metric("PDFs Processed", len(all_pdfs))
      col2.metric("Line Items Extracted", len(df))
      unique_invoices = df.drop_duplicates(subset=["Invoice Number"])
      col3.metric(
          "Total Billed Amount (INR)",
          f"₹{unique_invoices['Invoice Total'].sum():,.2f}",
      )

      # Preview Table
      st.subheader("Extracted Data Preview")
      st.dataframe(df, use_container_width=True)

      # Excel Download Button
      excel_data = generate_excel_bytes(df)
      st.download_button(
          label="Download Excel Report (.xlsx)",
          data=excel_data,
          file_name="Meta_Invoices_Extracted.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      )

    if errors:
      with st.expander("View Parsing Errors"):
        for path, err in errors:
          st.error(f"**{path}**: {err}")

import os
import time
from datetime import datetime

import pandas as pd
import PyPDF2
import win32com.client
from jinja2 import Template

# --- 1) EMAIL TEMPLATES ---
external_html_template = Template("""
<html>
<head>
<style>
    body { font-family: Arial, sans-serif; font-size: 14px; }
    .header { background-color: #004d00; color: white; padding: 10px; font-weight: bold; }
    table { border-collapse: collapse; width: 100%; margin-top: 15px; }
    th, td { border: 1px solid #ddd; padding: 8px; text-align: center; }
    th { background-color: #007f00; color: white; }
    .red { color: red; font-weight: bold; }
</style>
</head>
<body>
<p>Dear Valued Customer,</p>
<p>Please find below the details of your outstanding invoices that require immediate attention.</p>

<table>
    <tr>
    {% for col in columns %}
        <th>{{ col }}</th>
    {% endfor %}
    </tr>
    {% for row in table_data %}
    <tr>
        {% for value, is_red in row %}
            <td class="{{ 'red' if is_red else '' }}">{{ value }}</td>
        {% endfor %}
    </tr>
    {% endfor %}
</table>

<p>Please process these payments at your earliest convenience.</p>
<p>If you have any questions, please contact our accounts receivable team.</p>
<p>Thank you for your business.</p>
</body>
</html>
""")

internal_html_template = Template("""
<!DOCTYPE html>
<html>
<head>
    <style>
        body { font-family: Arial, sans-serif; margin: 20px; }
        .header { background-color: #e3f2fd; padding: 15px; border-radius: 5px; }
        .summary { margin: 20px 0; padding: 15px; background-color: #f9f9f9; border-radius: 5px; }
        .companies-list { margin: 15px 0; padding: 10px; background-color: #fff3cd; border-radius: 5px; }
        .footer { margin-top: 20px; font-size: 12px; color: #666; }
    </style>
</head>
<body>
    <div class="header">
        <h2>AR Report Summary - {{ sales_person_name }}</h2>
        <p>Date: {{ time_period }}</p>
    </div>
   
    <div class="summary">
        <h3>Summary</h3>
        <p><strong>Total Records:</strong> {{ record_count }}</p>
        <p><strong>Total Outstanding Amount:</strong> {{ total_amount }}</p>
        <p><strong>Sales Person:</strong> {{ sales_person_name }}</p>
    </div>
   
    <div class="companies-list">
        <h4>Companies Included in this Report:</h4>
        <ul>
            {% for company in companies %}
            <li>{{ company }}</li>
            {% endfor %}
        </ul>
    </div>
   
    <div class="footer">
        <p>Please find the detailed Excel report attached.</p>
        <p>This report contains all overdue records relevant to {{ sales_person_name }}.</p>
    </div>
</body>
</html>
""")

# --- 2) CONFIG ---
PROJECT_DIRECTORY = r"C:\Users\sunit\OneDrive\Desktop\Downloads\project-1 1\project-1"
EXCEL_FILE_PATH = os.path.join(PROJECT_DIRECTORY, "final_dummy.xlsx")
INVOICE_FOLDER = "Invoices"  # relative to PROJECT_DIRECTORY
OUTLOOK_DELAY = 1  # seconds (set to 0 if you don't want a delay)

# --- 3) HELPERS ---
def create_external_subject(row: pd.Series) -> str:
    company_name = row.get('Sold-to Name', 'Company')
    total_overdue = row.get('Total Overdue', 0) or 0
    days_in_arr = row.get('Days in Arr', 0)
    currency = row.get('Crcy', 'INR')

    if currency == 'INR':
        try:
            amount_in_lacs = abs(float(total_overdue)) / 100000
            amount_str = f"{amount_in_lacs:.2f} Lacs"
        except Exception:
            amount_str = f"{total_overdue} INR"
    else:
        try:
            amount_str = f"{abs(float(total_overdue)):,.2f} {currency}"
        except Exception:
            amount_str = f"{total_overdue} {currency}"

    max_days = 0
    try:
        if pd.notna(days_in_arr):
            max_days = abs(int(float(days_in_arr)))
    except Exception:
        max_days = 0

    return f"Outstanding Invoices - {company_name} - {amount_str} - {max_days} Days Overdue"


def send_email(outlook_app, to_address, subject, html_body, attachments=None, cc_addresses=None) -> bool:
    """attachments: list of tuples -> [(full_path, filename), ...]"""
    try:
        mail = outlook_app.CreateItem(0)
        mail.To = to_address
        if cc_addresses:
            mail.CC = '; '.join(cc_addresses)
        mail.Subject = subject
        mail.HTMLBody = html_body

        # Add ALL attachments
        if attachments:
            for attachment_path, attachment_name in attachments:
                if attachment_path and os.path.exists(attachment_path):
                    mail.Attachments.Add(attachment_path)
                    print(f"Attachment added: {attachment_name}")
                else:
                    print(f"Attachment not found: {attachment_path}")

        mail.Send()
        print(f"Email sent successfully to: {to_address}")
        return True
    except Exception as e:
        print(f"Failed to send email: {e}")
        return False

def read_pdf_content(pdf_path: str) -> str:
    try:
        with open(pdf_path, 'rb') as file:
            reader = PyPDF2.PdfReader(file)
            text = ""
            for page in reader.pages:
                text += page.extract_text() or ""
            return text.lower()
    except Exception as e:
        print(f"Error reading PDF {pdf_path}: {e}")
        return ""

def _clean_company_name(name: str) -> str:
    return (
        str(name)
        .replace('Pvt.', '')
        .replace('Ltd.', '')
        .replace('LLP', '')
        .replace('Limited', '')
        .replace('Private', '')
        .replace('Company', '')
        .strip()
        .lower()
    )

def find_matching_invoices(company_name: str, invoice_folder: str = INVOICE_FOLDER):
    """
    Return a list of (abs_path, filename) for all PDF matches for the given company:
    1) Filename contains cleaned company name
    2) If none found, fallback to PDF content search
    """
    matches = []
    try:
        folder = os.path.join(PROJECT_DIRECTORY, invoice_folder)
        if not os.path.exists(folder):
            print(f"Invoice folder not found: {folder}")
            return []

        pdf_files = [f for f in os.listdir(folder) if f.lower().endswith(".pdf")]
        if not pdf_files:
            print(f"No PDF files found in: {folder}")
            return []

        clean_name = _clean_company_name(company_name)

        for pdf in pdf_files:
            if clean_name in pdf.lower():
                p = os.path.abspath(os.path.join(folder, pdf))
                matches.append((p, pdf))

        # 2) content match (fallback ONLY if no filename matches found)
        if not matches:
            for pdf in pdf_files:
                p = os.path.join(folder, pdf)
                try:
                    file_text = read_pdf_content(p)
                    if clean_name and clean_name in file_text:
                        matches.append((os.path.abspath(p), pdf))
                except Exception:
                    continue

        if matches:
            print(f"Found {len(matches)} invoices for {company_name}")
        else:
            print(f"No matching PDFs found for {company_name}")
        return matches

    except Exception as e:
        print(f"Error finding matching invoices: {e}")
        return []

def prepare_excel_data(df: pd.DataFrame, columns_to_include: list) -> pd.DataFrame:
    """Return a DataFrame with exactly these columns (missing -> empty), format dates."""
    out = pd.DataFrame()
    for col in columns_to_include:
        if col in df.columns:
            if 'Date' in col:
                out[col] = df[col].apply(
                    lambda x: x.strftime('%Y-%m-%d') if pd.notna(x) and hasattr(x, 'strftime') else x
                )
            else:
                out[col] = df[col]
        else:
            out[col] = ""
    return out

# --- 4) MAIN ---
def main():
    print("=" * 60)
    print("AR EMAIL AUTOMATION SYSTEM")
    print("=" * 60)
    print(f"Project Directory: {PROJECT_DIRECTORY}")

    # Ensure working directory
    os.chdir(PROJECT_DIRECTORY)
    print(f"Working Directory: {os.getcwd()}")

    # Read Excel
    print("Reading Excel file...")
    try:
        df = pd.read_excel(EXCEL_FILE_PATH, sheet_name='Sheet1', header=5)
        print("File read successfully")
        print(f"Total records: {len(df)}")
    except Exception as e:
        print(f"Error reading file: {e}")
        return

    # Column sets
    external_email_columns = [
        'Sold To #', 'Sold-to Name', 'DocumentNo', 'Invoice #',
        'Due Date', 'Days in Arr', 'Crcy', 'Total Overdue'
    ]
    internal_email_columns = [
        'Sold To #', 'Sold-to Name', 'BusinessSubGrp', 'DocumentNo',
        'CoCd', 'Invoice #', 'Sales Doc.', 'Inv. Date', 'Due Date',
        'Days in Arr', 'CSR', 'Ageing', 'ASM', 'Sales Person', 'Total Overdue'
    ]

    required_columns = {
        'total_overdue': 'Total Overdue',
        'days_in_arr': 'Days in Arr',
        'sold_to_emails': 'Sold-to-Emails',
        'sales_emails': 'Sales -Emails',
        'csr_emails': 'CSR-Emails',
        'asm_emails': 'ASM-Emails',
        'ageing': 'Ageing',
        'csr': 'CSR',
        'sales_person': 'Sales Person',
        'currency': 'Crcy'
    }

    # Validate required columns exist
    missing = [c for c in required_columns.values() if c not in df.columns]
    if missing:
        print(f"✗ Missing required columns: {missing}")
        print("Available columns:")
        for col in df.columns:
            print(f"  - {col}")
        return
    print("✓ All required columns found")

    # Filter overdue + has email
    print("\nFiltering overdue records...")
    overdue_mask = (df[required_columns['total_overdue']].abs() > 0.01) | (df[required_columns['ageing']] == 'Overdue')
    email_mask = df[required_columns['sold_to_emails']].notna() & (df[required_columns['sold_to_emails']].astype(str).str.strip() != '')
    df_filtered = df[overdue_mask & email_mask].copy()
    print(f"Overdue records found: {len(df_filtered)}")
    if df_filtered.empty:
        print("No overdue records found. Exiting.")
        return

    # Outlook init
    try:
        outlook_app = win32com.client.Dispatch("Outlook.Application")
        print("✓ Outlook initialized successfully")
    except Exception as e:
        print(f"✗ Failed to initialize Outlook: {e}")
        return

    # --- EXTERNAL EMAILS (by company) ---
    print("\n" + "=" * 60)
    print("PROCESSING EXTERNAL EMAILS")
    print("=" * 60)

    company_groups = df_filtered.groupby('Sold-to Name', dropna=True)
    external_success_count = 0

    for company_name, company_data in company_groups:
        print(f"\nProcessing external email for: {company_name}")

        row = company_data.iloc[0]
        company_email = row.get(required_columns['sold_to_emails'], '')
        sales_email = row.get(required_columns['sales_emails'], '')

        if not company_email or '@' not in str(company_email):
            print("   ⚠ No valid customer email, skipping")
            continue

        # Prepare HTML table for this company's rows
        ext_df = prepare_excel_data(company_data, external_email_columns)
        rows = []
        for _, r in ext_df.iterrows():
            packed = []
            for col in external_email_columns:
                val = r[col]
                val = "" if pd.isna(val) else str(val)
                is_red = col in ('Total Overdue', 'Days in Arr')
                packed.append((val, is_red))
            rows.append(packed)

        html_body = external_html_template.render(
            columns=external_email_columns,
            table_data=rows
        )

        subject = create_external_subject(row)

        # --- NEW: collect ALL invoices for this company
        pdf_attachments = find_matching_invoices(company_name)

        # CC: sales only for external
        cc_candidates = [sales_email]
        cc_list = [e for e in cc_candidates if e and '@' in str(e)]

        external_success = send_email(
            outlook_app=outlook_app,
            to_address=company_email,
            subject=subject,
            html_body=html_body,
            attachments=pdf_attachments,  # attach ALL found PDFs
            cc_addresses=cc_list
        )
        if external_success:
            external_success_count += 1

        if OUTLOOK_DELAY:
            time.sleep(OUTLOOK_DELAY)

    # --- PROCESS CSR EMAILS (by CSR) ---
    print("\n" + "=" * 60)
    print("PROCESSING CSR EMAILS")
    print("=" * 60)
    
    csr_success_count = 0
    
    # Group by CSR
    csr_list = df_filtered['CSR'].unique()
    csr_list = [csr for csr in csr_list if pd.notna(csr) and str(csr).strip() != '']
    
    for csr_name in csr_list:
        # Data for this CSR
        csr_data = df_filtered[df_filtered['CSR'] == csr_name].copy()
        if len(csr_data) == 0:
            continue
            
        print(f"\nProcessing CSR email for: {csr_name}")
        print(f"   Records: {len(csr_data)}")
        
        # CSR email
        csr_email = csr_data[required_columns['csr_emails']].iloc[0] if required_columns['csr_emails'] in csr_data.columns else ""
        if not csr_email or '@' not in str(csr_email):
            print(f"   ⚠ No valid CSR email found, skipping")
            continue
        
        # Prepare CSR Excel with exact column order
        csr_data_excel = prepare_excel_data(csr_data, internal_email_columns)
        csr_filename = f"AR_Report_CSR_{str(csr_name).replace(' ', '_')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        csr_path = os.path.join(PROJECT_DIRECTORY, csr_filename)
        
        try:
            csr_data_excel.to_excel(csr_path, index=False)
            print(f"   ✓ Created Excel with exact column order")
            
            # Create CSR email body
            total_amount = csr_data[required_columns['total_overdue']].abs().sum()
            amount_str = f"₹{total_amount:,.2f}"
            companies = csr_data['Sold-to Name'].dropna().unique().tolist()
            
            internal_body = internal_html_template.render(
                sales_person_name=f"CSR: {csr_name}",
                record_count=len(csr_data),
                total_amount=amount_str,
                companies=companies,
                time_period=datetime.now().strftime("%B %Y")
            )
            
            csr_subject = f"AR Report for CSR {csr_name} - {len(csr_data)} Records"
            
            # Send to CSR
            csr_success = send_email(
                outlook_app,
                csr_email,
                csr_subject,
                internal_body,
                [(csr_path, csr_filename)],
                []  # No CC for CSR emails
            )
            
            if csr_success:
                csr_success_count += 1
            
            # Clean up
            try:
                os.remove(csr_path)
                print(f"   ✓ Cleaned up temporary file")
            except Exception:
                pass
                
        except Exception as e:
            print(f"   ✗ Error creating CSR email: {e}")
    
    # Final summary
    print("\n" + "=" * 60)
    print("PROCESSING COMPLETE")
    print("=" * 60)
    print(f"External emails sent: {external_success_count}/{len(company_groups)}")
    print(f"CSR emails sent: {csr_success_count}/{len(csr_list)}")
    print("\nPROGRAM FINISHED - EXITING")

if __name__ == "__main__":
    main()

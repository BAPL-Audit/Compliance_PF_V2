"""
Compliance Document Extractor - Core Engine
Extracts data from PF Payment, PF ECR, ESIC, TDS challans.
"""
import re, os
from datetime import datetime
from typing import Optional, Dict, Any, List
from dataclasses import dataclass, asdict, field
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

MONTH_MAP = {
    'jan':'January','feb':'February','mar':'March','apr':'April',
    'may':'May','jun':'June','jul':'July','aug':'August',
    'sep':'September','oct':'October','nov':'November','dec':'December',
    'january':'January','february':'February','march':'March','april':'April',
    'june':'June','july':'July','august':'August','september':'September',
    'october':'October','november':'November','december':'December'
}
MONTH_NUM = {'january':1,'february':2,'march':3,'april':4,'may':5,'june':6,
             'july':7,'august':8,'september':9,'october':10,'november':11,'december':12}

def parse_amount(text):
    if not text: return None
    cleaned = re.sub(r'[₹,\s]', '', str(text))
    try: return float(cleaned)
    except: return None

def parse_period(text):
    if not text: return None
    text = text.strip()
    m = re.search(r'([A-Za-z]{3,})\s*[-/]?\s*(\d{4})', text)
    if m:
        mn = MONTH_MAP.get(m.group(1).lower())
        if mn: return f"{mn} {m.group(2)}"
    return None

def parse_date_str(text):
    """Parse various date formats to datetime object"""
    if not text: return None
    text = text.strip()
    # DD-MMM-YYYY
    m = re.search(r'(\d{1,2})-([A-Za-z]{3,})-(\d{4})', text)
    if m:
        d, mon, y = int(m.group(1)), m.group(2)[:3].lower(), int(m.group(3))
        mn = {'jan':1,'feb':2,'mar':3,'apr':4,'may':5,'jun':6,'jul':7,'aug':8,'sep':9,'oct':10,'nov':11,'dec':12}.get(mon)
        if mn: return datetime(y, mn, d)
    # DD-MM-YYYY or DD/MM/YYYY
    m = re.search(r'(\d{1,2})[-/](\d{1,2})[-/](\d{4})', text)
    if m:
        return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    return None

def fmt_date(dt):
    if not dt: return ''
    return dt.strftime('%d-%b-%Y')

def get_due_date(period_str):
    if not period_str: return None
    m = re.search(r'([A-Za-z]+)\s+(\d{4})', period_str)
    if not m: return None
    mn = MONTH_NUM.get(m.group(1).lower())
    if not mn: return None
    y = int(m.group(2))
    nm = mn + 1
    ny = y
    if nm > 12: nm, ny = 1, y + 1
    return datetime(ny, nm, 15)

def calc_delay(period_str, payment_date):
    due = get_due_date(period_str)
    if not due or not payment_date: return 'N/A', None, None
    diff = (payment_date - due).days
    if diff <= 0: return 'No', 0, due
    return 'Yes', diff, due

# --- EXTRACTORS ---

def extract_pf_receipt(text, filename):
    d = {'doc_type':'PF_RECEIPT','source_file':filename}
    def grab(pattern, key, grp=1):
        m = re.search(pattern, text, re.IGNORECASE)
        if m: d[key] = m.group(grp).strip()
    grab(r'Establishment Name\s*:\s*(.+?)(?:\n|$)', 'establishment_name')
    grab(r'Establishment ID\s*:\s*(\S+)', 'establishment_code')
    grab(r'TRRN\s*(?:No)?\s*:\s*(\S+)', 'trrn')
    grab(r'CRN\s*:\s*(\S+)', 'crn')
    grab(r'Wage Month\s*:\s*(\S+)', '_wage_raw')
    d['challan_period'] = parse_period(d.pop('_wage_raw',''))
    grab(r'Total Members\s*:\s*(\d+)', 'total_members')
    d['total_members'] = int(d['total_members']) if 'total_members' in d else None
    grab(r'Total Amount \(Rs\)\s*:\s*([\d,]+)', '_total')
    d['total_amount'] = parse_amount(d.pop('_total',''))
    for ac, key in [('1','ac1_epf'),('2','ac2_admin'),('10','ac10_eps'),('21','ac21_edli'),('22','ac22_edli_admin')]:
        grab(rf'Account-{ac} Amount \(Rs\)\s*:\s*([\d,]+)', f'_{key}')
        d[key] = parse_amount(d.pop(f'_{key}',''))
    # Payment date - try both old and new format
    m = re.search(r'Payment Date\s*:\s*(\S+)', text, re.IGNORECASE)
    if not m:
        m = re.search(r'Payment Confirmation Date\s*:?\s*(\S+)', text, re.IGNORECASE)
    d['payment_date'] = parse_date_str(m.group(1)) if m else None
    grab(r'Payment Confirmation Bank\s*:?\s*(.+?)(?:\n|$)', 'bank_name')
    # Delay
    delay_status, delay_days, due = calc_delay(d.get('challan_period'), d.get('payment_date'))
    d['due_date'] = due
    d['delay_status'] = delay_status
    d['delay_days'] = delay_days
    return d

def extract_ecr_challan(text, filename):
    d = {'doc_type':'ECR_CHALLAN','source_file':filename}
    # Establishment
    m = re.search(r'([A-Z][A-Z\d]{4}\d{10,})\s+(.+?)(?:\s+Dues|\s+Total|$)', text)
    if m:
        d['establishment_code'] = m.group(1).strip()
        d['establishment_name'] = m.group(2).strip()
    else:
        m2 = re.search(r'Establishment Code\s*&?\s*(\S+)', text, re.IGNORECASE)
        if m2: d['establishment_code'] = m2.group(1).strip()
        m3 = re.search(r'([A-Z][A-Z\s]+LIMITED)', text)
        if m3: d['establishment_name'] = m3.group(1).strip()
    m = re.search(r'TRRN:?\s*(\S+)', text)
    if m: d['trrn'] = m.group(1).strip()
    m = re.search(r'ECR Id\s*:?\s*(\S+)', text, re.IGNORECASE)
    if m: d['ecr_id'] = m.group(1).strip()
    # Wage month
    m = re.search(r'(?:wage month|WAGE MONTH)\s*:?\s*([A-Za-z]+\s+\d{4})', text, re.IGNORECASE)
    if m: d['challan_period'] = m.group(1).strip().title()
    else:
        m = re.search(r'(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})', text, re.IGNORECASE)
        if m: d['challan_period'] = f"{m.group(1).title()} {m.group(2)}"
    # Subscribers
    m = re.search(r'Total Subscribers\s*:\s*(\d+)', text, re.IGNORECASE)
    if m: d['total_subscribers'] = int(m.group(1))
    # Grand total
    m = re.search(r'Grand Total\s*:?\s*.*?(\d[\d,]+)', text)
    if m: d['grand_total'] = parse_amount(m.group(1))
    # Account amounts from table rows
    # We look for rows like "2 Employer's Share Of 55,816 0 99,373 5,965 0 161,154"
    # and "3 Employee's Share Of 1,55,189 0 0 0 0 155,189"
    # The structure is: SNo Particulars A/C.01 A/C.02 A/C.10 A/C.21 A/C.22 Total

    # Employee share (A/C 01)
    m = re.search(r"Employee.s?\s+Share\s+Of\s+([\d,]+)", text, re.IGNORECASE)
    if m: d['ac1_employee_share'] = parse_amount(m.group(1))

    # Employer shares for different accounts
    # Search for the "Employer's Share Of" line and split the values
    m_emp = re.search(r"Employer.s?\s+Share\s+Of\s+([\d,.\s]+?)(?:\n|$)", text, re.IGNORECASE)
    if m_emp:
        vals = m_emp.group(1).split()
        if len(vals) >= 5:
            d['ac1_employer_share'] = parse_amount(vals[0])
            d['ac2_employer_share'] = parse_amount(vals[1])
            d['ac10_employer_share'] = parse_amount(vals[2])
            d['ac21_employer_share'] = parse_amount(vals[3])
            d['ac22_employer_share'] = parse_amount(vals[4])

    # Admin charges (A/C 02)
    # Look for the line containing "Administration Charges" and find all number-like strings
    m_line = re.search(r"Administration Charges.*", text, re.IGNORECASE)
    if m_line:
        line_text = m_line.group(0)
        # Find all sequences of digits and commas
        amounts = re.findall(r"[\d,]+", line_text)
        if amounts:
            # The total is typically the last numerical value on the line
            d['ac2_admin'] = parse_amount(amounts[-1])

    # Generated on date
    m = re.search(r'Generated On\s*:?\s*(\d{1,2}[-/][A-Za-z]{3,}[-/]\d{4}|\d{1,2}[-/]\d{1,2}[-/]\d{4})', text, re.IGNORECASE)
    if m: d['generated_date'] = parse_date_str(m.group(1))
    else:
        m = re.search(r'on\s+(\d{1,2}-[A-Z]{3}-\d{4})', text)
        if m: d['generated_date'] = parse_date_str(m.group(1))
    return d

def extract_esic_ecr(text, filename):
    d = {'doc_type':'ESIC_ECR','source_file':filename}

    # Extract Employer Code and Wage Month
    # Example: Contribution History Of 53000406900000606 for Apr2025
    m = re.search(r'Contribution History Of\s*(\d+)\s*for\s*([A-Za-z]{3}\d{4})', text)
    if m:
        d['employer_code'] = m.group(1).strip()
        wage_month_raw = m.group(2).strip()
        # Normalize Apr2025 -> April 2025
        m_norm = re.search(r'([A-Za-z]{3})(\d{4})', wage_month_raw)
        if m_norm:
            mon_short = m_norm.group(1).lower()
            year = m_norm.group(2)
            full_mon = MONTH_MAP.get(mon_short)
            if full_mon:
                d['wage_month'] = f"{full_mon} {year}"
            else:
                d['wage_month'] = wage_month_raw
        else:
            d['wage_month'] = wage_month_raw
    else:
        m = re.search(r'(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})', text, re.IGNORECASE)
        if m: d['wage_month'] = f"{m.group(1).title()} {m.group(2)}"
    # Total IP Contribution Total Employer Contribution Total Contribution Total Government Contribution Total Monthly Wages
    # 3820.00 16484.00 20304.00 0.00 507189.00
    lines = text.split('\n')
    for i, line in enumerate(lines):
        if 'Total IP Contribution' in line:
            if i + 1 < len(lines):
                vals = lines[i+1].split()
                if len(vals) >= 5:
                    d['total_ip_contribution'] = parse_amount(vals[0])
                    d['total_employer_contribution'] = parse_amount(vals[1])
                    d['total_contribution'] = parse_amount(vals[2])
                    d['total_gov_contribution'] = parse_amount(vals[3])
                    d['total_monthly_wages'] = parse_amount(vals[4])
            break

    # Count employees
    # Employees are listed with SNo. 1, 2, 3...
    # Based on the sample, each employee entry starts with:
    # "1 - 5346378638 RAJANIKANTH S J"
    # We count lines that start with a number followed by " - " and an IP number.
    employee_matches = re.findall(r'^\d+\s+-\s+\d+', text, re.MULTILINE)
    d['total_employees'] = len(employee_matches)

    return d

def extract_esic(text, filename):
    d = {'doc_type':'ESIC','source_file':filename}
    def grab(pattern, key, grp=1):
        m = re.search(pattern, text, re.IGNORECASE)
        if m: d[key] = m.group(grp).strip()
    grab(r"Employer's Code No\.?:\s*(\S+)", 'employer_code')
    grab(r"Employer's Name:\s*(.+?)(?:\n|$)", 'employer_name')
    grab(r'Challan Period:\s*(\S+)', '_period_raw')
    d['challan_period'] = parse_period(d.pop('_period_raw',''))
    grab(r'Challan Number\s*:\s*(\S+)', 'challan_number')
    grab(r'Amount Paid:\s*([\d,.]+)', '_amt')
    d['amount_paid'] = parse_amount(d.pop('_amt',''))
    grab(r'Transaction Number:\s*(\S+)', 'transaction_number')
    # Challan Submitted Date (DD-MM-YYYY HH:MM:SS)
    m = re.search(r'Challan Submitted Date\s+(\d{1,2}-\d{1,2}-\d{4})', text, re.IGNORECASE)
    if m: d['payment_date'] = parse_date_str(m.group(1))
    # Delay
    delay_status, delay_days, due = calc_delay(d.get('challan_period'), d.get('payment_date'))
    d['due_date'] = due
    d['delay_status'] = delay_status
    d['delay_days'] = delay_days
    return d

def extract_tds(text, filename):
    d = {'doc_type':'TDS','source_file':filename}
    def grab(pattern, key, grp=1):
        m = re.search(pattern, text, re.IGNORECASE)
        if m: d[key] = m.group(grp).strip()
    grab(r'TAN\s*:\s*(\S+)', 'tan')
    grab(r'Name\s*:\s*(.+?)(?:\n|$)', 'name')
    grab(r'Assessment Year\s*:\s*(\S+)', 'assessment_year')
    grab(r'Financial Year\s*:\s*(\S+)', 'financial_year')
    grab(r'Nature of Payment\s*:\s*(\S+)', 'nature_of_payment')
    grab(r'Amount \(in Rs\.\)\s*:\s*[₹]?\s*([\d,.]+)', '_amt')
    d['total_amount'] = parse_amount(d.pop('_amt',''))
    grab(r'CIN\s*:\s*(\S+)', 'cin')
    grab(r'Bank Name\s*:\s*(.+?)(?:\n|$)', 'bank_name')
    grab(r'Bank Reference Number\s*:\s*(\S+)', 'bank_ref')
    grab(r'BSR code\s*:\s*(\S+)', 'bsr_code')
    grab(r'Challan No\s*:\s*(\S+)', 'challan_no')
    m = re.search(r'Date of Deposit\s*:\s*(\S+)', text, re.IGNORECASE)
    if m: d['deposit_date'] = parse_date_str(m.group(1))
    # Tax breakup
    for label, key in [('Tax','tax'),('Surcharge','surcharge'),('Cess','cess'),
                       ('Interest','interest'),('Penalty','penalty'),('Fee under section 234E','fee_234e')]:
        m = re.search(rf'{label}\s*[₹]?\s*([\d,.]+)', text)
        if m: d[key] = parse_amount(m.group(1))
    return d

# --- MAIN EXTRACT ---

def extract_pdf(pdf_path):
    filename = os.path.basename(pdf_path)
    with pdfplumber.open(pdf_path) as pdf:
        text = ""
        for page in pdf.pages:
            text += (page.extract_text() or "") + "\n"
    if not text.strip():
        raise ValueError("Could not extract text from PDF")
    tl = text.lower()
    # Detect type — ECR must come first since provisional challans can also contain PF receipt text
    if 'combined challan' in tl or 'provisional challan' in tl or 'ecr id' in tl:
        return extract_ecr_challan(text, filename)
    if 'contribution history of' in tl and 'total ip contribution' in tl:
        return extract_esic_ecr(text, filename)
    if ('payment confirmation receipt' in tl or 'payment confirmed' in tl) and ('wage month' in tl or 'account-1' in tl):
        return extract_pf_receipt(text, filename)
    if 'esic' in tl or "employer's code no" in tl:
        return extract_esic(text, filename)
    if 'income tax department' in tl or 'itns' in tl:
        return extract_tds(text, filename)
    # Fallback by filename
    fn = filename.lower()
    if 'paymentreceipt' in fn or 'payment' in fn and 'pf' in fn:
        return extract_pf_receipt(text, filename)
    if 'ecr' in fn:
        return extract_ecr_challan(text, filename)
    if 'esic' in fn:
        return extract_esic(text, filename)
    if any(x in fn for x in ['tds','92b','94a','94c','94j','94q','ce']):
        return extract_tds(text, filename)
    raise ValueError(f"Could not identify document type for {filename}")

# --- EXCEL GENERATOR ---

def _style_header(ws, headers, color='1A4B3E'):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(bold=True, color='FFFFFF', size=10, name='Calibri')
        c.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = Border(bottom=Side(style='medium'), right=Side(style='thin'))

def _set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

def _add_row(ws, row_idx, values):
    border = Border(bottom=Side(style='thin'), right=Side(style='thin'))
    for col, v in enumerate(values, 1):
        c = ws.cell(row=row_idx, column=col, value=v)
        c.border = border
        c.alignment = Alignment(horizontal='center' if col <= 2 else 'left', vertical='center')
        c.font = Font(name='Calibri', size=10)
    # Color delay column
    for col, v in enumerate(values, 1):
        if v == 'Yes':
            ws.cell(row=row_idx, column=col).fill = PatternFill(start_color='FFCCCC', fill_type='solid')
        elif v == 'No' and col > 5:
            ws.cell(row=row_idx, column=col).fill = PatternFill(start_color='C6EFCE', fill_type='solid')

def fa(val):
    """Format amount"""
    if val is None: return ''
    return f"₹ {int(val):,}"

def generate_excel(records, output_path):
    wb = Workbook()
    # Group by type
    pf_recs = [r for r in records if r['doc_type']=='PF_RECEIPT']
    ecr_recs = [r for r in records if r['doc_type']=='ECR_CHALLAN']
    esic_recs = [r for r in records if r['doc_type']=='ESIC']
    tds_recs = [r for r in records if r['doc_type']=='TDS']

    # --- PF PAYMENT SHEET ---
    if pf_recs:
        ws = wb.active
        ws.title = "PF Payment"
        headers = ['Sr.','Establishment Name','Estb. Code','Wage Month','Total Members',
                    'Total Amount','EPF Contribution (Employee + Employer share)','EPF Admin Charges','EPS (Employee Pension Scheme)','EDLI (Employee Deposit Linked Insurance)','EDLI Admin Charges',
                    'Payment Date','Due Date','Delay?','Delay Days','TRRN','CRN','Bank','Source File']
        _style_header(ws, headers, '1A3A6B')
        for i, r in enumerate(pf_recs, 2):
            _add_row(ws, i, [
                i-1, r.get('establishment_name',''), r.get('establishment_code',''),
                r.get('challan_period',''), r.get('total_members',''),
                fa(r.get('total_amount')), fa(r.get('ac1_epf')), fa(r.get('ac2_admin')),
                fa(r.get('ac10_eps')), fa(r.get('ac21_edli')), fa(r.get('ac22_edli_admin')),
                fmt_date(r.get('payment_date')), fmt_date(r.get('due_date')),
                r.get('delay_status',''), r.get('delay_days','') if r.get('delay_days') else '',
                r.get('trrn',''), r.get('crn',''), r.get('bank_name',''), r.get('source_file','')
            ])
        _set_widths(ws, [5,28,20,14,10,14,14,14,14,14,14,14,14,8,8,18,18,20,25])
    else:
        wb.active.title = "PF Payment"

    # --- ECR CHALLAN SHEET ---
    ws2 = wb.create_sheet("PF ECR Challan")
    if ecr_recs:
        # Matching logic with PF payments
        pf_pay_recs = [r for r in records if r['doc_type']=='PF_RECEIPT']
        for ecr in ecr_recs:
            ecr_period = ecr.get('challan_period')
            ecr_amt = ecr.get('grand_total')

            # Try to find a matching payment
            match = None
            for pay in pf_pay_recs:
                if pay.get('challan_period') == ecr_period:
                    pay_amt = pay.get('total_amount')
                    # Match if amounts are very close (within 1% or small fixed amount)
                    if ecr_amt and pay_amt:
                        diff = abs(ecr_amt - pay_amt)
                        if diff < 10 or (ecr_amt != 0 and diff / ecr_amt < 0.01):
                            match = pay
                            break

            if match:
                ecr['payment_date'] = match.get('payment_date')
                # Use existing calc_delay and get_due_date
                delay_status, delay_days, due = calc_delay(ecr_period, ecr['payment_date'])
                ecr['due_date'] = due
                ecr['delay_status'] = delay_status
                ecr['delay_days'] = delay_days
            else:
                # Still compute due date based on wage month even if no payment found
                due = get_due_date(ecr_period)
                ecr['due_date'] = due
                ecr['payment_date'] = None
                ecr['delay_status'] = 'N/A'
                ecr['delay_days'] = None

        headers = ['Sr.','Establishment Name','Estb. Code','Wage Month','Subscribers',
                    'Grand Total','Employee Contribution (A/C-1)','Employer Contribution (A/C-1)','Employer Contribution (A/C-10)','Employer Contribution (A/C-21)','EPF Admin Charges (A/C-2)',
                    'Total Employer Share','Due Date','Payment Date','Delay?','Delay Days','TRRN','ECR ID','Generated Date','Source File']
        _style_header(ws2, headers, '1A5A3A')
        for i, r in enumerate(ecr_recs, 2):
            employer_total = (r.get('ac1_employer_share') or 0) + (r.get('ac10_employer_share') or 0) + (r.get('ac21_employer_share') or 0)
            _add_row(ws2, i, [
                i-1, r.get('establishment_name',''), r.get('establishment_code',''),
                r.get('challan_period',''), r.get('total_subscribers',''),
                fa(r.get('grand_total')), fa(r.get('ac1_employee_share')), fa(r.get('ac1_employer_share')),
                fa(r.get('ac10_employer_share')), fa(r.get('ac21_employer_share')),
                fa(r.get('ac2_admin')), fa(employer_total),
                fmt_date(r.get('due_date')), fmt_date(r.get('payment_date')),
                r.get('delay_status',''), r.get('delay_days','') if r.get('delay_days') else '',
                r.get('trrn',''), r.get('ecr_id',''),
                fmt_date(r.get('generated_date')), r.get('source_file','')
            ])
        _set_widths(ws2, [5,28,20,14,10,14,20,20,20,20,20,20,14,14,8,8,18,14,14,25])

    # --- ESIC SHEET ---
    ws3 = wb.create_sheet("ESIC Payment")
    if esic_recs:
        headers = ['Sr.','Employer Name','Employer Code','Challan Period','Amount Paid',
                    'Payment Date','Due Date','Delay?','Delay Days',
                    'Challan No','Transaction No','Source File']
        _style_header(ws3, headers, '4A1A6B')
        for i, r in enumerate(esic_recs, 2):
            _add_row(ws3, i, [
                i-1, r.get('employer_name',''), r.get('employer_code',''),
                r.get('challan_period',''), fa(r.get('amount_paid')),
                fmt_date(r.get('payment_date')), fmt_date(r.get('due_date')),
                r.get('delay_status',''), r.get('delay_days','') if r.get('delay_days') else '',
                r.get('challan_number',''), r.get('transaction_number',''), r.get('source_file','')
            ])
        _set_widths(ws3, [5,28,22,14,14,14,14,8,8,18,16,25])

    # --- ESIC ECR SHEET ---
    ws_ecr_esic = wb.create_sheet("ESIC ECR")
    esic_ecr_recs = [r for r in records if r['doc_type']=='ESIC_ECR']
    if esic_ecr_recs:
        # Matching logic with ESIC payments
        esic_pay_recs = [r for r in records if r['doc_type']=='ESIC']
        for ecr in esic_ecr_recs:
            ecr_period = ecr.get('wage_month')
            ecr_amt = ecr.get('total_contribution')

            # Try to find a matching payment
            match = None
            for pay in esic_pay_recs:
                if pay.get('challan_period') == ecr_period:
                    pay_amt = pay.get('amount_paid')
                    # Match if amounts are very close (within 1% or small fixed amount)
                    if ecr_amt and pay_amt:
                        diff = abs(ecr_amt - pay_amt)
                        if diff < 10 or (ecr_amt != 0 and diff / ecr_amt < 0.01):
                            match = pay
                            break

            if match:
                ecr['payment_date'] = match.get('payment_date')
                # Use existing calc_delay and get_due_date
                delay_status, delay_days, due = calc_delay(ecr_period, ecr['payment_date'])
                ecr['due_date'] = due
                ecr['delay_status'] = delay_status
                ecr['delay_days'] = delay_days
            else:
                # Still compute due date based on wage month even if no payment found
                due = get_due_date(ecr_period)
                ecr['due_date'] = due
                ecr['payment_date'] = None
                ecr['delay_status'] = 'N/A'
                ecr['delay_days'] = None

        headers = ['Sr.', 'Employer Code', 'Wage Month', 'Total Employees', 'Employee Contribution',
                    'Employer Contribution', 'Total Contribution', 'Govt Contribution', 'Total Wages',
                    'Due Date', 'Payment Date', 'Delay?', 'Delay Days', 'Source File']
        _style_header(ws_ecr_esic, headers, '4B1A6B')
        for i, r in enumerate(esic_ecr_recs, 2):
            _add_row(ws_ecr_esic, i, [
                i-1, r.get('employer_code',''), r.get('wage_month',''),
                r.get('total_employees',''), fa(r.get('total_ip_contribution')),
                fa(r.get('total_employer_contribution')), fa(r.get('total_contribution')),
                fa(r.get('total_gov_contribution')), fa(r.get('total_monthly_wages')),
                fmt_date(r.get('due_date')), fmt_date(r.get('payment_date')),
                r.get('delay_status',''), r.get('delay_days','') if r.get('delay_days') else '',
                r.get('source_file','')
            ])
        _set_widths(ws_ecr_esic, [5, 22, 14, 14, 16, 16, 16, 16, 16, 14, 14, 8, 8, 25])

    # --- TDS SHEET ---
    ws4 = wb.create_sheet("TDS Challan")
    if tds_recs:
        headers = ['Sr.','Name','TAN','AY','FY','Nature of Payment','Total Amount',
                    'Tax','Surcharge','Cess','Interest','Penalty','Fee u/s 234E',
                    'Date of Deposit','CIN','BSR Code','Challan No','Bank Ref','Bank','Source File']
        _style_header(ws4, headers, '6B3A1A')
        for i, r in enumerate(tds_recs, 2):
            _add_row(ws4, i, [
                i-1, r.get('name',''), r.get('tan',''),
                r.get('assessment_year',''), r.get('financial_year',''),
                r.get('nature_of_payment',''), fa(r.get('total_amount')),
                fa(r.get('tax')), fa(r.get('surcharge')), fa(r.get('cess')),
                fa(r.get('interest')), fa(r.get('penalty')), fa(r.get('fee_234e')),
                fmt_date(r.get('deposit_date')), r.get('cin',''), r.get('bsr_code',''),
                r.get('challan_no',''), r.get('bank_ref',''), r.get('bank_name',''), r.get('source_file','')
            ])
        _set_widths(ws4, [5,28,14,10,10,12,14,12,10,10,10,10,12,14,22,10,10,14,20,25])

    # --- SUMMARY SHEET ---
    ws5 = wb.create_sheet("Summary")
    ws5['A1'] = 'Compliance Document Extract — Summary'
    ws5['A1'].font = Font(bold=True, size=14, name='Calibri')
    ws5['A3'] = 'Generated:'
    ws5['B3'] = datetime.now().strftime('%d-%b-%Y %H:%M')
    ws5['A4'] = 'Total Records:'
    ws5['B4'] = len(records)
    row = 6
    types = [('PF Payment',pf_recs),('PF ECR',ecr_recs),('ESIC',esic_recs),('TDS',tds_recs)]
    ws5.cell(row=row, column=1, value='Type').font = Font(bold=True)
    ws5.cell(row=row, column=2, value='Count').font = Font(bold=True)
    ws5.cell(row=row, column=3, value='Total Amount').font = Font(bold=True)
    row += 1
    for label, recs in types:
        ws5.cell(row=row, column=1, value=label)
        ws5.cell(row=row, column=2, value=len(recs))
        total = sum(r.get('total_amount') or r.get('amount_paid') or r.get('grand_total') or 0 for r in recs)
        ws5.cell(row=row, column=3, value=fa(total))
        row += 1
    # Delay summary
    row += 1
    delayed = sum(1 for r in records if r.get('delay_status')=='Yes')
    ontime = sum(1 for r in records if r.get('delay_status')=='No')
    ws5.cell(row=row, column=1, value='On-Time Payments:')
    ws5.cell(row=row, column=2, value=ontime)
    row += 1
    ws5.cell(row=row, column=1, value='Late Payments:')
    ws5.cell(row=row, column=2, value=delayed)
    ws5.column_dimensions['A'].width = 22
    ws5.column_dimensions['B'].width = 12
    ws5.column_dimensions['C'].width = 18

    # Remove empty default sheet if needed
    if not pf_recs and 'PF Payment' in wb.sheetnames:
        sheet = wb['PF Payment']
        if sheet.max_row <= 1:
            wb.remove(sheet)

    wb.save(output_path)

def process_pdfs(pdf_paths, output_path):
    results, errors = [], []
    for p in pdf_paths:
        try:
            data = extract_pdf(p)
            results.append(data)
        except Exception as e:
            errors.append({'file': os.path.basename(p), 'error': str(e)})
    if results:
        generate_excel(results, output_path)
    return {'total':len(pdf_paths),'successful':len(results),'failed':len(errors),
            'output_file':output_path,'errors':errors,'results':results}

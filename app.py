import os
import json
import pandas as pd
import zipfile
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from flask import Flask, render_template, request, send_file, redirect, url_for, flash
from werkzeug.utils import secure_filename
from io import BytesIO
from datetime import datetime

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'gst-report-secret-key')
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'outputs'

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

# ─── State Code Mapping ──────────────────────────────────────────
STATE_NAME_TO_CODE = {
    'ANDAMAN AND NICOBAR ISLANDS': '35', 'ANDHRA PRADESH': '37', 'ARUNACHAL PRADESH': '12',
    'ASSAM': '18', 'BIHAR': '10', 'CHANDIGARH': '04', 'CHHATTISGARH': '22',
    'DADRA AND NAGAR HAVELI AND DAMAN AND DIU': '26', 'DELHI': '07', 'GOA': '30',
    'GUJARAT': '24', 'HARYANA': '06', 'HIMACHAL PRADESH': '02', 'JAMMU AND KASHMIR': '01',
    'JHARKHAND': '20', 'KARNATAKA': '29', 'KERALA': '32', 'LADAKH': '38',
    'LAKSHADWEEP': '31', 'MADHYA PRADESH': '23', 'MAHARASHTRA': '27', 'MANIPUR': '14',
    'MEGHALAYA': '17', 'MIZORAM': '15', 'NAGALAND': '13', 'ODISHA': '21',
    'PUDUCHERRY': '34', 'PUNJAB': '03', 'RAJASTHAN': '08', 'SIKKIM': '11',
    'TAMIL NADU': '33', 'TELANGANA': '36', 'TRIPURA': '16', 'UTTAR PRADESH': '09',
    'UTTARAKHAND': '05', 'WEST BENGAL': '19'
}

CODE_TO_STATE_NAME = {v: k for k, v in STATE_NAME_TO_CODE.items()}

STATE_ALIASES = {
    'CHATTISGARH': 'CHHATTISGARH',
    'ORISSA': 'ODISHA',
    'PONDICHERRY': 'PUDUCHERRY',
}

def get_state_code(state_name):
    name = str(state_name).strip().upper()
    name = STATE_ALIASES.get(name, name)
    return STATE_NAME_TO_CODE.get(name, '96')

def get_seller_state_code(gstin):
    if gstin and len(gstin) >= 2 and gstin[:2].isdigit():
        return gstin[:2]
    return None

def format_pos(state_name):
    """Format Place of Supply as '33-TAMIL NADU' for GST portal"""
    name = str(state_name).strip().upper()
    name = STATE_ALIASES.get(name, name)
    code = get_state_code(name)
    official_name = CODE_TO_STATE_NAME.get(code, name)
    return f"{code}-{official_name}"

def get_uqc(hsn_code):
    """Determine UQC based on HSN code"""
    hsn_str = str(hsn_code).strip()
    if hsn_str.startswith('99'):
        return 'OTH-OTHERS'
    return 'NOS-NUMBER'

# ─── Platform Detection ───────────────────────────────────────────
def detect_platform(df):
    cols = [c.strip().lower().replace(' ', '_') for c in df.columns]
    col_set = set(cols)

    amazon_markers = {'order-id', 'asin', 'item-price', 'item-tax'}
    amazon_markers2 = {'order_id', 'asin', 'item_price', 'item_tax'}
    meesho_markers = {'order_id', 'sku', 'selling_price', 'taxable_value', 'cgst', 'sgst', 'igst'}
    meesho_markers2 = {'order_id', 'product_name', 'quantity', 'selling_price', 'tax_rate'}
    custom_markers = {'identifier', 'sup_name', 'gstin', 'hsn_code', 'total_taxable_sale_value'}

    if amazon_markers.issubset(col_set) or amazon_markers2.issubset(col_set):
        return 'amazon'
    if meesho_markers.issubset(col_set) or meesho_markers2.issubset(col_set):
        return 'meesho'
    if custom_markers.issubset(col_set):
        return 'custom'
    return 'generic'

# ─── Amazon Parser ────────────────────────────────────────────────
def parse_amazon(df):
    df.columns = [c.strip().lower().replace(' ', '_') for c in df.columns]
    col_map = {
        'order-id': 'order_id', 'order_item-id': 'order_item_id',
        'product-name': 'product_name', 'quantity': 'quantity',
        'item-price': 'item_price', 'item-tax': 'item_tax',
        'shipping-price': 'shipping_price', 'shipping-tax': 'shipping_tax',
        'ship-state': 'ship_state', 'tax_rate': 'tax_rate', 'hsn_code': 'hsn_code',
    }
    for orig, target in col_map.items():
        if orig in df.columns and target not in df.columns:
            df[target] = df[orig]

    for col in ['item_price', 'item_tax', 'shipping_price', 'shipping_tax']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col].astype(str).str.replace('[₹,$,]', '', regex=True), errors='coerce').fillna(0)

    if 'quantity' in df.columns:
        df['quantity'] = pd.to_numeric(df['quantity'], errors='coerce').fillna(1).astype(int)
    if 'tax_rate' not in df.columns:
        df['tax_rate'] = 18.0
    if 'ship_state' not in df.columns:
        df['ship_state'] = 'UNKNOWN'
    df['ship_state'] = df['ship_state'].str.strip().str.upper()
    df['item_price'] = df['item_price'].abs()
    df['item_tax'] = df['item_tax'].abs()
    df['taxable_value'] = df['item_price']
    df['total_invoice_value'] = df['item_price'] + df['item_tax']
    if 'hsn_code' not in df.columns:
        df['hsn_code'] = '9999'
    if 'order_id' not in df.columns:
        df['order_id'] = range(1, len(df) + 1)
    return df

# ─── Meesho Parser ────────────────────────────────────────────────
def parse_meesho(df):
    df.columns = [c.strip().lower().replace(' ', '_') for c in df.columns]
    col_map = {
        'order_id': 'order_id', 'orderid': 'order_id',
        'product_name': 'product_name', 'catalog_name': 'product_name',
        'sku': 'sku', 'quantity': 'quantity', 'qty': 'quantity',
        'selling_price': 'selling_price', 'taxable_value': 'taxable_value',
        'taxable_amount': 'taxable_value', 'tax_rate': 'tax_rate', 'gst_rate': 'tax_rate',
        'cgst': 'cgst', 'cgst_amount': 'cgst', 'sgst': 'sgst', 'sgst_amount': 'sgst',
        'igst': 'igst', 'igst_amount': 'igst', 'total_tax': 'total_tax',
        'shipping_state': 'ship_state', 'buyer_state': 'ship_state', 'state': 'ship_state',
        'hsn_code': 'hsn_code', 'hsn': 'hsn_code',
    }
    for orig, target in col_map.items():
        if orig in df.columns and target not in df.columns:
            df[target] = df[orig]
    for col in ['selling_price', 'taxable_value', 'cgst', 'sgst', 'igst', 'total_tax', 'tax_rate', 'quantity']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col].astype(str).str.replace('[₹,$,]', '', regex=True), errors='coerce').fillna(0)
    if 'quantity' in df.columns:
        df['quantity'] = df['quantity'].fillna(1).astype(int)
    if 'tax_rate' not in df.columns:
        df['tax_rate'] = 18.0
    if 'ship_state' not in df.columns:
        df['ship_state'] = 'UNKNOWN'
    df['ship_state'] = df['ship_state'].str.strip().str.upper()
    if 'taxable_value' not in df.columns:
        df['taxable_value'] = df['selling_price']
    if 'total_tax' not in df.columns:
        df['total_tax'] = df['cgst'] + df['sgst'] + df['igst']
    df['item_price'] = df['taxable_value']
    df['item_tax'] = df['total_tax']
    df['total_invoice_value'] = df['taxable_value'] + df['total_tax']
    if 'hsn_code' not in df.columns:
        df['hsn_code'] = '9999'
    if 'order_id' not in df.columns:
        df['order_id'] = range(1, len(df) + 1)
    return df

# ─── Custom / Generic Parser ──────────────────────────────────────
def parse_custom(df):
    df.columns = [c.strip().lower().replace(' ', '_') for c in df.columns]
    col_map = {
        'identifier': 'order_id', 'sub_order_num': 'order_id',
        'sup_name': 'seller_name', 'gstin': 'seller_gstin',
        'hsn_code': 'hsn_code', 'total_taxable_sale_value': 'taxable_value',
        'tax_amount': 'item_tax', 'total_invoice_value': 'total_invoice_value',
        'end_customer_state_new': 'ship_state', 'gst_rate': 'tax_rate',
        'quantity': 'quantity', 'eco_tcs_gstin': 'tcs_gstin', 'order_date': 'order_date',
    }
    for orig, target in col_map.items():
        if orig in df.columns and target not in df.columns:
            df[target] = df[orig]
    for col in ['taxable_value', 'item_tax', 'total_invoice_value', 'tax_rate', 'quantity']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col].astype(str).str.replace('[₹,$,]', '', regex=True), errors='coerce').fillna(0)
    if 'quantity' not in df.columns:
        df['quantity'] = 1
    if 'tax_rate' not in df.columns:
        df['tax_rate'] = 5.0
    if 'ship_state' not in df.columns:
        df['ship_state'] = 'UNKNOWN'
    df['ship_state'] = df['ship_state'].str.strip().str.upper()
    df['item_price'] = df['taxable_value']
    if 'order_id' not in df.columns:
        df['order_id'] = range(1, len(df) + 1)
    if 'tcs_gstin' not in df.columns:
        df['tcs_gstin'] = ''
    return df

# ─── GST Report Generators ───────────────────────────────────────

def generate_b2c_others(df, seller_gstin=''):
    """
    Table 7 - B2C Others with tax breakdown
    Place of Supply | Rate | Taxable Value | IGST | CGST | SGST | Cess Amount
    """
    seller_state_code = get_seller_state_code(seller_gstin)

    b2c = df[df['total_invoice_value'] <= 250000].copy()
    if b2c.empty:
        b2c = df.copy()

    b2c['pos_code'] = b2c['ship_state'].apply(get_state_code)

    if seller_state_code:
        b2c['is_interstate'] = b2c['pos_code'] != seller_state_code
    else:
        b2c['is_interstate'] = True

    b2c['tax_rounded'] = b2c['item_tax'].apply(lambda x: round(x, 2))

    def calc_cgst_per_row(row):
        if row['pos_code'] == seller_state_code:
            return round(row['item_tax'] / 2, 2)
        return 0.00

    b2c['cgst_per_row'] = b2c.apply(calc_cgst_per_row, axis=1)
    b2c['sgst_per_row'] = b2c['cgst_per_row']

    result = b2c.groupby(['ship_state', 'pos_code', 'tax_rate']).agg({
        'taxable_value': 'sum',
        'tax_rounded': 'sum',
        'cgst_per_row': 'sum',
        'sgst_per_row': 'sum',
        'order_id': 'count'
    }).reset_index()

    result['Place of Supply'] = result['ship_state'].apply(format_pos)
    result['Rate'] = result['tax_rate']
    result['Taxable Value'] = result['taxable_value'].round(2)

    if seller_state_code:
        result['IGST Amount'] = result.apply(
            lambda r: r['tax_rounded'] if r['pos_code'] != seller_state_code else 0.00, axis=1
        )
        result['CGST Amount'] = result['cgst_per_row']
        result['SGST/UTGST Amount'] = result['sgst_per_row']
    else:
        result['IGST Amount'] = result['tax_rounded']
        result['CGST Amount'] = 0.00
        result['SGST/UTGST Amount'] = 0.00

    result['Cess Amount'] = 0.00
    result['Supply Type'] = result.apply(
        lambda r: 'Inter-State' if r['pos_code'] != seller_state_code else 'Intra-State', axis=1
    ) if seller_state_code else 'Inter-State'

    result = result[['Place of Supply', 'Rate', 'Taxable Value', 'IGST Amount',
                      'CGST Amount', 'SGST/UTGST Amount', 'Cess Amount', 'Supply Type']]
    return result.sort_values(['Place of Supply', 'Rate']).reset_index(drop=True)


def generate_b2c_large(df, seller_gstin=''):
    """
    Table 5 - B2C Large (Inter-State, invoice > 2.5L)
    GST Portal Offline Format:
    GSTIN/URP | Number of Invoices | Place of Supply | Supply Type | Rate | Taxable Value | Cess Amount
    """
    large = df[df['total_invoice_value'] > 250000].copy()

    if large.empty:
        return pd.DataFrame(columns=[
            'GSTIN/URP', 'Number of Invoices', 'Place of Supply',
            'Supply Type', 'Rate', 'Taxable Value', 'Cess Amount'
        ])

    large['pos_code'] = large['ship_state'].apply(get_state_code)

    result = large.groupby(['ship_state', 'pos_code', 'tax_rate']).agg({
        'taxable_value': 'sum',
        'item_tax': 'sum',
        'order_id': 'count'
    }).reset_index()

    result['GSTIN/URP'] = large['tcs_gstin'].iloc[0] if 'tcs_gstin' in large.columns and large['tcs_gstin'].iloc[0] else ''
    result['Number of Invoices'] = result['order_id']
    result['Place of Supply'] = result['ship_state'].apply(format_pos)
    result['Supply Type'] = 'OE'
    result['Rate'] = result['tax_rate']
    result['Taxable Value'] = result['taxable_value'].round(2)
    result['Cess Amount'] = 0.00

    result = result[['GSTIN/URP', 'Number of Invoices', 'Place of Supply',
                      'Supply Type', 'Rate', 'Taxable Value', 'Cess Amount']]
    return result.sort_values(['Place of Supply', 'Rate']).reset_index(drop=True)


def generate_hsn_b2c(df, seller_gstin=''):
    """
    Table 12 - HSN Summary for B2C supplies (single row per HSN code)
    """
    seller_state_code = get_seller_state_code(seller_gstin)

    df = df.copy()
    df['pos_code'] = df['ship_state'].apply(get_state_code)
    if seller_state_code:
        df['is_interstate'] = df['pos_code'] != seller_state_code
    else:
        df['is_interstate'] = True

    df['tax_rounded'] = df['item_tax'].apply(lambda x: round(x, 2))

    hsn = df.groupby(['hsn_code', 'tax_rate']).agg({
        'taxable_value': 'sum',
        'tax_rounded': 'sum',
        'order_id': 'count'
    }).reset_index()

    hsn['HSN Code'] = hsn['hsn_code'].astype(str).str.strip()
    hsn['UQC'] = hsn['hsn_code'].apply(get_uqc)
    hsn['Total Quantity'] = hsn['order_id'].astype(int)
    hsn['Taxable Value'] = hsn['taxable_value'].round(2)

    def calc_tax_split(grp):
        inter_tax = grp[grp['is_interstate']]['tax_rounded'].sum()
        intra_rows = grp[~grp['is_interstate']]
        cgst = intra_rows['item_tax'].apply(lambda x: round(x / 2, 2)).sum()
        return round(inter_tax, 2), round(cgst, 2), round(cgst, 2)

    tax_splits = df.groupby(['hsn_code', 'tax_rate']).apply(calc_tax_split, include_groups=False).reset_index()
    tax_splits[['igst', 'cgst', 'sgst']] = pd.DataFrame(tax_splits[0].tolist(), index=tax_splits.index)
    hsn = hsn.merge(tax_splits[['hsn_code', 'tax_rate', 'igst', 'cgst', 'sgst']], on=['hsn_code', 'tax_rate'], how='left')

    hsn['Total Value'] = (hsn['Taxable Value'] + hsn['igst'] + hsn['cgst'] + hsn['sgst']).round(2)
    hsn['Rate'] = hsn['tax_rate']
    hsn['IGST Amount'] = hsn['igst'].fillna(0.00)
    hsn['CGST Amount'] = hsn['cgst'].fillna(0.00)
    hsn['SGST/UTGST Amount'] = hsn['sgst'].fillna(0.00)
    hsn['Cess Amount'] = 0.00

    has_inter = df.groupby(['hsn_code', 'tax_rate'])['is_interstate'].any().reset_index()
    has_inter.columns = ['hsn_code', 'tax_rate', 'has_inter']
    hsn = hsn.merge(has_inter, on=['hsn_code', 'tax_rate'], how='left')
    hsn['Is it Interstate Supply'] = hsn['has_inter'].apply(lambda x: 'Y' if x else 'N')

    hsn = hsn[['HSN Code', 'UQC', 'Total Quantity', 'Total Value', 'Taxable Value',
                'Rate', 'IGST Amount', 'CGST Amount', 'SGST/UTGST Amount',
                'Cess Amount', 'Is it Interstate Supply']]
    return hsn.sort_values(['HSN Code', 'Rate']).reset_index(drop=True)


def generate_hsn_b2b(df):
    """
    Table 12 - HSN Summary for B2B supplies (if any B2B data)
    """
    hsn = df.groupby(['hsn_code', 'tax_rate']).agg({
        'quantity': 'sum',
        'taxable_value': 'sum',
        'item_tax': 'sum',
    }).reset_index()

    hsn['HSN Code'] = hsn['hsn_code'].astype(str).str.strip()
    hsn['UQC'] = hsn['hsn_code'].apply(get_uqc)
    hsn['Total Quantity'] = hsn['quantity'].fillna(1).astype(int)
    hsn['Total Value'] = (hsn['taxable_value'] + hsn['item_tax']).round(2)
    hsn['Taxable Value'] = hsn['taxable_value'].round(2)
    hsn['Rate'] = hsn['tax_rate']
    hsn['IGST Amount'] = 0.00
    hsn['CGST Amount'] = hsn['item_tax'].apply(lambda x: round(x / 2, 2))
    hsn['SGST/UTGST Amount'] = hsn['item_tax'].apply(lambda x: round(x / 2, 2))
    hsn['Cess Amount'] = 0.00
    hsn['Is it Interstate Supply'] = 'N'

    hsn = hsn[['HSN Code', 'UQC', 'Total Quantity', 'Total Value', 'Taxable Value',
                'Rate', 'IGST Amount', 'CGST Amount', 'SGST/UTGST Amount',
                'Cess Amount', 'Is it Interstate Supply']]
    return hsn.sort_values(['HSN Code', 'Rate']).reset_index(drop=True)


def generate_eco_summary(df, seller_gstin=''):
    """
    Table 14 - ECO (E-Commerce Operator) supplies
    For sellers selling through Amazon/Meesho
    """
    if 'tcs_gstin' not in df.columns:
        df['tcs_gstin'] = ''

    eco_data = df[df['tcs_gstin'].astype(str).str.strip() != ''].copy()

    if eco_data.empty:
        return pd.DataFrame(columns=[
            'ECO GSTIN', 'ECO Name', 'Supply Type', 'Rate',
            'Taxable Value', 'Cess Amount'
        ])

    eco_data['pos_code'] = eco_data['ship_state'].apply(get_state_code)

    result = eco_data.groupby(['tcs_gstin', 'tax_rate']).agg({
        'taxable_value': 'sum',
        'item_tax': 'sum'
    }).reset_index()

    result['ECO GSTIN'] = result['tcs_gstin']
    result['ECO Name'] = ''
    result['Supply Type'] = 'OE'
    result['Rate'] = result['tax_rate']
    result['Taxable Value'] = result['taxable_value'].round(2)
    result['Cess Amount'] = 0.00

    result = result[['ECO GSTIN', 'ECO Name', 'Supply Type', 'Rate', 'Taxable Value', 'Cess Amount']]
    return result.sort_values(['ECO GSTIN', 'Rate']).reset_index(drop=True)


def generate_summary(df, platform, seller_gstin):
    seller_state_code = get_seller_state_code(seller_gstin)
    state_name = CODE_TO_STATE_NAME.get(seller_state_code, 'N/A') if seller_state_code else 'N/A'

    b2c = df[df['total_invoice_value'] <= 250000]
    large = df[df['total_invoice_value'] > 250000]

    return {
        'Platform': platform.upper(),
        'Seller GSTIN': seller_gstin or 'Not Provided',
        'Seller State': f"{seller_state_code} - {state_name}" if seller_state_code else 'N/A',
        'Total Records': len(df),
        'B2C Others (<=2.5L)': len(b2c),
        'B2C Large (>2.5L)': len(large),
        'Total Taxable Value': round(df['taxable_value'].sum(), 2),
        'Total Tax Amount': round(df['item_tax'].sum(), 2),
        'Total Invoice Value': round(df['total_invoice_value'].sum(), 2),
        'Unique HSN Codes': int(df['hsn_code'].nunique()),
        'States Covered': int(df['ship_state'].nunique()),
    }


def generate_cleartax_excel(df, seller_gstin):
    """Generate clean Excel for cleartaxadvisors.in upload"""
    header_font = Font(bold=True, size=11, color='FFFFFF')
    header_fill = PatternFill(start_color='2997ff', end_color='2997ff', fill_type='solid')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    seller_state_code = get_seller_state_code(seller_gstin)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Sales Invoices'

    headers = [
        'GSTIN of Customer', 'Invoice Number', 'Invoice Date',
        'Place of Supply', 'HSN Code', 'Description', 'Taxable Value',
        'Rate', 'IGST', 'CGST', 'SGST', 'Cess',
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border

    row_num = 2
    for _, row in df.iterrows():
        state = str(row.get('ship_state', '')).strip().upper()
        state = STATE_ALIASES.get(state, state)
        pos_code = get_state_code(state)
        rate = float(row.get('tax_rate', 5))
        taxable = float(row.get('taxable_value', 0))
        tax = float(row.get('item_tax', 0))
        is_intra = pos_code == seller_state_code if seller_state_code else False

        if is_intra:
            cgst = round(tax / 2, 2)
            sgst = cgst
            igst = 0.00
        else:
            igst = round(tax, 2)
            cgst = 0.00
            sgst = 0.00

        invoice_date = ''
        if 'order_date' in df.columns:
            try:
                d = pd.to_datetime(row['order_date'])
                invoice_date = d.strftime('%d-%m-%Y')
            except:
                invoice_date = '01-05-2026'

        hsn = row.get('hsn_code', '')
        if isinstance(hsn, float) and hsn == int(hsn):
            hsn = str(int(hsn))
        else:
            hsn = str(hsn).strip()

        ws.cell(row=row_num, column=1, value='')
        ws.cell(row=row_num, column=2, value=str(row.get('order_id', row_num - 1)))
        ws.cell(row=row_num, column=3, value=invoice_date)
        ws.cell(row=row_num, column=4, value=f'{pos_code}-{state}')
        ws.cell(row=row_num, column=5, value=hsn)
        ws.cell(row=row_num, column=6, value='')
        ws.cell(row=row_num, column=7, value=round(taxable, 2))
        ws.cell(row=row_num, column=8, value=rate)
        ws.cell(row=row_num, column=9, value=igst)
        ws.cell(row=row_num, column=10, value=cgst)
        ws.cell(row=row_num, column=11, value=sgst)
        ws.cell(row=row_num, column=12, value=0)
        for c in range(1, 13):
            ws.cell(row=row_num, column=c).border = thin_border
        row_num += 1

    for col in ws.columns:
        max_len = 12
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, min(len(str(cell.value)) + 2, 30))
            except:
                pass
        ws.column_dimensions[col_letter].width = max_len

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def generate_offline_tool_excel(df, seller_gstin, fp):
    """
    Generate GSTR-1 Excel in exact GST Offline Tool V2.2 template format.
    fp: financial period in MMYYYY format (e.g., '052026')
    Returns BytesIO of the Excel file.
    """
    wb = openpyxl.Workbook()

    header_font = Font(bold=True, size=10)
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font_white = Font(bold=True, size=10, color='FFFFFF')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    title_font = Font(bold=True, size=12)
    summary_font = Font(bold=True, size=10, italic=True)

    seller_state_code = get_seller_state_code(seller_gstin)
    df_work = df.copy()
    df_work['pos_code'] = df_work['ship_state'].apply(get_state_code)
    if seller_state_code:
        df_work['is_interstate'] = df_work['pos_code'] != seller_state_code
    else:
        df_work['is_interstate'] = True
    df_work['tax_rounded'] = df_work['item_tax'].apply(lambda x: round(x, 2))

    def style_header_row(ws, row, cols):
        for c in range(1, cols + 1):
            cell = ws.cell(row=row, column=c)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', wrap_text=True)
            cell.border = thin_border

    def auto_width(ws, min_width=12, max_width=30):
        for col in ws.columns:
            max_len = min_width
            col_letter = col[0].column_letter
            for cell in col:
                try:
                    if cell.value:
                        max_len = max(max_len, min(len(str(cell.value)) + 2, max_width))
                except:
                    pass
            ws.column_dimensions[col_letter].width = max_len

    # ── Sheet: b2cs (Table 7) ──
    ws_b2cs = wb.active
    ws_b2cs.title = 'b2cs'
    ws_b2cs.cell(row=1, column=1, value='Summary For B2CS(7)').font = title_font
    ws_b2cs.cell(row=2, column=5, value='Total Taxable Value').font = summary_font
    ws_b2cs.cell(row=3, column=5, value='Total Cess').font = summary_font

    b2cs_headers = ['Type', 'Place Of Supply', 'Applicable % of Tax Rate',
                    'Rate', 'Taxable Value', 'Cess Amount', 'E-Commerce GSTIN']
    for c, h in enumerate(b2cs_headers, 1):
        ws_b2cs.cell(row=4, column=c, value=h)
    style_header_row(ws_b2cs, 4, len(b2cs_headers))

    has_eco = 'tcs_gstin' in df.columns and df_work['tcs_gstin'].astype(str).str.strip().str.len().gt(0).any()

    row_num = 5
    for (state, pos, rate), grp in df_work.groupby(['ship_state', 'pos_code', 'tax_rate']):
        grp_has_eco = False
        if has_eco:
            grp_has_eco = grp['tcs_gstin'].astype(str).str.strip().str.len().gt(0).any()

        typ = 'E' if grp_has_eco else 'OE'
        pos_fmt = format_pos(state)
        txval = round(grp['taxable_value'].sum(), 2)
        eco_gstin = ''
        if grp_has_eco:
            eco_gstins = grp['tcs_gstin'].astype(str).str.strip()
            eco_gstins = eco_gstins[eco_gstins.str.len() > 0]
            if not eco_gstins.empty:
                eco_gstin = eco_gstins.iloc[0]

        ws_b2cs.cell(row=row_num, column=1, value=typ)
        ws_b2cs.cell(row=row_num, column=2, value=pos_fmt)
        ws_b2cs.cell(row=row_num, column=3, value='')
        ws_b2cs.cell(row=row_num, column=4, value=float(rate))
        ws_b2cs.cell(row=row_num, column=5, value=txval)
        ws_b2cs.cell(row=row_num, column=6, value=0)
        ws_b2cs.cell(row=row_num, column=7, value=eco_gstin if typ == 'E' else '')
        for c in range(1, len(b2cs_headers) + 1):
            ws_b2cs.cell(row=row_num, column=c).border = thin_border
        row_num += 1

    ws_b2cs.cell(row=2, column=6, value=f'=SUM(E5:E{row_num-1})')
    ws_b2cs.cell(row=3, column=6, value=f'=SUM(F5:F{row_num-1})')
    auto_width(ws_b2cs)

    # ── Sheet: hsn(b2c) (Table 12) ──
    ws_hsn = wb.create_sheet('hsn(b2c)')
    ws_hsn.cell(row=1, column=1, value='Summary For HSN(12)').font = title_font
    ws_hsn.cell(row=2, column=5, value='Total Value').font = summary_font
    ws_hsn.cell(row=2, column=7, value='Total Taxable Value').font = summary_font
    ws_hsn.cell(row=2, column=8, value='Total Integrated Tax').font = summary_font
    ws_hsn.cell(row=2, column=9, value='Total Central Tax').font = summary_font
    ws_hsn.cell(row=2, column=10, value='Total State/UT Tax').font = summary_font
    ws_hsn.cell(row=2, column=11, value='Total Cess').font = summary_font

    hsn_headers = ['HSN', 'Description', 'UQC', 'Total Quantity', 'Total Value',
                   'Rate', 'Taxable Value', 'Integrated Tax Amount',
                   'Central Tax Amount', 'State/UT Tax Amount', 'Cess Amount']
    for c, h in enumerate(hsn_headers, 1):
        ws_hsn.cell(row=4, column=c, value=h)
    style_header_row(ws_hsn, 4, len(hsn_headers))

    row_num = 5
    for (hsn_code, rate), grp in df_work.groupby(['hsn_code', 'tax_rate']):
        inter_tax = grp[grp['is_interstate']]['tax_rounded'].sum()
        intra_rows = grp[~grp['is_interstate']]
        cgst = intra_rows['item_tax'].apply(lambda x: round(x / 2, 2)).sum()
        cgst = round(cgst, 2)
        sgst = cgst

        if isinstance(hsn_code, float) and hsn_code == int(hsn_code):
            hsn_str = str(int(hsn_code))
        else:
            hsn_str = str(hsn_code).strip()

        txval = round(grp['taxable_value'].sum(), 2)
        total_value = round(txval + round(inter_tax, 2) + cgst + sgst, 2)
        qty = int(grp['order_id'].count())

        ws_hsn.cell(row=row_num, column=1, value=hsn_str)
        ws_hsn.cell(row=row_num, column=2, value='')
        ws_hsn.cell(row=row_num, column=3, value=get_uqc(hsn_code))
        ws_hsn.cell(row=row_num, column=4, value=qty)
        ws_hsn.cell(row=row_num, column=5, value=total_value)
        ws_hsn.cell(row=row_num, column=6, value=float(rate))
        ws_hsn.cell(row=row_num, column=7, value=txval)
        ws_hsn.cell(row=row_num, column=8, value=round(inter_tax, 2))
        ws_hsn.cell(row=row_num, column=9, value=cgst)
        ws_hsn.cell(row=row_num, column=10, value=sgst)
        ws_hsn.cell(row=row_num, column=11, value=0)
        for c in range(1, len(hsn_headers) + 1):
            ws_hsn.cell(row=row_num, column=c).border = thin_border
        row_num += 1

    auto_width(ws_hsn)

    # ── Sheet: eco (Table 14) ──
    ws_eco = wb.create_sheet('eco')
    ws_eco.cell(row=1, column=1, value='Summary For Supplies through ECO-14').font = title_font
    ws_eco.cell(row=2, column=2, value='No. of E-Commerce Operator').font = summary_font
    ws_eco.cell(row=2, column=4, value='Total Net Value of Supplies').font = summary_font
    ws_eco.cell(row=2, column=5, value='Total Integrated Tax').font = summary_font
    ws_eco.cell(row=2, column=6, value='Total Central Tax').font = summary_font
    ws_eco.cell(row=2, column=7, value='Total State/UT Tax').font = summary_font
    ws_eco.cell(row=2, column=8, value='Total Cess').font = summary_font

    eco_headers = ['Nature of Supply', 'GSTIN of E-Commerce Operator',
                   'E-Commerce Operator Name', 'Net value of supplies',
                   'Integrated tax', 'Central tax', 'State/UT tax', 'Cess']
    for c, h in enumerate(eco_headers, 1):
        ws_eco.cell(row=4, column=c, value=h)
    style_header_row(ws_eco, 4, len(eco_headers))

    row_num = 5
    if 'tcs_gstin' in df.columns:
        eco_data = df_work[df_work['tcs_gstin'].astype(str).str.strip().str.len() > 0].copy()
        if not eco_data.empty:
            for (tcs_gstin, rate), grp in eco_data.groupby(['tcs_gstin', 'tax_rate']):
                txval = round(grp['taxable_value'].sum(), 2)
                total_tax = round(grp['tax_rounded'].sum(), 2)
                inter_tax = round(grp[grp['is_interstate']]['tax_rounded'].sum(), 2)
                intra_rows = grp[~grp['is_interstate']]
                cgst = round(intra_rows['item_tax'].apply(lambda x: round(x / 2, 2)).sum(), 2)

                ws_eco.cell(row=row_num, column=1, value='Liable to collect tax u/s 52(TCS)')
                ws_eco.cell(row=row_num, column=2, value=str(tcs_gstin))
                ws_eco.cell(row=row_num, column=3, value='')
                ws_eco.cell(row=row_num, column=4, value=txval)
                ws_eco.cell(row=row_num, column=5, value=inter_tax)
                ws_eco.cell(row=row_num, column=6, value=cgst)
                ws_eco.cell(row=row_num, column=7, value=cgst)
                ws_eco.cell(row=row_num, column=8, value=0)
                for c in range(1, len(eco_headers) + 1):
                    ws_eco.cell(row=row_num, column=c).border = thin_border
                row_num += 1

    auto_width(ws_eco)

    # ── Sheet: docs ──
    ws_docs = wb.create_sheet('docs')
    ws_docs.cell(row=1, column=1, value='Summary of documents issued during the tax period').font = title_font
    ws_docs.cell(row=2, column=4, value='Total Number').font = summary_font
    ws_docs.cell(row=2, column=5, value='Total Cancelled').font = summary_font

    docs_headers = ['Nature of Document', 'Sr. No. From', 'Sr. No. To',
                    'Total Number', 'Cancelled']
    for c, h in enumerate(docs_headers, 1):
        ws_docs.cell(row=4, column=c, value=h)
    style_header_row(ws_docs, 4, len(docs_headers))

    doc_count = len(df_work)
    first_date = '01-' + fp[:2] + '-' + fp[2:]
    last_date = '01-' + fp[:2] + '-' + fp[2:]
    if 'order_date' in df_work.columns:
        dates = pd.to_datetime(df_work['order_date'], errors='coerce').dropna()
        if not dates.empty:
            first_date = dates.min().strftime('%d-%m-%Y')
            last_date = dates.max().strftime('%d-%m-%Y')

    ws_docs.cell(row=5, column=1, value='Invoices for outward supply')
    ws_docs.cell(row=5, column=2, value='1')
    ws_docs.cell(row=5, column=3, value=str(doc_count))
    ws_docs.cell(row=5, column=4, value=doc_count)
    ws_docs.cell(row=5, column=5, value=0)
    for c in range(1, len(docs_headers) + 1):
        ws_docs.cell(row=5, column=c).border = thin_border

    auto_width(ws_docs)

    # ── Sheet: hsn(b2b) - empty but required ──
    ws_hsn_b2b = wb.create_sheet('hsn(b2b)')
    ws_hsn_b2b.cell(row=1, column=1, value='Summary For HSN(12)').font = title_font
    hsn_b2b_headers = ['HSN', 'Description', 'UQC', 'Total Quantity', 'Total Value',
                       'Rate', 'Taxable Value', 'Integrated Tax Amount',
                       'Central Tax Amount', 'State/UT Tax Amount', 'Cess Amount']
    for c, h in enumerate(hsn_b2b_headers, 1):
        ws_hsn_b2b.cell(row=4, column=c, value=h)
    style_header_row(ws_hsn_b2b, 4, len(hsn_b2b_headers))
    auto_width(ws_hsn_b2b)

    # ── Sheet: b2cl (Table 5) - empty but required ──
    ws_b2cl = wb.create_sheet('b2cl')
    ws_b2cl.cell(row=1, column=1, value='Summary For B2CL(5)').font = title_font
    b2cl_headers = ['Invoice Number', 'Invoice date', 'Invoice Value',
                    'Place Of Supply', 'Applicable % of Tax Rate', 'Rate',
                    'Taxable Value', 'Cess Amount', 'E-Commerce GSTIN']
    for c, h in enumerate(b2cl_headers, 1):
        ws_b2cl.cell(row=4, column=c, value=h)
    style_header_row(ws_b2cl, 4, len(b2cl_headers))
    auto_width(ws_b2cl)

    # ── Sheet: b2b,sez,de - empty but required ──
    ws_b2b = wb.create_sheet('b2b,sez,de')
    ws_b2b.cell(row=1, column=1, value='Summary For B2B, SEZ, DE (4A, 4B, 6B, 6C)').font = title_font
    b2b_headers = ['GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number',
                   'Invoice date', 'Invoice Value', 'Place Of Supply', 'Reverse Charge',
                   'Applicable % of Tax Rate', 'Invoice Type', 'E-Commerce GSTIN',
                   'Rate', 'Taxable Value', 'Cess Amount']
    for c, h in enumerate(b2b_headers, 1):
        ws_b2b.cell(row=4, column=c, value=h)
    style_header_row(ws_b2b, 4, len(b2b_headers))
    auto_width(ws_b2b)

    # ── Sheet: master ──
    ws_master = wb.create_sheet('master')
    master_headers = ['UQC', 'Export Type', 'Reverse Charge/Provisional Assessment',
                      'Note Type', 'Type', 'Tax Rate', 'POS', 'Invoice Type',
                      'Nature  of Document', 'UR Type', 'Supply Type', 'Month',
                      'Financial Year', 'Differential Percentage', 'POS96', 'Nature of Supply']
    for c, h in enumerate(master_headers, 1):
        ws_master.cell(row=1, column=c, value=h)
    style_header_row(ws_master, 1, len(master_headers))

    # Populate master dropdowns
    ws_master.cell(row=2, column=1, value='NOS-NUMBERS')
    ws_master.cell(row=3, column=1, value='OTH-OTHERS')
    ws_master.cell(row=2, column=5, value='OE')
    ws_master.cell(row=3, column=5, value='E')
    ws_master.cell(row=2, column=11, value='Inter State')
    ws_master.cell(row=3, column=11, value='Intra State')
    ws_master.cell(row=2, column=16, value='Liable to collect tax u/s 52(TCS)')
    ws_master.cell(row=3, column=16, value='Liable to pay tax u/s 9(5)')

    # POS codes
    pos_row = 2
    for code, name in sorted(CODE_TO_STATE_NAME.items()):
        ws_master.cell(row=pos_row, column=7, value=f'{code}-{name}')
        pos_row += 1

    auto_width(ws_master, min_width=14, max_width=35)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output

def generate_pivot_excel(df_work, seller_gstin):
    """Generate clean pivot-table Excel for manual GST portal entry.
    Groups by state+rate, shows subtotals per state, grand total at end."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    seller_state_code = get_seller_state_code(seller_gstin)

    df_work = df_work.copy()
    df_work['pos_code'] = df_work['ship_state'].apply(
        lambda x: STATE_NAME_TO_CODE.get(STATE_ALIASES.get(str(x).strip().upper(), str(x).strip().upper()), '96'))
    df_work['is_intra'] = df_work['pos_code'] == seller_state_code
    df_work['tax_rounded'] = df_work['item_tax'].apply(lambda x: round(x, 2))

    CODE_TO_STATE = {v: k for k, v in STATE_NAME_TO_CODE.items()}

    def fmt_state(name):
        name = str(name).strip().upper()
        name = STATE_ALIASES.get(name, name)
        code = STATE_NAME_TO_CODE.get(name, '96')
        return CODE_TO_STATE.get(code, name)

    def calc_tax(grp):
        intra = grp[grp['is_intra']]
        inter = grp[~grp['is_intra']]
        igst = round(inter['tax_rounded'].sum(), 2)
        cgst = round(intra['item_tax'].apply(lambda x: round(x / 2, 2)).sum(), 2)
        return igst, cgst

    header_font = Font(bold=True, size=11, color='FFFFFF')
    header_fill = PatternFill(start_color='2997ff', end_color='2997ff', fill_type='solid')
    total_font = Font(bold=True, size=11)
    total_fill = PatternFill(start_color='D0D0D0', end_color='D0D0D0', fill_type='solid')
    subtotal_font = Font(bold=True, size=10, color='333333')
    subtotal_fill = PatternFill(start_color='F0F0F0', end_color='F0F0F0', fill_type='solid')
    thin = Border(left=Side(style='thin'), right=Side(style='thin'),
                  top=Side(style='thin'), bottom=Side(style='thin'))

    wb = openpyxl.Workbook()

    # ══════════════════════════════════════════════════════════
    # Sheet 1: B2C Others (Table 7) — state + rate rows + subtotals
    # ══════════════════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = 'B2C Others (Table 7)'
    hdr1 = ['Place of Supply', 'Rate (%)', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess']
    for c, h in enumerate(hdr1, 1):
        cell = ws1.cell(row=1, column=c, value=h)
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center'); cell.border = thin

    row = 2
    gt_taxable = gt_igst = gt_cgst = gt_sgst = 0

    for state in sorted(df_work['ship_state'].unique()):
        state_grp = df_work[df_work['ship_state'] == state]
        pos_code = state_grp['pos_code'].iloc[0]
        pos = f"{pos_code}-{fmt_state(state)}"
        st_taxable = st_igst = st_cgst = st_sgst = 0

        for rate in sorted(state_grp['tax_rate'].unique()):
            rate_grp = state_grp[state_grp['tax_rate'] == rate]
            taxable = round(rate_grp['taxable_value'].sum(), 2)
            igst, cgst = calc_tax(rate_grp)
            sgst = cgst

            vals = [pos if rate == state_grp['tax_rate'].min() else '',
                    rate, taxable, igst, cgst, sgst, 0]
            for ci, val in enumerate(vals, 1):
                ws1.cell(row=row, column=ci, value=val).border = thin
            for c in range(3, 8):
                ws1.cell(row=row, column=c).number_format = '#,##0.00'
            st_taxable += taxable; st_igst += igst; st_cgst += cgst; st_sgst += sgst
            row += 1

        # Subtotal row for this state
        st_label = f"{pos} Total"
        for ci, val in enumerate([st_label, '', st_taxable, st_igst, st_cgst, st_sgst, 0], 1):
            ws1.cell(row=row, column=ci, value=val).border = thin
            ws1.cell(row=row, column=ci).font = subtotal_font
            ws1.cell(row=row, column=ci).fill = subtotal_fill
        for c in range(3, 8):
            ws1.cell(row=row, column=c).number_format = '#,##0.00'
        gt_taxable += st_taxable; gt_igst += st_igst; gt_cgst += st_cgst; gt_sgst += st_sgst
        row += 1

    # Grand Total
    for c in range(1, 8):
        ws1.cell(row=row, column=c).fill = total_fill
        ws1.cell(row=row, column=c).font = total_font
        ws1.cell(row=row, column=c).border = thin
    ws1.cell(row=row, column=1, value='Grand Total')
    ws1.cell(row=row, column=3, value=round(gt_taxable, 2))
    ws1.cell(row=row, column=4, value=round(gt_igst, 2))
    ws1.cell(row=row, column=5, value=round(gt_cgst, 2))
    ws1.cell(row=row, column=6, value=round(gt_sgst, 2))
    ws1.cell(row=row, column=7, value=0)
    for c in range(3, 8):
        ws1.cell(row=row, column=c).number_format = '#,##0.00'
    for col in ws1.columns:
        ws1.column_dimensions[col[0].column_letter].width = 28

    # ══════════════════════════════════════════════════════════
    # Sheet 2: HSN Summary (Table 12) — HSN + rate rows + subtotals
    # ══════════════════════════════════════════════════════════
    ws2 = wb.create_sheet('HSN Summary (Table 12)')
    hdr2 = ['HSN Code', 'Rate (%)', 'Quantity', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess']
    for c, h in enumerate(hdr2, 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center'); cell.border = thin

    row = 2
    hgt_qty = hgt_taxable = hgt_igst = hgt_cgst = hgt_sgst = 0

    for hsn in sorted(df_work['hsn_code'].unique()):
        hsn_grp = df_work[df_work['hsn_code'] == hsn]
        hsn_str = str(int(hsn)) if isinstance(hsn, float) and hsn == int(hsn) else str(hsn).strip()
        hs_qty = hs_taxable = hs_igst = hs_cgst = hs_sgst = 0

        for rate in sorted(hsn_grp['tax_rate'].unique()):
            rate_grp = hsn_grp[hsn_grp['tax_rate'] == rate]
            qty = len(rate_grp)
            taxable = round(rate_grp['taxable_value'].sum(), 2)
            igst, cgst = calc_tax(rate_grp)
            sgst = cgst

            vals = [hsn_str if rate == hsn_grp['tax_rate'].min() else '',
                    rate, qty, taxable, igst, cgst, sgst, 0]
            for ci, val in enumerate(vals, 1):
                ws2.cell(row=row, column=ci, value=val).border = thin
            for c in [4, 5, 6, 7, 8]:
                ws2.cell(row=row, column=c).number_format = '#,##0.00'
            hs_qty += qty; hs_taxable += taxable; hs_igst += igst; hs_cgst += cgst; hs_sgst += sgst
            row += 1

        # Subtotal for this HSN
        hs_label = f"{hsn_str} Total"
        for ci, val in enumerate([hs_label, '', hs_qty, hs_taxable, hs_igst, hs_cgst, hs_sgst, 0], 1):
            ws2.cell(row=row, column=ci, value=val).border = thin
            ws2.cell(row=row, column=ci).font = subtotal_font
            ws2.cell(row=row, column=ci).fill = subtotal_fill
        for c in [4, 5, 6, 7, 8]:
            ws2.cell(row=row, column=c).number_format = '#,##0.00'
        hgt_qty += hs_qty; hgt_taxable += hs_taxable; hgt_igst += hs_igst; hgt_cgst += hs_cgst; hgt_sgst += hs_sgst
        row += 1

    # Grand Total
    for c in range(1, 9):
        ws2.cell(row=row, column=c).fill = total_fill
        ws2.cell(row=row, column=c).font = total_font
        ws2.cell(row=row, column=c).border = thin
    ws2.cell(row=row, column=1, value='Grand Total')
    ws2.cell(row=row, column=3, value=hgt_qty)
    ws2.cell(row=row, column=4, value=round(hgt_taxable, 2))
    ws2.cell(row=row, column=5, value=round(hgt_igst, 2))
    ws2.cell(row=row, column=6, value=round(hgt_cgst, 2))
    ws2.cell(row=row, column=7, value=round(hgt_sgst, 2))
    ws2.cell(row=row, column=8, value=0)
    for c in [4, 5, 6, 7, 8]:
        ws2.cell(row=row, column=c).number_format = '#,##0.00'
    for col in ws2.columns:
        ws2.column_dimensions[col[0].column_letter].width = 18

    # ══════════════════════════════════════════════════════════
    # Sheet 3: ECO (Table 14)
    # ══════════════════════════════════════════════════════════
    ws3 = wb.create_sheet('ECO (Table 14)')
    hdr3 = ['ECO GSTIN', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess']
    for c, h in enumerate(hdr3, 1):
        cell = ws3.cell(row=1, column=c, value=h)
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center'); cell.border = thin

    if 'tcs_gstin' in df_work.columns:
        eco = df_work[df_work['tcs_gstin'].astype(str).str.strip().str.len() > 0]
        if not eco.empty:
            tcs = eco['tcs_gstin'].iloc[0]
            taxable = round(eco['taxable_value'].sum(), 2)
            igst, cgst = calc_tax(eco)
            for ci, val in enumerate([str(tcs), taxable, igst, cgst, cgst, 0], 1):
                ws3.cell(row=2, column=ci, value=val).border = thin
            for c in range(2, 7):
                ws3.cell(row=2, column=c).number_format = '#,##0.00'
    for col in ws3.columns:
        ws3.column_dimensions[col[0].column_letter].width = 22

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ─── Flask Routes ─────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    files = request.files.getlist('files')
    if not files or all(f.filename == '' for f in files):
        flash('No files selected', 'error')
        return redirect(url_for('index'))

    all_dfs = []
    detected_platforms = set()

    for file in files:
        if file.filename == '':
            continue
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        try:
            if filename.lower().endswith('.zip'):
                with zipfile.ZipFile(filepath, 'r') as z:
                    for member in z.namelist():
                        if member.endswith(('.xlsx', '.xls', '.csv')):
                            with z.open(member) as f:
                                sub_df = pd.read_csv(f) if member.endswith('.csv') else pd.read_excel(f)
                                platform = detect_platform(sub_df)
                                detected_platforms.add(platform)
                                parsers = {'amazon': parse_amazon, 'meesho': parse_meesho, 'custom': parse_custom}
                                sub_df = parsers.get(platform, parse_custom)(sub_df)
                                all_dfs.append(sub_df)
            elif filename.lower().endswith('.csv'):
                df = pd.read_csv(filepath)
                platform = detect_platform(df)
                detected_platforms.add(platform)
                parsers = {'amazon': parse_amazon, 'meesho': parse_meesho, 'custom': parse_custom}
                df = parsers.get(platform, parse_custom)(df)
                all_dfs.append(df)
            else:
                df = pd.read_excel(filepath)
                platform = detect_platform(df)
                detected_platforms.add(platform)
                parsers = {'amazon': parse_amazon, 'meesho': parse_meesho, 'custom': parse_custom}
                df = parsers.get(platform, parse_custom)(df)
                all_dfs.append(df)
        except Exception as e:
            flash(f'Error processing {filename}: {str(e)}', 'error')
            return redirect(url_for('index'))

    if not all_dfs:
        flash('No valid data found in uploaded files', 'error')
        return redirect(url_for('index'))

    combined_df = pd.concat(all_dfs, ignore_index=True)
    seller_gstin = request.form.get('seller_gstin', '').strip()
    platform_label = ' + '.join(p.upper() for p in detected_platforms)

    # Generate all sheets
    b2c_others = generate_b2c_others(combined_df, seller_gstin)
    b2c_large = generate_b2c_large(combined_df, seller_gstin)
    hsn_b2c = generate_hsn_b2c(combined_df, seller_gstin)
    hsn_b2b = generate_hsn_b2b(combined_df)
    eco_summary = generate_eco_summary(combined_df, seller_gstin)
    summary = generate_summary(combined_df, platform_label, seller_gstin)

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    fp = datetime.now().strftime('%m%Y')

    # Generate summary Excel (internal use)
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        b2c_others.to_excel(writer, sheet_name='7-B2CS', index=False)
        b2c_large.to_excel(writer, sheet_name='5-B2CL', index=False)
        hsn_b2c.to_excel(writer, sheet_name='12-HSN_B2C', index=False)
        if not hsn_b2b.empty:
            hsn_b2b.to_excel(writer, sheet_name='12-HSN_B2B', index=False)
        if not eco_summary.empty:
            eco_summary.to_excel(writer, sheet_name='14-ECO', index=False)
        summary_df = pd.DataFrame(list(summary.items()), columns=['Field', 'Value'])
        summary_df.to_excel(writer, sheet_name='Summary', index=False)
        combined_df.to_excel(writer, sheet_name='Processed_Data', index=False)

    output.seek(0)
    output_filename = f'GST_Upload_{platform_label}_{timestamp}.xlsx'
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
    with open(output_path, 'wb') as f:
        f.write(output.getvalue())

    # Generate Offline Tool compatible Excel
    offline_excel = generate_offline_tool_excel(combined_df, seller_gstin, fp)
    offline_filename = f'GSTR1_Offline_Tool_{platform_label}_{timestamp}.xlsx'
    offline_path = os.path.join(app.config['OUTPUT_FOLDER'], offline_filename)
    with open(offline_path, 'wb') as f:
        f.write(offline_excel.getvalue())

    # Generate CleanTax format Excel
    cleartax_excel = generate_cleartax_excel(combined_df, seller_gstin)
    cleartax_filename = f'Sales_Invoices_CleanTax_{platform_label}_{timestamp}.xlsx'
    cleartax_path = os.path.join(app.config['OUTPUT_FOLDER'], cleartax_filename)
    with open(cleartax_path, 'wb') as f:
        f.write(cleartax_excel.getvalue())

    eco_html = eco_summary.to_html(classes='table table-striped table-sm', index=False) if not eco_summary.empty else ''

    # Compute totals from the generated DataFrames (same source as Excel)
    b2c_taxable = round(b2c_others['Taxable Value'].sum(), 2)
    b2c_igst = round(b2c_others['IGST Amount'].sum(), 2)
    b2c_cgst = round(b2c_others['CGST Amount'].sum(), 2)
    b2c_sgst = round(b2c_others['SGST/UTGST Amount'].sum(), 2)

    hsn_qty = int(hsn_b2c['Total Quantity'].sum()) if not hsn_b2c.empty and 'Total Quantity' in hsn_b2c.columns else len(combined_df)
    hsn_taxable = round(hsn_b2c['Taxable Value'].sum(), 2) if not hsn_b2c.empty else b2c_taxable
    hsn_igst = round(hsn_b2c['IGST Amount'].sum(), 2) if not hsn_b2c.empty else b2c_igst
    hsn_cgst = round(hsn_b2c['CGST Amount'].sum(), 2) if not hsn_b2c.empty else b2c_cgst
    hsn_sgst = round(hsn_b2c['SGST/UTGST Amount'].sum(), 2) if not hsn_b2c.empty else b2c_sgst

    eco_totals = {}
    if not eco_summary.empty:
        seller_state_code = get_seller_state_code(seller_gstin)
        df_eco = combined_df.copy()
        df_eco['pos_code'] = df_eco['ship_state'].apply(
            lambda x: STATE_NAME_TO_CODE.get(STATE_ALIASES.get(str(x).strip().upper(), str(x).strip().upper()), '96'))
        df_eco['is_intra'] = df_eco['pos_code'] == seller_state_code
        df_eco['tax_rounded'] = df_eco['item_tax'].apply(lambda x: round(x, 2))
        eco_totals = {
            'taxable': round(df_eco['taxable_value'].sum(), 2),
            'igst': round(df_eco[~df_eco['is_intra']]['tax_rounded'].sum(), 2),
            'cgst': round(df_eco[df_eco['is_intra']]['item_tax'].apply(lambda x: round(x / 2, 2)).sum(), 2),
        }

    gstr1_json = generate_gstr1_json(combined_df, seller_gstin, fp)
    json_filename = f'GSTR1_{platform_label}_{timestamp}.json'
    json_path = os.path.join(app.config['OUTPUT_FOLDER'], json_filename)
    with open(json_path, 'w') as f:
        json.dump(gstr1_json, f, indent=2)

    # Generate pivot Excel (clean copy-paste format)
    pivot_excel = generate_pivot_excel(combined_df, seller_gstin)
    pivot_filename = f'GST_Pivot_Summary_{platform_label}_{timestamp}.xlsx'
    pivot_path = os.path.join(app.config['OUTPUT_FOLDER'], pivot_filename)
    with open(pivot_path, 'wb') as f:
        f.write(pivot_excel.getvalue())

    return render_template('result.html',
                         summary=summary,
                         platform=platform_label,
                         b2c_others_data=b2c_others.to_html(classes='table table-striped table-sm', index=False),
                         b2c_large_data=b2c_large.to_html(classes='table table-striped table-sm', index=False) if not b2c_large.empty else '',
                         hsn_data=hsn_b2c.to_html(classes='table table-striped table-sm', index=False),
                         eco_data=eco_html,
                         download_file=output_filename,
                         offline_file=offline_filename,
                         cleartax_file=cleartax_filename,
                         json_file=json_filename,
                         pivot_file=pivot_filename,
                         b2c_totals={'taxable': b2c_taxable, 'igst': b2c_igst, 'cgst': b2c_cgst, 'sgst': b2c_sgst},
                         hsn_totals={'qty': hsn_qty, 'taxable': hsn_taxable, 'igst': hsn_igst, 'cgst': hsn_cgst, 'sgst': hsn_sgst},
                         eco_totals=eco_totals)

@app.route('/download/<filename>')
def download_file(filename):
    return send_file(
        os.path.join(app.config['OUTPUT_FOLDER'], filename),
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/download_cleartax/<filename>')
def download_cleartax(filename):
    return send_file(
        os.path.join(app.config['OUTPUT_FOLDER'], filename),
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/download_pivot/<filename>')
def download_pivot(filename):
    return send_file(
        os.path.join(app.config['OUTPUT_FOLDER'], filename),
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/download_offline/<filename>')
def download_offline(filename):
    return send_file(
        os.path.join(app.config['OUTPUT_FOLDER'], filename),
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/health')
def health():
    return {'status': 'healthy'}, 200

def generate_gstr1_json(df, seller_gstin, fp):
    """
    Generate GSTR-1 JSON matching GSTN specification exactly.
    fp: financial period in MMYYYY format (e.g., '052026')
    """
    seller_state_code = get_seller_state_code(seller_gstin)

    b2cs = []
    df_work = df.copy()
    df_work['pos_code'] = df_work['ship_state'].apply(get_state_code)

    if seller_state_code:
        df_work['is_interstate'] = df_work['pos_code'] != seller_state_code
    else:
        df_work['is_interstate'] = True

    df_work['tax_rounded'] = df_work['item_tax'].apply(lambda x: round(x, 2))

    def calc_cgst_per_row(row):
        if seller_state_code and row['pos_code'] == seller_state_code:
            return round(row['item_tax'] / 2, 2)
        return 0.00

    df_work['cgst_per_row'] = df_work.apply(calc_cgst_per_row, axis=1)
    df_work['sgst_per_row'] = df_work['cgst_per_row']

    has_eco = 'tcs_gstin' in df.columns and df_work['tcs_gstin'].astype(str).str.strip().str.len().gt(0).any()

    for (state, pos, rate), grp in df_work.groupby(['ship_state', 'pos_code', 'tax_rate']):
        txval = round(grp['taxable_value'].sum(), 2)
        sply_ty = 'INTRA' if pos == seller_state_code else 'INTER'

        grp_has_eco = False
        if has_eco:
            grp_has_eco = grp['tcs_gstin'].astype(str).str.strip().str.len().gt(0).any()

        total_tax = round(grp['tax_rounded'].sum(), 2)
        camt = round(grp['cgst_per_row'].sum(), 2)
        samt = round(grp['sgst_per_row'].sum(), 2)

        entry = {
            'typ': 'E' if grp_has_eco else 'OE',
            'pos': pos,
            'rt': float(rate),
            'txval': txval,
            'sply_ty': sply_ty,
            'iamt': total_tax if sply_ty == 'INTER' else 0,
            'camt': camt if sply_ty == 'INTRA' else 0,
            'samt': samt if sply_ty == 'INTRA' else 0,
            'csamt': 0,
        }

        if grp_has_eco:
            eco_gstins = grp['tcs_gstin'].astype(str).str.strip()
            eco_gstins = eco_gstins[eco_gstins.str.len() > 0]
            if not eco_gstins.empty:
                entry['etin'] = eco_gstins.iloc[0]

        b2cs.append(entry)

    hsn_b2c = []
    for (hsn_code, rate), grp in df_work.groupby(['hsn_code', 'tax_rate']):
        inter_tax = grp[grp['is_interstate']]['tax_rounded'].sum()
        intra_rows = grp[~grp['is_interstate']]
        cgst = intra_rows['item_tax'].apply(lambda x: round(x / 2, 2)).sum()

        if isinstance(hsn_code, float) and hsn_code == int(hsn_code):
            hsn_str = str(int(hsn_code))
        else:
            hsn_str = str(hsn_code).strip()

        entry = {
            'hsn_sc': hsn_str,
            'desc': '',
            'uqc': get_uqc(hsn_code),
            'qty': int(grp['order_id'].count()),
            'rt': float(rate),
            'txval': round(grp['taxable_value'].sum(), 2),
            'num': int(grp['order_id'].count()),
            'iamt': round(inter_tax, 2),
            'camt': round(cgst, 2),
            'samt': round(cgst, 2),
            'csamt': 0,
        }
        hsn_b2c.append(entry)

    eco = []
    if 'tcs_gstin' in df.columns:
        eco_data = df_work[df_work['tcs_gstin'].astype(str).str.strip().str.len() > 0].copy()
        if not eco_data.empty:
            for (tcs_gstin, rate), grp in eco_data.groupby(['tcs_gstin', 'tax_rate']):
                txval = round(grp['taxable_value'].sum(), 2)
                total_tax = round(grp['tax_rounded'].sum(), 2)
                inter_tax = round(grp[grp['is_interstate']]['tax_rounded'].sum(), 2)
                intra_rows = grp[~grp['is_interstate']]
                cgst = round(intra_rows['item_tax'].apply(lambda x: round(x / 2, 2)).sum(), 2)

                entry = {
                    'sup_type': 'TCS',
                    'etin': str(tcs_gstin),
                    'val': txval,
                    'iamt': inter_tax,
                    'camt': cgst,
                    'samt': cgst,
                    'csamt': 0,
                }
                eco.append(entry)

    doc_count = len(df_work)
    first_date = '01-' + fp[:2] + '-' + fp[2:]
    last_date = '01-' + fp[:2] + '-' + fp[2:]
    if 'order_date' in df_work.columns:
        dates = pd.to_datetime(df_work['order_date'], errors='coerce').dropna()
        if not dates.empty:
            first_date = dates.min().strftime('%d-%m-%Y')
            last_date = dates.max().strftime('%d-%m-%Y')

    doc_issue = {
        'doc_det': [{
            'doc_num': 1,
            'docs': [{
                'num': 1,
                'from': first_date,
                'to': last_date,
                'totnum': doc_count,
                'cancel': 0,
                'net_issue': doc_count,
            }]
        }]
    }

    gross_turnover = round(df_work['taxable_value'].sum() + df_work['item_tax'].sum(), 2)

    result = {
        'gstin': seller_gstin,
        'fp': fp,
        'gt': gross_turnover,
        'cur_gt': gross_turnover,
        'version': 'GSTN-1.0',
        'filing_typ': 'R',
    }
    if b2cs:
        result['b2cs'] = b2cs
    result['hsn'] = {'hsn_b2b': []}
    if hsn_b2c:
        result['hsn']['hsn_b2c'] = hsn_b2c
    if eco:
        result['eco'] = eco
    result['doc_issue'] = doc_issue

    return result

@app.route('/download_json/<filename>')
def download_json(filename):
    return send_file(
        os.path.join(app.config['OUTPUT_FOLDER'], filename),
        as_attachment=True,
        download_name=filename,
        mimetype='application/json'
    )

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8080))
    app.run(host='0.0.0.0', port=port, debug=False)

import pandas as pd
import sys
import os
import json
import zipfile
from datetime import datetime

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
    name = str(state_name).strip().upper()
    name = STATE_ALIASES.get(name, name)
    code = get_state_code(name)
    official_name = CODE_TO_STATE_NAME.get(code, name)
    return f"{code}-{official_name}"

def get_uqc(hsn_code):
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

# ─── Parsers ──────────────────────────────────────────────────────
def parse_amazon(df):
    df.columns = [c.strip().lower().replace(' ', '_') for c in df.columns]
    col_map = {
        'order-id': 'order_id', 'product-name': 'product_name', 'quantity': 'quantity',
        'item-price': 'item_price', 'item-tax': 'item_tax', 'ship-state': 'ship_state',
        'tax_rate': 'tax_rate', 'hsn_code': 'hsn_code',
    }
    for orig, target in col_map.items():
        if orig in df.columns and target not in df.columns:
            df[target] = df[orig]
    for col in ['item_price', 'item_tax']:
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
    if 'tcs_gstin' not in df.columns:
        df['tcs_gstin'] = ''
    return df

def parse_meesho(df):
    df.columns = [c.strip().lower().replace(' ', '_') for c in df.columns]
    col_map = {
        'order_id': 'order_id', 'product_name': 'product_name', 'sku': 'sku',
        'quantity': 'quantity', 'selling_price': 'selling_price', 'taxable_value': 'taxable_value',
        'tax_rate': 'tax_rate', 'cgst': 'cgst', 'cgst_amount': 'cgst',
        'sgst': 'sgst', 'sgst_amount': 'sgst', 'igst': 'igst', 'igst_amount': 'igst',
        'total_tax': 'total_tax', 'shipping_state': 'ship_state', 'state': 'ship_state',
        'hsn_code': 'hsn_code',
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
    if 'tcs_gstin' not in df.columns:
        df['tcs_gstin'] = ''
    return df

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

# ─── Load Files ───────────────────────────────────────────────────
def load_file(filepath):
    dfs = []
    platforms = set()
    parsers = {'amazon': parse_amazon, 'meesho': parse_meesho, 'custom': parse_custom}
    if filepath.lower().endswith('.zip'):
        with zipfile.ZipFile(filepath, 'r') as z:
            for member in z.namelist():
                if member.endswith(('.xlsx', '.xls', '.csv')):
                    with z.open(member) as f:
                        df = pd.read_csv(f) if member.endswith('.csv') else pd.read_excel(f)
                        platform = detect_platform(df)
                        platforms.add(platform)
                        df = parsers.get(platform, parse_custom)(df)
                        dfs.append(df)
    elif filepath.lower().endswith('.csv'):
        df = pd.read_csv(filepath)
        platform = detect_platform(df)
        platforms.add(platform)
        df = parsers.get(platform, parse_custom)(df)
        dfs.append(df)
    else:
        df = pd.read_excel(filepath)
        platform = detect_platform(df)
        platforms.add(platform)
        df = parsers.get(platform, parse_custom)(df)
        dfs.append(df)
    return pd.concat(dfs, ignore_index=True), ' + '.join(p.upper() for p in platforms)

# ─── GST Report Generators ───────────────────────────────────────
def generate_b2c_others(df, seller_gstin=''):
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
        if seller_state_code and row['pos_code'] == seller_state_code:
            return round(row['item_tax'] / 2, 2)
        return 0.00

    b2c['cgst_per_row'] = b2c.apply(calc_cgst_per_row, axis=1)
    b2c['sgst_per_row'] = b2c['cgst_per_row']

    result = b2c.groupby(['ship_state', 'pos_code', 'tax_rate']).agg({
        'taxable_value': 'sum', 'tax_rounded': 'sum', 'cgst_per_row': 'sum', 'sgst_per_row': 'sum', 'order_id': 'count'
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


def generate_b2c_large(df):
    large = df[df['total_invoice_value'] > 250000].copy()
    if large.empty:
        return pd.DataFrame(columns=[
            'GSTIN/URP', 'Number of Invoices', 'Place of Supply',
            'Supply Type', 'Rate', 'Taxable Value', 'Cess Amount'
        ])
    large['pos_code'] = large['ship_state'].apply(get_state_code)
    result = large.groupby(['ship_state', 'pos_code', 'tax_rate']).agg({
        'taxable_value': 'sum', 'item_tax': 'sum', 'order_id': 'count'
    }).reset_index()
    result['GSTIN/URP'] = large['tcs_gstin'].iloc[0] if 'tcs_gstin' in large.columns and str(large['tcs_gstin'].iloc[0]).strip() else ''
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
    seller_state_code = get_seller_state_code(seller_gstin)
    df = df.copy()
    df['pos_code'] = df['ship_state'].apply(get_state_code)
    if seller_state_code:
        df['is_interstate'] = df['pos_code'] != seller_state_code
    else:
        df['is_interstate'] = True

    df['tax_rounded'] = df['item_tax'].apply(lambda x: round(x, 2))

    hsn = df.groupby(['hsn_code', 'tax_rate']).agg({
        'taxable_value': 'sum', 'tax_rounded': 'sum', 'order_id': 'count'
    }).reset_index()

    hsn['HSN Code'] = hsn['hsn_code'].astype(str).str.strip()
    hsn['UQC'] = hsn['hsn_code'].apply(get_uqc)
    hsn['Total Quantity'] = hsn['order_id'].astype(int)
    hsn['Taxable Value'] = hsn['taxable_value'].round(2)
    hsn['Rate'] = hsn['tax_rate']

    def calc_tax_split(grp):
        inter_tax = grp[grp['is_interstate']]['tax_rounded'].sum()
        intra_rows = grp[~grp['is_interstate']]
        cgst = intra_rows['item_tax'].apply(lambda x: round(x / 2, 2)).sum()
        return round(inter_tax, 2), round(cgst, 2), round(cgst, 2)

    tax_splits = df.groupby(['hsn_code', 'tax_rate']).apply(calc_tax_split, include_groups=False).reset_index()
    tax_splits[['igst', 'cgst', 'sgst']] = pd.DataFrame(tax_splits[0].tolist(), index=tax_splits.index)
    hsn = hsn.merge(tax_splits[['hsn_code', 'tax_rate', 'igst', 'cgst', 'sgst']], on=['hsn_code', 'tax_rate'], how='left')

    hsn['Total Value'] = (hsn['Taxable Value'] + hsn['igst'] + hsn['cgst'] + hsn['sgst']).round(2)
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


def generate_eco_summary(df):
    if 'tcs_gstin' not in df.columns:
        df['tcs_gstin'] = ''
    eco_data = df[df['tcs_gstin'].astype(str).str.strip() != ''].copy()
    if eco_data.empty:
        return pd.DataFrame(columns=['ECO GSTIN', 'ECO Name', 'Supply Type', 'Rate', 'Taxable Value', 'Cess Amount'])

    result = eco_data.groupby(['tcs_gstin', 'tax_rate']).agg({
        'taxable_value': 'sum', 'item_tax': 'sum'
    }).reset_index()
    result['ECO GSTIN'] = result['tcs_gstin']
    result['ECO Name'] = ''
    result['Supply Type'] = 'OE'
    result['Rate'] = result['tax_rate']
    result['Taxable Value'] = result['taxable_value'].round(2)
    result['Cess Amount'] = 0.00
    result = result[['ECO GSTIN', 'ECO Name', 'Supply Type', 'Rate', 'Taxable Value', 'Cess Amount']]
    return result.sort_values(['ECO GSTIN', 'Rate']).reset_index(drop=True)


def generate_gstr1_json(df, seller_gstin, fp):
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

def generate_gst_report(input_file, output_file=None, seller_gstin='', json_output=False):
    df, platform = load_file(input_file)
    seller_state_code = get_seller_state_code(seller_gstin)

    print(f"Platform detected: {platform}")
    print(f"Loaded {len(df)} records from {input_file}")
    if seller_gstin:
        print(f"Seller GSTIN: {seller_gstin} (State Code: {seller_state_code})")

    if output_file is None:
        output_file = f"GST_Upload_{platform}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    b2c_others = generate_b2c_others(df, seller_gstin)
    b2c_large = generate_b2c_large(df)
    hsn_b2c = generate_hsn_b2c(df, seller_gstin)
    eco_summary = generate_eco_summary(df)

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        b2c_others.to_excel(writer, sheet_name='7-B2CS', index=False)
        b2c_large.to_excel(writer, sheet_name='5-B2CL', index=False)
        hsn_b2c.to_excel(writer, sheet_name='12-HSN_B2C', index=False)
        if not eco_summary.empty:
            eco_summary.to_excel(writer, sheet_name='14-ECO', index=False)
        df.to_excel(writer, sheet_name='Processed_Data', index=False)

    json_file = None
    if json_output:
        fp = datetime.now().strftime('%m%Y')
        gstr1_json = generate_gstr1_json(df, seller_gstin, fp)
        json_file = output_file.replace('.xlsx', '.json')
        with open(json_file, 'w') as f:
            json.dump(gstr1_json, f, indent=2)
        print(f"GSTR-1 JSON file: {json_file}")

    print(f"\nGST Portal upload file: {output_file}")
    print(f"\nSheets (GST Portal Offline Format):")
    print(f"  1. 7-B2CS      - {len(b2c_others)} rows (B2C Others, Table 7)")
    print(f"  2. 5-B2CL      - {len(b2c_large)} rows (B2C Large, Table 5)")
    print(f"  3. 12-HSN_B2C  - {len(hsn_b2c)} rows (HSN B2C, Table 12)")
    print(f"  4. 14-ECO      - {len(eco_summary)} rows (ECO Summary, Table 14)")
    print(f"\nTaxable Value : Rs {df['taxable_value'].sum():,.2f}")
    print(f"Tax Amount    : Rs {df['item_tax'].sum():,.2f}")
    print(f"Invoice Value : Rs {df['total_invoice_value'].sum():,.2f}")
    print(f"\nUpload to: gst.gov.in -> Services -> Returns -> GSTR-1")

if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description='Generate GST Portal Upload File')
    parser.add_argument('input_file', help='Input file (.xlsx, .csv, .zip)')
    parser.add_argument('output_file', nargs='?', help='Output file (optional)')
    parser.add_argument('--gstin', default='', help='Seller GSTIN (auto-detects state code)')
    parser.add_argument('--json', action='store_true', help='Also generate GSTR-1 JSON for GST portal upload')
    args = parser.parse_args()
    generate_gst_report(args.input_file, args.output_file, args.gstin, args.json)

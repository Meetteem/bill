"""
PDF Text & Key-Value Extractor
Extracts structured data from Indian Customs Bills of Entry PDFs
Dependencies: PyMuPDF (fitz), openpyxl
Usage:
    1. pip install pymupdf openpyxl
    2. python pdfexcel.py "azakta trading 1187.pdf"
Output:
    <filename>_extracted.xlsx (structured key-value pairs and raw text)
"""

import fitz  # PyMuPDF
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.drawing.image import Image
from PIL import Image as PILImage
import re
import sys
import os
from collections import OrderedDict
import tempfile


def parse_number(value):
    """Convert a numeric string with optional commas to float."""
    if value is None:
        return None
    try:
        return float(str(value).replace(',', ''))
    except (ValueError, TypeError):
        return None


def parse_percentage(value):
    """Convert a percentage string like '18%' to decimal (0.18)."""
    if not value:
        return None
    value = str(value).strip().replace('%', '')
    if not value:
        return None
    try:
        return float(value) / 100.0
    except ValueError:
        return None


def classify_duty_label(label):
    """Category for duty label to determine calculation base."""
    if not label:
        return "assess"
    label_upper = label.upper()
    if "SOCIAL WELFARE" in label_upper:
        return "sws"
    if "IGST COMPENSATION" in label_upper:
        return "igst_comp"
    if "IGST" in label_upper:
        return "igst"
    if "BCD" in label_upper:
        return "bcd"
    if "AIDC" in label_upper:
        return "assess"  # AIDC is calculated on Assessable Value (matching PDF)
    if "ANTID" in label_upper or "ANTI" in label_upper:
        return "assess"
    if "SAFEGUARD" in label_upper:
        return "assess"
    return "assess"


def number_to_words(num):
    """Convert a number to words (English)"""
    if num == 0:
        return "ZERO"
    
    ones = ['', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE', 
            'TEN', 'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 
            'SEVENTEEN', 'EIGHTEEN', 'NINETEEN']
    tens = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY']
    
    def convert_hundreds(n):
        result = []
        if n >= 100:
            result.append(ones[n // 100])
            result.append('HUNDRED')
            n = n % 100
        
        if n >= 20:
            result.append(tens[n // 10])
            n = n % 10
        
        if n > 0:
            result.append(ones[n])
        
        return ' '.join(result)
    
    # Handle decimals
    decimal_part = None
    if isinstance(num, float):
        integer_part = int(num)
        decimal_part = round((num - integer_part) * 100)
        num = integer_part
    else:
        integer_part = num
    
    result_parts = []
    
    # Billions
    if num >= 1000000000:
        result_parts.append(convert_hundreds(num // 1000000000))
        result_parts.append('BILLION')
        num = num % 1000000000
    
    # Millions
    if num >= 1000000:
        result_parts.append(convert_hundreds(num // 1000000))
        result_parts.append('MILLION')
        num = num % 1000000
    
    # Thousands
    if num >= 1000:
        result_parts.append(convert_hundreds(num // 1000))
        result_parts.append('THOUSAND')
        num = num % 1000
    
    # Hundreds and below
    if num > 0:
        result_parts.append(convert_hundreds(num))
    
    if not result_parts:
        result_parts.append('ZERO')
    
    result = ' '.join(result_parts)
    
    # Add decimal part if exists
    if decimal_part and decimal_part > 0:
        result += ' AND ' + convert_hundreds(decimal_part) + ' CENTS'
    
    return result + ' US DOLLARS ONLY'


def extract_all_data(pdf_path):
    """Extract both text and tables from PDF"""
    text_parts = []
    all_tables = []

    doc = fitz.open(pdf_path)
    try:
        num_pages = len(doc)
        for page_num, page in enumerate(doc, 1):
            print(f"Processing page {page_num}/{num_pages}...")

            # Extract text (reading order preserved)
            page_text = page.get_text("text") or ""
            text_parts.append(page_text)

            # Extract tables (PyMuPDF 1.23+)
            try:
                found_tables = page.find_tables()
                tables = [t.extract() for t in found_tables.tables]
            except Exception as e:
                tables = []
                print(f"  Table extraction skipped on page {page_num}: {e}")

            if tables:
                all_tables.extend(tables)
                print(f"  Found {len(tables)} table(s)")
    finally:
        doc.close()

    full_text = "\n".join(text_parts)
    return full_text, all_tables


def extract_key_value_pairs(text):
    """Extract key-value pairs using regex patterns"""
    kv_pairs = OrderedDict()
    
    # First, handle special multi-column fields that don't follow standard patterns
    # Parse IGM line: "IGM. No :123 Date : Inward : Port Of Loading : Nansha"
    igm_match = re.search(r"IGM\.?\s*No\s*:\s*(\d+)\s+Date\s*:\s*([^\s]*)\s+Inward\s*:\s*([^\s]*)\s+Port Of Loading\s*:\s*([^\n]+)", text, re.I)
    if igm_match:
        kv_pairs["_IGM No"] = igm_match.group(1).strip()
        kv_pairs["_IGM Date"] = igm_match.group(2).strip()
        kv_pairs["_Inward"] = igm_match.group(3).strip()
        kv_pairs["_Port of Loading"] = igm_match.group(4).strip()
    
    # Parse Country line: "Country Origin :CHINA Country Of Consignment : CHINA"
    country_match = re.search(r"Country Origin\s*:\s*([A-Z]+)\s+Country Of Consignment\s*:\s*([A-Z]+)", text, re.I)
    if country_match:
        kv_pairs["_Country of Origin"] = country_match.group(1).strip()
        kv_pairs["_Country of Consignment"] = country_match.group(2).strip()
    
    # Parse MAWB line: "MAWB/MBL No :MEDUK7590731 HAWB/HBL No :"
    mawb_match = re.search(r"MAWB/MBL No\s*:\s*([A-Z0-9]+)\s+HAWB/HBL No\s*:\s*([A-Z0-9]*)", text, re.I)
    if mawb_match:
        kv_pairs["_MAWB/MBL No"] = mawb_match.group(1).strip()
        kv_pairs["_HAWB/HBL No"] = mawb_match.group(2).strip()
    
    # Parse second Date line: "Date :01/10/2025 Date :"
    date_match = re.search(r"MAWB/MBL No[^\n]*\nDate\s*:\s*(\d+/\d+/\d+)", text, re.I)
    if date_match:
        kv_pairs["_MAWB Date"] = date_match.group(1).strip()
    
    # Parse Packages line: "No. Of Packages :1187 CTN Gross Weight : 24740.000 KGS"
    pkg_match = re.search(r"No\.?\s*Of\s*Packages\s*:\s*([^\s]+)\s+[A-Z]+\s+Gross Weight\s*:\s*([^\s]+)", text, re.I)
    if pkg_match:
        kv_pairs["_No of Packages"] = pkg_match.group(1).strip()
        kv_pairs["_Gross Weight"] = pkg_match.group(2).strip()
    
    # Parse Line No / Vessel Name line: "Line No : Vessel Name :"
    vessel_match = re.search(r"Line No\s*:\s*([^\s]*)\s+Vessel Name\s*:\s*([^\s]+)", text, re.I)
    if vessel_match:
        kv_pairs["_Line No"] = vessel_match.group(1).strip()
        kv_pairs["_Vessel Name"] = vessel_match.group(2).strip()
    
    # Parse Container Details: "Container Details\n1 123 40 HC FCL WHSU5150930 NA"
    container_match = re.search(r"Container Details\s*\n([^\n]+)", text, re.I)
    if container_match:
        container_line = container_match.group(1)
        # Find container number (starts with uppercase, has numbers, length > 8)
        container_parts = container_line.split()
        for part in container_parts:
            if re.match(r'^[A-Z]\w+[0-9]+$', part) and len(part) > 8:
                kv_pairs["_Container No"] = part.strip()
                break
    
    # Extract Importer Name: get the line after Importer (0) and clean it
    importer_name_match = re.search(r'Importer\s*\(0\)\s*:[^\n]*\n([^\n]+)', text, re.I)
    if importer_name_match:
        line = importer_name_match.group(1)
        # Remove fields that match 'Word :VALUE' at the end
        cleaned = re.sub(r'\s+(?:(?:Section\s*48|1st\s*Check|Transaction|Tax Type|Green Chanel|Kachcha B/E|State|AD Code|Payment Method)\s*:\s*[^\s]*)\s*$', '', line, flags=re.I)
        kv_pairs["_Importer Name"] = cleaned.strip()
    
    # Extract multiline addresses using smarter patterns
    # Importer address: from company name to "Transaction" line
    importer_addr = ""
    importer_name = kv_pairs.get("_Importer Name", "")
    if importer_name:
        # Escape special regex characters in the importer name
        escaped_name = re.escape(importer_name)
        match = re.search(f"{escaped_name}(.+?)Transaction\s*:", text, re.DOTALL)
    else:
        # Fallback to old pattern
        match = re.search(r"AZAKTA TRADING PVT\.\s*LTD\.(.+?)Transaction\s*:", text, re.DOTALL)
    
    if match:
        addr_block = match.group(1)
        # Get the entire address block as one string, then remove known key-value patterns
        full_address = addr_block.strip()
        
        # Remove common key-value pairs
        cleaned_address = full_address
        # Remove: Section 48 :NO, 1st Check :NO, Kachcha B/E :NO, Transaction :O-OTHERS, etc.
        cleaned_address = re.sub(r'\s*(?:Section\s*48|1st\s*Check|Kachcha\s*B/E|Transaction)\s*:\s*(?:NO|O-OTHERS)?\s*', ' ', cleaned_address, flags=re.I)
        # Normalize whitespace
        cleaned_address = ' '.join(cleaned_address.split())
        
        importer_addr = cleaned_address if len(cleaned_address) > 10 else ""
    
    # Supplier address: after APPOLO EXPORTS LIMITED
    supplier_addr = ""
    match = re.search(r"Term\s*:\s*CIF\s+APPOLO\s+EXPORTS\s+LIMITED\s*[\n]?(.+?)SVB Load\s*\(Duty\)", text, re.DOTALL)
    if match:
        addr_block = match.group(1)
        # Extract address from the block
        addr_lines = []
        for line in addr_block.splitlines():
            if any(keyword in line.upper() for keyword in ['WORKSHOP', 'INDUSTRIAL', 'STREET', 'HONG', 'KONG']):
                # Clean the line of unwanted patterns
                cleaned = re.sub(r'\s*(?:Freight\s*:|Insurance\s*:|SVB\s*Ref\.?\s*No\.?\s*:|SVB\s*Date\s*:|SVB Load\s*\(Duty\)\s*:|PO\s*No\.?\s*:)\s*', '', line, flags=re.I)
                cleaned = cleaned.strip()
                if cleaned:
                    addr_lines.append(cleaned)
        supplier_addr = " ".join(addr_lines)
    
    # Define comprehensive patterns for common fields
    patterns = {
        # Bill of Entry Header
        "CHA No": r"CHA No\.?\s*:\s*([A-Z0-9]+)",
        "Print Date": r"Print Date\s*:\s*([0-9/]+\s+[0-9:]+(?:PM|AM))(?:\s|$)",
        "Bill of Entry Type": r"Bill Of Entry\s*:\s*([A-Z/\s]+)",
        "Port": r"^Port\s*:\s*([^\n]+)",
        "Job No/Year": r"Job No\.?/Year\s*:\s*([0-9/]+)",
        "BE Date": r"Job No\.?/Year\s*[^\n]*Date\s*:\s*([0-9/]+)",
        
        # Importer Details
        "Importer Code": r"Importer\s*\(0\)\s*:\s*([^\n]+)",
        "PAN No": r"PAN No\.?\s+([A-Z0-9]+)",
        "Importer Address": r"(A-[0-9/]+\s+[A-Z\s]+MUMBAI\s*-\s*[0-9]+)",
        "Green Channel": r"Green Chanel?\s*:\s*([^\n]+)",
        "Section 48": r"Section 48\s*:\s*([^\n]+)",
        "1st Check": r"1st Check\s*:\s*([^\n]+)",
        "Kachcha B/E": r"Kachcha B/E\s*:\s*([^\n]+)",
        "Transaction": r"Transaction\s*:\s*([^\n]+)",
        
        # Tax & GST Details
        "Tax Type": r"Tax Type\s*:\s*([^\n]+)",
        "State": r"State\s*:\s*([^\n]+)",
        "Tax Registration No": r"Tax Registration No\.?\s*:\s*([^\n]+)",
        "GSTIN": r"Tax Registration No\.?\s*:\s*([^\n]+)",
        "AD Code": r"AD Code\s*:\s*([^\n]+)",
        "Payment Method": r"Payment Method\s*:\s*([^\n]+)",
        
        # IGM Details
        "IGM No": r"IGM\.?\s*No\s*:\s*([0-9]+)",
        "IGM Date": r"IGM\.?\s*No\s*[^\n]*Date\s*:\s*([^\s]+)",
        "Inward": r"Inward\s*:\s*([A-Z]+|$)",
        "Port of Loading": r"Port Of Loading\s*:\s*([A-Z\s]+)",
        "Country of Origin": r"Country Origin\s*:\s*([A-Z]+)",
        "Country of Consignment": r"Country Of Consignment\s*:\s*([A-Z]+)",
        "MAWB/MBL No": r"MAWB/MBL No\s*:\s*([A-Z0-9]+)",
        "HAWB/HBL No": r"HAWB/HBL No\s*:\s*([^\s]+)",
        "MAWB Date": r"MAWB/MBL No\s*[^\n]*Date\s*:\s*([0-9/]+)",
        "No of Packages": r"No\.?\s*Of\s*Packages\s*:\s*([^\s]+\s+[A-Z]+)",
        "Gross Weight": r"Gross Weight\s*:\s*([^\n]+)",
        "Line No": r"Line No\s*:\s*([^\s]+)",
        "Vessel Name": r"Vessel Name\s*:\s*([^\s]+)",
        "Marks No": r"Marks No\.?\s*:\s*([^\n]+)",
        
        # Invoice Details
        "Invoice No": r"Invoice No\.?\s*:\s*([A-Z0-9/]+)",
        "Invoice Date": r"Invoice No\.?\s*:[^\n]*Date\s*:\s*([0-9/]+)",
        "Invoice Value": r"Invoice Value\s*:\s*([^\n]+)",
        "Term": r"Term\s*:\s*([^\n]+)",
        "Supplier Name": r"(APPOLO\s+EXPORTS\s+LIMITED)",
        "Supplier Address": r"(WORKSHOP[^\n]+HONG\s+KONG)",
        "Freight": r"Freight\s*:\s*([^\n]+)",
        "SVB Ref No": r"SVB Ref\.?\s*No\.?\s*:\s*([^\n]+)",
        "Insurance": r"Insurance\s*:\s*([^\n]+)",
        "SVB Date": r"SVB Date\s*:\s*([^\n]+)",
        "SVB Load Duty": r"SVB Load\s*\(Duty\)\s*:\s*([^\n]+)",
        "PO No": r"PO No\.?\s*:\s*([^\n]+)",
        "Custom House": r"Custom House\s*:\s*([^\n]+)",
        "Provisional/Final": r"Provisional/Final\s*:\s*([^\n]+)",
        "Discount Rate": r"Discount Rate\s*:\s*([^\n]+)",
        "Discount Amount": r"Discount Amount\s*:\s*([^\n]+)",
        "Misc Charges": r"Misc\.?\s*Charges\s*:\s*([^\n]+)",
        "Related": r"Related\s*:\s*([^\n]+)",
        "Exchange Rate": r"Exch\.?\s*Rate\s*:\s*([^\n]+)",
        "Valuation Method": r"Valuation Method\s*:\s*([^\n]+)",
        
        # Container Details
        "Container No": r"Container No\.?\s*:\s*([^\n]+)",
        
        # Totals & Summary
        "BE Gross Amount": r"BE Gross Amount\s+([^\n]+)",
        "Invoice Total Ass Value": r"Invoice Total Ass\.?\s*Value\s*Rs\s+([^\n]+)",
        "Invoice Total Duty": r"Invoice Total Duty\s*Rs\s+([^\n]+)",
        "BE Total Ass Value": r"BE Total Ass\.?\s*Value\s*Rs\s+([^\n]+)",
        "BE Total Duty": r"BE Total Duty\s*Rs\s+([^\n]+)",
        "BCD": r"BCD\s+Rs\s+([^\n]+)",
        "Social Welfare Surcharge": r"Social Welfare Surcharge\s+Rs\s+([^\n]+)",
        "ANTID": r"ANTID\s+Rs\s+([^\n]+)",
        "IGST Amount": r"IGST Amount\s+Rs\s+([^\n]+)",
        "Duty Payable": r"Duty Payable\s*:\s*Rs\s+([^\n]+)",
        "Duty Payable Words": r"(FIVE LAKH[^\n]+ONLY)",
    }
    
    for key, pattern in patterns.items():
        try:
            match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
            if match:
                value = match.group(1) if match.lastindex else match.group(0)
                kv_pairs[key] = value.strip()
            else:
                kv_pairs[key] = ""
        except Exception as e:
            print(f"Error extracting {key}: {e}")
            kv_pairs[key] = ""
    
    # Override with multiline addresses
    if importer_addr:
        kv_pairs["Importer Address"] = importer_addr
    if supplier_addr:
        kv_pairs["Supplier Address"] = supplier_addr
    
    # Merge underscored special fields into regular fields
    field_mapping = {
        "_IGM No": "IGM No",
        "_IGM Date": "IGM Date", 
        "_Inward": "Inward",
        "_Port of Loading": "Port of Loading",
        "_Country of Origin": "Country of Origin",
        "_Country of Consignment": "Country of Consignment",
        "_MAWB/MBL No": "MAWB/MBL No",
        "_HAWB/HBL No": "HAWB/HBL No",
        "_MAWB Date": "MAWB Date",
        "_No of Packages": "No of Packages",
        "_Gross Weight": "Gross Weight",
        "_Line No": "Line No",
        "_Vessel Name": "Vessel Name",
        "_Container No": "Container No",
        "_Importer Name": "Importer Name",
    }
    
    for underscore_key, regular_key in field_mapping.items():
        if underscore_key in kv_pairs:
            if regular_key not in kv_pairs or not kv_pairs[regular_key]:
                kv_pairs[regular_key] = kv_pairs[underscore_key]
            del kv_pairs[underscore_key]
    
    duty_summary = OrderedDict()
    summary_pattern = re.compile(r'([A-Za-z][A-Za-z\s\.\-&/]+?)\s+Rs\s+([\d,]+(?:\.\d+)?)')
    for match in summary_pattern.finditer(text):
        label = match.group(1).strip()
        amount = match.group(2).strip()
        if len(label) < 2:
            continue
        if label.upper().startswith(("INV", "BE ", "DUTY PAYABLE", "FIVE ", "CONTAINER", "INFO TYPE", "STATEMENT")):
            continue
        duty_summary[label] = amount
        if label in kv_pairs and not kv_pairs[label]:
            kv_pairs[label] = amount
    
    if duty_summary:
        kv_pairs["_duty_summary"] = duty_summary
    
    return kv_pairs


def extract_items_from_text(text):
    """Extract item details from Bill of Entry text"""
    items = []
    lines = text.splitlines()
    
    # Find the items section
    start_idx = -1
    for i, line in enumerate(lines):
        if re.search(r"Item Details", line, re.I):
            start_idx = i + 4  # Skip header lines
            break
    
    if start_idx == -1:
        return items
    
    # Group item blocks - each item ends with "IGST Compensation Cess Amount"
    current_item = []
    
    for i in range(start_idx, len(lines)):
        line = lines[i]
        
        if re.match(r'^1\s+\d+\s+\d+\s+', line):
            if current_item:
                items.append(current_item)
            current_item = [line]
        elif current_item:
            current_item.append(line)
            if "IGST Compensation Cess Amount" in line:
                items.append(current_item)
                current_item = []
    
    if current_item:
        items.append(current_item)
    
    # Parse items
    parsed_items = []
    for item_block in items:
        if not item_block:
            continue
        
        first_line = item_block[0] if item_block else ""
        
        # Parse: 1 1 94054900 EMPTY DOWN LIGHT HOUSING ...
        first_match = re.match(r'^(\d+)\s+(\d+)\s+(\d+)\s+(.+?) 00\s*$', first_line)
        if first_match:
            sl_no = first_match.group(2)
            hsn = first_match.group(3)
            desc_raw = first_match.group(4).strip()
            
            # Extract item name and description
            # Format: "ITEM NAME ( DESCRIPTION )" or "ITEM NAME (DESC1) (DESC2) ... (DESCN)"
            # Find the last opening parenthesis to handle nested parentheses
            last_open_paren = desc_raw.rfind('(')
            if last_open_paren > 0:
                item_name = desc_raw[:last_open_paren].strip()
                description = desc_raw[last_open_paren:].strip()
                # Remove outer parentheses from description
                if description.startswith('(') and description.endswith(')'):
                    description = description[1:-1].strip()
            else:
                item_name = desc_raw
                description = ""
            
            # Parse quantity/unit/price line - search for first line matching pattern
            qty = ""
            unit = ""
            unit_price = ""
            assessable_value = None
            cus_duty_rate = None
            exc_duty_rate = None
            igst_rate = None
            igst_comp_rate = None
            other_duties = OrderedDict()
            qty_line_captured = False
            
            qty_pattern_full = re.compile(
                r'^([\d,]+(?:\.\d+)?)\s+([A-Z]+)\s+([\d,]+(?:\.\d+)?)\s+(\d+)(?:\s+[A-Z0-9/.\-]+){0,2}\s+([\d\.]+%)\s+([\d,]+(?:\.\d+)?)'
            )
            qty_pattern_simple = re.compile(r'^([\d,]+(?:\.\d+)?)\s+([A-Z]+)\s+([\d,]+(?:\.\d+)?)')
            duty_pattern = re.compile(
                r'^(?P<label>[A-Za-z][A-Za-z\s/&().-]+?)(?:\s+\d{3}/\d{4}\s+[A-Z0-9-]+)?\s+(?P<rate>\d+(?:\.\d+)?%)\s+(?P<amount>[\d,]+(?:\.\d+)?)$'
            )
            
            for line in item_block:
                stripped = line.strip()
                full_match = qty_pattern_full.match(stripped)
                if full_match:
                    qty = full_match.group(1)
                    unit = full_match.group(2)
                    unit_price = full_match.group(3)
                    cus_duty_rate = parse_percentage(full_match.group(5))
                    qty_line_captured = True
                    break
                if not qty:
                    simple_match = qty_pattern_simple.match(stripped)
                    if simple_match:
                        qty = simple_match.group(1)
                        unit = simple_match.group(2)
                        unit_price = simple_match.group(3)
            
            cif_pattern = re.compile(r'^([\d,]+(?:\.\d+)?)\s+CIF\s+([\d,]+(?:\.\d+)?)', re.IGNORECASE)
            for line in item_block:
                stripped = line.strip()
                cif_match = cif_pattern.match(stripped)
                if cif_match:
                    assessable_value = parse_number(cif_match.group(1))
                    trailing = stripped[cif_match.end():].strip()
                    # Check if "NOEXCISE" is present - if so, excise duty rate is 0
                    if "NOEXCISE" in trailing.upper():
                        exc_duty_rate = 0.0
                    else:
                        trailing_parts = trailing.split()
                        if trailing_parts:
                            possible_rate = trailing_parts[0]
                            rate_value = parse_percentage(possible_rate)
                            if rate_value is not None:
                                exc_duty_rate = rate_value
                    break
            
            for line in item_block:
                stripped = line.strip()
                if "IGST Amount" in stripped:
                    parts = stripped.split()
                    if len(parts) >= 2:
                        candidate = parts[-2]
                        rate_value = parse_percentage(candidate)
                        if rate_value is not None:
                            igst_rate = rate_value
                elif "IGST Compensation Cess Amount" in stripped:
                    parts = stripped.split()
                    if len(parts) >= 2:
                        candidate = parts[-2]
                        rate_value = parse_percentage(candidate)
                        if rate_value is not None:
                            igst_comp_rate = rate_value
                else:
                    duty_match = duty_pattern.match(stripped)
                    if not duty_match:
                        continue
                    if stripped == item_block[0].strip():
                        continue
                    label_clean = duty_match.group('label').strip()
                    if label_clean in ["SQC Details :", "NOEXCISE"]:
                        continue
                    rate_value = parse_percentage(duty_match.group('rate').strip())
                    if label_clean not in other_duties:
                        other_duties[label_clean] = {"rate": rate_value}
            
            parsed_items.append({
                "Sr No": sl_no,
                "Item": item_name,
                "Description of Goods": description,
                "Total Qty": qty,
                "Unit": unit,
                "Price/USD": unit_price,
                "Assessable Value (Rs)": assessable_value,
                "Cus. Duty Rate": cus_duty_rate,
                "Exc. Duty Rate": exc_duty_rate,
                "IGST %": igst_rate,
                "IGST Compensation Cess %": igst_comp_rate,
                "_Duty Details": other_duties,
                "T. Price USD": "",
                "HSN": hsn
            })
    
    return parsed_items


def write_to_excel(text, kv_pairs, tables, output_path, header_image=None):
    """Write all extracted data to Excel"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Items"
    
    # Track temp file for image cleanup
    tmp_path = None
    
    # Extract items
    items = extract_items_from_text(text)
    if items:
        # Collect unique duty labels in encounter order
        duty_labels = []
        duty_label_classes = {}
        for item in items:
            duty_details = item.get("_Duty Details", OrderedDict())
            for label, info in duty_details.items():
                if label not in duty_labels:
                    duty_labels.append(label)
                    duty_label_classes[label] = classify_duty_label(label)

        # Map of amount columns to their metadata (ordered)
        amount_columns = OrderedDict()
        amount_columns["BCD Amount (Rs)"] = {
            "type": "static",
            "label": "Basic Customs Duty (BCD)",
            "class": "bcd",
            "rate_header": "Cus. Duty Rate",
            "duty_label": "Basic Customs Duty (BCD)",
        }
        amount_columns["CVD Amount (Rs)"] = {
            "type": "static",
            "label": "Countervailing Duty (CVD)",
            "class": "bcd_plus_assess",  # CVD is calculated on (Assessable Value + BCD)
            "rate_header": "Exc. Duty Rate",
            "duty_label": "Countervailing Duty (CVD)",
        }

        excluded_labels = {"BCD", "BASIC CUSTOMS DUTY", "CVD", "COUNTERVAILING DUTY", "IGST"}
        for label in duty_labels:
            if label.upper() in excluded_labels:
                continue
            header_name = f"{label} Amount (Rs)"
            amount_columns[header_name] = {
                "type": "extra",
                "label": label,
                "class": duty_label_classes.get(label, "assess"),
                "duty_label": label,
            }

        amount_columns["IGST Amount (Rs)"] = {
            "type": "static",
            "label": "Integrated GST (IGST)",
            "class": "igst",
            "rate_header": "IGST %",
            "duty_label": "Integrated GST (IGST)",
        }

        amount_columns["IGST Compensation Cess Amount (Rs)"] = {
            "type": "static",
            "label": "IGST Compensation Cess",
            "class": "igst_comp",
            "rate_header": "IGST Compensation Cess %",
            "duty_label": "IGST Compensation Cess",
        }

        static_rate_headers = {"Cus. Duty Rate", "Exc. Duty Rate", "IGST %", "IGST Compensation Cess %"}

        headers = [
            "Sr No",
            "Item",
            "Description of Goods",
            "Total Qty",
            "Unit",
            "Price/USD",
            "Assessable Value (Rs)",
            "T. Price USD",
            "Cus. Duty Rate",
            "BCD Amount (Rs)",
            "Exc. Duty Rate",
            "CVD Amount (Rs)",
        ]

        extra_amount_headers = [
            header for header in amount_columns.keys()
            if header not in {"BCD Amount (Rs)", "CVD Amount (Rs)", "IGST Amount (Rs)", "IGST Compensation Cess Amount (Rs)"}
        ]
        headers.extend(extra_amount_headers)
        headers.append("IGST %")
        headers.append("IGST Amount (Rs)")
        headers.append("IGST Compensation Cess %")
        headers.append("IGST Compensation Cess Amount (Rs)")
        headers.append("HSN")
        headers.append("Container No")
        headers.append("Importer Name")
        
        # Add image at the top if it exists
        # Use header_image parameter if provided, otherwise check for image.png first, then img2.jpg as fallback
        image_path = None
        if header_image and os.path.exists(header_image):
            image_path = header_image
        elif os.path.exists("image.png"):
            image_path = "image.png"
        elif os.path.exists("img2.jpg"):
            image_path = "img2.jpg"
        
        if image_path:
            try:
                pil_img = PILImage.open(image_path)
                new_size = (int(16.7 * 90), int(1.74 * 90))
                resized = pil_img.resize(new_size, PILImage.Resampling.LANCZOS)
                # Determine file extension for temp file
                file_ext = '.jpg' if image_path.endswith('.jpg') else '.png'
                with tempfile.NamedTemporaryFile(delete=False, suffix=file_ext) as tmp:
                    resized.save(tmp.name)
                    tmp_path = tmp.name
                img = Image(tmp_path)
                ws.add_image(img, "A1")
            except Exception as e:
                print(f"Warning: Could not add image {image_path}: {e}")
        
        invoice_no = kv_pairs.get("Invoice No", "")
        ws['B10'] = "Invoice No.: " + invoice_no
        
        importer_name = kv_pairs.get("Importer Name", "").strip()
        if importer_name:
            ws['B13'] = "Importer Name: " + importer_name
        importer_address = kv_pairs.get("Importer Address", "").strip()
        if importer_address:
            ws['B14'] = importer_address
        gst_no = kv_pairs.get("Tax Registration No", "").strip()
        if not gst_no:
            gst_no = kv_pairs.get("GSTIN", "").strip()
        ws['B15'] = "GST/Tax Registration No: " + gst_no
        
        port_of_loading = kv_pairs.get("Port of Loading", "").split('\n')[0].strip()
        ws['E13'] = "Port of Loading: " + port_of_loading
        port_of_delivery = kv_pairs.get("Port", "").split()[0] if kv_pairs.get("Port", "") else ""
        ws['E14'] = "Port of Delivery: " + port_of_delivery
        ws['E15'] = "Container No: " + kv_pairs.get("Container No", "")
        shipping_mark = kv_pairs.get("Marks No", "").strip()
        if not shipping_mark or shipping_mark.upper() in ["AS PER B/L", "AS PER BL....", "AS PER BL"]:
            shipping_mark = "N/A"
        ws['E16'] = "Shipping Mark: " + shipping_mark
        ws['E17'] = "Country of Origin: " + kv_pairs.get("Country of Origin", "")
        ws['E18'] = "PKGS No: " + kv_pairs.get("No of Packages", "")
        
        ws.append([])
        for _ in range(19):
            ws.append([])
        
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        header_letters = {}
        rate_columns = {}
        
        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=22, column=col_idx)
            cell.value = header
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border
            col_letter = get_column_letter(col_idx)
            header_letters[header] = col_letter
            
            if header in static_rate_headers:
                rate_columns[header] = header
        
        column_widths = {
            "Sr No": 8,
            "Item": 32,
            "Description of Goods": 50,
            "Total Qty": 12,
            "Unit": 10,
            "Price/USD": 14,
            "Assessable Value (Rs)": 18,
            "T. Price USD": 16,
            "Cus. Duty Rate": 16,
            "BCD Amount (Rs)": 18,
            "Exc. Duty Rate": 16,
            "CVD Amount (Rs)": 18,
            "IGST %": 12,
            "IGST Amount (Rs)": 18,
            "IGST Compensation Cess %": 20,
            "IGST Compensation Cess Amount (Rs)": 28,
            "HSN": 12,
            "Container No": 18,
            "Importer Name": 30,
        }
        for header_name in extra_amount_headers:
            column_widths[header_name] = 20
        
        wrap_headers = {"Description of Goods"}
        assess_col_letter = header_letters.get("Assessable Value (Rs)")
        
        def sum_list(refs):
            cleaned = [ref for ref in refs if ref and ref != "0"]
            if not cleaned:
                return "0"
            if len(cleaned) == 1:
                return cleaned[0]
            return "+".join(cleaned)
        
        for row_idx, item in enumerate(items, start=23):
            amount_cells = []
            for header in headers:
                col_letter = header_letters[header]
                cell = ws[f"{col_letter}{row_idx}"]
                cell.border = thin_border
                
                if header in rate_columns:
                    rate_value = item.get(header)
                    if rate_value is not None:
                        cell.value = rate_value
                        cell.number_format = "0.00%"
                    else:
                        cell.value = ""
                    cell.alignment = Alignment(horizontal="center")
                elif header in amount_columns:
                    info = amount_columns[header]
                    cls = info["class"]  # Get class first, before zero-rate check
                    if info["type"] == "static":
                        rate_value = item.get(info["rate_header"])
                    else:
                        rate_value = item.get("_Duty Details", {}).get(info["label"], {}).get("rate")
                    if rate_value is None:
                        cell.value = ""
                        cell.alignment = Alignment(horizontal="right")
                        continue
                    
                    # Handle zero rates - use formula for special classes that need to be referenced
                    # For classes like bcd_plus_assess (CVD) and bcd_cvd (AIDC), we need formulas
                    # even when rate is 0, so other calculations can reference them
                    if rate_value == 0.0 and cls not in ("bcd_plus_assess", "bcd_cvd"):
                        # For zero rates (except special classes), set to 0 directly
                        cell.value = 0
                        cell.number_format = "#,##0.00"
                        cell.alignment = Alignment(horizontal="right")
                        amount_cells.append((f"{col_letter}{row_idx}", cls))
                        continue
                    
                    assess_ref = f"{assess_col_letter}{row_idx}" if assess_col_letter else None
                    prev_refs = [ref for ref, _cls in amount_cells]
                    prev_sum = sum_list(prev_refs)
                    
                    # Get BCD and CVD references for special calculations
                    # We need to find them from header_letters, not just amount_cells
                    # because zero-rate cells might be set to 0 directly
                    bcd_ref = None
                    cvd_ref = None
                    bcd_header = "BCD Amount (Rs)"
                    cvd_header = "CVD Amount (Rs)"
                    if bcd_header in header_letters:
                        bcd_ref = f"{header_letters[bcd_header]}{row_idx}"
                    if cvd_header in header_letters:
                        cvd_ref = f"{header_letters[cvd_header]}{row_idx}"
                    
                    # Also check amount_cells as backup
                    for ref, c in amount_cells:
                        if c == "bcd" and not bcd_ref:
                            bcd_ref = ref
                        elif c == "bcd_plus_assess" and not cvd_ref:
                            cvd_ref = ref
                    
                    if cls == "sws":
                        # SWS is calculated on (BCD + CVD + AIDC + ...) - all previous duties
                        base_expr = prev_sum
                    elif cls == "igst":
                        # IGST is calculated on (Assessable Value + all previous duties)
                        base_expr = sum_list([assess_ref, prev_sum])
                    elif cls == "igst_comp":
                        # IGST Compensation Cess is calculated on (AV + all duties except IGST and IGST Comp)
                        filtered_refs = [ref for ref, c in amount_cells if c not in ("igst", "igst_comp")]
                        filtered_sum = sum_list(filtered_refs)
                        base_expr = sum_list([assess_ref, filtered_sum])
                    elif cls == "bcd_plus_assess":
                        # CVD is calculated on (Assessable Value + BCD)
                        if assess_ref and bcd_ref:
                            base_expr = sum_list([assess_ref, bcd_ref])
                        elif assess_ref:
                            base_expr = assess_ref
                        else:
                            base_expr = "0"
                    elif cls == "bcd_cvd":
                        # AIDC is calculated on (BCD + CVD)
                        if bcd_ref and cvd_ref:
                            base_expr = sum_list([bcd_ref, cvd_ref])
                        elif bcd_ref:
                            base_expr = bcd_ref
                        else:
                            base_expr = "0"
                    else:
                        # Default: calculate on Assessable Value
                        base_expr = assess_ref if assess_ref else "0"
                    
                    if base_expr == "0":
                        cell.value = "=0"
                    else:
                        rate_literal = f"{rate_value:.6f}".rstrip('0').rstrip('.')
                        if not rate_literal:
                            rate_literal = "0"
                        cell.value = f"=ROUND(({base_expr})*{rate_literal},2)"
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right")
                    amount_cells.append((f"{col_letter}{row_idx}", cls))
                else:
                    if header == "Container No":
                        value = kv_pairs.get("Container No", "")
                    elif header == "Importer Name":
                        value = kv_pairs.get("Importer Name", "")
                    else:
                        value = item.get(header, "")
                    if header == "Assessable Value (Rs)":
                        cell.value = value if value is not None else ""
                        cell.number_format = "#,##0.00"
                        cell.alignment = Alignment(horizontal="right")
                    elif header == "Price/USD":
                        numeric = parse_number(value)
                        if numeric is not None:
                            cell.value = numeric
                            cell.number_format = "#,##0.0000"
                        else:
                            cell.value = value
                        cell.alignment = Alignment(horizontal="right")
                    elif header == "T. Price USD":
                        cell.value = ""
                        cell.alignment = Alignment(horizontal="right")
                    elif header == "Total Qty":
                        numeric = parse_number(value)
                        if numeric is not None:
                            cell.value = numeric
                            cell.number_format = "#,##0.000"
                        else:
                            cell.value = value
                        cell.alignment = Alignment(horizontal="right")
                    elif header in wrap_headers:
                        cell.value = value
                        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                    else:
                        cell.value = value
                        cell.alignment = Alignment(horizontal="left")
        
        # Add formulas for T. Price USD (column = Total Qty × Price/USD)
        # Find the column index for "T. Price USD"
        total_price_col = None
        qty_col = None
        price_col = None
        for idx, header in enumerate(headers, start=1):
            if header == "T. Price USD":
                total_price_col = get_column_letter(idx)
            elif header == "Total Qty":
                qty_col = get_column_letter(idx)
            elif header == "Price/USD":
                price_col = get_column_letter(idx)
        
        # Add formulas to each row
        if total_price_col and qty_col and price_col:
            for row_idx in range(23, 23 + len(items)):
                formula_cell = ws[f'{total_price_col}{row_idx}']
                formula_cell.value = f'={qty_col}{row_idx}*{price_col}{row_idx}'
                formula_cell.border = thin_border
                formula_cell.alignment = Alignment(horizontal="right")
                formula_cell.number_format = "#,##0.00"
        
        # Add Total CIF row after all items
        total_row = 23 + len(items)
        if total_price_col:
            # Write "Total CIF" in column B
            ws[f'B{total_row}'] = "Total CIF"
            ws[f'B{total_row}'].font = Font(bold=True)
            ws[f'B{total_row}'].border = thin_border
            
            # Add SUM formula in T. Price USD column
            ws[f'{total_price_col}{total_row}'] = f'=SUM({total_price_col}23:{total_price_col}{total_row-1})'
            ws[f'{total_price_col}{total_row}'].font = Font(bold=True)
            ws[f'{total_price_col}{total_row}'].border = thin_border
            ws[f'{total_price_col}{total_row}'].alignment = Alignment(horizontal="right")
            ws[f'{total_price_col}{total_row}'].number_format = "#,##0.00"
        
        # Add Total Tax row
        total_tax_row = total_row + 1
        ws[f'B{total_tax_row}'] = "Total Tax (Rs)"
        ws[f'B{total_tax_row}'].font = Font(bold=True)
        ws[f'B{total_tax_row}'].border = thin_border
        
        # Sum all tax amount columns
        tax_col_refs = []
        for header_name, info in amount_columns.items():
            col_letter = header_letters.get(header_name)
            if col_letter:
                tax_col_refs.append(f"{col_letter}23:{col_letter}{total_row-1}")
        
        if tax_col_refs:
            total_tax_formula = f"=SUM({','.join(tax_col_refs)})"
            # Place Total Tax in the first tax column (BCD Amount column)
            first_tax_col = header_letters.get("BCD Amount (Rs)")
            if first_tax_col:
                ws[f'{first_tax_col}{total_tax_row}'] = total_tax_formula
                ws[f'{first_tax_col}{total_tax_row}'].font = Font(bold=True)
                ws[f'{first_tax_col}{total_tax_row}'].border = thin_border
                ws[f'{first_tax_col}{total_tax_row}'].alignment = Alignment(horizontal="right")
                ws[f'{first_tax_col}{total_tax_row}'].number_format = "#,##0.00"
        
        # Add Total with Tax row
        total_with_tax_row = total_tax_row + 1
        ws[f'B{total_with_tax_row}'] = "Total with Tax (Rs)"
        ws[f'B{total_with_tax_row}'].font = Font(bold=True)
        ws[f'B{total_with_tax_row}'].border = thin_border
        
        # Total with Tax = Sum of Assessable Values + Total Tax
        assess_col_letter = header_letters.get("Assessable Value (Rs)")
        if assess_col_letter and first_tax_col:
            total_assessable_formula = f"SUM({assess_col_letter}23:{assess_col_letter}{total_row-1})"
            total_with_tax_formula = f"={total_assessable_formula}+{first_tax_col}{total_tax_row}"
            ws[f'{assess_col_letter}{total_with_tax_row}'] = total_with_tax_formula
            ws[f'{assess_col_letter}{total_with_tax_row}'].font = Font(bold=True)
            ws[f'{assess_col_letter}{total_with_tax_row}'].border = thin_border
            ws[f'{assess_col_letter}{total_with_tax_row}'].alignment = Alignment(horizontal="right")
            ws[f'{assess_col_letter}{total_with_tax_row}'].number_format = "#,##0.00"
        
        # Add "Total in Words" 4 rows after Total with Tax
        if total_price_col:
            words_row = total_with_tax_row + 4
            ws[f'A{words_row}'] = "SAY TOTAL USD:"
            ws[f'A{words_row}'].font = Font(bold=True)
            
            # Calculate total and convert to words
            total_value = 0
            for item in items:
                # Get price from T. Price USD calculation
                qty = item.get("Total Qty", "")
                price = item.get("Price/USD", "")
                try:
                    if qty and price:
                        qty_val = float(str(qty).replace(',', ''))
                        price_val = float(str(price).replace(',', ''))
                        total_value += qty_val * price_val
                except (ValueError, TypeError):
                    pass
            
            # Convert to words
            total_in_words = number_to_words(total_value)
            ws[f'B{words_row}'] = total_in_words
            ws[f'B{words_row}'].font = Font(italic=True)
        
        # Adjust column widths
        for idx, header in enumerate(headers, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = column_widths.get(header, 20)
    
    kv_pairs.pop("_duty_summary", None)
    
    data_start = 23
    data_end = 22 + len(items) if items else 22
    
    if items and data_end >= data_start:
        summary_ws = wb.create_sheet("Duty Summary")
        summary_ws['A1'] = "Duty / Surcharge"
        summary_ws['B1'] = "Calculated Amount (Rs)"
        summary_ws['A1'].font = Font(bold=True)
        summary_ws['B1'].font = Font(bold=True)
        summary_ws['A1'].alignment = Alignment(horizontal="center")
        summary_ws['B1'].alignment = Alignment(horizontal="center")
        summary_ws.column_dimensions['A'].width = 46
        summary_ws.column_dimensions['B'].width = 22
        
        duty_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        summary_entries = []
        for header_name, info in amount_columns.items():
            col = header_letters.get(header_name)
            if not col:
                continue
            amount_range = f"'Items'!${col}${data_start}:${col}${data_end}"
            summary_entries.append({
                "label": info["duty_label"],
                "formula": f"=SUM({amount_range})",
                "is_duty": True,
            })
        
        total_price_col_letter = header_letters.get("T. Price USD")
        if total_price_col_letter:
            amount_range = f"'Items'!${total_price_col_letter}${data_start}:${total_price_col_letter}${data_end}"
            summary_entries.append({
                "label": "Total CIF (USD)",
                "formula": f"=SUM({amount_range})",
                "is_duty": False,
            })
        
        duty_row_indices = []
        row_cursor = 2
        for entry in summary_entries:
            summary_ws[f'A{row_cursor}'] = entry["label"]
            summary_ws[f'B{row_cursor}'] = entry["formula"]
            summary_ws[f'A{row_cursor}'].border = duty_border
            summary_ws[f'B{row_cursor}'].border = duty_border
            summary_ws[f'A{row_cursor}'].alignment = Alignment(horizontal="left", wrap_text=True)
            summary_ws[f'B{row_cursor}'].alignment = Alignment(horizontal="right")
            summary_ws[f'B{row_cursor}'].number_format = "#,##0.00"
            if entry["is_duty"]:
                duty_row_indices.append(row_cursor)
            row_cursor += 1
        
        if duty_row_indices:
            summary_ws[f'A{row_cursor}'] = "Total Duties (Rs)"
            if len(duty_row_indices) == 1:
                total_formula = f"=B{duty_row_indices[0]}"
            else:
                total_formula = f"=SUM({','.join(f'B{idx}' for idx in duty_row_indices)})"
            summary_ws[f'B{row_cursor}'] = total_formula
            summary_ws[f'A{row_cursor}'].border = duty_border
            summary_ws[f'B{row_cursor}'].border = duty_border
            summary_ws[f'A{row_cursor}'].alignment = Alignment(horizontal="left", wrap_text=True)
            summary_ws[f'B{row_cursor}'].alignment = Alignment(horizontal="right")
            summary_ws[f'B{row_cursor}'].number_format = "#,##0.00"
    
    wb.save(output_path)
    print(f"✅ Saved Excel file: {output_path}")
    
    # Clean up temporary image file if it exists
    if tmp_path and os.path.exists(tmp_path):
        try:
            os.unlink(tmp_path)
        except Exception as e:
            print(f"Warning: Could not delete temp file: {e}")


def main(pdf_path):
    """Main extraction function"""
    print("=" * 60)
    print("PDF Text & Key-Value Extractor")
    print("=" * 60)
    
    # Extract data
    print("\n🔍 Extracting text and tables...")
    text, tables = extract_all_data(pdf_path)
    
    # Save raw text
    base = os.path.splitext(pdf_path)[0]
    text_output_path = base + "_extracted.txt"
    with open(text_output_path, "w", encoding="utf-8") as f:
        f.write(text)
    print(f"✅ Saved extracted text: {text_output_path}")
    
    # Extract key-value pairs
    print("\n🔑 Extracting key-value pairs...")
    kv_pairs = extract_key_value_pairs(text)
    print(f"   Extracted {len([v for v in kv_pairs.values() if v])} fields with values")
    
    # Extract tables
    print(f"\n📊 Found {len(tables)} table(s)")
    
    # Write to Excel
    excel_output_path = base + "_extracted.xlsx"
    print(f"\n💾 Writing to Excel...")
    write_to_excel(text, kv_pairs, tables, excel_output_path)
    
    print("\n" + "=" * 60)
    print("✅ Extraction complete!")
    print("=" * 60)
    
    # Print summary
    print("\n📋 Summary:")
    print(f"   Key-Value Pairs: {len([v for v in kv_pairs.values() if v])} fields")
    print(f"   Tables: {len(tables)} tables")
    print(f"\n📂 Output files:")
    print(f"   - {text_output_path}")
    print(f"   - {excel_output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python pdfexcel.py <pdf_file>")
        sys.exit(1)
    
    pdf_path = sys.argv[1]
    if not os.path.exists(pdf_path):
        print(f"Error: File not found: {pdf_path}")
        sys.exit(1)
    
    main(pdf_path)

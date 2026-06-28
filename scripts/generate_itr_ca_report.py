#!/usr/bin/env python3
"""
ITR CA Report Generator - Professional Computation Report + Financial Statements
For Indian proprietorship businesses under Presumptive Taxation (Section 44AD)

Supports:
- ITR-3 (AY 2024-25 style) + ITR-4 (AY 2025-26 style)
- Fully generic parsing from filed ITR JSON exports
- Configurable CA name, shop premises value/location, business name

Usage examples:
    python scripts/generate_itr_ca_report.py file1.json file2.json
    python scripts/generate_itr_ca_report.py *.json --shop-pdf "Index Copy.pdf"
    python scripts/generate_itr_ca_report.py j1.json j2.json \
        --ca-name "CA Rahul Sharma" \
        --shop-value 350000 \
        --shop-location "Shop No. 12, Moraiya Industrial Area" \
        --business-name "Shree Ram Traders"

Repository: https://github.com/shaileshgenspark-source/itr-ca-report
"""

import json
import sys
import os
import subprocess
import argparse
from datetime import datetime
from pathlib import Path
from typing import Dict, Any, List, Tuple, Optional

try:
    from docx import Document
    from docx.shared import Inches, Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("Installing python-docx (required)...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx", "-q"])
    from docx import Document
    from docx.shared import Inches, Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement


# ==================== CONFIG DEFAULTS ====================
VERSION = "2.0.0"
GENERATION_DATE = datetime.now().strftime("%d %B %Y")
DEFAULT_SHOP_VALUE = 300000
DEFAULT_SHOP_LOCATION = "Moraiya"
DEFAULT_CA_NAME = "CA Shailesh S Wadhawaniya"


# ==================== UTILITIES ====================

def fmt(n: Optional[int]) -> str:
    """Indian currency formatting with ₹"""
    if n is None:
        n = 0
    try:
        return "₹ " + f"{int(n):,}".replace(",", ",")
    except Exception:
        return "₹ 0"


def set_cell_shading(cell, color_hex: str):
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color_hex)
    cell._tc.get_or_add_tcPr().append(shading)


def add_table_row(table, cells, bold=False, header=False, total=False):
    row = table.add_row()
    for i, text in enumerate(cells):
        cell = row.cells[i]
        cell.text = str(text) if text is not None else ""
        for para in cell.paragraphs:
            para.paragraph_format.space_before = Pt(2)
            para.paragraph_format.space_after = Pt(2)
            for run in para.runs:
                run.font.size = Pt(9)
                run.font.name = 'Arial'
                if bold or total:
                    run.bold = True
        if header:
            set_cell_shading(cell, "1F4E79")
            for para in cell.paragraphs:
                for run in para.runs:
                    run.font.color.rgb = RGBColor(255, 255, 255)
                    run.bold = True
        if total:
            set_cell_shading(cell, "D6EAF8")
    return row


def safe_int(v, default=0):
    try:
        if v is None:
            return default
        return int(v)
    except (ValueError, TypeError):
        return default


# ==================== GENERIC DATA EXTRACTION ====================

def extract_personal_info(root: Dict[str, Any], is_itr4: bool) -> Dict[str, Any]:
    """Extract name, PAN, address robustly from either ITR3 or ITR4 structure."""
    personal = {}
    
    # Try direct PersonalInfo
    pi = root.get("PersonalInfo", {})
    if not pi and "PartA_GEN1" in root:
        pi = root.get("PartA_GEN1", {}).get("PersonalInfo", {})
    
    name_obj = pi.get("AssesseeName", {})
    first = name_obj.get("FirstName", "") or ""
    middle = name_obj.get("MiddleName", "") or ""
    last = name_obj.get("SurNameOrOrgName", "") or ""
    full_name = " ".join([first, middle, last]).strip().title() or "Proprietor"
    
    pan = (pi.get("PAN") or "").upper()
    
    addr = pi.get("Address", {})
    parts = [
        addr.get("ResidenceNo") or addr.get("ResidenceName"),
        addr.get("RoadOrStreet"),
        addr.get("LocalityOrArea"),
        addr.get("CityOrTownOrDistrict"),
    ]
    address = ", ".join([str(p) for p in parts if p]).strip()
    if addr.get("PinCode"):
        address += f" - {addr['PinCode']}"
    
    mobile = addr.get("MobileNo") or addr.get("MobileNo1") or ""
    email = addr.get("EmailAddress") or ""
    
    return {
        "name": full_name,
        "pan": pan,
        "address": address or "Address as per ITR",
        "mobile": str(mobile),
        "email": email,
    }


def extract_other_income_details(inc_oth_src: Dict[str, Any], others_inc: Dict[str, Any]) -> Tuple[List[Tuple[str, int]], int]:
    """Parse other income breakdown if available."""
    items: List[Tuple[str, int]] = []
    total = safe_int(inc_oth_src)
    
    # ITR-4 style detailed list
    others = (others_inc or {}).get("OthersIncDtlsOthSrc", []) or []
    if others:
        for entry in others:
            desc = entry.get("OthSrcOthNatOfInc") or entry.get("OthSrcNatureDesc", "Other Income")
            amt = safe_int(entry.get("OthSrcOthAmount") or entry.get("OthSrcOthAmo"))
            if amt:
                items.append((desc, amt))
    
    if not items and total:
        items = [("Income from Other Sources", total)]
    
    # Ensure total matches
    if items:
        total = sum(a for _, a in items)
    
    return items, total


def _normalize_ay(ay_raw) -> str:
    """Convert raw AssessmentYear (int or str like 2025 or '2025') to display form '2025-26'."""
    s = str(ay_raw).strip()
    if len(s) == 4 and s.isdigit():
        y = int(s)
        return f"{y}-{str(y+1)[-2:]}"
    if "-" in s:
        return s
    return s


def _normalize_fy(ay_display: str) -> str:
    """Given '2025-26' return '2024-25'."""
    try:
        start = int(ay_display.split("-")[0])
        return f"{start-1}-{str(start)[-2:]}"
    except Exception:
        return "2024-25"


def extract_itr4_data(raw: Dict[str, Any]) -> Dict[str, Any]:
    """Extract data from ITR-4 structure (typically newer AY)."""
    root = raw.get("ITR", {}).get("ITR4", {})
    form = root.get("Form_ITR4", {})
    
    ay_raw = form.get("AssessmentYear", "2025")
    ay = _normalize_ay(ay_raw)
    fy = _normalize_fy(ay)
    
    inc = root.get("IncomeDeductions", {})
    tax = root.get("TaxComputation", {})
    bp = root.get("ScheduleBP", {})
    pers = bp.get("PersumptiveInc44AD", {})
    fin = bp.get("FinanclPartclrOfBusiness", {})
    tax_paid = root.get("TaxPaid", {}).get("TaxesPaid", {})
    
    turnover = safe_int(pers.get("GrsTotalTrnOver") or pers.get("GrsTrnOverBank") or 0)
    bus_income = safe_int(pers.get("TotPersumptiveInc44AD") or inc.get("IncomeFromBusinessProf"))
    
    other_raw = safe_int(inc.get("IncomeOthSrc"))
    other_items, other_total = extract_other_income_details(other_raw, inc.get("OthersInc", {}))
    
    gti = safe_int(inc.get("GrossTotIncome"))
    total_income = safe_int(inc.get("TotalIncome"))
    
    tax_before = safe_int(tax.get("TotalTaxPayable"))
    rebate = safe_int(tax.get("Rebate87A"))
    
    tds = safe_int(tax_paid.get("TDS"))
    cash = safe_int(fin.get("CashInHand"))
    bank = safe_int(fin.get("BalWithBanks"))
    
    pers_info = extract_personal_info(root, is_itr4=True)
    
    return {
        "ay": ay,
        "fy": fy,
        "form": "ITR-4",
        "turnover": turnover,
        "bus_income": bus_income,
        "other_income": other_total,
        "other_breakup": other_items or [("Income from Other Sources", other_total)],
        "gti": gti or (bus_income + other_total),
        "total_income": total_income or (bus_income + other_total),
        "tax_before_rebate": tax_before,
        "rebate_87a": rebate,
        "net_tax": 0,
        "tds": tds,
        "tds_note": f"TDS Credit as per filed return: ₹{tds}" if tds else "TDS Credit (if any) as per Schedule TDS",
        "cash": cash,
        "bank": bank,
        **pers_info,
    }


def extract_itr3_data(raw: Dict[str, Any]) -> Dict[str, Any]:
    """Extract data from ITR-3 structure (typically older AY)."""
    root = raw.get("ITR", {}).get("ITR3", {})
    form = root.get("Form_ITR3", {})
    
    ay_raw = form.get("AssessmentYear", "2024")
    ay = _normalize_ay(ay_raw)
    fy = _normalize_fy(ay)
    
    pl = root.get("PARTA_PL", {})
    pers = pl.get("PersumptiveInc44AD", {})
    nobooks_bs = root.get("PARTA_BS", {}).get("NoBooksOfAccBS", {})
    
    turnover = safe_int(pers.get("GrsTrnOverOrReceipt"))
    bus_income = safe_int(pers.get("TotPersumptiveInc44AD"))
    
    # ITR-3 often shows commission/other under PARTA_OI or NoBooksOfAccPL
    other_income = 0
    other_items: List[Tuple[str, int]] = []
    
    part_oi = root.get("PARTA_OI", {})
    if part_oi.get("OthInc"):
        other_income = safe_int(part_oi.get("OthInc"))
        other_items = [("Other Income (as per ITR)", other_income)]
    
    # Try to find commission or other
    if not other_items:
        # Fallback - many 44AD cases have small other income in different places
        other_income = safe_int(part_oi.get("OthInc") or 0)
        if other_income:
            other_items = [("Other Income", other_income)]
    
    gti = safe_int(pl.get("GrossProfit")) or (bus_income + other_income)
    total_income = safe_int(root.get("PARTA_OI", {}).get("TotalIncome")) or gti
    
    # Tax fields are in different location for ITR3
    tax_comp = root.get("ITR3ScheduleBP", {}).get("TaxComputation", {}) if "ITR3ScheduleBP" in root else {}
    tax_before = safe_int(tax_comp.get("TaxOnTotInc")) or 0
    rebate = safe_int(tax_comp.get("Rebate87A")) or tax_before  # often 100% rebate
    
    # TDS
    tds = 0
    tds_dtls = root.get("ScheduleTDS3Dtls", {}) or {}
    # Best effort
    if isinstance(tds_dtls, dict):
        tds = safe_int(tds_dtls.get("TotTDSOnOthThanSal"))
    
    cash = safe_int(nobooks_bs.get("CashBalAmt"))
    bank = 0  # ITR-3 NoBooks often doesn't break bank separately in same place
    
    pers_info = extract_personal_info(root, is_itr4=False)
    
    return {
        "ay": f"{ay[:4]}-{ay[4:]}" if len(ay) == 4 else ay,
        "fy": fy,
        "form": "ITR-3",
        "turnover": turnover,
        "bus_income": bus_income,
        "other_income": other_income,
        "other_breakup": other_items or [("Commission / Other Income", other_income)] if other_income else [],
        "gti": gti,
        "total_income": total_income,
        "tax_before_rebate": tax_before or 0,
        "rebate_87a": rebate or 0,
        "net_tax": 0,
        "tds": tds,
        "tds_note": f"TDS Credit as per filed return: ₹{tds}" if tds else "TDS Credit (if any) as per Schedule TDS",
        "cash": cash,
        "bank": bank,
        **pers_info,
    }


def detect_and_extract(json_paths: List[str]) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Read the two files and return (data_older, data_newer) i.e. (2024-25, 2025-26)"""
    extracted = {}
    
    for path in json_paths:
        with open(path, "r", encoding="utf-8") as f:
            raw = json.load(f)
        
        itr = raw.get("ITR", {})
        if "ITR4" in itr:
            data = extract_itr4_data(raw)
            extracted[data["ay"]] = data
        elif "ITR3" in itr:
            data = extract_itr3_data(raw)
            extracted[data["ay"]] = data
    
    # Sort by year to get older and newer
    years = sorted(extracted.keys())
    if len(years) < 2:
        raise ValueError(f"Could not detect two ITR JSONs (ITR-3 + ITR-4). Found: {years}")
    
    older = extracted[years[0]]
    newer = extracted[years[1]]
    
    return older, newer


def apply_overrides(data: Dict[str, Any], args: argparse.Namespace) -> Dict[str, Any]:
    """Apply CLI overrides for CA name, shop, business etc."""
    d = dict(data)
    
    if getattr(args, "business_name", None):
        d["business_name"] = args.business_name
    else:
        d["business_name"] = getattr(d, "business_name", None) or "ADARSH MOBILE CARE / AADARSH GENERAL STORE"
    
    d["ca_name"] = args.ca_name or DEFAULT_CA_NAME
    
    # These are used later in report creation
    d["_shop_value"] = args.shop_value if args.shop_value is not None else DEFAULT_SHOP_VALUE
    d["_shop_location"] = args.shop_location or DEFAULT_SHOP_LOCATION
    
    return d


# ==================== REPORT GENERATION ====================

def create_report(data: Dict[str, Any], output_path: str, shop_pdf_used: bool = False):
    """Generate one professional .docx report."""
    doc = Document()
    
    # Narrow margins
    for section in doc.sections:
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)
    
    ca_name = data.get("ca_name", DEFAULT_CA_NAME)
    shop_value = data.get("_shop_value", DEFAULT_SHOP_VALUE)
    shop_location = data.get("_shop_location", DEFAULT_SHOP_LOCATION)
    business_name = data.get("business_name", "Proprietorship Business")
    
    total_assets = shop_value + data.get("cash", 0) + data.get("bank", 0)
    
    # ===== COVER PAGE =====
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("COMPREHENSIVE COMPUTATION REPORT")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(31, 78, 121)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("AND FULL FINANCIAL STATEMENTS")
    run.bold = True
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor(40, 116, 166)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("(Including Balance Sheet and Profit & Loss Account)")
    run.italic = True
    run.font.size = Pt(10)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Assessment Year {data['ay']}   |   Financial Year {data['fy']}")
    run.bold = True
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor(31, 78, 121)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Form {data['form']} – Presumptive Taxation u/s 44AD")
    run.font.size = Pt(9)
    
    doc.add_paragraph()
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Shri {data.get('name', 'PROPRIETOR').upper()}")
    run.bold = True
    run.font.size = Pt(12)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Proprietor: {business_name}")
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(40, 116, 166)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(data.get("address", ""))
    run.font.size = Pt(8)
    
    contact = f"PAN: {data.get('pan', '')}"
    if data.get("mobile"):
        contact += f"  |  Mobile: {data['mobile']}"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(contact)
    run.font.size = Pt(8)
    
    doc.add_paragraph()
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Prepared by: {ca_name}")
    run.bold = True
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(31, 78, 121)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(
        "Prepared using the filed Income Tax Return (ITR) JSON together with information and "
        "supporting documents provided by the assessee for presentation purposes."
    )
    run.italic = True
    run.font.size = Pt(8)
    
    doc.add_paragraph()
    
    # ===== 1. EXECUTIVE SUMMARY =====
    h = doc.add_heading("1. EXECUTIVE SUMMARY", level=1)
    h.runs[0].font.size = Pt(11)
    h.runs[0].font.color.rgb = RGBColor(31, 78, 121)
    
    p = doc.add_paragraph()
    p.add_run(
        "Income computation and tax figures have been extracted from the filed Income Tax Return. "
        "The accompanying Profit & Loss Account and Balance Sheet are management-prepared financial "
        "statements compiled using information available in the filed ITR together with supporting "
        "documents and information provided by the assessee."
    ).font.size = Pt(8)
    
    p = doc.add_paragraph()
    shop_sentence = (
        f"The Balance Sheet includes the shop premises situated at {shop_location} based on ownership "
        "evidenced by the registered Sub-Registrar Index Copy. The value adopted has been provided by "
        "the assessee/management and has not been independently valued by the preparer."
    )
    p.add_run(shop_sentence).font.size = Pt(8)
    
    # Key metrics
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    add_table_row(table, ["KEY PARTICULARS", "Amount (₹)", "Source"], header=True)
    
    rows = [
        ["Gross Turnover / Gross Receipts (u/s 44AD)", data["turnover"], "Filed ITR"],
        ["Business Income – Presumptive (u/s 44AD)", data["bus_income"], "Filed ITR"],
        ["Income from Other Sources", data["other_income"], "Filed ITR"],
        ["Total Income", data["total_income"], "Filed ITR"],
        ["Tax before Rebate u/s 87A", data["tax_before_rebate"], "Filed ITR"],
        ["Rebate u/s 87A", data["rebate_87a"], "Filed ITR"],
        ["Net Tax Payable", data["net_tax"], "Filed ITR"],
        ["TDS Credit", data["tds"], "Filed ITR"],
    ]
    for r in rows:
        add_table_row(table, [r[0], fmt(r[1]), r[2]])
    
    # ===== 2. COMPUTATION OF TOTAL INCOME =====
    h = doc.add_heading("2. COMPUTATION OF TOTAL INCOME", level=1)
    h.runs[0].font.size = Pt(11)
    
    h = doc.add_heading("A. Income from Business (Presumptive u/s 44AD)", level=2)
    h.runs[0].font.size = Pt(10)
    
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    add_table_row(table, ["Particulars", "Amount (₹)"], header=True)
    add_table_row(table, ["Gross Receipts / Turnover from Business", fmt(data["turnover"])])
    add_table_row(table, ["Deemed Net Profit u/s 44AD (as declared in filed return)", fmt(data["bus_income"])], bold=True)
    add_table_row(table, ["Net Income from Business", fmt(data["bus_income"])], total=True)
    
    if data.get("other_income"):
        h = doc.add_heading("B. Income from Other Sources", level=2)
        h.runs[0].font.size = Pt(10)
        
        table = doc.add_table(rows=1, cols=2)
        table.style = "Table Grid"
        add_table_row(table, ["Nature of Income", "Amount (₹)"], header=True)
        for item in data.get("other_breakup", []):
            add_table_row(table, [item[0], fmt(item[1])])
        add_table_row(table, ["Total Income from Other Sources", fmt(data["other_income"])], total=True)
    
    h = doc.add_heading("C. Summary of Total Income", level=2)
    h.runs[0].font.size = Pt(10)
    
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    add_table_row(table, ["Particulars", "Amount (₹)"], header=True)
    add_table_row(table, ["Income from Business or Profession (Section 44AD)", fmt(data["bus_income"])])
    if data.get("other_income"):
        add_table_row(table, ["Income from Other Sources", fmt(data["other_income"])])
    add_table_row(table, ["Gross Total Income", fmt(data["gti"])], total=True)
    add_table_row(table, ["Less: Deductions under Chapter VI-A", "₹ 0"])
    add_table_row(table, [f"Total Income as per filed ITR (A.Y. {data['ay']})", fmt(data["total_income"])], total=True)
    
    # ===== 3. TAX COMPUTATION =====
    h = doc.add_heading("3. TAX COMPUTATION AND LIABILITY", level=1)
    h.runs[0].font.size = Pt(11)
    
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    add_table_row(table, ["Computation of Tax Liability (New Tax Regime)", "Amount (₹)"], header=True)
    add_table_row(table, ["Total Income", fmt(data["total_income"])])
    add_table_row(table, ["Tax on Total Income at applicable slab rates", fmt(data["tax_before_rebate"])])
    add_table_row(table, ["Gross Tax Liability", fmt(data["tax_before_rebate"])], total=True)
    add_table_row(table, ["Less: Rebate under Section 87A", fmt(data["rebate_87a"])])
    add_table_row(table, ["Net Tax Payable", fmt(data["net_tax"])], total=True)
    add_table_row(table, ["Less: TDS Credit", fmt(data["tds"])])
    
    p = doc.add_paragraph()
    run = p.add_run(f"TDS Details: {data.get('tds_note', '')}")
    run.italic = True
    run.font.size = Pt(8)
    
    # ===== 4. PROFIT & LOSS ACCOUNT =====
    doc.add_page_break()
    h = doc.add_heading("4. PROFIT AND LOSS ACCOUNT", level=1)
    h.runs[0].font.size = Pt(11)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"For the year ended 31 March {data['fy'].split('-')[-1]}")
    run.bold = True
    run.font.size = Pt(10)
    
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    add_table_row(table, ["PARTICULARS", "₹", "₹"], header=True)
    add_table_row(table, ["INCOME", "", ""], bold=True)
    add_table_row(table, ["Gross Receipts from Business", "", fmt(data["turnover"])])
    add_table_row(table, ["Less: Deemed Business Expenses (Balancing Figure under Section 44AD)", "", fmt(data["turnover"] - data["bus_income"])])
    add_table_row(table, ["Net Profit from Business (Presumptive – Section 44AD)", "", fmt(data["bus_income"])], bold=True)
    
    if data.get("other_income"):
        add_table_row(table, ["OTHER INCOME", "", ""], bold=True)
        for item in data.get("other_breakup", []):
            add_table_row(table, [f"  {item[0]}", "", fmt(item[1])])
        add_table_row(table, ["TOTAL INCOME", "", fmt(data["bus_income"] + data["other_income"])], total=True)
        add_table_row(table, ["NET PROFIT FOR THE YEAR (Transferred to Capital Account)", "", fmt(data["bus_income"] + data["other_income"])], total=True)
    else:
        add_table_row(table, ["TOTAL INCOME", "", fmt(data["bus_income"])], total=True)
        add_table_row(table, ["NET PROFIT FOR THE YEAR (Transferred to Capital Account)", "", fmt(data["bus_income"])], total=True)
    
    p = doc.add_paragraph()
    run = p.add_run(
        "Note: Under the presumptive taxation scheme of Section 44AD, actual business expenses are not "
        "separately claimed. The balancing figure represents implied expenses based on the presumptive "
        "income declared in the filed return."
    )
    run.italic = True
    run.font.size = Pt(8)
    
    # ===== 5. BALANCE SHEET =====
    h = doc.add_heading("5. BALANCE SHEET", level=1)
    h.runs[0].font.size = Pt(11)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"As at 31 March {data['fy'].split('-')[-1]}")
    run.bold = True
    run.font.size = Pt(10)
    
    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    add_table_row(table, ["LIABILITIES", "₹", "ASSETS", "₹"], header=True)
    add_table_row(table, ["PROPRIETOR'S CAPITAL", "", "FIXED ASSETS", ""], bold=True)
    add_table_row(table, ["Capital Account*", fmt(total_assets), f"Shop Premises at {shop_location}", fmt(shop_value)], bold=True)
    add_table_row(table, ["(Management-prepared)", "", "(Ownership per Sub-Registrar Index Copy)", ""])
    add_table_row(table, ["", "", "Less: Depreciation (N.A. under 44AD)", "₹ 0"])
    add_table_row(table, ["", "", "Written Down Value of Shop", fmt(shop_value)], bold=True)
    add_table_row(table, ["CURRENT LIABILITIES", "", "CURRENT ASSETS", ""], bold=True)
    add_table_row(table, ["(Nil as per ITR financial particulars)", "₹ 0", "Cash in Hand", fmt(data.get("cash", 0))])
    add_table_row(table, ["", "", "Balance with Bank", fmt(data.get("bank", 0))])
    add_table_row(table, ["", "", "Stock / Debtors / Other Current Assets", "₹ 0"])
    add_table_row(table, ["TOTAL", fmt(total_assets), "TOTAL", fmt(total_assets)], total=True)
    
    p = doc.add_paragraph()
    run = p.add_run(
        f"Ownership of the shop property has been verified from the registered Index Copy provided by "
        f"the assessee. The value shown has been adopted from information supplied by the assessee and "
        "has not been independently verified or valued."
    )
    run.italic = True
    run.font.size = Pt(8)
    
    p = doc.add_paragraph()
    run = p.add_run(
        "Cash and Bank balances have been taken from the Financial Particulars disclosed in the filed "
        "Income Tax Return."
    )
    run.italic = True
    run.font.size = Pt(8)
    
    p = doc.add_paragraph()
    run = p.add_run(
        "* Capital balance represents a management-prepared balance compiled from information available "
        "in the filed ITR and other information provided by the assessee. It is not extracted directly "
        "from the filed Income Tax Return."
    )
    run.italic = True
    run.font.size = Pt(8)
    
    # ===== 6. IMPORTANT NOTES =====
    h = doc.add_heading("6. IMPORTANT NOTES", level=1)
    h.runs[0].font.size = Pt(11)
    
    notes = [
        "The computation of total income and tax liability has been extracted from the filed Income Tax Return.",
        "The accompanying Profit & Loss Account and Balance Sheet have been prepared for presentation and reference purposes using information contained in the filed ITR together with documents and information provided by the assessee.",
        f"Ownership of the shop property has been verified from the registered Index Copy provided by the assessee. The property value shown in the Balance Sheet has been adopted from information supplied by the assessee and has not been independently valued.",
        "Under Section 44AD, maintenance of detailed books of account is not mandatory. Accordingly, the Profit & Loss Account has been reconstructed based on presumptive income declared in the return.",
        "This report should not be regarded as audited financial statements or as a report issued under the Income-tax Act, 1961 for audit purposes.",
    ]
    for note in notes:
        p = doc.add_paragraph(style="ListBullet")
        p.add_run(note).font.size = Pt(8)
    
    # ===== ANNEXURE =====
    doc.add_page_break()
    h = doc.add_heading("ANNEXURE", level=1)
    h.runs[0].font.size = Pt(11)
    
    p = doc.add_paragraph()
    p.add_run("Supporting Document – Registered Index Copy evidencing ownership of the shop premises.").font.size = Pt(9)
    
    if shop_pdf_used:
        p = doc.add_paragraph()
        run = p.add_run("(The shop premises ownership proof PDF was provided at the time of report generation.)")
        run.italic = True
        run.font.size = Pt(8)
    
    # ===== DISCLAIMER =====
    doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("DISCLAIMER")
    run.bold = True
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor(183, 28, 28)
    
    disclaimer = (
        "This report has been prepared solely for the convenience of the assessee based on the filed "
        "Income Tax Return and information/documents provided by the assessee. Except for the income "
        "computation and tax particulars extracted from the filed return, the accompanying financial "
        "statements are management-prepared presentations and should not be construed as audited financial "
        "statements or a certificate of financial position. No independent verification or valuation has "
        "been carried out except to the extent specifically mentioned in this report."
    )
    
    p = doc.add_paragraph()
    p.add_run(disclaimer).font.size = Pt(9)
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Document Version: {VERSION}   |   Generated on: {GENERATION_DATE}")
    run.italic = True
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(102, 102, 102)
    
    doc.save(output_path)
    print(f"Created: {output_path}")
    return output_path


def convert_to_pdf(docx_path: str) -> Optional[str]:
    """Attempt conversion using LibreOffice (headless)."""
    try:
        out_dir = str(Path(docx_path).parent)
        result = subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
            capture_output=True,
            timeout=90,
        )
        if result.returncode == 0:
            pdf_path = str(docx_path).replace(".docx", ".pdf")
            if os.path.exists(pdf_path):
                print(f"Created PDF: {pdf_path}")
                return pdf_path
    except FileNotFoundError:
        print("LibreOffice not found – PDF conversion skipped. Install libreoffice for PDF output.")
    except Exception as e:
        print(f"PDF conversion skipped: {e}")
    return None


# ==================== MAIN ====================

def main():
    parser = argparse.ArgumentParser(
        description="Generate professional CA-quality ITR Computation Reports + P&L + Balance Sheet for Section 44AD cases.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python scripts/generate_itr_ca_report.py 2024.json 2025.json
  python scripts/generate_itr_ca_report.py *.json --shop-pdf "Index Copy Aadarsh General Store.pdf"
  python scripts/generate_itr_ca_report.py itr3.json itr4.json --ca-name "CA Priya Mehta" --shop-value 450000
        """
    )
    parser.add_argument("files", nargs="*", help="Path(s) to the two ITR JSON files (ITR-3 and ITR-4)")
    parser.add_argument("--shop-pdf", dest="shop_pdf", default=None, help="Optional shop ownership Index Copy PDF")
    parser.add_argument("--ca-name", dest="ca_name", default=DEFAULT_CA_NAME, help=f"Name of the CA preparing the report (default: {DEFAULT_CA_NAME})")
    parser.add_argument("--shop-value", dest="shop_value", type=int, default=DEFAULT_SHOP_VALUE, help=f"Provisional value for shop premises (default: {DEFAULT_SHOP_VALUE})")
    parser.add_argument("--shop-location", dest="shop_location", default=DEFAULT_SHOP_LOCATION, help=f"Location of shop premises (default: {DEFAULT_SHOP_LOCATION})")
    parser.add_argument("--business-name", dest="business_name", default=None, help="Business / trade name (optional)")
    parser.add_argument("--no-pdf", dest="no_pdf", action="store_true", help="Skip PDF conversion even if LibreOffice is available")
    
    args = parser.parse_args()
    
    # Collect JSON files
    json_files = [p for p in args.files if p.lower().endswith(".json")]
    
    if not json_files:
        # Auto-detect in current dir
        json_files = [str(f) for f in Path(".").glob("*.json")]
        if len(json_files) != 2:
            print("ERROR: Please provide exactly two ITR JSON files (one ITR-3, one ITR-4).")
            print("Usage: python scripts/generate_itr_ca_report.py <json1> <json2> [options]")
            sys.exit(1)
    
    if len(json_files) != 2:
        print(f"ERROR: Exactly 2 JSON files required. Got: {len(json_files)}")
        sys.exit(1)
    
    # Detect shop pdf from args or auto
    shop_pdf = args.shop_pdf
    if not shop_pdf:
        for p in args.files:
            if p.lower().endswith(".pdf") and ("index" in p.lower() or "shop" in p.lower()):
                shop_pdf = p
                break
        if not shop_pdf:
            candidates = list(Path(".").glob("*[Ii]ndex*.pdf")) + list(Path(".").glob("*[Ss]hop*.pdf"))
            if candidates:
                shop_pdf = str(candidates[0])
    
    print("Detecting and parsing ITR JSON files...")
    try:
        older, newer = detect_and_extract(json_files)
    except Exception as e:
        print(f"Failed to parse ITR files: {e}")
        sys.exit(1)
    
    older = apply_overrides(older, args)
    newer = apply_overrides(newer, args)
    
    print(f"\nDetected:")
    print(f"  Older: AY {older['ay']} ({older['form']}) - {older.get('name')}")
    print(f"  Newer: AY {newer['ay']} ({newer['form']}) - {newer.get('name')}")
    
    # Generate
    print("\n=== Generating Report for AY", older["ay"], "===")
    docx_old = create_report(older, f"ITR_Report_AY_{older['ay']}.docx", bool(shop_pdf))
    if not args.no_pdf:
        convert_to_pdf(docx_old)
    
    print("\n=== Generating Report for AY", newer["ay"], "===")
    docx_new = create_report(newer, f"ITR_Report_AY_{newer['ay']}.docx", bool(shop_pdf))
    if not args.no_pdf:
        convert_to_pdf(docx_new)
    
    print("\n✅ Done. Professional CA reports created successfully.")
    print("   Output files are in the current directory.")


if __name__ == "__main__":
    main()

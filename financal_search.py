import os
import re
import json
import base64
import requests
import fitz  # PyMuPDF
import pandas as pd
import xlsxwriter
from dotenv import load_dotenv
import google.generativeai as genai
from typing import Dict, Any, Optional, Tuple, List
import time
import difflib
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel
import httpx
from openai import AsyncOpenAI  # <-- Change this to AsyncOpenAI
import os
import httpx
# =========================
# 0. ENV SETUP
# =========================
load_dotenv()

# Perplexity API
client_perplexity = AsyncOpenAI( # <-- Change this to AsyncOpenAI
    api_key=os.getenv("PERPLEXITY_API_KEY"),
    base_url="https://api.perplexity.ai"
)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
    "Accept": "application/pdf"
}

# --- GOOGLE GEMINI SETUP ---
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY") 
if not GEMINI_API_KEY:
    raise ValueError("Missing GEMINI_API_KEY Environment Variable.")

genai.configure(api_key=GEMINI_API_KEY)
MODEL_NAME = "gemini-2.5-flash" 

print(f"🔧 Configuration: Using Google {MODEL_NAME}")

# =========================
# CONFIG: REPORT MAPPING
# =========================
REPORT_MAPPING = {
    "income_statement": "income_statement",
    "profit_and_loss": "income_statement",
    "consolidated_income_statement": "income_statement",
    "consolidated_statement_of_profit_or_loss": "income_statement",
    
    "balance_sheet": "balance_sheet",
    "financial_position": "balance_sheet",
    "consolidated_balance_sheet": "balance_sheet",
    "consolidated_statement_of_financial_position": "balance_sheet",
    
    "cash_flow": "cash_flow_statement",
    "cash_flow_statement": "cash_flow_statement",
    "consolidated_statement_of_cash_flows": "cash_flow_statement",
    
    "equity": "changes_in_equity",
    "changes_in_equity": "changes_in_equity",
    "consolidated_statement_of_changes_in_equity": "changes_in_equity",
    
    # Allow tax sections to be mapped if extracted
    "tax_note": "tax_analysis", 
    "taxation": "tax_analysis"
}

# =========================
# 1. PDF UTILITIES
# =========================
async def find_report_page(company, year):  # <-- Add async
    query = f"Find the direct PDF link for the {company} {year} annual report. Return ONLY the URL."
    try:
        # <-- Add await here
        response = await client_perplexity.chat.completions.create(
            model="sonar-pro",
            messages=[{"role": "user", "content": query}]
        )
        text = response.choices[0].message.content.strip()
        print(f"🧠 Perplexity Response: {text}")  # <-- Debug log to see what the LLM actually said
        return extract_pdf_from_text(text)
    except Exception as e:
        print(f"❌ Error finding report with Perplexity: {e}")
        return None

def validate_pdf_content(pdf_path: str) -> bool:
    try:
        doc = fitz.open(pdf_path)
        scan_text = ""
        for i in range(min(3, len(doc))):
            scan_text += doc[i].get_text().lower() + "\n"
        doc.close()

        red_flags = ["notice of annual general meeting", "proxy form", "voting form"]
        for flag in red_flags:
            if flag in scan_text:
                print(f"⚠️ Validation Failed: Found '{flag}' in PDF.")
                return False
        return True
    except Exception as e:
        print(f"❌ Error validating PDF: {e}")
        return False        

def extract_pdf_from_text(text):
    match = re.search(r'(https?://[^\s<>"]+?\.pdf)', text, re.IGNORECASE)
    return match.group(1) if match else None

# def download_pdf(pdf_url, filename):
#     print(f"📥 Downloading PDF: {pdf_url}")
#     with requests.get(pdf_url, headers=HEADERS, stream=True, timeout=60) as r:
#         r.raise_for_status()
#         with open(filename, "wb") as f:
#             for chunk in r.iter_content(10240):
#                 f.write(chunk)


async def download_pdf(pdf_url, filename):
    print(f"📥 Downloading PDF asynchronously: {pdf_url}")
    # httpx is designed for async web frameworks like FastAPI
    async with httpx.AsyncClient() as client:
        # 90 second timeout, similar to requests
        response = await client.get(pdf_url, headers=HEADERS, timeout=90.0)
        response.raise_for_status()
        
        with open(filename, "wb") as f:
            f.write(response.content)


            

def pdf_page_to_base64(doc: fitz.Document, page_num: int) -> str:
    page = doc.load_page(page_num)
    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
    img_data = pix.tobytes("png")
    return base64.b64encode(img_data).decode("utf-8")


# =========================
# 2. SMART NAVIGATION & DRILL DOWN LOGIC
# =========================
def find_toc_page(doc: fitz.Document, start_search_at: int = 0) -> Tuple[int, str]:
    search_limit = min(start_search_at + 20, len(doc))
    print(f"🕵️‍♀️ Scanning for ToC starting from page {start_search_at} (Local Heuristic)...")
    
    for i in range(start_search_at, search_limit):
        text = doc[i].get_text()
        lines = [line.strip().lower() for line in text.split('\n') if line.strip()]
        
        header_found = False
        for line in lines[:15]:
            if line in ["contents", "table of contents", "index", "annual report contents"]:
                header_found = True
                break
            if "contents" in line and len(line) < 40: 
                header_found = True
                break
        
        lines_ending_in_digits = sum(1 for line in lines if re.search(r'\d+$', line))
        
        if header_found or lines_ending_in_digits > 5:
            print(f"📍 MATCH: Found ToC on Physical Page {i+1}")
            return i, text

    print("⚠️ No ToC found via heuristics.")
    return -1, ""

def get_financial_section_range(toc_text: str) -> Dict[str, Any]:
    prompt = f"""
    Analyze this Table of Contents text.
    Find the **Start Page** for the main financial data section.
    
    **PRIORITY ORDER (Pick the first one found):**
    1. "Financial Report"
    2. "Financial Statements"
    3. "Consolidated Financial Statements"
    4. "Consolidated Income Statement"
    
    **OUTPUT JSON:**
    {{
      "start_page": <integer_found_in_text>,
      "detected_section_name": "<exact_text_of_the_line_item>" 
    }}
    
    TEXT:
    {toc_text[:10000]}
    """
    try:
        model = genai.GenerativeModel(MODEL_NAME)
        result = model.generate_content(prompt, generation_config=genai.GenerationConfig(response_mime_type="application/json"))
        clean_json = result.text.replace("```json", "").replace("```", "").strip()
        return json.loads(clean_json)
    except Exception as e:
        print(f"Gemini Error (ToC): {e}")
        return {}

def find_start_page_by_content(doc: fitz.Document, target_logical_page: int) -> int:
    total_pages = len(doc)
    pages_to_check = sorted(list(set(
        list(range(max(0, target_logical_page - 5), min(total_pages, target_logical_page + 10))) +
        list(range(max(0, int(target_logical_page/2) - 5), min(total_pages, int(target_logical_page/2) + 10)))
    )))

    model = genai.GenerativeModel(MODEL_NAME)

    for i in pages_to_check:
        text = doc[i].get_text()
        if len(text) < 100: continue
        if "consolidated" not in text.lower(): continue 

        prompt = f"""
        Does this page contain the **START** of the Main **Consolidated** Financial Statements?
        Return JSON: {{"is_statement_start": true}} or {{"is_statement_start": false}}
        PAGE TEXT:
        {text[:5000]}
        """
        try:
            result = model.generate_content(prompt, generation_config=genai.GenerationConfig(response_mime_type="application/json"))
            data = json.loads(result.text)
            if data.get("is_statement_start"):
                return i 
        except:
            continue
            
    return int(target_logical_page / 2) if target_logical_page > total_pages else target_logical_page

def is_page_toc(text: str) -> bool:
    """
    Helper to detect if a specific page text looks like a Table of Contents.
    Used for the recursive drill-down logic.
    """
    text_lower = text.lower()
    
    # Heuristic: Must have "Contents" or "Index" AND multiple lines ending in digits
    if "contents" in text_lower[:500] or "index" in text_lower[:500]:
        # Count lines ending in numbers (page references)
        lines_with_page_nums = len(re.findall(r'\.{3,}\s*\d+', text)) + len(re.findall(r'\s+\d{1,3}\s*$', text, re.MULTILINE))
        if lines_with_page_nums > 3:
            return True
            
    return False

def is_potential_report_page(text: str) -> bool:
    text_lower = text.lower()
    keywords = [
        "consolidated", "balance sheet", "financial position", "income statement", 
        "profit", "loss", "equity", "cash flow", "tax", "financial report",
        "assets", "liabilities", "continued"
    ]
    if any(k in text_lower for k in keywords):
        digit_count = sum(c.isdigit() for c in text)
        if digit_count > 10: 
            return True
    return False


# =========================
# 3. EXTRACTION (DOUBLE SPREAD SUPPORT)
# =========================
def extract_nested_financial_data(doc: fitz.Document, page_num: int) -> List[Dict[str, Any]]:
    base64_image = pdf_page_to_base64(doc, page_num)
    
    system_prompt = """
    You are an expert financial auditor. Analyze the image.
    
    **CRITICAL: DOUBLE PAGE SPREAD DETECTION**
    This image might show TWO logical pages side-by-side. Extract ALL Primary Financial Statements.
    
    **OUTPUT FORMAT:**
    Return a **LIST** of JSON objects.
    
    **JSON SCHEMA:**
    [
      {
        "statement_type": "income_statement",
        "sections": [ { "section_name": "Revenue", "items": [...] } ]
      }
    ]
    """
    try:
        model = genai.GenerativeModel(MODEL_NAME)
        response = model.generate_content(
            [{'mime_type': 'image/png', 'data': base64_image}, system_prompt],
            generation_config=genai.GenerationConfig(response_mime_type="application/json")
        )
        data = json.loads(response.text)
        if isinstance(data, dict):
            return [data]
        return data
    except Exception as e:
        print(f"Gemini Extraction Error Page {page_num + 1}: {e}")
        return []

def merge_nested_data(final_result: Dict, new_data: Dict) -> Dict:
    if not new_data or "sections" not in new_data or not new_data["sections"]:
        return final_result

    raw_val = new_data.get("statement_type")
    raw_type = str(raw_val or "unknown").lower().strip().replace(" ", "_")
    
    target_key = None
    for map_key, map_val in REPORT_MAPPING.items():
        if map_key in raw_type:
            target_key = map_val
            break
            
    if not target_key:
        matches = difflib.get_close_matches(raw_type, REPORT_MAPPING.keys(), n=1, cutoff=0.6)
        if matches:
            target_key = REPORT_MAPPING[matches[0]]
    
    if not target_key:
        print(f"    -> New Report Type Found: '{raw_type}'. Adding to results.")
        target_key = raw_type 
    
    if target_key not in final_result:
        final_result[target_key] = []
        
    print(f"    -> Accepted: Merging into '{target_key}' ({len(new_data['sections'])} sections)")
    final_result[target_key].extend(new_data["sections"])
            
    return final_result


# =========================
# 4. EXCEL EXPORT
# =========================
def save_formatted_excel(final_result: Dict, output_dir: str, base_filename: str):
    excel_path = os.path.join(output_dir, f"{base_filename}.xlsx")
    print(f"📊 Generating Excel: {excel_path}...")
    
    writer = pd.ExcelWriter(excel_path, engine='xlsxwriter')
    workbook = writer.book
    
    fmt_header_main = workbook.add_format({'bold': True, 'font_size': 12, 'bg_color': '#4472C4', 'font_color': 'white', 'border': 1})
    fmt_section_title = workbook.add_format({'bold': True, 'font_size': 11, 'bg_color': '#D9E1F2', 'indent': 0})
    fmt_subsection_title = workbook.add_format({'bold': True, 'italic': True, 'font_size': 10, 'bg_color': '#EAEAEA', 'indent': 1})
    fmt_item = workbook.add_format({'indent': 2, 'num_format': '#,##0.0'}) 
    fmt_subtotal_label = workbook.add_format({'bold': True, 'top': 1, 'bg_color': '#F2F2F2', 'indent': 1})
    fmt_subtotal = workbook.add_format({'bold': True, 'top': 1, 'bg_color': '#F2F2F2', 'num_format': '#,##0.0'})

    for key, sections in final_result.items():
        if not sections: continue
        
        sheet_name = key.replace("_", " ").title()[:31]
        worksheet = workbook.add_worksheet(sheet_name)
        writer.sheets[sheet_name] = worksheet
        
        all_keys = set()
        def collect_keys(node):
            if isinstance(node, dict):
                for k in node.keys():
                    if k not in ['label', 'notes', 'type', 'section_name', 'sub_section_name', 'items', 'sub_sections', 'sub_total', 'sub_total_non_controlling', 'sub_total_equity', 'grand_total', 'additional_total']:
                        all_keys.add(k)
                for v in node.values():
                    if isinstance(v, list):
                        for item in v: collect_keys(item)
                    elif isinstance(v, dict):
                        collect_keys(v)

        for section in sections: collect_keys(section)
        
        data_cols = list(all_keys)
        if all(str(c).isdigit() for c in data_cols if str(c)):
             data_cols.sort(key=lambda x: int(x), reverse=True)
        else:
             data_cols.sort()

        headers = ["Description", "Notes"] + data_cols
        for i, h in enumerate(headers): worksheet.write(0, i, str(h).title(), fmt_header_main)
            
        current_row = 1
        
        def write_row(data_dict, style_label, style_num):
            nonlocal current_row
            if not data_dict: return
            worksheet.write(current_row, 0, data_dict.get("label", "Total"), style_label)
            worksheet.write(current_row, 1, data_dict.get("notes", ""), style_label)
            for col_idx, col_key in enumerate(data_cols):
                val = data_dict.get(col_key)
                if isinstance(val, list):
                    val = ", ".join(map(str, val))
                elif isinstance(val, dict):
                    val = str(val)
                elif val is None:
                    val = ""
                worksheet.write(current_row, col_idx + 2, val, style_num)
            current_row += 1

        def process_section(sec, level=0):
            nonlocal current_row
            title_key = "section_name" if level == 0 else "sub_section_name"
            title = sec.get(title_key)
            if title:
                style = fmt_section_title if level == 0 else fmt_subsection_title
                worksheet.write(current_row, 0, title, style)
                current_row += 1

            for item in sec.get("items", []): write_row(item, fmt_item, fmt_item)
            for sub in sec.get("sub_sections", []): process_section(sub, level=level+1)

            total_keys = [k for k in sec.keys() if "total" in k.lower() and isinstance(sec[k], dict)]
            for t_key in total_keys: write_row(sec[t_key], fmt_subtotal_label, fmt_subtotal)

            if level == 0: current_row += 1

        for section in sections: process_section(section)
        worksheet.set_column(0, 0, 50)
        worksheet.set_column(1, 1, 8)
        worksheet.set_column(2, len(headers), 15)

    writer.close()
    print(f"✅ Excel saved successfully: {excel_path}")


# =========================
# 5. MAIN AGENT (WITH DRILL-DOWN LOGIC)
# =========================
async def financial_agent(company, year="2025", manual_url: str = None):
    print(f"🔍 Searching annual report for {company} {year}...")
    # Define the folder and ensure it exists upfront
    pdf_folder = "financal pdf"
    os.makedirs(pdf_folder, exist_ok=True)

    # Prepend the folder to the filename so all functions use the correct path
    filename = os.path.join(pdf_folder, f"{company.replace(' ', '_')}_{year}_Annual_Report.pdf")
    file_ready = False

    # 1. If a manual URL was provided via the API, use it first
    if manual_url:
        print(f"🔗 Using provided manual URL: {manual_url}")
        try:
            await download_pdf(manual_url, filename)
            if validate_pdf_content(filename):
                print(f"✅ Manual PDF Verified & Ready: {filename}")
                file_ready = True
            else:
                print("❌ Manual File invalid.")
                if os.path.exists(filename): os.remove(filename)
        except Exception as e:
            print(f"❌ Error downloading manual URL: {e}")

    # 2. If no manual URL was provided, try Perplexity auto-search
    else:
        pdf_url = await find_report_page(company, year)
        if pdf_url:
            if os.path.exists(filename): os.remove(filename) 
            try:
                await download_pdf(pdf_url, filename)
                if validate_pdf_content(filename):
                    print(f"✅ PDF Verified & Ready: {filename}")
                    file_ready = True
                else:
                    print("❌ File invalid.")
                    if os.path.exists(filename): os.remove(filename)
            except Exception as e:
                print(f"⚠️ Auto-download failed: {e}")

    # 3. CRITICAL STOP: If the file isn't downloaded, return an error JSON
    if not file_ready:
        return {
            "error": "Failed to download report automatically.",
            "solution": "Please pass a valid PDF link using the 'manual_url' parameter in your API request."
        }

    # --- Only reaches here if the file actually exists ---
    doc = fitz.open(filename)
    total_pages = len(doc)
    
    # --- PHASE 1: Navigation & Drill-Down ---
    # 1. Find Initial ToC
    toc_index, toc_text = find_toc_page(doc, start_search_at=0)
    
    start_scan = -1
    
    if toc_index != -1:
        print("   -> Analyzing Main ToC...")
        ranges = get_financial_section_range(toc_text)
        
        # New Drill-Down Logic
        current_pointer_log = ranges.get("start_page")
        section_name = ranges.get("detected_section_name", "Unknown")
        
        print(f"   📖 Initial ToC Points to: '{section_name}' at Page {current_pointer_log}")
        
        # Loop to drill down nested ToCs
        depth = 0
        while current_pointer_log and depth < 3:
            try:
                # 1. Map Logical to Physical
                p_idx = find_start_page_by_content(doc, int(current_pointer_log))
                
                # 2. Check if this destination is ALSO a ToC
                dest_text = doc[p_idx].get_text()
                
                if is_page_toc(dest_text):
                    print(f"   🔄 Page {p_idx+1} is ANOTHER ToC. Drilling down...")
                    new_ranges = get_financial_section_range(dest_text)
                    new_pointer = new_ranges.get("start_page")
                    
                    if new_pointer and new_pointer != current_pointer_log:
                        current_pointer_log = new_pointer
                        print(f"      -> New Target: Page {current_pointer_log}")
                        depth += 1
                        continue # Go to next level
                    else:
                        print("      -> No deeper target found. Stopping here.")
                        start_scan = p_idx
                        break
                else:
                    print(f"   ✅ Target Page {p_idx+1} is NOT a ToC. It is likely the Report.")
                    start_scan = p_idx
                    break
                    
            except ValueError:
                print("❌ Error parsing page number.")
                break
                
    else:
        print("⚠️ ToC not found. Cannot determine start page.")
        return {"error": "ToC not found. Cannot determine start page."}

    if start_scan == -1:
        print("❌ Could not determine start page.")
        return {"error": "Could not determine start page."}

    # --- PHASE 2: Extraction ---
    end_scan = min(start_scan + 20, total_pages)
    print(f"✂️  FOCUSED MODE: Scanning Physical Pages {start_scan+1} to {end_scan}")
    
    final_result = {
        "income_statement": [], 
        "balance_sheet": [], 
        "cash_flow_statement": [], 
        "changes_in_equity": []
    }

    for i in range(start_scan, end_scan):
        if i >= total_pages: break
        
        page_text = doc[i].get_text()
        if not is_potential_report_page(page_text):
            print(f"  ⏭️  Skipping Page {i+1} (No relevant keywords)")
            continue
        
        print(f"  📸 Sending Page {i+1} to Gemini...")
        extracted_reports = extract_nested_financial_data(doc, i)
        
        if not extracted_reports:
            print("    -> LLM returned empty")
            continue

        print(f"    -> Found {len(extracted_reports)} distinct reports.")
        for report in extracted_reports:
            final_result = merge_nested_data(final_result, report)

    # Save Results
    output_dir = "financial_reports"
    os.makedirs(output_dir, exist_ok=True)
    base_name = f"{company.replace(' ', '_')}_{year}_financials"
    
    with open(os.path.join(output_dir, f"{base_name}.json"), "w") as f:
        json.dump(final_result, f, indent=2)
    print(f"✅ Nested JSON saved")

    return final_result

app = FastAPI()

@app.get("/")
def read_root():
    return {"message": "Hello, World!"}

@app.post("/process_report")
async def process_report(company: str, year: str, manual_url: Optional[str] = None):
    return await financial_agent(company, year, manual_url)
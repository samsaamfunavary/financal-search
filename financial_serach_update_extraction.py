import os
import re
import json
import base64
import requests
import fitz  # PyMuPDF
import pymupdf4llm
import pandas as pd
import xlsxwriter
from dotenv import load_dotenv
import google.generativeai as genai
from typing import Dict, Any, Optional, Tuple, List
import time
import difflib
import asyncio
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
    """
    Confirm the downloaded file is a real annual report PDF.

    The file must actually BE a PDF. This matters because PyMuPDF happily opens
    HTML as a document, so a web page saved with a .pdf name would otherwise
    sail through and only fail much later with a confusing "no statements
    found" message.
    """
    # 1. Every PDF begins with the bytes "%PDF-".
    try:
        with open(pdf_path, "rb") as f:
            header = f.read(5)
    except OSError as e:
        print(f"❌ Could not read downloaded file: {e}")
        return False

    if header != b"%PDF-":
        looks_like_html = header.lower().startswith(b"<!doc") or header.lower().startswith(b"<html")
        if looks_like_html:
            print("⚠️ Validation Failed: that link returned a WEB PAGE, not a PDF.")
            print("   Open the link in a browser, find the report's download "
                  "button, and use the URL it points to (it should end in .pdf).")
        else:
            print(f"⚠️ Validation Failed: not a PDF (file starts with {header!r}).")
        return False

    # 2. It must contain readable text, not just be a wrapper.
    try:
        doc = fitz.open(pdf_path)
        page_count = len(doc)
        scan_text = ""
        for i in range(min(3, page_count)):
            scan_text += doc[i].get_text().lower() + "\n"
        doc.close()
    except Exception as e:
        print(f"❌ Error validating PDF: {e}")
        return False

    if page_count < 5:
        print(f"⚠️ Validation Failed: only {page_count} page(s); an annual report has many more.")
        return False

    red_flags = ["notice of annual general meeting", "proxy form", "voting form"]
    for flag in red_flags:
        if flag in scan_text:
            print(f"⚠️ Validation Failed: Found '{flag}' in PDF.")
            return False

    return True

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


# =========================
# 2b. FALLBACK: FIND STATEMENTS WHEN THERE IS NO ToC
# =========================
# Used only when find_toc_page finds nothing. It reads the pages directly and
# looks for a page that both LOOKS like a heading (font size / bold) and READS
# like a statement title (wording), then confirms the page is full of figures.
# Written with plain string operations rather than regular expressions.

# Titles used for the four primary statements, most specific first.
STATEMENT_TITLES = {
    "income_statement": [
        "consolidated income statement",
        "consolidated statement of profit or loss",
        "statement of profit or loss",
        # Many issuers never write "income statement" at all.
        "consolidated statement of comprehensive income",
        "statement of comprehensive income",
        "income statement",
        "profit and loss",
    ],
    "balance_sheet": [
        "consolidated balance sheet",
        "consolidated statement of financial position",
        "statement of financial position",
        "balance sheet",
    ],
    "cash_flow_statement": [
        "consolidated statement of cash flows",
        "statement of cash flows",
        "cash flow statement",
    ],
    "changes_in_equity": [
        "consolidated statement of changes in equity",
        "statement of changes in equity",
        "changes in equity",
    ],
}

# Boilerplate printed under almost every primary statement. A useful second
# opinion when a title is styled unusually.
ANCHOR_PHRASES = [
    "accompanying notes form part of these financial statements",
    "notes form an integral part of these financial statements",
    "should be read in conjunction with the accompanying notes",
]

PAGE_REJECT_PHRASES = [
    "table of contents",
    "notice of annual general meeting",
    "proxy form",
]


def normalise_title(text: str) -> str:
    """
    Reduce a heading to a plain comparable form.

    Punctuation is dropped and simple plurals removed, so "Income Statements"
    and "Statements of Cash Flows" match the singular names listed above.
    """
    cleaned = ""
    for ch in text.lower():
        cleaned += ch if (ch.isalnum() or ch.isspace()) else " "

    words = []
    for word in cleaned.split():
        # Trim a plural "s" but keep short words such as "is" intact.
        if len(word) > 3 and word.endswith("s"):
            word = word[:-1]
        words.append(word)

    return " ".join(words)


def get_page_headings(page: fitz.Page) -> List[str]:
    """
    Return the lines on a page that are visually headings.

    A heading is text noticeably larger than the page's body text, or bold text
    near the top of the page. Using the font rather than the wording is what
    lets this work on differently designed reports.
    """
    try:
        data = page.get_text("dict")
    except Exception:
        return []

    collected = []
    sizes = []

    for block in data.get("blocks", []):
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            text = "".join(span.get("text", "") for span in spans).strip()
            if not text or len(text) > 120:
                continue
            size = max((span.get("size", 0) for span in spans), default=0)
            # Bit 4 of a span's flags marks a bold face.
            is_bold = any(span.get("flags", 0) & 16 for span in spans)
            top = line.get("bbox", [0, 0, 0, 0])[1]
            collected.append((text, size, is_bold, top))
            sizes.append(size)

    if not sizes:
        return []

    sizes.sort()
    body_size = sizes[len(sizes) // 2]  # the median size is the body text
    page_height = page.rect.height or 1

    headings = []
    for text, size, is_bold, top in collected:
        is_larger = size >= body_size * 1.15
        is_bold_at_top = is_bold and top < page_height * 0.33
        if is_larger or is_bold_at_top:
            headings.append(text)

    return headings


def is_note_heading(title: str) -> bool:
    """
    True for a note's own heading, e.g. "10.2 Tax", "24. Parent company" or
    "(c) Amounts recognised in the income statement".

    Notes discuss the statements and so repeat their names; without this check
    a note page looks exactly like the statement it describes.
    """
    text = title.strip().lower()
    if not text:
        return False
    if text[0].isdigit():
        return True
    if text.startswith("(") or text.startswith("note"):
        return True
    return False


def match_statement_title(title: str) -> Optional[str]:
    """Return which statement a heading names, or None."""
    if is_note_heading(title):
        return None

    normalised = normalise_title(title)
    if not normalised:
        return None

    for statement, names in STATEMENT_TITLES.items():
        for name in names:
            if normalise_title(name) in normalised:
                return statement
    return None


def count_figures(text: str) -> int:
    """Count the numeric characters on a page. A statement is dense with them."""
    return sum(1 for ch in text if ch.isdigit())


def page_holds_statement(page: fitz.Page) -> Optional[str]:
    """
    Decide whether a page holds a primary statement.

    This is the validation gate for the fallback: a page is only accepted when
    a heading names a statement AND the page is full of figures. A page that
    fails is skipped rather than guessed at.
    """
    text = page.get_text()
    lower = text.lower()

    if any(phrase in lower for phrase in PAGE_REJECT_PHRASES):
        return None

    # A primary statement is always a dense table of numbers.
    if count_figures(text) < 120:
        return None

    for heading in get_page_headings(page):
        statement = match_statement_title(heading)
        if statement:
            return statement

    # No heading matched, but the boilerplate beneath a statement is present.
    if any(phrase in lower for phrase in ANCHOR_PHRASES):
        for name, statement in [
            ("balance sheet", "balance_sheet"),
            ("financial position", "balance_sheet"),
            ("cash flow", "cash_flow_statement"),
            ("changes in equity", "changes_in_equity"),
            ("comprehensive income", "income_statement"),
            ("income statement", "income_statement"),
        ]:
            if name in lower:
                return statement

    return None


def find_statements_without_toc(doc: fitz.Document) -> int:
    """
    Find where the financial statements begin in a report with no ToC.

    Reads every page, keeps those that pass the gate above, and returns the
    first one. Returns -1 when nothing convincing is found, so the caller can
    report a clear failure instead of extracting the wrong pages.
    """
    print("🧭 No ToC. Scanning pages directly for statement headings...")

    candidates: List[Tuple[int, str]] = []
    for i in range(len(doc)):
        statement = page_holds_statement(doc[i])
        if statement:
            candidates.append((i, statement))

    if not candidates:
        print("   ❌ No statement pages recognised.")
        return -1

    # The four statements always sit together, a few pages apart. A lone match
    # far from the others is something else using the same words - a strategy
    # page saying "our balance sheet is strong", for example. So take the run
    # of pages holding the MOST different statements, not the first match.
    best_start, best_count, best_pages = -1, 0, []
    window = 15

    for page_index, _ in candidates:
        in_window = [c for c in candidates if page_index <= c[0] < page_index + window]
        distinct = {statement for _, statement in in_window}
        if len(distinct) > best_count:
            best_count = len(distinct)
            best_start = page_index
            best_pages = in_window

    for page_index, statement in best_pages:
        print(f"   ✅ {statement}: physical page {page_index+1}")

    ignored = len(candidates) - len(best_pages)
    if ignored:
        print(f"   🚫 Ignored {ignored} isolated match(es) outside the main group.")

    if best_count < 2:
        print(f"   ⚠️  Only {best_count} statement recognised; result is weak.")

    print(f"   📍 Financial statements start at physical page {best_start+1}")
    return best_start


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

# Some PDFs store "fi" as a single ligature glyph that text extraction drops
# entirely, turning "profit" into "proft" and "financial" into "fnancial". The
# image does not suffer from this, but the Markdown does, so the text is
# repaired before the model sees it. Repairs are an explicit list rather than a
# general rule, so a correctly spelled word is never rewritten.
LIGATURE_FIXES = [
    ("fnanc", "financ"),
    ("proft", "profit"),
    ("beneft", "benefit"),
    ("specifc", "specific"),
    ("identifed", "identified"),
    ("classifed", "classified"),
    ("signifcant", "significant"),
    ("confrm", "confirm"),
    ("profle", "profile"),
    ("defnit", "definit"),
    ("suffcient", "sufficient"),
    ("defcit", "deficit"),
    ("effcien", "efficien"),
    ("notifed", "notified"),
    ("qualifed", "qualified"),
    ("certifcate", "certificate"),
    ("diffcult", "difficult"),
    ("frst", "first"),
    ("fxed", "fixed"),
    ("fnal", "final"),
    ("fscal", "fiscal"),
    ("modifed", "modified"),
    ("simplifed", "simplified"),
]


def repair_ligatures(text: str) -> str:
    """
    Restore letters lost when a PDF's ligature glyphs fail to extract.

    Line item labels become part of the extracted data, so "Gross proft" would
    otherwise be stored verbatim and break any matching on names.
    """
    for broken, correct in LIGATURE_FIXES:
        if broken in text:
            text = text.replace(broken, correct)
        capitalised = broken.capitalize()
        if capitalised in text:
            text = text.replace(capitalised, correct.capitalize())
    return text


def get_markdown_for_pages(pdf_path: str, page_nums: List[int]) -> Dict[int, str]:
    """
    Convert only the identified pages to Markdown.

    Raw get_text() returns a page's words in reading order, which destroys a
    table: a row label and its figures end up far apart, so the column a number
    belongs to is lost. Markdown keeps the grid intact as a pipe table.

    Only the handful of located pages are converted - a whole annual report
    takes minutes, these take seconds.
    """
    if not page_nums:
        return {}

    try:
        chunks = pymupdf4llm.to_markdown(pdf_path, pages=page_nums, page_chunks=True)
    except Exception as e:
        print(f"⚠️ Markdown conversion failed, continuing with image only: {e}")
        return {}

    result: Dict[int, str] = {}
    for chunk, page_num in zip(chunks, page_nums):
        result[page_num] = repair_ligatures(chunk.get("text", ""))
    return result


def extract_with_image_and_markdown(
    doc: fitz.Document, page_num: int, markdown: str
) -> List[Dict[str, Any]]:
    """Render the page, then extract it. Kept for standalone/single-page use."""
    return extract_from_rendered_page(
        pdf_page_to_base64(doc, page_num), page_num, markdown
    )


def extract_from_rendered_page(
    base64_image: str, page_num: int, markdown: str
) -> List[Dict[str, Any]]:
    """
    Extract one already-rendered page using its image AND its Markdown.

    The image carries the visual hierarchy - indentation, rules, which rows are
    subtotals - while the Markdown carries exact digits and column alignment.
    Sending both lets the model cross-check one against the other.

    Takes a rendered image rather than the document because several of these
    run concurrently, and a fitz.Document must not be touched from more than
    one thread.
    """
    system_prompt = """
    You are an expert financial auditor.

    You are given the SAME page twice: as an image, and as Markdown text.
    - Use the IMAGE for structure: indentation, which rows are subtotals or
      totals, and how rows are grouped under headings.
    - Use the MARKDOWN for the numbers: it preserves exact digits and shows
      which column each figure belongs to.
    - Where they disagree about a figure, trust the Markdown.

    **CRITICAL: DOUBLE PAGE SPREAD DETECTION**
    This page might show TWO logical pages side-by-side. Extract ALL Primary
    Financial Statements present.

    **RULES:**
    - Values in parentheses are negative: (1,234) becomes -1234.
    - Strip thousands separators and return numbers, not strings.
    - Preserve the document's hierarchy: rows indented under a heading row go
      in "sub_items" rather than becoming separate top-level items.
    - Keep the exact line item labels from the document.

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

    parts = [{'mime_type': 'image/png', 'data': base64_image}, system_prompt]
    if markdown.strip():
        parts.append(f"MARKDOWN OF THE SAME PAGE:\n{markdown[:30000]}")

    try:
        model = genai.GenerativeModel(MODEL_NAME)
        response = model.generate_content(
            parts,
            generation_config=genai.GenerationConfig(response_mime_type="application/json")
        )
        data = json.loads(response.text)
        if isinstance(data, dict):
            return [data]
        return data
    except Exception as e:
        print(f"Gemini Extraction Error Page {page_num + 1}: {e}")
        return []


# How many pages are sent to the model at once. Each page is an independent
# request, so they can overlap; the cap keeps us inside the API's rate limit.
MAX_CONCURRENT_PAGES = 5


async def extract_pages_concurrently(
    doc: fitz.Document,
    page_nums: List[int],
    markdown_by_page: Dict[int, str],
    max_concurrent: int = MAX_CONCURRENT_PAGES,
) -> List[Tuple[int, List[Dict[str, Any]]]]:
    """
    Extract several pages at once instead of one after another.

    Page extraction is entirely independent - page 41 does not need page 40's
    result - and almost all of the time is spent waiting on the model. Running
    the requests concurrently turns a sum into a maximum.

    Every page is rendered up front, on this thread, because a fitz.Document
    is not safe to use from several threads at once. Only the network calls
    are parallel.
    """
    if not page_nums:
        return []

    print(f"🖼️  Rendering {len(page_nums)} page(s)...")
    images = {i: pdf_page_to_base64(doc, i) for i in page_nums}

    semaphore = asyncio.Semaphore(max_concurrent)
    done = 0

    async def extract_one(page_num: int) -> Tuple[int, List[Dict[str, Any]]]:
        nonlocal done
        async with semaphore:
            markdown = markdown_by_page.get(page_num, "")
            reports = await asyncio.to_thread(
                extract_from_rendered_page, images[page_num], page_num, markdown
            )
            done += 1
            source = "image + markdown" if markdown.strip() else "image only"
            print(f"  ✅ [{done}/{len(page_nums)}] Page {page_num + 1} ({source}) "
                  f"-> {len(reports)} report(s)")
            return page_num, reports

    print(f"🚀 Extracting {len(page_nums)} page(s), {max_concurrent} at a time...")
    # gather preserves input order, so results merge in page order and the
    # output stays deterministic.
    return await asyncio.gather(*(extract_one(i) for i in page_nums))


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
# 3a. OUTPUT FORMATTING (MATCHES THE ORIGINAL PIPELINE)
# =========================
# The model returns plain numbers, which is what the validation checks need.
# The saved output, however, is written the way the original pipeline wrote it:
# figures as strings with thousand separators, and negatives in accounting
# style, so "-41303" is stored as "(41,303)".


def format_number_like_original(value: Any) -> Any:
    """
    Render one figure the way the original pipeline did.

        1682372   -> "1,682,372"
        -41303    -> "(41,303)"
        -4559883  -> "(4,559,883)"

    Anything that is not a number is passed through untouched.
    """
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return value

    negative = value < 0
    magnitude = abs(value)

    # Keep decimals only when the figure actually has them.
    if isinstance(magnitude, float) and magnitude != int(magnitude):
        text = f"{magnitude:,.2f}"
    else:
        text = f"{int(magnitude):,}"

    return f"({text})" if negative else text


def format_row_like_original(row: Dict[str, Any]) -> Dict[str, Any]:
    """Rewrite one extracted row into the original output format."""
    if not isinstance(row, dict):
        return row

    formatted: Dict[str, Any] = {}

    # The model varies the label key between runs; settle on "name" as the
    # original pipeline's dominant form so downstream code has one key to read.
    label = None
    for key in _LABEL_KEYS:
        if row.get(key):
            label = str(row[key])
            break
    if label is not None:
        formatted["name"] = label

    for key, value in row.items():
        if key in _LABEL_KEYS:
            continue
        if key == "sub_items":
            formatted["sub_items"] = [format_row_like_original(r) for r in value] \
                if isinstance(value, list) else value
        elif isinstance(value, dict):
            formatted[key] = {k: format_number_like_original(v) for k, v in value.items()}
        elif isinstance(value, list):
            formatted[key] = [format_number_like_original(v) for v in value]
        else:
            formatted[key] = format_number_like_original(value)

    return formatted


def format_result_like_original(final_result: Dict[str, Any]) -> Dict[str, Any]:
    """
    Apply the original pipeline's number formatting across the whole result.

    Run this AFTER validation, so the arithmetic checks still see real numbers.
    """
    output: Dict[str, Any] = {}

    for key, sections in final_result.items():
        if key.startswith("_") or not isinstance(sections, list):
            output[key] = sections
            continue

        formatted_sections = []
        for section in sections:
            if not isinstance(section, dict):
                formatted_sections.append(section)
                continue
            new_section = dict(section)
            if isinstance(section.get("items"), list):
                new_section["items"] = [
                    format_row_like_original(r) for r in section["items"]
                ]
            formatted_sections.append(new_section)
        output[key] = formatted_sections

    return output


# =========================
# 3b. VALIDATION OF EXTRACTED NUMBERS
# =========================
# Tables whose total is derived rather than summed. A tax reconciliation starts
# from profit before tax and applies adjustments; a movements schedule runs
# opening balance -> additions -> closing balance. The rows above the total are
# not components of it, so the sum check does not apply.
DERIVATION_SECTION_RE = re.compile(
    r"reconciliation|movement|aging|ageing|maturity|summary|sensitivity", re.IGNORECASE
)

_LABEL_KEYS = ("name", "item", "item_name", "line_item", "label", "description")


def _row_label(row: Dict[str, Any]) -> str:
    for k in _LABEL_KEYS:
        if row.get(k):
            return str(row[k])
    return ""


def _row_numbers(row: Dict[str, Any]) -> Dict[str, float]:
    """
    Pull every figure out of a row, whatever shape the model returned.

    Handles {"2025": 100}, {"2025": {"value": 100}} and
    {"values": {"Group": {"2025": 100}}} alike, so validation works even though
    the extraction prompt does not pin one schema.
    """
    out: Dict[str, float] = {}

    def absorb(prefix: str, node: Any) -> None:
        if isinstance(node, (int, float)) and not isinstance(node, bool):
            out[prefix] = float(node)
        elif isinstance(node, dict):
            if isinstance(node.get("value"), (int, float)):
                out[prefix] = float(node["value"])
                return
            for k, v in node.items():
                absorb(f"{prefix}|{k}" if prefix else str(k), v)

    for key, val in row.items():
        if key in _LABEL_KEYS or key in ("note_reference", "note", "notes", "sub_items"):
            continue
        absorb("" if key == "values" else str(key), val)

    # A heading row with no figures of its own contributes its children's sum.
    if not out and isinstance(row.get("sub_items"), list):
        for sub in row["sub_items"]:
            if isinstance(sub, dict):
                for k, v in _row_numbers(sub).items():
                    out[k] = out.get(k, 0.0) + v

    return out


def _check_totals(items: List[Any], section_name: str, warnings: List[str]) -> None:
    """Verify that each 'Total ...' row equals the rows feeding into it."""
    boundary = re.compile(r"\b(total|net|profit|loss|subtotal)\b", re.IGNORECASE)

    for idx, row in enumerate(items):
        if not isinstance(row, dict):
            continue

        if isinstance(row.get("sub_items"), list) and row["sub_items"]:
            _check_totals(row["sub_items"], f"{section_name} > {_row_label(row)}", warnings)

        label = _row_label(row)
        if not label.lower().startswith("total"):
            continue

        # Only the rows since the previous subtotal feed this total.
        start = 0
        for j in range(idx - 1, -1, -1):
            if isinstance(items[j], dict) and boundary.search(_row_label(items[j])):
                start = j + 1
                break
        components = [c for c in items[start:idx] if isinstance(c, dict)]
        if len(components) < 2:
            continue

        for key, expected in _row_numbers(row).items():
            summed, count = 0.0, 0
            for comp in components:
                val = _row_numbers(comp).get(key)
                if val is None:
                    continue
                # A row equal to the running sum is itself a subtotal; it
                # replaces the running total rather than adding to it.
                if count >= 2 and abs(val - summed) <= max(abs(val) * 0.01, 1):
                    summed, count = val, 1
                    continue
                summed += val
                count += 1

            if count < 2 or not expected:
                continue
            # 1% tolerance absorbs rounding in the source document.
            if abs(summed - expected) > max(abs(expected) * 0.01, 1):
                warnings.append(
                    f"[{section_name}] '{label}' {key}: rows above sum to "
                    f"{summed:,.0f} but total says {expected:,.0f}"
                )


def check_balance_sheet_balances(sections: List[Any]) -> List[str]:
    """
    The strongest single check in accounting: assets = liabilities + equity.

    If this fails, the page was probably misread or was not a balance sheet at
    all, so it is worth surfacing prominently.
    """
    totals: Dict[str, Dict[str, float]] = {"assets": {}, "liabilities": {}, "equity": {}}

    def walk(items: List[Any]) -> None:
        for row in items:
            if not isinstance(row, dict):
                continue
            label = _row_label(row).lower()
            for kind in totals:
                if label.startswith(f"total {kind}") or label == f"total {kind}":
                    for k, v in _row_numbers(row).items():
                        totals[kind].setdefault(k, v)
            if isinstance(row.get("sub_items"), list):
                walk(row["sub_items"])

    for section in sections:
        if isinstance(section, dict):
            walk(section.get("items", []))

    warnings = []
    for key in set(totals["assets"]) & set(totals["liabilities"]) & set(totals["equity"]):
        a, l, e = totals["assets"][key], totals["liabilities"][key], totals["equity"][key]
        if abs(a - (l + e)) > max(abs(a) * 0.01, 1):
            warnings.append(
                f"[balance_sheet] {key}: assets {a:,.0f} != liabilities {l:,.0f} "
                f"+ equity {e:,.0f} (= {l + e:,.0f})"
            )
    return warnings


def validate_extraction(final_result: Dict[str, Any]) -> List[str]:
    """Run every sanity check over the extracted data and collect warnings."""
    warnings: List[str] = []

    for key, sections in final_result.items():
        if key.startswith("_") or not isinstance(sections, list):
            continue
        for section in sections:
            if not isinstance(section, dict):
                continue
            name = str(section.get("section_name") or key)
            if DERIVATION_SECTION_RE.search(name):
                continue
            _check_totals(section.get("items", []), name, warnings)

    if isinstance(final_result.get("balance_sheet"), list):
        warnings.extend(check_balance_sheet_balances(final_result["balance_sheet"]))

    return warnings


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
            "error": "Could not obtain a valid annual report PDF.",
            "solution": (
                "'manual_url' must point at the PDF FILE itself, not at the web "
                "page that links to it. A listcorp/investor-centre news page is "
                "HTML, not a PDF. Open the page, click through to the report, "
                "and copy the URL of the file that opens - it usually ends "
                "in .pdf."
            ),
            "attempted_url": manual_url,
        }

    # --- Only reaches here if the file actually exists ---
    doc = fitz.open(filename)
    total_pages = len(doc)
    
    # --- PHASE 1: Navigation & Drill-Down ---
    # 1. Find Initial ToC
    toc_index, toc_text = find_toc_page(doc, start_search_at=0)

    start_scan = -1
    navigation_method = "toc"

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
                        continue  # Go to next level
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

    # 2. FALLBACK: no ToC, so read the pages directly.
    if start_scan == -1:
        start_scan = find_statements_without_toc(doc)
        navigation_method = "content_scan"

    if start_scan == -1:
        print("❌ Could not determine start page.")
        return {
            "error": "Could not locate the financial statements in this document.",
            "solution": "The report may be scanned images rather than text. "
                        "Check the PDF shows selectable text.",
        }

    # --- PHASE 2: Extraction ---
    end_scan = min(start_scan + 20, total_pages)
    print(f"✂️  FOCUSED MODE: Scanning Physical Pages {start_scan+1} to {end_scan}")

    # Decide which pages are worth an LLM call before converting anything.
    pages_to_read = [
        i for i in range(start_scan, end_scan)
        if i < total_pages and is_potential_report_page(doc[i].get_text())
    ]

    # Convert just those pages to Markdown, to accompany the screenshots.
    print(f"📝 Converting {len(pages_to_read)} page(s) to Markdown...")
    markdown_by_page = get_markdown_for_pages(filename, pages_to_read)

    final_result = {
        "income_statement": [],
        "balance_sheet": [],
        "cash_flow_statement": [],
        "changes_in_equity": []
    }

    skipped = [i for i in range(start_scan, end_scan) if i not in pages_to_read]
    if skipped:
        print(f"  ⏭️  Skipping {len(skipped)} page(s) with no relevant keywords: "
              f"{[i+1 for i in skipped]}")

    extraction_start = time.time()
    page_results = await extract_pages_concurrently(doc, pages_to_read, markdown_by_page)
    print(f"⏱️  Extraction took {time.time() - extraction_start:.0f}s")

    # Merged after the fact, in page order, so the result does not depend on
    # which request happened to finish first.
    for page_num, extracted_reports in page_results:
        if not extracted_reports:
            continue
        for report in extracted_reports:
            final_result = merge_nested_data(final_result, report)

    # --- PHASE 3: Validate what was extracted ---
    warnings = validate_extraction(final_result)
    if warnings:
        print(f"⚠️  {len(warnings)} validation warning(s):")
        for w in warnings[:10]:
            print(f"     - {w}")
    else:
        print("✅ Validation passed: no arithmetic problems found.")

    # Formatting runs last so the checks above operated on real numbers.
    final_result = format_result_like_original(final_result)

    final_result["_meta"] = {
        "company": company,
        "year": year,
        "source_pdf": filename,
        "navigation_method": navigation_method,
        "pages_read": [i + 1 for i in pages_to_read],
        "pages_with_markdown": sorted(
            i + 1 for i, md in markdown_by_page.items() if md.strip()
        ),
        "validation_warnings": warnings,
    }

    # Save Results
    output_dir = "financial_reports"
    os.makedirs(output_dir, exist_ok=True)
    # Suffixed so a v2 run never overwrites the original pipeline's output when
    # both are served from the same app.
    base_name = f"{company.replace(' ', '_')}_{year}_financials_v2"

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
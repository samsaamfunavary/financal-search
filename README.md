# Financial Report Extraction API

Turns a company's annual report PDF into structured JSON.

Give it a company name and year, and it finds the report, locates the financial
statements inside it, reads the figures with an LLM, and returns them as JSON —
along with which pages each number came from and whether the arithmetic checks
out.

Two pipelines are included so their output can be compared on the same
document. **v2 is the recommended one.**

---

## Quick start

```bash
python -m venv fsmvenv
source fsmvenv/bin/activate
pip install -r requirements.txt

cp .env.example .env      # then add your API keys

uvicorn main:app --reload --port 8001
```

Open **http://127.0.0.1:8001/docs** for the interactive Swagger UI.

### API keys

| Variable | Used for |
|---|---|
| `GEMINI_API_KEY` | Reading the statement pages and extracting figures |
| `PERPLEXITY_API_KEY` | Searching the web for a report PDF |

The app will not start without `GEMINI_API_KEY`.

---

## Endpoints

| Method | Path | Pipeline |
|---|---|---|
| `POST` | `/v2/process_report` | Improved — **use this one** |
| `POST` | `/v1/process_report` | Original, kept for reference |
| `GET` | `/` | Service info |

```bash
curl -X POST "http://127.0.0.1:8001/v2/process_report?\
company=Commonwealth%20Bank&year=2025&\
manual_url=https://www.commbank.com.au/content/dam/commbank-assets/investors/docs/results/fy25/2025-annual-report.pdf"
```

### Parameters

- **`company`** — e.g. `Sigma Healthcare`
- **`year`** — e.g. `2025`
- **`manual_url`** *(optional but recommended)* — a direct link to the PDF

> **`manual_url` must point at the PDF file itself**, not the web page that
> links to it. A listcorp or investor-centre news page is HTML; the pipeline
> will reject it and tell you so. If the URL does not end in `.pdf`, open it and
> copy the address the PDF viewer shows.

Without `manual_url` the report is found by web search, which is convenient but
**sometimes returns the wrong company's report** — see Limitations.

---

## How v2 works

**1. Find the PDF** — from `manual_url`, or by asking Perplexity. The download is
rejected unless it really begins with the bytes `%PDF-` and has more than a few
pages.

**2. Locate the statements** — the table of contents is used when there is one.
When there is not, a fallback reads the pages directly: it treats text that is
visibly larger than the body text (or bold near the top) as a heading, checks
whether that heading names a statement, and confirms the page is dense with
figures. Because the four statements always sit together, it keeps the tightest
cluster of matches — so a strategy page saying *"our balance sheet is strong"*
is not mistaken for the balance sheet.

**3. Read the pages** — each page is sent to Gemini as **both a screenshot and
markdown**. The image carries the visual hierarchy (indentation, which rows are
subtotals); the markdown carries exact digits and column alignment. Pages are
processed 5 at a time.

**4. Validate** — subtotals must equal the rows feeding them, and
**assets must equal liabilities plus equity**. Failures are reported, not
silently corrected.

---

## Output

```jsonc
{
  "income_statement": [
    {
      "section_name": "Revenue",
      "source_page": 40,
      "items": [
        { "name": "Sales revenue",      "note": "2", "2025": "4,841,201" },
        { "name": "Cost of goods sold",              "2025": "(4,559,883)" },
        { "name": "Other revenue", "sub_items": [
            { "name": "Commissions and fees",        "2025": "41,612" }
        ]}
      ]
    }
  ],
  "balance_sheet": [ /* ... */ ],
  "cash_flow_statement": [ /* ... */ ],
  "changes_in_equity": [ /* ... */ ],

  "_meta": {
    "navigation_method": "toc",
    "pages_read": [40, 41, 42, 43],
    "validation_warnings": []
  }
}
```

Figures are strings in accounting format — negatives in parentheses,
`"(4,559,883)"` — matching the original pipeline. **Parse them back to numbers
before doing arithmetic.**

Results are also written to `financial_reports/`.

---

## v1 vs v2

Measured on the same report, same pages:

| | v1 | v2 |
|---|---|---|
| Items extracted | 210 | **322–341** |
| Nested rows (`sub_items`) | 0 | **33+** |
| Runtime | ~340s | **~120s** |
| Numeric disagreements with v1 | — | **0** |
| Works without a table of contents | ❌ fails | ✅ |
| Validates arithmetic | ❌ | ✅ |
| Records source pages | ❌ | ✅ |

Where both pipelines read the same line, they agree on the number every time.
v2 simply finds more, and tells you where it came from.

Most of the extra data came from the **prompt** (asking for nested rows and
numeric values), not from markdown — markdown added roughly a further 10% of
coverage.

---

## Limitations

**The company is not verified.** Web search has returned another company's
report — a request for *Sigma Healthcare* once produced *Sonic Healthcare*'s
financials, and nothing caught it. Pass `manual_url` when accuracy matters.

**Scanned PDFs are not supported.** Pages must contain selectable text; a report
that is only images will not be located.

**Some validation warnings are false alarms.** Note tables such as tax
reconciliations and average-balance schedules are derivations, not sums, so the
subtotal check does not really apply to them. The balance sheet equation check
is the reliable signal.

**Statement titles vary between issuers.** Common variants are handled
(`Income Statements`, `Consolidated Statement of Comprehensive Income`), but a
new filer may need another entry in `STATEMENT_TITLES`. When a statement is not
recognised the pipeline reports it rather than guessing.

**`google-generativeai` is deprecated** and prints a warning on startup;
migrating to `google-genai` is outstanding.

---

## Layout

```
main.py                                 both pipelines, one Swagger page
financial_serach_update_extraction.py   v2 pipeline
financal_search.py                      v1 pipeline (original)
requirements.txt
.env.example
```

Generated files (`financal pdf/`, `financial_reports/`, `markdown_cache/`) are
git-ignored.

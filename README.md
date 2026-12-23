# Backlink Review Toolkit
Two local Python utilities for reviewing link opportunities in spreadsheets. No network calls, accounts, or API keys. The tools do not post, contact websites, or verify any site's terms. The suggested workflow labels are heuristics, not evidence that submission is free or allowed.

## Quick start
Requires Python 3.9+ and openpyxl. Workbook column labels are currently Chinese; the normalizer recognizes common English input headers.

```sh
python -m pip install -r requirements.txt
python scripts/normalize-backlink-candidates.py examples/candidates.csv -o candidates.xlsx
python scripts/extract-colored-rows.py examples/reviewed.xlsx -o approved.xlsx
```

To run the whole workflow, open the generated candidates.xlsx, mark a row you approve with a solid red fill on any cell in that row, save, and pass that workbook to the extractor. Review the output before using it. Only run these utilities on files you trust; they are not a sanitizer for untrusted spreadsheets.

Examples are fictional and use reserved example domains. Keep live business workbooks and generated outputs out of this repository.

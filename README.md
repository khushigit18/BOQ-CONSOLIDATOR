# BOQ Consolidator (Streamlit)

A Streamlit app to consolidate BOQ and supplier quotes, with COM & ALTERNATIVE sections,
USD→AED conversion (manual input), auto-formatting, borders, centered headers, wrapping, and auto-widths.

## Features
- FABRIC suppliers: COM (Unit/Total $) + ALTERNATIVE (USD→AED), CBM, Remark
- Non-FABRIC suppliers: ALTERNATIVE only + CBM, Remark
- Manual USD→AED rate
- Borders, bold headings, centered titles, merged group headings (COM/ALTERNATIVE), text wrap, auto column widths
- Heuristic column detection for supplier files
- Data row starts at row 5; group headings / merged cells handled

## Requirements
```bash
pip install -r requirements.txt

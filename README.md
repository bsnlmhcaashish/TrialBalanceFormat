# SAP Trial Balance Refiner (Streamlit)

Automatically cleans UTF-16 tab-delimited SAP Trial Balance `.xls` exports, splits the combined GL column into **`SAP GL`** (text) and **`DESCRIPTION`**, removes blank/header/footer rows, verifies totals, and generates a formatted `.xlsx` workbook.

## Local Run
```bash
pip install -r requirements.txt
streamlit run app.py
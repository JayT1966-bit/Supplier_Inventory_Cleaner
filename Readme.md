Automated Supplier Inventory Cleaner & Audit Pipeline

A Python automation script (`pandas` + `openpyxl`) that transforms messy e-commerce supplier CSV feeds into a clean, upload-ready Excel catalog while quarantining missing SKUs, unpriced items, and out-of-stock anomalies into a dedicated **Action Required** tab.

#What It Automates
Text & SKU Standardization: Strips hidden whitespace, normalizes SKUs to uppercase, and formats product names and categories to Title Case.
Smart Deduplication: Removes duplicate SKUs (`SKU-102`, `SKU-115`, `SKU-130`) that slip past basic filters due to inconsistent spacing or capitalization.
Numeric & Inventory Sanitization: Strips `$` formatting into clean floats, converts `"Out of Stock"`, `"N/A"`, and blanks into `0`, and clamps negative stock counts (`-5`, `-2`, `-1`) to `0`.
Date Normalization: Parses mixed date formats (`YYYY-MM-DD`, `MM/DD/YYYY`, `YYYY/MM/DD`, `Mon DD YYYY`) into uniform `YYYY-MM-DD` strings.
Margin Calculation & Operational Flags: Calculates `profit_margin` (`%`) and flags rows as `Ready`, `ReStock`, or `Needs Pricing`.
Multi-Tab Excel Export: Outputs `Cleaned_Inventory_Report.xlsx` split into `Clean_Catalog` and `Action_Required` tabs with currency/percentage formatting and auto-fitted column widths.

Watch The Live Demo Here: https://github.com/user-attachments/assets/713ff237-e59f-4dc9-bb6b-766e8ca98ee8

How to Run Locally
```bash
git clone [https://github.com](https://github.com/JayT1966-bit/Supplier_Inventory_Cleaner)
cd main.py
pip install -r requirements.txt
python main.py
```

import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment

df = pd.read_csv("ecomImportData.csv")

df["sku"] = df["sku"].str.strip().str.upper()
df["product_name"] = df["product_name"].str.strip().str.title()
df["category"] = df["category"].str.strip().str.title()

for col in ["cost_price", "retail_price"]:
    df[col] = (
        df[col]
        .astype(str)
        .str.replace("$", "", regex=False)
        .str.strip()
        )
    df[col] = pd.to_numeric(df[col], errors="coerce")

df["stock_qty"] = pd.to_numeric(df["stock_qty"], errors="coerce").fillna(0).astype(int)
df["stock_qty"] = df["stock_qty"].clip(lower=0)
df["last_updated"] = pd.to_datetime(df["last_updated"], format="mixed").dt.strftime("%Y-%m-%d")

missing_sku = df[df["sku"].isna()].copy()
df = df[df["sku"].notna()].copy()

df = df.drop_duplicates(subset=["sku"], keep="first")

df["profit_margin"] = (((df["retail_price"] - df["cost_price"]) / df["retail_price"]) * 100).round(2)

df["status"] = "Ready"
df.loc[df["stock_qty"] == 0, "status"] = "ReStock"
df.loc[df["retail_price"].isna(), "status"] = "Needs Pricing"

needs_pricing = df[df["retail_price"].isna()].copy()
missing_sku["issue"] = "Missing SKU"
needs_pricing["issue"] = "Missing Retail Price"

action_required = pd.concat([missing_sku, needs_pricing], ignore_index=True)
clean_catalog = df[df["retail_price"].notna()].copy()

output_file = "Cleaned_Inventory_Report.xlsx"

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    clean_catalog.to_excel(writer, sheet_name="Clean_Catalog", index=False)
    action_required.to_excel(writer, sheet_name="Action_Required", index=False)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for sheet_name in writer.sheets:
        ws = writer.sheets[sheet_name]

        # Style the top header row
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            

        # Format currency and percentage columns on both tabs
        for col in ws.iter_cols(min_row=2):
            header_name = ws.cell(row=1, column=col[0].column).value
            for cell in col:
                cell.alignment = Alignment(horizontal="left")
                if header_name in ["cost_price", "retail_price"]:
                    cell.number_format = "$#,##0.00"
                elif header_name == "profit_margin":
                    cell.number_format = '0.00"%"'

        # Auto-fit column widths on both tabs
        for column in ws.columns:
            max_length = max(len(str(cell.value or "")) for cell in column)
            ws.column_dimensions[column[0].column_letter].width = max_length + 5

print(f"Done! Report saved to {output_file}")

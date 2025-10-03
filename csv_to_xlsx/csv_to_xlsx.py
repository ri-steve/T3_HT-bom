import sys
import pandas as pd
from urllib.parse import quote

def build_dist_url(vendor: str, part_number: str) -> str | None:
    v = (vendor or "").strip().lower()
    pn = (part_number or "").strip()
    if not v or not pn:
        return None

    # Hardcoded special cases
    hardcoded = {
        "83T7086": "https://www.newark.com/ftdi/ft230xq-r/usb-uart-converter-40-to-85deg/dp/83T7086",
    }
    if pn in hardcoded:
        return hardcoded[pn]

    # Generic URLs
    encoded = quote(pn, safe="")
    if "mouser" in v:
        return f"https://www.mouser.com/c/?q={encoded}"
    if "digi" in v and "key" in v:
        return f"https://www.digikey.com/en/products/result?keywords={encoded}"

    return None

def csv_to_xlsx(csv_path, xlsx_path="output.xlsx"):
    # Read everything as strings so P/Ns stay intact
    df = pd.read_csv(csv_path, dtype=str).fillna("")

    with pd.ExcelWriter(xlsx_path, engine="xlsxwriter") as writer:
        sheet_name = "Data"
        df.to_excel(writer, index=False, sheet_name=sheet_name)

        wb = writer.book
        ws = writer.sheets[sheet_name]

        # --- Formats ---
        header_fmt = wb.add_format({
            "bold": True,
            "bg_color": "#000000",
            "font_color": "#FFFFFF",
            "align": "center",
            "valign": "vcenter",
            "border": 1,
            "font_size": 12,
            "font_name": "Aptos Narrow"
        })

        base_fmt = wb.add_format({
            "font_size": 12,
            "font_name": "Aptos Narrow",
            "align": "left",
            "valign": "vcenter"
        })

        alt_fmt  = wb.add_format({
            "bg_color": "#E4E4E4",
            "font_size": 12,
            "font_name": "Aptos Narrow",
            "align": "left",
            "valign": "vcenter"
        })

        wrap_fmt = wb.add_format({
            "font_size": 12,
            "font_name": "Aptos Narrow",
            "align": "left",
            "valign": "top",
            "text_wrap": True
        })

        # --- Headers + column widths ---
        for col_num, col_name in enumerate(df.columns):
            ws.write(0, col_num, str(col_name).upper(), header_fmt)

            max_len_data = df[col_name].astype(str).map(len).max() if not df.empty else 0
            width = min(max(max_len_data, len(str(col_name))) + 2, 80)

            # Use wrapping format for long-text columns
            if col_name.upper() in {"REF. DES."}:
                ws.set_column(col_num, col_num, width, wrap_fmt)
            else:
                ws.set_column(col_num, col_num, width, base_fmt)

        # --- Hyperlink "Vendor P/N" where possible ---
        # Find required columns (case-insensitive match for safety)
        cols_lower = {c.lower(): i for i, c in enumerate(df.columns)}
        vendor_col_idx = cols_lower.get("vendor")
        vendor_pn_col_idx = cols_lower.get("vendor p/n")

        if vendor_col_idx is not None and vendor_pn_col_idx is not None:
            for r, row in df.iterrows():
                vendor = row.iloc[vendor_col_idx]
                vendor_pn = row.iloc[vendor_pn_col_idx]
                url = build_dist_url(vendor, vendor_pn)
                if url:
                    # Excel rows are +1 due to header; columns are 0-based
                    excel_row = r + 1
                    excel_col = vendor_pn_col_idx
                    # Overwrite the cell with a hyperlink; display the P/N as the link text
                    ws.write_url(excel_row, excel_col, url, base_fmt, string=vendor_pn)

        # Freeze first row & first column
        ws.freeze_panes(1, 1)

        # Filter row
        ws.autofilter(0, 0, len(df), max(len(df.columns) - 1, 0))

        # Alternating shading (#E4E4E4)
        if not df.empty and len(df.columns) > 0:
            ws.conditional_format(
                1, 0, len(df), len(df.columns) - 1,
                {"type": "formula", "criteria": "=MOD(ROW(),2)=0", "format": alt_fmt}
            )

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python csv_to_xlsx.py input.csv [output.xlsx]")
    else:
        csv_path = sys.argv[1]
        xlsx_path = sys.argv[2] if len(sys.argv) > 2 else "output.xlsx"
        csv_to_xlsx(csv_path, xlsx_path)
        print(f"Converted {csv_path} \u2192 {xlsx_path}")

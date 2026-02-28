import tkinter as tk
from tkinter import filedialog
import openpyxl
import difflib
import re
from collections import defaultdict
from openpyxl.styles import PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

# Created by: 
#   Jesus Enrique Zarate Ortiz
#   Luis Fernando Monjaraz Briseño

def select_file():
    root = tk.Tk()
    root.withdraw()  # Hide the main window
    file = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
    )
    return file

def process_excel(file):
    # Load the workbook
    wb = openpyxl.load_workbook(file)

    # Check if the "CE rev" sheet exists
    if "CE rev" not in wb.sheetnames:
        print("The 'CE rev' sheet does not exist in the file.")
        return

    source_sheet = wb["CE rev"]

    # Find columns by header name (flexible matching)
    headers = [cell.value for cell in source_sheet[1]]  # Assuming headers in row 1

    desired_columns = ['Int. material no.', 'Manufact.', 'MPN', 'Length', 'Width', 'Thickness', 'Tape width', 'Pitch', 'Polarity']

    def normalize(s):
        if s is None:
            return ""
        s = str(s)
        s = s.replace('\xa0', ' ')
        s = s.strip()
        s = re.sub(r'\s+', ' ', s)
        return s.lower()

    # Map of normalized header -> index (1-based)
    norm_map = {}
    for idx, h in enumerate(headers, start=1):
        norm = normalize(h)
        if norm:  # avoid empty keys
            norm_map[norm] = idx

    indices = {}
    for col in desired_columns:
        desired_norm = normalize(col)

        # 1) Exact normalized match
        if desired_norm in norm_map:
            indices[col] = norm_map[desired_norm]
            continue

        # 2) Inclusion match (e.g., extra spaces, suffixes/prefixes)
        found = None
        for nrm, idx in norm_map.items():
            if desired_norm in nrm or nrm in desired_norm:
                found = idx
                break

        # 3) If not found, use fuzzy matching
        if not found:
            matches = difflib.get_close_matches(desired_norm, list(norm_map.keys()), n=1, cutoff=0.7)
            if matches:
                found = norm_map[matches[0]]

        if found:
            indices[col] = found
            matched_header = headers[found - 1]
            print(f"Column '{col}' matched with '{matched_header}'")
        else:
            print(f"Column '{col}' not found.")
            return

    # Extract data
    data = []
    for row in range(2, source_sheet.max_row + 1):  # Start from row 2
        row_data = []
        for col in desired_columns:
            if col in indices:
                value = source_sheet.cell(row=row, column=indices[col]).value
                row_data.append(value)
        data.append(row_data)

    # Create a new workbook for the output file
    wb_output = openpyxl.Workbook()
    output_sheet = wb_output.active
    output_sheet.title = "CE"

    # Write headers
    for i, header in enumerate(desired_columns, start=1):
        output_sheet.cell(row=1, column=i, value=header)

    # Group data by 'Int. material no.' and write with separations
    grouped_data = defaultdict(list)
    for row in data:
        key = row[0]  # 'Int. material no.'
        grouped_data[key].append(row)

    groups = defaultdict(list)
    row_idx = 2  # Start after headers
    for key, rows in grouped_data.items():
        for row in rows:
            for col_idx, value in enumerate(row, start=1):
                output_sheet.cell(row=row_idx, column=col_idx, value=value)
            groups[key].append(row_idx)
            row_idx += 1
        # Insert blank row after group
        row_idx += 1

    # Apply colors: shades with good contrast on white background for black text
    colors = ['FFF176', 'FF8A65', 'A5D6A7', '90CAF9', 'B39DDB', 'FFD54F']  # soft yellow, coral, mint, light blue, lavender, amber

    columns_to_highlight = [4, 5, 6, 7, 8, 9]  # 1-based columns: Length (4), Width(5), Thickness(6), Tape width(7), Pitch(8), Polarity(9)

    for group in groups.values():
        if len(group) > 1:  # only if there are multiple rows for the same material
            for col_idx in columns_to_highlight:
                values = [output_sheet.cell(row=r, column=col_idx).value for r in group]
                unique_vals = list(set(values))
                if len(unique_vals) > 1:  # there are differences
                    color_map = {val: colors[i % len(colors)] for i, val in enumerate(unique_vals)}
                    for r in group:
                        val = output_sheet.cell(row=r, column=col_idx).value
                        fill_color = color_map[val] if val in color_map else colors[0]
                        fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
                        output_sheet.cell(row=r, column=col_idx).fill = fill

    # Create an Excel table with 'TableStyleLight8' style for easy formatting and filtering
    cols_count = len(desired_columns)
    last_row = 1 + len(data) + len(grouped_data)  # header + data + blank rows
    if last_row < 2:
        last_row = 2
    table_ref = f"A1:{get_column_letter(cols_count)}{last_row}"
    tab = Table(displayName="CE_Table", ref=table_ref)
    style = TableStyleInfo(name="TableStyleLight8", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    tab.tableStyleInfo = style
    output_sheet.add_table(tab)

    # Automatically adjust column widths based on content
    for col_idx in range(1, cols_count + 1):
        max_len = 0
        for row in range(1, last_row + 1):
            cell_value = output_sheet.cell(row=row, column=col_idx).value
            if cell_value is None:
                continue
            l = len(str(cell_value))
            if l > max_len:
                max_len = l
        if max_len == 0:
            output_sheet.column_dimensions[get_column_letter(col_idx)].width = 10
        else:
            output_sheet.column_dimensions[get_column_letter(col_idx)].width = max_len + 2

    # Select location to save the new file
    root = tk.Tk()
    root.withdraw()
    new_file = filedialog.asksaveasfilename(
        title="Save Excel File",
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
    )
    if new_file:
        wb_output.save(new_file)
        print(f"Processing completed. The new file '{new_file}' has been created.")
    else:
        print("No location was selected to save the file.")

if __name__ == "__main__":
    file = select_file()
    if file:
        process_excel(file)
    else:
        print("No file was selected.")
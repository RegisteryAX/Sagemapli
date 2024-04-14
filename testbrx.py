import tabula
from PyPDF2 import PdfReader
from openpyxl import load_workbook
import math

def rx_data(pdf_path, excel_path, sheet_name, search_string, start_cell_min, start_cell_max):
    print("Starting Bluetooth_Rx")

    try:
        workbook = load_workbook(excel_path)
        sheet = workbook[sheet_name]

        start_col_min = 4
        start_col_max = 5
        start_row_min = int(start_cell_min[1:])  # Extract row number from cell string
        start_row_max = int(start_cell_max[1:])  # Extract row number from cell string

        def is_merged_cell_in_column_d(cell):
            for merged_range in sheet.merged_cells.ranges:
                if cell.coordinate in merged_range and cell.column == cell.column:
                    return True
            return False

        def insert_data_to_excel(data, start_row, start_column):
            for value in data:
                while is_merged_cell_in_column_d(sheet.cell(row=start_row, column=start_column)):
                    start_row += 1
                sheet.cell(row=start_row, column=start_column).value = value
                start_row += 1
            return start_row

        def process_page(page_num, start_row_min, start_row_max, min_values, max_values):
            tables = tabula.read_pdf(pdf_path, pages=page_num, multiple_tables=True)
            if tables:
                print("Table found on page", page_num)

                for df in tables:
                    min_col, max_col = None, None
                    for col in df.columns:
                        if any('min' in str(val).lower() for val in df[col]):
                            min_col = col
                        if any('max' in str(val).lower() for val in df[col]):
                            max_col = col

                    if min_col:
                        min_idx = next((idx for idx, val in enumerate(df[min_col]) if 'min' in str(val).lower()), None)
                        if min_idx is not None:
                            min_data = [float(val) for val in df[min_col].iloc[min_idx + 1:] if "MHz" not in str(val) and "Min" not in str(val) and "Modulation" not in str(val) and str(val).strip() and not math.isnan(float(val))]
                            min_values.extend(min_data)

                    if max_col:
                        max_idx = next((idx for idx, val in enumerate(df[max_col]) if 'max' in str(val).lower()), None)
                        if max_idx is not None:
                            max_data = [float(val) for val in df[max_col].iloc[max_idx + 1:] if "MHz" not in str(val) and "Max" not in str(val) and "Modulation" not in str(val) and str(val).strip() and not math.isnan(float(val))]
                            max_values.extend(max_data)

            else:
                print("No table found on page", page_num)

            return start_row_min, start_row_max, min_values, max_values

        min_values = []
        max_values = []

        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)
            found = False

            for page_num, page in enumerate(reader.pages, start=1):
                text = page.extract_text()
                if search_string in text:
                    found = True
                    start_row_min, start_row_max, min_values, max_values = process_page(page_num, start_row_min, start_row_max, min_values, max_values)
                    break

        if not found:
            print("Search string not found in the PDF.")

        start_row_min = insert_data_to_excel(min_values, start_row_min, start_col_min)
        start_row_max = insert_data_to_excel(max_values, start_row_max, start_col_max)

        workbook.save(excel_path)

        print("Bluetooth_RX_Success")
        return True  # Return True if successful
    except Exception as e:
        print(f"Error occurred: {e}")
        return False  # Return False if there was an error

# Usage example:
if __name__ == "__main__":
    pdf_path = "icp.pdf"
    excel_path = "icp.xlsx"
    sheet_name = "BWC"
    start_cell_min = "D30"
    start_cell_max = "E30"
    search_string = "1-DH5 PRBS"

    success = rx_data(pdf_path, excel_path, sheet_name, search_string, start_cell_min, start_cell_max)
    if success:
        print("Bluetooth RX data extraction and save successful.")
    else:
        print("Bluetooth RX data extraction failed.")

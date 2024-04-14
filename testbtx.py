import tabula
from PyPDF2 import PdfReader
from openpyxl import load_workbook

def btxtest(pdf_path, excel_path, sheet_name, start_cell, search_string):
    print("Starting Bluetooth_TX")
    success = False

    try:
        workbook = load_workbook(excel_path)
        sheet = workbook[sheet_name]

        start_col = 4  # Starting column for data insertion
        start_row = 6  # Starting row for data insertion
        start_row_max = 6  # Maximum row for data insertion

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

        def process_page(page_num, start_row, start_row_max):
            tables = tabula.read_pdf(pdf_path, pages=page_num, multiple_tables=True)
            if tables:
                print("Table found on page", page_num)

                for table_index, df in enumerate(tables):
                    min_col, max_col = None, None
                    for col in df.columns:
                        if df[col].str.contains('min', case=False, na=False).any():
                            min_col = col
                        if df[col].str.contains('max', case=False, na=False).any():
                            max_col = col

                    min_data, max_data = [], []
                    if min_col:
                        min_idx = df.index[df[min_col].str.contains('min', case=False, na=False)].tolist()[0]
                        min_data = [val for val in df[min_col].iloc[min_idx + 1:].tolist() if "MHz" not in str(val) and "Min" not in str(val) and "Modulation" not in str(val)]
                        if table_index == 0:
                            start_row = insert_data_to_excel(min_data, start_row, start_col) 
                        else:
                            start_row = insert_data_to_excel(min_data, start_row + 1, start_col)  
                        
                    if max_col:
                        max_idx = df.index[df[max_col].str.contains('max', case=False, na=False)].tolist()[0]
                        max_data = [val for val in df[max_col].iloc[max_idx + 1:].tolist() if "MHz" not in str(val) and "Max" not in str(val) and "Modulation" not in str(val)]
                        start_row_max = insert_data_to_excel(max_data, start_row_max, start_col + 1)  
                        
                workbook.save(excel_path)
                success = True
            
            else:
                print("No table found on page", page_num)

            return start_row, start_row_max, success

        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)
            found = False

            for page_num, page in enumerate(reader.pages, start=1):
                text = page.extract_text()

                if search_string in text:
                    found = True
                    start_row, start_row_max, success = process_page(page_num, start_row, start_row_max)
                    
                    next_page_num = page_num + 1
                    if next_page_num <= len(reader.pages):
                        _, _, success = process_page(next_page_num, start_row, start_row_max)
                        
                    break

            if not found:
                print("Search string not found in the PDF.")

        print("Bluetooth_TX_Success")

    except Exception as e:
        print(f"An error occurred: {e}")
        success = False

    return success

# Example usage:
if __name__ == "__main__":
    pdf_path = "icp.pdf"
    excel_path = "yosri.xlsx"
    sheet_name = "BWC"
    start_cell = "D6"
    search_string = "7.9.4 CONDUCTED TESTS"

    extraction_success = btxtest(pdf_path, excel_path, sheet_name, start_cell, search_string)
    if extraction_success:
        print("Bluetooth_TX data extraction and saving successful!")
    else:
        print("Bluetooth_TX data extraction and saving failed.")

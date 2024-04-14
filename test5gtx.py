from PyPDF2 import PdfReader
from openpyxl import load_workbook
import tabula

def W5GTX(pdf_paths,excel_paths,sheet_names,search_strings):
    pdf_path = pdf_paths
    excel_path = excel_paths
    sheet_name =  sheet_names
    search_string = search_strings

    print("Starting 5G_TX Extraction")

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

    def process_page(page_num, start_row_min, start_row_max):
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
                    min_data = [val for val in df[min_col].iloc[min_idx + 1:].tolist() if "MHz" not in str(val) and "Min" not in str(val) and "Modulation" not in str(val) and "PASS" not in str(val)]
                    if table_index == 0:
                        start_row_min = insert_data_to_excel(min_data, start_row_min, start_col_min)  # Start from column D
                    else:
                        start_row_min = insert_data_to_excel(min_data, start_row_min + 1, start_col_min)  # Continue from the next available row
                
                if max_col:
                    max_idx = df.index[df[max_col].str.contains('max', case=False, na=False)].tolist()[0]
                    max_data = [val for val in df[max_col].iloc[max_idx + 1:].tolist() if "MHz" not in str(val) and "Max" not in str(val) and "Modulation" not in str(val) and "PASS" not in str(val)]
                    start_row_max = insert_data_to_excel(max_data, start_row_max, start_col_max)  # Start from next column

            workbook.save(excel_path)
        
        else:
            print("No table found on page", page_num)

        return start_row_min, start_row_max

    try:
        workbook = load_workbook(excel_path)
        sheet = workbook[sheet_name]

        start_col_min = 4  
        start_col_max = 5  
        start_row_min = 69  
        start_row_max = 69  

        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)
            found = False

            for page_num, page in enumerate(reader.pages, start=1):
                text = page.extract_text()

                if search_string in text:
                    found = True
                    start_row_min, start_row_max = process_page(page_num, start_row_min, start_row_max)

                    next_page_num = page_num + 1
                    if next_page_num <= len(reader.pages):
                        start_row_min, start_row_max = process_page(next_page_num, start_row_min, start_row_max)
                    
                        next_next_page_num = next_page_num + 1
                        if next_next_page_num <= len(reader.pages):
                            process_page(next_next_page_num, start_row_min, start_row_max)
                    
                    break

            if not found:
                print("Search string not found in the PDF.")

        print("WIFI5_TX_Success")
        return True

    except Exception as e:
        print(f"Error occurred: {str(e)}")
        return False

# Call the function
if __name__ == '__main__':
    W5GTX()

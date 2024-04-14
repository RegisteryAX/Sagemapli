import tabula
from PyPDF2 import PdfReader
from openpyxl import load_workbook

def extract_and_save_data(pdf_path, excel_path, sheet_name, search_string):
    print("Starting ICT")

    try:
        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)

            for page_num in range(len(reader.pages)):
                page = reader.pages[page_num]
                text = page.extract_text()

                if search_string in text:
                    tables = tabula.read_pdf(pdf_path, pages=page_num + 1, multiple_tables=True)
                    if tables:
                        df = tables[0]
                        df_cleaned = df.iloc[1:, [0, 4, 5]]
                        df_cleaned.columns = df_cleaned.iloc[0]
                        df_cleaned = df_cleaned.iloc[1:]

                        wb = load_workbook(excel_path)
                        if sheet_name in wb.sheetnames:
                            ws = wb[sheet_name]
                        else:
                            ws = wb.create_sheet(title=sheet_name)

                        for row_index, row in enumerate(df_cleaned.itertuples(index=False, name=None), start=3):
                            for col_index, value in enumerate(row, start=1):
                                ws.cell(row=row_index, column=col_index, value=value)
                        wb.save(excel_path)
                    else:
                        print("No table found")
                    break
            else:
                print("ICT Tables Not Found")
        print("ICT_Success")
        return True  # Return True if successful
    except Exception as e:
        print(f"Error occurred: {e}")
        return False  # Return False if there was an error

# Usage example:
if __name__ == "__main__":
    pdf_path = "icp.pdf"
    excel_path = "ict.xlsx"
    sheet_name = "ICT"
    search_string = "D0.8V_AVS_STB_CORE"

    success = extract_and_save_data(pdf_path, excel_path, sheet_name, search_string)
    if success:
        print("Data extraction and save successful.")
    else:
        print("Data extraction failed.")

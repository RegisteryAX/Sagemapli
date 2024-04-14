import shutil

def copy_excel_file(src_file, dest_file):
    try:
        shutil.copyfile(src_file, dest_file)
        print("Excel Generated")
    except Exception as e:
        print("An error occurred:", e)

source_file = "icttemplate.xlsx"
destination_file = "icp.xlsx"

if __name__ == '__main__':  
    copy_excel_file(source_file, destination_file)

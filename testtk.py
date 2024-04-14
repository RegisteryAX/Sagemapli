import tkinter as tk
import customtkinter
from tkinter import *
from PIL import ImageTk, Image
from testict import extract_and_save_data
from testbrx import rx_data
from Templategen import copy_excel_file
from testbtx import btxtest
from test2grx import W2GRX
from test2gtx import W2GTX
from test5gtx import W5GTX
import os
customtkinter.set_appearance_mode("light")
customtkinter.set_default_color_theme("blue")
def extractor_window() :
    def insert():

        text_box.insert(0.0,"Starting extraction \n")
        copy_excel_file("icttemplate.xlsx","icp.xlsx")

        text_box.insert(END,"Starting extraction \n")
        pdf_path = "icp.pdf"
        excel_path = "icp.xlsx"


        #Bluetooth
        text_box.insert(END,"Starting Bluetooth extraction \n")
        sheet_name = "BWC"
        start_cell_min = "D30"
        start_cell_max = "E30"
        search_string = "1-DH5 PRBS"
        success = rx_data(pdf_path, excel_path, sheet_name, search_string, start_cell_min, start_cell_max)
        if success:
            text_box.insert(END,"Bluetooth RX data extraction and save successful. \n")
        else:
            text_box.insert(END,"Bluetooth RX data extraction failed. \n")
            start_button.configure(fg_color='#FF0000',text="Failed")

        start_cell = "D6"
        search_string = "7.9.4 CONDUCTED TESTS"


        success = btxtest(pdf_path, excel_path, sheet_name, start_cell, search_string)
        if success:
            text_box.insert(END,"Bluetooth TX data extraction and save successful. \n")
        else:
            text_box.insert(END,"Bluetooth TX data extraction failed. \n")
            start_button.configure(fg_color='#FF0000',text="Failed")

        #WIFI2G
        start_cell_min = "D60"
        start_cell_max = "E60"
        search_string = "Test RX_2G_1"
        success = W2GRX(pdf_path, excel_path, sheet_name, start_cell_min, start_cell_max, search_string)
        if success:
            text_box.insert(END,"2G RX extraction and save successful.\n")
        else:
            text_box.insert(END,"2G RX extraction failed.\n")
            start_button.configure(fg_color='#FF0000',text="Failed")

        search_string = "Test TX_2G_1"
        success = W2GTX(pdf_path,excel_path,sheet_name,search_string)
        if success:
            text_box.insert(END,"2G TX extraction and save successful.\n")
        else:
            text_box.insert(END,"2G TX extraction failed.\n")
            start_button.configure(fg_color='#FF0000',text="Failed")


        #WIFI 5G 
        search_string="mode 802.11ac"
        success=W5GTX(pdf_path,excel_path,sheet_name,search_string)
        if success:
            text_box.insert(END,"5G TX extraction and save successful.\n")
        else:
            text_box.insert(END,"5G TX extraction failed.\n")
            start_button.configure(fg_color='#FF0000',text="Failed")


        #ICT
        sheet_name = "ICT"
        search_string = "D0.8V_AVS_STB_CORE"

        success = extract_and_save_data(pdf_path, excel_path, sheet_name, search_string)
        if success:
            text_box.insert(END,"ICT written successfully \n")
            start_button.configure(fg_color='#00FF36',text="Success")
        else:
            text_box.insert(END,"Data extraction failed. Check files \n")
            start_button.configure(fg_color='#FF0000',text="K.O")






    #main window 
    main=customtkinter.CTk()
    main.title("SagemCom")
    main.iconbitmap("LogoSagem.ico")
    main.geometry("500x600")
    #PhotoImage(master = main, width = 500, height = 600)
    # bg image 
    bg = PhotoImage(file = "bg.png",master=main)  
    label1 = Label( main, image = bg) 
    label1.place(x =-60, y = -20) 

    #textbox
    text_box=customtkinter.CTkTextbox(main,width=400,height=400)
    text_box.pack(pady=90)

    #button frame and button  
    frame=customtkinter.CTkFrame(main)
    frame.pack()
    frame.place(x=50,y=500)
    start_button=customtkinter.CTkButton(frame,text="START",command=insert,width=400,height=50,fg_color='#00A4EB' ,font=('Times New Roman',20), text_color='#ffffff')
    start_button.grid(row=0,column=1)






    main.mainloop()

def look_for_icp():
    
    prod=prodid.get()
    search_directory = os.getcwd()

    # Variable to store the path of the matching PDF file
    pdf_path = None

    # Traverse through the directory and its subdirectories
    for root, directories, files in os.walk(search_directory):
        for filename in files:
            if filename.lower() == prod.lower() and filename.lower().endswith('.pdf'):
                pdf_path = os.path.join(root, filename)
                extractor_window()
            else:
                print("no files")
    # If no matching PDF file is found
    






main2=customtkinter.CTk()
main2.title("SagemCom")
main2.geometry("600x400")
bg2 = PhotoImage(file = "bg.png",master=main2)  
label2 = Label( main2, image = bg2) 
label2.place(x =-10, y = 0) 


prodid = tk.StringVar()

name_label = tk.Label(main2, text = 'Product ID ', font=('calibre',20, 'bold'))
name_label.pack()
name_label.place(x=50,y=170)
name_entry = tk.Entry(main2,textvariable = prodid, font=('calibre',20,'normal'),bg="#BFBFBF")
name_entry.pack()
name_entry.place(x=220,y=170)


frame2=customtkinter.CTkFrame(main2)
frame2.pack()
frame2.place(x=100,y=320)
start_button2=customtkinter.CTkButton(frame2,text="START",command=extractor_window,width=400,height=50,fg_color='#00A4EB' ,font=('Times New Roman',20), text_color='#ffffff')
start_button2.grid(row=0,column=1)


main2.mainloop()

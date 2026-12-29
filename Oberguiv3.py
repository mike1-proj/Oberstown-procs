import tkinter as tk

import os


""" Author Michael McNerney.
This code is a GUI code update for the processing of CSV data log files using the processing module which is contained 
in another windows exe file on Oberstown supervisor PC.
It calls the main data log processing exe file and that process delivers a "completion" info message at the end 
to confirm to the user when the process is complete. To run it again the app has to be shut down and restarted
This version updated 19/12/2026 to account for re write of File_Processver4 as File_Processver5 and the subsequent
possible new location path of the exe file when first  installed"""
root = tk.Tk()

root.geometry("600x500")
root.title("Data Log Processor (MMcN)")
label = tk.Label(root, text="Convert Cylon datalogs into Excel files", font=("Arial)", 18))
label.pack(padx=10, pady=10)


def open_file_pro():
    os.system(r"C:\Users\BMSuser\Ober_fileprocess4\File_Processver4.exe")


button = tk.Button(root, text="Start File Processing", command=open_file_pro, font=('Arial', 10))
button.pack(padx=10, pady=20)


label = tk.Label(root, text="This software will copy and process Cylon Meter datalogs from the archive into "
                            "user friendly Excel files."
                            "                                        "
                            "Click on button above"
                            "                                        "
                            "wait until the PROCESS IS COMPLETED message appears"
                            "                                                   "
                            " 54 meter files will appear in the Renamed_xlsx folder"
                            "                                                                           "
                            " If the process does not complete, close this dialog and run again "
                            "until you have 54 meter files in the Renamed_xlsx folder                   "
                            "Now Copy the files from the Renamed_xlsx folder to a memory stick "
                            "for further use on a PC with Excel as this PC does not have Excel"
                 , wraplength=280, font=("Arial)", 10))
label.pack(padx=10, pady=40)

root.mainloop()
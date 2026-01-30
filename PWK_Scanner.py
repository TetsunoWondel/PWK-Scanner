import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import sys
import os

pd.set_option('display.max_columns', None)

    
def fileSelection():
    file = filedialog.askopenfilename(title="Select a file", filetype=[("Text files", "*.csv")])
    if file:
        messagebox.showinfo(message="File selected is:" + file)
        cleanFile(file)
    else:
        messagebox.showwarning("Warning", "Please make sure the collect file type is selected. \n Accepts only .csv")

def cleanFile(file):
    try:
        df = pd.read_csv(file, dtype=str, engine='python')
        main_col = df[["Arrival", "Name", "Room Type", "Nights", "Membership Number", "Reservation Type", "Rate Code", "Rate"]]
        main_col = main_col.copy()
        # Clean the 'Name' column by stripping whitespace
        main_col.loc[:, "Rate"] = main_col["Rate"].str.replace("Rate Changes", "")
        # Remove rows where 'Room Type' contains 'PM' (case insensitive)
        main_col = main_col[~main_col["Room Type"].str.contains("PM", case=False, na=False)]
        # Removes rows where "Reservation Type" contains "Cancelled" or "Waitlist"        
        main_col = main_col[~main_col["Reservation Type"].str.contains("Cancelled", case=False, na=False)]
        main_col = main_col[~main_col["Reservation Type"].str.contains("Waitlist", case=False, na=False)]

        # Filter out rows with null or empty 'Name' values
        main_col = main_col.loc[main_col['Name'].notnull() & (main_col['Name'].str.strip() != '')]
        # Converts arrival to date for sorting
        main_col.loc[:, "Arrival"] = pd.to_datetime(
        main_col["Arrival"],
        format="%d/%m/%Y",   
        errors="coerce"
        )
        # Sorts by arrival date
        main_valid = main_col.sort_values(by="Arrival", ascending=True) 
        messagebox.showwarning("Cleaner", "File cleaned, please save it")
        saveFile(main_valid)
    except Exception as e:
        messagebox.showerror("Error","""Something went wrong.
                             \n1. Make sure selected file is CSV.
                             \n2. Make sure that the CSV file is NOT tampered with.
                             \n3. Make sure the exported file contains these columns with correct data:
                             \nArrival, Name, Room Type, Nights, Membership Number, Reservation Type, Rate Code, Rate""")
        


def saveFile(main_valid):
    if main_valid is None or main_valid.empty:
        messagebox.showerror("Error", "No data to save")
        return

    file = filedialog.asksaveasfilename(
        title="Save cleaned file",
        filetypes=[("Excel files", "*.xlsx")],
        defaultextension=".xlsx"
    )

    if not file:
        return  # user cancelled

    try:
        main_valid.to_excel(file, index=False)
    except PermissionError:
        messagebox.showerror(
            "Error",
            f"Cannot save file:\n{file}\nIt may be open."
        )
    return


    messagebox.showinfo("Saved", f"File saved to:\n{file}")


def resource_path(relative_path):
    """
    Get absolute path to resource, works for dev and PyInstaller
    """
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)


def howTo():
    path = resource_path("PWK_How-To.docx")
    os.startfile(path)




root = tk.Tk()
root.title("PWK Exporter")


mainframe = ttk.Frame(root, padding=(15, 15, 15, 15))
mainframe.grid(column=0, row=0, sticky=(tk.N, tk.W, tk.S, tk.E))

ttk.Button(mainframe, text="Select File", command=fileSelection, padding=(80, 40)).grid(column=3, row=3, sticky=tk.W)
ttk.Button(mainframe, text="How to use", command=howTo, padding=(80, 40)).grid(column=3, row=4, sticky=tk.W)

root.columnconfigure(0, weight=1)
root.rowconfigure(0, weight=1)
mainframe.columnconfigure(2, weight=1)
root.mainloop()






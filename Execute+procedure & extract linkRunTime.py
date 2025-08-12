import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import win32com.client as com
import os
from pathlib import Path
import re
import math
# sha8alll  bs networks bta3t elbase model 
'''
def activate_and_run_procedures(Visum):
    try:
        for i in range(2, 8):  # Activate procedures 2 to 7
            Visum.Procedures.Operations.GetAll[i].SetAttValue("Active", True)
        Visum.Procedures.Execute()
        return True
    except Exception as e:
        return False
'''

def extract_link_runtimes_with_od(ver_file_path, excel_output_path):
    try:
        Visum = com.Dispatch("Visum.Visum")
        Visum.LoadVersion(ver_file_path)

        # Run procedures if needed (assuming function exists)
        # if not activate_and_run_procedures(Visum):
        #     return False, f"Failed to activate/execute procedures in {ver_file_path}"

        line_routes = Visum.Net.LineRoutes
        runtime_data = []

        for lr in line_routes.GetAll:
            runtime_seconds = lr.AttValue("LinkRunTime")
            runtime_minutes = math.ceil(runtime_seconds / 60) + 8 if runtime_seconds is not None else None
            runtime_data.append({'Trip Time': runtime_minutes})

        # Look for the OD Excel file
        ver_folder = os.path.dirname(ver_file_path)
        excel_files = [f for f in os.listdir(ver_folder) if f.lower().endswith('.xlsx')]
        od_data = None

        for excel_file in excel_files:
            try:
                excel_path = os.path.join(ver_folder, excel_file)
                od_df = pd.read_excel(excel_path, sheet_name='O-D Stops Passenger')
                if 'Arafat_Stop_ID' in od_df.columns and 'MOZD_Stop_ID' in od_df.columns:
                    od_data = od_df[['Arafat_Stop_ID', 'MOZD_Stop_ID']]
                    break
            except:
                continue

        runtime_df = pd.DataFrame(runtime_data)

        # Combine OD data with runtime
        if od_data is not None and len(od_data) == len(runtime_df):
            combined_df = pd.concat([od_data, runtime_df], axis=1)
        else:
            combined_df = runtime_df.copy()
            combined_df['Arafat_Stop_ID'] = None
            combined_df['MOZD_Stop_ID'] = None
            if od_data is not None:
                combined_df.iloc[:len(od_data), combined_df.columns.get_loc('Arafat_Stop_ID')] = od_data['Arafat_Stop_ID'].values
                combined_df.iloc[:len(od_data), combined_df.columns.get_loc('MOZD_Stop_ID')] = od_data['MOZD_Stop_ID'].values

        # Reorder columns
        combined_df = combined_df[['Arafat_Stop_ID', 'MOZD_Stop_ID', 'Trip Time']]

        # Save to Excel
        combined_df.to_excel(excel_output_path, index=False)
        Visum.SaveVersion(ver_file_path)
        return True, f"Processed and saved {len(combined_df)} records."

    except Exception as e:
        return False, f"Error: {str(e)}"
    finally:
        try:
            Visum = None
        except:
            pass


def process_all_networks(input_folder, output_folder):
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    processed_files = 0
    error_files = []

    for root, dirs, files in os.walk(input_folder):
        for file in files:
            if file.lower().endswith('.ver'):
                ver_file_path = os.path.join(root, file)
                number_match = re.search(r'_(\d+)', file)
                output_filename = f"Iteration{number_match.group(1)}_LinkRunTime.xlsx" if number_match else f"{os.path.splitext(file)[0]}_LinkRunTime.xlsx"
                excel_output_path = os.path.join(output_folder, output_filename)

                success, message = extract_link_runtimes_with_od(ver_file_path, excel_output_path)
                if success:
                    processed_files += 1
                else:
                    error_files.append((file, message))

    return True, f"Processed {processed_files} files.\nErrors in {len(error_files)} files:\n" + "\n".join([f"{f[0]}: {f[1]}" for f in error_files])

def browse_input_folder():
    folderpath = filedialog.askdirectory(title="Select Folder Containing Visum Networks")
    if folderpath:
        input_folder_entry.delete(0, tk.END)
        input_folder_entry.insert(0, folderpath)

def browse_output_folder():
    folderpath = filedialog.askdirectory(title="Select Output Folder for Excel Files")
    if folderpath:
        output_folder_entry.delete(0, tk.END)
        output_folder_entry.insert(0, folderpath)

def execute_extraction():
    input_folder = input_folder_entry.get()
    output_folder = output_folder_entry.get()

    if not input_folder or not output_folder:
        messagebox.showerror("Error", "Please select both input and output folders")
        return

    process_button.config(state=tk.DISABLED, text="Processing...")
    root.update()

    success, message = process_all_networks(input_folder, output_folder)

    process_button.config(state=tk.NORMAL, text="Run & Extract from All Networks")

    if success:
        messagebox.showinfo("Completed", message)
    else:
        messagebox.showerror("Failed", message)


# GUI Setup
root = tk.Tk()
root.title("Visum Network Processor")
root.geometry("650x300")

tk.Label(root, text="Input Folder with Visum Networks:").grid(row=0, column=0, padx=10, pady=5, sticky='w')
input_folder_entry = tk.Entry(root, width=50)
input_folder_entry.grid(row=0, column=1, padx=5, pady=5)
tk.Button(root, text="Browse", command=browse_input_folder).grid(row=0, column=2, padx=5)

tk.Label(root, text="Output Folder for Excel Files:").grid(row=1, column=0, padx=10, pady=5, sticky='w')
output_folder_entry = tk.Entry(root, width=50)
output_folder_entry.grid(row=1, column=1, padx=5, pady=5)
tk.Button(root, text="Browse", command=browse_output_folder).grid(row=1, column=2, padx=5)

process_button = tk.Button(root, text="Run & Extract from All Networks", command=execute_extraction, bg='blue', fg='white')
process_button.grid(row=2, column=1, pady=20)
'''
tk.Label(root, text="This tool activates all procedures in each .ver file, executes them,\n"
                   "extracts LinkRunTime and OD data, then exports the result as Excel.\n"
                   "Make sure OD Excel sheets exist in the same folder with correct format.",
         justify=tk.LEFT).grid(row=3, column=0, columnspan=3, padx=10, pady=10)
'''         


root.mainloop()

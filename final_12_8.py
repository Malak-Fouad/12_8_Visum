import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import simpledialog, filedialog, messagebox
from PIL import Image, ImageTk  
import math
import pulp
import os
import win32com.client
import pythoncom
import sys 
import time
from datetime import datetime
import subprocess


# Initialize global variables
file_destination = None
file_origin = None
output_df = None
mzd_output_df = None 
coding_df = None
iterations_file_path = None
iterations_df = None



def load_destination_file():
    global file_destination
    file_destination = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if file_destination:
        label_destination.config(text="Destination data loaded successfully")

def load_origin_file():
    global file_origin
    file_origin = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if file_origin:
        label_origin.config(text="Origin data loaded successfully")



def Operational_plan():
    global output_df, mzd_output_df, coding_df  # Declare as global
    
    try:
        # Get user inputs from the GUI
        pilgrims_area = float(entry_pilgrims_area.get())
        total_time_frame = int(entry_total_time_frame.get())
        one_way_TT = int(entry_one_way_TT.get())
        min_headway = int(entry_min_headway.get())
        loop_entry = int(entry_loop_entry.get())
        
        # Load Excel files
        df1 = pd.read_excel(file_destination)
        df2 = pd.read_excel(file_origin)

        # Process Destination Data
        df1['area'] = np.ceil(df1['area'])
        df1['capacity'] = np.floor(df1['area'] / pilgrims_area).astype(int)
        total_mzd_stops = int(sum(row['No. of MZD stops'] for index, row in df1.iterrows()))

        if loop_entry == 1:
            current_mzd_stop_id, current_mzd_zone_id = 31001, 21001
        elif loop_entry == 2:
            current_mzd_stop_id, current_mzd_zone_id = 32001, 22001
        elif loop_entry == 3:
            current_mzd_stop_id, current_mzd_zone_id = 33001, 23001
        elif loop_entry == 4:
            current_mzd_stop_id, current_mzd_zone_id = 34001, 24001
        else:
            raise ValueError("Invalid loop entry.")

        landing_area_list, mzd_zone_id_list, mzd_stop_id_list = [], [], []
        for index, row in df1.iterrows():
            num_stops = row['No. of MZD stops']
            for i in range(num_stops):
                landing_area = f"landing area {index + 1}"
                landing_area_list.append(landing_area)
                if i == 0 or landing_area != landing_area_list[-1]:
                    mzd_zone_id_list.append(current_mzd_zone_id)
                    current_mzd_zone_id += 1
                else:
                    mzd_zone_id_list.append(mzd_zone_id_list[-1])

                mzd_stop_id_list.append(current_mzd_stop_id)
                current_mzd_stop_id += 1

        mzd_output_df = pd.DataFrame({
            'MZD_Landing_Area': landing_area_list,
            'MZD_zone_id': mzd_zone_id_list,
            'MZD_stop_id': mzd_stop_id_list
        })

        time_frame = total_time_frame - one_way_TT
        arafat_stop_id_list, arafat_zone_code_list, arafat_zone_name_list = [], [], []
        stop_area_list, hags_list, rounds_list, bus_capacity_list = [], [], [], []
        time_frame_list, headway_list, num_stations_list, headway2_highest, headway2_remaining =[], [], [], [], []
        bus_type_list = [] 


        if loop_entry == 1:
            arafat_stop_id = 11001
            arafat_zone_code = 1001
        elif loop_entry == 2:
            arafat_stop_id = 12001
            arafat_zone_code = 2001
        elif loop_entry == 3:
            arafat_stop_id = 13001
            arafat_zone_code = 3001
        elif loop_entry == 4:
            arafat_stop_id = 14001
            arafat_zone_code = 4001
        else:
            raise ValueError("Invalid loop entry. Expected 1 or 2.")

        for index, row in df2.iterrows():
            num_stations, camp_id = row['number_of_stations   '], row['camp_name']
            stop_area, hags = np.ceil(row['camp_area'] / num_stations), np.floor(row['number_of_pilgrims '] / num_stations)
            bus_capacity = int(row['Bus Capacity'])  # Get bus capacity from row
            rounds = np.ceil(hags / bus_capacity) if bus_capacity > 0 else 0

            for _ in range(num_stations):
                arafat_stop_id_list.append(arafat_stop_id)
                arafat_zone_code_list.append(arafat_zone_code)
                arafat_zone_name_list.append(camp_id)
                stop_area_list.append(int(stop_area))
                hags_list.append(int(hags))
                rounds_list.append(rounds)
                time_frame_list.append(time_frame)
                headway = time_frame / (rounds - 1) if rounds > 1 else 0 
                headway_list.append(headway)
                num_stations_list.append(num_stations)
                bus_capacity_list.append(bus_capacity)  
                #new
                bus_type = 'Normal' if bus_capacity == 47 else 'High Capacity'
                bus_type_list.append(bus_type)


                arafat_stop_id += 1
            arafat_zone_code += 1

        output_df = pd.DataFrame({
            'Arafat_Stop_ID': arafat_stop_id_list,
            'Arafat_Zone_Code': arafat_zone_code_list,
            'Arafat_Zone_Name': arafat_zone_name_list,
            'Stop_Area': stop_area_list,
            'Hags': hags_list,
            'Rounds': rounds_list,
            'Time_Frame': time_frame_list,
            'Bus Capacity': bus_capacity_list,
            'Headway': headway_list,
            'No. of Stations/camp': num_stations_list,
            'Type of bus': bus_type_list
        })
        
        output_df['Stop_Area'] = pd.to_numeric(output_df['Stop_Area'], errors='coerce')
        output_df['Hags'] = pd.to_numeric(output_df['Hags'], errors='coerce')

        total_hags = int(sum(row['number_of_pilgrims '] for index, row in df2.iterrows())) 
        total_arafat_stops = int(sum(row['number_of_stations   '] for index, row in df2.iterrows())) 
        summary_df = pd.DataFrame({
            'Total Hags Arafat': [total_hags],
            'Total No. of Arafat Stops': [total_arafat_stops]
        })

        if loop_entry == 1:
            arafat_stop_id_coding = 11001
            arafat_zone_code = 1001
        elif loop_entry == 2:
            arafat_stop_id_coding = 12001
            arafat_zone_code = 2001
        elif loop_entry == 3:
            arafat_stop_id_coding = 13001
            arafat_zone_code = 3001
        elif loop_entry == 4:
            arafat_stop_id_coding = 14001
            arafat_zone_code = 4001
        else:
            raise ValueError("Invalid loop entry.")

        arafat_stop_id_list_coding = []
        arafat_zone_code_list = []
        arafat_zone_name_list_coding = []

        for index, row in df2.iterrows():
            num_stations = row['number_of_stations   ']
            camp_name = row['camp_name'] 

            for station in range(num_stations):
                arafat_stop_id_list_coding.append(arafat_stop_id_coding)
                arafat_zone_code_list.append(arafat_zone_code)
                arafat_zone_name_list_coding.append(camp_name)

                arafat_stop_id_coding += 1
            arafat_zone_code += 1

        coding_df = pd.DataFrame({
            'Arafat_Stop_ID': arafat_stop_id_list_coding,
            'Arafat_Zone_Code': arafat_zone_code_list,
            'Arafat_Zone_Name': arafat_zone_name_list_coding
        })

        total_arafat_stops_numeric = total_arafat_stops
        total_mzd_stops_numeric = total_mzd_stops

        shortage_in_mzd_stops = total_mzd_stops_numeric - total_arafat_stops_numeric

        headway2_list = []
        headway2_highest =[]
        headway2_remaining =[]

        double_min_headway = min_headway * 2

        if shortage_in_mzd_stops >= 0:
            for headway in headway_list:
                headway_rounded_down = np.floor(headway)
                if shortage_in_mzd_stops >= 0:
                    if headway_rounded_down >= min_headway:
                        headway2 = headway_rounded_down
                    else:
                        headway2 = min_headway
                else:
                    headway2 = None

                headway2_list.append(headway2)
            output_df['Headway2'] = headway2_list
            output_df['Stages'] = 1
            output_df['Mzd stops'] = 1 / output_df['Stages']

        else:
            double_shortage = abs(shortage_in_mzd_stops) * 2
            highest_headways = output_df.nlargest(double_shortage, 'Headway')
            remaining_headways = output_df.drop(highest_headways.index)
            for headway in highest_headways['Headway']:
                headway_rounded_down = np.floor(headway)
                if headway_rounded_down >= double_min_headway:
                    headway2_highest.append(headway_rounded_down)  
                else:
                    headway2_highest.append(double_min_headway)
            highest_headways['Stages'] = 2
            highest_headways['Mzd stops'] = 1 / highest_headways['Stages']

            for headway in remaining_headways['Headway']:
                headway_rounded_down = np.floor(headway)
                if headway_rounded_down >= min_headway:
                    headway2_remaining.append(headway_rounded_down)
                else:
                    headway2_remaining.append(min_headway)
            remaining_headways['Stages'] = 1
            remaining_headways['Mzd stops'] = 1 / remaining_headways['Stages']

            highest_headways['Headway2'] = headway2_highest
            remaining_headways['Headway2'] = headway2_remaining

            output_df = pd.concat([highest_headways, remaining_headways]).sort_index()

        output_df['Rounds2'] = output_df.apply(lambda row: min(row['Rounds'], np.floor((row['Time_Frame'] / row['Headway2']) + 1)), axis=1) 
        output_df['Frame2'] = output_df.apply(lambda row: row['Headway2'] * (row['Rounds2'] - 1) if row['Rounds2'] > 1 else 0, axis=1)       
        output_df['Hags2'] = output_df.apply(lambda row: min(row['Hags'], row['Rounds2'] * row['Bus Capacity']) if pd.notna(row['Hags']) and pd.notna(row['Rounds2']) and pd.notna(row['Bus Capacity']) else 0,axis=1)
        output_df['Area_Per_Hag'] = output_df.apply(lambda row: np.round(row['Stop_Area'] / row['Hags2'], 2) if row['Hags2'] > 0 else 0, axis=1)

        necessary_columns = [
            'Arafat_Stop_ID', 'Arafat_Zone_Code', 'Arafat_Zone_Name','No. of Stations/camp',
            'Stop_Area','Hags', 'Rounds', 'Time_Frame','Headway', 'Headway2', 'Stages',
            'Mzd stops', 'Rounds2', 'Frame2', 'Hags2', 'Area_Per_Hag', 'Bus Capacity','Type of bus',
        ]

        final_columns = necessary_columns
        
        output_df = output_df[final_columns]

        output_file = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Save Excel File As"
        )

        if output_file:
            with pd.ExcelWriter(output_file, engine='xlsxwriter') as writer:
                workbook = writer.book
                comma_format = workbook.add_format({'num_format': '#,##0'})
                try:
                    mzd_output_df.to_excel(writer, sheet_name='MZD_Stops Coding', index=False)
                    worksheet = writer.sheets['MZD_Stops Coding']
                    two_decimal_columns = []  
                    apply_comma_format_to_columns(worksheet, mzd_output_df, exclude_columns=['MZD_zone_id', 'MZD_stop_id'], comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                except KeyError as e:
                    print(f"KeyError in mzd_output_df: {e}")
                    
                try:
                    output_df.to_excel(writer, sheet_name='Operational plan', index=False)
                    worksheet = writer.sheets['Operational plan']
                    two_decimal_columns = []  
                    apply_comma_format_to_columns(worksheet, output_df, exclude_columns=['Arafat_Stop_ID', 'Arafat_Zone_Code'], comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                except KeyError as e:
                    print(f"KeyError in output_df: {e}")
                    
                try:
                    coding_df.to_excel(writer, sheet_name='Arafat_Stops Coding', index=False)
                    worksheet = writer.sheets['Arafat_Stops Coding']
                    two_decimal_columns = []  
                    apply_comma_format_to_columns(worksheet, coding_df, exclude_columns=['Arafat_Stop_ID','Arafat_Zone_Code'], comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                except KeyError as e:
                    print(f"KeyError in coding_df: {e}")

            messagebox.showinfo("Success", f"Data written to '{output_file}' successfully!")
        else:
            messagebox.showwarning("Cancelled", "File save was cancelled.")

    except Exception as e:
        messagebox.showerror("Error", str(e))

def generate_add_lines_input():
    try:
        # Get parameters from GUI
        loop_entry = int(entry_loop_entry.get())
        min_headway = int(entry_min_headway.get())
        
        # Ask for Visum network file
        network_file = filedialog.askopenfilename(
            title="Select Visum Network File", 
            filetypes=[("Visum Files", "*.ver"), ("All Files", "*.*")]
        )
        if not network_file:
            messagebox.showwarning("Warning", "No network file selected")
            return

        # Ask for input folder with OD files
        input_folder = filedialog.askdirectory(title="Select Folder of generated Iterations")
        if not input_folder:
            messagebox.showwarning("Warning", "No input folder selected")
            return

        # Ask for output folder
        output_folder = filedialog.askdirectory(title="Select Output Folder that will be input of add lines")
        if not output_folder:
            messagebox.showwarning("Warning", "No output folder selected")
            return

        # Initialize COM
        pythoncom.CoInitialize()
        Visum = None
        
        try:
            # Connect to Visum
            for attempt in range(3):
                try:
                    Visum = win32com.client.Dispatch("Visum.Visum")
                    print("Connected to Visum")
                    break
                except Exception as e:
                    if attempt == 2:
                        raise Exception(f"Failed to connect to Visum after 3 attempts: {str(e)}")
                    time.sleep(2)

            # Load network version
            Visum.LoadVersion(network_file)
            print(f"Loaded network: {network_file}")

            # Get stop points data
            stop_points = Visum.Net.StopPoints.GetMultipleAttributes(["NO", "CODE"])
            stop_df = pd.DataFrame(stop_points, columns=["No", "Code"])
            stop_df = stop_df.astype({"No": "int", "Code": "int"})
            code_to_no = stop_df.set_index("Code")["No"].to_dict()

            # Get start/end stop point (code 1)
            start_end_stop_points = stop_df[stop_df["Code"] == 1]["No"].values
            start_stop_point = start_end_stop_points[0] if len(start_end_stop_points) > 0 else ""
            end_stop_point = start_end_stop_points[0] if len(start_end_stop_points) > 0 else ""

            # Process all Excel files in input folder
            excel_files = [f for f in os.listdir(input_folder) if f.lower().endswith(('.xlsx', '.xls'))]
            if not excel_files:
                raise Exception("No Excel files found in input folder")

            processed_count = 0
            error_files = []

            for excel_file in excel_files:
                file_path = os.path.join(input_folder, excel_file)
                try:
                    print(f"\nProcessing file: {excel_file}")
                    
                    # Load OD data
                    od_df = pd.read_excel(file_path)
                    
                    # Validate required columns
                    required_columns = ["Origin", "Destination"]
                    missing_cols = [col for col in required_columns if col not in od_df.columns]
                    if missing_cols:
                        raise Exception(f"Missing columns: {', '.join(missing_cols)}")

                    # Initialize lists for DataFrame
                    pu_lines = []
                    route_names = []
                    start_points = []
                    end_points = []
                    headways = []
                    start_times = []
                    rounds = []
                    third_points = []
                    fourth_points = []
                    iterations = []
                    
                    for i, row in od_df.iterrows():
                        # Process origin
                        try:
                            origin = str(row["Origin"]).strip()
                            origin_code = int(float(origin)) if origin else None
                            third_point = code_to_no.get(origin_code, "")
                        except (ValueError, TypeError):
                            third_point = ""
                        
                        # Process destination
                        try:
                            destination = str(row["Destination"]).strip()
                            destination_code = int(float(destination)) if destination else None
                            fourth_point = code_to_no.get(destination_code, "")
                        except (ValueError, TypeError):
                            fourth_point = ""
                        
                        # Get Headway2 and Rounds2 from output_df if available
                        headway = min_headway
                        num_rounds = 1
                        if 'output_df' in globals():
                            try:
                                match = output_df[output_df['Arafat_Stop_ID'] == int(float(origin))].iloc[0]
                                headway = match['Headway2']
                                num_rounds = match['Rounds2']
                            except:
                                pass
                        
                        # Append all values to lists
                        pu_lines.append(f"loop{loop_entry}_line1_{str(i+1).zfill(3)}")
                        route_names.append(f"loop{loop_entry}_line1_{str(i+1).zfill(3)}")
                        start_points.append(start_stop_point)
                        end_points.append(end_stop_point)
                        headways.append(headway)
                        start_times.append("13:00:00")
                       # rounds.append(num_rounds)
                        rounds.append(1)
                        third_points.append(third_point)
                        fourth_points.append(fourth_point)
                        iterations.append(1)

                    # Create output filename
                    base_name = os.path.splitext(excel_file)[0]
                    #output_filename = f"loop{loop_entry}_{base_name}.csv"
                    
                    existing = [f for f in os.listdir(output_folder) if f.startswith("Iteration") and f.endswith(".csv")]
                    output_filename = f"Iteration{len(existing)+1}.csv"



                    output_path = os.path.join(output_folder, output_filename)

                    # Create output DataFrame
                    filtered_df = pd.DataFrame({
                        "PuT_Line": pu_lines,
                        "Route_Name": route_names,
                        "Start_StopPointID": start_points,
                        "End_StopPointID": end_points,
                        "Headway(minutes)": headways,
                        "Start_Time": start_times,
                        "No_of_Rounds": rounds,
                        "Third_StopPointID": third_points,
                        "Fourth_StopPointID": fourth_points,
                        "Iteration_Count": iterations
                    })

                    # Save output
                    #filtered_df.to_excel(output_path, index=False)
                    filtered_df.to_csv(output_path, index=False)

                    print(f"Saved output to: {output_path}")
                    processed_count += 1

                except Exception as e:
                    error_msg = f"Error processing {excel_file}: {str(e)}"
                    print(error_msg)
                    error_files.append((excel_file, str(e)))
                    continue

            # Summary report
            summary = (
                f"Processing complete!\n\n"
                f"Files processed: {processed_count}\n"
                f"Files with errors: {len(error_files)}\n\n"
                f"Network file: {os.path.basename(network_file)}\n"
                f"Input folder: {input_folder}\n"
                f"Output folder: {output_folder}"
            )

            if error_files:
                summary += "\n\nFiles with errors:\n" + "\n".join([f"{f[0]}: {f[1]}" for f in error_files])

            messagebox.showinfo("Processing Complete", summary)

        except Exception as e:
            messagebox.showerror("Error", f"Processing failed: {str(e)}")
        finally:
            if Visum is not None:
                try:
                    Visum = None
                except:
                    pass
            pythoncom.CoUninitialize()

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {str(e)}")


def generate_iterations_file():
    global output_df, mzd_output_df
    
    if output_df is None or mzd_output_df is None:
        messagebox.showerror("Error", "Please process the data first using 'Save to Excel' button")
        return None, None
    
    try:
        # Create a list to hold all combinations
        iterations_data = []
        
        # Get all unique origins and their hags
        origins = output_df[['Arafat_Stop_ID', 'Hags2']].drop_duplicates()
        
        # Get all destinations with their landing areas
        destinations = mzd_output_df[['MZD_stop_id', 'MZD_Landing_Area']]
        
        # Create all possible origin-destination combinations
        for _, origin_row in origins.iterrows():
            origin = origin_row['Arafat_Stop_ID']
            hags = origin_row['Hags2']
            
            for _, dest_row in destinations.iterrows():
                destination = dest_row['MZD_stop_id']
                landing_area = dest_row['MZD_Landing_Area']
                
                iterations_data.append({
                    'Origin': origin,
                    'Destination': destination,
                    'Hags': hags,
                    'Landing Area': landing_area
                })
        
        # Create DataFrame from the combinations
        iterations_df = pd.DataFrame(iterations_data)
        
        # Save the iterations file
        iterations_file = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Save Iterations File As"
        )
        
        if iterations_file:
            iterations_df.to_excel(iterations_file, index=False)
            messagebox.showinfo("Success", f"Iterations file saved as '{iterations_file}'")
            return iterations_file, iterations_df  # Return both path and DataFrame
        else:
            messagebox.showwarning("Cancelled", "Iterations file save was cancelled.")
            return None, None
            
    except Exception as e:
        messagebox.showerror("Error", f"Failed to generate iterations file: {str(e)}")
        return None, None
def apply_comma_format_to_columns(worksheet, df, exclude_columns=None, comma_format=None, two_decimal_columns=None):
    if exclude_columns is None:
        exclude_columns = []
    
    if two_decimal_columns is None:
        two_decimal_columns = []

    for col_num, col in enumerate(df.columns):
        if col not in exclude_columns:
            worksheet.set_column(col_num, col_num, None, comma_format)
        if col in two_decimal_columns:
            decimal_format = worksheet.book.add_format({'num_format': '#,##0.00'})
            worksheet.set_column(col_num, col_num, None, decimal_format)
def generate_iterations():
    global iterations_file_path, iterations_df
    
    # Check if we have the data already
    if iterations_df is None:
        # If not, try to generate it
        iterations_file_path, iterations_df = generate_iterations_file()
        if iterations_df is None:
            return
    
    # Ask for output folder
    output_folder = filedialog.askdirectory(title="Select Output Folder for Iterations Results")
    if not output_folder:
        messagebox.showwarning("Cancelled", "Optimization cancelled - no output folder selected")
        return
    
    try:
        df = iterations_df  # Use the stored DataFrame
        origins = df["Origin"].unique()
        destinations = df["Destination"].unique()
        # Dictionaries for quick lookups
        hags_dict = df.set_index("Origin")["Hags"].to_dict()
        landing_area_dict = df.set_index("Destination")["Landing Area"].to_dict()

        # Landing Area capacities (you can make these configurable)
        landing_area_capacity = {
            "landing area 1": 13940,
            "landing area 2": 114344,
            "landing area 3": 33140
        }

        # Groups requiring sequential assignment (configurable)
        sequential_groups = [
            [11004, 11005],# [11014, 11015],
            [11001, 11002, 11003],
            [11008, 11009], [11006, 11007]
            #[11048, 11049], [11046, 11047], [11016, 11017, 11018]
        ]

        # ====== OPTIMIZATION ======
        solution_count = 0
        max_solutions = 5  # Number of iterations/files to generate
        previous_solutions = []

        # Create progress window
        progress_window = tk.Toplevel(root)
        progress_window.title("Optimization Progress")
        progress_label = tk.Label(progress_window, text="Starting optimization...", font=("Arial", 12))
        progress_label.pack(pady=10)
        progress_window.update()

        while solution_count < max_solutions:
            progress_label.config(text=f"Generating Iteration {solution_count + 1} of {max_solutions}")
            progress_window.update()
            
            # Create problem
            prob = pulp.LpProblem("LandingAreaAssignment", pulp.LpMinimize)
            x = pulp.LpVariable.dicts("Assign", [(o, d) for o in origins for d in destinations], cat=pulp.LpBinary)
            
            # Dummy objective (PuLP requires one)
            prob += 0

            # === CONSTRAINTS ===
            # 1. Each origin assigned to exactly one destination
            for o in origins:
                prob += pulp.lpSum(x[o, d] for d in destinations) == 1

            # 2. Each destination gets at most one origin
            for d in destinations:
                prob += pulp.lpSum(x[o, d] for o in origins) <= 1

            # 3. Sequential groups must be in order and same landing area
            for group in sequential_groups:
                for i in range(len(group) - 1):
                    prob += (pulp.lpSum(d * x[group[i], d] for d in destinations) + 1 ==
                            pulp.lpSum(d * x[group[i + 1], d] for d in destinations))
                    
                    # Same landing area constraint
                    for d1 in destinations:
                        for d2 in destinations:
                            if landing_area_dict[d1] != landing_area_dict[d2]:
                                prob += x[group[i], d1] + x[group[i + 1], d2] <= 1

            # 4. Landing area capacity constraints
            for la, cap in landing_area_capacity.items():
                prob += pulp.lpSum(hags_dict[o] * x[o, d] 
                        for o in origins 
                        for d in destinations 
                        if landing_area_dict[d] == la) <= cap

            # 5. Avoid duplicate solutions
            for sol in previous_solutions:
                prob += pulp.lpSum(x[o, d] for o, d in sol) <= len(sol) - 1

            # Solve
            status = prob.solve(pulp.PULP_CBC_CMD(msg=False))

            if status != pulp.LpStatusOptimal:
                progress_label.config(text="No more unique solutions found.")
                progress_window.update()
                break

            # Extract assignments
            assignments = []
            for o in origins:
                for d in destinations:
                    if pulp.value(x[o, d]) == 1:
                        assignments.append({
                            "Origin": o,
                            "Destination": d,
                            #"Landing Area": landing_area_dict[d],  #hnaa
                            "Hags": hags_dict[o]
                        })


            final_df = pd.DataFrame(assignments)
         

            output_file = os.path.join(output_folder, f"Iteration{solution_count + 1}.xlsx")
            try:
                final_df.to_excel(output_file, index=False)
                current_solution = [(o, d) for o, d in zip(final_df["Origin"], final_df["Destination"])]
         
                previous_solutions.append(current_solution)
                solution_count += 1

            except PermissionError:
                progress_label.config(text=f"ERROR: Could not save {output_file}. Close the file if open.")
                progress_window.update()
                break

        progress_label.config(text=f"Done. Generated {solution_count} solution files in:\n{output_folder}")
        tk.Button(progress_window, text="Close", command=progress_window.destroy).pack(pady=10)
        
    except Exception as e:
        messagebox.showerror("Optimization Error", str(e))
        if 'progress_window' in locals():
            progress_window.destroy()

def generate_skim():
    global iterations_file_path, iterations_df
    iterations_file_path, iterations_df = generate_iterations_file()


def run_create_matrix_file():
    try:
        file_path = r"C:\Users\m.raffat\Downloads\Final_updated_in_sequential_Kidana-main\Final_updated_in_sequential_Kidana-main\create_new_matrix+export_input_of passengers_bus_matrixes.py"
        subprocess.Popen(['python', file_path])
    except Exception as e:
        print(f"Error running create_new_matrix python file: {e}")


def run_addlines_passengers_and_bus_matrix():
    try:
        file_path = r"C:\Users\m.raffat\Downloads\Final_updated_in_sequential_Kidana-main\Final_updated_in_sequential_Kidana-main\Addlines+passenger&bus matrix.py"
        
        if not os.path.exists(file_path):
            print(f"File not found: {file_path}")
            return
        
        subprocess.Popen(['python', file_path])
    except Exception as e:
        print(f"Error running Addlines+passenger&bus matrix python file: {e}")


def extract_link_run_time():
    file_path = r"C:\Users\m.raffat\Downloads\Final_updated_in_sequential_Kidana-main\Final_updated_in_sequential_Kidana-main\Execute+procedure & extract linkRunTime.py"
    
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}")
        return
    
    subprocess.Popen(['python', file_path])


def gui_updated_for_new_operational_plan():
    file_path = r"C:\Users\m.raffat\Downloads\Final_updated_in_sequential_Kidana-main\Final_updated_in_sequential_Kidana-main\creating opertional plans after extract link run time.py"
    
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}")
        return
    
    subprocess.Popen(['python', file_path])

    
def generate_CSVS_Many_buses():
    file_path = r"C:\Users\m.raffat\Downloads\Final_updated_in_sequential_Kidana-main\Final_updated_in_sequential_Kidana-main\generate_CSVS_Many_buses.py"
    
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}")
        return
    
    subprocess.Popen(['python', file_path])
    
def generate_passenger_bus_matrices_for_many_buses():
    file_path = r"C:\Users\m.raffat\Downloads\Final_updated_in_sequential_Kidana-main\Final_updated_in_sequential_Kidana-main\generate_passenger_bus_matrices_for_many_buses.py"
    
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}")
        return
    
    subprocess.Popen(['python', file_path])

def run_extract_visum_data():
    file_path = r"C:\Users\m.raffat\Documents\Pyhton Codes\extract_visum_data.py"
    
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}")
        return
    
    subprocess.Popen(['python', file_path])

def Rename_Copy_in_Main_FOLDER():
    file_path = r"C:\Users\m.raffat\Documents\Pyhton Codes\Rename & Copy in Main FOLDER.py"
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}")
        return
    
    subprocess.Popen(['python', file_path])



# Fonts and colors
label_font = ("Arial", 18)
label2_font = ("Arial", 11)
button_font = ("Verdana", 18, "bold")
entry_font = ("Helvetica", 18)

label_bg = "#D3D3D3"
label_fg = "#2C2C2C"
button_bg = "#4A4A4A"
button_fg = "#FFFFFF"
entry_bg = "#E6E6E6"
entry_fg = "#000000"

# Root window
root = tk.Tk()
root.title("Pilgrims Transportation Planning System")
root.configure(bg=label_bg)
root.geometry("800x700")

# Scrollable canvas setup
canvas = tk.Canvas(root, bg=label_bg, highlightthickness=0)
scrollbar = tk.Scrollbar(root, orient="vertical", command=canvas.yview)
scrollable_frame = tk.Frame(canvas, bg=label_bg)


scrollable_frame.bind(
    "<Configure>",
    lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
)

canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

def _on_mousewheel(event):
    canvas.yview_scroll(int(-1*(event.delta/120)), "units")

canvas.bind_all("<MouseWheel>", _on_mousewheel)

# GUI Content starts here

tk.Label(scrollable_frame, text="Load Input Files", font=label_font, bg=label_bg, fg=label_fg).pack(pady=5)

tk.Button(scrollable_frame, text="Load Arafat File", command=load_origin_file,
          font=button_font, bg=button_bg, fg=button_fg).pack()

label_origin = tk.Label(scrollable_frame, text="No file loaded", font=label2_font, bg=label_bg, fg=label_fg)
label_origin.pack()

tk.Button(scrollable_frame, text="Load Muzdalifah File", command=load_destination_file,
          font=button_font, bg=button_bg, fg=button_fg).pack()

label_destination = tk.Label(scrollable_frame, text="No file loaded", font=label2_font, bg=label_bg, fg=label_fg)
label_destination.pack()

tk.Label(scrollable_frame, text="Enter Parameters", font=label_font, bg=label_bg, fg=label_fg).pack(pady=5)

entries = {}
entry_order = []

for label_text, var_name in [
    ("MZD Pilgrims Area:", "pilgrims_area"),
    ("Total Time Frame:", "total_time_frame"),
    ("One Way Travel Time:", "one_way_TT"),
    ("Minimum Headway:", "min_headway"),
    ("Loop Entry:", "loop_entry")
]:
    
    frame = tk.Frame(scrollable_frame, bg=label_bg)
    frame.pack(fill='x', padx=5, pady=2)
    tk.Label(frame, text=label_text, font=label_font, bg=label_bg, fg=label_fg).pack(side='left')
    entry = tk.Entry(frame, font=entry_font, bg=entry_bg, fg=entry_fg, insertbackground="black")
    entry.pack(side='right', expand=True, fill='x')
    entries[var_name] = entry
    entry_order.append(entry)


def bind_entry_navigation(entry_list):
    for i, entry in enumerate(entry_list):
        def focus_next(event, idx=i):
            if idx + 1 < len(entry_list):
                entry_list[idx + 1].focus_set()
            return "break"
        entry.bind("<Return>", focus_next)

bind_entry_navigation(entry_order)

entry_pilgrims_area = entries["pilgrims_area"]
entry_total_time_frame = entries["total_time_frame"]
entry_one_way_TT = entries["one_way_TT"]
entry_min_headway = entries["min_headway"]
entry_loop_entry = entries["loop_entry"]

tk.Label(scrollable_frame, text="Generate Outputs", font=label_font, bg=label_bg, fg=label_fg).pack(pady=5)

btn_frame = tk.Frame(scrollable_frame, bg=label_bg)
btn_frame.pack()

tk.Button(btn_frame, text="Generate Operational Plan", command=Operational_plan,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Generate Skim matrix", command=generate_skim,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Generate Iterations", command=generate_iterations,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Generate Add lines Input", command=generate_add_lines_input,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Create a new Matrix and Export its list", command=run_create_matrix_file,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Addlines and generating bus and passenger matrices", command=run_addlines_passengers_and_bus_matrix,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Extract Link Run Time", command=extract_link_run_time,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Generate Operational plans by new Trip Time", command=gui_updated_for_new_operational_plan,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Generate CSVs for Many Buses", command=generate_CSVS_Many_buses,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Generate Passenger and Bus Matrices for many buses", command=generate_passenger_bus_matrices_for_many_buses,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Run Extract Visum Data", command=run_extract_visum_data,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

tk.Button(btn_frame, text="Rename and all in one main folder", command=Rename_Copy_in_Main_FOLDER,
          font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

root.mainloop()
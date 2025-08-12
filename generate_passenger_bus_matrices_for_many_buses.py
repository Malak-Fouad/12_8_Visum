import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
import win32com.client
import os
import sys
import io
from datetime import datetime, timedelta

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def create_visum_matrices(Visum, num_zones, next_matrix_id):
    matrix_names = ["Passenger Matrix", "Bus Matrix"]
    new_matrix_ids = []

    for idx, name in enumerate(matrix_names):
        matrix_id = next_matrix_id + idx
        new_matrix_ids.append(matrix_id) 
        new_matrix = Visum.Net.AddMatrix(matrix_id, 2)
        new_matrix.SetAttValue("Name", name)

        for i in range(1, num_zones + 1):
            for j in range(1, num_zones + 1):
                new_matrix.SetValue(i, j, 0)

        print(f"✅ Created new matrix: {name} with ID {matrix_id}")

    return new_matrix_ids

def update_excel_with_matrix_ids(excel_path, new_matrix_ids):
    df_passenger = pd.read_excel(excel_path, sheet_name="Passenger to visum")
    df_bus = pd.read_excel(excel_path, sheet_name="Bus to visum")

    no_column_passenger = next((col for col in df_passenger.columns if col.startswith("No.")), None)
    no_column_bus = next((col for col in df_bus.columns if col.startswith("No.")), None)

    if no_column_passenger:
        df_passenger.rename(columns={no_column_passenger: f"No. {new_matrix_ids[0]}"}, inplace=True)
    if no_column_bus:
        df_bus.rename(columns={no_column_bus: f"No. {new_matrix_ids[1]}"}, inplace=True)

    with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df_passenger.to_excel(writer, sheet_name="Passenger to visum", index=False)
        df_bus.to_excel(writer, sheet_name="Bus to visum", index=False)

def update_visum_matrices(Visum, excel_path, new_matrix_ids, num_zones):
    df_passenger = pd.read_excel(excel_path, sheet_name="Passenger to visum")
    df_bus = pd.read_excel(excel_path, sheet_name="Bus to visum")

    no_column_passenger = next((col for col in df_passenger.columns if col.startswith("No.")), None)
    no_column_bus = next((col for col in df_bus.columns if col.startswith("No.")), None)

    if no_column_passenger and no_column_bus:
        matrix_values_passenger = df_passenger[no_column_passenger]
        matrix_values_bus = df_bus[no_column_bus]

        for matrix_id, values in zip(new_matrix_ids, [matrix_values_passenger, matrix_values_bus]):
            matrix = Visum.Net.Matrices.ItemByKey(matrix_id)
            index = 0
            for i in range(1, num_zones + 1):
                for j in range(1, num_zones + 1):
                    if index < len(values):
                        matrix.SetValue(i, j, values.iloc[index])
                        index += 1

            print(f"🔄 Updated values for matrix ID {matrix_id}")

def activate_and_run_procedures(Visum):
    try:
        # Activate procedures 2 to 7
        for i in range(2, 10):
            procedure = Visum.Procedures.Operations.GetAll[i]
            procedure.SetAttValue("Active", True)
        
        # Execute all active procedures
        Visum.Procedures.Execute()
        print("✅ Successfully executed procedures 2 to 7")
        return True
    except Exception as e:
        print(f"❌ Error executing procedures: {str(e)}")
        return False

def process_files():
    iterations_folder = entry_iterations.get()  
    visum_matrix_file = entry_matrix.get()
    visum_network = entry_network.get()
    csv_folder = entry_csv.get()  
    operational_folder = entry_operational.get()
    output_folder = entry_output.get()  

    if not all([iterations_folder, visum_matrix_file, visum_network, csv_folder, operational_folder, output_folder]):
        messagebox.showerror("Error", "Please select all required files and folders!")
        return

    try:
        # Get all files from each folder
        operational_files = sorted([f for f in os.listdir(operational_folder) if f.endswith('.xlsx')])
        iteration_files = sorted([f for f in os.listdir(iterations_folder) if f.endswith('.xlsx')])
        csv_files = sorted([f for f in os.listdir(csv_folder) if f.endswith('.csv')])

        # Verify file counts match
        if not (len(operational_files) == len(iteration_files) == len(csv_files)):
            error_msg = (
                f"File count mismatch!\n"
                f"Operational Plans: {len(operational_files)} files\n"
                f"Iteration Files: {len(iteration_files)} files\n"
                f"CSV Files: {len(csv_files)} files\n\n"
                "All folders must contain the same number of files with matching names."
            )
            messagebox.showerror("Error", error_msg)
            return

        # Verify base names match
        for op_file, iter_file, csv_file in zip(operational_files, iteration_files, csv_files):
            op_base = os.path.splitext(op_file)[0]
            iter_base = os.path.splitext(iter_file)[0]
            csv_base = os.path.splitext(csv_file)[0]
            
            if not (op_base == iter_base == csv_base):
                error_msg = (
                    f"Filename mismatch found!\n"
                    f"Operational: {op_file}\n"
                    f"Iteration: {iter_file}\n"
                    f"CSV: {csv_file}\n\n"
                    "All corresponding files must have the same base name."
                )
                messagebox.showerror("Error", error_msg)
                return

        # Read base Visum matrix template
        df_visum = pd.read_excel(visum_matrix_file)
        no_column = next((col for col in df_visum.columns if col.startswith("No.")), None)
        if not no_column:
            raise ValueError("No column starting with 'No.' found in the Visum output file.")

        # Process each matching set of files
        for op_file, iter_file, csv_file in zip(operational_files, iteration_files, csv_files):
            try:
                # Read operational plan
                op_path = os.path.join(operational_folder, op_file)
                df_op = pd.read_excel(op_path, sheet_name="Operational plan")
                
                # Keep relevant columns - UPDATED TO USE "No. of Buses of 1st Hour"
                df_op = df_op[['Arafat_Stop_ID', 'No. of Pilgrims 1st Hour', 'No. of Buses of 1st Hour', 'Bus Capacity']]
                
                # Read iteration file
                iter_path = os.path.join(iterations_folder, iter_file)
                df_opt = pd.read_excel(iter_path)

                # Prepare OD stops
                df_od_stops = df_opt.rename(columns={
                    'Origin': 'Arafat_Stop_ID', 
                    'Destination': 'MOZD_Stop_ID', 
                    'Hags': 'No. of Pilgrims'
                })

                # Prepare passenger VISUM data
                df_passenger_visum = df_visum.copy()
                
                # Create mapping dictionaries - UPDATED TO USE "No. of Buses of 1st Hour"
                pilgrims_map = dict(zip(df_op['Arafat_Stop_ID'], df_op['No. of Pilgrims 1st Hour']))
                buses_map = dict(zip(df_op['Arafat_Stop_ID'], df_op['No. of Buses of 1st Hour']))  # Changed to use correct column
                capacity_map = dict(zip(df_op['Arafat_Stop_ID'], df_op['Bus Capacity']))
                
                # Update passenger matrix with pilgrims count
                df_passenger_visum[no_column] = df_passenger_visum.apply(
                    lambda row: pilgrims_map.get(row['Name1'], 0) if (
                        (row['Name1'], row['Name2']) in 
                        zip(df_od_stops['Arafat_Stop_ID'], df_od_stops['MOZD_Stop_ID'])
                    ) else 0,
                    axis=1
                )

                # Prepare bus VISUM data - NOW USING "No. of Buses of 1st Hour"
                df_bus_visum = df_visum.copy()
                df_bus_visum[no_column] = df_bus_visum.apply(
                    lambda row: buses_map.get(row['Name1'], 0) if (
                        (row['Name1'], row['Name2']) in 
                        zip(df_od_stops['Arafat_Stop_ID'], df_od_stops['MOZD_Stop_ID'])
                    ) else 0,
                    axis=1
                )

                # Prepare bus information
                df_buses = df_opt.rename(columns={
                    'Origin': 'Arafat_Stop_ID', 
                    'Destination': 'MOZD_Stop_ID'
                })
                
                # Add bus capacity to df_buses
                df_buses = df_buses.merge(
                    df_op[['Arafat_Stop_ID', 'Bus Capacity']],
                    on='Arafat_Stop_ID',
                    how='left'
                )
                df_buses['No. of Buses'] = df_buses.merge(
                    df_op[['Arafat_Stop_ID', 'No. of Buses of 1st Hour']],
                    on='Arafat_Stop_ID',
                    how='left'
                )['No. of Buses of 1st Hour']
                df_buses = df_buses.drop(columns=['Hags'])

                # Add bidirectional trips
                df_swapped = df_buses.copy()
                df_swapped[['Arafat_Stop_ID', 'MOZD_Stop_ID']] = df_swapped[['MOZD_Stop_ID', 'Arafat_Stop_ID']]
                df_buses = pd.concat([df_buses, df_swapped], ignore_index=True)

                # Create output folder
                base_name = os.path.splitext(iter_file)[0]
                network_folder = os.path.join(output_folder, base_name)
                os.makedirs(network_folder, exist_ok=True)
                
                # Save processed Excel
                output_file = os.path.join(network_folder, f"output_{base_name}.xlsx")
                with pd.ExcelWriter(output_file, engine='xlsxwriter') as writer:
                    df_od_stops.to_excel(writer, sheet_name='O-D Stops Passenger', index=False)
                    df_passenger_visum.to_excel(writer, sheet_name='Passenger to visum', index=False)
                    df_buses.to_excel(writer, sheet_name='O-D Stops Buses', index=False)
                    df_bus_visum.to_excel(writer, sheet_name='Bus to visum', index=False)
                
                # Process corresponding CSV
                csv_path = os.path.join(csv_folder, csv_file)
                if os.path.exists(csv_path):
                    csv_df = pd.read_csv(csv_path)
                    Visum = win32com.client.Dispatch("Visum.Visum")
                    Visum.LoadVersion(visum_network)
                    
                    # Clean existing network elements
                    Visum.Net.Lines.RemoveAll()
                    Visum.Net.LineRoutes.RemoveAll()
                    Visum.Net.TimeProfiles.RemoveAll()
                    Visum.Net.VehicleJourneys.RemoveAll()

                    num_zones = Visum.Net.Zones.Count

                    # Get next available matrix ID
                    existing_matrices = [mat.AttValue("No") for mat in Visum.Net.Matrices.GetAll]
                    next_matrix_id = max(existing_matrices) + 1 if existing_matrices else 1

                    # Create and update matrices
                    new_matrix_ids = create_visum_matrices(Visum, num_zones, next_matrix_id)
                    update_excel_with_matrix_ids(output_file, new_matrix_ids)
                    update_visum_matrices(Visum, output_file, new_matrix_ids, num_zones)

                    # Process each row in CSV
                    Jrn_Num = 0
                    for index, row in csv_df.iterrows():
                        try:
                            # Network processing logic
                            BLine = Visum.Net.AddLine(row.iloc[0], "B")
                            BStops = Visum.CreateNetElements()
                            BStops.Add(Visum.Net.StopPoints.ItemByKey(row.iloc[2]))
                            iterationCount = int(row.iloc[9])
                            
                            for j in range(1, iterationCount + 1):
                                BStops.Add(Visum.Net.StopPoints.ItemByKey(row.iloc[7]))
                                BStops.Add(Visum.Net.StopPoints.ItemByKey(row.iloc[8]))
                            
                            BStops.Add(Visum.Net.StopPoints.ItemByKey(row.iloc[3]))
                            
                            ParaR1 = Visum.IO.CreateNetReadRouteSearchTSys()
                            ParaR1.SetAttValue("HowToHandleIncompleteRoute", 2)
                            ParaR1.SetAttValue("ShortestPathCriterion", 3)
                            ParaR1.SetAttValue("IncludeBlockedTurns", False)
                            ParaR1.SetAttValue("IncludeBlockedLinks", False)
                            ParaR1.SetAttValue("MaxDeviationFactor", 1000)
                            
                            BLineRoute = Visum.Net.AddLineRoute(row.iloc[1], BLine, ">", BStops, ParaR1)
                            TProfile = Visum.Net.AddTimeProfile("1", BLineRoute)
                            
                            for n in range(int(row.iloc[6])):
                                Jrn_Num += 1
                                VJourney = Visum.Net.AddVehicleJourney(Jrn_Num, TProfile)
                                time_str = row.iloc[5].strip()
                                
                                if ':' in time_str:
                                    parts = time_str.split(":")
                                    if len(parts) >= 2:
                                        hours, minutes = map(int, parts[:2])
                                        tim = (datetime.strptime(f"{hours}:{minutes}", "%H:%M") + 
                                              timedelta(minutes=n * int(row.iloc[4])))
                                        VJourney.SetAttValue("Dep", tim.strftime("%H:%M"))
                        
                        except Exception as e:
                            print(f"Error processing row {index}: {e}")
                            continue

                         # Run procedures 2 to 7 before saving
                    if not activate_and_run_procedures(Visum):
                        print("⚠️ Warning: Failed to run some procedures. Model will be saved anyway.")
                    
                    # Save Visum network
                    output_network_path = os.path.join(network_folder, f"Network_1st_Bus{base_name}.ver")
                    Visum.SaveVersion(output_network_path)
                    print(f"✅ Processed {base_name}:")
                    print(f"  - Passenger & Bus Matrices_{base_name}.xlsx")
                    print(f"  - Network_1st_Bus{base_name}.ver")

            except Exception as e:
                messagebox.showerror("Error", f"Failed to process {op_file}:\n{str(e)}")
                continue

        messagebox.showinfo("Success", f"Successfully processed {len(operational_files)} networks!\nEach has its own folder containing:\n- output_[name].xlsx\n- network_[name].ver")

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred:\n{str(e)}")

# GUI Setup
root = tk.Tk()
root.title("Visum Network Processor")
root.geometry("700x500")

# Create and grid all widgets
labels = [
    "Iterations Files Folder:", 
    "Visum OD Matrix (Excel):",
    "Visum Network File:", 
    "CSV Files Folder:",
    "Operational Plans Folder:",
    "Output Networks Folder:"
]

entries = []
for i, label_text in enumerate(labels):
    tk.Label(root, text=label_text).grid(row=i, column=0, padx=10, pady=5, sticky='e')
    entry = tk.Entry(root, width=50)
    entry.grid(row=i, column=1, padx=10, pady=5)
    entries.append(entry)
    tk.Button(root, text="Browse", 
              command=lambda e=entry, is_file=(i in [1,2]): 
                  e.delete(0, tk.END) or 
                  e.insert(0, filedialog.askopenfilename() if is_file else filedialog.askdirectory())
              ).grid(row=i, column=2, padx=10, pady=5)

# Assign entries to variables
entry_iterations, entry_matrix, entry_network, entry_csv, entry_operational, entry_output = entries

# Process button
tk.Button(root, text="Process Files", command=process_files, 
          bg="green", fg="white", font=('Arial', 10, 'bold')).grid(
          row=len(labels), column=0, columnspan=3, pady=20, sticky='ew', padx=20)

root.mainloop()
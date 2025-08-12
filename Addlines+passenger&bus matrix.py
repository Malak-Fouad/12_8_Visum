import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
import win32com.client
import os
import sys
import io
import numpy as np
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


def process_files():
    folder_path = entry_folder.get()  
    file2 = entry_file2.get()
    visum_path = entry_file3.get()
    csv_folder_path = entry_csv_folder.get()  
    bus_capacity_file = entry_bus_capacity.get()
    output_folder = entry_output_folder.get()  

    if not folder_path or not file2 or not visum_path or not csv_folder_path or not bus_capacity_file or not output_folder:
        messagebox.showerror("Error", "Please select all required files and folders!")
        return

    try:
        # Read bus capacity data from Operational plan sheet
        df_bus_capacity = pd.read_excel(bus_capacity_file, sheet_name="Operational plan")
        # Keep only the relevant columns
        df_bus_capacity = df_bus_capacity[['Arafat_Stop_ID', 'Bus Capacity']]
        
        df_visum = pd.read_excel(file2)
        no_column = next((col for col in df_visum.columns if col.startswith("No.")), None)
        if not no_column:
            raise ValueError("No column starting with 'No.' found in the Visum output file.")

        for filename in os.listdir(folder_path):
            if filename.endswith(".xlsx"):
                file1 = os.path.join(folder_path, filename)
                df_opt = pd.read_excel(file1)

                # Prepare OD stops (for matching the specific rows)
                df_od_stops = df_opt.rename(columns={
                    'Origin': 'Arafat_Stop_ID', 
                    'Destination': 'MOZD_Stop_ID', 
                    'Hags': 'No. of Pilgrims'
                })

                # Prepare passenger VISUM data
                df_passenger_visum = df_visum.copy()
                
                # Create a mapping dictionary from Arafat_Stop_ID to Bus Capacity
                capacity_map = dict(zip(df_bus_capacity['Arafat_Stop_ID'], df_bus_capacity['Bus Capacity']))
                
                # Update passenger matrix - only specific rows get bus capacity values
                df_passenger_visum[no_column] = df_passenger_visum.apply(
                    lambda row: capacity_map.get(row['Name1'], 0) if (
                        (row['Name1'], row['Name2']) in 
                        zip(df_od_stops['Arafat_Stop_ID'], df_od_stops['MOZD_Stop_ID'])
                    ) else 0,
                    axis=1
                )

                # Prepare bus VISUM data - same logic but set to 1 instead of bus capacity
                df_bus_visum = df_visum.copy()
                df_bus_visum[no_column] = df_bus_visum.apply(
                    lambda row: 1 if (
                        (row['Name1'], row['Name2']) in 
                        zip(df_od_stops['Arafat_Stop_ID'], df_od_stops['MOZD_Stop_ID'])
                    ) else 0,
                    axis=1
                )

                # Prepare bus information for O-D Stops Buses sheet
                df_buses = df_opt.rename(columns={'Origin': 'Arafat_Stop_ID', 'Destination': 'MOZD_Stop_ID'})
                
                # Add bus capacity to df_buses
                df_buses = df_buses.merge(
                    df_bus_capacity,
                    on='Arafat_Stop_ID',
                    how='left'
                )
                df_buses['No. of Buses'] = 1
                df_buses = df_buses.drop(columns=['Hags', 'Bus Capacity'])

                # Add bidirectional trips
                df_swapped = df_buses.copy()
                df_swapped[['Arafat_Stop_ID', 'MOZD_Stop_ID']] = df_swapped[['MOZD_Stop_ID', 'Arafat_Stop_ID']]
                df_buses = pd.concat([df_buses, df_swapped], ignore_index=True)

                # Create network folder
                base_name = os.path.splitext(filename)[0]
                network_folder = os.path.join(output_folder, base_name)
                os.makedirs(network_folder, exist_ok=True)
                
                # Save processed Excel
                output_file = os.path.join(network_folder, f"output_{filename}")
                with pd.ExcelWriter(output_file, engine='xlsxwriter') as writer:
                    df_od_stops.to_excel(writer, sheet_name='O-D Stops Passenger', index=False)
                    df_passenger_visum.to_excel(writer, sheet_name='Passenger to visum', index=False)
                    df_buses.to_excel(writer, sheet_name='O-D Stops Buses', index=False)
                    df_bus_visum.to_excel(writer, sheet_name='Bus to visum', index=False)
                    

                # Process corresponding CSV
                csv_filename = filename.replace(".xlsx", ".csv")
                csv_file_path = os.path.join(csv_folder_path, csv_filename)
                if os.path.exists(csv_file_path):
                    csv_df = pd.read_csv(csv_file_path)
                    Visum = win32com.client.Dispatch("Visum.Visum")
                    Visum.LoadVersion(visum_path)
                    # Remove Lines 
                    Visum.Net.Lines.RemoveAll()
                    Visum.Net.LineRoutes.RemoveAll()
                    Visum.Net.TimeProfiles.RemoveAll()
                    Visum.Net.VehicleJourneys.RemoveAll()

                    num_zones = Visum.Net.Zones.Count

                    existing_matrices = [mat.AttValue("No") for mat in Visum.Net.Matrices.GetAll]
                    next_matrix_id = max(existing_matrices) + 1 if existing_matrices else 1

                    new_matrix_ids = create_visum_matrices(Visum, num_zones, next_matrix_id)
                    update_excel_with_matrix_ids(output_file, new_matrix_ids)
                    update_visum_matrices(Visum, output_file, new_matrix_ids, num_zones)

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
                                        tim = (datetime.strptime(f"{hours}:{minutes}", "%H:%M") + timedelta(minutes=n * int(row.iloc[4])))
                                        VJourney.SetAttValue("Dep", tim.strftime("%H:%M"))
                        
                        except Exception as e:
                            print(f"Error processing row {index}: {e}")
                            continue
                    # Save Visum network
                    output_network_path = os.path.join(network_folder, f"network_{base_name}.ver")
                    Visum.SaveVersion(output_network_path)
                    print(f"✅ Saved files in {network_folder}:")
                    print(f"- {os.path.basename(output_file)}")
                    print(f"- {os.path.basename(output_network_path)}")

        messagebox.showinfo("Success", "All files processed successfully!\nEach network has its own folder containing:\n- output_[name].xlsx\n- network_[name].ver")

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred:\n{str(e)}")

# GUI Setup
root = tk.Tk()
root.title("Visum Network Processor")

tk.Label(root, text="Iterations Files Folder:").grid(row=0, column=0, padx=10, pady=5)
entry_folder = tk.Entry(root, width=50)
entry_folder.grid(row=0, column=1, padx=10, pady=5)
tk.Button(root, text="Browse", command=lambda: entry_folder.insert(0, filedialog.askdirectory())).grid(row=0, column=2, padx=10, pady=5)

tk.Label(root, text="Select OD matrix (Excel):").grid(row=1, column=0, padx=10, pady=5)
entry_file2 = tk.Entry(root, width=50)
entry_file2.grid(row=1, column=1, padx=10, pady=5)
tk.Button(root, text="Browse", command=lambda: entry_file2.insert(0, filedialog.askopenfilename())).grid(row=1, column=2, padx=10, pady=5)

tk.Label(root, text="Visum Network:").grid(row=2, column=0, padx=10, pady=5)
entry_file3 = tk.Entry(root, width=50)
entry_file3.grid(row=2, column=1, padx=10, pady=5)
tk.Button(root, text="Browse", command=lambda: entry_file3.insert(0, filedialog.askopenfilename())).grid(row=2, column=2, padx=10, pady=5)

tk.Label(root, text="CSV Files Folder:").grid(row=3, column=0, padx=10, pady=5)
entry_csv_folder = tk.Entry(root, width=50)
entry_csv_folder.grid(row=3, column=1, padx=10, pady=5)
tk.Button(root, text="Browse", command=lambda: entry_csv_folder.insert(0, filedialog.askdirectory())).grid(row=3, column=2, padx=10, pady=5)

tk.Label(root, text="Operational plan Excel File:").grid(row=4, column=0, padx=10, pady=5)
entry_bus_capacity = tk.Entry(root, width=50)
entry_bus_capacity.grid(row=4, column=1, padx=10, pady=5)
tk.Button(root, text="Browse", command=lambda: entry_bus_capacity.insert(0, filedialog.askopenfilename())).grid(row=4, column=2, padx=10, pady=5)

tk.Label(root, text="Output Networks folder of One Bus").grid(row=5, column=0, padx=10, pady=5)
entry_output_folder = tk.Entry(root, width=50)
entry_output_folder.grid(row=5, column=1, padx=10, pady=5)
tk.Button(root, text="Browse", command=lambda: entry_output_folder.insert(0, filedialog.askdirectory())).grid(row=5, column=2, padx=10, pady=5)

tk.Button(root, text="Process Files", command=process_files, bg="green", fg="white").grid(row=6, column=1, pady=10)
root.mainloop()

'''
remove enter of folder bus capacity and make the following
 I WANT TO ADD ENTRY BUS CAPACITY excel file  as inside it sheet called Operational plan  that contains 2 column called Arafat_Stop_ID, Bus Capacity
 as   Arafat_Stop_ID  
11001
11002
11003
Bus Capacity
100
60
50

 AS I WANT TO take this bus capacity and put it column NO in passenger to visum excel sheet in this code when optimization file in folder of optimizations  that has column origin destination hags 
 as when orign =  Arafat_Stop_ID
Origin	Destination	Hags
11001	31003	2482
11002	31004	2482
11003	31005	2482

as output of passenger to visum sheet will be as

841	From	Name1	To	Name2	No. 20.0
1	188	11001	188	11001	0
2	188	11001	189	11004	0
3	188	11001	6158	31005	0
4	188	11001	6197	31003	100 /100
5	783	11003	6156	31001	0
6	783	11003	6157	31005	50/50
7	783	11003	6158	31004	0
6	783	11002	6157	31007	0
7	783	11002	6158	31004	60/60

 will be 100 bus capacity is 100 when Name1 == Arafat_Stop_ID  and Name2 equal MOZD_Stop_ID  IN THIS EXCEL SHEET => df_od_stops = df_opt.rename(columns={'Origin': 'Arafat_Stop_ID', 'Destination': 'MOZD_Stop_ID', 'Hags': 'No. of Pilgrims'})
                                      and Arafat_Stop_ID column beside bus capacity column  as when it 11001 and 11001 match 31003 Destination aand Name2 inpassenger to visum so make bus capacity 100

'''

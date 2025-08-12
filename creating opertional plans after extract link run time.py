#GUI 
import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image, ImageTk  # Requires the Pillow library
import math
import os
import re

file_destination = None
file_origin = None
trip_time_folder = None
trip_time_files = []

def load_trip_time_folder():
    global trip_time_folder, trip_time_files
    trip_time_folder = filedialog.askdirectory(title="Select Folder with Trip Time Excel Files")
    if trip_time_folder:
        trip_time_files = [f for f in os.listdir(trip_time_folder) if f.endswith('.xlsx')]
        label_trip_time.config(text=f"Loaded {len(trip_time_files)} files from folder")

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
    
def process_data():
    global file_origin, file_destination, trip_time_files
    
    if not all([file_origin, file_destination, trip_time_files]):
        messagebox.showerror("Error", "Please load all required files/folders first")
        return
    try:
        pilgrims_area = float(entry_pilgrims_area.get())
        total_time_frame = int(entry_total_time_frame.get())
        one_way_TT = int(entry_one_way_TT.get())
        min_headway = int(entry_min_headway.get())
        loop_entry = int(entry_loop_entry.get())

        output_folder = filedialog.askdirectory(title="Select Output Folder for Operational Plans")
        if not output_folder:
            messagebox.showwarning("Cancelled", "No output folder selected")
            return
        
        df1 = pd.read_excel(file_destination)
        df2 = pd.read_excel(file_origin)

        success_count = 0
        
        ####
        for trip_time_file in trip_time_files:
            try:
                file_path = os.path.join(trip_time_folder, trip_time_file)
                trip_time_df = pd.read_excel(file_path)
                
                if 'Trip Time' not in trip_time_df.columns:
                    messagebox.showwarning("Skipping File", f"'{trip_time_file}' missing 'Trip Time' column")
                    continue


                # Process Destination Data
                df1['area'] = np.ceil(df1['area'])
                df1['capacity'] = np.floor(df1['area'] / pilgrims_area).astype(int)
                total_capacity = int(sum(row['capacity'] for index, row in df1.iterrows()))
                total_mzd_stops = int(sum(row['No. of MZD stops'] for index, row in df1.iterrows()))

                # Format summary data
                summary_mzd_df = pd.DataFrame({
                    'MZD capacity': [total_capacity],
                    'Total No. of MZD Stops': [total_mzd_stops],
                })
                # Define starting points based on loop_entry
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

                # Prepare MZD stop data
                landing_area_list, mzd_zone_id_list, mzd_stop_id_list = [], [], []
                #current_mzd_zone_id, current_mzd_stop_id = 20001, 30001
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

                # Process Origin Data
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
                    bus_capacity = int(row['Bus Capacity'])  #  Get bus capacity from row
                    rounds = np.ceil(hags / bus_capacity) if bus_capacity > 0 else 0

                    for _ in range(num_stations):
                        arafat_stop_id_list.append(arafat_stop_id)
                        arafat_zone_code_list.append(arafat_zone_code)
                        arafat_zone_name_list.append(camp_id)
                        stop_area_list.append(int(stop_area))
                        hags_list.append(int(hags))
                        rounds_list.append(rounds)
                        time_frame_list.append(time_frame)
                        headway = round(time_frame / (rounds - 1), 2) if rounds > 1 else 0  # Rounds to 2 decimal places
                        headway_list.append(headway)
                        num_stations_list.append(num_stations)
                        bus_capacity_list.append(bus_capacity)  
                                        #new
                        bus_type = 'Normal Capacity' if bus_capacity == 47 else 'High Capacity'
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

                # Summary and Coding DataFrames
                total_hags = int (sum(row['number_of_pilgrims '] for index, row in df2.iterrows()) ) # Sum of the number of pilgrims in the input file
                total_arafat_stops = int (sum(row['number_of_stations   '] for index, row in df2.iterrows()) ) # Sum of the number of stations in Origin Data L1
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

                output_columns_df = pd.DataFrame({
                    'Landing area': df1['Landing area'],
                    'No. of MZD stops': df1['No. of MZD stops'],
                    'area': df1['area'],
                    'capacity': df1['capacity']
                    })

                combined_summary_df = pd.concat([summary_df, summary_mzd_df], axis=1)

                reshaped_combined_summary_df = combined_summary_df.stack().reset_index()
                reshaped_combined_summary_df.columns = ['Index', 'Indicators', 'Value']

                reshaped_combined_summary_df['Index'] = range(1, len(reshaped_combined_summary_df) + 1)



                total_arafat_stops_numeric = total_arafat_stops
                total_mzd_stops_numeric = total_mzd_stops

                shortage_in_mzd_stops = total_mzd_stops_numeric - total_arafat_stops_numeric

                shortage_row = pd.DataFrame({
                    'Index': [len(reshaped_combined_summary_df) + 1],
                    'Indicators': ['Shortage in MZD stops'],
                    'Value': [shortage_in_mzd_stops]
                })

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

                constant_time_frame = output_df['Time_Frame'].iloc[0]

                output_df['Trip Time'] = trip_time_df['Trip Time']
                output_df['No. of buses/stop'] = np.ceil(output_df['Trip Time'] / output_df['Headway2'])
                # output_df['No. of Rounds/Bus'] = np.floor(output_df['Rounds2'] / output_df['No. of buses/stop'])
     
                output_df['No. of Rounds/Bus'] = np.minimum(
                    np.ceil(output_df['Rounds2'] / output_df['No. of buses/stop']),
                    np.ceil(output_df['Time_Frame'] / output_df['Trip Time'])
                ).astype(int)


                opererion_row = pd.DataFrame({
                    'Index': [len(reshaped_combined_summary_df) + 2],
                    'Indicators': ['Operation Hours'],
                    'Value': [np.ceil(constant_time_frame / 60)]
                })

                operation_hours = int(np.ceil(constant_time_frame / 60))
            # Function to get the ordinal representation of a number
                def ordinal(n):
                    return "%d%s" % (n, "tsnrhtdd"[(n // 10 % 10 != 1) * (n % 10 < 4) * n % 10::4])

                # Create columns for buses and pilgrims for each hour
                for hour in range(1, operation_hours + 1):
                    column_name_buses = f'No. of Buses of {ordinal(hour)} Hour'
                    column_name_pilgrims = f'No. of Pilgrims {ordinal(hour)} Hour'
                    output_df[column_name_buses] = 0
                    output_df[column_name_pilgrims] = 0


                # hzhro 
                # Calculate the number of buses for each hour
                for index, row in output_df.iterrows():
                    frame2 = row['Time_Frame']
                    headway2 = row['Headway2']
                    intervals = np.arange(0, frame2 + headway2, headway2)

                    total_buses = 0
                    for hour in range(1, operation_hours + 1):
                        start_minute = (hour - 1) * 60
                        end_minute = hour * 60 #changed
                        count_in_hour = ((intervals >= start_minute) & (intervals < end_minute)).sum()
                        column_name_buses = f'No. of Buses of {ordinal(hour)} Hour'
                        output_df.at[index, column_name_buses] = count_in_hour
                        total_buses += count_in_hour

                    # Adjust to ensure total matches Rounds2
                    if total_buses != row['Rounds2']:
                        last_hour_column = f'No. of Buses of {ordinal(operation_hours)} Hour'
                        adjustment = row['Rounds2'] - total_buses
                        output_df.at[index, last_hour_column] += adjustment

                                # Handle negative values in "No. of Buses" columns
                    for hour in range(operation_hours, 1, -1):  # Start from the last hour and work backwards
                        column_name_buses = f'No. of Buses of {ordinal(hour)} Hour'
                        previous_column_name = f'No. of Buses of {ordinal(hour - 1)} Hour'

                        if output_df.at[index, column_name_buses] < 0:
                            deficit = output_df.at[index, column_name_buses]
                            output_df.at[index, previous_column_name] += deficit
                            output_df.at[index, column_name_buses] = 0

                # Calculate the number of pilgrims for each hour
                for index, row in output_df.iterrows():
                    total_pilgrims_up_to_previous_hour = 0  # Track total pilgrims up to the previous hour
                    
                    for hour in range(1, operation_hours + 1):
                        column_name_buses = f'No. of Buses of {ordinal(hour)} Hour'
                        column_name_pilgrims = f'No. of Pilgrims {ordinal(hour)} Hour'

                        no_of_buses = row[column_name_buses]
                        #current_capacity = bus_capacity * no_of_buses
                        current_capacity = row['Bus Capacity'] * no_of_buses


                        # For the first hour, no calculation needed, just multiply bus capacity by the number of buses
                        if hour == 1:
                            output_df.at[index, column_name_pilgrims] = current_capacity
                            total_pilgrims_up_to_previous_hour += current_capacity
                        else:
                            # Calculate remaining pilgrims to be served in this hour
                            remaining_pilgrims = row['Hags2'] - total_pilgrims_up_to_previous_hour
                            
                            if remaining_pilgrims > current_capacity:
                                output_df.at[index, column_name_pilgrims] = current_capacity
                                total_pilgrims_up_to_previous_hour += current_capacity
                            else:
                                output_df.at[index, column_name_pilgrims] = remaining_pilgrims
                                total_pilgrims_up_to_previous_hour += remaining_pilgrims
                
                necessary_columns = [
                    'Arafat_Stop_ID', 'Arafat_Zone_Code', 'Arafat_Zone_Name','No. of Stations/camp',
                    'Stop_Area','Hags', 'Rounds', 'Time_Frame', 'Bus Capacity', 'Type of bus', 'Headway', 'Headway2', 'Stages',
                    'Mzd stops', 'Rounds2', 'Frame2', 'Hags2', 'Area_Per_Hag',
                    'Trip Time', 'No. of buses/stop', 'No. of Rounds/Bus'
                ]


                
                '''
                necessary_columns = [
                    'Arafat_Stop_ID', 'Arafat_Zone_Code', 'Arafat_Zone_Name','No. of Stations/camp',
                    'Stop_Area','Hags', 'Rounds', 'Time_Frame', 'Headway', 'Headway2', 'Stages',
                    'Mzd stops', 'Rounds2', 'Frame2', 'Hags2', 'Area_Per_Hag',
                    'Trip Time'
                ]
            '''

                bus_columns = [f'No. of Buses of {ordinal(hour)} Hour' for hour in range(1, operation_hours + 1)]
                pilgrim_columns = [f'No. of Pilgrims {ordinal(hour)} Hour' for hour in range(1, operation_hours + 1)]

                final_columns = necessary_columns + bus_columns + pilgrim_columns
                #final_columns = necessary_columns
                output_df = output_df[final_columns]
                # Calculate sums for 'No. of Pilgrims' and 'No. of Buses' for each hour
                pilgrims_distribution = {
                    'Hour': [],
                    'Total No. of Pilgrims': [],
                    'Total No. of Buses': [],
                    'Ratio': [],
                    'Percentage': []
                }

                        # total_pilgrims_per_hour = []
                total_hags22 = output_df['Hags2'].sum()


                for hour in range(1, operation_hours + 1):
                    column_name_buses = f'No. of Buses of {ordinal(hour)} Hour'
                    column_name_pilgrims = f'No. of Pilgrims {ordinal(hour)} Hour'
                    total_buses = output_df[column_name_buses].sum()
                    total_pilgrims = output_df[column_name_pilgrims].sum()
     
                    ratio = round(total_pilgrims / total_hags22, 2) if total_hags22 != 0 else 0

                    percentage = round(ratio * 100, 2)
        
                                    # Append to dictionary
                    # pilgrims_distribution['Hour'].append(hour)
                    pilgrims_distribution['Hour'].append(ordinal(hour))  # Ordinal formatting
                    pilgrims_distribution['Total No. of Pilgrims'].append(total_pilgrims)
                    pilgrims_distribution['Total No. of Buses'].append(total_buses)
                    pilgrims_distribution['Ratio'].append(ratio)
                    pilgrims_distribution['Percentage'].append(percentage)  # Format percentage to 2 decimal places


                pilgrims_distribution_df = pd.DataFrame(pilgrims_distribution)

                minimum_pilgrims = pilgrims_distribution_df['Total No. of Pilgrims'].min()
                pilgrims_distribution_df['Division by Minimum'] = (pilgrims_distribution_df['Total No. of Pilgrims'] / minimum_pilgrims).round(2)
                served_pilgrims = int(total_hags22) 
                fleet_size = output_df['No. of buses/stop'].sum()

                min_headway2 = output_df['Headway2'].min()
                max_headway2 = output_df['Headway2'].max()
                average_headway2 = round(output_df['Headway2'].mean(), 2)


                min_area_per_hag = output_df['Area_Per_Hag'].min()
                max_area_per_hag = output_df['Area_Per_Hag'].max()
                #average_area_per_hag = "{:.2f}".format(output_df['Area_Per_Hag'].mean())
                average_area_per_hag = round(output_df['Area_Per_Hag'].mean(), 2)

                min_frame2 = output_df['Frame2'].min()
                max_frame2 = output_df['Frame2'].max()
                #average_frame2 = "{:.2f}".format(output_df['Frame2'].mean())
                average_frame2 = round(output_df['Frame2'].mean(), 2)


                arafat_stops_countt = output_df['Arafat_Stop_ID'].nunique()
                mzd_stops_countt = output_df['Mzd stops'].sum()

                min_rounds2 = output_df['Rounds2'].min()
                max_rounds2 = output_df['Rounds2'].max()
                average_rounds2 = round(output_df['Rounds2'].mean(), 2)

                #average_rounds2 = "{:.2f}".format(output_df['Rounds2'].mean())



                min_rounds_per_bus = output_df['No. of Rounds/Bus'].min()
                max_rounds_per_bus = output_df['No. of Rounds/Bus'].max()
                #average_rounds_per_bus = "{:.2f}".format(output_df['No. of Rounds/Bus'].mean())
                average_rounds_per_bus = round(output_df['No. of Rounds/Bus'].mean(), 2)


                min_hag2 = output_df['Hags2'].min()
                max_hag2 = output_df['Hags2'].max()
                avg_hag2 = round(output_df['Hags2'].mean(), 2)


                min_buses = output_df['No. of buses/stop'].min()
                max_buses = output_df['No. of buses/stop'].max()
                avg_buses = round(output_df['No. of buses/stop'].mean(), 2)

                #avg_buses = "{:.2f}".format(output_df['No. of buses/stop'].mean())
                



                total_hags= int (sum(row['number_of_pilgrims '] for index, row in df2.iterrows()) )
                percentage_served_pilgrims = (served_pilgrims / total_hags)*100 if total_hags > 0 else 0

                percentage_non_served_pilgrims = 100 - percentage_served_pilgrims


                percentage_used_arafat_stops = (arafat_stops_countt / total_arafat_stops )* 100 if total_arafat_stops > 0 else 0
                percentage_used_mzd_stops = (mzd_stops_countt / total_mzd_stops) * 100 if total_mzd_stops > 0 else 0

                normal_capacity_bus = 47
                high_capacity_bus = 65


                indicators_df = pd.DataFrame({
                    'Index': list(range(1, 33)),
                    'Indicator': [
                        'Served Pilgrims',
                        'Percentage of Served Pilgrims', 'Percentage of Non-Served Pilgrims',
                        'Average Area per Hag', 'Minimum Area per Hag', 'Maximum Area per Hag','Total Time Frame',
                        'Average Headway2', 'Minimum Headway2', 'Maximum Headway2',
                        'Average Frame2', 'Minimum Frame2', 'Maximum Frame2',
                        'Arafat Stops from Operational Plan', 'MZD Stops from Operational Plan',
                        'Average Rounds2', 'Minimum Rounds2', 'Maximum Rounds2',
                        'Fleet Size',
                        'Average No. of Rounds/Bus', 'Minimum No. of Rounds/Bus', 'Maximum No. of Rounds/Bus',
                        'Percentage of Used Arafat Stops', 'Percentage of Used MZD Stops', 'Average Hag2', 'Minimum Hag2', 'Maximum Hag2',  
                        'Average No. of Buses/Stop', 'Minimum No. of Buses/Stop', 'Maximum No. of Buses/Stop','Normal Capacity Bus', 'High Capacity Bus'
                    ],
                    'Value': [
                        served_pilgrims,
                        percentage_served_pilgrims, percentage_non_served_pilgrims,
                        average_area_per_hag, min_area_per_hag, max_area_per_hag,total_time_frame,
                        average_headway2, min_headway2, max_headway2,
                        average_frame2, min_frame2, max_frame2,
                        arafat_stops_countt, mzd_stops_countt,
                        average_rounds2, min_rounds2, max_rounds2,
                        fleet_size,
                        average_rounds_per_bus, min_rounds_per_bus, max_rounds_per_bus,
                        percentage_used_arafat_stops, percentage_used_mzd_stops,
                        avg_hag2, min_hag2, max_hag2,
                        avg_buses, min_buses, max_buses,normal_capacity_bus, high_capacity_bus
                    ]
                })
                # Create lists to hold data
                unique_stations = df2['number_of_stations   '].unique()
                analysis_data = []

                # Calculate the required metrics for each unique station
                for station in unique_stations:
                    filtered_df = df2[df2['number_of_stations   '] == station]

                    count_of_camps = filtered_df['camp_name'].nunique()  # Count unique camp names
                    sum_of_pilgrims = filtered_df['number_of_pilgrims '].sum()  # Sum number of pilgrims
                    min_of_pilgrims = filtered_df['number_of_pilgrims '].min()  # Min number of pilgrims
                    max_of_pilgrims = filtered_df['number_of_pilgrims '].max()  # Max number of pilgrims
                    avg_of_pilgrims = filtered_df['number_of_pilgrims '].mean()  # Average number of pilgrims
                    avg_of_pilgrims_formatted = round(filtered_df['number_of_pilgrims '].mean(), 2)  # Average number of pilgrims rounded to 2 decimal places
                    #avg_of_pilgrims_as_integer = int(avg_of_pilgrims)  # Convert the rounded average to an integer

                    analysis_data.append([station, count_of_camps, sum_of_pilgrims, min_of_pilgrims, max_of_pilgrims, avg_of_pilgrims_formatted])

                # Create a new DataFrame for analysis
                analysis_df = pd.DataFrame(analysis_data, columns=['Unique station', 'Count of camps', 'Sum of pilgrims',
                                                                'Min of pilgrims', 'Max of pilgrims', 'Average of pilgrims'])

        #CHANGED
                total_sum_of_pilgrims = analysis_df['Sum of pilgrims'].sum()




                analysis_df['Percentage of Sum Pilgrims'] = round((analysis_df['Sum of pilgrims'] / total_sum_of_pilgrims) * 100, 2)




                #Calculate grand totals
                grand_total_count_of_camps = analysis_df['Count of camps'].sum()
                grand_total_sum_of_pilgrims = analysis_df['Sum of pilgrims'].sum()
                grand_total_percentage_of_sum_pilgrims = (grand_total_sum_of_pilgrims / total_sum_of_pilgrims) * 100
                # Calculate Min, Max, and Average for Grand Total Row
                grand_total_min_of_pilgrims = analysis_df['Min of pilgrims'].min()  # Min of all Min values
                grand_total_max_of_pilgrims = analysis_df['Max of pilgrims'].max()  # Max of all Max values
                grand_total_avg_of_pilgrims = round(analysis_df['Average of pilgrims'].mean(), 2)

                # Create a new row for the Grand Total
                grand_total_row = pd.DataFrame({
                    'Unique station': ['Grand Total'],
                    'Count of camps': [grand_total_count_of_camps],
                    'Min of pilgrims': [grand_total_min_of_pilgrims],
                    'Max of pilgrims': [grand_total_max_of_pilgrims],
                    'Average of pilgrims': [grand_total_avg_of_pilgrims],  # Format to 2 decimal places
                    'Sum of pilgrims': [grand_total_sum_of_pilgrims],
                    'Percentage of Sum Pilgrims': [grand_total_percentage_of_sum_pilgrims]
                })

                # Append the grand total row to the analysis DataFrame
                analysis_df = pd.concat([analysis_df, grand_total_row], ignore_index=True)

                ###################################################################
                #Summary of operational sheet
                # Step 1: Get unique values of Headway2
                unique_headway2 = output_df['Headway2'].unique()

                # Step 2: Create a DataFrame for unique Headway2 values
                summary_operational_df = pd.DataFrame({'Unique of Headway2': unique_headway2})

                # Step 3: Sort the Unique of Headway2 column in ascending order
                summary_operational_df = summary_operational_df.sort_values(by='Unique of Headway2').reset_index(drop=True)
                # Step 4: Create a mapping of unique Headway2 to corresponding No. of Stops in Camp
                headway2_stops = (
                    output_df.groupby('Headway2')['No. of Stations/camp']
                    .unique()
                    .apply(lambda x: ', '.join(map(str, sorted(x))))  # Create a string of unique stops
                    .reset_index()
                    .rename(columns={'Headway2': 'Unique of Headway2', 'No. of Stations/camp': 'No. of Stops in Camp'})
                )
                # Step 4: Merge to ensure each Headway2 appears with its stops
                summary_operational_df = summary_operational_df.merge(headway2_stops, on='Unique of Headway2', how='left')

                # Step 5: Split the 'No. of Stops in Camp' into lists
                summary_operational_df['No. of Stops in Camp'] = summary_operational_df['No. of Stops in Camp'].apply(lambda x: x.split(', '))

                # Step 6: Explode to create new rows for each stop
                summary_operational_df = summary_operational_df.explode('No. of Stops in Camp').reset_index(drop=True)

                # Step 7: Convert 'No. of Stops in Camp' to integers
                summary_operational_df['No. of Stops in Camp'] = summary_operational_df['No. of Stops in Camp'].astype(int)
                #change

                camp_counts = (
                    output_df.groupby(['Headway2', 'No. of Stations/camp'])['Arafat_Zone_Name']
                    .nunique()
                    .reset_index()
                    .rename(columns={'Headway2': 'Unique of Headway2', 'No. of Stations/camp': 'No. of Stops in Camp', 'Arafat_Zone_Name': 'No. of Camps'})
                )

                # Step 9: Calculate Total No. of Stops (including duplicates of Arafat Zone Name)
                total_stops_counts = ( # without removing duplicates
                    output_df.groupby(['Headway2', 'No. of Stations/camp'])['Arafat_Zone_Name']
                    .count()
                    .reset_index()
                    .rename(columns={'Headway2': 'Unique of Headway2', 'No. of Stations/camp': 'No. of Stops in Camp', 'Arafat_Zone_Name': 'Total No. of Stops'})
                )



                # Step 2: Merge this count with summary_operational_df
                summary_operational_df = summary_operational_df.merge(camp_counts, on=['Unique of Headway2', 'No. of Stops in Camp'], how='left')

                summary_operational_df = summary_operational_df.merge(total_stops_counts, on=['Unique of Headway2', 'No. of Stops in Camp'], how='left')





                hags_stats = (
                    output_df.groupby(['Headway2', 'No. of Stations/camp'])['Hags2']
                    .agg(Min_Hags_Stop='min', Max_Hags_Stop='max', Average_Hags_Stop='mean')
                    .reset_index()
                    .rename(columns={
                        'Headway2': 'Unique of Headway2',
                        'No. of Stations/camp': 'No. of Stops in Camp'
                    })
                )

                # Step 2: Ensure consistency in data types for merging
                summary_operational_df['No. of Stops in Camp'] = summary_operational_df['No. of Stops in Camp'].astype(int)
                hags_stats['No. of Stops in Camp'] = hags_stats['No. of Stops in Camp'].astype(int)

                # Step 3: Merge the hags statistics into summary_operational_df on relevant columns
                summary_operational_df = summary_operational_df.merge(
                    hags_stats,
                    on=['Unique of Headway2', 'No. of Stops in Camp'],
                    how='left'
                )


                summary_operational_df['Average_Hags_Stop'] = summary_operational_df['Average_Hags_Stop'].round(2)


                # Step 1: Group by 'Headway2' and 'No. of Stations' to calculate min, max, and average of 'Rounds2'
                rounds_stats = (
                    output_df.groupby(['Headway2', 'No. of Stations/camp'])['Rounds2']
                    .agg(Min_Rounds_Stop='min', Max_Rounds_Stop='max', Average_Rounds_Stop='mean')
                    .reset_index()
                    .rename(columns={
                        'Headway2': 'Unique of Headway2',
                        'No. of Stations/camp': 'No. of Stops in Camp'
                    })
                )

                # Step 2: Ensure consistency in data types for merging
                summary_operational_df['No. of Stops in Camp'] = summary_operational_df['No. of Stops in Camp'].astype(int)
                rounds_stats['No. of Stops in Camp'] = rounds_stats['No. of Stops in Camp'].astype(int)

                # Step 3: Merge the rounds statistics into summary_operational_df on relevant columns
                summary_operational_df = summary_operational_df.merge(
                    rounds_stats,
                    on=['Unique of Headway2', 'No. of Stops in Camp'],
                    how='left'
                )

                # Step 4: Format Average Rounds/Stop to 2 decimal places
                summary_operational_df['Average_Rounds_Stop'] = summary_operational_df['Average_Rounds_Stop'].round(2)


                buses_stats = (
                    output_df.groupby(['Headway2', 'No. of Stations/camp'])['No. of buses/stop']
                    .agg(
                        Average_Buses_Stop='mean',
                        Max_Buses_Stop='max',
                        Min_Buses_Stop='min'
                    )
                    .reset_index()
                    .rename(columns={
                        'Headway2': 'Unique of Headway2',
                        'No. of Stations/camp': 'No. of Stops in Camp'
                    })
                )
                # Step 2: Ensure consistency in data types for merging
                summary_operational_df['No. of Stops in Camp'] = summary_operational_df['No. of Stops in Camp'].astype(int)
                buses_stats['No. of Stops in Camp'] = buses_stats['No. of Stops in Camp'].astype(int)

                # Step 3: Merge the buses statistics into summary_operational_df on relevant columns
                summary_operational_df = summary_operational_df.merge(
                    buses_stats,
                    on=['Unique of Headway2', 'No. of Stops in Camp'],
                    how='left'
                )
                hags_total_stats = (
                    output_df.groupby(['Headway2', 'No. of Stations/camp'])['Hags2']
                    .agg(Total_Hags_Stop='sum')
                    .reset_index()
                    .rename(columns={
                        'Headway2': 'Unique of Headway2',
                        'No. of Stations/camp': 'No. of Stops in Camp'
                    })
                )

                summary_operational_df['No. of Stops in Camp'] = summary_operational_df['No. of Stops in Camp'].astype(int)
                hags_total_stats['No. of Stops in Camp'] = hags_total_stats['No. of Stops in Camp'].astype(int)

                # Step 3: Merge the total Hags statistics into summary_operational_df on relevant columns
                summary_operational_df = summary_operational_df.merge(
                    hags_total_stats,
                    on=['Unique of Headway2', 'No. of Stops in Camp'],
                    how='left'
                )



                total_hags2_sum = output_df['Hags2'].sum()

                summary_operational_df['Percentage of Hags2'] = (summary_operational_df['Total_Hags_Stop'] / total_hags2_sum) 


        


                # Calculate the Grand Total for specified columns
                grand_total = {
                    'No. of Stops in Camp': '',  # Leave empty or fill as needed
                    'No. of Camps': summary_operational_df['No. of Camps'].sum(),
                    'Total No. of Stops': summary_operational_df['Total No. of Stops'].sum(),
                    'Total_Hags_Stop': summary_operational_df['Total_Hags_Stop'].sum(),
                    'Percentage of Hags2': '',  # This is a percentage, sum may not make sense
                }

                grand_total_df = pd.DataFrame([grand_total])
                summary_operational_df = pd.concat([summary_operational_df, grand_total_df], ignore_index=True)






                arafat_zone_code_list_campus = []
                arafat_zone_name_list_campus = []
                number_of_stations_list_campus = []  

                arafat_zone_code = 1
                for index, row in df2.iterrows():
                    num_stations = row['number_of_stations   ']  
                    camp_name = row['camp_name']
                    for station in range(num_stations):
                        arafat_zone_code_list_campus.append(arafat_zone_code)
                        arafat_zone_name_list_campus.append(camp_name)
                        number_of_stations_list_campus.append(num_stations)  
                        arafat_zone_code += 1

                operational_plan_per_campus_df = pd.DataFrame({
                    'Arafat_Zone_Code': arafat_zone_code_list_campus,
                    'Arafat_Zone_Name': arafat_zone_name_list_campus,
                    'Number_of_Stations': number_of_stations_list_campus  

                })

                unique_operational_plan_df = operational_plan_per_campus_df.drop_duplicates(subset=['Arafat_Zone_Name']).reset_index(drop=True)
                unique_operational_plan_df['Arafat_Zone_Code'] = range(1, len(unique_operational_plan_df) + 1)


                output_df['Headway_value'] = output_df['Headway2'] 
                output_df['Round_value'] = output_df['Rounds2']     

                headway_round_values = output_df[['Arafat_Zone_Name', 'Headway_value', 'Round_value']].drop_duplicates()

                unique_operational_plan_df = unique_operational_plan_df.merge(
                    headway_round_values,
                    on='Arafat_Zone_Name',
                    how='left'
                )

                hags_sum_df = output_df.groupby('Arafat_Zone_Name')['Hags2'].sum().reset_index()
                hags_sum_df.rename(columns={'Hags2': 'No. of Pilgrims/Camp'}, inplace=True)

                buses_sum_df = output_df.groupby('Arafat_Zone_Name')['No. of buses/stop'].sum().reset_index()
                buses_sum_df.rename(columns={'No. of buses/stop': 'No. of Buses/Camp'}, inplace=True)


                unique_operational_plan_df = unique_operational_plan_df.merge(
                    hags_sum_df,
                    on='Arafat_Zone_Name',
                    how='left'
                )

                unique_operational_plan_df = unique_operational_plan_df.merge(
                    buses_sum_df,
                    on='Arafat_Zone_Name',
                    how='left'
                )


                od_public_lines_df = pd.DataFrame({
                    'Arafat_Stop_ID': coding_df['Arafat_Stop_ID'],
                    'Arafat_Zone_Code': coding_df['Arafat_Zone_Code'],
                    'Arafat_Zone_Name': coding_df['Arafat_Zone_Name'],
                    'MZD_Landing_Area': mzd_output_df['MZD_Landing_Area'],
                    'MZD_zone_id': mzd_output_df['MZD_zone_id'],
                    'MZD_stop_id': trip_time_df['MOZD_Stop_ID'],
                    'Bus Capacity': output_df['Bus Capacity'],
                    'Headway2': output_df['Headway2'],
                    'Rounds2': output_df['Rounds2'],
                    'Hags2': output_df['Hags2']
                })
                # Update MZD_Landing_Area by mapping values from mzd_output_df
                landing_area_map = mzd_output_df.set_index('MZD_stop_id')['MZD_Landing_Area'].to_dict()
                od_public_lines_df['MZD_Landing_Area'] = od_public_lines_df['MZD_stop_id'].map(landing_area_map)


                od_public_lines_df['From_To'] = od_public_lines_df['Arafat_Stop_ID'].astype(str) + '_' + od_public_lines_df['MZD_stop_id'].astype(str)
                od_public_lines_df['PUT_Lines'] = ['loop' + str(loop_entry) + '_line' + str(loop_entry) + f"_{i+1:03d}" for i in range(len(od_public_lines_df))]
                od_public_lines_df['PUT_Line_Route'] = ['loop' + str(loop_entry) +'_line' + str(loop_entry) + f"_{i+1:03d}" for i in range(len(od_public_lines_df))]



                
                reshaped_combined_summary_df = pd.concat([reshaped_combined_summary_df, shortage_row, opererion_row], ignore_index=True)


                base_name = os.path.splitext(trip_time_file)[0]

                number_match = re.search(r'_(\d+)_', trip_time_file)
                if number_match:
                    number = number_match.group(1)
                    output_file = os.path.join(output_folder, f"Iteration{number}.xlsx")
                else:
                    output_file = os.path.join(output_folder, f"Iteration{base_name}.xlsx")


                #base_name = os.path.splitext(trip_time_file)[0]
                #output_file = os.path.join(output_folder, f"Operational_Plan_{base_name}.xlsx")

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
                        
                    try:#Arafat_Stop_ID // na2s headway decimal
                        output_df.to_excel(writer, sheet_name='Operational plan', index=False)
                        worksheet = writer.sheets['Operational plan']
                        two_decimal_columns = []  
                        apply_comma_format_to_columns(worksheet, output_df, exclude_columns=['Arafat_Stop_ID', 'Arafat_Zone_Code','Headway', 'Trip Time','Area_Per_Hag'], comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in output_df: {e}")
                        

                    try:
                        output_df.to_excel(writer, sheet_name='Operational plan', index=False)
                        worksheet = writer.sheets['Operational plan']
                        two_decimal_columns = []  # Apply decimal formatting to 'Headway' column
                        apply_comma_format_to_columns(worksheet, output_df, exclude_columns=['Arafat_Stop_ID', 'Arafat_Zone_Code','Headway', 'Trip Time','Area_Per_Hag'], comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in output_df: {e}")

                    try:#Arafat_Stop_ID and Arafat_Zone_Code
                        coding_df.to_excel(writer, sheet_name='Arafat_Stops Coding', index=False)
                        worksheet = writer.sheets['Arafat_Stops Coding']
                        two_decimal_columns = []  
                        apply_comma_format_to_columns(worksheet, coding_df, exclude_columns=['Arafat_Stop_ID','Arafat_Zone_Code'], comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in coding_df: {e}")
                    
                    try:#changed
                        output_columns_df.to_excel(writer, sheet_name='MZD_area_capacity', index=False)
                        worksheet = writer.sheets['MZD_area_capacity']
                        two_decimal_columns = []  
                        apply_comma_format_to_columns(worksheet, output_columns_df, comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in output_columns_df: {e}")
                    '''
                    try:
                        indicators_df.to_excel(writer, sheet_name='Indicators', index=False)
                        worksheet = writer.sheets['Indicators']
                        two_decimal_columns = []  
                        apply_comma_format_to_columns(worksheet, reshaped_combined_summary_df,  exclude_columns=['Average Frame2'],comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in indicators_df: {e}")

                    '''
                    try:
                        indicators_df.to_excel(writer, sheet_name='Indicators', index=False)
                        worksheet = writer.sheets['Indicators']
                        
                        # Define formats
                        int_format = workbook.add_format({'num_format': '#,##0'})  # Integer with commas
                        percent_int_format = workbook.add_format({'num_format': '0%'})  # Percentage as whole number (e.g., 93%)
                        float_format = workbook.add_format({'num_format': '#,##0.00'})     # e.g., 322.57

                        # Apply formatting based on indicator type
                        for row_num in range(1, len(indicators_df) + 1):  # Skip header row (0)
                            indicator = indicators_df.loc[row_num - 1, 'Indicator']
                            value = indicators_df.loc[row_num - 1, 'Value']
                            
                            if 'Percentage' in indicator:
                                # Format as whole number percentage (e.g., 93%)
                                worksheet.write_number(row_num, 2, value / 100, percent_int_format)  # Divide by 100 for Excel %
                            elif 'Served Pilgrims' in indicator or 'Fleet Size' in indicator or 'Stops' in indicator:
                                # Format as integer with commas (e.g., 41,518)
                                worksheet.write_number(row_num, 2, int(round(value)), int_format)
                            elif 'Hag2' in indicator:
                                # Format large numbers with commas (e.g., 2,966)
                                worksheet.write_number(row_num, 2, int(round(value)), int_format)
                            elif 'Minimum' in indicator or 'Maximum' in indicator or 'Capacity' in indicator or 'Total' in indicator:
                                worksheet.write_number(row_num, 2, int(round(value)), int_format)
                            else:
                                worksheet.write_number(row_num, 2, value, float_format)  
                        comma_format = workbook.add_format({'num_format': '#,##0'})
                    except KeyError as e:
                        print(f"KeyError in indicators_df: {e}")

                    try:
                        pilgrims_distribution_df.to_excel(writer, sheet_name='Pilgrims Distribution', index=False)
                        worksheet = writer.sheets['Pilgrims Distribution']
                        two_decimal_columns = []  
                        apply_comma_format_to_columns(worksheet, reshaped_combined_summary_df, comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in pilgrims_distribution_df: {e}")

                    try:
                        analysis_df.to_excel(writer, sheet_name='Analysis of origin data', index=False)
                        worksheet = writer.sheets['Analysis of origin data']
                        two_decimal_columns = ['Percentage of Sum Pilgrims']  # List the columns that need 2 decimals
                        apply_comma_format_to_columns(worksheet, reshaped_combined_summary_df, comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                        #apply_comma_format_to_columns(worksheet, analysis_df, comma_format=comma_format)
                    except KeyError as e:
                        print(f"KeyError in analysis_df: {e}")
                        

                    try:
                        # Write the dataframe to Excel
                        summary_operational_df.to_excel(writer, sheet_name="Summary of Operational Plan", index=False)
                        worksheet = writer.sheets['Summary of Operational Plan']
                        
                        # Define formats
                        comma_format = workbook.add_format({'num_format': '#,##0'})  # For numbers with commas
                        percent_format = workbook.add_format({'num_format': '0.00%'})  # For percentages with 2 decimals
                        
                        # Apply formatting to each column
                        for col_num, column_name in enumerate(summary_operational_df.columns):
                            if column_name == "Percentage of Hags2":
                                worksheet.set_column(col_num, col_num, None, percent_format)
                            elif column_name in ["Min_Hags_Stop", "Max_Hags_Stop", "Average_Hags_Stop", "Total_Hags_Stop"]:
                                worksheet.set_column(col_num, col_num, None, comma_format)
                                
                    except Exception as e:
                        print(f"Error processing Summary of Operational Plan: {str(e)}")



                    try:
                        unique_operational_plan_df.to_excel(writer, sheet_name='Operational Plan per Campus', index=False)
                        worksheet = writer.sheets['Operational Plan per Campus']
                        two_decimal_columns = []  
                        apply_comma_format_to_columns(worksheet, unique_operational_plan_df, comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in unique_operational_plan_df: {e}")
                    try:#Arafat_Stop_ID MZD_zone_id
                        od_public_lines_df.to_excel(writer, sheet_name='OD public lines', index=False)
                        worksheet = writer.sheets['OD public lines']
                        two_decimal_columns = []   #'MZD_stop_id','Arafat_Zone_Code'
                        apply_comma_format_to_columns(worksheet, od_public_lines_df, exclude_columns=['Arafat_Stop_ID','MZD_zone_id','MZD_stop_id','Arafat_Zone_Code'], comma_format=comma_format, two_decimal_columns=two_decimal_columns)
                    except KeyError as e:
                        print(f"KeyError in od_public_lines_df: {e}")

                
                    
               # messagebox.showinfo("Success", f"Data written to '{output_file}' successfully!")
                success_count += 1
                print(f"Successfully processed {trip_time_file}")
            except Exception as e:
                print(f"Failed to process {trip_time_file}: {str(e)}")
                continue
        
        messagebox.showinfo("Complete", 
                          f"Generated {success_count} operational plans\n"
                          f"Saved to: {output_folder}")
    
    except Exception as e:
        messagebox.showerror("Error", f"Processing failed: {str(e)}")


def apply_comma_format_to_columns(worksheet, df, exclude_columns=None, comma_format=None, two_decimal_columns=None):
    if exclude_columns is None:
        exclude_columns = []
    
    if two_decimal_columns is None:
        two_decimal_columns = []
    for col_num, col in enumerate(df.columns):
        if col not in exclude_columns:
            # Apply comma format to columns that are not excluded
            worksheet.set_column(col_num, col_num, None, comma_format)

        if col in two_decimal_columns:
            decimal_format = worksheet.book.add_format({'num_format': '#,##0.00'})  # Use worksheet.book to create format
            worksheet.set_column(col_num, col_num, None, decimal_format)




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


# 
# GUI Content starts here

tk.Label(text="Load Input Files", font=label_font, bg=label_bg, fg=label_fg).pack(pady=5)

tk.Button(text="Load Arafat File", command=load_origin_file,
          font=button_font, bg=button_bg, fg=button_fg).pack()

label_origin = tk.Label(text="No file loaded", font=label2_font, bg=label_bg, fg=label_fg)
label_origin.pack()

tk.Button(text="Load Muzdalifah File", command=load_destination_file,
          font=button_font, bg=button_bg, fg=button_fg).pack()

label_destination = tk.Label(text="No file loaded", font=label2_font, bg=label_bg, fg=label_fg)
label_destination.pack()

tk.Label(text="Enter Parameters", font=label_font, bg=label_bg, fg=label_fg).pack(pady=5)

entries = {}
entry_order = []

for label_text, var_name in [
    ("MZD Pilgrims Area:", "pilgrims_area"),
    ("Total Time Frame:", "total_time_frame"),
    ("One Way Travel Time:", "one_way_TT"),
    ("Minimum Headway:", "min_headway"),
    ("Loop Entry:", "loop_entry")
]:
    
    frame = tk.Frame(bg=label_bg)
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

tk.Button(root, text="Load Trip Time Folder", command=load_trip_time_folder, font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)
label_trip_time = tk.Label(root, text="No folder loaded", font=label2_font, bg=label_bg, fg=label_fg)
label_trip_time.pack()

tk.Button(root, text="Save to Excel", command=process_data, font=button_font, bg=button_bg, fg=button_fg).pack(fill='x', padx=5, pady=8)

root.mainloop()



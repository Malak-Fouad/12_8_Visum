import os
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import win32com.client
import pythoncom
import time

def generate_add_lines_input():
    try:
        # Create a root window and hide it
        root = tk.Tk()
        root.withdraw()

        # Get parameters from user input dialogs
        loop_entry = simpledialog.askinteger("Input", "Enter Loop Entry (1-4):", minvalue=1, maxvalue=4)
        if loop_entry is None:
            return
        
        min_headway = simpledialog.askinteger("Input", "Enter Minimum Headway (minutes):", minvalue=1)
        if min_headway is None:
            return

        # Ask for Visum network file
        network_file = filedialog.askopenfilename(
            title="Select Visum Network File", 
            filetypes=[("Visum Files", "*.ver"), ("All Files", "*.*")]
        )
        if not network_file:
            messagebox.showwarning("Warning", "No network file selected")
            return

        # Ask for input folder with OD files (iterations)
        input_folder = filedialog.askdirectory(title="Select Folder of generated Iterations")
        if not input_folder:
            messagebox.showwarning("Warning", "No iterations folder selected")
            return

        # Ask for operational plan folder
        operational_folder = filedialog.askdirectory(title="Select Folder with Operational Plans")
        if not operational_folder:
            messagebox.showwarning("Warning", "No operational plan folder selected")
            return

        # Ask for output folder
        output_folder = filedialog.askdirectory(title="Select Output Folder for Add Lines Input")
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

            # Load all operational plans into a dictionary
            operational_plans = {}
            for op_file in os.listdir(operational_folder):
                if op_file.lower().endswith(('.xlsx', '.xls')):
                    try:
                        op_path = os.path.join(operational_folder, op_file)
                        op_df = pd.read_excel(op_path, sheet_name='Operational plan')
                        # Create a dictionary mapping Arafat_Stop_ID to operational data
                        for _, row in op_df.iterrows():
                            operational_plans[row['Arafat_Stop_ID']] = {
                                'No_of_Rounds': row['No. of buses/stop'],
                                'Iteration_Count': row['No. of Rounds/Bus']
                            }
                    except Exception as e:
                        print(f"Warning: Could not read operational plan {op_file}: {str(e)}")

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
                        
                        # Get operational plan data if available
                        num_rounds = 1  # Default value
                        iteration_count = 1  # Default value
                        
                        try:
                            if origin_code in operational_plans:
                                op_data = operational_plans[origin_code]
                                num_rounds = op_data['No_of_Rounds']
                                iteration_count = op_data['Iteration_Count']
                        except Exception as e:
                            print(f"Warning: Could not get operational data for origin {origin_code}: {str(e)}")
                        
                        # Get Headway2 from output_df if available
                        headway = min_headway
                        
                        # Append all values to lists
                        pu_lines.append(f"loop{loop_entry}_line1_{str(i+1).zfill(3)}")
                        route_names.append(f"loop{loop_entry}_line1_{str(i+1).zfill(3)}")
                        start_points.append(start_stop_point)
                        end_points.append(end_stop_point)
                        headways.append(headway)
                        start_times.append("13:00:00")
                        rounds.append(num_rounds)
                        third_points.append(third_point)
                        fourth_points.append(fourth_point)
                        iterations.append(iteration_count)

                    # Create output filename
                    base_name = os.path.splitext(excel_file)[0]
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
                f"Operational plan folder: {operational_folder}\n"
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

if __name__ == "__main__":
    generate_add_lines_input()
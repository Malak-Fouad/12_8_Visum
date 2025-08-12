import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import win32com.client as com 

def extract_visum_data(ver_file_path, excel_output_path):
    """Enhanced extraction of Visum data for Power BI analysis"""
    try:
        Visum = com.Dispatch("Visum.Visum")
        Visum.LoadVersion(ver_file_path)
        lines = Visum.Net.Lines       
        data = []
        
        for lr in lines.GetAll:
            # Time and distance metrics
            link_runtime = lr.AttValue("LinkRunTime")
            runtime_minutes = convert_to_minutes(link_runtime)
            
            service_km = safe_float(lr.AttValue("ServiceKm(AP)"))
            pass_km = safe_float(lr.AttValue("PassKmTrav(AP)"))
            
            # Additional operational metrics
            num_dep = safe_int(lr.AttValue("NumDep(AP)"))
            num_trips = safe_int(lr.AttValue("NumServiceTripsUncoupled(AP)"))
            avg_speed = lr.AttValue("vMean")
            mean_trip_length = safe_float(lr.AttValue("MeanServiceTriplLength"))
            
            # Passenger metrics
            p_trips = safe_int(lr.AttValue("PTripsUnlinked(AP)"))
            
            # Network metrics
            stops_served = safe_int(lr.AttValue("StopsServed"))
            
            # Calculate derived metrics
            load_factor = (pass_km / service_km) if service_km > 0 else 0
            avg_trip_length = (pass_km / p_trips) if p_trips > 0 else 0
            veh_km = service_km * num_trips if num_trips > 0 else 0
            
            data.append({
                #'LineRoute': lr.AttValue("Name"),
                #'LinkRunTime_Minutes': runtime_minutes,
                #'ServiceKm_km': service_km,
                #'PassKmTrav_km': pass_km,
                'NumDepartures': num_dep,
                'NumServiceTrips': num_trips,
                'AvgSpeed_kmh': parse_speed(avg_speed),
                'MeanTripLength_km': mean_trip_length,
                'PassengerTrips': p_trips,
                'StopsServed': stops_served,
                'LoadFactor': load_factor,
                'AvgPassTripLength_km': avg_trip_length,
                'VehicleKilometers': veh_km
            })
            
        df = pd.DataFrame(data)
        df.to_excel(excel_output_path, index=False)
        return True, f"Success! Saved {len(data)} records to {excel_output_path}"
    
    except Exception as e:
        return False, f"Error: {str(e)}"
    finally:
        try:
            Visum = None  
        except:
            pass

# Helper functions
def convert_to_minutes(time_value):
    """Convert various time formats to minutes"""
    if time_value is None:
        return 0.0
    try:
        if isinstance(time_value, (int, float)):
            return round(float(time_value) / 60, 2)
        if isinstance(time_value, str):
            parts = time_value.split()
            hours = minutes = seconds = 0
            for part in parts:
                if 'h' in part:
                    hours = float(part.replace('h', ''))
                elif 'min' in part:
                    minutes = float(part.replace('min', ''))
                elif 's' in part:
                    seconds = float(part.replace('s', ''))
            return round(hours * 60 + minutes + seconds/60, 2)
        return 0.0
    except:
        return 0.0

def safe_float(value):
    """Safely convert to float"""
    try:
        return float(value) if value not in [None, ""] else 0.0
    except:
        return 0.0

def safe_int(value):
    """Safely convert to integer"""
    try:
        return int(value) if value not in [None, ""] else 0
    except:
        return 0

def parse_speed(speed_str):
    """Extract numeric speed value from strings like '36km/h'"""
    try:
        return float(speed_str.replace('km/h', '').strip())
    except:
        return 0.0
def browse_ver_file():
    """Open file dialog to select .ver file"""
    filepath = filedialog.askopenfilename(
        title="Select Visum Network File",
        filetypes=[("Visum files", "*.ver"), ("All files", "*.*")]
    )
    if filepath: 
        ver_file_entry.delete(0, tk.END)
        ver_file_entry.insert(0, filepath)


def browse_output_file():
    """Open file dialog to select output Excel file"""
    filepath = filedialog.asksaveasfilename(
        title="Save Excel Output As",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
    )
    if filepath:
        output_file_entry.delete(0, tk.END)
        output_file_entry.insert(0, filepath)

def execute_extraction():
    """Run the extraction process"""
    ver_file = ver_file_entry.get() 
    output_file = output_file_entry.get()
    
    if not ver_file or not output_file:
        messagebox.showerror("Error", "Please select both input and output files")
        return
    
    success, message = extract_visum_data(ver_file, output_file)
    if success:
        messagebox.showinfo("Success", message)
    else:
        messagebox.showerror("Error", message)


root = tk.Tk()
root.title("Visum Data Extractor")
root.geometry("600x250")

tk.Label(root, text="Visum Network File (.ver):").grid(row=0, column=0, padx=10, pady=5, sticky='w')
ver_file_entry = tk.Entry(root, width=50)
ver_file_entry.grid(row=0, column=1, padx=5, pady=5)
tk.Button(root, text="Browse...", command=browse_ver_file).grid(row=0, column=2, padx=5, pady=5)

tk.Label(root, text="Excel Output File:").grid(row=1, column=0, padx=10, pady=5, sticky='w')
output_file_entry = tk.Entry(root, width=50)
output_file_entry.grid(row=1, column=1, padx=5, pady=5)
tk.Button(root, text="Browse...", command=browse_output_file).grid(row=1, column=2, padx=5, pady=5)

tk.Button(root, text="Extract Data", command=execute_extraction, bg='green', fg='white').grid(row=2, column=1, pady=20)

root.mainloop()



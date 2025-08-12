import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import win32com.client as com 



def activate_and_run_procedures(Visum):
    """Activate and run procedures 2 to 10 before data extraction"""
    try:
        for i in range(2, 10):  
            Visum.Procedures.Operations.GetAll[i].SetAttValue("Active", True)
        Visum.Procedures.Execute()
        return True, "Procedures executed successfully"
    except Exception as e:
        return False, f"Error executing procedures: {str(e)}"
    



def extract_visum_data(ver_file_path, excel_output_path):
    """Extract both line-level and line route-level data from Visum network"""
    try:
        Visum = com.Dispatch("Visum.Visum")
        Visum.LoadVersion(ver_file_path)

        '''
        # First run the procedures
        success, msg = activate_and_run_procedures(Visum)
        if not success:
            return False, msg
        '''            
        
        line_data = []
        line_route_data = []
        link_data = []

        # =============================================
        # 1. LINE ROUTE DATA EXTRACTION
        # =============================================
        line_routes = Visum.Net.LineRoutes        
        for lr in line_routes.GetAll:
            line_route_name = lr.AttValue("Name")
            tsys_code = lr.AttValue("TSysCode")
            service_km = safe_float(lr.AttValue("ServiceKm(AP)"))
            pass_km = safe_float(lr.AttValue("PassKmTrav(AP)"))
            p_trips = safe_int(lr.AttValue("PTripsUnlinked(AP)"))
            link_runtime = seconds_to_minutes(lr.AttValue("LinkRunTime"))
            mean_runtime = seconds_to_minutes(lr.AttValue("MeanServiceTripRunTime"))
            service_time = seconds_to_minutes(lr.AttValue("ServiceTime(AP)"))
            operating_time = seconds_to_minutes(lr.AttValue("OperatingTime(AP)"))
            stops_served = safe_int(lr.AttValue("StopsServed"))
            mean_vol_trip = safe_float(lr.AttValue("MeanVolTrip(AP)"))
            pass_hour_trav = seconds_to_minutes(lr.AttValue("PassHourTrav(AP)"))
            
            line_route_data.append({
                'LineRoute': line_route_name,
                'TransportSystem': tsys_code,
                'ServiceKm_km': service_km,
                'PassKmTrav_km': pass_km,
                'PassengerTrips': p_trips,
                'LinkRunTime_min': link_runtime,
                'MeanRuntime_min': mean_runtime,
                'ServiceTime_min': service_time,
                'OperatingTime_min': operating_time,
                'StopsServed': stops_served,
                'MeanVolTrip': mean_vol_trip,
                'PassHourTrav_min': pass_hour_trav
            })
        
        
        # =============================================
        # 2. LINE DATA EXTRACTION
        # =============================================
        lines = Visum.Net.Lines
        for line in lines.GetAll:
            lin_net_len = line.AttValue("LinNetLenDir")
            if isinstance(lin_net_len, str) and lin_net_len.startswith('('):
                try:
                    lin_net_len = float(lin_net_len.strip('()').split(',')[0])
                except:
                    lin_net_len = 0.0
            else:
                lin_net_len = safe_float(lin_net_len)

            avg_speed = 0.0
            try:
                speed_value = line.AttValue("vMean")
                if isinstance(speed_value, str):
                    if 'km/h' in speed_value:
                        avg_speed = float(speed_value.replace('km/h', '').strip())
                    else:
                        avg_speed = safe_float(speed_value)
                elif isinstance(speed_value, (int, float)):
                    avg_speed = float(speed_value)
            except:
                avg_speed = 0.0


            line_name = line.AttValue("Name")
            tsys_code = line.AttValue("TSysCode")
            NumServiceTripsUncoupled = safe_int(line.AttValue("NumServiceTripsUncoupled(AP)"))
            num_dep = safe_int(line.AttValue("NumDep(AP)"))
            service_km = safe_float(line.AttValue("ServiceKm(AP)"))
            pass_km = safe_float(line.AttValue("PassKmTrav(AP)"))
            p_trips = safe_int(line.AttValue("PTripsUnlinked(AP)"))
            mean_trip_length = safe_float(line.AttValue("MeanServiceTripLength")) 
            mean_runtime = seconds_to_minutes(line.AttValue("MeanServiceTripRunTime"))
            stops_served = safe_int(line.AttValue("StopsServed"))
            operating_km = safe_float(line.AttValue("OperatingKm(AP)"))
            section_operating_km = safe_float(line.AttValue("SectionOperatingKm(AP)"))
            service_time = seconds_to_minutes(line.AttValue("ServiceTime(AP)"))
            section_service_time = seconds_to_minutes(line.AttValue("SectionServiceTime(AP)"))
            operating_time = seconds_to_minutes(line.AttValue("OperatingTime(AP)"))
            mean_vol_trip = safe_float(line.AttValue("MeanVolTrip(AP)"))
            pass_hour_trav = safe_float(line.AttValue("PassHourTrav(AP)"))
            pass_hour_trav = seconds_to_minutes(line.AttValue("PassHourTrav(AP)"))  


            #load_factor = (pass_km / service_km) if service_km > 0 else 0
            #avg_pass_trip_length = (pass_km / p_trips) if p_trips > 0 else 0
            #veh_km = service_km * NumServiceTripsUncoupled if NumServiceTripsUncoupled > 0 else 0
            #pass_per_hour = (pass_hour_trav / mean_vol_trip) if mean_vol_trip > 0 else 0

            line_data.append({
                'Line': line_name,
                'TransportSystem': tsys_code,
                'LinNetLenDir km': lin_net_len,
                'NumServiceTripsUncoupled': NumServiceTripsUncoupled,
                'NumDepartures': num_dep,
                'ServiceKm_km': service_km,
                'vMean_km/h': avg_speed,  
                'MeanTripLength_km': mean_trip_length,
                'MeanRuntime_min': mean_runtime,
                'PassengerTrips': p_trips,
                'PassKmTrav_km': pass_km,
                'StopsServed': stops_served,
                'OperatingKm_km': operating_km,
                'SectionOperatingKm_km': section_operating_km,
                'ServiceTime_min': service_time,
                'SectionServiceTime_min': section_service_time,
                'OperatingTime_min': operating_time,
                'MeanVolTrip': mean_vol_trip,
                'PassHourTrav': pass_hour_trav
                #'AvgPassTripLength_km': avg_pass_trip_length,
                #'LoadFactor': load_factor,
                #'VehicleKilometers': veh_km,
                #'PassengersPerHour': round(pass_per_hour, 2)
            })
            # =============================================
            # 3. LINK DATA EXTRACTION
            # =============================================
            links = Visum.Net.Links

            # for attr in links.Attributes.GetAll:
            #    print(attr.Name)

            for link in links.GetAll:
                t_cur_value = None
                
  
                for attr_name in ["TCur_PrTSys(Bus PRT)"]:
                    try:
                        t_cur_value = link.AttValue(attr_name)
                        if t_cur_value not in [None, ""]:
                            break
                    except:
                        continue

                t0_value = None
                for attr_name in ["T0_PrTSys(Bus PRT)"]:
                    try:
                        t0_value = link.AttValue(attr_name)
                        if t0_value not in [None, ""]:
                            break
                    except:
                        continue
                            
                t_cur_minutes = convert_time_to_minutes(t_cur_value)
                t0_minutes = convert_time_to_minutes(t0_value)  

                link_data.append({
                    'LinkNo': link.AttValue("No"),
                    'TypeNo': link.AttValue("TypeNo"),  
                    'Length_km': safe_float(link.AttValue("Length")),
                    'CapPrT': safe_float(link.AttValue("CapPrT")),
                    'VolVehPrT(AP)': safe_float(link.AttValue("VolVehPrT(AP)")),
                    'Density': safe_float(link.AttValue("Density")), 
                    'VCur_BusPRT': safe_float(link.AttValue("VCur_PrTSys(Bus PRT)")),
                    'VOPrT km/hr': safe_float(link.AttValue("V0PrT")),
                    'Speed Reduction': safe_float(link.AttValue("SpeedReduction")),
                    'T0_PrTSys_min': t0_minutes,  
                    'TCur_PrTSys_min': t_cur_minutes,
                    'VolCapRatioPrT %': extract_percentage_value(link.AttValue("VolCapRatioPrT")),
                    'ARF_L1': safe_float(link.AttValue("ARF_L1")),
                    'EXT_L1': safe_float(link.AttValue("EXT_L1")),
                    'MZD_L1': safe_float(link.AttValue("MZD_L1")) 
                })
        


        link_df = pd.DataFrame(link_data)
        link_df = link_df[link_df['TypeNo'] != 0]

        # =============================================
        # 3. SAVE TO EXCEL WITH MULTIPLE SHEETS
        # =============================================
        
        with pd.ExcelWriter(excel_output_path) as writer:
            pd.DataFrame(line_data).to_excel(writer, sheet_name='Line_Data', index=False)
            pd.DataFrame(line_route_data).to_excel(writer, sheet_name='LineRoute_Data', index=False)
            pd.DataFrame(link_data).to_excel(writer, sheet_name='Link_Data', index=False)

        return True, f"Success! Saved {len(line_data)} lines and {len(line_route_data)} routes"
    
    except Exception as e:
        return False, f"Error: {str(e)}"
    finally:
        try:
            Visum = None  
        except:
            pass


def extract_percentage_value(value):
    try:
        if isinstance(value, str) and "%" in value:
            return float(value.replace("%", "").strip())
        return float(value) * 100 if value is not None else None
    except:
        return None

def convert_time_to_minutes(value):
    """Convert Time values from various formats to minutes"""
    if value is None or value == "":
        return 0.0
    
    try:
        if isinstance(value, str) and 'n' in value:
            seconds = float(value.replace('n', ''))
            return round(seconds / 60, 2)
        
        if isinstance(value, str) and 's' in value:
            seconds = float(value.replace('s', ''))
            return round(seconds / 60, 2)
        
        if isinstance(value, (int, float, str)):
            try:
                return round(float(value) / 60, 2)
            except ValueError:
                return 0.0
                
        return 0.0
    except:
        return 0.0

def seconds_to_minutes(seconds):
    """Convert seconds to minutes"""
    try:
        return round(float(seconds) / 60, 2) if seconds not in [None, ""] else 0.0
    except:
        return 0.0
    
def clean_value(value):
                if isinstance(value, str) and value.startswith('('):
                    try:
                        return float(value.strip('()').split(',')[0])
                    except:
                        return 0.0
                return safe_float(value)
            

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


'''
Extract data of line and line route and links that will be in excel but
 firstly activate the procedures from 2 to 10

'''
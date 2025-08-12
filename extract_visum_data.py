import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import win32com.client as win32
import os



class VisumDataExtractor:
    def __init__(self, root):
        self.root = root
        self.root.title("Visum Network Batch Extractor")
        self.root.geometry("650x300")
        self.input_folder = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.progress_var = tk.DoubleVar()
        self.status_var = tk.StringVar(value="Ready")
        self.process_all_var = tk.BooleanVar(value=True)
        
        self.create_widgets()
        
    def create_widgets(self):
        tk.Label(self.root, text="Input Folder (contains subfolders with .ver files):").grid(row=0, column=0, padx=10, pady=5, sticky='w')
        tk.Entry(self.root, textvariable=self.input_folder, width=50).grid(row=0, column=1, padx=5, pady=5)
        tk.Button(self.root, text="Browse...", command=self.browse_input_folder).grid(row=0, column=2, padx=5, pady=5)
        
        
        tk.Label(self.root, text="Progress:").grid(row=2, column=0, padx=10, pady=5, sticky='w')
        ttk.Progressbar(self.root, variable=self.progress_var, maximum=100).grid(row=2, column=1, sticky='ew', padx=5, pady=5)
        
        tk.Label(self.root, textvariable=self.status_var).grid(row=3, column=1, sticky='w', padx=5, pady=5)
        
        tk.Button(self.root, text="Extract Data", command=self.process_folders, bg='green', fg='white').grid(row=4, column=1, pady=10)
    
    def browse_input_folder(self):
        folder = filedialog.askdirectory(title="Select Folder Containing Visum Network Subfolders")
        if folder:
            self.input_folder.set(folder)
    
    def safe_float(self, value):
        try:
            return float(value) if value not in [None, ""] else 0.0
        except:
            return 0.0
    
    def safe_int(self, value):
        try:
            return int(value) if value not in [None, ""] else 0
        except:
            return 0
    
    def seconds_to_minutes(self, seconds):
        try:
            return round(float(seconds) / 60, 2) if seconds not in [None, ""] else 0.0
        except:
            return 0.0
    
    def convert_time_to_minutes(self, value):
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
    
    def extract_percentage_value(self, value):
        try:
            if isinstance(value, str) and "%" in value:
                return float(value.replace("%", "").strip())
            return float(value) * 100 if value is not None else None
        except:
            return None
    
    def extract_visum_data(self, ver_file_path, output_folder, iteration):
        try:
            Visum = win32.Dispatch("Visum.Visum")
            Visum.LoadVersion(ver_file_path)
            
            line_data = []
            line_route_data = []
            link_data = []
            
            # 1. LINE ROUTE DATA EXTRACTION
            line_routes = Visum.Net.LineRoutes        
            for lr in line_routes.GetAll:
                line_route_data.append({
                    'LineRoute': lr.AttValue("Name"),
                    'TransportSystem': lr.AttValue("TSysCode"),
                    'ServiceKm_km': self.safe_float(lr.AttValue("ServiceKm(AP)")),
                    'PassKmTrav_km': self.safe_float(lr.AttValue("PassKmTrav(AP)")),
                    'PassengerTrips': self.safe_int(lr.AttValue("PTripsUnlinked(AP)")),
                    'LinkRunTime_min': self.seconds_to_minutes(lr.AttValue("LinkRunTime")),
                    'MeanRuntime_min': self.seconds_to_minutes(lr.AttValue("MeanServiceTripRunTime")),
                    'ServiceTime_min': self.seconds_to_minutes(lr.AttValue("ServiceTime(AP)")),
                    'OperatingTime_min': self.seconds_to_minutes(lr.AttValue("OperatingTime(AP)")),
                    'StopsServed': self.safe_int(lr.AttValue("StopsServed")),
                    'MeanVolTrip': self.safe_float(lr.AttValue("MeanVolTrip(AP)")),
                    'PassHourTrav_min': self.seconds_to_minutes(lr.AttValue("PassHourTrav(AP)"))
                })
            
            # 2. LINE DATA EXTRACTION
            lines = Visum.Net.Lines
            for line in lines.GetAll:
                lin_net_len = line.AttValue("LinNetLenDir")
                if isinstance(lin_net_len, str) and lin_net_len.startswith('('):
                    try:
                        lin_net_len = float(lin_net_len.strip('()').split(',')[0])
                    except:
                        lin_net_len = 0.0
                else:
                    lin_net_len = self.safe_float(lin_net_len)

                avg_speed = 0.0
                try:
                    speed_value = line.AttValue("vMean")
                    if isinstance(speed_value, str):
                        if 'km/h' in speed_value:
                            avg_speed = float(speed_value.replace('km/h', '').strip())
                        else:
                            avg_speed = self.safe_float(speed_value)
                    elif isinstance(speed_value, (int, float)):
                        avg_speed = float(speed_value)
                except:
                    avg_speed = 0.0

                line_data.append({
                    'Line': line.AttValue("Name"),
                    'TransportSystem': line.AttValue("TSysCode"),
                    'LinNetLenDir km': lin_net_len,
                    'NumServiceTripsUncoupled': self.safe_int(line.AttValue("NumServiceTripsUncoupled(AP)")),
                    'NumDepartures': self.safe_int(line.AttValue("NumDep(AP)")),
                    'ServiceKm_km': self.safe_float(line.AttValue("ServiceKm(AP)")),
                    'vMean_km/h': avg_speed,
                    'MeanTripLength_km': self.safe_float(line.AttValue("MeanServiceTripLength")), 
                    'MeanRuntime_min': self.seconds_to_minutes(line.AttValue("MeanServiceTripRunTime")),
                    'PassengerTrips': self.safe_int(line.AttValue("PTripsUnlinked(AP)")),
                    'PassKmTrav_km': self.safe_float(line.AttValue("PassKmTrav(AP)")),
                    'StopsServed': self.safe_int(line.AttValue("StopsServed")),
                    'OperatingKm_km': self.safe_float(line.AttValue("OperatingKm(AP)")),
                    'SectionOperatingKm_km': self.safe_float(line.AttValue("SectionOperatingKm(AP)")),
                    'ServiceTime_min': self.seconds_to_minutes(line.AttValue("ServiceTime(AP)")),
                    'SectionServiceTime_min': self.seconds_to_minutes(line.AttValue("SectionServiceTime(AP)")),
                    'OperatingTime_min': self.seconds_to_minutes(line.AttValue("OperatingTime(AP)")),
                    'MeanVolTrip': self.safe_float(line.AttValue("MeanVolTrip(AP)")),
                    'PassHourTrav': self.seconds_to_minutes(line.AttValue("PassHourTrav(AP)"))
                })
            
            # 3. LINK DATA EXTRACTION
            links = Visum.Net.Links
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
                            
                t_cur_minutes = self.convert_time_to_minutes(t_cur_value)
                t0_minutes = self.convert_time_to_minutes(t0_value)  

                link_data.append({
                    'LinkNo': link.AttValue("No"),
                    'TypeNo': link.AttValue("TypeNo"),  
                    'Length_km': self.safe_float(link.AttValue("Length")),
                    'CapPrT': self.safe_float(link.AttValue("CapPrT")),
                    'VolVehPrT(AP)': self.safe_float(link.AttValue("VolVehPrT(AP)")),
                    'Density': self.safe_float(link.AttValue("Density")), 
                    'VCur_BusPRT': self.safe_float(link.AttValue("VCur_PrTSys(Bus PRT)")),
                    'VOPrT km/hr': self.safe_float(link.AttValue("V0PrT")),
                    'Speed Reduction': self.safe_float(link.AttValue("SpeedReduction")),
                    'T0_PrTSys_min': t0_minutes,  
                    'TCur_PrTSys_min': t_cur_minutes,
                    'VolCapRatioPrT %': self.extract_percentage_value(link.AttValue("VolCapRatioPrT")),
                    'ARF_L1': self.safe_float(link.AttValue("ARF_L1")),
                    'EXT_L1': self.safe_float(link.AttValue("EXT_L1")),
                    'MZD_L1': self.safe_float(link.AttValue("MZD_L1")) 
                })
            
            link_df = pd.DataFrame(link_data)
            link_df = link_df[link_df['TypeNo'] != 0]
            link_data = link_df.to_dict('records')
            
            output_filename = f"visum_data_iteration_{iteration}.xlsx"
            output_path = os.path.join(output_folder, output_filename)
            
            with pd.ExcelWriter(output_path) as writer:
                pd.DataFrame(line_data).to_excel(writer, sheet_name='Line_Data', index=False)
                pd.DataFrame(line_route_data).to_excel(writer, sheet_name='LineRoute_Data', index=False)
                pd.DataFrame(link_data).to_excel(writer, sheet_name='Link_Data', index=False)
            
            return True, f"Success! Saved data to {output_filename}"
        
        except Exception as e:
            return False, f"Error processing {os.path.basename(ver_file_path)}: {str(e)}"
        finally:
            try:
                Visum = None
            except:
                pass
    
    def process_folders(self):
        input_folder = self.input_folder.get()
        if not input_folder:
            messagebox.showerror("Error", "Please select a folder first")
            return
        
        ver_files = []
        for root, _, files in os.walk(input_folder):
            for file in files:
                if file.lower().endswith('.ver'):
                    ver_files.append((root, file))  
        
        if not ver_files:
            messagebox.showerror("Error", "No .ver files found!")
            return
        
        total = len(ver_files)
        success_count = 0
        
        for i, (folder, ver_file) in enumerate(ver_files):
            self.status_var.set(f"Processing {i+1}/{total}: {ver_file}")
            self.progress_var.set((i+1)/total * 100)
            self.root.update()
            
            ver_path = os.path.join(folder, ver_file)
            success, _ = self.extract_visum_data(ver_path, folder, i+1)
            if success:
                success_count += 1
        
        self.status_var.set(f"Complete! Processed {total} files")
        messagebox.showinfo("Done", f"Successfully extracted {success_count} of {total} networks")

if __name__ == "__main__":
    root = tk.Tk()
    app = VisumDataExtractor(root)
    root.mainloop()
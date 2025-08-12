# 20/4  trialll
import win32com.client
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd

class VISUMMatrixTool:
    def __init__(self, root):
        self.root = root
        self.root.title("VISUM Matrix Tool")
        self.root.geometry("600x350")
        
        # Variables
        self.file_path = tk.StringVar()
        self.matrix_id = tk.IntVar()
        self.num_zones = tk.IntVar()
        
        # GUI Setup
        self.create_widgets()
        
    def create_widgets(self):
        # File Selection Frame
        frame_file = tk.Frame(self.root)
        frame_file.pack(pady=10)
        
        tk.Label(frame_file, text="Select Visum Network:").pack(side=tk.LEFT)
        
        self.entry_path = tk.Entry(frame_file, width=50, textvariable=self.file_path)
        self.entry_path.pack(side=tk.LEFT, padx=5)
        
        btn_browse = tk.Button(frame_file, text="Browse", command=self.browse_file)
        btn_browse.pack(side=tk.LEFT)
        
        # Matrix Creation Frame
        frame_create = tk.Frame(self.root)
        frame_create.pack(pady=10)
        
        btn_create = tk.Button(frame_create, text="Create New Demand Matrix", command=self.create_matrix)
        btn_create.pack(side=tk.LEFT, padx=5)
        
        btn_export = tk.Button(frame_create, text="Export OD Matrix to Excel", command=self.export_matrix, state=tk.DISABLED)
        btn_export.pack(side=tk.LEFT)
        self.export_button = btn_export  # Save reference
        
        # Status Frame
        frame_status = tk.Frame(self.root)
        frame_status.pack(pady=10)
        
        self.status_label = tk.Label(frame_status, text="No file loaded", justify=tk.LEFT)
        self.status_label.pack()
        
        # Matrix ID Entry (hidden until matrix is created)
        self.frame_matrix_id = tk.Frame(self.root)
        self.lbl_matrix_id = tk.Label(self.frame_matrix_id, text="Matrix ID to export:")
        self.entry_matrix_id = tk.Entry(self.frame_matrix_id, width=10, textvariable=self.matrix_id)
        
    def browse_file(self):
        file_path = filedialog.askopenfilename(
            title="Select VISUM Network File",
            filetypes=[("VISUM Files", "*.ver"), ("All Files", "*.*")]
        )
        if file_path:
            self.file_path.set(file_path)
            self.status_label.config(text="File selected. Click 'Create New Demand Matrix'")
            self.export_button.config(state=tk.DISABLED)
    
    def create_matrix(self):
        file_path = self.file_path.get()
        if not file_path:
            messagebox.showerror("Error", "Please select a VISUM file first")
            return
        
        try:
            # Initialize VISUM
            Visum = win32com.client.Dispatch("Visum.Visum")
            Visum.LoadVersion(file_path)
            
            # Get zone count
            self.num_zones.set(Visum.Net.Zones.Count)
            
            # Get next available matrix ID
            existing_matrices = [mat.AttValue("No") for mat in Visum.Net.Matrices.GetAll]
            new_matrix_id = max(existing_matrices) + 1 if existing_matrices else 1
            self.matrix_id.set(new_matrix_id)
            
            # Update status
            self.status_label.config(text=f"Number of Zones: {self.num_zones.get()}\nCreated Matrix ID: {new_matrix_id}")
            
            # Add new demand matrix
            new_matrix = Visum.Net.AddMatrix(new_matrix_id, 2)  # Type 2 = Demand
            new_matrix.SetAttValue("Name", f"New Demand Matrix {new_matrix_id}")
            
            # Initialize all values to 0
            for i in range(1, self.num_zones.get() + 1):
                for j in range(1, self.num_zones.get() + 1):
                    new_matrix.SetValue(i, j, 0)
            
            # Save changes
            
            Visum.SaveVersion(file_path)
            
            # Show matrix ID entry
            self.lbl_matrix_id.pack(side=tk.LEFT)
            self.entry_matrix_id.pack(side=tk.LEFT, padx=5)
            self.frame_matrix_id.pack(pady=5)
            
            # Enable export button
            self.export_button.config(state=tk.NORMAL)
            
            messagebox.showinfo("Success", f"Matrix {new_matrix_id} created and saved successfully!")
            
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")
        finally:
            if 'Visum' in locals():
                Visum = None
        
    def export_matrix(self):
        file_path = self.file_path.get()
        matrix_id = self.matrix_id.get()

        if not file_path:
            messagebox.showerror("Error", "Please select a VISUM file first")
            return

        try:
            Visum = win32com.client.Dispatch("Visum.Visum")
            Visum.LoadVersion(file_path)

            matrix = Visum.Net.Matrices.ItemByKey(matrix_id)
            if matrix is None:
                raise ValueError(f"Matrix with ID {matrix_id} not found.")

            # Get all zones
            zones_raw = Visum.Net.Zones.GetMultiAttValues("No")
            zone_numbers = [int(z[1]) for z in zones_raw]

            # Try to find a suitable zone attribute for "Name" display
            possible_attributes = ["Code", "Name", "DescriptiveName", "UserDefined1", "UserDefined2"]
            zone_names = None
            for attr in possible_attributes:
                try:
                    zone_names = Visum.Net.Zones.GetMultiAttValues(attr)
                    if any(zone[1] for zone in zone_names):
                        print(f"Using attribute '{attr}' for zone names.")
                        break
                except Exception as e:
                    print(f"Error retrieving attribute {attr}: {e}")
            
            # Fallback if nothing found
            if not zone_names:
                zone_names = [(z[0], z[0]) for z in zone_numbers]

            # Corrected dictionary mapping No -> Code/Name
            zone_number_mapping = {z[0]: z[1] for z in Visum.Net.Zones.GetMultiAttValues("No")}
            #zone_name_dict = {
            #    zone_number_mapping.get(z[0], z[0]): str(z[1]) for z in zone_names
            #}
            zone_name_dict = {
                zone_number_mapping.get(z[0], z[0]): int(z[1]) if str(z[1]).isdigit() else z[1] for z in zone_names
            }

            # Build matrix data
            data = []
            row_id = 1
            for origin in zone_numbers:
                for destination in zone_numbers:
                    try:
                        value = matrix.GetValue(origin, destination)
                    except Exception as e:
                        print(f"Value error for {origin}-{destination}: {e}")
                        value = 0
                    data.append([
                        row_id,
                        origin,
                        zone_name_dict.get(origin, origin),
                        destination,
                        zone_name_dict.get(destination, destination),
                        float(value) if value is not None else 0
                    ])
                    row_id += 1
            '''
            # Create DataFrame
            df = pd.DataFrame(data, columns=[
                "841", "From", "Name", "To", "Name", f"No. {matrix_id}"
            ])
            '''
            df = pd.DataFrame(data, columns=[
                "841", "From", "Name1", "To", "Name2", f"No. {matrix_id}"
            ])

            df[["841", "From", "To"]] = df[["841", "From", "To"]].astype(int)

            # Save
            output_file = filedialog.asksaveasfilename(
                title="Save Excel File",
                defaultextension=".xlsx",
                filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
            )
            if output_file:
                df.to_excel(output_file, index=False, sheet_name="OD Matrix", engine='openpyxl')
                
                
                #Visum.Net.Matrices.RemoveAll()
                '''
                Visum.SaveVersion(file_path)
                messagebox.showinfo("Success", 
                    f"OD matrix with {len(data)} rows exported to {output_file}\n"
                    f"Matrix {matrix_id} has been deleted from the VISUM network.")
                '''
                messagebox.showinfo("Success", 
                    f"OD matrix with {len(data)} rows exported to {output_file}\n"
                    f"Matrix {matrix_id} remains saved in the VISUM network.")


        except Exception as e:
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")
            print(f"Detailed error: {e}")
        finally:
            if 'Visum' in locals():
                Visum = None

if __name__ == "__main__":
    root = tk.Tk()
    app = VISUMMatrixTool(root)
    root.mainloop()

#NOTEE
#take visum file from github but remove actiive procedures and remove passenger and bus matrices and 11-new matrix 

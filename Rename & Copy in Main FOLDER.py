import os
import re
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.font import Font

class GreenFileOrganizer:
    def __init__(self, root):
        self.root = root
        self.root.title("Green File Organizer")
        self.root.geometry("850x700")
        self.root.resizable(False, False)
        
        # Green theme colors
        self.bg_color = "#f5f9f5"
        self.primary_color = "#2e7d32"
        self.secondary_color = "#81c784"
        self.accent_color = "#4caf50"
        self.text_color = "#1b5e20"
        self.light_color = "#e8f5e9"
        
        # Configure styles
        self.style = ttk.Style()
        self.style.theme_use('clam')
        
        # Background colors
        self.root.configure(bg=self.bg_color)
        self.style.configure('TFrame', background=self.bg_color)
        self.style.configure('TLabel', background=self.bg_color, foreground=self.text_color, font=('Segoe UI', 10))
        self.style.configure('TButton', font=('Segoe UI', 10), background=self.secondary_color)
        self.style.configure('Header.TLabel', font=('Segoe UI', 16, 'bold'), foreground=self.primary_color)
        self.style.configure('TNotebook', background=self.bg_color)
        self.style.configure('TNotebook.Tab', background=self.light_color, foreground=self.text_color)
        self.style.map('TNotebook.Tab', background=[('selected', self.secondary_color)])
        self.style.configure('TLabelframe', background=self.bg_color, foreground=self.text_color)
        self.style.configure('TLabelframe.Label', background=self.bg_color, foreground=self.primary_color)
        
        # Create main container
        self.main_frame = ttk.Frame(root, padding="20")
        self.main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Header with green theme
        self.header_frame = ttk.Frame(self.main_frame)
        self.header_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.header = ttk.Label(
            self.header_frame, 
            text="FILE ORGANIZER", 
            style='Header.TLabel'
        )
        self.header.pack(side=tk.LEFT)
        
        # Add a decorative leaf icon (using text as icon)
        self.icon_label = tk.Label(
            self.header_frame, 
            text="🕋", 
            font=('Segoe UI', 37), 
            bg=self.bg_color, 
            fg=self.primary_color
        )
        self.icon_label.pack(side=tk.RIGHT, padx=10)
        
        # Description
        desc = ttk.Label(
            self.main_frame,
            text="Organize your iteration files with this eco-friendly tool\n"
                 "Files will be renamed consistently and copied to a main folder",
            justify=tk.CENTER
        )
        desc.pack(pady=(0, 20))
        
        # Create notebook with green theme
        self.notebook = ttk.Notebook(self.main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # Source Folders Tab
        self.source_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.source_tab, text="Source Folders")
        
        # Main Folder Tab
        self.main_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.main_tab, text="Destination")
        
        # Create source folder entries with green accents
        self.folder_entries = []
        folder_labels = [
            ("Lines One Bus", "lines of iteration {} one bus"),
            ("Lines 1st Bus", "lines of iteration {} 1st bus"),
            ("Link Runtime One Bus", "link runtime one bus iteration {}"),
            ("Operational Plan", "operational plan iteration {}"),
            ("Networks One Bus", "visum data iteration {} one bus"),
            ("Networks 1st Bus", "visum data iteration {} 1st bus")
        ]
        
        for i, (label_text, pattern) in enumerate(folder_labels):
            frame = ttk.Frame(self.source_tab)
            frame.pack(fill=tk.X, padx=5, pady=8)
            
            label = ttk.Label(frame, text=f"{label_text}:", width=20, anchor=tk.W)
            label.pack(side=tk.LEFT)
            
            entry = ttk.Entry(frame, width=50)
            entry.pack(side=tk.LEFT, padx=5)
            
            browse_btn = ttk.Button(
                frame, 
                text="Browse", 
                command=lambda e=entry: self.browse_folder(e),
                width=10
            )
            browse_btn.pack(side=tk.LEFT)
            
            self.folder_entries.append((entry, pattern))
        
        # Main folder section with green accent
        main_frame = ttk.Frame(self.main_tab)
        main_frame.pack(fill=tk.X, padx=5, pady=20)
        
        ttk.Label(main_frame, text="Main Destination Folder:").pack(side=tk.LEFT)
        
        self.main_folder_entry = ttk.Entry(main_frame, width=50)
        self.main_folder_entry.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(
            main_frame, 
            text="Browse", 
            command=lambda: self.browse_folder(self.main_folder_entry),
            width=10
        ).pack(side=tk.LEFT)
        
        # Preview area with light green background
        self.preview_frame = ttk.LabelFrame(
            self.main_tab, 
            text="Naming Convention Preview",
            padding=10
        )
        self.preview_frame.pack(fill=tk.BOTH, padx=5, pady=10, expand=True)
        
        self.preview_text = tk.Text(
            self.preview_frame, 
            height=8, 
            wrap=tk.WORD,
            bg=self.light_color,
            fg=self.text_color,
            relief=tk.FLAT,
            font=('Segoe UI', 9)
        )
        self.preview_text.pack(fill=tk.BOTH, expand=True)
        
        example = """Example transformations:


Files will be organized in subfolders like:
📁 Main Destination Folder
  └── 📁 iteration_1
      ├── 📄 lines of iteration 1 one bus.xlsx
      └── 📁 visum data iteration 1 one bus
"""
        self.preview_text.insert(tk.END, example)
        self.preview_text.config(state=tk.DISABLED)
        
        # Action buttons with green theme
        btn_frame = ttk.Frame(self.main_frame)
        btn_frame.pack(pady=20)
        
        self.style.configure('Accent.TButton', 
                          foreground='white', 
                          background=self.accent_color,
                          font=('Segoe UI', 10, 'bold'))
        
        self.process_btn = ttk.Button(
            btn_frame, 
            text="🌱 Process Files", 
            command=self.rename_and_copy,
            style='Accent.TButton',
            width=15
        )
        self.process_btn.pack(side=tk.LEFT, padx=10)
        
        ttk.Button(
            btn_frame, 
            text="Exit", 
            command=root.quit,
            width=10
        ).pack(side=tk.LEFT)
        
        # Status bar
        self.status_bar = ttk.Label(
            self.main_frame, 
            text="Ready", 
            relief=tk.SUNKEN,
            anchor=tk.W,
            font=('Segoe UI', 9),
            foreground=self.text_color
        )
        self.status_bar.pack(fill=tk.X, pady=(10, 0))
    
    def browse_folder(self, entry):
        folder = filedialog.askdirectory()
        if folder:
            entry.delete(0, tk.END)
            entry.insert(0, folder)
            self.status_bar.config(text=f"Selected folder: {folder}")
    
    def copy_to_main(self, main_folder, source_path, iteration_num):
        iteration_folder = os.path.join(main_folder, f"iteration_{iteration_num}")
        os.makedirs(iteration_folder, exist_ok=True)
        
        if os.path.isfile(source_path):
            target_path = os.path.join(iteration_folder, os.path.basename(source_path))
            shutil.copy2(source_path, target_path)
            print(f"Copied file {source_path} → {target_path}")
        elif os.path.isdir(source_path):
            target_folder = os.path.join(iteration_folder, os.path.basename(source_path))
            if os.path.exists(target_folder):
                shutil.rmtree(target_folder) 
            shutil.copytree(source_path, target_folder)
            print(f"Copied folder {source_path} → {target_folder}")
    
    def rename_and_copy(self):
        main_folder = self.main_folder_entry.get().strip()
        if not main_folder:
            messagebox.showwarning("No folder", "Please select a Main Destination folder.")
            return
        
        success_count = 0
        error_messages = []
        
        for entry, base_name in self.folder_entries:
            folder = entry.get().strip()
            if not folder or not os.path.isdir(folder):
                continue
            
            try:
                for item in os.listdir(folder):
                    old_path = os.path.join(folder, item)
                    
                    if os.path.isfile(old_path):
                        match = re.search(r'iteration[_ ]?(\d+)', item, re.IGNORECASE)
                        if match:
                            iteration_num = match.group(1)
                            name, ext = os.path.splitext(item)
                            new_name = f"{base_name.format(iteration_num)}{ext}"
                            new_path = os.path.join(folder, new_name)
                            os.rename(old_path, new_path)
                            self.copy_to_main(main_folder, new_path, iteration_num)
                            success_count += 1
                    
                    elif os.path.isdir(old_path):
                        match = re.search(r'iteration[_ ]?(\d+)', item, re.IGNORECASE)
                        if match:
                            iteration_num = match.group(1)
                            new_name = f"{base_name.format(iteration_num)}"
                            new_path = os.path.join(folder, new_name)
                            os.rename(old_path, new_path)
                            self.copy_to_main(main_folder, new_path, iteration_num)
                            success_count += 1
            except Exception as e:
                error_messages.append(f"Error processing {folder}: {str(e)}")
        
        if error_messages:
            messagebox.showerror(
                "Errors Occurred", 
                f"Processed {success_count} items successfully.\n\n" +
                "Errors:\n" + "\n".join(error_messages)
            )
            self.status_bar.config(text=f"Completed with {len(error_messages)} errors", foreground='red')
        else:
            messagebox.showinfo(
                "Success", 
                f"Successfully processed {success_count} items.\n"
                "All files and folders organized in the destination."
            )
            self.status_bar.config(text="Operation completed successfully!", foreground=self.primary_color)

if __name__ == "__main__":
    root = tk.Tk()
    app = GreenFileOrganizer(root)
    root.mainloop()
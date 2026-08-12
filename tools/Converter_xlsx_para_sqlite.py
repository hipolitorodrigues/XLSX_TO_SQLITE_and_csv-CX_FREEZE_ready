import os
import sys
import csv
import sqlite3
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd

class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("XLSX to SQLite Converter")
        self.root.geometry("620x460")
        self.root.minsize(580, 400)
        
        # Color Palette - Sleek Modern Dark/Blue Theme
        self.bg_color = "#121824"        # Dark background
        self.card_bg = "#1e293b"         # Container background
        self.text_color = "#f8fafc"      # Near white text
        self.text_muted = "#94a3b8"     # Muted text
        self.primary_color = "#3b82f6"   # Electric Blue
        self.primary_hover = "#2563eb"   # Darker Blue
        self.success_color = "#10b981"   # Mint green
        self.border_color = "#334155"    # Subtle border
        
        self.root.configure(bg=self.bg_color)
        
        # Configure Grid
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        # State Variables
        self.selected_dir = tk.StringVar(value=os.getcwd().replace("\\", "/"))
        self.db_name = tk.StringVar(value="projeto_convertido.db")
        
        # Main Frame with padding
        self.main_frame = tk.Frame(self.root, bg=self.bg_color, padx=20, pady=20)
        self.main_frame.grid(row=0, column=0, sticky="nsew")
        self.main_frame.columnconfigure(0, weight=1)
        self.main_frame.rowconfigure(2, weight=1) # Log area takes remaining space
        
        # Header / Title Bar
        self.create_header()
        
        # Directory and DB Selection Card
        self.create_config_card()
        
        # Log / Action Area
        self.create_log_area()
        
        # Status Bar
        self.create_status_bar()
        
        # Initial scan
        self.scan_directory()

    def create_header(self):
        header_frame = tk.Frame(self.main_frame, bg=self.bg_color)
        header_frame.grid(row=0, column=0, sticky="ew", pady=(0, 15))
        header_frame.columnconfigure(1, weight=1)
        
        # Dynamic Canvas Icon (drawn from SVG recovery-convert-svgrepo-com-4.svg paths)
        self.icon_canvas = tk.Canvas(header_frame, width=48, height=48, bg=self.bg_color, highlightthickness=0)
        self.icon_canvas.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.draw_cube_icon()
        
        # Title and Description
        text_frame = tk.Frame(header_frame, bg=self.bg_color)
        text_frame.grid(row=0, column=1, sticky="w")
        
        title_label = tk.Label(
            text_frame, 
            text="XLSX to SQLite Converter", 
            font=("Segoe UI", 16, "bold"), 
            fg=self.text_color, 
            bg=self.bg_color
        )
        title_label.grid(row=0, column=0, sticky="w")
        
        subtitle_label = tk.Label(
            text_frame, 
            text="Convert Excel spreadsheets (XLSX > CSV > SQLite) in a database automatically.", 
            font=("Segoe UI", 9), 
            fg=self.text_muted, 
            bg=self.bg_color
        )
        subtitle_label.grid(row=1, column=0, sticky="w")

    def draw_cube_icon(self):
        svg_paths = [
            ('m 13.634094,21.754768 c -0.27,0 -0.52,-0.15 -0.65,-0.38 -0.13,-0.24 -0.13,-0.52 0.01,-0.76 l 1.05,-1.75 c 0.21,-0.36 0.68,-0.47 1.03,-0.26 0.36,0.21 0.47,0.67 0.26,1.03 l -0.27,0.45 c 2.76,-0.65 4.83,-3.13 4.83,-6.09 0,-0.41 0.34,-0.75 0.75,-0.75 0.41,0 0.75,0.34 0.75,0.75 -0.01,4.28 -3.49,7.76 -7.76,7.76 z', '#3b82f6'),
            ('m 3.2419146,10.867723 c -0.41,0 -0.75,-0.34 -0.75,-0.75 0,-4.2699998 3.48,-7.7499998 7.7500004,-7.7499998 0.27,0 0.52,0.15 0.65,0.38 0.13,0.24 0.13,0.52 -0.01,0.76 l -1.0500004,1.75 c -0.21,0.35 -0.67,0.47 -1.03,0.25 -0.35,-0.21 -0.47,-0.67 -0.25,-1.03 l 0.27,-0.45 c -2.77,0.65 -4.83,3.13 -4.83,6.0899998 0,0.41 -0.34,0.75 -0.75,0.75 z', '#3b82f6'),
            ('M14.8 12.6292V15.5692C14.8 18.0192 13.82 18.9992 11.37 18.9992H8.43C5.98 18.9992 5 18.0192 5 15.5692V12.6292C5 10.1792 5.98 9.19922 8.43 9.19922H11.37C13.82 9.19922 14.8 10.1792 14.8 12.6292Z', '#10b981'),
            ('M15.5709 5H12.6309C10.2209 5 9.24094 5.96 9.21094 8.32H11.3709C14.3109 8.32 15.6709 9.69 15.6709 12.62V14.78C18.0409 14.75 18.9909 13.77 18.9909 11.36V8.43C19.0009 5.98 18.0209 5 15.5709 5Z', '#ff2a2a')
        ]
        
        import re
        
        scale = 2.0
        for d, color in svg_paths:
            # Parse tokens: command character or coordinates
            tokens = re.findall(r'[MLHVCSQTAZmlhvcsqtaz]|[-+]?\d*\.\d+|[-+]?\d+', d)
            
            coords = []
            curr_cmd = None
            i = 0
            
            # Start position
            cx, cy = 0, 0
            
            while i < len(tokens):
                t = tokens[i]
                if t in 'MLHVCSQTAZmlhvcsqtaz':
                    curr_cmd = t
                    i += 1
                else:
                    pass
                
                if curr_cmd in ('M', 'm'):
                    x = float(tokens[i])
                    y = float(tokens[i+1])
                    i += 2
                    if curr_cmd == 'm':
                        cx += x
                        cy += y
                    else:
                        cx = x
                        cy = y
                    coords.append((cx * scale, cy * scale))
                elif curr_cmd in ('L', 'l'):
                    x = float(tokens[i])
                    y = float(tokens[i+1])
                    i += 2
                    if curr_cmd == 'l':
                        cx += x
                        cy += y
                    else:
                        cx = x
                        cy = y
                    coords.append((cx * scale, cy * scale))
                elif curr_cmd in ('C', 'c'):
                    x1 = float(tokens[i])
                    y1 = float(tokens[i+1])
                    x2 = float(tokens[i+2])
                    y2 = float(tokens[i+3])
                    x = float(tokens[i+4])
                    y = float(tokens[i+5])
                    i += 6
                    if curr_cmd == 'c':
                        cx += x
                        cy += y
                    else:
                        cx = x
                        cy = y
                    coords.append((cx * scale, cy * scale))
                elif curr_cmd in ('Z', 'z'):
                    if coords:
                        coords.append(coords[0])
                    break
                else:
                    i += 1
            
            if len(coords) > 1:
                if d.endswith('Z') or d.endswith('z'):
                    flat_coords = [val for p in coords for val in p]
                    self.icon_canvas.create_polygon(flat_coords, fill=color, outline="", width=0)
                else:
                    flat_coords = [val for p in coords for val in p]
                    self.icon_canvas.create_line(flat_coords, fill=color, width=2.5, smooth=True)

    def create_config_card(self):
        # Card container
        self.card = tk.Frame(
            self.main_frame, 
            bg=self.card_bg, 
            highlightbackground=self.border_color, 
            highlightthickness=1, 
            bd=0
        )
        self.card.grid(row=1, column=0, sticky="ew", pady=(0, 15))
        self.card.columnconfigure(0, weight=1)
        
        # Internal frame for spacing
        inner_card = tk.Frame(self.card, bg=self.card_bg, padx=15, pady=15)
        inner_card.grid(row=0, column=0, sticky="ew")
        inner_card.columnconfigure(0, weight=1)
        
        # Row 1: Target Directory
        dir_lbl = tk.Label(
            inner_card, 
            text="Target Directory", 
            font=("Segoe UI", 9, "bold"), 
            fg=self.text_color, 
            bg=self.card_bg
        )
        dir_lbl.grid(row=0, column=0, sticky="w", pady=(0, 4))
        
        row1_frame = tk.Frame(inner_card, bg=self.card_bg)
        row1_frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        row1_frame.columnconfigure(0, weight=1)
        
        self.path_entry = tk.Entry(
            row1_frame, 
            textvariable=self.selected_dir, 
            font=("Segoe UI", 10), 
            bg=self.bg_color, 
            fg=self.text_color, 
            insertbackground=self.text_color, 
            bd=1, 
            relief="flat",
            highlightbackground=self.border_color,
            highlightcolor=self.primary_color,
            highlightthickness=1
        )
        self.path_entry.grid(row=0, column=0, sticky="ew", ipady=5, padx=(0, 8))
        self.path_entry.bind("<Return>", lambda e: self.scan_directory())
        
        self.browse_btn = tk.Button(
            row1_frame, 
            text="Browse...", 
            font=("Segoe UI", 9, "bold"), 
            bg=self.border_color, 
            fg=self.text_color, 
            activebackground=self.primary_color, 
            activeforeground=self.text_color, 
            relief="flat", 
            bd=0, 
            cursor="hand2", 
            padx=12,
            command=self.browse_folder
        )
        self.browse_btn.grid(row=0, column=1, sticky="ns")
        self.browse_btn.bind("<Enter>", lambda e: self.browse_btn.configure(bg="#475569"))
        self.browse_btn.bind("<Leave>", lambda e: self.browse_btn.configure(bg=self.border_color))
        
        # Row 2: Database Name
        db_lbl = tk.Label(
            inner_card, 
            text="SQLite Database Filename", 
            font=("Segoe UI", 9, "bold"), 
            fg=self.text_color, 
            bg=self.card_bg
        )
        db_lbl.grid(row=2, column=0, sticky="w", pady=(0, 4))
        
        self.db_entry = tk.Entry(
            inner_card, 
            textvariable=self.db_name, 
            font=("Segoe UI", 10), 
            bg=self.bg_color, 
            fg=self.text_color, 
            insertbackground=self.text_color, 
            bd=1, 
            relief="flat",
            highlightbackground=self.border_color,
            highlightcolor=self.primary_color,
            highlightthickness=1
        )
        self.db_entry.grid(row=3, column=0, sticky="ew", ipady=5)

    def create_log_area(self):
        log_frame = tk.Frame(self.main_frame, bg=self.bg_color)
        log_frame.grid(row=2, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(1, weight=1)
        
        # Label & Scan status
        header_row = tk.Frame(log_frame, bg=self.bg_color)
        header_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        header_row.columnconfigure(1, weight=1)
        
        log_title = tk.Label(
            header_row, 
            text="Files & Process Log", 
            font=("Segoe UI", 9, "bold"), 
            fg=self.text_muted, 
            bg=self.bg_color
        )
        log_title.grid(row=0, column=0, sticky="w")
        
        self.files_found_lbl = tk.Label(
            header_row, 
            text="0 files detected", 
            font=("Segoe UI", 9, "italic"), 
            fg=self.primary_color, 
            bg=self.bg_color
        )
        self.files_found_lbl.grid(row=0, column=1, sticky="e")
        
        # Text Console box
        self.console = tk.Text(
            log_frame, 
            font=("Consolas", 9), 
            bg=self.card_bg, 
            fg="#e2e8f0", 
            insertbackground=self.text_color, 
            relief="flat", 
            bd=0, 
            highlightbackground=self.border_color, 
            highlightthickness=1, 
            wrap="word"
        )
        self.console.grid(row=1, column=0, sticky="nsew")
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.console.yview)
        scrollbar.grid(row=1, column=1, sticky="ns")
        self.console.configure(yscrollcommand=scrollbar.set)
        
        # Large Action Button
        self.action_btn = tk.Button(
            log_frame, 
            text="CONVERT XLSX TO SQLITE DATABASE", 
            font=("Segoe UI", 10, "bold"), 
            bg=self.primary_color, 
            fg=self.text_color, 
            activebackground=self.primary_hover, 
            activeforeground=self.text_color, 
            relief="flat", 
            bd=0, 
            cursor="hand2", 
            pady=10, 
            command=self.convert_files
        )
        self.action_btn.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        
        self.action_btn.bind("<Enter>", lambda e: self.action_btn.configure(bg=self.primary_hover))
        self.action_btn.bind("<Leave>", lambda e: self.action_btn.configure(bg=self.primary_color))

    def create_status_bar(self):
        self.status_lbl = tk.Label(
            self.main_frame, 
            text="Ready", 
            font=("Segoe UI", 8), 
            fg=self.text_muted, 
            bg=self.bg_color, 
            anchor="w"
        )
        self.status_lbl.grid(row=3, column=0, sticky="ew", pady=(10, 0))

    def browse_folder(self):
        folder = filedialog.askdirectory(initialdir=self.selected_dir.get())
        if folder:
            normalized = os.path.normpath(folder).replace("\\", "/")
            self.selected_dir.set(normalized)
            self.scan_directory()

    def log(self, message, tag=None):
        self.console.configure(state="normal")
        if tag:
            self.console.insert("end", message + "\n", tag)
        else:
            self.console.insert("end", message + "\n")
        self.console.see("end")
        self.console.configure(state="disabled")

    def clear_log(self):
        self.console.configure(state="normal")
        self.console.delete("1.0", "end")
        self.console.configure(state="disabled")
        
        self.console.tag_config("info", foreground="#94a3b8")
        self.console.tag_config("success", foreground="#10b981")
        self.console.tag_config("error", foreground="#f43f5e")
        self.console.tag_config("warning", foreground="#f59e0b")
        self.console.tag_config("file", foreground="#60a5fa", font=("Consolas", 9, "bold"))

    def scan_directory(self):
        self.clear_log()
        target = self.selected_dir.get().strip()
        if not target:
            self.log("[-] Target directory cannot be empty.", "error")
            self.files_found_lbl.configure(text="0 files detected", fg="#f43f5e")
            return
        
        if not os.path.isdir(target):
            self.log(f"[-] Directory does not exist: {target}", "error")
            self.files_found_lbl.configure(text="Invalid directory", fg="#f43f5e")
            return
            
        self.log(f"[i] Scanning directory: {target}", "info")
        
        try:
            files = os.listdir(target)
            xlsx_files = [f for f in files if f.lower().endswith(".xlsx") and not f.startswith("~$")]
            
            if xlsx_files:
                self.log(f"[+] Found {len(xlsx_files)} Excel file(s):", "success")
                for f in xlsx_files:
                    self.log(f"    • {f}", "file")
                self.files_found_lbl.configure(text=f"{len(xlsx_files)} Excel file(s) found", fg=self.primary_color)
                self.action_btn.configure(state="normal", bg=self.primary_color, text="CONVERT XLSX TO SQLITE DATABASE")
            else:
                self.log("[-] No .xlsx files found in this directory.", "warning")
                self.files_found_lbl.configure(text="0 files found", fg=self.text_muted)
                self.action_btn.configure(state="disabled", bg=self.border_color, text="NO FILES TO CONVERT")
        except Exception as e:
            self.log(f"[-] Error scanning directory: {str(e)}", "error")
            self.files_found_lbl.configure(text="Error occurred", fg="#f43f5e")

    def format_val(self, val):
        if pd.isna(val):
            return ''
        if type(val) is bool:
            return 'True' if val else 'False'
        if isinstance(val, (int, float)):
            if float(val).is_integer():
                return str(int(val))
            return str(val)
        return str(val)

    def convert_files(self):
        target = self.selected_dir.get().strip()
        db_filename = self.db_name.get().strip()
        
        if not os.path.isdir(target):
            messagebox.showerror("Error", "Selected path is not a valid directory.")
            return
            
        if not db_filename:
            messagebox.showerror("Error", "Please specify a valid database filename.")
            return
            
        if not db_filename.lower().endswith(('.db', '.sqlite', '.sqlite3')):
            db_filename += '.db'
            self.db_name.set(db_filename)
            
        try:
            files = os.listdir(target)
            xlsx_files = [f for f in files if f.lower().endswith(".xlsx") and not f.startswith("~$")]
        except Exception as e:
            messagebox.showerror("Error", f"Could not list directory: {e}")
            return
            
        if not xlsx_files:
            messagebox.showinfo("No Files", "No Excel files (.xlsx) found to convert.")
            return

        self.clear_log()
        self.log(f"[i] Starting conversion pipeline for {len(xlsx_files)} files...", "info")
        self.action_btn.configure(state="disabled", bg=self.border_color, text="PROCESSING...")
        self.status_lbl.configure(text="Running pipeline (XLSX > CSV > SQLite)...", fg=self.primary_color)
        
        self.root.update_idletasks()
        
        db_path = os.path.join(target, db_filename)
        
        # Keep track of only the CSVs generated in this run to safely delete them later
        created_csv_paths = []
        
        # Step 1 & 2: Pipeline
        try:
            # Create/connect to SQLite Database
            self.log(f"[i] Connecting to database: {db_filename}", "info")
            conn = sqlite3.connect(db_path)
            
            total_tables_created = 0
            
            for f in xlsx_files:
                file_path = os.path.join(target, f)
                base_name = os.path.splitext(f)[0]
                
                self.log(f"\n[i] Step 1/3: Reading and exporting to CSV: {f}", "info")
                self.root.update_idletasks()
                
                # Read sheets
                sheets_dict = pd.read_excel(file_path, sheet_name=None)
                sheet_names = list(sheets_dict.keys())
                has_multiple_sheets = len(sheet_names) > 1
                
                for sheet in sheet_names:
                    df = sheets_dict[sheet]
                    df_formatted = df.map(self.format_val)
                    
                    if has_multiple_sheets:
                        csv_name = f"{base_name}_{sheet}.csv"
                        table_name = f"{base_name}_{sheet}"
                    else:
                        csv_name = f"{base_name}.csv"
                        table_name = base_name
                        
                    csv_path = os.path.join(target, csv_name)
                    
                    # Save to CSV
                    df_formatted.to_csv(
                        csv_path, 
                        index=False, 
                        quoting=csv.QUOTE_ALL, 
                        encoding="utf-8", 
                        lineterminator="\r\n"
                    )
                    created_csv_paths.append(csv_path)
                    self.log(f"   [+] Exported temporary CSV: {csv_name}", "success")
                    
                    # Step 2/3: Add to SQLite
                    self.log(f"   [i] Step 2/3: Loading {csv_name} into SQLite table '{table_name}'", "info")
                    self.root.update_idletasks()
                    
                    # Read the CSV back with pandas (which reads it fully typed) and push it to SQLite
                    df_csv = pd.read_csv(csv_path)
                    df_csv.to_sql(table_name, conn, if_exists="replace", index=False)
                    
                    self.log(f"   [+] Table '{table_name}' successfully added.", "success")
                    total_tables_created += 1
                    self.root.update_idletasks()
                    
            # Close SQLite connection to unlock files
            conn.close()
            
            # Step 3/3: Cleanup temporary CSVs
            self.log(f"\n[i] Step 3/3: Cleaning up {len(created_csv_paths)} temporary CSV files...", "info")
            self.root.update_idletasks()
            
            deleted_count = 0
            for csv_path in created_csv_paths:
                if os.path.exists(csv_path):
                    try:
                        os.remove(csv_path)
                        deleted_count += 1
                    except Exception as err:
                        self.log(f"   [-] Failed to delete {os.path.basename(csv_path)}: {err}", "error")
            
            self.log(f"[+] Successfully deleted {deleted_count} temporary CSV(s).", "success")
            self.log(f"\n[+] Pipeline completed! Database '{db_filename}' created with {total_tables_created} tables.", "success")
            
            self.status_lbl.configure(text=f"Completed! {total_tables_created} tables added to {db_filename}.", fg=self.success_color)
            messagebox.showinfo("Success", f"Conversion completed successfully!\nDatabase '{db_filename}' created with {total_tables_created} tables.")
            
        except Exception as e:
            self.log(f"\n[-] Error in pipeline execution: {str(e)}", "error")
            self.status_lbl.configure(text="Pipeline failed.", fg="#f43f5e")
            messagebox.showerror("Error", f"Error in pipeline: {e}")
            
        # Rescan and re-enable button
        self.action_btn.configure(state="normal", bg=self.primary_color, text="CONVERT XLSX TO SQLITE DATABASE")

if __name__ == "__main__":
    root = tk.Tk()
    app = ConverterApp(root)
    root.mainloop()

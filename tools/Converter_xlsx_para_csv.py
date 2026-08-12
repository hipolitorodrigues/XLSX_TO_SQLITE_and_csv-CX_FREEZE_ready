import os
import sys
import csv
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd

class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("XLSX to CSV Converter")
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
        self.log_messages = []
        
        # Main Frame with padding
        self.main_frame = tk.Frame(self.root, bg=self.bg_color, padx=20, pady=20)
        self.main_frame.grid(row=0, column=0, sticky="nsew")
        self.main_frame.columnconfigure(0, weight=1)
        self.main_frame.rowconfigure(2, weight=1) # Log area takes remaining space
        
        # Header / Title Bar
        self.create_header()
        
        # Directory Selection Card
        self.create_dir_card()
        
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
        
        # Dynamic 3D Cube Canvas Icon (Replacement for SVG)
        self.icon_canvas = tk.Canvas(header_frame, width=48, height=48, bg=self.bg_color, highlightthickness=0)
        self.icon_canvas.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.draw_cube_icon()
        
        # Title and Description
        text_frame = tk.Frame(header_frame, bg=self.bg_color)
        text_frame.grid(row=0, column=1, sticky="w")
        
        title_label = tk.Label(
            text_frame, 
            text="XLSX to CSV Converter", 
            font=("Segoe UI", 16, "bold"), 
            fg=self.text_color, 
            bg=self.bg_color
        )
        title_label.grid(row=0, column=0, sticky="w")
        
        subtitle_label = tk.Label(
            text_frame, 
            text="Convert all Excel spreadsheets in a directory to CSV format instantly.", 
            font=("Segoe UI", 9), 
            fg=self.text_muted, 
            bg=self.bg_color
        )
        subtitle_label.grid(row=1, column=0, sticky="w")

    def draw_cube_icon(self):
        # We parse the actual SVG path commands and scale them to draw on the 48x48 canvas.
        # The SVG viewBox is 0 0 24 24, so we double the coordinates to fit in 48x48.
        svg_paths = [
            ('M10.6709 13.8499L7.53093 12.1599C7.20093 11.9799 6.80093 11.9799 6.47093 12.1599L3.33093 13.8499C3.10093 13.9699 2.96094 14.2199 2.96094 14.4899C2.96094 14.7599 3.10093 15.0099 3.33093 15.1299L6.47093 16.8199C6.64093 16.9099 6.82093 16.9499 7.00093 16.9499C7.18093 16.9499 7.36093 16.9099 7.53093 16.8199L10.6709 15.1299C10.9009 15.0099 11.0409 14.7599 11.0409 14.4899C11.0409 14.2199 10.8909 13.9799 10.6709 13.8499Z', '#3b82f6'),
            ('M5.95023 17.4099L3.03023 15.9499C2.81023 15.8399 2.55023 15.8499 2.33023 15.9799C2.12023 16.1099 1.99023 16.3399 1.99023 16.5899V19.3499C1.99023 19.8299 2.25022 20.2599 2.68022 20.4699L5.60023 21.9299C5.70023 21.9799 5.81023 22.0099 5.92023 22.0099C6.05023 22.0099 6.18023 21.9699 6.30023 21.8999C6.51023 21.7699 6.64023 21.5399 6.64023 21.2899V18.5299C6.65023 18.0499 6.38023 17.6199 5.95023 17.4099Z', '#2563eb'),
            ('M11.6596 15.9799C11.4496 15.8499 11.1896 15.8399 10.9596 15.9499L8.0396 17.4099C7.6096 17.6199 7.34961 18.0499 7.34961 18.5299V21.2899C7.34961 21.5399 7.47961 21.7699 7.68961 21.8999C7.80961 21.9699 7.93961 22.0099 8.06961 22.0099C8.17961 22.0099 8.2896 21.9799 8.3896 21.9299L11.3096 20.4699C11.7396 20.2599 11.9996 19.8299 11.9996 19.3499V16.5899C11.9996 16.3399 11.8696 16.1099 11.6596 15.9799Z', '#1d4ed8'),
            ('M20.6709 3.82989L17.5309 2.13988C17.2009 1.95988 16.8009 1.95988 16.4709 2.13988L13.3309 3.82989C13.1009 3.94989 12.9609 4.19984 12.9609 4.46984C12.9609 4.73984 13.1009 4.98985 13.3309 5.10985L16.4709 6.79986C16.6409 6.88986 16.8209 6.92986 17.0009 6.92986C17.1809 6.92986 17.3609 6.88986 17.5309 6.79986L20.6709 5.10985C20.9009 4.98985 21.0409 4.73984 21.0409 4.46984C21.0409 4.18984 20.8909 3.94989 20.6709 3.82989Z', '#60a5fa'),
            ('M15.9502 7.37987L13.0302 5.91985C12.8102 5.80985 12.5502 5.81988 12.3302 5.94988C12.1202 6.07988 11.9902 6.30987 11.9902 6.55987V9.31987C11.9902 9.79987 12.2502 10.2299 12.6802 10.4399L15.6002 11.8999C15.7002 11.9499 15.8102 11.9798 15.9202 11.9798C16.0502 11.9798 16.1802 11.9399 16.3002 11.8699C16.5102 11.7399 16.6402 11.5099 16.6402 11.2599V8.49987C16.6502 8.01987 16.3802 7.58987 15.9502 7.37987Z', '#3b82f6'),
            ('M21.6596 5.94988C21.4496 5.81988 21.1896 5.80985 20.9596 5.91985L18.0396 7.37987C17.6096 7.58987 17.3496 8.01987 17.3496 8.49987V11.2599C17.3496 11.5099 17.4796 11.7399 17.6896 11.8699C17.8096 11.9399 17.9396 11.9798 18.0696 11.9798C18.1796 11.9798 18.2896 11.9499 18.3896 11.8999L21.3096 10.4399C21.7396 10.2299 21.9996 9.79987 21.9996 9.31987V6.55987C21.9996 6.30987 21.8696 6.07988 21.6596 5.94988Z', '#1d4ed8'),
            ('m 2.0004525,9.7399913 c -0.41,0 -0.75,-0.34 -0.75,-0.75 0,-4.2699998 3.48,-7.7499998 7.75,-7.7499998 0.27,0 0.52,0.15 0.65,0.38 0.13,0.24 0.13,0.52 -0.01,0.76 l -1.05,1.75 c -0.21,0.35 -0.67,0.47 -1.03,0.25 -0.35,-0.21 -0.47,-0.67 -0.25,-1.03 l 0.27,-0.45 c -2.77,0.65 -4.83,3.13 -4.83,6.0899998 0,0.41 -0.34,0.75 -0.75,0.75 z', '#10b981'),
            ('m 14.996072,22.763138 c -0.27,0 -0.52,-0.15 -0.65,-0.38 -0.13,-0.24 -0.13,-0.52 0.01,-0.76 l 1.05,-1.75 c 0.21,-0.36 0.68,-0.47 1.03,-0.26 0.36,0.21 0.47,0.67 0.26,1.03 l -0.27,0.45 c 2.76,-0.65 4.83,-3.13 4.83,-6.09 0,-0.41 0.34,-0.75 0.75,-0.75 0.41,0 0.75,0.34 0.75,0.75 -0.01,4.28 -3.49,7.76 -7.76,7.76 z', '#10b981')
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
                    # if no command token, reuse the current one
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
                    # C/c has 6 values: x1 y1 x2 y2 x y. 
                    # For rendering simplified shapes on small icon, we can just draw line to the end point (x, y)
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
                    # close path
                    if coords:
                        coords.append(coords[0])
                    break
                else:
                    # Fallback for unrecognized tokens
                    i += 1
            
            if len(coords) > 1:
                # If path is closed (ends where it starts) and it's a cube face, fill it
                if d.endswith('Z') or d.endswith('z'):
                    flat_coords = [val for p in coords for val in p]
                    self.icon_canvas.create_polygon(flat_coords, fill=color, outline="", width=0)
                else:
                    # Draw as line path for loops/arrows
                    flat_coords = [val for p in coords for val in p]
                    self.icon_canvas.create_line(flat_coords, fill=color, width=2, smooth=True)

    def create_dir_card(self):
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
        
        # Label
        dir_lbl = tk.Label(
            inner_card, 
            text="Target Directory", 
            font=("Segoe UI", 9, "bold"), 
            fg=self.text_color, 
            bg=self.card_bg
        )
        dir_lbl.grid(row=0, column=0, sticky="w", pady=(0, 6))
        
        # Entry + Button row
        row_frame = tk.Frame(inner_card, bg=self.card_bg)
        row_frame.grid(row=1, column=0, sticky="ew")
        row_frame.columnconfigure(0, weight=1)
        
        # Path Entry field
        self.path_entry = tk.Entry(
            row_frame, 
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
        
        # Browse Button
        self.browse_btn = tk.Button(
            row_frame, 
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
        
        # Bind hover effects on browse button
        self.browse_btn.bind("<Enter>", lambda e: self.browse_btn.configure(bg="#475569"))
        self.browse_btn.bind("<Leave>", lambda e: self.browse_btn.configure(bg=self.border_color))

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
            text="CONVERT FILES TO CSV", 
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
        
        # Action button hover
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
            # Normalize to use forward slashes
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
        
        # Define tags for styled output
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
                self.action_btn.configure(state="normal", bg=self.primary_color, text="CONVERT FILES TO CSV")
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
            # convert floats which are whole numbers (e.g. 1.0) into pure integers
            if float(val).is_integer():
                return str(int(val))
            return str(val)
        return str(val)

    def convert_files(self):
        target = self.selected_dir.get().strip()
        if not os.path.isdir(target):
            messagebox.showerror("Error", "Selected path is not a valid directory.")
            return
            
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
        self.log(f"[i] Starting conversion of {len(xlsx_files)} file(s)...", "info")
        self.action_btn.configure(state="disabled", bg=self.border_color, text="CONVERTING...")
        self.status_lbl.configure(text="Processing conversions, please wait...", fg=self.primary_color)
        
        # Process asynchronously / update UI step by step
        self.root.update_idletasks()
        
        success_count = 0
        total_sheets_converted = 0
        
        for f in xlsx_files:
            file_path = os.path.join(target, f)
            base_name = os.path.splitext(f)[0]
            
            self.log(f"\n[i] Reading: {f}", "info")
            self.root.update_idletasks()
            
            try:
                # read_excel with sheet_name=None returns a dict of dataframes (one per sheet)
                sheets_dict = pd.read_excel(file_path, sheet_name=None)
                sheet_names = list(sheets_dict.keys())
                
                has_multiple_sheets = len(sheet_names) > 1
                
                for sheet in sheet_names:
                    df = sheets_dict[sheet]
                    
                    # Convert values using the strict custom formatting to match requirements
                    df_formatted = df.map(self.format_val)
                    
                    # Determine target output CSV path
                    if has_multiple_sheets:
                        # Se houver mais de uma sheet, o sistema converte todas concatenando o nome da sheet
                        csv_name = f"{base_name}_{sheet}.csv"
                        self.log(f"   -> Sheet '{sheet}' will be saved as {csv_name}", "info")
                    else:
                        csv_name = f"{base_name}.csv"
                        
                    csv_path = os.path.join(target, csv_name)
                    
                    # Save to CSV with quotes around all values
                    df_formatted.to_csv(
                        csv_path, 
                        index=False, 
                        quoting=csv.QUOTE_ALL, 
                        encoding="utf-8", 
                        lineterminator="\r\n"
                    )
                    
                    self.log(f"   [+] Saved: {csv_name}", "success")
                    total_sheets_converted += 1
                    self.root.update_idletasks()
                
                success_count += 1
                
            except Exception as e:
                self.log(f"   [-] Failed to convert {f}: {str(e)}", "error")
                self.root.update_idletasks()
        
        self.log(f"\n[+] Conversion finished! Successfully processed {success_count}/{len(xlsx_files)} files.", "success")
        self.log(f"[+] Total CSV files generated: {total_sheets_converted}", "success")
        
        self.status_lbl.configure(text=f"Completed! {total_sheets_converted} CSV files generated.", fg=self.success_color)
        self.action_btn.configure(state="normal", bg=self.primary_color, text="CONVERT FILES TO CSV")
        
        # Auto-rescan to update visual feedback
        self.files_found_lbl.configure(text=f"{len(xlsx_files)} Excel file(s) found", fg=self.primary_color)
        messagebox.showinfo("Success", f"Conversion completed successfully!\nGenerated {total_sheets_converted} CSV files.")

if __name__ == "__main__":
    root = tk.Tk()
    
    # Try to set app icon from SVG if available (can be supported in modern systems via specific methods,
    # but we also have the custom drawn 3D cube in the UI header itself)
    # Windows taskbar icon standard fallback:
    try:
        # If we had a .ico file we could load it. Without external tools we rely on the vector 3D cube header drawing.
        pass
    except Exception:
        pass
        
    app = ConverterApp(root)
    root.mainloop()

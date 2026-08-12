import os
import sys
import subprocess
import tkinter as tk
from tkinter import messagebox

class LauncherApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Planilhas & Dados - Suite de Ferramentas")
        self.root.geometry("520x460")
        self.root.minsize(480, 420)
        
        # Color Palette - Sleek Modern Dark/Blue Theme
        self.bg_color = "#121824"        # Dark background
        self.card_bg = "#1e293b"         # Container background
        self.text_color = "#f8fafc"      # Near white text
        self.text_muted = "#94a3b8"     # Muted text
        self.primary_color = "#3b82f6"   # Electric Blue
        self.border_color = "#334155"    # Subtle border
        
        self.root.configure(bg=self.bg_color)
        
        # Grid Configuration
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        # Main Container
        self.main_frame = tk.Frame(self.root, bg=self.bg_color, padx=25, pady=25)
        self.main_frame.grid(row=0, column=0, sticky="nsew")
        self.main_frame.columnconfigure(0, weight=1)
        
        self.create_header()
        self.create_buttons()
        self.create_footer()

    def create_header(self):
        header_frame = tk.Frame(self.main_frame, bg=self.bg_color)
        header_frame.grid(row=0, column=0, sticky="ew", pady=(0, 25))
        header_frame.columnconfigure(1, weight=1)
        
        # Header Icon - Dynamic 3D Cube representation
        self.icon_canvas = tk.Canvas(header_frame, width=48, height=48, bg=self.bg_color, highlightthickness=0)
        self.icon_canvas.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.draw_logo()
        
        text_frame = tk.Frame(header_frame, bg=self.bg_color)
        text_frame.grid(row=0, column=1, sticky="w")
        
        title_lbl = tk.Label(
            text_frame, 
            text="Planilhas & Dados", 
            font=("Segoe UI", 18, "bold"), 
            fg=self.text_color, 
            bg=self.bg_color
        )
        title_lbl.grid(row=0, column=0, sticky="w")
        
        subtitle_lbl = tk.Label(
            text_frame, 
            text="Suite portátil de utilitários para conversão e processamento.", 
            font=("Segoe UI", 9), 
            fg=self.text_muted, 
            bg=self.bg_color
        )
        subtitle_lbl.grid(row=1, column=0, sticky="w")

    def draw_logo(self):
        # Isometric logo for launcher (electric cyan/blue)
        c_x, c_y = 24, 24
        r = 16
        p_top = (c_x, c_y - r)
        p_bottom = (c_x, c_y + r)
        p_left = (c_x - r * 0.866, c_y - r * 0.5)
        p_right = (c_x + r * 0.866, c_y - r * 0.5)
        p_left_bottom = (c_x - r * 0.866, c_y + r * 0.5)
        p_right_bottom = (c_x + r * 0.866, c_y + r * 0.5)
        p_center = (c_x, c_y)
        
        self.icon_canvas.create_polygon(p_top[0], p_top[1], p_right[0], p_right[1], p_center[0], p_center[1], p_left[0], p_left[1], fill="#60a5fa", outline="")
        self.icon_canvas.create_polygon(p_left[0], p_left[1], p_center[0], p_center[1], p_bottom[0], p_bottom[1], p_left_bottom[0], p_left_bottom[1], fill="#3b82f6", outline="")
        self.icon_canvas.create_polygon(p_center[0], p_center[1], p_right[0], p_right[1], p_right_bottom[0], p_right_bottom[1], p_bottom[0], p_bottom[1], fill="#1d4ed8", outline="")

    def create_buttons(self):
        # Container frame for buttons
        buttons_frame = tk.Frame(self.main_frame, bg=self.bg_color)
        buttons_frame.grid(row=1, column=0, sticky="ew", pady=(0, 20))
        buttons_frame.columnconfigure(0, weight=1)
        
        tools = [
            {
                "title": "1. Converter Excel (XLSX) para CSV",
                "desc": "Converte planilhas Excel em arquivos CSV com formatação estrita.",
                "script": "Converter_xlsx_para_csv.py",
                "btn_color": "#3b82f6",
                "hover_color": "#2563eb"
            },
            {
                "title": "2. Converter CSV para Excel (XLSX)",
                "desc": "Detecta codificações de CSVs e gera arquivos XLSX com aba padrão 'Sheet1'.",
                "script": "Converter_csv_para_xlsx.py",
                "btn_color": "#10b981",
                "hover_color": "#059669"
            },
            {
                "title": "3. Converter Excel (XLSX) para Banco SQLite",
                "desc": "Pipeline completo para criar um banco de dados SQLite a partir do Excel.",
                "script": "Converter_xlsx_para_sqlite.py",
                "btn_color": "#8b5cf6",
                "hover_color": "#7c3aed"
            }
        ]
        
        for idx, tool in enumerate(tools):
            card = tk.Frame(
                buttons_frame, 
                bg=self.card_bg, 
                highlightbackground=self.border_color, 
                highlightthickness=1, 
                bd=0
            )
            card.grid(row=idx, column=0, sticky="ew", pady=(0, 12))
            card.columnconfigure(0, weight=1)
            
            # Content padding
            pad_frame = tk.Frame(card, bg=self.card_bg, padx=15, pady=12)
            pad_frame.grid(row=0, column=0, sticky="ew")
            pad_frame.columnconfigure(0, weight=1)
            
            # Text layout
            lbl_title = tk.Label(
                pad_frame, 
                text=tool["title"], 
                font=("Segoe UI", 10, "bold"), 
                fg=self.text_color, 
                bg=self.card_bg
            )
            lbl_title.grid(row=0, column=0, sticky="w")
            
            lbl_desc = tk.Label(
                pad_frame, 
                text=tool["desc"], 
                font=("Segoe UI", 9), 
                fg=self.text_muted, 
                bg=self.card_bg
            )
            lbl_desc.grid(row=1, column=0, sticky="w", pady=(2, 0))
            
            # Launch Button
            btn = tk.Button(
                pad_frame, 
                text="ABRIR APLICATIVO", 
                font=("Segoe UI", 9, "bold"), 
                bg=tool["btn_color"], 
                fg=self.text_color, 
                activebackground=tool["hover_color"], 
                activeforeground=self.text_color, 
                relief="flat", 
                bd=0, 
                cursor="hand2", 
                padx=12, 
                pady=6,
                command=lambda s=tool["script"]: self.launch_script(s)
            )
            btn.grid(row=0, column=1, rowspan=2, padx=(10, 0), sticky="e")
            
            # Bind hover
            self.bind_btn_hover(btn, tool["btn_color"], tool["hover_color"])

    def bind_btn_hover(self, btn, normal_color, hover_color):
        btn.bind("<Enter>", lambda e: btn.configure(bg=hover_color))
        btn.bind("<Leave>", lambda e: btn.configure(bg=normal_color))

    def launch_script(self, script_name):
        # Verifica se a aplicação está rodando compilada (frozen) pelo cx_Freeze
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
            # No executável compilado, os executáveis das ferramentas estarão na mesma pasta
            exe_name = script_name.replace(".py", ".exe")
            exe_path = os.path.join(base_dir, exe_name)
            
            if not os.path.exists(exe_path):
                messagebox.showerror("Erro", f"O executável {exe_name} não foi encontrado!\nCaminho procurado: {exe_path}")
                return
            try:
                subprocess.Popen([exe_path], cwd=base_dir, creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == 'win32' else 0)
            except Exception as e:
                messagebox.showerror("Erro de Inicialização", f"Não foi possível abrir o aplicativo:\n{e}")
        else:
            # Modo de desenvolvimento (executa os scripts .py usando o Python do env01)
            base_dir = os.path.dirname(os.path.abspath(__file__))
            script_path = os.path.join(base_dir, "tools", script_name)
            if not os.path.exists(script_path):
                messagebox.showerror("Erro", f"O script {script_name} não foi encontrado na pasta 'tools'!")
                return
                
            python_exe = os.path.join(base_dir, "env01", "pythonw.exe")
            if not os.path.exists(python_exe):
                python_exe = os.path.join(base_dir, "env01", "Scripts", "pythonw.exe")
            if not os.path.exists(python_exe):
                python_exe = "pythonw"
                
            try:
                subprocess.Popen([python_exe, script_path], cwd=base_dir, creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == 'win32' else 0)
            except Exception as e:
                messagebox.showerror("Erro de Inicialização", f"Não foi possível abrir o aplicativo:\n{e}")

    def create_footer(self):
        footer_lbl = tk.Label(
            self.main_frame, 
            text="Versão 1.0.0 (Ambiente Portátil Autônomo) • by @hipolitorodrigues", 
            font=("Segoe UI", 8), 
            fg=self.text_muted, 
            bg=self.bg_color, 
            anchor="center"
        )
        footer_lbl.grid(row=2, column=0, sticky="ew", pady=(5, 0))

if __name__ == "__main__":
    root = tk.Tk()
    app = LauncherApp(root)
    root.mainloop()

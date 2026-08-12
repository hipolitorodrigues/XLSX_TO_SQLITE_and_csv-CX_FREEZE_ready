import sys
import os
from cx_Freeze import setup, Executable

# Atalho para omitir o terminal no Windows (gui)
base = None
if sys.platform == "win32":
    base = "gui"

# Configurações do Build
build_exe_options = {
    "packages": ["os", "sys", "tkinter", "pandas", "openpyxl"],
    "includes": [],
    "include_files": [
        ("assets", "assets"),  # Copia a pasta assets para o diretório de destino
    ],
    "excludes": [],
}

setup(
    name="Planilhas e Dados Suite",
    version="1.0",
    description="Suite de Conversao de Planilhas e Dados",
    options={"build_exe": build_exe_options},
    executables=[
        # 1. Painel Principal (Launcher)
        Executable("app.py", base=base, target_name="Planilhas_e_Dados.exe"),
        
        # 2. Ferramenta Excel para CSV
        Executable("tools/Converter_xlsx_para_csv.py", base=base, target_name="Converter_xlsx_para_csv.exe"),
        
        # 3. Ferramenta CSV para Excel
        Executable("tools/Converter_csv_para_xlsx.py", base=base, target_name="Converter_csv_para_xlsx.exe"),
        
        # 4. Ferramenta Excel para SQLite
        Executable("tools/Converter_xlsx_para_sqlite.py", base=base, target_name="Converter_xlsx_para_sqlite.exe"),
    ],
)

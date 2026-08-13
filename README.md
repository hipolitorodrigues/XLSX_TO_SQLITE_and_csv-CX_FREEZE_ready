# Spreadsheet & Data Toolkit (Portable with cx_Freeze)

This package contains an integrated suite of Python applications designed for fast, secure data file conversion.

![](assets/img/img001.png)

---

## 📁 File Structure

Maintain the folder structure as follows to ensure proper operation of the Main Panel and individual tools:

```text
Converter_Folder/
│
├── env01/                            # Python Virtual Environment folder
├── assets/                           # Interface icons and visual elements
│   ├── convert-3d-cube-svgrepo-com-1.svg
│   ├── recovery-convert-svgrepo-com-3.svg
│   └── recovery-convert-svgrepo-com-4.svg
│
├── app.py                            # Main Panel Source Code
├── setup.py                          # cx_Freeze build configuration script
├── portable_build_guide.md           # Instructions on how to compile the portable executable
├── requirements.txt                  # Project dependencies (pandas, openpyxl, etc.)
│
└── tools/                            # Individual conversion tools
    ├── Converter_xlsx_para_csv.py    # Converter: Excel to CSV
    ├── Converter_csv_para_xlsx.py    # Converter: CSV to Excel
    └── Converter_xlsx_para_sqlite.py # Converter: Excel to SQLite Database
```

---

## 📦 Building a Portable Version (Optional)

If you wish to compile the application suite into a standalone, portable Windows executable (`.exe`) that runs on computers without Python installed:

Refer to the local guide: **[portable_build_guide.md](portable_build_guide.md)**.


---

## ⚙️ Installation & Setup

To configure the virtual environment and install the required dependencies:

1. **Create the Virtual Environment:**
   ```bash
   python -m venv env01
   ```

2. **Activate the Environment and Install Dependencies:**
   * On Windows:
     ```bash
     env01\Scripts\activate
     python -m pip install -r requirements.txt
     ```
   * Alternatively, install the main packages directly:
     ```bash
     python -m pip install pandas openpyxl
     ```

---

## 🚀 How to Run the Application

Once the dependencies are installed, you can launch the main panel using Python:

```bash
python app.py
```

This opens the integrated dashboard interface where you can start any of the three tools by clicking **`ABRIR APLICATIVO`**.

---

## 🛠️ How to Use the Interface

All interfaces operate similarly and intuitively:

1. **Select the folder:** 
   - Upon startup, tools automatically point to the folder where they are saved.
   - To select another folder with files, click the **`Browse...`** button and choose your desired directory.
2. **Specific Settings:**
   - For the SQLite converter, you can also specify the final database file name in the text field (e.g., `mydb.db`).
3. **Automatic Scan:**
   - The application lists all compatible files found in the selected folder on screen.
4. **Conversion:**
   - Click the blue action button at the bottom of the window to start batch conversion.
   - Newly converted files are instantly generated in the same folder as the original files.

---

## 💡 Operational Details

### 📄 Excel to CSV Converter
* **Multiple Sheets:** If an Excel file contains more than one worksheet, the tool saves each as a separate CSV file named `FileName_SheetName.csv`.
* **Formatting:** All fields in the output CSV are enclosed in double quotes, preserving text formatting and special characters.

### 📊 CSV to Excel (XLSX) Converter
* **Encoding Intelligence:** Automatically detects CSV file encoding (such as UTF-8, Latin-1, CP1252, etc.) and delimiter character, allowing import of any valid CSV format.
* **Single Sheet Output:** Every converted file generates an Excel file with a single sheet, which is always named exactly **`Sheet1`**.

### 🗄️ Excel to SQLite Converter
* **Integrated Pipeline (XLSX > CSV > SQLite):** The app runs the same strict formatting routine as the XLSX to CSV converter, saving data to temporary CSV files in the project folder.
* **Database Import:** Reads the newly created CSV files and inserts them as tables into the selected SQLite database. If the original spreadsheet has multiple worksheets, each sheet is mapped to a separate table in the database (e.g., `Dim_Client_data` and `Dim_Client_Sheet1`).
* **Safe Cleanup:** After importing tables, the application **deletes only the temporary CSV files generated during that execution**. No pre-existing CSV files in the user's folder will be deleted or modified.



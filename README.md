# Python Automation Tool for Excel & CSV Reporting

## 📌 Project Overview
A simple, resume-ready Python automation tool that reads Excel and CSV files, cleans the data (removes duplicates, handles missing values), generates summary reports, and exports formatted Excel/CSV files. 

This project demonstrates core Python skills suitable for automation roles: **Pandas for data manipulation, file handling, error handling, and reporting.**

## 🚀 Features
- **Multi-File Support**: Automatically reads all `.xlsx` and `.csv` files from an `input_files` folder.
- **Data Cleaning**: 
  - Removes duplicate rows.
  - Fills missing numeric values with `0`.
  - Fills missing text values with `'Unknown'`.
- **Reporting**: Generates a summary with record counts together with sums and averages for numeric columns.
- **Formatted Export**: Saves a clean CSV and a professional Excel report with bold headers and adjusted column widths.
- **Time-stamped Outputs**: Output files are saved with the current date and time to avoid overwriting.

## 📂 Project Structure
```
📂 python_automation/
├── 📂 input_files/          # Place your Excel/CSV files here
├── 📂 output_reports/       # Generated reports will appear here
├── main.py                 # The main automation script
└── README.md               # Project documentation
```

## 🛠️ Prerequisites
- Python 3.x installed
- Required libraries:
  - `pandas`
  - `openpyxl`

## ⚙️ How to Run
1. **Install Dependencies**:
   Open your command line / terminal and run:
   ```bash
   pip install pandas openpyxl
   ```

2. **Prepare Input Data**:
   Place your raw Excel (`.xlsx`) or CSV (`.csv`) files inside the `input_files` folder.
   
3. **Run the Script**:
   ```bash
   python main.py
   ```
   *(Note: Use `py main.py` or `python3 main.py` depending on your setup)*

4. **Check Results**:
   Go to the `output_reports` folder to see the cleaned data and summary reports.

## 💡 Code Highlights for Beginners
- **`try-except` blocks**: Used to prevent the program from crashing if a file is corrupted.
- **`os.listdir()`**: Loops through all files in a directory dynamically.
- **`df.drop_duplicates()`**: A Pandas one-liner to remove duplicate data.
- **`pd.ExcelWriter`**: Used to save multiple sheets (Cleaned Data + Summary) into a single Excel file.

## 📝 Author
[Your Name] - Aspiring Python Developer

import pandas as pd
import os
from datetime import datetime
import smtplib
from email.message import EmailMessage

# ==========================================
# CONFIGURATION
# ==========================================
# Get the directory where the script is running
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_FOLDER = os.path.join(BASE_DIR, 'input_files')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'output_reports')

# Email Settings (Update these to test email sending)
EMAIL_ENABLED = False  # Set to True to enable email sending
EMAIL_SENDER = "your_email@gmail.com"
EMAIL_PASSWORD = "your_app_password"  # Google App Password (not normal password)
EMAIL_RECEIVER = "boss_email@example.com"


def get_files(folder_path):
    """
    Get a list of all Excel and CSV files in the folder.
    """
    files = []
    if not os.path.exists(folder_path):
        print(f"Error: Folder '{folder_path}' does not exist.")
        return []
        
    for file in os.listdir(folder_path):
        if file.endswith('.xlsx') or file.endswith('.csv'):
            files.append(os.path.join(folder_path, file))
    return files

def read_data(file_path):
    """
    Read data from Excel or CSV file into a pandas DataFrame.
    """
    try:
        if file_path.endswith('.csv'):
            # Read CSV file
            df = pd.read_csv(file_path)
            print(f"-> Successfully read CSV file: {os.path.basename(file_path)}")
        elif file_path.endswith('.xlsx'):
            # Read Excel file
            df = pd.read_excel(file_path)
            print(f"-> Successfully read Excel file: {os.path.basename(file_path)}")
        else:
            return None
        return df
    except Exception as e:
        print(f"Error reading {file_path}: {e}")
        return None

def clean_data(df):
    """
    Clean the data: handle missing values and duplicates.
    """
    print("   [Processing] Cleaning data...")
    
    # 1. Remove duplicate rows
    initial_count = len(df)
    df = df.drop_duplicates()
    final_count = len(df)
    if initial_count > final_count:
        print(f"   -> Removed {initial_count - final_count} duplicate rows.")
    
    # 2. Handle missing values (Fill numeric with 0, text with 'Unknown')
    # detecting numeric columns
    numeric_cols = df.select_dtypes(include=['number']).columns
    # detecting object (text) columns
    text_cols = df.select_dtypes(include=['object']).columns

    # Fill missing numeric values with 0
    # Create a mapping for filling missing values to avoid SettingWithCopyWarning
    fill_values = {col: 0 for col in numeric_cols}
    # Add text columns to the mapping
    for col in text_cols:
        fill_values[col] = 'Unknown'
        
    df = df.fillna(value=fill_values)
    
    print("   -> Missing values handled (Numeric -> 0, Text -> 'Unknown').")
    
    return df

def generate_summary(df):
    """
    Generate a summary report of the data.
    """
    print("   [Processing] Generating summary...")
    
    summary_data = {
        'Metric': ['Total Records', 'Total Columns'],
        'Value': [len(df), len(df.columns)]
    }
    
    # Calculate sum and average for numeric columns
    numeric_cols = df.select_dtypes(include=['number']).columns
    
    for col in numeric_cols:
        col_sum = df[col].sum()
        col_avg = df[col].mean()
        summary_data['Metric'].append(f'Sum of {col}')
        summary_data['Value'].append(round(col_sum, 2))
        summary_data['Metric'].append(f'Average of {col}')
        summary_data['Value'].append(round(col_avg, 2))
        
    summary_df = pd.DataFrame(summary_data)
    return summary_df

def send_email(file_path):
    """
    Send the generated report via email using SMTP.
    """
    if not EMAIL_ENABLED:
        return

    print("   [Email] Sending report via email...")
    
    msg = EmailMessage()
    msg['Subject'] = f"Daily Automation Report - {datetime.now().strftime('%Y-%m-%d')}"
    msg['From'] = EMAIL_SENDER
    msg['To'] = EMAIL_RECEIVER
    msg.set_content("Hello,\n\nPlease find attached the daily automated data cleaning and summary report.\n\nBest regards,\nPython Automation Tool")

    # Attach the file
    try:
        with open(file_path, 'rb') as f:
            file_data = f.read()
            file_name = os.path.basename(file_path)
        
        msg.add_attachment(file_data, maintype='application', subtype='octet-stream', filename=file_name)
        
        # Send using Gmail SMTP (standard port 465 for SSL)
        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
            smtp.login(EMAIL_SENDER, EMAIL_PASSWORD)
            smtp.send_message(msg)
            
        print(f"   [Email] Successfully sent to {EMAIL_RECEIVER}")
        
    except Exception as e:
        print(f"   [Email Error] Failed to send email: {e}")

def save_report(cleaned_df, summary_df, original_filename):
    """
    Save the cleaned data and summary to Excel and CSV.
    """
    # Create a timestamp string (e.g., 2023-10-27_10-30-00)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    base_name = os.path.splitext(original_filename)[0]
    
    # Define output file names
    excel_output = os.path.join(OUTPUT_FOLDER, f"{base_name}_Report_{timestamp}.xlsx")
    csv_output = os.path.join(OUTPUT_FOLDER, f"{base_name}_Cleaned_{timestamp}.csv")
    
    try:
        # Save to CSV (Cleaned Data only)
        cleaned_df.to_csv(csv_output, index=False)
        print(f"   [Saved] CSV saved to: {csv_output}")
        
        # Save to Excel (Cleaned Data + Summary) with formatting
        with pd.ExcelWriter(excel_output, engine='openpyxl') as writer:
            # Write sheets
            cleaned_df.to_excel(writer, sheet_name='Cleaned Data', index=False)
            summary_df.to_excel(writer, sheet_name='Summary Report', index=False)
            
            # Access the workbook and sheets for formatting
            workbook = writer.book
            worksheet = writer.sheets['Summary Report']
            
            # Apply basic formatting: Adjust column width and bold headers
            for column in worksheet.columns:
                max_length = 0
                column = [cell for cell in column]
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(cell.value)
                    except Exception:
                        pass
                adjusted_width = (max_length + 2)
                worksheet.column_dimensions[column[0].column_letter].width = adjusted_width

            # ---------------------------------------------------------
            # NEW: Add a Bar Chart for visual summary
            # ---------------------------------------------------------
            try:
                from openpyxl.chart import BarChart, Reference
                
                # Check if we have data to chart
                if len(summary_df) > 0:
                    chart = BarChart()
                    chart.type = "col"
                    chart.style = 10
                    chart.title = "Data Summary"
                    chart.y_axis.title = "Count / Sum"
                    chart.x_axis.title = "Metric"
                    
                    data = Reference(worksheet, min_col=2, min_row=1, max_row=len(summary_df)+1)
                    cats = Reference(worksheet, min_col=1, min_row=2, max_row=len(summary_df)+1)
                    
                    chart.add_data(data, titles_from_data=True)
                    chart.set_categories(cats)
                    
                    worksheet.add_chart(chart, "D2")
                    print("   -> Added summary chart to Excel.")
            except Exception as chart_error:
                print(f"   -> Could not add chart: {chart_error}")
            
        print(f"   [Saved] Excel report saved to: {excel_output}")
        
        # SEND EMAIL
        if EMAIL_ENABLED:
            send_email(excel_output)
            
    except Exception as e:
        print(f"Error saving report: {e}")

def main():
    print("--- Python Automation Tool for Excel & CSV Reporting ---")
    
    # Ensure output folder exists
    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)
    
    # 1. Get files
    files = get_files(INPUT_FOLDER)
    
    if not files:
        print("No Excel or CSV files found in 'input_files' folder.")
        return

    print(f"Found {len(files)} file(s) to process.\n")
    
    # 2. Process each file
    for file_path in files:
        filename = os.path.basename(file_path)
        print(f"Processing: {filename}")
        
        # Read
        df = read_data(file_path)
        if df is not None:
            # Clean
            clean_df = clean_data(df)
            
            # Summarize
            summary_df = generate_summary(clean_df)
            
            # Save
            save_report(clean_df, summary_df, filename)
            print("-" * 30)
            
    print("\nAll files processed successfully!")
    print(f"Check the '{OUTPUT_FOLDER}' folder for results.")

if __name__ == "__main__":
    main()

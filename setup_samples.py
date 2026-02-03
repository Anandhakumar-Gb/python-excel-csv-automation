import pandas as pd
import os

# Create directory if it doesn't exist (just in case mkdir failed earlier)
if not os.path.exists('input_files'):
    os.makedirs('input_files')

data = {
    'Employee ID': [1, 2, 3, 4, 2, 5, 6],
    'Name': ['Alice', 'Bob', 'Charlie', 'David', 'Bob', 'Eve', None],
    'Department': ['HR', 'IT', 'Sales', 'IT', 'IT', 'Marketing', 'Sales'],
    'Salary': [50000, 60000, 55000, None, 60000, 65000, 52000],
    'Join Date': ['2020-01-15', '2019-05-20', '2021-03-10', '2019-11-05', '2019-05-20', '2022-01-01', '2021-08-15']
}

df = pd.DataFrame(data)

# Save to Excel
file_path = os.path.join('input_files', 'employee_data.xlsx')
df.to_excel(file_path, index=False)
print(f"Created {file_path}")

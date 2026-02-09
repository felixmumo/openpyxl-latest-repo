#create simple excel file using openpyxl
from openpyxl import Workbook
# Create a new workbook and select the active worksheet
wb = Workbook()
ws = wb.active
# Add some data to the worksheet
ws['A1'] = 'Name'   
ws['B1'] = 'Age'
ws['A2'] = 'Alice'  
ws['B2'] = 30
ws['A3'] = 'Bob'
ws['B3'] = 25
# Save the workbook to a file   
wb.save('simple_data.xlsx')
#display data from the excel file
from openpyxl import load_workbook
# Load the workbook and select the active worksheet
wb = load_workbook('simple_data.xlsx')
ws = wb.active
# Read and print the data from the worksheet
for row in ws.iter_rows(min_row=1, max_row=3, min_col=
1, max_col=2):
    for cell in row:
        print(cell.value, end=' ')
    print()
    #pie chart using matplotlib
import matplotlib.pyplot as plt
# Data for the pie chart
labels = ['Alice', 'Bob']
sizes = [30, 25]

# Create a pie chart
plt.figure(figsize=(6, 6))
plt.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=140)
plt.title('Age Distribution')
plt.axis('equal')  # Equal aspect ratio ensures that pie chart is circular
plt.show()

from openpyxl import load_workbook
import statistics
workbook = load_workbook("numbers2.xlsx")
sheet = workbook.active
data = []
for row in range(3, 55):
    value = sheet[f"E{row}"].value

    if isinstance(value, (int, float)):
        data.append(value)
if len(data) == 0:
    print("No numeric data found.")
else:
    print("Filtered data:", data)
    print("Mean:", statistics.mean(data))
    print("Median:", statistics.median(data))
    print("Standard Deviation:", statistics.stdev(data))

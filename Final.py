import csv
import pandas as pd
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.chart import PieChart, Reference

student_id = "jonalv9288"
current_date = "June 14, 2026"

CSV_PATH = r"C:\FinalExam\final.csv"
XLSX_PATH = r"C:\FinalExam\final.xlsx"

def askUser():
    total = 0
    for i in range(5):
        num = int(input("Please enter a number: "))
        total += num
    print(f"The sum for the numbers entered is: {total}")

def askIncome():
    with open(CSV_PATH, mode='a', newline='') as file:
        writer = csv.writer(file)
        for i in range(5):
            name = input("Please enter a name: ")
            income = int(input("Please enter their income: "))
            writer.writerow([name, income])
def excelPie():
    df = pd.read_csv(CSV_PATH, header=None, names=["Name", "Income"])
    df.to_excel(XLSX_PATH, index=False)
    wb = openpyxl.load_workbook(XLSX_PATH)
    ws = wb.active

    chart = PieChart()
    chart.title = f"{student_id} {current_date}"

    data = Reference(ws, min_col=2, min_row=1, max_row=10)
    labels = Reference(ws, min_col=1, min_row=2, max_row=10)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(labels)
    ws.add_chart(chart, "D2")
    wb.save(XLSX_PATH)

def verticalBar():
    df = pd.read_csv(CSV_PATH, header=None, names=["Name", "Income"])

    plt.figure(figsize=(8, 6))
    plt.bar(df["Name"], df["Income"], color='skyblue')
    plt.title(f"{student_id} {current_date}")
    plt.xlabel("Names")
    plt.ylabel("Annual Income")
    plt.xticks(rotation=45)
    plt.tight_layout()
    plt.show()

askUser()
askIncome()
excelPie()
verticalBar()

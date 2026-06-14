import datetime
import os
import csv
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference

menu_options = ["Input Data", "View Current Data", "Generate Report"]

ZOO_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ZooData.csv")


def convertData(data):
    return (data - 32) * (5 / 9)


def insertData(filepath, data):
    try:
        with open(filepath, "a") as file:
            file.write(data + "\n")
    except Exception as e:
        print("Error writing to file:", e)


def viewData(filepath):
    try:
        with open(filepath, "r") as file:
            print("The file", filepath)
            for line in file:
                print(line, end="")
    except Exception as e:
        print("Error reading file:", e)


def getInput():
    num_entries = int(input("How many entries are you inputting? "))

    for i in range(num_entries):
        date = input("Enter a date: ")
        temp_f = float(input("Enter the highest temp for the inputted date: "))

        temp_c = convertData(temp_f)
        data = str(date) + "," + str(temp_f) + "," + str(temp_c)

        try:
            insertData(ZOO_FILE, data)
            print("The following data was saved at " + str(datetime.datetime.now()) + ": " + data)
        except Exception as e:
            print("Error saving data:", e)


# createChart - creates an Excel spreadsheet with a chart from the CSV data
# arguments: filepath (str) - path to the CSV file, chart_type (str) - "bar" or "line"
# returns: nothing
def createChart(filepath, chart_type):
    print("Which data would you like to use for the chart?")
    print("1. Original temperature in Fahrenheit")
    print("2. Converted temperature in Celsius")
    data_choice = input("Enter 1 or 2: ")

    dates = []
    fahrenheit_vals = []
    celsius_vals = []

    try:
        with open(filepath, "r") as file:
            reader = csv.reader(file)
            for row in reader:
                if len(row) < 3:
                    continue
                dates.append(row[0])
                fahrenheit_vals.append(float(row[1]))
                celsius_vals.append(float(row[2]))
    except Exception as e:
        print("Error reading CSV:", e)
        return

    if data_choice == "1":
        values = fahrenheit_vals
        y_label = "Temperature (Fahrenheit)"
    else:
        values = celsius_vals
        y_label = "Temperature (Celsius)"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Zoo Data"

    ws.append(["Date", y_label])
    for i in range(len(dates)):
        ws.append([dates[i], values[i]])

    if chart_type == "bar":
        chart = BarChart()
    else:
        chart = LineChart()

    today = datetime.date.today().strftime("%m/%d/%Y")
    chart.title = "darhym6254 " + today
    chart.x_axis.title = "Date"
    chart.y_axis.title = y_label

    data_ref = Reference(ws, min_col=2, min_row=1, max_row=len(dates) + 1)
    cats = Reference(ws, min_col=1, min_row=2, max_row=len(dates) + 1)

    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)

    ws.add_chart(chart, "D2")

    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "final.xlsx")
    wb.save(output_path)
    print("Report saved to", output_path)


# generateReport - asks the user what chart type they want and calls createChart
# arguments: filepath (str) - path to the CSV data file
# returns: nothing
def generateReport(filepath):
    print("What type of chart would you like?")
    print("1. Bar chart")
    print("2. Line chart")
    chart_choice = input("Enter 1 or 2: ")

    if chart_choice == "1":
        chart_type = "bar"
    else:
        chart_type = "line"

    createChart(filepath, chart_type)


print("darhym6254's Spreadsheet Automation Menu")
print("Choose a number from the following options")

for i, option in enumerate(menu_options):
    print(i + 1, option)

choice = input()

if choice == "1" or choice == "2" or choice == "3":
    print("You selected", choice, "at", datetime.datetime.now())
else:
    print("Error: invalid choice selected")

if choice == "1":
    getInput()
elif choice == "2":
    viewData(ZOO_FILE)
elif choice == "3":
    generateReport(ZOO_FILE)

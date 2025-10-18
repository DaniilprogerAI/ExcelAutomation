import requests
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from datetime import datetime

EXCEL_PATH = "weather_report.xlsx"
API_URL = "https://api.open-meteo.com/v1/forecast?latitude=50.45&longitude=30.52&hourly=temperature_2m,precipitation&forecast_days=1"


def fetch_data():
    response = requests.get(API_URL)
    response.raise_for_status()
    data = response.json()
    return data

def process_data(data):
    hourly = data["hourly"]
    df = pd.DataFrame({
        "time": hourly["time"],
        "temperature_2m": hourly["temperature_2m"],
        "precipitation": hourly["precipitation"]
    })
    df["hour"] = pd.to_datetime(df["time"]).dt.hour
    return df

def update_excel(df):
    with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Weather")

    wb = load_workbook(EXCEL_PATH)
    ws = wb.active

    for i in range(2, len(df) + 2):
        temp = ws.cell(i, 2).value
        if temp >= 25:
            ws.cell(i, 2).fill = PatternFill(start_color="FF9999", fill_type="solid")  # красный
        elif temp <= 5:
            ws.cell(i, 2).fill = PatternFill(start_color="99CCFF", fill_type="solid")  # голубой

    ws["E1"] = f"Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    wb.save(EXCEL_PATH)
    print("✅ Weather report updated!")

def main():
    data = fetch_data()
    df = process_data(data)
    update_excel(df)

if __name__ == "__main__":
    main()

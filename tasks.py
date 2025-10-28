from robocorp.tasks import task
from RPA.Browser.Selenium import Selenium
from RPA.Outlook.Application import Application
from RPA.Excel.Files import Files
from datetime import datetime
import os
import time
from openpyxl.styles import Alignment, Font

browser = Selenium()
excel = Files()

CITIES = {
    "Helsinki": "https://www.ilmatieteenlaitos.fi/saa/helsinki",
    "Vantaa": "https://www.ilmatieteenlaitos.fi/saa/vantaa"
}

@task
def save_weather_excel():
    weather_data = {}
    today = datetime.today().strftime("%d.%m.%Y")

    for city, url in CITIES.items():
        browser.open_available_browser(url, headless=False)
        browser.wait_until_page_contains(city, timeout=10)
        time.sleep(2)

        time_elements = browser.get_webelements('//*[@id="nextdaystable"]/table/thead/tr[2]/th')[1:]
        temp_elements = browser.get_webelements('//*[@id="nextdaystable"]/table/tbody/tr[2]/td')

        city_data = {}
        for hour_elem, temp_elem in zip(time_elements, temp_elements):
            hour = hour_elem.text.strip().zfill(2)
            temp = temp_elem.text.strip().replace("°", "")
            if hour and temp:
                city_data[hour] = int(temp)
        weather_data[city] = city_data

        browser.close_browser()

    # Luo Excel-tiedosto ja worksheet
    file_path = os.path.join(os.getcwd(), "helsinki_vantaa_weather.xlsx")
    excel.create_workbook(file_path)
    excel.set_active_worksheet("Sheet")

    headers = ["Date", "Hour", "Helsinki Temp", "Vantaa Temp", "Difference"]
    excel.append_rows_to_worksheet([headers], header=True)

    hours = sorted(weather_data["Helsinki"].keys())
    for hour in hours:
        helsinki_temp = weather_data["Helsinki"].get(hour, "")
        vantaa_temp = weather_data["Vantaa"].get(hour, "")
        diff = ""
        if helsinki_temp != "" and vantaa_temp != "":
            diff = helsinki_temp - vantaa_temp
        excel.append_rows_to_worksheet([[today, hour, helsinki_temp, vantaa_temp, diff]])

    # Tallenna ja avaa workbook openpyxl:lla muotoilua varten
    excel.save_workbook()
    from openpyxl import load_workbook
    wb = load_workbook(file_path)
    ws = wb.active

    # Lihavoidaan otsikot
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # Keskitetään kaikki sarakkeet ja säädetään sarakkeiden leveys
    for col in ws.columns:
        max_length = 0
        for cell in col:
            cell.alignment = Alignment(horizontal="center")
            try:
                cell_length = len(str(cell.value))
                if cell_length > max_length:
                    max_length = cell_length
            except:
                pass
        adjusted_width = max_length + 2
        ws.column_dimensions[col[0].column_letter].width = adjusted_width

    wb.save(file_path)
    wb.close()

    print(f"Excel-tiedosto tallennettu ja muotoiltu: {file_path}")

@task
def send_weather_email():
    outlook = Application()
    outlook.open_application()
    attachment_path = os.path.join(os.getcwd(), "helsinki_vantaa_weather.xlsx")
    outlook.send_email(
        recipients="juho.uusimaki@hotmail.com",
        subject="Helsinki & Vantaa Weather Report",
        body="Hei!\n\nTässä on tämän päivän säätiedot Helsingistä ja Vantaasta liitteenä.",
        attachments=attachment_path
    )
    print("Sähköposti lähetetty onnistuneesti!")

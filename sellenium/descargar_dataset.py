import os
import time
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl import load_workbook
import csv

# Carpeta de descarga
download_dir = os.path.join(os.getcwd(), "datasets")
os.makedirs(download_dir, exist_ok=True)

# Configuración Selenium
options = Options()
options.add_argument("--headless")
prefs = {"download.default_directory": download_dir,
         "download.prompt_for_download": False,
         "download.directory_upgrade": True,
         "safebrowsing.enabled": True}
options.add_experimental_option("prefs", prefs)

driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)

try:
    # Descargar Excel
    url = "https://datosabiertos.bogota.gov.co/dataset/2e22b7b2-0bce-460c-9841-0bac4286f54a/resource/7fca11b5-a112-4e20-9eb3-fca0c25eb868/download/inventario_activos_de_informacion_todos_los_procesos_2025.xlsx"
    driver.get(url)
    time.sleep(5)  # Esperar descarga

    # Convertir Excel a CSV
    excel_file = os.path.join(download_dir, "inventario.xlsx")
    csv_file = os.path.join(download_dir, "inventario.csv")

    # Renombramos el archivo descargado si no coincide
    for f in os.listdir(download_dir):
        if f.endswith(".xlsx"):
            os.rename(os.path.join(download_dir, f), excel_file)

    wb = load_workbook(excel_file)
    sheet = wb.active

    with open(csv_file, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row in sheet.iter_rows(values_only=True):
            writer.writerow(row)

    print("¡Archivo convertido a CSV con éxito:", csv_file, "!")

finally:
    driver.quit()

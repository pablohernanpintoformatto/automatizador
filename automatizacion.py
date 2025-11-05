import os
import time
import datetime
import win32com.client as win32
import pygetwindow as gw


#pip install pywin32 pygetwindow



archivo_excel = "para prueba.xlsx"

hora_abrir = datetime.time(hour=8, minute=0)
hora_cerrar = datetime.time(hour=15, minute=50)

ruta_excel = os.path.join(os.path.dirname(__file__), archivo_excel)


def esperar_hasta(hora_objetivo):
    ahora = datetime.datetime.now()
    objetivo = datetime.datetime.combine(ahora.date(), hora_objetivo)
    segundos = (objetivo - ahora).total_seconds()
    if segundos > 0:
        time.sleep(segundos)

def traer_excel_al_frente(nombre_archivo):
    time.sleep(1)  # Espera a que la ventana aparezca
    ventanas = gw.getWindowsWithTitle(nombre_archivo)
    if ventanas:
        ventana_excel = ventanas[0]
        ventana_excel.activate()
        ventana_excel.maximize()  # Opcional: maximiza la ventana


print(f"Esperando hasta las {hora_abrir} para abrir Excel...")
esperar_hasta(hora_abrir)

excel = win32.gencache.EnsureDispatch('Excel.Application')
excel.Visible = True
libro = excel.Workbooks.Open(ruta_excel)
print("Excel abierto!")

traer_excel_al_frente(archivo_excel)

print(f"Excel estará abierto hasta las {hora_cerrar}...")
esperar_hasta(hora_cerrar)

libro.Close(SaveChanges=False)
excel.Quit()
print("Excel cerrado!")

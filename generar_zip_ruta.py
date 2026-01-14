import os
import csv
import math

ruta = input("📁 Ingresa la ruta donde están los archivos ZIP: ").strip()

if not os.path.exists(ruta):
    print("❌ La ruta no existe.")
    exit()

nombre_salida = input("📝 Nombre del archivo CSV: ").strip()
if not nombre_salida.lower().endswith(".csv"):
    nombre_salida += ".csv"

with open(nombre_salida, mode="w", newline="", encoding="utf-8") as archivo_csv:
    writer = csv.writer(archivo_csv, delimiter=";")
    writer.writerow(["CP", "PESO_KB"])

    for archivo in os.listdir(ruta):
        if archivo.lower().endswith(".zip"):
            try:
                cp = archivo.split("_")[0]

                size_bytes = os.path.getsize(os.path.join(ruta, archivo))
                size_kb = math.ceil(size_bytes / 1024)

                writer.writerow([cp, size_kb])

            except Exception as e:
                print(f"⚠ Error con {archivo}: {e}")

print("\n✅ Archivo generado correctamente:")
print(os.path.abspath(nombre_salida))

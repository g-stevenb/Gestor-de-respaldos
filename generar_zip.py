import os
import csv
import math

# Pedir ruta al usuario
ruta = input("📁 Ingresa la ruta donde están los archivos ZIP: ").strip()

# Validar ruta
if not os.path.exists(ruta):
    print("❌ La ruta no existe.")
    exit()

# Archivo de salida
salida = "lista_archivos.csv"

with open(salida, mode="w", newline="", encoding="utf-8") as archivo_csv:
    writer = csv.writer(archivo_csv)
    writer.writerow(["CP", "PESO_KB"])

    for archivo in os.listdir(ruta):
        if archivo.lower().endswith(".zip"):

            try:
                # CP = antes del primer _
                cp = archivo.split("_")[0]

                # Ruta completa
                ruta_completa = os.path.join(ruta, archivo)

                # Tamaño real
                size_bytes = os.path.getsize(ruta_completa)
                size_kb = math.ceil(size_bytes / 1024)

                writer.writerow([cp, size_kb])

            except Exception as e:
                print(f"⚠ Error con el archivo {archivo}: {e}")

print("\n✅ Archivo CSV generado correctamente:")
print(f"📄 {os.path.abspath(salida)}")

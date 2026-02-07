import os
import csv
import math
import shutil
import zipfile
import pyodbc
import tempfile
from datetime import datetime
from openpyxl import Workbook
from pathlib import Path
from collections import Counter

#Conexion base de datos
def conectar_sql():
    return pyodbc.connect(
        "DRIVER={ODBC Driver 17 for SQL Server};"
        "SERVER=SBARRANTES\SQLEXPRESS;"
        "DATABASE=OTIN_BK;"
        "Trusted_Connection=yes;"
    )

def barra_progreso(actual, total, largo=40):
    porcentaje = actual / total
    completado = int(largo * porcentaje)
    barra = "█" * completado + "░" * (largo - completado)
    print(f"\r[{barra}] {actual}/{total}", end="")

#OPCION 1
def copiar_archivos():
    origen = input("📂 Ruta ORIGEN: ").strip()
    destino = input("📁 Ruta DESTINO: ").strip()

    if not os.path.exists(origen):
        print("❌ La ruta origen no existe.")
        return

    if not os.path.exists(destino):
        print("📁 La ruta destino no existe, se creará.")
        os.makedirs(destino)

    # 🔎 Buscar SOLO archivos ZIP en subcarpetas
    archivos_zip = []
    for root, _, files in os.walk(origen):
        for file in files:
            if file.lower().endswith(".zip"):
                archivos_zip.append(os.path.join(root, file))

    if not archivos_zip:
        print("⚠ No se encontraron archivos .zip")
        return

    total = len(archivos_zip)
    contador = 0

    print(f"\n📦 Copiando {total} archivos ZIP...\n")

    for ruta_zip in archivos_zip:
        try:
            nombre = os.path.basename(ruta_zip)

            shutil.copy2(
                ruta_zip,
                os.path.join(destino, nombre)
            )

            contador += 1
            barra_progreso(contador, total)

        except Exception as e:
            print(f"\n⚠ Error con {ruta_zip}: {e}")

    print("\n\n✅ Copia finalizada correctamente.")


#OPCION 2
def generar_csv():
    ruta = input("📁 Ruta donde están los archivos ZIP: ").strip()

    if not os.path.exists(ruta):
        print("❌ La ruta no existe.")
        return

    nombre = input("📝 Nombre del archivo CSV: ").strip()
    if not nombre.lower().endswith(".csv"):
        nombre += ".csv"

    archivos_zip = []

    for raiz, carpetas, archivos in os.walk(ruta):
        for archivo in archivos:
            if archivo.lower().endswith(".zip"):
                archivos_zip.append(os.path.join(raiz, archivo))

    if not archivos_zip:
        print("⚠ No se encontraron archivos ZIP.")
        return

    total = len(archivos_zip)
    contador = 0

    with open(nombre, mode="w", newline="", encoding="utf-8") as archivo_csv:
        writer = csv.writer(archivo_csv, delimiter=";")
        writer.writerow(["TIPO_CENSO", "CP", "PESO_KB"])

        print(f"\n📄 Generando CSV ({total} archivos)...\n")

        for ruta_completa in archivos_zip:
            archivo = os.path.basename(ruta_completa)
            nombre_sin_zip = archivo[:-4]  # quitar .zip
            partes = nombre_sin_zip.split("_")

            # Valores por defecto
            tipo_censo = "DESCONOCIDO"
            cp = ""

            # Casos válidos
            if len(partes) >= 4 and partes[0] in ("PSV", "VC","CI"):
                tipo_censo = partes[0]
                cp = partes[1]
            elif len(partes) >= 3:
                cp = partes[0]

            # Validar CP (6 dígitos)
            if not (cp.isdigit() and len(cp) == 6):
                print(f"⚠ CP inválido, se omite: {archivo}")
                continue

            size_bytes = os.path.getsize(ruta_completa)
            size_kb = math.ceil(size_bytes / 1024)

            writer.writerow([tipo_censo, cp, size_kb])

            contador += 1
            barra_progreso(contador, total)

    print("\n✅ Archivo CSV generado correctamente:")
    print(os.path.abspath(nombre))

#OPCION 3
def generar_excel():
    ruta = input("📁 Ruta de los ZIP: ").strip()
    nombre_excel = input("📝 Nombre del Excel: ").strip()

    if not nombre_excel.endswith(".xlsx"):
        nombre_excel += ".xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Reporte"

    ws.append([
        "N°", "SEDE", "NOMBRE", "TIPO CENSO", "CP",
        "RUTA", "TAMAÑO_KB", "FECHA"
    ])

    contador = 1

    for archivo in os.listdir(ruta):
        if not archivo.endswith(".zip"):
            continue

        ruta_completa = os.path.join(ruta, archivo)
        nombre = Path(archivo).stem  # SIN .zip
        partes = nombre.split("_")

        # --------- LOGICA CORRECTA ---------
        if len(partes) == 4:
            # PREFIJO_CP_FECHA_HORA.zip
            tipo_censo = partes[0]
            cp = partes[1]
            fecha_raw = partes[2]

        elif len(partes) == 3:
            # CP_FECHA_HORA.zip → CPV por default
            tipo_censo = "CPV"
            cp = partes[0]
            fecha_raw = partes[1]

        else:
            # Formato no válido
            continue
        # ----------------------------------

        # Validar FECHA
        try:
            fecha_dt = datetime.strptime(fecha_raw, "%d%m%Y")
        except ValueError:
            print(f"❌ Fecha inválida en archivo: {archivo}")
            continue

        dia = fecha_dt.strftime("%d")
        mes = fecha_dt.strftime("%m")
        fecha_formato = fecha_dt.strftime("%d/%m/%Y")

        ruta_dinamica = fr"\\vm-zion\CODPATRMANUAL\Avance_{dia}_{mes}\{tipo_censo}"
        size_kb = math.ceil(os.path.getsize(ruta_completa) / 1024)

        ws.append([
            contador,
            "LIMA METROPOLITANA",
            archivo,
            tipo_censo,
            cp,
            ruta_dinamica,
            size_kb,
            fecha_formato
        ])

        contador += 1

    wb.save(nombre_excel)
    print("✅ Excel generado correctamente")


# OPCION 4
def buscar_cp_y_exportar():
    ruta_base = r"\\\\sbarrantes\2026$" 

    if not os.path.exists(ruta_base):
        print("❌ No se puede acceder a la ruta del servidor.")
        return

    entrada = input("🔎 Ingrese los CP (separados por coma): ")
    cps = [cp.strip() for cp in entrada.split(",") if cp.strip().isdigit()]

    if not cps:
        print("⚠ No ingresó CP válidos.")
        return

    nombre_csv = input("📝 Nombre del archivo CSV: ").strip()
    if not nombre_csv.lower().endswith(".csv"):
        nombre_csv += ".csv"

    encontrados = []
    no_encontrados = set(cps)

    print("\n🔍 Buscando archivos...\n")

    # Contar archivos totales para la barra
    total_archivos = 0
    for _, _, files in os.walk(ruta_base):
        total_archivos += len(files)

    revisados = 0

    for root, _, files in os.walk(ruta_base):
        for archivo in files:
            revisados += 1
            barra_progreso(revisados, total_archivos)

            if not archivo.lower().endswith(".zip"):
                continue

            partes = archivo.split("_")
            if len(partes) < 2:
                continue

            cp_archivo = partes[0]

            if cp_archivo in cps:
                encontrados.append([
                    cp_archivo,
                    archivo,
                    root
                ])
                no_encontrados.discard(cp_archivo)

    # 📄 EXPORTAR CSV
    with open(nombre_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(["CP", "ARCHIVO", "RUTA"])

        for fila in encontrados:
            writer.writerow(fila)

    # RESULTADOS
    print("\n\n✅ BÚSQUEDA FINALIZADA")
    print(f"📄 Archivo generado: {os.path.abspath(nombre_csv)}")

    print(f"\n✔ Encontrados: {len(encontrados)}")
    print(f"❌ No encontrados: {len(no_encontrados)}")

    if no_encontrados:
        print("\nCP no encontrados:")
        for cp in no_encontrados:
            print(f" - {cp}")

#OPCION 5
def validar_consolidado_avanzado():
    ruta = Path(input("📁 Ruta del CONSOLIDADO: ").strip())

    if not ruta.exists():
        print("❌ La ruta no existe.")
        return

    zips = list(ruta.glob("*.zip"))

    if not zips:
        print("⚠ No se encontraron ZIP.")
        return

    print(f"\n🔍 Analizando {len(zips)} archivos ZIP...\n")

    # ========= ESCENARIO 1: DUPLICADOS POR CP =========
    cp_archivos = {}
    for z in zips:
        partes = z.name.split("_")
        if len(partes) >= 3:
            cp = partes[0]
            cp_archivos.setdefault(cp, []).append(z.name)

    reporte_cps = []

    print("🧾 VALIDACIÓN DE DUPLICADOS:")
    for cp, archivos in cp_archivos.items():
        estado = "UNICO"
        if len(archivos) > 1:
            estado = "DUPLICADO"
            print(f"\n  ❌ CP DUPLICADO: {cp} ({len(archivos)} archivos)")
            for a in archivos:
                print(f"   - {a}")

        reporte_cps.append([cp, len(archivos), estado])

    # ========= ESCENARIO 2: VALIDACIÓN INTERNA =========
    zips_ok = []
    zips_invalidos = []

    print("\n🧾 VALIDACIÓN INTERNA DE ZIP:")

    for zip_file in zips:
        nombre = zip_file.name
        partes = nombre.split("_")

        if len(partes) < 3:
            continue

        cp = partes[0]

        try:
            with zipfile.ZipFile(zip_file, "r") as z:
                archivos = [a for a in z.namelist() if not a.endswith("/")]

                if len(archivos) != 1:
                    print(f"\n  ❌ ZIP INVÁLIDO (CP {cp}): contiene {len(archivos)} archivos internos")
                    zips_invalidos.append([nombre, cp, "Más de un archivo interno"])
                    continue

                interno = Path(archivos[0]).name

                if interno.lower().endswith(".zip"):
                    print(f"\n❌ ZIP INVÁLIDO (CP {cp}): ZIP dentro de ZIP")
                    zips_invalidos.append([nombre, cp, "ZIP dentro de ZIP"])
                    continue

                nombre_zip = zip_file.stem
                if not interno.startswith(nombre_zip):
                    print(f"\n❌ ZIP INVÁLIDO (CP {cp}): nombre interno no coincide")
                    zips_invalidos.append([nombre, cp, "Nombre interno no coincide"])
                    continue

                zips_ok.append([nombre, cp])

        except zipfile.BadZipFile:
            print(f"\n❌ ZIP CORRUPTO (CP {cp})")
            zips_invalidos.append([nombre, cp, "ZIP corrupto"])

    # ========= EXPORTAR REPORTES =========
    with open("reporte_cp_duplicados.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(["CP", "TOTAL_ARCHIVOS", "ESTADO"])
        writer.writerows(reporte_cps)

    with open("zips_correctos.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(["ARCHIVO", "CP"])
        writer.writerows(zips_ok)

    with open("zips_invalidos.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(["ARCHIVO", "CP", "ERROR"])
        writer.writerows(zips_invalidos)

    # ========= RESUMEN =========
    print("\n#############################")
    print("✅ RESUMEN FINAL")
    print("#############################")
    print(f"✔ ZIP correctos : {len(zips_ok)}")
    print(f"❌ ZIP inválidos : {len(zips_invalidos)}")
    print(f"📄Total de CP analizados : {len(reporte_cps)}")

    print("\n📁 Reportes generados:")
    print(" - reporte_cp_duplicados.csv")
    print(" - zips_correctos.csv")
    print(" - zips_invalidos.csv")

#CAMBIAR ESTRUCTURA
#Normalizar
def normalizar_nombre(nombre):
    """
    Elimina cualquier prefijo antes de CP_
    """
    idx = nombre.find("CP_")
    if idx == -1:
        return None
    return nombre[idx:]

def procesar_zip_a_subcarpeta(ruta_zip, carpeta_destino):
    nombre_zip = os.path.basename(ruta_zip)

    if not nombre_zip.endswith(".zip") or "_" not in nombre_zip:
        return

    # Quitar prefijo (CPV_, PSV_, CI_, VC_)
    nuevo_nombre_zip = nombre_zip.split("_", 1)[1]
    ruta_nuevo_zip = os.path.join(carpeta_destino, nuevo_nombre_zip)

    os.makedirs(carpeta_destino, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmpdir:
        # Extraer ZIP original
        with zipfile.ZipFile(ruta_zip, 'r') as z:
            z.extractall(tmpdir)

        # Renombrar DB interno
        for f in os.listdir(tmpdir):
            if f.endswith(".db") and "_" in f:
                nuevo_db = f.split("_", 1)[1]
                os.rename(
                    os.path.join(tmpdir, f),
                    os.path.join(tmpdir, nuevo_db)
                )

        # Crear ZIP en carpeta Procesado
        with zipfile.ZipFile(ruta_nuevo_zip, 'w', zipfile.ZIP_DEFLATED) as z:
            for f in os.listdir(tmpdir):
                z.write(os.path.join(tmpdir, f), f)

    print(f"✅ Generado: Procesado/{nuevo_nombre_zip}")

def procesar_carpeta_origen(ruta_origen):
    carpeta_procesado = os.path.join(ruta_origen, "Procesado")

    for archivo in os.listdir(ruta_origen):
        if archivo.endswith(".zip") and "_" in archivo:
            ruta_zip = os.path.join(ruta_origen, archivo)
            procesar_zip_a_subcarpeta(ruta_zip, carpeta_procesado)

# def renombrar_zip_y_db_generico(ruta_zip, eliminar_original=True):
#     nombre_zip = os.path.basename(ruta_zip)

#     if not nombre_zip.endswith(".zip") or "_" not in nombre_zip:
#         print("❌ Archivo inválido:", nombre_zip)
#         return

#     # Quitar prefijo (todo antes del primer "_")
#     nuevo_nombre_zip = nombre_zip.split("_", 1)[1]
#     ruta_nuevo_zip = os.path.join(os.path.dirname(ruta_zip), nuevo_nombre_zip)

#     with tempfile.TemporaryDirectory() as tmpdir:
#         # Extraer ZIP
#         with zipfile.ZipFile(ruta_zip, 'r') as z:
#             z.extractall(tmpdir)

#         # Renombrar .db interno
#         for archivo in os.listdir(tmpdir):
#             if archivo.endswith(".db") and "_" in archivo:
#                 nuevo_db = archivo.split("_", 1)[1]
#                 os.rename(
#                     os.path.join(tmpdir, archivo),
#                     os.path.join(tmpdir, nuevo_db)
#                 )

#         # Crear nuevo ZIP
#         with zipfile.ZipFile(ruta_nuevo_zip, 'w', zipfile.ZIP_DEFLATED) as z:
#             for archivo in os.listdir(tmpdir):
#                 z.write(os.path.join(tmpdir, archivo), archivo)

#     if eliminar_original:
#         os.remove(ruta_zip)

#     print(f"✅ {nombre_zip} → {nuevo_nombre_zip}")

# def procesar_ruta(ruta):
#     if os.path.isfile(ruta) and ruta.endswith(".zip"):
#         renombrar_zip_y_db_generico(ruta)

#     elif os.path.isdir(ruta):
#         for archivo in os.listdir(ruta):
#             if archivo.endswith(".zip") and "_" in archivo:
#                 renombrar_zip_y_db_generico(os.path.join(ruta, archivo))

#     else:
#         print("❌ Ruta inválida")



def menu():
    while True:

        print("\n==============================")
        print("   GESTOR DE ARCHIVOS 2.0")
        print("==============================")
        print("1 Validar consolidado")
        print("2 Copiar archivos ZIP")
        print("3 Buscar CP en el consolidado")
        print("4 Generar archivo CSV")
        print("5 Generar archivo Excel")
        print("6 Renombrar")
        print("7 Salir")

        opcion = input("👉 Elige una opción: ").strip()

        if opcion == "1":
            validar_consolidado_avanzado()

        elif opcion == "2":
            copiar_archivos()
            
        elif opcion == "3":
            buscar_cp_y_exportar()
            
        elif opcion == "4":
            generar_csv()

        elif opcion == "5":
            generar_excel()

        elif opcion == "6":
            ruta = input("Ingrese ruta (ZIP o carpeta): ")
            procesar_carpeta_origen(ruta)
            # procesar_ruta(ruta)

        elif opcion == "7":
            print("👋 Saliendo...")
            break
        else:
            print("❌ Opción inválida")


if __name__ == "__main__":
    menu()

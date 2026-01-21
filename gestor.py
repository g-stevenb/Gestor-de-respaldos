import os
import csv
import math
import shutil
import zipfile
import pyodbc
import time
import shutil
from datetime import datetime
from openpyxl import Workbook
from pathlib import Path
from collections import Counter
from pathlib import Path

def mover_seguro(origen, destino, intentos=3, espera=1):
    for i in range(intentos):
        try:
            shutil.move(origen, destino)
            return True
        except PermissionError:
            print(f"⚠ Archivo en uso: {os.path.basename(origen)} (reintento {i+1})")
            time.sleep(espera)
    return False


#Conexion base de datos
# SQL_SERVER = "SBARRANTES\SQLEXPRESS"
# SQL_DB = "OTIN_BK"
server = r'SBARRANTES\SQLEXPRESS'
database = 'OTIN_INVENTARIO'
username = 'sa'
password = 'Inei2126$__.'

def conectar_sql():
    # return pyodbc.connect(
    #     f"DRIVER={{ODBC Driver 17 for SQL Server}};"
    #     f"SERVER={SQL_SERVER};"
    #     f"DATABASE={SQL_DB};"
    #     "Trusted_Connection=yes;"
    # )
    try:
        conn = pyodbc.connect(
            f"DRIVER={{ODBC Driver 17 for SQL Server}};"
            f"SERVER={server};"
            f"DATABASE={database};"
            f"UID={username};"
            f"PWD={password};"
            "TrustServerCertificate=yes;"
        )
        print("✅ Conexión exitosa a SQL Server")
        cursor = conn.cursor()
        print("✅ Conexión exitosa a SQL Server")
    except Exception as e:
        print("❌ Error de conexión:", e)
        #exit()
        return None

#Existe CP en BD
def cp_existe_en_bd(cp):
    conn = conectar_sql()
    if not conn:
        return True
    cursor = conn.cursor()
    cursor.execute(
        "SELECT 1 FROM TB_AVANCE WHERE CP = ?",
        cp
    )
    existe = cursor.fet

#Barra progreso
def barra_progreso(actual, total, largo=40):
    porcentaje = actual / total
    completado = int(largo * porcentaje)
    barra = "█" * completado + "░" * (largo - completado)
    print(f"\r[{barra}] {actual}/{total}", end="")
    if actual == total:
        print()  # salto de línea final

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

    # 🔍 Recorre carpetas y subcarpetas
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
        writer.writerow(["CP", "PESO_KB"])

        print(f"\n📄 Generando CSV ({total} archivos)...\n")

        for ruta_completa in archivos_zip:
            try:
                archivo = os.path.basename(ruta_completa)

                cp = archivo.split("_")[0]
                size_bytes = os.path.getsize(ruta_completa)
                size_kb = math.ceil(size_bytes / 1024)

                writer.writerow([cp, size_kb])

                contador += 1
                barra_progreso(contador, total)

            except Exception as e:
                print(f"\n⚠ Error con {archivo}: {e}")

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

    # Cabeceras
    ws.append([
        "N°", "SEDE", "Nombre", "CP",
        "RUTA", "Tamaño_KB", "Fecha"
    ])

    contador = 1

    for archivo in os.listdir(ruta):
        if archivo.endswith(".zip"):
            ruta_completa = os.path.join(ruta, archivo)

            cp = archivo.split("_")[0]

            # Fecha desde nombre: 22122025
            fecha_raw = archivo.split("_")[1]  # 22122025
            fecha_dt = datetime.strptime(fecha_raw, "%d%m%Y")

            dia = fecha_dt.strftime("%d")
            mes = fecha_dt.strftime("%m")
            fecha_formato = fecha_dt.strftime("%d/%m/%Y")

            # Ruta dinámica
            ruta_dinamica = fr"\\vm-filedata\CODPATRMANUAL\Avance_{dia}_{mes}"

            size_kb = math.ceil(os.path.getsize(ruta_completa) / 1024)
            
            ws.append([
                contador,
                "LIMA METROPOLITANA",
                archivo,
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

#============================
#Validar consolidado
#============================
def validar_consolidado_avanzado():
    ruta_base = Path(input("📁 Ruta del CONSOLIDADO: ").strip())

    if not ruta_base.exists():
        print("❌ La ruta no existe.")
        return

    # 🔁 Si existe carpeta ZIP, trabajar ahí
    ruta_zip = ruta_base / "ZIP"
    ruta_trabajo = ruta_zip if ruta_zip.exists() else ruta_base

    print(f"\n🔍 Analizando ZIP en: {ruta_trabajo}\n")

    zips = list(ruta_trabajo.glob("*.zip"))

    if not zips:
        print("⚠ No se encontraron archivos ZIP.")
        return

    print(f"📦 ZIP encontrados: {len(zips)}")

    # ================= DUPLICADOS POR CP =================
    cp_archivos = {}
    reporte_cps = []

    for z in zips:
        cp = z.name.split("_")[0]
        cp_archivos.setdefault(cp, []).append(z.name)

    print("\n🧾 VALIDACIÓN DE CP:")

    for cp, archivos in cp_archivos.items():
        estado = "UNICO"
        if len(archivos) > 1:
            estado = "DUPLICADO"
            print(f"\n❌ CP DUPLICADO: {cp}")
            for a in archivos:
                print(f"   - {a}")

        reporte_cps.append([cp, len(archivos), estado])

    # ================= VALIDACIÓN INTERNA =================
    zips_ok = []
    zips_invalidos = []

    print("\n🧾 VALIDACIÓN INTERNA ZIP:")

    for zip_file in zips:
        nombre = zip_file.name
        cp = nombre.split("_")[0]

        try:
            with zipfile.ZipFile(zip_file, "r") as z:
                archivos = [a for a in z.namelist() if not a.endswith("/")]

                dbs = [a for a in archivos if a.lower().endswith(".db")]

                if len(dbs) == 0:
                    print(f"❌ {nombre} → No contiene .db")
                    zips_invalidos.append([nombre, cp, "No contiene .db"])
                    continue

                if len(dbs) > 1:
                    print(f"❌ {nombre} → Más de un .db")
                    zips_invalidos.append([nombre, cp, "Más de un .db"])
                    continue

                zips_ok.append([nombre, cp])

        except zipfile.BadZipFile:
            print(f"❌ {nombre} → ZIP corrupto")
            zips_invalidos.append([nombre, cp, "ZIP corrupto"])
        except PermissionError:
            print(f"⚠ {nombre} → Archivo en uso")
            zips_invalidos.append([nombre, cp, "Archivo en uso"])

    # ========= RESUMEN =========
    print("\n#############################")
    print("✅ RESUMEN FINAL")
    print("#############################")
    print(f"✔ ZIP correctos : {len(zips_ok)}")
    print(f"❌ ZIP inválidos : {len(zips_invalidos)}")
    print(f"📄Total de CP analizados : {len(reporte_cps)}")

#============================
#Validar ZIP + DB
#============================
def validar_consolidado_zip_db():
    ruta = Path(input("📁 Ruta del CONSOLIDADO: ").strip())

    if not ruta.exists():
        print("❌ La ruta no existe.")
        return

    archivos = list(ruta.iterdir())

    zips = [a for a in archivos if a.suffix.lower() == ".zip"]
    dbs  = [a for a in archivos if a.suffix.lower() == ".db"]

    if not zips and not dbs:
        print("⚠ No se encontraron ZIP ni DB.")
        return

    print(f"\n🔍 Analizando {len(zips)} ZIP y {len(dbs)} DB...\n")

    # INDEXAR POR CP
    # ===============================
    index_zip = {}
    index_db = {}

    def obtener_cp(nombre):
        return nombre.split("_")[0]

    for z in zips:
        cp = obtener_cp(z.name)
        index_zip.setdefault(cp, []).append(z)

    for d in dbs:
        cp = obtener_cp(d.name)
        index_db.setdefault(cp, []).append(d)

    # 1️ DUPLICADOS
    # ===============================
    print("🧾 VALIDACIÓN DE DUPLICADOS")

    cps_duplicados = set()

    for cp, lista in index_zip.items():
        if len(lista) > 1:
            cps_duplicados.add(cp)
            print(f"\n❌ ZIP duplicado CP {cp}")
            for a in lista:
                print(f" - {a.name}")

    for cp, lista in index_db.items():
        if len(lista) > 1:
            cps_duplicados.add(cp)
            print(f"\n❌ DB duplicado CP {cp}")
            for a in lista:
                print(f" - {a.name}")

    # 2 VALIDACIÓN INTERNA ZIP
    # ===============================
    print("\n🧾 VALIDACIÓN INTERNA ZIP")

    zip_invalidos = []

    for cp, lista in index_zip.items():
        for zip_file in lista:
            try:
                with zipfile.ZipFile(zip_file, "r") as z:
                    archivos = [a for a in z.namelist() if not a.endswith("/")]

                    if len(archivos) != 1:
                        print(f"❌ ZIP inválido CP {cp} → {len(archivos)} archivos internos")
                        zip_invalidos.append([cp, zip_file.name, "Múltiples archivos"])
                        continue

                    interno = Path(archivos[0]).name

                    if interno.lower().endswith(".zip"):
                        print(f"❌ ZIP inválido CP {cp} → ZIP dentro de ZIP")
                        zip_invalidos.append([cp, zip_file.name, "ZIP dentro de ZIP"])
                        continue

            except zipfile.BadZipFile:
                print(f"❌ ZIP corrupto CP {cp}")
                zip_invalidos.append([cp, zip_file.name, "ZIP corrupto"])

    # 3 RESUMEN FINAL
    # ===============================
    print("\n==============================")
    print("📊 RESUMEN FINAL")
    print("==============================")
    print(f"❌ CP duplicados      : {len(cps_duplicados)}")
    # print(f"❌ ZIP sin DB         : {len(zip_sin_db)}")
    # print(f"❌ DB sin ZIP         : {len(db_sin_zip)}")
    print(f"❌ ZIP inválidos      : {len(zip_invalidos)}")
    # print("📄 Reporte generado  : reporte_errores_consolidado.csv")

#============================
# Separar ZIP y DB
#============================
def separar_zip_db():
    ruta = Path(input("📁 Ruta del CONSOLIDADO: ").strip())

    if not ruta.exists():
        print("❌ La ruta no existe.")
        return

    carpeta_zip = ruta / "ZIP"
    carpeta_db  = ruta / "DB"

    carpeta_zip.mkdir(exist_ok=True)
    carpeta_db.mkdir(exist_ok=True)

    archivos = list(ruta.iterdir())

    total = len(archivos)-2
    procesados = 0

    print(f"\n📦 Separando {total} archivos...\n")

    for archivo in archivos:
        if archivo.is_dir():
            continue

        destino = None

        if archivo.suffix.lower() == ".zip":
            destino = carpeta_zip / archivo.name

        elif archivo.suffix.lower() == ".db":
            destino = carpeta_db / archivo.name

        if destino:
            ok = mover_seguro(str(archivo), str(destino))

            if ok:
                print(f"✔ Movido: {archivo.name}")
            else:
                print(f"❌ No se pudo mover: {archivo.name}")

        # procesados += 1
        # barra_progreso(procesados, total)

    print("\n\n✅ Proceso de separación finalizado.")
    print(f"📄 Archivos movidos: {total}")

def menu():
    while True:

        print("\n==============================")
        print("   GESTOR DE ARCHIVOS 2.0")
        print("==============================")
        print("1 Separar ZIP y DB")
        print("2 Validar consolidado")
        print("3 Copiar archivos ZIP")
        print("4 Buscar CP en el consolidado")
        print("5 Generar archivo CSV")
        print("6 Generar archivo Excel(CORREO)")
        # print("7 sql")
        print("7 Validar ZIP + DB ")
        print("8 Salir")

        opcion = input("👉 Elige una opción: ").strip()

        if opcion == "1":
            separar_zip_db()
        
        if opcion == "2":
            validar_consolidado_avanzado()

        elif opcion == "3":
            copiar_archivos()
            
        elif opcion == "4":
            buscar_cp_y_exportar()
            
        elif opcion == "5":
            generar_csv()

        elif opcion == "6":
            generar_excel()

        elif opcion == "2468":
            conectar_sql()
        
        elif opcion == "7":
            validar_consolidado_zip_db()

        elif opcion == "8":
            print("👋 Saliendo...")
            break
        else:
            print("❌ Opción inválida")


if __name__ == "__main__":
    menu()

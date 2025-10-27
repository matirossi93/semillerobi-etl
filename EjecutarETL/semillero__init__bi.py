# ==============================================================
# 1. IMPORTAR LIBRERÍAS
# ==============================================================
import pandas as pd
import numpy as np
# from pathlib import Path  <- Ya no necesitamos rutas locales
import sqlalchemy as sa
from urllib.parse import quote_plus
import pyodbc # Necesario para que sqlalchemy encuentre los drivers
import io # Para leer archivos en memoria desde Azure
from azure.storage.blob import BlobServiceClient # Para conectar a Azure Blob
import os

print("Librerías importadas.")

# ==============================================================
# 2. DEFINIR CONSTANTES Y CONFIGURACIÓN DE AZURE
# ==============================================================

print("Leyendo variables de entorno...")

# --- Leemos las 5 credenciales desde la Configuración de Azure ---
try:
    AZURE_STORAGE_CONNECTION_STRING = os.environ["AZURE_STORAGE_CONNECTION_STRING"]
    SQL_SERVER_AZURE = os.environ["SQL_SERVER_AZURE"]
    SQL_DATABASE_AZURE = os.environ["SQL_DATABASE_AZURE"]
    SQL_USER_AZURE = os.environ["SQL_USER_AZURE"]
    SQL_PASSWORD_AZURE = os.environ["SQL_PASSWORD_AZURE"]
except KeyError as e:
    print(f"❌ ERROR: Falta una variable de entorno: {e}")
    print("Asegúrate de haber configurado los 5 valores en la 'Configuración' de Azure.")
    # Detenemos la ejecución si faltan credenciales
    exit()

# --- Nombres de archivos y columnas (sin cambios) ---
CONTAINER_NAME = "excels"
VENTAS_FILE_NAME = "VENTAS 2023-2025 BACKUP.xlsx"
OBJETIVOS_FILE_NAME = "OBJETIVOS 2025.xlsx"

COLS_UTILES = [
    'ANIO', 'MES', 'FECHA', 'PTO_VTA', 'NUMERO', 'TIPO_COMPR', 'TIPO_FACTU',
    'MONEDA', 'COD_CLIENT', 'CLIENTE', 'COD_VENDED', 'VENDEDOR', 'COD_ARTICU', 
    'ARTICULO', 'CANTIDAD', 'PRECIO_VEN', 'IMPORTE_VE', 'COSTO_COMP',
    'DESCUENTO_', 'RUBRO_DESC', 'SUBRUBROS_', 'COD_EMPRES', 'EMPRESA_DE',
    'COD_PROVEE', 'PROVEEDOR', 'UNIDAD_DE_', 'UNIDADES_U', 'COD_TRANSP', 'COD_ZONA'
]
print("Variables de entorno cargadas.")

# ==============================================================
# 3. EXTRACCIÓN (LEER EXCEL DESDE AZURE BLOB STORAGE)
# ==============================================================

# --- Función auxiliar para leer desde Blob ---
def leer_excel_de_blob(connection_string, container_name, file_name, sheet_name):
    """
    Se conecta a Azure Blob Storage y lee un archivo Excel en un DataFrame.
    """
    print(f"Iniciando lectura de {file_name} (Hoja: {sheet_name}) desde Azure Blob Storage...")
    try:
        # Conectar al servicio de Blob
        blob_service_client = BlobServiceClient.from_connection_string(connection_string)
        blob_client = blob_service_client.get_blob_client(container=container_name, blob=file_name)
        
        # Descargar el blob a un stream en memoria
        with io.BytesIO() as input_blob:
            blob_client.download_blob().readinto(input_blob)
            # Leer el stream de memoria con pandas
            df = pd.read_excel(input_blob, sheet_name=sheet_name, engine='openpyxl')
        
        print(f"Lectura de {file_name} completada. Se cargaron {len(df)} filas.")
        return df
    
    except Exception as e:
        print(f"❌ ERROR: No se pudo leer el archivo {file_name} de Blob Storage.")
        print(f"Detalle del error: {e}")
        return None

# --- Leer los archivos ---
df_ventas = leer_excel_de_blob(AZURE_STORAGE_CONNECTION_STRING, CONTAINER_NAME, VENTAS_FILE_NAME, sheet_name="Hoja1")
df_obj = leer_excel_de_blob(AZURE_STORAGE_CONNECTION_STRING, CONTAINER_NAME, OBJETIVOS_FILE_NAME, sheet_name=0)


# ==============================================================
# 4. TRANSFORMACIÓN (LIMPIEZA Y NORMALIZACIÓN)
# ==============================================================

# Si la lectura fue exitosa, continuamos
if df_ventas is not None and df_obj is not None:

    print("Iniciando transformación y limpieza...")

    # --- 4.1. Seleccionar columnas de ventas ---
    try:
        df_ventas = df_ventas[COLS_UTILES].copy()
    except KeyError as e:
        print(f"❌ ERROR: Una columna de COLS_UTILES no se encontró en {VENTAS_FILE_NAME}. Detalle: {e}")
        # Detenemos si faltan columnas
        exit()

    # --- 4.2. Limpiar Objetivos ---
    if 'periodo_mes' in df_obj.columns:
        df_obj['mes'] = pd.to_datetime(df_obj['periodo_mes'], errors='coerce').dt.month
    elif 'Mes' in df_obj.columns:
        df_obj.rename(columns={'Mes':'mes'}, inplace=True)

    if 'Objetivo' in df_obj.columns:
        df_obj.rename(columns={'Objetivo':'objetivo'}, inplace=True)

    if 'mes' in df_obj.columns:
        df_obj['mes'] = df_obj['mes'].astype(int)

    if 'objetivo' in df_obj.columns:
        df_obj['objetivo'] = (
            df_obj['objetivo']
            .astype(str)
            .str.replace('.', '', regex=False) # Quita separador de miles
            .str.replace(',', '.', regex=False) # Cambia coma decimal
            .astype(float)
        )

    # --- 4.3. Normalizar 'UNIDAD_DE_' en Ventas ---
    mapa_unidades = {
        'KILOS': 'KG', 'KILO': 'KG', 'KILOGRAMOS': 'KG', 'Kg': 'KG',
        'BOLSA': 'BOLSA', 'BOLSAS': 'BOLSA', 'Bolsas': 'BOLSA', 'bolsa': 'BOLSA', 
        'bolsas': 'BOLSA', 'Por Bolsa': 'BOLSA',
        'UNIDAD': 'UN', 'UNIDADES': 'UN', 'unidades': 'UN', 'Unidad': 'UN', 'unidad': 'UN',
        'CAJA': 'CAJA', 'Caja': 'CAJA',
        'FARDO': 'FARDO', 'Fardo': 'FARDO'
    }
    df_ventas['UNIDAD_DE_'] = (
        df_ventas['UNIDAD_DE_']
        .astype(str)
        .str.strip()
        .str.upper()
        .replace(mapa_unidades)
    )
    df_ventas['UNIDAD_DE_'] = df_ventas['UNIDAD_DE_'].replace(['NAN', 'NONE', 'NULL', '<NA>'], pd.NA)

    # --- 4.4. Limpiar tipos de datos en Ventas ---

    # Fechas
    df_ventas['FECHA'] = pd.to_datetime(df_ventas['FECHA'], errors='coerce')

    # Números
    num_cols = ['CANTIDAD', 'PRECIO_VEN', 'IMPORTE_VE', 'COSTO_COMP', 'DESCUENTO_']
    for col in num_cols:
        df_ventas[col] = pd.to_numeric(df_ventas[col], errors='coerce').fillna(0)

    # Texto (convertir a mayúsculas y limpiar espacios)
    text_cols = ['CLIENTE', 'VENDEDOR', 'ARTICULO', 'RUBRO_DESC', 'SUBRUBROS_', 'EMPRESA_DE', 'PROVEEDOR']
    for col in text_cols:
        # Rellenamos nulos con 'N/A' antes de convertirlos
        df_ventas[col] = df_ventas[col].fillna('N/A').astype(str).str.strip().str.upper()
        df_ventas[col] = df_ventas[col].replace(['NAN', 'NONE', 'NULL', '<NA>'], 'N/A')

    # Códigos (convertir a string y rellenar)
    code_cols = ['PTO_VTA', 'NUMERO', 'COD_CLIENT', 'COD_VENDED', 'COD_ARTICU', 'COD_PROVEE', 'COD_EMPRES', 'COD_ZONA', 'COD_TRANSP'] 
    for col in code_cols:
        df_ventas[col] = df_ventas[col].fillna('0').astype(str).str.strip()

    # --- 4.5. Crear columnas calculadas ---
    df_ventas['DESCUENTO_PCT'] = (df_ventas['DESCUENTO_'] / 100).clip(0, 1)

    print("Transformación finalizada.")

    # ==============================================================
    # 5. CARGA (A AZURE SQL STAGING)
    # ==============================================================

    print("Iniciando conexión a la base de datos Azure SQL...")

    try:
        # --- Búsqueda dinámica de Driver (tu lógica original, es perfecta) ---
        driver = ""
        drivers_disponibles = pyodbc.drivers()
        if "ODBC Driver 18 for SQL Server" in drivers_disponibles:
            driver = "ODBC Driver 18 for SQL Server"
        elif "ODBC Driver 17 for SQL Server" in drivers_disponibles:
            driver = "ODBC Driver 17 for SQL Server"
        else:
            driver = drivers_disponibles[0] if drivers_disponibles else None
            if driver is None :
                raise Exception("No se encontró ningún driver ODBC compatible (17 o 18 recomendado).")
        
        print(f"Usando driver: {driver}")

        # --- Cadena de conexión (MODIFICADA PARA AZURE) ---
        # (Usa las credenciales de la Sección 2)
        odbc_str = (
            f"DRIVER={{{driver}}};"
            f"SERVER={SQL_SERVER_AZURE};"        # <- CAMBIO: Servidor Azure
            f"DATABASE={SQL_DATABASE_AZURE};"  # <- CAMBIO: Base de datos
            f"UID={SQL_USER_AZURE};"            # <- CAMBIO: Usuario
            f"PWD={SQL_PASSWORD_AZURE};"         # <- CAMBIO: Contraseña
            f"Encrypt=yes;"                     # <- NUEVO: Requerido por Azure
            f"TrustServerCertificate=no;"       # <- NUEVO: Requerido por Azure
            f"Connection Timeout=30;"
        )

        # --- Crear el engine (tu lógica original, es perfecta) ---
        engine = sa.create_engine(
            f"mssql+pyodbc:///?odbc_connect={quote_plus(odbc_str)}",
            fast_executemany=True
        )

        # --- Probar conexión (sin cambios) ---
        with engine.connect() as conn:
            db_name = conn.execute(sa.text("SELECT DB_NAME()")).scalar()
            print(f"✅ Conexión exitosa a la base de datos: {db_name} (en Azure)")
            
        # --- Asegurar esquemas 'stg' y 'ref' (sin cambios) ---
        with engine.begin() as conn:
            conn.exec_driver_sql("IF NOT EXISTS (SELECT * FROM sys.schemas WHERE name='stg') EXEC('CREATE SCHEMA stg');")
            conn.exec_driver_sql("IF NOT EXISTS (SELECT * FROM sys.schemas WHERE name='ref') EXEC('CREATE SCHEMA ref');")

        # --- Subir df_ventas (sin cambios) ---
        print(f"Cargando {len(df_ventas)} filas en stg.ventas...")
        df_ventas.to_sql(
            name="ventas",
            con=engine,
            schema="stg",
            if_exists="replace",
            index=False,
            chunksize=10000 
        )
        print("✅ Carga de stg.ventas completada.")

        # --- Subir df_obj (sin cambios) ---
        print(f"Cargando {len(df_obj)} filas en ref.objetivo_mensual...")
        df_obj.to_sql(
            name='objetivo_mensual', 
            con=engine, 
            schema='ref', # Tu lógica de usar 'ref' es correcta
            if_exists='replace', 
            index=False
        )
        print("✅ Carga de ref.objetivo_mensual completada.")
        print("\n*** PROCESO DE PYTHON FINALIZADO CON ÉXITO (AZURE) ***")

    except Exception as e:
        print(f"\n❌ ERROR DURANTE EL PROCESO DE CARGA A SQL: {e}")

else:
    print("❌ PROCESO DETENIDO. Error en la fase de EXTRACCIÓN desde Azure Blob.")

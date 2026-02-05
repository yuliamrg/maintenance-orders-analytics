# -*- coding: utf-8 -*-

# from google.colab import drive # Conexión con google drive
# from google.colab import auth # autenticación en Google
# from google.auth import default # Obtiene las credenciales predeterminadas de tu cuenta de Google

import os # Manipulación de rutas
import pandas as pd # Manipulación de datos
import matplotlib.pyplot as plt # Generador de gráficas
import seaborn as sns # Generador de gráficas
from datetime import datetime # Manipulación de fechas
import numpy as np
import unicodedata
from pandas.tseries.offsets import MonthEnd
import logging
from typing import List, Optional

# Logging (evita imprimir dataframes completos por defecto)
LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO").upper()
logging.basicConfig(
    level=LOG_LEVEL,
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
)
logger = logging.getLogger("limpieza_fac_ordenes")


def require_env(name: str, default: Optional[str] = None) -> str:
    """Obtiene una variable de entorno obligatoria (o usa default si se provee)."""
    value = os.getenv(name, default)
    if value is None or str(value).strip() == "":
        raise RuntimeError(f"Falta la variable de entorno requerida: {name}")
    return str(value)


def parse_csv_env(name: str) -> List[str]:
    """Lee una lista CSV desde una variable de entorno (por ejemplo: 'A,B,C')."""
    raw = os.getenv(name, "")
    return [x.strip() for x in raw.split(",") if x.strip()]


def strip_sede_prefix(series: pd.Series) -> pd.Series:
    """
    Elimina un prefijo/regex configurable en la columna 'Sede' si SEDE_PREFIX_REGEX está definido.
    Ejemplo: SEDE_PREFIX_REGEX=r"^<ORGANIZACION>, "
    """
    pattern = os.getenv("SEDE_PREFIX_REGEX", "").strip()
    if not pattern:
        return series
    try:
        return series.astype(str).str.replace(pattern, "", regex=True)
    except Exception as e:
        logger.warning("No se pudo aplicar SEDE_PREFIX_REGEX (%s): %s", pattern, e)
        return series



import gspread
from gspread_dataframe import set_with_dataframe

# Para autorizar prueba:
import io
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload
from google.oauth2 import service_account
from googleapiclient.discovery import build

"""## Funciones"""

def extraer_hoja_de_calculo(nombre_hoja, id):
    """
    Extrae una hoja de cálculo de Google Sheets a un DataFrame de pandas.
    """
    sh = gc.open_by_key(id)
    worksheet = sh.worksheet(nombre_hoja)
    return worksheet

def excel_a_df(file_id, sheet_name=None):
    # Descarga el binario y lo pasa a pandas en memoria
    req = drive.files().get_media(fileId=file_id, supportsAllDrives=True)
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, req)
    done = False
    while not done:
        status, done = downloader.next_chunk()
    buf.seek(0)
    return pd.read_excel(buf, sheet_name=sheet_name)  # .xlsx

def actualizar_hoja_de_calculo(hoja, data):
    """
    Actualiza una hoja de cálculo de Google Sheets con un DataFrame de pandas.
    """
    hoja.clear()
    set_with_dataframe(hoja, data)
    return "actualizado"

def eliminar_duplicados(data):
  logger.debug("limpieza de filas: ")
  logger.debug("valores de las filas antes de la limpieza: " )
  logger.debug("Shape: %s", getattr(data, "shape", None))
  data.drop_duplicates(inplace=True)
  logger.debug("valores de las filas despues de la limpieza:")
  logger.debug("Shape: %s", getattr(data, "shape", None))

def espacios_en_blanco(data):
  logger.debug("valores de las columnas antes de la limpieza:")
  logger.debug(data.columns)
  data.columns = data.columns.str.strip()
  logger.debug("valores de las columnas despues de la limpieza:")
  logger.debug(data.columns)

def eliminar_columnas_vacias(data):
  logger.debug("Columnas antes de la limpieza:", data.columns, {data.shape})

  # Recorrer todas las columnas y eliminar las que están completamente vacías
  columnas_vacias = [col for col in data.columns if data[col].isnull().all()]

  # Eliminar las columnas vacías
  data.drop(columns=columnas_vacias, inplace=True)

  # Mostrar las columnas restantes después de la limpieza
  logger.debug("Columnas eliminadas:", columnas_vacias)
  logger.debug("Columnas después de la limpieza:", data.columns, {data.shape})

"""# 2. Extracción de datos 🖼

## Configuración de la API de google para drive y sheets
"""

SCOPES = ["https://www.googleapis.com/auth/drive",
          "https://www.googleapis.com/auth/spreadsheets"]

SERVICE_ACCOUNT_FILE = (
    os.getenv("GOOGLE_SA_JSON_PATH") or os.getenv("GOOGLE_APPLICATION_CREDENTIALS")
)
if not SERVICE_ACCOUNT_FILE:
    raise RuntimeError(
        "Falta la ruta al JSON de la cuenta de servicio. "
        "Define GOOGLE_SA_JSON_PATH o GOOGLE_APPLICATION_CREDENTIALS."
    )

creds = service_account.Credentials.from_service_account_file(
    SERVICE_ACCOUNT_FILE,
    scopes=SCOPES,
)
gc = gspread.authorize(creds) # Autoriza el acceso a Google Sheets con las credenciales obtenidas

# Drive API con la misma credencial
drive = build("drive", "v3", credentials=creds)

"""## Variables Globales

### Variables de las hojas de excel
"""

# IDs de los archivos de excel guardados en drive
ID_ORDENES_PENDIENTES = require_env("ID_ORDENES_PENDIENTES")
ID_ORDENES_TERMINADAS = require_env("ID_ORDENES_TERMINADAS")
ID_UBICACIONES = require_env("ID_UBICACIONES")
ID_RESPONSABLES = require_env("ID_RESPONSABLES")
ID_SOLICITUDES_ABIERTAS = require_env("ID_SOLICITUDES_ABIERTAS")
ID_TODAS_LAS_SOLICITUDES = require_env("ID_TODAS_LAS_SOLICITUDES")
nombre_hojas_excel = "SheetName"

# Extraer la información de los archivos de excel que contienen la infomación actualizada
frame_ordenes_pendientes = excel_a_df(ID_ORDENES_PENDIENTES, nombre_hojas_excel)
frame_ordenes_terminadas = excel_a_df(ID_ORDENES_TERMINADAS, nombre_hojas_excel)
frame_ubicaciones = excel_a_df(ID_UBICACIONES, nombre_hojas_excel)
frame_responsables = excel_a_df(ID_RESPONSABLES, nombre_hojas_excel)
frame_solicitudes_abiertas = excel_a_df(ID_SOLICITUDES_ABIERTAS, nombre_hojas_excel)
frame_todas_las_solicitudes = excel_a_df(ID_TODAS_LAS_SOLICITUDES, nombre_hojas_excel)

# Crear set de datos combinados de ordenes para tratar
frame_ordenes_pendientes = frame_ordenes_pendientes.rename(columns={'Entidad / Sede': 'Sede'}) # renombrar la columna en frame_ordenes_pendientes
data = pd.concat([frame_ordenes_pendientes, frame_ordenes_terminadas], ignore_index=True) # crea el dataset de ordenes que se va a tratar

# Crea la nueva columna "Servicio / Ubicación" concatenando las columnas deseadas en data_ubicacion
frame_ubicaciones["Servicio / Ubicación"] = frame_ubicaciones["Torre"].astype(str) + ", " + frame_ubicaciones["Servicio"].astype(str) + ", " + frame_ubicaciones["Ubicación"].astype(str)

"""### Organizar frame de solicitudes"""

frame_solicitudes_abiertas = excel_a_df(ID_SOLICITUDES_ABIERTAS, nombre_hojas_excel)
frame_todas_las_solicitudes = excel_a_df(ID_TODAS_LAS_SOLICITUDES, nombre_hojas_excel)

# Combinar frames de solicitudes en uno solo
frame_todas_las_solicitudes = frame_todas_las_solicitudes.rename(columns={'Fecha de solicitud': 'Fecha'}) # renombrar la columna
frame_solicitudes_abiertas = frame_solicitudes_abiertas.rename(columns={'Entidad': 'Entidad / Sede'}) # renombrar la columna
frame_todas_las_solicitudes.drop(columns=["Modificar estado"], inplace=True) # eliminar la columna
frame_solicitudes_abiertas.drop(columns=["Órdenes"], inplace=True) # eliminar la columna

frame_solicitudes = pd.concat([frame_todas_las_solicitudes, frame_solicitudes_abiertas], ignore_index=True)
frame_solicitudes = frame_solicitudes.rename(columns={'Entidad / Sede': 'Sede'}) # renombrar la columna
frame_solicitudes["Sede"] = strip_sede_prefix(frame_solicitudes["Sede"])
frame_solicitudes['Fecha'] = pd.to_datetime(frame_solicitudes['Fecha'], errors='coerce') # Convertir la columna 'Fecha' a tipo datetime
fecha_actual = datetime.now() # Calcular el tiempo actual
frame_solicitudes['Horas_transcurridas'] = ((fecha_actual - frame_solicitudes['Fecha']).dt.total_seconds()).round(2) / 3600 # Crear la nueva columna con la diferencia en horas

"""### Variables de las hojas de calculo"""

# Variables para extraer hoja de calculo de solicitudes
spreadsheet_id_solicitudes = require_env("SPREADSHEET_ID_SOLICITUDES")
sheet_name_solicitudes = "SheetName"

# Variables para extaer hoja de calculo de ordenes
spreadsheet_id_ordenes = require_env("SPREADSHEET_ID_ORDENES")
sheet_name_ordenes = "SheetName"

# Variables para extraer hoja de calculo de ubicaciones
spreadsheet_id_ubicaciones = require_env("SPREADSHEET_ID_UBICACIONES")
sheet_name_sedes = "Sede"
sheet_name_torres = "Torre"
sheet_name_ubicaciones = "Ubicaciones"

# Variables para extraer hoja de calculo de responsables
spreadsheet_id_responsables = require_env("SPREADSHEET_ID_RESPONSABLES")
sheet_name_responsables = "Responsables"

# Llamar las hojas de calculo de google
data_ordenes_worksheet = extraer_hoja_de_calculo(sheet_name_ordenes, spreadsheet_id_ordenes)
data_sedes_worksheet = extraer_hoja_de_calculo(sheet_name_sedes, spreadsheet_id_ubicaciones)
data_torres_worksheet = extraer_hoja_de_calculo(sheet_name_torres, spreadsheet_id_ubicaciones)
data_ubicaciones_worksheet = extraer_hoja_de_calculo(sheet_name_ubicaciones, spreadsheet_id_ubicaciones)
data_responsables_worksheet = extraer_hoja_de_calculo(sheet_name_responsables, spreadsheet_id_responsables)
data_solicitudes_worksheet = extraer_hoja_de_calculo(sheet_name_solicitudes, spreadsheet_id_solicitudes)

# Actualizar la información de las hojas de calculo de google con los los datos de los archivos de excel
actualizar_hoja_de_calculo(data_responsables_worksheet, frame_responsables)
actualizar_hoja_de_calculo(data_ubicaciones_worksheet, frame_ubicaciones)
actualizar_hoja_de_calculo(data_solicitudes_worksheet, frame_solicitudes)

# datasets creados a partir de los datos de las hojas de calculo de google ya actualizadas
# data_sedes = pd.DataFrame(data_sedes_worksheet.get_all_records())
# data_torres = pd.DataFrame(data_torres_worksheet.get_all_records())
data_ubicaciones = pd.DataFrame(data_ubicaciones_worksheet.get_all_records())
data_responsables = pd.DataFrame(data_responsables_worksheet.get_all_records())
# data_solicitudes = pd.DataFrame(data_solicitudes_worksheet.get_all_records())

"""## Antigua forma de montar el disco para datos"""

# from google.colab import drive
# drive.mount('/content/drive')


# auth.authenticate_user() # inicia el proceso de autenticación en Googlefrom google.oauth2 import service_account

# Rutas de los datos que se van a tratar

# frames de excel requeridos para el tratamiento
# frame_ordenes_pendientes = pd.read_excel(ruta_ordenes_pendientes)
# frame_ordenes_terminadas = pd.read_excel(ruta_ordenes_terminadas)
# frame_ubicaciones = pd.read_excel(ruta_ubicaciones)
# frame_responsables = pd.read_excel(ruta_responsables)

"""# 3. Exploracion de los datos 🤿


"""### Vision Inicial general"""

# @title
logger.debug(data.shape) # Cantidad de filas y columnas
data.head() # Titulos de las columnas y primeros registros

"""### Informacion del Data Frame Ver cuales columnas son categoricas y cuales son numericas"""

# @title
data.info()

"""### Describir las caracteristicas de las columnas numericas"""

# @title
data.describe()

"""### Graficar para identificar outsiders en variables numericas"""

# @title
#Genera plot individual para las variables numericas
cols_num = ['Número', 'Horas de trabajo']

fig, ax = plt.subplots(nrows=2, ncols=1, figsize=(8,10))
fig.subplots_adjust(hspace=0.5)

for i, col in enumerate(cols_num):
  sns.boxplot(x=col, data=data, ax=ax[i])
  ax[i].set_title(col)

# Create a histogram with a kernel density estimate (KDE) curve
plt.figure(figsize=(10, 6))
sns.histplot(data=data, x='Horas de trabajo', kde=True)
plt.title('Distribución de Horas de Trabajo')
plt.xlabel('Horas de Trabajo')
plt.ylabel('Frecuencia')
plt.show()

"""### Revisar cuantos subniveles tienen las columnas categoricas"""

# @title
cols_cat = ['Estado', 'Equipo', 'Tipo de solicitud', 'Responsable', 'Sede', 'Ubicación', 'Tipo de servicio',
            'Recibió', 'Causa de falla']
for col in cols_cat:
  logger.debug(f'Columna {col}: {data[col].nunique()} subniveles')

"""### Graficar los subniveles por cada variable categorica"""

# @title
cols_cat = ['Estado', 'Tipo de servicio']

fig, ax = plt.subplots(nrows=10, ncols=1, figsize=(10,30))
fig.subplots_adjust(hspace=1)

for i, col in enumerate(cols_cat):
  sns.countplot(x=col, data=data, ax=ax[i])
  ax[i].set_title(col)
  ax[i].set_xticklabels(ax[i].get_xticklabels(), rotation=30)

"""# 4. Limpieza de datos 🎇

### Limpieza Preliminar básica

Limpieza a data ordenes
"""

eliminar_duplicados(data) # Eliminar duplicados
espacios_en_blanco(data) # Eliminar espacios en blanco
eliminar_columnas_vacias(data) # Eliminar columnas vacias

"""Limpieza a data demas dataframe"""

eliminar_duplicados(data_ubicaciones) # Eliminar duplicados
espacios_en_blanco(data_ubicaciones) # Eliminar espacios en blanco
eliminar_columnas_vacias(data_ubicaciones) # Eliminar columnas vacias

"""### Manejar valores nulos

Verificar columnas con valores nulos
"""

logger.debug("Valores nulos antes de limpieza:")

logger.debug(data.isnull().sum())

"""Elimina los valores nulos de las columnas con excepciones para tratarlas de forma particular"""

logger.debug("Valores nulos antes de limpieza:")
logger.debug(data.isnull().sum())

excepciones = ["Ubicación", "Última observación", "Descripción del trabajo", "Horas de trabajo",
               "Fecha fin. T", "Fecha finaliza orden", "Recibió", "Causa de falla", "Costo repuesto"]

for columna in data.columns:
    if columna not in excepciones:  # Solo elimina nulos si la columna NO está en la lista de excepciones
        data = data.dropna(subset=[columna])

# Mostrar cantidad de valores nulos después de la limpieza
logger.debug("Valores nulos después de limpieza:")
logger.debug(data.isnull().sum())

"""Limpiar la columna 'Sede'"""

logger.debug(f'Columna Sedes antes: {data["Sede"].nunique()} subniveles')

data["Sede"] = strip_sede_prefix(data["Sede"])

logger.debug(f'Columna Sedes despues: {data["Sede"].nunique()} subniveles')

"""Reemplazar nulos de 'Ubicación' por 'Sin ubicación'"""

logger.debug("Salida de depuración omitida (potencialmente sensible).")

logger.debug("Valores nulos en 'Ubicación' antes de la limpieza:", data["Ubicación"].isnull().sum())

# Identify rows where 'Ubicación' is currently null
ubicacion_null_mask = data["Ubicación"].isnull()

# Reemplazar valores nulos sin usar inplace=True para evitar el warning
data["Ubicación"] = data["Ubicación"].fillna("SIN UBICACION")

# For the rows where 'Ubicación' was null, set 'Sede' to 'sin sede'
data.loc[ubicacion_null_mask, "Sede"] = "SIN SEDE"


logger.debug("Valores nulos en 'Ubicación' después de la limpieza:", data["Ubicación"].isnull().sum())

"""Reemplazar nulos de 'Última observación' por "Ninguna"
"""

logger.debug("Valores nulos en 'Última observación' antes de la limpieza:", data["Última observación"].isnull().sum())

data["Última observación"] = data["Última observación"].fillna("Ninguna")

logger.debug("Valores nulos en 'Última observación' después de la limpieza:", data["Última observación"].isnull().sum())

"""Reemplazar nulos de 'Descripción del trabajo' por "Ninguna"
"""

logger.debug("Valores nulos en 'Descripción del trabajo' antes de la limpieza:", data["Descripción del trabajo"].isnull().sum())

data["Descripción del trabajo"] = data["Descripción del trabajo"].fillna("Ninguna")

logger.debug("Valores nulos en 'Descripción del trabajo' después de la limpieza:", data["Descripción del trabajo"].isnull().sum())

"""Reemplazar nulos de 'Horas de trabajo'"""

logger.debug("Valores nulos en 'Horas de trabajo' antes de la limpieza:", data["Horas de trabajo"].isnull().sum())

data["Horas de trabajo"] = data["Horas de trabajo"].fillna(0)

logger.debug("Valores nulos en 'Horas de trabajo' después de la limpieza:", data["Horas de trabajo"].isnull().sum())

"""Reemplazar nulos de 'Fecha fin. T' y 'Fecha finaliza orden' por la fecha actual o por 'Fecha inicia orden'"""

logger.debug("Valores nulos en 'Fecha fin. T' antes de la limpieza:", data["Fecha fin. T"].isnull().sum())
logger.debug("Valores nulos en 'Fecha finaliza orden' antes de la limpieza:", data["Fecha finaliza orden"].isnull().sum())

# Reemplazar valores nulos sin usar inplace=True para evitar el warning
data["Fecha finaliza orden"] = data["Fecha finaliza orden"].fillna(data["Fecha inicia orden"])
data["Fecha fin. T"] = data["Fecha fin. T"].fillna(data["Fecha inicia orden"])

logger.debug("Valores nulos en 'Fecha fin. T' después de la limpieza:", data["Fecha fin. T"].isnull().sum())
logger.debug("Valores nulos en 'Fecha finaliza orden' después de la limpieza:", data["Fecha finaliza orden"].isnull().sum())

"""Reemplazar nulos de 'Causa de falla' por "No especifica"
"""

logger.debug("Valores nulos en 'Causa de falla' antes de la limpieza:", data["Causa de falla"].isnull().sum())

data["Causa de falla"] = data["Causa de falla"].fillna("No especifica")

logger.debug("Valores nulos en 'Causa de falla' después de la limpieza:", data["Causa de falla"].isnull().sum())

"""Reemplazar nulos de 'Recibió' por "No recibido"
"""

logger.debug("Valores nulos en 'Recibió' antes de la limpieza:", data["Recibió"].isnull().sum())

data["Recibió"] = data["Recibió"].fillna("No recibido")

logger.debug("Valores nulos en 'Recibió' después de la limpieza:", data["Recibió"].isnull().sum())

"""Verificar columnas con valores nulos después de la limpieza"""

logger.debug("Valores nulos después de limpieza:")

logger.debug(data.isnull().sum())

"""### Eliminar outsiders 'Número' < 50000"""

logger.debug("Valores de 'Número' antes de la limpieza", data["Número"].count())

data = data[data["Número"] > 50000]

logger.debug("Valores de 'Número' después de la limpieza", data["Número"].count())

"""### Reemplazar outsiders 'Horas de trabajo' > 2000, por 120"""

media_horas_trabajo = int(data["Horas de trabajo"].mean())
responsables_filtros = parse_csv_env("RESPONSABLES_FILTRO_HORAS_2000")
# Reemplazar por la media:
if responsables_filtros:
    data.loc[(data["Horas de trabajo"] >= 2000) & (data["Responsable"].isin(responsables_filtros)), "Horas de trabajo"] = 120

# Verificar si el cambio se ha realizado
logger.debug("Valores de 'Horas de trabajo' reemplazados por la media donde corresponde:")
logger.debug("Salida de depuración omitida (potencialmente sensible).")

"""### Reemplazar outsiders 'Horas de trabajo' > 2640, por 480"""

media_horas_trabajo = int(data["Horas de trabajo"].mean())
responsables_filtros = parse_csv_env("RESPONSABLES_FILTRO_HORAS_2640")
# Eliminar
# Condición para eliminar registros
# data = data[~((data["Horas de trabajo"] > 620) & (data["Responsable"].isin(responsables_filtros)))]
# Reemplazar por la media:
if responsables_filtros:
    data.loc[(data["Horas de trabajo"] > 2640) & (data["Responsable"].isin(responsables_filtros)), "Horas de trabajo"] = 480

# Verificar si el cambio se ha realizado
logger.debug("Valores de 'Horas de trabajo' reemplazados por la media donde corresponde:")
logger.debug("Salida de depuración omitida (potencialmente sensible).")

"""# 5. Tranformacion de los datos 🎭

## Creando columna 'Tipo de trabajo'
"""

# Asigna "Preventivo" a las filas en las que 'Origen' contenga "conograma"
data.loc[data["Origen"].str.contains("Cronograma", case=False, na=False), "Tipo de trabajo"] = "Preventivo"

# Asigna "Correctivo" a las filas en las que 'Origen' contenga "Solicitud"
data.loc[data["Origen"].str.contains("Solicitud", case=False, na=False), "Tipo de trabajo"] = "Correctivo"

"""## Creando columna 'Tipo de orden'"""

# Crea una lista con los nombres completos de los responsables internos
responsables_internos = data_responsables['Nombres de usuario'] + ' ' + data_responsables['Apellidos']

# Crea la nueva columna 'tipo de orden' y establece el valor predeterminado en 'externa'
data['tipo de orden'] = 'externa'

# Actualiza la columna 'tipo de orden' a 'interna' si el responsable está en la lista de responsables internos
# Iterar sobre las filas de data
for index, row in data.iterrows():
  if row["Responsable"] in responsables_internos.values:  # row[columna] para acceder a los valores en la fila
    data.at[index, "tipo de orden"] = "interna"

"""## Cambia 'Tipo de servicio' de las ordenes que estan creadas en trello"""

data.loc[data["Descripción"].str.contains("trello", case=False, na=False), "Tipo de servicio"] = "Trello"

"""## Cambiar 'Estado' con 'cerrado sin ejecutar' y 'reprogramada' por 'Anulada'"""

# Crear una máscara para filas donde "Estado" es "Cerrado sin ejecutar" o "Reprogramada"
mask = (data["Estado"] == "Cerrado sin ejecutar") | (data["Estado"] == "Reprogramada")

# Reemplazar los valores de "Estado" por "Anulada" en las filas que cumplan la condición
data.loc[mask, "Estado"] = "Anulada"

"""## Cambiar fecha finaliza orden en preventivo, por fecha final de mes de fecha inicia orden"""

# Aseguramos que las columnas de fecha estén en formato datetime
data["Fecha de solicitud"] = pd.to_datetime(data["Fecha de solicitud"], errors="coerce")
data["Fecha inicia orden"] = pd.to_datetime(data["Fecha inicia orden"], errors="coerce")
data["Fecha fin. T"] = pd.to_datetime(data["Fecha fin. T"], errors="coerce")
data["Fecha finaliza orden"] = pd.to_datetime(data["Fecha finaliza orden"], errors="coerce")

# Filtramos las filas con Tipo de trabajo = "Preventivo"
mask_preventivo = data["Tipo de trabajo"] == "Preventivo"

# Función para calcular la fecha final según el estado
def ajustar_fecha(row):
    if row["Estado"] == "Terminada":
        # Si ya está en el mismo mes que Fecha inicia orden, se deja
        if row["Fecha finaliza orden"].month == row["Fecha inicia orden"].month and \
           row["Fecha finaliza orden"].year == row["Fecha inicia orden"].year:
            return row["Fecha finaliza orden"]
        else:
            # Si no, poner el último día del mes de Fecha inicia orden
            return row["Fecha inicia orden"] + MonthEnd(0)
    elif row["Estado"] == "Anulada":
        # Siempre último día del mes de Fecha inicia orden
        return row["Fecha inicia orden"] + MonthEnd(0)
    else:
        # Si no es ninguno de los casos, se mantiene la fecha
        return row["Fecha finaliza orden"]

# Aplicamos solo a las filas preventivas
data.loc[mask_preventivo, "Fecha finaliza orden"] = data.loc[mask_preventivo].apply(ajustar_fecha, axis=1)
data.loc[mask_preventivo, "Fecha fin. T"] = data.loc[mask_preventivo, "Fecha finaliza orden"]

# Aseguramos que queden como datetime
data["Fecha finaliza orden"] = pd.to_datetime(data["Fecha finaliza orden"])
data["Fecha fin. T"] = pd.to_datetime(data["Fecha fin. T"])

logger.debug("Salida de depuración omitida (potencialmente sensible).")

"""# Pruebas"""

# # -*- coding: utf-8 -*-
# import pandas as pd
# import re
# import unicodedata

# def normalize(s):
#     """Mayúsculas, sin tildes, espacios/puntuación normalizados."""
#     if pd.isna(s):
#         return ""
#     s = str(s).upper().strip()
#     s = unicodedata.normalize("NFD", s)
#     s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")  # sin acentos
#     # normaliza separadores y espacios
#     s = re.sub(r"[·;|/]+", " ", s)
#     s = re.sub(r"\s*-\s*", " ", s)
#     s = re.sub(r"\s*,\s*", ", ", s)
#     s = re.sub(r"\s+", " ", s).strip()
#     return s

# def build_index(frame_ubicaciones: pd.DataFrame):
#     """Prepara índices normalizados para búsqueda por inclusión."""
#     f = frame_ubicaciones.copy()

#     # columnas esperadas: 'Torre','Servicio','Ubicación'
#     for col in ["Torre","Servicio","Ubicación"]:
#         if col not in f.columns:
#             raise ValueError(f"Falta la columna {col} en frame_ubicaciones")

#     f["torre_n"]     = f["Torre"].map(normalize)
#     f["servicio_n"]  = f["Servicio"].map(normalize)
#     f["ubicacion_n"] = f["Ubicación"].map(normalize)

#     # opciones ordenadas por longitud (preferimos matches más específicos)
#     torres = sorted(f["torre_n"].unique().tolist(), key=len, reverse=True)
#     servicios_by_torre = {
#         t: sorted(f.loc[f["torre_n"] == t, "servicio_n"].unique().tolist(), key=len, reverse=True)
#         for t in torres
#     }
#     ubic_by_ts = {}
#     for t in torres:
#         for s in servicios_by_torre[t]:
#             ubic_by_ts[(t, s)] = sorted(
#                 f.loc[(f["torre_n"] == t) & (f["servicio_n"] == s), "ubicacion_n"].unique().tolist(),
#                 key=len, reverse=True
#             )

#     # mapeos a forma canónica (con mayúsculas/minúsculas originales)
#     canon = f[["torre_n","servicio_n","ubicacion_n","Torre","Servicio","Ubicación"]].drop_duplicates()
#     back_torre    = {r.torre_n: r.Torre for r in canon.itertuples()}
#     back_servicio = {(r.torre_n, r.servicio_n): r.Servicio for r in canon.itertuples()}
#     back_ubic     = {(r.torre_n, r.servicio_n, r.ubicacion_n): r.Ubicación for r in canon.itertuples()}

#     return {
#         "torres": torres,
#         "servicios_by_torre": servicios_by_torre,
#         "ubic_by_ts": ubic_by_ts,
#         "back_torre": back_torre,
#         "back_servicio": back_servicio,
#         "back_ubic": back_ubic,
#     }

# def first_in_text(options, text):
#     """Devuelve el primer elemento de options que aparezca como substring en text."""
#     for opt in options:
#         if opt and opt in text:
#             return opt
#     return None

# def resolver_tripleta(ub_str, idx):
#     """
#     Intenta encontrar (Torre, Servicio, Ubicación) a partir del texto de data['Ubicación'].
#     Devuelve (torre, servicio, ubicacion) donde alguno puede ser None si no se logró.
#     """
#     ub_n = normalize(ub_str)
#     if not ub_n or ub_n == "SIN UBICACION":
#         return (None, None, None)

#     # 1) Buscar TORRE
#     torre_n = first_in_text(idx["torres"], ub_n)
#     if not torre_n:
#         return (None, None, None)
#     torre = idx["back_torre"][torre_n]

#     # 2) Buscar SERVICIO dentro de la torre encontrada
#     servicio_n = first_in_text(idx["servicios_by_torre"][torre_n], ub_n)
#     if not servicio_n:
#         return (torre, None, None)
#     servicio = idx["back_servicio"][(torre_n, servicio_n)]

#     # 3) Buscar UBICACIÓN concreta para (torre, servicio)
#     ubic_n = first_in_text(idx["ubic_by_ts"].get((torre_n, servicio_n), []), ub_n)
#     if not ubic_n:
#         return (torre, servicio, None)
#     ubic = idx["back_ubic"][(torre_n, servicio_n, ubic_n)]

#     return (torre, servicio, ubic)

# def rellenar_sede_y_ubicacion(data: pd.DataFrame, frame_ubicaciones: pd.DataFrame) -> pd.DataFrame:
#     """
#     - Solo procesa filas con data['Sede'] == 'PRINCIPAL'.
#     - Si encuentra Torre+Servicio+Ubicación en 'data.Ubicación' según 'frame_ubicaciones':
#         * data['Sede'] = Torre
#         * data['Ubicación'] = "Torre, Servicio, Ubicación" (canónica)
#     - Si encuentra solo Torre (o Torre+Servicio):
#         * data['Sede'] = Torre
#         * data['Ubicación'] se deja como está (no inventamos la ubicación exacta).
#     - Si no encuentra nada:
#         * data['Sede'] = 'SIN SEDE'
#         * data['Ubicación'] = 'SIN UBICACION'
#     """
#     if "Sede" not in data.columns or "Ubicación" not in data.columns:
#         raise ValueError("Faltan columnas 'Sede' o 'Ubicación' en data")

#     idx = build_index(frame_ubicaciones)
#     out = data.copy()

#     mask = out["Sede"].astype(str).str.upper().eq("PRINCIPAL")
#     principal_idx = out.index[mask]

#     for i in principal_idx:
#         torre, servicio, ubic = resolver_tripleta(out.at[i, "Ubicación"], idx)

#         if torre and servicio and ubic:
#             # match completo => normalizamos ambos campos
#             out.at[i, "Sede"] = torre
#             out.at[i, "Ubicación"] = f"{torre}, {servicio}, {ubic}"
#         elif torre:
#             # match parcial (al menos Torre): solo actualizamos Sede
#             out.at[i, "Sede"] = torre
#             # Ubicación se deja como viene (podría contener más pistas útiles)
#         else:
#             # sin match
#             out
#             out.at[i, "Sede"] = "SIN SEDE"
#             # out.at[i, "Ubicación"] = "SIN UBICACION"

#     return out

# data y frame_ubicaciones ya son DataFrames
# data = rellenar_sede_y_ubicacion(data, frame_ubicaciones)

"""# 6. Exportar datos tratados ✅

## Crear un nuevo documento de los datos limpios
"""

OUTPUT_DIR = os.getenv("OUTPUT_DIR", "./outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)
ruta = OUTPUT_DIR
# Obtener la fecha actual en formato 'YYYY-MM-DD'
fecha_actual = datetime.today().strftime('%Y-%m-%d')

# Crear el nuevo nombre del archivo
nombre_nuevo = f"{fecha_actual}_output_fac_ordenes.xlsx"

ruta_nueva = os.path.join(ruta, nombre_nuevo)

# Guardar el DataFrame modificado en el nuevo archivo de Excel
data.to_excel(ruta_nueva, index=False)
# data_filtrada.to_excel(ruta_nueva, index=False)
logger.info("Archivo guardado como: %s", ruta_nueva)

"""## Sobreescribir en la hoja de calculo fac_ordenes"""

# Limpiar la hoja actual
data_ordenes_worksheet.clear()

# Sobreescribir los datos nuevos
set_with_dataframe(data_ordenes_worksheet, data)
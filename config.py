"""
Archivo de configuración para el script de procesamiento de Excel.

Este archivo contiene todos los valores codificados utilizados en el script, como rutas de archivos,
mapeos de columnas y nombres de hojas. Centralizar la configuración en este archivo
hace que el script sea más flexible y fácil de mantener.
"""
from pathlib import Path

# --- Rutas de Archivos ---
# Utiliza una ruta relativa al directorio de trabajo actual.
BASE_PATH = Path.cwd()
MASTER_FILE = BASE_PATH / "MASTER_SU_SALUD.xlsx"
DATA_FILE = BASE_PATH / "trama_enviada.xlsx"
OUTPUT_FILE = BASE_PATH / "SUSALUD_INF.xlsx"

# --- Mapeo de Columnas ---
# Mapea los nombres de las columnas del archivo de datos sin procesar al archivo maestro.
COLUMN_MAPPING = {
    'NRO H.C.': 'HISTORIA CLINICA',
    'NRO DOC': 'NUMERO DOCUMENTO DEL PACIENTE',
    'NOMBRE PACIENTE': 'APELLIDOS  NOMBRES',
    'SEXO': 'SEXO',
    'EDAD': 'EDAD',
    'FINANCIADOR': 'SEGURO',
    'UPS ORIGEN': 'SERVICIO DE ASISTENCIA DE ORIGEN',
    'COD. UNICO DESTINO': 'CODIGO IPRESS',
    'IPRESS DESTINO': 'CENTRO DE ASISTENCIA DE DESTINO',
    'ESPECIALIDAD': 'SERVICIO DE ASISTENCIA DE DESTINO',
    'DES CIEX/CPT': 'DIAGNOSTICO PRINCIPAL MOTIVO DE REFERENCIA',
    'COD CIEX/CPT': 'COD. CIE 10',
    'TIPO DIAG.': 'TIPO DE DX.',
    'FECHA. REGISTRO': 'FECHA DE EXTENSION DE REFERENCIA'
}

# --- Procesamiento de Datos ---
# Una lista de columnas que deben estar presentes en el archivo de datos sin procesar.
REQUIRED_COLUMNS = ['NRO REFERENCIA', 'EST. REFERENCIA', 'UPS DESTINO']
# El nombre de la hoja en el archivo de datos sin procesar.
SHEET_NAME = 'Trama Referencias y contrarefer'
# El número de fila del encabezado en el archivo de datos sin procesar.
HEADER_ROW = 5
# El número de fila donde comienzan los datos en el archivo de salida.
START_ROW = 9

# --- Nombres de Columnas ---
# Los nombres de las columnas utilizadas en el script.
UPS_DESTINO_COLUMN = 'UPS DESTINO'
EST_REFERENCIA_COLUMN = 'EST. REFERENCIA'
NRO_REFERENCIA_COLUMN = 'NRO REFERENCIA'
EDAD_COLUMN = 'EDAD'
FECHA_REGISTRO_COLUMN = 'FECHA. REGISTRO'
GRUPO_ETAREO_COLUMN = 'GRUPO ETAREO'
CATEGORIA_COLUMN = 'CATEGORIA'
CORRELATIVO_OTORGATIVO_COLUMN = 'CORRELATIVO OTORGATIVO'
FECHA_EXTENSION_COLUMN = 'FECHA DE EXTENSION DE REFERENCIA'
FECHA_TRAMITE_COLUMN = 'FECHA DE TRAMITE  O SOLICITUD DE LA REFERENCIA'
SEXO_COLUMN = 'SEXO'
NRO_DOC_COLUMN = 'NRO DOC'

# --- Nombres de Hojas ---
# Los nombres de las hojas en el archivo de salida.
EMERGENCIA_SHEET = 'EMERGENCIA'
CONSULTA_EXTERNA_SHEET = 'CONSULTA EXTERNA'

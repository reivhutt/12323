"""
Utilidades de procesamiento de datos para el script de procesamiento de Excel.

Este módulo proporciona funciones para limpiar los datos, asignar grupos de edad,
y dividir los datos en diferentes hojas.
"""
import pandas as pd
import config
import logging
from typing import Tuple, Union

def assign_grupo_etareo(edad: Union[int, float, str]) -> str:
    """
    Asigna un grupo de edad basado en la edad dada.

    Args:
        edad: La edad de la persona.

    Returns:
        Una cadena que representa el grupo de edad.
    """
    if pd.isna(edad) or edad == '':
        return ''
    try:
        edad = int(float(edad))
        if edad <= 11:
            return 'N'
        elif 12 <= edad <= 17:
            return 'A'
        elif 18 <= edad <= 29:
            return 'J'
        elif 30 <= edad <= 59:
            return 'AD'
        else:
            return 'AM'
    except (ValueError, TypeError) as e:
        logging.warning(f"⚠️ No se pudo convertir la edad a un número: {edad}. Error: {e}")
        return ''

def sort_by_fecha_dia(data: pd.DataFrame) -> pd.DataFrame:
    """
    Ordena el DataFrame por la columna de fecha.

    Args:
        data: El DataFrame a ordenar.

    Returns:
        El DataFrame ordenado.
    """
    if config.FECHA_REGISTRO_COLUMN in data.columns:
        data['fecha_obj'] = pd.to_datetime(data[config.FECHA_REGISTRO_COLUMN], errors='coerce')
        valid_dates = data[data['fecha_obj'].notna()].copy()
        valid_dates.sort_values(by='fecha_obj', inplace=True)
        invalid_dates = data[data['fecha_obj'].isna()]
        data = pd.concat([valid_dates, invalid_dates], ignore_index=True)
        data.drop(columns=['fecha_obj'], inplace=True)
    return data

def clean_data(raw_data: pd.DataFrame) -> pd.DataFrame:
    """
    Limpia los datos sin procesar eliminando filas y duplicados innecesarios.

    Args:
        raw_data: El DataFrame sin procesar a limpiar.

    Returns:
        El DataFrame limpio.

    Raises:
        ValueError: Si falta alguna de las columnas requeridas.
    """
    logging.info("🧹 Limpiando datos...")
    missing_columns = [col for col in config.REQUIRED_COLUMNS if col not in raw_data.columns]
    if missing_columns:
        logging.error(f"❌ Columnas faltantes: {missing_columns}")
        raise ValueError(f"Columnas faltantes: {missing_columns}")

    original_count = len(raw_data)
    cleaned_data = raw_data[raw_data[config.EST_REFERENCIA_COLUMN] != 'ANULADO'].copy()
    anulados_removed = original_count - len(cleaned_data)

    before_duplicates = len(cleaned_data)
    cleaned_data = cleaned_data.drop_duplicates(subset=[config.NRO_REFERENCIA_COLUMN], keep='first')
    duplicates_removed = before_duplicates - len(cleaned_data)

    cleaned_data[config.GRUPO_ETAREO_COLUMN] = cleaned_data[config.EDAD_COLUMN].apply(assign_grupo_etareo)
    cleaned_data = sort_by_fecha_dia(cleaned_data)

    logging.info(f"📊 Registros anulados eliminados: {anulados_removed}")
    logging.info(f"📊 Duplicados eliminados: {duplicates_removed}")
    logging.info(f"✅ Datos limpios: {len(cleaned_data)} registros restantes")
    return cleaned_data

def split_by_ups_destino(cleaned_data: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Divide los datos en DataFrames de emergencia y consulta externa.

    Args:
        cleaned_data: El DataFrame limpio a dividir.

    Returns:
        Una tupla que contiene los DataFrames de emergencia y consulta externa.

    Raises:
        KeyError: Si no se encuentra la columna 'UPS DESTINO' en los datos.
    """
    logging.info("📂 Separando datos por UPS DESTINO...")
    try:
        emergencia_data = cleaned_data[
            cleaned_data[config.UPS_DESTINO_COLUMN].str.contains('EMERGENCIA', case=False, na=False)
        ].copy()
        consulta_data = cleaned_data[
            ~cleaned_data[config.UPS_DESTINO_COLUMN].str.contains('EMERGENCIA', case=False, na=False)
        ].copy()
        logging.info(f"🚨 Registros EMERGENCIA: {len(emergencia_data)}")
        logging.info(f"🏥 Registros CONSULTA EXTERNA: {len(consulta_data)}")
        return emergencia_data, consulta_data
    except KeyError as e:
        logging.error(f"❌ La columna '{config.UPS_DESTINO_COLUMN}' no se encontró en los datos.")
        raise e

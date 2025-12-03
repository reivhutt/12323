"""
Utilidades de manejo de archivos para el script de procesamiento de Excel.

Este módulo proporciona funciones para validar rutas de archivos, cargar datos de archivos de Excel,
y guardar la salida final.
"""
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
import logging
from typing import Union

def validate_files(master_file: Path, data_file: Path) -> bool:
    """
    Valida la existencia de los archivos maestro y de datos.

    Args:
        master_file: La ruta al archivo maestro.
        data_file: La ruta al archivo de datos.

    Returns:
        True si ambos archivos existen, False en caso contrario.

    Raises:
        FileNotFoundError: Si el archivo maestro o de datos no existe.
    """
    logging.info("🔍 Validando archivos...")
    if not master_file.exists():
        logging.error(f"❌ No se encontró el archivo maestro: {master_file}")
        raise FileNotFoundError(f"No se encontró el archivo maestro: {master_file}")
    if not data_file.exists():
        logging.error(f"❌ No se encontró el archivo de datos: {data_file}")
        raise FileNotFoundError(f"No se encontró el archivo de datos: {data_file}")
    logging.info("✅ Archivos encontrados correctamente")
    return True

def load_data(data_file: Path, sheet_name: str, header: int) -> pd.DataFrame:
    """
    Carga datos del archivo y hoja de Excel especificados.

    Args:
        data_file: La ruta al archivo de datos.
        sheet_name: El nombre de la hoja a cargar.
        header: El número de fila del encabezado.

    Returns:
        Un DataFrame de pandas que contiene los datos cargados.

    Raises:
        FileNotFoundError: Si el archivo de datos no existe.
        ValueError: Si hay un error al cargar los datos.
    """
    logging.info("📊 Cargando datos de la trama...")
    try:
        raw_data = pd.read_excel(data_file, sheet_name=sheet_name, header=header)
        logging.info(f"✅ Datos cargados: {len(raw_data)} registros encontrados")
        logging.info(f"📋 Columnas disponibles: {list(raw_data.columns)}")
        return raw_data
    except FileNotFoundError:
        logging.error(f"❌ El archivo de datos no se encontró en la ruta: {data_file}")
        raise
    except Exception as e:
        logging.error(f"❌ Error al cargar datos: {e}")
        raise ValueError(f"Error al cargar datos: {e}")

def save_workbook(workbook, output_file: Path) -> bool:
    """
    Guarda el libro de trabajo en el archivo de salida especificado.

    Args:
        workbook: El libro de trabajo a guardar.
        output_file: La ruta al archivo de salida.

    Returns:
        True si el libro de trabajo se guardó correctamente, False en caso contrario.

    Raises:
        IOError: Si hay un error al guardar el libro de trabajo.
    """
    try:
        workbook.save(output_file)
        workbook.close()
        logging.info(f"✅ Archivo guardado exitosamente: {output_file}")
        logging.info("🎨 Formato maestro preservado completamente")
        return True
    except Exception as e:
        logging.error(f"❌ Error al guardar archivo: {e}")
        raise IOError(f"Error al guardar archivo: {e}")

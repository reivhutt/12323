"""
Utilidades de escritura de Excel para el script de procesamiento de Excel.

Este módulo proporciona funciones para encontrar las posiciones de los encabezados, formatear datos,
y llenar las hojas con los datos procesados.
"""
import pandas as pd
import config
from openpyxl.worksheet.worksheet import Worksheet
import logging
from typing import Union

def find_header_positions(worksheet: Worksheet) -> dict:
    """
    Encuentra las posiciones de los encabezados en la hoja de trabajo.

    Args:
        worksheet: La hoja de trabajo en la que buscar los encabezados.

    Returns:
        Un diccionario que mapea los nombres de los encabezados a sus posiciones de columna.
    """
    logging.info("🔍 Buscando posiciones de encabezados en el maestro...")
    header_positions = {}
    for col_idx in range(1, worksheet.max_column + 1):
        cell_value = worksheet.cell(row=config.HEADER_ROW + 3, column=col_idx).value
        if cell_value:
            cell_value_clean = str(cell_value).strip()
            header_positions[cell_value_clean] = col_idx
    logging.info(f"📋 Encabezados encontrados: {list(header_positions.keys())}")
    return header_positions

def format_date(date_value: any) -> Union[str, any]:
    """
    Formatea un valor de fecha a DD/MM/YYYY.

    Args:
        date_value: El valor de fecha a formatear.

    Returns:
        La cadena de fecha formateada, o el valor original si el formato falla.
    """
    if pd.isna(date_value) or date_value is None:
        return None
    try:
        if hasattr(date_value, 'strftime'):
            return date_value.strftime('%d/%m/%Y')
        if isinstance(date_value, str):
            for fmt in ['%Y-%m-%d', '%d/%m/%Y', '%m/%d/%Y', '%Y/%m/%d']:
                try:
                    date_obj = pd.to_datetime(date_value, format=fmt)
                    return date_obj.strftime('%d/%m/%Y')
                except:
                    continue
            date_obj = pd.to_datetime(date_value)
            return date_obj.strftime('%d/%m/%Y')
        date_obj = pd.to_datetime(date_value)
        return date_obj.strftime('%d/%m/%Y')
    except Exception as e:
        logging.warning(f"⚠️ Error formateando fecha {date_value}: {e}")
        return date_value

def format_sexo(sexo_value: any) -> Union[str, any]:
    """
    Formatea el valor del sexo a 'M' o 'F'.

    Args:
        sexo_value: El valor del sexo a formatear.

    Returns:
        La cadena de sexo formateada, o el valor original si el formato falla.
    """
    if pd.isna(sexo_value) or sexo_value is None:
        return None
    try:
        sexo_str = str(sexo_value).upper().strip()
        if sexo_str in ['MASCULINO', 'HOMBRE', 'M', 'MALE']:
            return 'M'
        elif sexo_str in ['FEMENINO', 'MUJER', 'F', 'FEMALE']:
            return 'F'
        else:
            if sexo_str.startswith('M'):
                return 'M'
            elif sexo_str.startswith('F'):
                return 'F'
            else:
                return sexo_str
    except Exception as e:
        logging.warning(f"⚠️ Error formateando sexo {sexo_value}: {e}")
        return sexo_value

def fill_sheet_data(worksheet: Worksheet, data: pd.DataFrame, sheet_name: str, column_mapping: dict) -> bool:
    """
    Llena la hoja de trabajo con los datos dados.

    Args:
        worksheet: La hoja de trabajo a llenar.
        data: El DataFrame que contiene los datos.
        sheet_name: El nombre de la hoja.
        column_mapping: Un diccionario que mapea los nombres de las columnas originales a los nuevos nombres de las columnas.

    Returns:
        True si la hoja se llenó correctamente, False en caso contrario.

    Raises:
        Exception: Si hay un error al llenar la hoja.
    """
    logging.info(f"📝 Llenando datos en hoja {sheet_name}...")
    try:
        header_positions = find_header_positions(worksheet)

        data_to_position = {}
        for original_col, mapped_col in column_mapping.items():
            if original_col in data.columns:
                for header, position in header_positions.items():
                    if header == mapped_col:
                        data_to_position[original_col] = position
                        break

        grupo_etareo_pos = None
        for col_idx in range(1, worksheet.max_column + 1):
            cell_value = worksheet.cell(row=8, column=col_idx).value
            if cell_value and str(cell_value).strip() == config.GRUPO_ETAREO_COLUMN:
                grupo_etareo_pos = col_idx
                break

        for idx, (_, row_data) in enumerate(data.iterrows()):
            current_row = config.START_ROW + idx
            for original_col, col_position in data_to_position.items():
                value = row_data[original_col]
                if pd.isna(value):
                    value = None
                else:
                    if original_col == config.NRO_DOC_COLUMN:
                        try:
                            numeric_value = int(float(value))
                            value = f"{numeric_value:08d}"
                        except:
                            value = str(value).zfill(8)
                    elif original_col == config.SEXO_COLUMN:
                        value = format_sexo(value)
                    elif 'FECHA' in original_col.upper():
                        value = format_date(value)
                worksheet.cell(row=current_row, column=col_position, value=value)

            if grupo_etareo_pos:
                grupo_valor = row_data.get(config.GRUPO_ETAREO_COLUMN, '')
                worksheet.cell(row=current_row, column=grupo_etareo_pos, value=grupo_valor)

            categoria_position = header_positions.get(config.CATEGORIA_COLUMN)
            if categoria_position:
                worksheet.cell(row=current_row, column=categoria_position, value='II-1')

            correlativo_position = header_positions.get(config.CORRELATIVO_OTORGATIVO_COLUMN)
            if correlativo_position:
                worksheet.cell(row=current_row, column=correlativo_position, value=idx + 1)

            fecha_extension_pos = header_positions.get(config.FECHA_EXTENSION_COLUMN)
            fecha_tramite_pos = header_positions.get(config.FECHA_TRAMITE_COLUMN)
            if fecha_extension_pos and fecha_tramite_pos and config.FECHA_REGISTRO_COLUMN in data.columns:
                fecha_value = row_data[config.FECHA_REGISTRO_COLUMN]
                if pd.notna(fecha_value):
                    worksheet.cell(row=current_row, column=fecha_extension_pos, value=fecha_value)
                    worksheet.cell(row=current_row, column=fecha_tramite_pos, value=fecha_value)

        logging.info(f"✅ {len(data)} registros agregados a {sheet_name}")
        logging.info(f"🚻 Sexo formateado a M/F")
        logging.info(f"🔢 Correlativo otorgativo numerado del 1 al {len(data)}")
        logging.info(f"👶 Grupo etáreo asignado correctamente")
        return True
    except Exception as e:
        logging.error(f"❌ Error al llenar la hoja {sheet_name}: {e}")
        raise

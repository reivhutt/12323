import pandas as pd
import numpy as np
from pathlib import Path
import openpyxl
from openpyxl import load_workbook
import warnings

warnings.filterwarnings('ignore')


class ExcelProcessor:
    def __init__(self, base_path="D:/REFCON"):
        self.base_path = Path(base_path)
        self.master_file = self.base_path / "MASTER_SU_SALUD.xlsx"
        self.data_file = self.base_path / "trama_enviada.xlsx"
        self.output_file = self.base_path / "SUSALUD_INF.xlsx"

        self.column_mapping = {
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

    def validate_files(self):
        print("🔍 Validando archivos...")
        if not self.master_file.exists():
            raise FileNotFoundError(f"❌ No se encontró el archivo maestro: {self.master_file}")
        if not self.data_file.exists():
            raise FileNotFoundError(f"❌ No se encontró el archivo de datos: {self.data_file}")
        print("✅ Archivos encontrados correctamente")
        return True

    def load_data(self):
        print("📊 Cargando datos de la trama...")
        try:
            self.raw_data = pd.read_excel(
                self.data_file,
                sheet_name='Trama Referencias y contrarefer',
                header=5
            )
            print(f"✅ Datos cargados: {len(self.raw_data)} registros encontrados")
            print(f"📋 Columnas disponibles: {list(self.raw_data.columns)}")
            return True
        except Exception as e:
            raise Exception(f"❌ Error al cargar datos: {str(e)}")

    def assign_grupo_etareo(self, edad):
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
        except:
            return ''

    def sort_by_fecha_dia(self, data):
        if 'FECHA. REGISTRO' in data.columns:
            data['fecha_obj'] = pd.to_datetime(data['FECHA. REGISTRO'], errors='coerce')
            valid_dates = data[data['fecha_obj'].notna()].copy()
            valid_dates.sort_values(by='fecha_obj', inplace=True)
            invalid_dates = data[data['fecha_obj'].isna()]
            data = pd.concat([valid_dates, invalid_dates], ignore_index=True)
            data.drop(columns=['fecha_obj'], inplace=True)
        return data

    def clean_data(self):
        print("🧹 Limpiando datos...")
        required_columns = ['NRO REFERENCIA', 'EST. REFERENCIA', 'UPS DESTINO']
        missing_columns = [col for col in required_columns if col not in self.raw_data.columns]
        if missing_columns:
            raise ValueError(f"❌ Columnas faltantes: {missing_columns}")

        original_count = len(self.raw_data)
        self.cleaned_data = self.raw_data[self.raw_data['EST. REFERENCIA'] != 'ANULADO'].copy()
        anulados_removed = original_count - len(self.cleaned_data)

        before_duplicates = len(self.cleaned_data)
        self.cleaned_data = self.cleaned_data.drop_duplicates(subset=['NRO REFERENCIA'], keep='first')
        duplicates_removed = before_duplicates - len(self.cleaned_data)

        # Asignar GRUPO ETAREO
        self.cleaned_data['GRUPO ETAREO'] = self.cleaned_data['EDAD'].apply(self.assign_grupo_etareo)

        # Ordenar por día de FECHA. REGISTRO
        self.cleaned_data = self.sort_by_fecha_dia(self.cleaned_data)

        print(f"📊 Registros anulados eliminados: {anulados_removed}")
        print(f"📊 Duplicados eliminados: {duplicates_removed}")
        print(f"✅ Datos limpios: {len(self.cleaned_data)} registros restantes")
        return True

    def split_by_ups_destino(self):
        print("📂 Separando datos por UPS DESTINO...")

        # 🔧 CORRECCIÓN: Detecta si contiene "EMERGENCIA" en cualquier parte del texto
        self.emergencia_data = self.cleaned_data[
            self.cleaned_data['UPS DESTINO'].str.contains('EMERGENCIA', case=False, na=False)
        ].copy()

        # Todo lo que NO contiene "EMERGENCIA"
        self.consulta_data = self.cleaned_data[
            ~self.cleaned_data['UPS DESTINO'].str.contains('EMERGENCIA', case=False, na=False)
        ].copy()

        print(f"🚨 Registros EMERGENCIA: {len(self.emergencia_data)}")
        print(f"🏥 Registros CONSULTA EXTERNA: {len(self.consulta_data)}")
        return True

    def find_header_positions(self, worksheet):
        print("🔍 Buscando posiciones de encabezados en el maestro...")
        header_positions = {}
        for col_idx in range(1, worksheet.max_column + 1):
            cell_value = worksheet.cell(row=8, column=col_idx).value
            if cell_value:
                cell_value_clean = str(cell_value).strip()
                header_positions[cell_value_clean] = col_idx
        print(f"📋 Encabezados encontrados: {list(header_positions.keys())}")
        return header_positions

    def format_date(self, date_value):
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
            print(f"⚠️ Error formateando fecha {date_value}: {e}")
            return date_value

    def format_sexo(self, sexo_value):
        if pd.isna(sexo_value) or sexo_value is None:
            return None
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

    def fill_sheet_data(self, worksheet, data, sheet_name):
        print(f"📝 Llenando datos en hoja {sheet_name}...")
        header_positions = self.find_header_positions(worksheet)

        data_to_position = {}
        for original_col, mapped_col in self.column_mapping.items():
            if original_col in data.columns:
                for header, position in header_positions.items():
                    if header == mapped_col:
                        data_to_position[original_col] = position
                        break

        grupo_etareo_pos = None
        for col_idx in range(1, worksheet.max_column + 1):
            cell_value = worksheet.cell(row=8, column=col_idx).value
            if cell_value and str(cell_value).strip() == 'GRUPO ETAREO':
                grupo_etareo_pos = col_idx
                break

        start_row = 9
        for idx, (_, row_data) in enumerate(data.iterrows()):
            current_row = start_row + idx

            for original_col, col_position in data_to_position.items():
                value = row_data[original_col]
                if pd.isna(value):
                    value = None
                else:
                    if original_col == 'NRO DOC':
                        try:
                            numeric_value = int(float(value))
                            value = f"{numeric_value:08d}"
                        except:
                            value = str(value).zfill(8)
                    elif original_col == 'SEXO':
                        value = self.format_sexo(value)
                    elif 'FECHA' in original_col.upper():
                        value = self.format_date(value)
                worksheet.cell(row=current_row, column=col_position, value=value)

            if grupo_etareo_pos:
                grupo_valor = row_data.get('GRUPO ETAREO', '')
                worksheet.cell(row=current_row, column=grupo_etareo_pos, value=grupo_valor)

            categoria_position = header_positions.get('CATEGORIA')
            if categoria_position:
                worksheet.cell(row=current_row, column=categoria_position, value='II-1')

            correlativo_position = header_positions.get('CORRELATIVO OTORGATIVO')
            if correlativo_position:
                worksheet.cell(row=current_row, column=correlativo_position, value=idx + 1)

            fecha_extension_pos = header_positions.get('FECHA DE EXTENSION DE REFERENCIA')
            fecha_tramite_pos = header_positions.get('FECHA DE TRAMITE  O SOLICITUD DE LA REFERENCIA')
            if fecha_extension_pos and fecha_tramite_pos and 'FECHA. REGISTRO' in data.columns:
                fecha_value = row_data['FECHA. REGISTRO']
                if pd.notna(fecha_value):
                    worksheet.cell(row=current_row, column=fecha_extension_pos, value=fecha_value)
                    worksheet.cell(row=current_row, column=fecha_tramite_pos, value=fecha_value)

        print(f"✅ {len(data)} registros agregados a {sheet_name}")
        print(f"🚻 Sexo formateado a M/F")
        print(f"🔢 Correlativo otorgativo numerado del 1 al {len(data)}")
        print(f"👶 Grupo etáreo asignado correctamente")
        return True

    def generate_output_file(self):
        print("💾 Generando archivo final manteniendo formato maestro...")
        try:
            master_workbook = load_workbook(self.master_file)
            if 'EMERGENCIA' not in master_workbook.sheetnames:
                raise ValueError("❌ No se encontró la hoja EMERGENCIA en el archivo maestro")
            if 'CONSULTA EXTERNA' not in master_workbook.sheetnames:
                raise ValueError("❌ No se encontró la hoja CONSULTA EXTERNA en el archivo maestro")

            emergencia_sheet = master_workbook['EMERGENCIA']
            consulta_sheet = master_workbook['CONSULTA EXTERNA']

            if len(self.emergencia_data) > 0:
                self.fill_sheet_data(emergencia_sheet, self.emergencia_data, 'EMERGENCIA')
            else:
                print("ℹ️ No hay datos para EMERGENCIA")

            if len(self.consulta_data) > 0:
                self.fill_sheet_data(consulta_sheet, self.consulta_data, 'CONSULTA EXTERNA')
            else:
                print("ℹ️ No hay datos para CONSULTA EXTERNA")

            master_workbook.save(self.output_file)
            master_workbook.close()
            print(f"✅ Archivo guardado exitosamente: {self.output_file}")
            print("🎨 Formato maestro preservado completamente")
            return True
        except Exception as e:
            raise Exception(f"❌ Error al generar archivo: {str(e)}")

    def process(self):
        print("🚀 Iniciando procesamiento de archivos Excel SUSALUD...")
        print("📋 MANTENIENDO FORMATO EXACTO DEL MAESTRO")
        print("=" * 60)
        try:
            self.validate_files()
            self.load_data()
            self.clean_data()
            self.split_by_ups_destino()
            self.generate_output_file()
            print("=" * 60)
            print("🎉 ¡PROCESAMIENTO COMPLETADO EXITOSAMENTE!")
            print(f"📁 Archivo generado: {self.output_file}")
            print("🎨 Formato maestro preservado al 100%")
            print("=" * 60)
            return True
        except Exception as e:
            print("=" * 60)
            print(f"💥 ERROR EN EL PROCESAMIENTO: {str(e)}")
            print("=" * 60)
            return False

    def show_summary(self):
        if hasattr(self, 'cleaned_data'):
            print("\n📊 RESUMEN DEL PROCESAMIENTO:")
            print("-" * 50)
            print(f"Total registros procesados: {len(self.cleaned_data)}")
            if hasattr(self, 'emergencia_data'):
                print(f"Registros EMERGENCIA: {len(self.emergencia_data)}")
            if hasattr(self, 'consulta_data'):
                print(f"Registros CONSULTA EXTERNA: {len(self.consulta_data)}")
            print("-" * 50)
            print("✅ Mapeo de columnas aplicado:")
            for orig, dest in self.column_mapping.items():
                print(f"   • {orig} → {dest}")
            print("✅ CATEGORIA llenada con 'II-1'")
            print("✅ CORRELATIVO OTORGATIVO numerado secuencialmente")
            print("✅ FECHA DE TRAMITE copiada de FECHA DE EXTENSION")
            print("✅ Fechas formateadas a DD/MM/YYYY")
            print("✅ SEXO formateado a M (Masculino) / F (Femenino)")
            print("✅ GRUPO ETAREO asignado según EDAD")
            print("✅ Detección mejorada de EMERGENCIA (acepta códigos)")
            print("-" * 50)


def main():
    print("🏥 PROCESADOR EXCEL SUSALUD")
    print("🐍 Versión Python - FORMATO MAESTRO PRESERVADO")
    print("🔧 VERSIÓN CORREGIDA - Detecta EMERGENCIA con códigos")
    print("=" * 60)
    processor = ExcelProcessor()
    success = processor.process()
    if success:
        processor.show_summary()
        print("\n💡 INFORMACIÓN IMPORTANTE:")
        print("✅ El archivo SUSALUD_INF.xlsx mantiene EXACTAMENTE el formato del maestro")
        print("✅ Solo se llenaron las celdas de datos según el mapeo especificado")
        print("✅ Los encabezados están en la fila 8 (como en el maestro)")
        print("✅ Los datos se agregaron desde la fila 9 en adelante")
        print("✅ Todo el formato, colores y estructura se preservaron")
        print("📅 Las fechas se formatearon a DD/MM/YYYY")
        print("🚻 SEXO se convirtió a M (Masculino) / F (Femenino)")
        print("🔢 CORRELATIVO OTORGATIVO se numeró automáticamente")
        print("👶 Grupo etáreo asignado según rango de edad")
        print("🎯 EMERGENCIA detectada incluso con códigos (ej: 230100-EMERGENCIA)")
    else:
        print("\n❌ El procesamiento no se completó. Revisa los errores anteriores.")


if __name__ == "__main__":
    main()

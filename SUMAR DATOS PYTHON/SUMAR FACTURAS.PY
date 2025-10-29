import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment, Font
import time
from datetime import datetime
import os
from typing import List, Tuple, Dict, Set
import heapq
from decimal import Decimal

def find_sum_combinations(available_amounts: List[float], target: float, min_length: int = 2, max_length: int = 100) -> List[float]:
    """
    Encuentra combinaciones de montos que sumen exactamente el target usando un enfoque optimizado.
    """
    try:
        print(f"\nIntentando convertir target: {target}")
        target_decimal = Decimal(str(target))
    except Exception as e:
        print(f"Error al convertir el target '{target}' a decimal: {str(e)}")
        raise

    sum_dict = {Decimal('0'): [[]]}
    available_amounts = sorted(available_amounts, reverse=True)
    
    # Primer filtro rápido: eliminar números que son claramente demasiado grandes
    available_amounts = [x for x in available_amounts if x <= target]
    
    best_combination = []
    best_diff = Decimal('inf')
    
    for current_amount in available_amounts:
        try:
            current_decimal = Decimal(str(current_amount))
        except Exception as e:
            print(f"Error al convertir el monto '{current_amount}' a decimal: {str(e)}")
            continue
            
        new_sums = {}
        
        for partial_sum, combinations in sum_dict.items():
            new_sum = partial_sum + current_decimal
            if new_sum <= target_decimal:
                for combo in combinations:
                    if len(combo) < max_length:
                        new_combo = combo + [current_amount]
                        if min_length <= len(new_combo) <= max_length:
                            diff = abs(new_sum - target_decimal)
                            if diff == 0:  # Si encontramos una suma exacta, retornamos inmediatamente
                                return new_combo
                            elif diff < best_diff:
                                best_diff = diff
                                best_combination = new_combo
                        if new_sum <= target_decimal:
                            new_sums.setdefault(new_sum, []).append(new_combo)
        
        # Limpieza periódica del diccionario para mantener solo las mejores sumas
        sum_dict.update(new_sums)
        if len(sum_dict) > 1000:  # Limitar el tamaño del diccionario
            best_sums = sorted(sum_dict.items(), key=lambda x: abs(target_decimal - x[0]))[:500]
            sum_dict = dict(best_sums)
            
    # Solo retornamos una combinación si la diferencia es menor a 0.001
    if best_diff <= Decimal('0.001'):
        return best_combination
    return None

def get_factura_info(row: pd.Series) -> tuple:
    """
    Obtiene la información completa de una factura desde una fila del DataFrame.
    """
    nro_doc = str(row['Nro Doc Identidad'])
    if nro_doc.endswith('.0'):
        nro_doc = nro_doc[:-2]
        
    return (
        row['Serie del CDP'],
        row['Nro CP o Doc Nro Inicial'],
        row['Apellidos Nombres'],
        row['FECHA DE EMISION'],
        nro_doc
    )

def format_numero_operacion(numero):
    """
    Asegura que el número de operación mantenga sus ceros iniciales.
    """
    if pd.isna(numero):
        return ""
        
    # Convertir a string y eliminar espacios
    num_str = str(numero).strip()
    
    # Eliminar '.0' si existe
    if num_str.endswith('.0'):
        num_str = num_str[:-2]
        
    # Si es un número, asegurar que tenga 8 dígitos
    if num_str.isdigit():
        return num_str.zfill(8)
        
    return num_str

def process_data(df: pd.DataFrame) -> Tuple[List[Tuple], List[Tuple], List[Tuple]]:
    """
    Procesa los datos y encuentra las combinaciones de montos que suman los totales.
    Devuelve también los índices originales de los montos no coincidentes.
    """
    montos = df['MONTO'].tolist()
    # Filtrar los valores nulos o NaT de las facturas
    facturas_df = df[['TOTAL CP', 'Serie del CDP', 'Nro CP o Doc Nro Inicial', 
                     'Apellidos Nombres', 'FECHA DE EMISION', 'Nro Doc Identidad']]
    facturas_df = facturas_df[pd.notna(facturas_df['TOTAL CP'])].drop_duplicates()
    
    montos_coincidentes = []
    facturas_no_coincidentes = []
    montos_disponibles = list(enumerate(montos))
    
    for _, factura_row in facturas_df.iterrows():
        total = factura_row['TOTAL CP']
        # Verificación adicional para valores nulos o cero
        if pd.isna(total) or total == 'NaT' or total == 0:
            facturas_no_coincidentes.append((total, get_factura_info(factura_row)))
            continue
            
        try:
            combo = find_sum_combinations([m for _, m in montos_disponibles], total)
            
            if combo:
                used_indices = []
                temp_montos = montos_disponibles.copy()
                
                for monto in combo:
                    for idx, (original_idx, m) in enumerate(temp_montos):
                        if abs(Decimal(str(m)) - Decimal(str(monto))) < Decimal('0.001'):
                            used_indices.append(original_idx)
                            temp_montos.pop(idx)
                            break
                
                montos_coincidentes.append((used_indices, total, get_factura_info(factura_row)))
                montos_disponibles = [x for x in montos_disponibles if x[0] not in used_indices]
            else:
                facturas_no_coincidentes.append((total, get_factura_info(factura_row)))
        except Exception as e:
            print(f"Error procesando total {total}: {str(e)}")
            facturas_no_coincidentes.append((total, get_factura_info(factura_row)))
            continue
    
    # CAMBIO IMPORTANTE: Devolver tanto el monto como su índice original
    montos_no_coincidentes = [(original_idx, monto) for original_idx, monto in montos_disponibles]
    
    return montos_coincidentes, facturas_no_coincidentes, montos_no_coincidentes

def write_cell_with_format(ws, row, col, value, style=None):
    """
    Escribe una celda con el formato especificado y preserva los ceros iniciales para números de operación.
    """
    cell = ws.cell(row=row, column=col, value=value)
    
    if style:
        if 'fill' in style:
            cell.fill = style['fill']
        if 'alignment' in style:
            cell.alignment = style['alignment']
        if 'font' in style:
            cell.font = style['font']
            
    # Formato especial para números de operación
    if col == 2:  # Columna NUMERO DE OPERACION
        cell.number_format = '@'
        
    return cell

def main():
    try:
        print("Iniciando el programa...")
        
        input_path = r'C:\Users\USER\Downloads\SUMAR DATOS PYTHON\ANALISIS DE SUMAS.xlsx'
        
        print("Leyendo el archivo Excel...")
        # Leer el archivo Excel con las columnas especificadas como string
        df = pd.read_excel(
            input_path,
            dtype={
                'N°OPERACION': str,
                'Nro Doc Identidad': str
            }
        )
        
        print(f"Archivo leído exitosamente. Filas: {len(df)}")

        # Renombrar columna y aplicar formato
        df.rename(columns={'N°OPERACION': 'NUMERO DE OPERACION'}, inplace=True)
        df['NUMERO DE OPERACION'] = df['NUMERO DE OPERACION'].apply(format_numero_operacion)

        # Crear nuevo workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Resultados"

        # Estilos
        styles = {
            'header': {
                'alignment': Alignment(horizontal="center", vertical="center"),
                'font': Font(color="FFFFFF")
            },
            'blue_header': {
                'fill': PatternFill(start_color="0000FF", end_color="0000FF", fill_type="solid")
            },
            'green_header': {
                'fill': PatternFill(start_color="00008000", end_color="00008000", fill_type="solid")
            },
            'data': {
                'alignment': Alignment(horizontal="center", vertical="center"),
                'fill': PatternFill(start_color="00CCFFFF", end_color="00CCFFFF", fill_type="solid")
            },
            'unmatched': {
                'alignment': Alignment(horizontal="center", vertical="center"),
                'fill': PatternFill(start_color="00FFCC99", end_color="00FFCC99", fill_type="solid")
            }
        }

        # Configurar cabeceras
        headers = ["FECHA", "NUMERO DE OPERACION", "HORA", "DESCRIPCION", "TIENDA", "SUCURSAL", "MONTO", "TOTAL CP", 
                  "Serie del CDP", "Nro CP o Doc Nro Inicial", "Apellidos Nombres", "FECHA DE EMISION", "Nro Doc Identidad"]
        
        for col, header in enumerate(headers, 1):
            header_style = {**styles['header'], **styles['blue_header' if col <= 7 else 'green_header']}
            write_cell_with_format(ws, 1, col, header, header_style)

        # Ajustar ancho de columnas
        for col in range(1, len(headers) + 1):
            ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = 24

        # Procesar datos
        start_time = time.time()
        montos_coincidentes, facturas_no_coincidentes, montos_no_coincidentes = process_data(df)

        # Escribir resultados
        row = 2
        
        # Escribir montos coincidentes
        for indices, total, factura_info in montos_coincidentes:
            wrote_factura_info = False
            
            for idx in indices:
                fecha = df.iloc[idx]['FECHA']
                if isinstance(fecha, pd.Timestamp):
                    fecha = fecha.strftime('%d/%m/%Y')
                    
                write_cell_with_format(ws, row, 1, fecha, styles['data'])
                write_cell_with_format(ws, row, 2, df.iloc[idx]['NUMERO DE OPERACION'], styles['data'])
                write_cell_with_format(ws, row, 3, df.iloc[idx]['HORA'], styles['data'])
                write_cell_with_format(ws, row, 4, df.iloc[idx]['DESCRIPCION'], styles['data'])
                write_cell_with_format(ws, row, 5, df.iloc[idx]['TIENDA'], styles['data'])
                write_cell_with_format(ws, row, 6, df.iloc[idx]['SUCURSAL'], styles['data'])
                write_cell_with_format(ws, row, 7, df.iloc[idx]['MONTO'], styles['data'])
                
                if not wrote_factura_info:
                    write_cell_with_format(ws, row, 8, total, styles['data'])
                    write_cell_with_format(ws, row, 9, factura_info[0], styles['data'])
                    write_cell_with_format(ws, row, 10, factura_info[1], styles['data'])
                    write_cell_with_format(ws, row, 11, factura_info[2], styles['data'])
                    write_cell_with_format(ws, row, 12, factura_info[3], styles['data'])
                    write_cell_with_format(ws, row, 13, factura_info[4], styles['data'])
                    wrote_factura_info = True

                row += 1
            row += 1

        # SECCIÓN CORREGIDA: Escribir montos y facturas no coincidentes
        max_rows = max(len(montos_no_coincidentes), len(facturas_no_coincidentes))
        
        for i in range(max_rows):
            if i < len(montos_no_coincidentes):
                # Ahora montos_no_coincidentes contiene tuplas (índice_original, monto)
                original_idx, monto = montos_no_coincidentes[i]
                
                try:
                    fecha = df.iloc[original_idx]['FECHA']
                    if isinstance(fecha, pd.Timestamp):
                        fecha = fecha.strftime('%d/%m/%Y')
                        
                    write_cell_with_format(ws, row, 1, fecha, styles['unmatched'])
                    write_cell_with_format(ws, row, 2, df.iloc[original_idx]['NUMERO DE OPERACION'], styles['unmatched'])
                    write_cell_with_format(ws, row, 3, df.iloc[original_idx]['HORA'], styles['unmatched'])
                    write_cell_with_format(ws, row, 4, df.iloc[original_idx]['DESCRIPCION'], styles['unmatched'])
                    write_cell_with_format(ws, row, 5, df.iloc[original_idx]['TIENDA'], styles['unmatched'])
                    write_cell_with_format(ws, row, 6, df.iloc[original_idx]['SUCURSAL'], styles['unmatched'])
                    write_cell_with_format(ws, row, 7, monto, styles['unmatched'])
                    
                except IndexError as e:
                    print(f"Error: No se puede encontrar el índice {original_idx} en el DataFrame. Saltando...")
                    # Escribir solo el monto sin los otros datos
                    write_cell_with_format(ws, row, 7, monto, styles['unmatched'])
                except Exception as e:
                    print(f"Error inesperado al procesar monto no coincidente: {str(e)}")
                    write_cell_with_format(ws, row, 7, monto, styles['unmatched'])
                    
            if i < len(facturas_no_coincidentes):
                total, factura_info = facturas_no_coincidentes[i]
                write_cell_with_format(ws, row, 8, total, styles['unmatched'])
                write_cell_with_format(ws, row, 9, factura_info[0], styles['unmatched'])
                write_cell_with_format(ws, row, 10, factura_info[1], styles['unmatched'])
                write_cell_with_format(ws, row, 11, factura_info[2], styles['unmatched'])
                write_cell_with_format(ws, row, 12, factura_info[3], styles['unmatched'])
                write_cell_with_format(ws, row, 13, factura_info[4], styles['unmatched'])
            row += 1

        # Guardar resultados
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"RESULTADOS_SUMAS_{timestamp}.xlsx"
        output_path = os.path.join(r'C:\Users\USER\Downloads', output_filename)
        
        print(f"Guardando resultados en {output_path}...")
        wb.save(output_path)
        
        print(f"Proceso completado en {time.time() - start_time:.2f} segundos")
        print(f"Archivo guardado en: {output_path}")
        
        # Mostrar estadísticas
        print(f"\nEstadísticas:")
        print(f"- Combinaciones encontradas: {len(montos_coincidentes)}")
        print(f"- Facturas no coincidentes: {len(facturas_no_coincidentes)}")
        print(f"- Montos no coincidentes: {len(montos_no_coincidentes)}")

    except Exception as e:
        print(f"Se produjo un error: {str(e)}")
        import traceback
        print(traceback.format_exc())

    print("Presiona Enter para salir...")
    input()

if __name__ == "__main__":
    main()
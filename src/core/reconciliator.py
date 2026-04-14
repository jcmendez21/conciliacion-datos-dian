import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import itertools
from typing import Optional, Tuple
import traceback

# Definir tolerancia para "posibles coincidentes" (por ejemplo, 5% de diferencia)
TOLERANCIA_PORCENTAJE = 0.05

def procesar_grupo(df_grupo):
    """
    Procesa un grupo de filas (misma Cuenta y TERCERO).
    Usa Hash Tables para 1-1 (O(N)) y 1-2 (O(N^2)).
    Retorna (coincidentes, posibles, no_coincidentes).
    """
    coincidentes = []
    posibles = []
    procesados = set()
    indices = df_grupo.index.tolist()
    
    # 1. COINCIDENCIAS 1-1 EXACTAS (USD y TOTAL)
    mapa_1_1 = {}
    for idx in indices:
        v_usd = round(df_grupo.at[idx, 'USD'], 2)
        v_tot = round(df_grupo.at[idx, 'TOTAL'], 2)
        opuesto = (-v_usd, -v_tot)
        
        if opuesto in mapa_1_1 and mapa_1_1[opuesto]:
            idx_p = mapa_1_1[opuesto].pop()
            coincidentes.append([idx_p, idx])
            procesados.update([idx_p, idx])
        else:
            k = (v_usd, v_tot)
            if k not in mapa_1_1: mapa_1_1[k] = []
            mapa_1_1[k].append(idx)
            
    # 2. COINCIDENCIAS 1-2 EXACTAS (USD y TOTAL)
    remanentes = [idx for idx in indices if idx not in procesados]
    if len(remanentes) >= 3 and len(remanentes) < 300:
        for i, idx1 in enumerate(remanentes):
            if idx1 in procesados: continue
            target_usd = round(-df_grupo.at[idx1, 'USD'], 2)
            target_tot = round(-df_grupo.at[idx1, 'TOTAL'], 2)
            
            mapa_sub = {}
            for j in range(i + 1, len(remanentes)):
                idx2 = remanentes[j]
                if idx2 in procesados: continue
                v2_usd = round(df_grupo.at[idx2, 'USD'], 2)
                v2_tot = round(df_grupo.at[idx2, 'TOTAL'], 2)
                necesario = (round(target_usd - v2_usd, 2), round(target_tot - v2_tot, 2))
                
                if necesario in mapa_sub and mapa_sub[necesario]:
                    idx3 = mapa_sub[necesario].pop()
                    match = [idx1, idx2, idx3]
                    coincidentes.append(match)
                    procesados.update(match)
                    break
                else:
                    k2 = (v2_usd, v2_tot)
                    if k2 not in mapa_sub: mapa_sub[k2] = []
                    mapa_sub[k2].append(idx2)

    # 3. POSIBLES COINCIDENTES (USD exacto, TOTAL diferencia mínima < 5.0)
    remanentes = [idx for idx in indices if idx not in procesados]
    if len(remanentes) >= 2:
        mapa_usd = {}
        for idx in remanentes:
            v_usd = round(df_grupo.at[idx, 'USD'], 2)
            opuesto_usd = -v_usd
            
            if opuesto_usd in mapa_usd and mapa_usd[opuesto_usd]:
                # Encontramos candidata con USD exacto opuesto
                # Validamos si el TOTAL no difiere mucho
                # Solo tomamos la primera disponible que cumpla
                match_p_found = False
                for i_list, idx_cand in enumerate(mapa_usd[opuesto_usd]):
                    diff_tot = abs(df_grupo.at[idx, 'TOTAL'] + df_grupo.at[idx_cand, 'TOTAL'])
                    if diff_tot < 5.0: # Tolerancia de 5 unidades para TOTAL
                        posibles.append([idx_cand, idx])
                        procesados.update([idx_cand, idx])
                        mapa_usd[opuesto_usd].pop(i_list)
                        match_p_found = True
                        break
                if not match_p_found:
                    if v_usd not in mapa_usd: mapa_usd[v_usd] = []
                    mapa_usd[v_usd].append(idx)
            else:
                if v_usd not in mapa_usd: mapa_usd[v_usd] = []
                mapa_usd[v_usd].append(idx)

    # 4. NO COINCIDENTES
    no_coincidentes = [[idx] for idx in indices if idx not in procesados]
    
    return coincidentes, posibles, no_coincidentes


def crear_hoja(wb, df, nombre, grupos, titulo, colores, header_fill, header_font, border):
    """Crea una hoja en el workbook con los grupos especificados"""
    ws = wb.create_sheet(title=nombre)
    
    # Título
    ws.merge_cells('A1:K1')
    ws['A1'] = titulo
    ws['A1'].font = Font(bold=True, size=14, color="1976D2")
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    
    # Encabezados
    headers = df.columns.tolist()
    ws.append([''] + headers)  # Columna extra para número de grupo
    
    # Aplicar estilo a encabezados
    for col_num in range(1, len(headers) + 2):
        cell = ws.cell(row=2, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border
    
    # Renombrar primera columna
    ws.cell(row=2, column=1).value = 'Grupo'
    
    for grupo_num, grupo in enumerate(grupos, 1):
        color = colores[(grupo_num - 1) % len(colores)]
        
        for idx in grupo:
            fila = df.iloc[idx]
            row_data = [f"G{grupo_num}"] + fila.tolist()
            ws.append(row_data)
            actual_row = ws.max_row
            
            # Aplicar estilo a la fila recién agregada
            for col_num in range(1, len(row_data) + 1):
                cell = ws.cell(row=actual_row, column=col_num)
                cell.fill = color
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Formatear números
                if col_num > 1:
                    col_name = headers[col_num - 2]
                    if col_name in ['USD', 'TOTAL', 'TASA']:
                        cell.number_format = '#,##0.00'
        
        # Agregar fila de suma para el grupo
        suma_usd = sum(df.iloc[idx]['USD'] for idx in grupo)
        suma_total = sum(df.iloc[idx]['TOTAL'] for idx in grupo)
        
        suma_row = [''] * (len(headers) + 1)
        suma_row[0] = f'SUMA G{grupo_num}'
        
        usd_idx = headers.index('USD') + 1 if 'USD' in headers else -1
        total_idx = headers.index('TOTAL') + 1 if 'TOTAL' in headers else -1
        
        if usd_idx != -1: suma_row[usd_idx] = suma_usd
        if total_idx != -1: suma_row[total_idx] = suma_total
        
        ws.append(suma_row)
        actual_row = ws.max_row
        
        # Estilo para fila de suma
        for col_num in range(1, len(suma_row) + 1):
            cell = ws.cell(row=actual_row, column=col_num)
            cell.font = Font(bold=True, italic=True)
            cell.fill = PatternFill(start_color="FFFACD", end_color="FFFACD", fill_type="solid")
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            if (usd_idx != -1 and col_num == usd_idx + 1) or (total_idx != -1 and col_num == total_idx + 1):
                cell.number_format = '#,##0.00'
        
        # Insertar fila vacía REAL para separar grupos
        ws.append([])
    
    # Ajustar ancho de columnas
    from openpyxl.utils import get_column_letter
    for col_num in range(1, len(headers) + 2):
        max_length = 0
        column_letter = get_column_letter(col_num)
        for row in ws.iter_rows(min_col=col_num, max_col=col_num):
            for cell in row:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
        adjusted_width = min(max_length + 2, 20)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    return ws


def reconcile_data(df: pd.DataFrame, output_excel_path: str, log_callback=None) -> Tuple[bool, str]:
    """
    Motor de conciliación con lógica estricta por Cuenta + Tercero.
    """
    def log(msg):
        if log_callback: log_callback(msg)

    try:
        # 1. Limpiar y Validar
        log("Iniciando validación de datos...")
        df.columns = df.columns.str.strip()
        required_cols = ['Cuenta', 'TERCERO', 'USD', 'TOTAL']
        missing_cols = [col for col in required_cols if col not in df.columns]
        if missing_cols:
            return False, f"El archivo no tiene las columnas necesarias: {', '.join(missing_cols)}"

        # Asegurar tipos numéricos para cálculos
        df['USD'] = pd.to_numeric(df['USD'], errors='coerce').fillna(0)
        df['TOTAL'] = pd.to_numeric(df['TOTAL'], errors='coerce').fillna(0)

        all_coincidentes = []
        all_posibles = []
        all_no_coincidentes = []
        
        # 2. Cruce Agrupado Estricto (Cuenta + Tercero)
        grupos = df.groupby(['Cuenta', 'TERCERO'])
        total_grupos = len(grupos)
        log(f"Iniciando cruce estricto por Cuenta y Tercero ({total_grupos} grupos)...")
        
        for i, (name, df_grupo) in enumerate(grupos):
            if i % 100 == 0 and i > 0:
                log(f"Procesando grupos: {i}/{total_grupos}...")
            
            c, p, n = procesar_grupo(df_grupo)
            all_coincidentes.extend(c)
            all_posibles.extend(p)
            all_no_coincidentes.extend(n)
        
        log("Cruce finalizado. Consolidando resultados en Excel...")

        # 3. Resumen
        resumen = (
            f"Análisis Estricto (Cuenta+Tercero) completado:\n"
            f"🔹 Total filas analizadas: {len(df)}\n"
            f"✅ Cruces Exactos: {len(all_coincidentes)}\n"
            f"⚠️ Posibles Coincidentes: {len(all_posibles)}\n"
            f"❌ Filas sin coincidencia: {len(all_no_coincidentes)}"
        )

        # Crear archivo Excel con 4 hojas
        wb = Workbook()
        wb.remove(wb.active)  # Eliminar hoja por defecto

        # Colores para grupos alternos
        colores = [
            PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid"),  # Azul claro
            PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid"),  # Púrpura claro
            PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid"),  # Verde claro
            PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid"),  # Naranja claro
            PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid"),  # Rosa claro
        ]

        # Estilo de encabezado
        header_fill = PatternFill(start_color="1976D2", end_color="1976D2", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        # 4. Crear hojas con orden lógico (por Cuenta y Tercero)
        if all_coincidentes:
            # Ordenar grupos por la Cuenta y Tercero de la primera fila del grupo
            all_coincidentes.sort(key=lambda g: (str(df.at[g[0], 'Cuenta']), str(df.at[g[0], 'TERCERO'])))
            crear_hoja(wb, df, "Coincidentes", all_coincidentes, "COINCIDENCIAS EXACTAS", colores, header_fill, header_font, border)

        if all_posibles:
            # Ordenar posibles por Cuenta y Tercero
            all_posibles.sort(key=lambda g: (str(df.at[g[0], 'Cuenta']), str(df.at[g[0], 'TERCERO'])))
            crear_hoja(wb, df, "Posibles Coincidentes", all_posibles, "POSIBLES COINCIDENCIAS", colores, header_fill, header_font, border)

        if all_no_coincidentes:
            # Ordenar no coincidentes por Cuenta y Tercero
            all_no_coincidentes.sort(key=lambda g: (str(df.at[g[0], 'Cuenta']), str(df.at[g[0], 'TERCERO'])))
            crear_hoja(wb, df, "No Coincidentes", all_no_coincidentes, "SIN COINCIDENCIAS", colores, header_fill, header_font, border)

        # Hoja de datos originales
        ws_original = wb.create_sheet(title="Datos Originales")
        ws_original.merge_cells('A1:K1')
        ws_original['A1'] = "DATOS ORIGINALES"
        ws_original['A1'].font = Font(bold=True, size=14, color="1976D2")
        ws_original['A1'].alignment = Alignment(horizontal='center', vertical='center')

        # Agregar datos originales
        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
            ws_original.append(row)
            if r_idx == 1:  # Encabezado
                for col_num in range(1, len(row) + 1):
                    cell = ws_original.cell(row=2, column=col_num)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = border

        # Ajustar ancho de columnas
        from openpyxl.utils import get_column_letter
        for col_num in range(1, len(df.columns) + 1):
            max_length = 0
            column_letter = get_column_letter(col_num)
            for row in ws_original.iter_rows(min_col=col_num, max_col=col_num):
                for cell in row:
                    try:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    except:
                        pass
            adjusted_width = min(max_length + 2, 20)
            ws_original.column_dimensions[column_letter].width = adjusted_width

        # Guardar archivo
        wb.save(output_excel_path)

        return True, resumen
        
    except PermissionError:
        return False, "Error: No se pudo guardar el archivo porque ya está abierto en otro programa (como Excel). Por favor ciérralo e intenta de nuevo."
    except Exception as e:
        error_details = traceback.format_exc()
        return False, f"Error en la conciliación: {str(e)}\n\n{error_details}"


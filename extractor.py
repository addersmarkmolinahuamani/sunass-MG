import openpyxl
import pandas as pd
import numpy as np
import re
import os
from datetime import datetime, date

MESES_ES_NUM = {
    'ene': 1, 'feb': 2, 'mar': 3, 'abr': 4, 'may': 5, 'jun': 6,
    'jul': 7, 'ago': 8, 'sep': 9, 'set': 9, 'oct': 10, 'nov': 11, 'dic': 12
}

def _parse_rango_meses(rango):
    """Parsea 'MesIni YY - MesFin YY' y retorna (m1_txt, m1, y1, m2_txt, m2, y2, duracion_meses) o None."""
    if not rango:
        return None
    s = str(rango).strip()
    m = re.match(r'^([a-zA-ZáéíóúÁÉÍÓÚ]{3})\s*(\d{2,4})\s*[-–/]\s*([a-zA-ZáéíóúÁÉÍÓÚ]{3})\s*(\d{2,4})$', s)
    if not m:
        return None
    m1_txt, y1_s, m2_txt, y2_s = m.groups()
    m1 = MESES_ES_NUM.get(m1_txt.lower())
    m2 = MESES_ES_NUM.get(m2_txt.lower())
    if not m1 or not m2:
        return None
    y1 = int(y1_s) if len(y1_s) == 4 else 2000 + int(y1_s)
    y2 = int(y2_s) if len(y2_s) == 4 else 2000 + int(y2_s)
    dur = (y2 * 12 + m2) - (y1 * 12 + m1)
    return (m1_txt.capitalize(), m1, y1, m2_txt.capitalize(), m2, y2, dur)

def _es_rango_valido_12m(parsed):
    return parsed is not None and 10 <= parsed[6] <= 13

def normalizar_rangos_anios_por_grupo(registros):
    """
    Auto-corrige Rango_Anio anómalos en registros de INFORMES TOTALES agrupando por
    (Cod_EP, Periodo_Regulatorio, Tipo_Servicio).
    Acepta tanto dicts con claves 'Cod_EP'/'Periodo_Regulatorio'/'Año_Regulatorio'/'Tipo_Servicio'/'Rango_Anio'
    como dicts indexados por tupla (cod_n, per_n, anio_n, tipo_servicio).
    Retorna la cantidad de rangos corregidos.
    """
    grupos = {}
    if isinstance(registros, dict):
        for k, reg in registros.items():
            if not isinstance(k, tuple) or len(k) != 4:
                continue
            cod_n, per_n, anio_n, tipo_srv = k
            gk = (cod_n, per_n, tipo_srv)
            grupos.setdefault(gk, []).append((anio_n, reg))
    else:
        for reg in registros:
            cod_n = norm_cod(reg.get('Cod_EP'))
            per_n = norm_periodo(reg.get('Periodo_Regulatorio'))
            anio_n = norm_anio(reg.get('Año_Regulatorio'))
            tipo_srv = reg.get('Tipo_Servicio') or 'Agua y Saneamiento'
            if not (cod_n and per_n and anio_n):
                continue
            gk = (cod_n, per_n, tipo_srv)
            grupos.setdefault(gk, []).append((anio_n, reg))

    corregidos = 0
    for gk, items in grupos.items():
        # Identificar ancla desde Año 1..5 válidos
        anios_validos = {}
        for anio_n, reg in items:
            m_a = re.match(r'^Año\s+([1-9])$', str(anio_n))
            if not m_a:
                continue
            k_num = int(m_a.group(1))
            if 1 <= k_num <= 5:
                parsed = _parse_rango_meses(reg.get('Rango_Anio'))
                if _es_rango_valido_12m(parsed):
                    anios_validos[k_num] = parsed

        if not anios_validos:
            continue

        if 1 in anios_validos:
            m1_txt, _m1, anchor_y1, m2_txt, _m2, anchor_y2, _dur = anios_validos[1]
        else:
            k_ref = min(anios_validos.keys())
            m1_txt, _m1, y1_ref, m2_txt, _m2, y2_ref, _dur = anios_validos[k_ref]
            anchor_y1 = y1_ref - (k_ref - 1)
            anchor_y2 = y2_ref - (k_ref - 1)

        for anio_n, reg in items:
            m_a = re.match(r'^Año\s+([1-9])$', str(anio_n))
            if not m_a:
                continue
            k_num = int(m_a.group(1))
            if not (1 <= k_num <= 5):
                continue
            esperado_y1 = anchor_y1 + (k_num - 1)
            esperado_y2 = anchor_y2 + (k_num - 1)
            parsed = _parse_rango_meses(reg.get('Rango_Anio'))
            if (not _es_rango_valido_12m(parsed)) or (parsed[2] != esperado_y1):
                nuevo_rango = f"{m1_txt} {esperado_y1 % 100:02d} - {m2_txt} {esperado_y2 % 100:02d}"
                if reg.get('Rango_Anio') != nuevo_rango:
                    reg['Rango_Anio'] = nuevo_rango
                    corregidos += 1

    return corregidos

def _fmt_mes_3l(m):
    return m.strip()[:3].capitalize()

def _fmt_rango_an(val):
    if not val:
        return None
    s = str(val).strip()
    m = re.match(r'^([a-zA-ZáéíóúÁÉÍÓÚ]{3,})\s*(\d{2,4})\s*[-–/]\s*([a-zA-ZáéíóúÁÉÍÓÚ]{3,})\s*(\d{2,4})$', s)
    if m:
        m1, a1, m2, a2 = m.groups()
        return f'{_fmt_mes_3l(m1)} {a1} - {_fmt_mes_3l(m2)} {a2}'
    return s

def _fmt_quinq(val):
    if not val:
        return None
    s = str(val).strip()
    m = re.match(r'^(\d{4})\s*[-–/]\s*(\d{4})$', s)
    if m:
        return f'{m.group(1)} - {m.group(2)}'
    return s

def leer_fecha_actualizacion_ws(ws):
    """Lee la fecha de actualización desde la fila 4 de 'INFORMES TOTALES'."""
    for r in range(1, 6):
        for c in range(1, 10):
            v = ws.cell(r, c).value
            if isinstance(v, (datetime, date)):
                return v.date() if isinstance(v, datetime) else v
    return None

def leer_metadatos_informes(file_path):
    """Retorna la fecha de actualización del compilatorio desde 'INFORMES TOTALES'."""
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    ws = wb['INFORMES TOTALES']
    fecha = leer_fecha_actualizacion_ws(ws)
    wb.close()
    return fecha

def norm_cod(c):
    """Normaliza el código de EPS a un entero o identificador limpio."""
    if c is None or pd.isna(c):
        return None
    s = str(c).strip()
    if s.startswith('='):
        return None
    s = s.split('-')[0]
    nums = re.sub(r'\D', '', s)
    return int(nums) if nums else None

def norm_periodo(p):
    """Extrae el número romano del periodo regulatorio (ej: 'III PR' -> 'III')."""
    if not p or pd.isna(p):
        return ''
    m = re.search(r'\b(I{1,3}|IV|V)\b', str(p).upper())
    return m.group(1) if m else str(p).strip().upper()

def norm_anio(a):
    """Normaliza la etiqueta del año regulatorio."""
    if not a or pd.isna(a):
        return ''
    s = str(a).strip().upper()
    if 'BASE' in s:
        return 'Año Base'
    if 'ACUM' in s:
        return 'Acumulado'
    m_pt = re.search(r'PT\s*(\d+)', s)
    if m_pt:
        return f"PT {m_pt.group(1)}"
    m = re.search(r'([1-9])', s)
    return f"Año {m.group(1)}" if m else s

def limpiar_link(target):
    """Normaliza enlaces de SharePoint/OneDrive a URLs web absolutas y navegables."""
    if not target:
        return None
    s = str(target).strip()
    if s.startswith('http'):
        return s
    if ':b:/g/personal/' in s:
        idx = s.find(':b:/g/personal/')
        return 'https://sunassgobpe-my.sharepoint.com/' + s[idx:]
    return s

def limpiar_valor(valor, unidad_medida, es_ici=False):
    """Limpia y castea valores de metas, ejecuciones e ICIs."""
    if pd.isna(valor) or str(valor).strip() in ('-', '', 'None', 'nan', 'NaN'):
        return None
        
    # Corrección de fechas accidentales de Excel (ej: 14.8 convertido a 14/08)
    if isinstance(valor, pd.Timestamp) or type(valor).__name__ == 'datetime':
        return float(f"{valor.day}.{valor.month}")
        
    val_str = str(valor).strip()
    if es_ici or (unidad_medida and str(unidad_medida).strip() == '%'):
        if val_str.endswith('%'):
            val_str = val_str[:-1].strip()
        try:
            val_float = float(val_str)
            if 0 <= val_float <= 1.5:
                return round(val_float * 100, 2)
            else:
                return round(val_float, 2)
        except (ValueError, TypeError):
            pass
            
    try:
        val_float = float(valor)
        return round(val_float, 2)
    except (ValueError, TypeError):
        pass
        
    return str(valor).strip()

def cargar_informes_totales(file_path):
    """Carga y mapea todos los informes e hipervínculos de la hoja 'INFORMES TOTALES'."""
    print("Cargando hoja 'INFORMES TOTALES' e hipervínculos...")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb['INFORMES TOTALES']
    
    dict_inf = {}
    dict_eps_meta = {} # Metadatos a nivel de EPS (Departamento, Tamaño)
    
    cur_cod = None
    cur_dep = None
    cur_nom = None
    cur_per = None
    cur_tipo_per = None
    cur_clase_mg = None
    cur_tam = None
    cur_quinq = None
    
    for r in range(7, ws.max_row + 1):
        c_cod = ws.cell(r, 1).value
        c_dep = ws.cell(r, 2).value
        c_nom = ws.cell(r, 3).value
        c_per = ws.cell(r, 4).value
        c_tipo_per = ws.cell(r, 5).value
        c_clase_mg = ws.cell(r, 6).value
        c_quinq = ws.cell(r, 7).value
        c_eval = ws.cell(r, 14).value
        c_est = ws.cell(r, 15).value
        c_tam = ws.cell(r, 17).value
        
        # Propagar valores precedentes si las celdas vienen vacías o con fórmulas relativas
        cod_val = norm_cod(c_cod)
        if cod_val is not None:
            cur_cod = cod_val
            if c_dep and not str(c_dep).startswith('='): cur_dep = c_dep
            if c_nom and not str(c_nom).startswith('='): cur_nom = c_nom
            if c_tam and not str(c_tam).startswith('='): cur_tam = c_tam

        if c_per and not str(c_per).startswith('='):
            cur_per = c_per
        if c_tipo_per and not str(c_tipo_per).startswith('='):
            cur_tipo_per = c_tipo_per
        if c_clase_mg and not str(c_clase_mg).startswith('='):
            cur_clase_mg = c_clase_mg
        if c_quinq and not str(c_quinq).startswith('='):
            cur_quinq = c_quinq
            
        cod_n = cur_cod
        per_n = norm_periodo(cur_per)
        anio_n = norm_anio(c_eval)
        
        tipo_servicio = 'Aguas Subterráneas' if (str(cur_clase_mg).strip() == 'MyGUAS' or str(cur_tipo_per).strip() == 'AS') else 'Agua y Saneamiento'
        
        if cod_n:
            dep_limpio = str(cur_dep).strip() if cur_dep else None
            tam_limpio = str(cur_tam).strip() if cur_tam else None
            if dep_limpio or tam_limpio:
                dict_eps_meta[(cod_n, per_n, tipo_servicio)] = {
                    'Departamento': dep_limpio,
                    'Tamano_EPS': tam_limpio
                }
                if (cod_n, per_n) not in dict_eps_meta:
                    dict_eps_meta[(cod_n, per_n)] = {
                        'Departamento': dep_limpio,
                        'Tamano_EPS': tam_limpio
                    }
        
        if cod_n and per_n and anio_n:
            key = (cod_n, per_n, anio_n, tipo_servicio)
            
            def get_cell_data(col_idx):
                cell = ws.cell(r, col_idx)
                txt = cell.value
                if txt is not None:
                    txt = str(txt).strip()
                    if txt in ('-', '', 'None', 'nan'): txt = None
                link = limpiar_link(cell.hyperlink.target if cell.hyperlink else None)
                return txt, link
            
            fisc_ini_txt, fisc_ini_lnk = get_cell_data(18)
            fisc_fin_txt, fisc_fin_lnk = get_cell_data(19)
            fisc_inf_txt, fisc_inf_lnk = get_cell_data(20)
            fisc_cmp_txt, fisc_cmp_lnk = get_cell_data(21)
            fisc_med_txt, fisc_med_lnk = get_cell_data(22)
            pas_ins_txt, pas_ins_lnk = get_cell_data(23)
            pas_cmp_txt, pas_cmp_lnk = get_cell_data(24)
            pas_dec_txt, pas_dec_lnk = get_cell_data(25)
            rec_rec_txt, rec_rec_lnk = get_cell_data(26)
            rec_ape_txt, rec_ape_lnk = get_cell_data(27)
            
            c_rango_an = ws.cell(r, 11).value

            reg_data = {
                'Departamento': str(cur_dep).strip() if cur_dep else None,
                'Empresa_Informes': str(cur_nom).strip() if cur_nom else None,
                'Tamano_EPS': str(cur_tam).strip() if cur_tam else None,
                'Estado_Evaluacion': str(c_est).strip() if c_est else None,
                'Tipo_Servicio': tipo_servicio,
                'Quinquenio': _fmt_quinq(cur_quinq),
                'Rango_Anio': _fmt_rango_an(c_rango_an),
                'Inf_Fisc_Inicial': fisc_ini_txt,
                'Inf_Fisc_Inicial_Link': fisc_ini_lnk,
                'Inf_Fisc_Final': fisc_fin_txt,
                'Inf_Fisc_Final_Link': fisc_fin_lnk,
                'Inf_Fiscalizacion': fisc_inf_txt,
                'Inf_Fiscalizacion_Link': fisc_inf_lnk,
                'Inf_Fisc_Complementario': fisc_cmp_txt,
                'Inf_Fisc_Complementario_Link': fisc_cmp_lnk,
                'Inf_Fisc_MedidasCorrectivas': fisc_med_txt,
                'Inf_Fisc_MedidasCorrectivas_Link': fisc_med_lnk,
                'Inf_PAS_Instruccion': pas_ins_txt,
                'Inf_PAS_Instruccion_Link': pas_ins_lnk,
                'Inf_PAS_Complementario': pas_cmp_txt,
                'Inf_PAS_Complementario_Link': pas_cmp_lnk,
                'Inf_PAS_Decision': pas_dec_txt,
                'Inf_PAS_Decision_Link': pas_dec_lnk,
                'Recurso_Reconsideracion': rec_rec_txt,
                'Recurso_Reconsideracion_Link': rec_rec_lnk,
                'Recurso_Apelacion': rec_ape_txt,
                'Recurso_Apelacion_Link': rec_ape_lnk
            }
            dict_inf[key] = reg_data
            if (cod_n, per_n, anio_n) not in dict_inf:
                dict_inf[(cod_n, per_n, anio_n)] = reg_data

    corregidos = normalizar_rangos_anios_por_grupo(dict_inf)
    if corregidos:
        print(f"Auto-corrección: {corregidos} rangos de año anómalos normalizados en INFORMES TOTALES.")
    print(f"Éxito: {len(dict_inf)} registros de informes cargados para cruce.")
    return dict_inf, dict_eps_meta

def cargar_matriz_informes_completa(file_path):
    """
    Carga todos los registros únicos de la hoja 'INFORMES TOTALES' (incluyendo Suspendidos,
    En curso y futuros que no tienen filas en las hojas individuales de EPS),
    normalizando Periodo_Regulatorio ('I PR'..'V PR'), Año_Regulatorio, Tipo_Servicio y Rango_Anio.
    Retorna (lista_registros, fecha_actualizacion).
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb['INFORMES TOTALES']
    fecha_act = leer_fecha_actualizacion_ws(ws)

    def get_cell_data(row_idx, col_idx):
        cell = ws.cell(row_idx, col_idx)
        txt = cell.value
        if txt is not None:
            txt = str(txt).strip()
            if txt in ('-', '', 'None', 'nan'):
                txt = None
        link = limpiar_link(cell.hyperlink.target if cell.hyperlink else None)
        return txt, link

    registros_por_clave = {}
    cur_cod = None
    cur_dep = None
    cur_nom = None
    cur_per = None
    cur_tipo_per = None
    cur_clase_mg = None
    cur_quinq = None

    for r in range(7, ws.max_row + 1):
        c_cod = ws.cell(r, 1).value
        c_dep = ws.cell(r, 2).value
        c_nom = ws.cell(r, 3).value
        c_per = ws.cell(r, 4).value
        c_tipo_per = ws.cell(r, 5).value
        c_clase_mg = ws.cell(r, 6).value
        c_quinq = ws.cell(r, 7).value
        c_rango_an = ws.cell(r, 11).value
        c_eval = ws.cell(r, 14).value
        c_est = ws.cell(r, 15).value

        cod_val = norm_cod(c_cod)
        if cod_val is not None:
            cur_cod = cod_val
            if c_dep and not str(c_dep).startswith('='): cur_dep = c_dep
            if c_nom and not str(c_nom).startswith('='): cur_nom = c_nom

        if c_per and not str(c_per).startswith('='):
            cur_per = c_per
        if c_tipo_per and not str(c_tipo_per).startswith('='):
            cur_tipo_per = c_tipo_per
        if c_clase_mg and not str(c_clase_mg).startswith('='):
            cur_clase_mg = c_clase_mg
        if c_quinq and not str(c_quinq).startswith('='):
            cur_quinq = c_quinq

        cod_n = cur_cod
        per_rom = norm_periodo(cur_per)
        anio_n = norm_anio(c_eval)
        if not (cod_n and per_rom and anio_n) or anio_n in ('Año Base', 'Acumulado'):
            continue

        tipo_servicio = 'Aguas Subterráneas' if (str(cur_clase_mg).strip() == 'MyGUAS' or str(cur_tipo_per).strip() == 'AS') else 'Agua y Saneamiento'
        per_etiqueta = f"{per_rom} PR" if per_rom in ('I', 'II', 'III', 'IV', 'V') else per_rom

        fisc_ini_txt, fisc_ini_lnk = get_cell_data(r, 18)
        fisc_fin_txt, fisc_fin_lnk = get_cell_data(r, 19)
        fisc_inf_txt, fisc_inf_lnk = get_cell_data(r, 20)
        fisc_cmp_txt, fisc_cmp_lnk = get_cell_data(r, 21)
        fisc_med_txt, fisc_med_lnk = get_cell_data(r, 22)
        pas_ins_txt, pas_ins_lnk = get_cell_data(r, 23)
        pas_cmp_txt, pas_cmp_lnk = get_cell_data(r, 24)
        pas_dec_txt, pas_dec_lnk = get_cell_data(r, 25)
        rec_rec_txt, rec_rec_lnk = get_cell_data(r, 26)
        rec_ape_txt, rec_ape_lnk = get_cell_data(r, 27)

        est_txt = str(c_est).strip() if c_est is not None and str(c_est).strip() not in ('', '-', 'None', 'nan') else None
        key = (cod_n, per_rom, anio_n, tipo_servicio)
        registros_por_clave[key] = {
            'Cod_EP': cod_n,
            'Nombre_EPS': str(cur_nom).strip() if cur_nom else f"EPS {cod_n}",
            'Periodo_Regulatorio': per_etiqueta,
            'Año_Regulatorio': anio_n,
            'Tipo_Servicio': tipo_servicio,
            'Estado_Evaluacion': est_txt,
            'Quinquenio': _fmt_quinq(cur_quinq),
            'Rango_Anio': _fmt_rango_an(c_rango_an),
            'Inf_Fisc_Inicial': fisc_ini_txt,
            'Inf_Fisc_Inicial_Link': fisc_ini_lnk,
            'Inf_Fisc_Final': fisc_fin_txt,
            'Inf_Fisc_Final_Link': fisc_fin_lnk,
            'Inf_Fiscalizacion': fisc_inf_txt,
            'Inf_Fiscalizacion_Link': fisc_inf_lnk,
            'Inf_Fisc_Complementario': fisc_cmp_txt,
            'Inf_Fisc_Complementario_Link': fisc_cmp_lnk,
            'Inf_Fisc_MedidasCorrectivas': fisc_med_txt,
            'Inf_Fisc_MedidasCorrectivas_Link': fisc_med_lnk,
            'Inf_PAS_Instruccion': pas_ins_txt,
            'Inf_PAS_Instruccion_Link': pas_ins_lnk,
            'Inf_PAS_Complementario': pas_cmp_txt,
            'Inf_PAS_Complementario_Link': pas_cmp_lnk,
            'Inf_PAS_Decision': pas_dec_txt,
            'Inf_PAS_Decision_Link': pas_dec_lnk,
            'Recurso_Reconsideracion': rec_rec_txt,
            'Recurso_Reconsideracion_Link': rec_rec_lnk,
            'Recurso_Apelacion': rec_ape_txt,
            'Recurso_Apelacion_Link': rec_ape_lnk
        }

    wb.close()
    corregidos = normalizar_rangos_anios_por_grupo(registros_por_clave)
    lista = list(registros_por_clave.values())
    print(f"Matriz completa INFORMES TOTALES: {len(lista)} registros (rangos corregidos: {corregidos}).")
    return lista, fecha_act

def parse_periodo_banner(texto, periodos_ya_vistos=None, cod_ep=None):
    """Detecta el periodo regulatorio y el tipo de servicio en el banner de cada bloque."""
    s = texto.upper()
    
    # Clasificar Tipo de Servicio
    tipo_servicio = 'Agua y Saneamiento'
    if 'MYGUAS' in s:
        tipo_servicio = 'Aguas Subterráneas'
    elif 'SUBTERR' in s and 'AGUA Y SANEAMIENTO' not in s:
        tipo_servicio = 'Aguas Subterráneas'
    elif 'AGUAS 059' in s or 'AGUAS 065' in s:
        tipo_servicio = 'Aguas Subterráneas'
        
    p_detectado = None
    
    # Mapeo específico para SEDAPAL (026) en Saneamiento por numeración de Quinquenio en títulos
    if cod_ep == 26 and tipo_servicio == 'Agua y Saneamiento':
        if '2022-2027' in s: p_detectado = 'V PR'
        elif '2015-2020' in s: p_detectado = 'IV PR'
        elif '2010-2015' in s: p_detectado = 'III PR'
        elif '2006-2010' in s: p_detectado = 'II PR'
    
    if not p_detectado:
        if 'QUINTO' in s or ' 5TO' in s or 'V PR' in s or 'V PERIODO' in s:
            p_detectado = 'V PR'
        elif 'CUARTO' in s or ' 4TO' in s or 'IV PR' in s or 'IV PERIODO' in s:
            p_detectado = 'IV PR'
        elif 'TERCER' in s or 'TERCERO' in s or ' 3ER' in s or 'III PR' in s or 'III PERIODO' in s:
            p_detectado = 'III PR'
        elif 'SEGUNDO' in s or ' 2DO' in s or 'II PR' in s or 'II PERIODO' in s:
            p_detectado = 'II PR'
        elif 'PRIMER' in s or ' 1ER' in s or 'I PR' in s or 'I PERIODO' in s:
            p_detectado = 'I PR'
            
    # Corrección de errores de copy-paste en títulos (ej: "SEGUNDO QUINQUENIO" con años <= 2010)
    m_anio = re.search(r'\((\d{4})', s)
    if m_anio and not (cod_ep == 26 and tipo_servicio == 'Agua y Saneamiento'):
        anio_ini = int(m_anio.group(1))
        if anio_ini <= 2010 and p_detectado in ('II PR', 'III PR') and tipo_servicio != 'Aguas Subterráneas':
            p_detectado = 'I PR'
            
    # Garantizar orden lógico si ya se detectó el periodo previamente en la misma hoja dentro del mismo servicio
    if periodos_ya_vistos and p_detectado in periodos_ya_vistos:
        orden = ['V PR', 'IV PR', 'III PR', 'II PR', 'I PR']
        if periodos_ya_vistos[-1] in orden:
            idx = orden.index(periodos_ya_vistos[-1])
            if idx + 1 < len(orden):
                p_detectado = orden[idx + 1]

    return p_detectado, tipo_servicio

def detectar_columnas_bloque(df, r_ban, r_fin_bloque, tipo_servicio='Agua y Saneamiento'):
    """
    Detecta columnas y etapas en un bloque específico (soporta tanto bloques multi-etapa
    horizontales como tablas únicas de periodos históricos).
    """
    mapa_etapas = {}
    
    # 0. Buscar si hay etiquetas en fila 0 (Excel fila 1, ej: celdas de texto blanco F1)
    if len(df) > 0 and r_ban <= 6:
        for idx_col, valor in enumerate(df.iloc[0, :]):
            valor_str = str(valor).strip().upper()
            if tipo_servicio == 'Agua y Saneamiento' and 'SUBTERR' in valor_str:
                continue
            if 'RESULTADO' in valor_str and 'RESULTADO_ACTUAL' not in mapa_etapas:
                mapa_etapas['RESULTADO_ACTUAL'] = idx_col
            elif 'FISC' in valor_str and 'FISCALIZACIÓN' not in mapa_etapas:
                mapa_etapas['FISCALIZACIÓN'] = idx_col
            elif 'INSTRU' in valor_str and 'INSTRUCCIÓN' not in mapa_etapas:
                mapa_etapas['INSTRUCCIÓN'] = idx_col
            elif ('DECIS' in valor_str or 'DESIC' in valor_str) and 'DECISIÓN' not in mapa_etapas:
                mapa_etapas['DECISIÓN'] = idx_col
            elif 'RECONSID' in valor_str and 'RECONSIDERACIÓN' not in mapa_etapas:
                mapa_etapas['RECONSIDERACIÓN'] = idx_col
            elif 'APELAC' in valor_str and 'APELACIÓN' not in mapa_etapas:
                mapa_etapas['APELACIÓN'] = idx_col

    # 1. Buscar si hay etapas en filas cercanas al banner
    for num_fila in range(max(0, r_ban - 1), min(r_ban + 4, len(df))):
        fila_etapas = df.iloc[num_fila, :]
        for idx_col, valor in enumerate(fila_etapas):
            valor_str = str(valor).strip().upper()
            if 'RESULTADOS DEL CUMPLIMIENTO' in valor_str:
                continue
            if tipo_servicio == 'Agua y Saneamiento' and 'SUBTERR' in valor_str:
                continue
            if 'RESULTADO' in valor_str and 'RESULTADO_ACTUAL' not in mapa_etapas:
                mapa_etapas['RESULTADO_ACTUAL'] = idx_col
            elif 'FISC' in valor_str and 'FISCALIZACIÓN' not in mapa_etapas:
                mapa_etapas['FISCALIZACIÓN'] = idx_col
            elif 'INSTRU' in valor_str and 'INSTRUCCIÓN' not in mapa_etapas:
                mapa_etapas['INSTRUCCIÓN'] = idx_col
            elif ('DECIS' in valor_str or 'DESIC' in valor_str) and 'DECISIÓN' not in mapa_etapas:
                mapa_etapas['DECISIÓN'] = idx_col
            elif 'RECONSID' in valor_str and 'RECONSIDERACIÓN' not in mapa_etapas:
                mapa_etapas['RECONSIDERACIÓN'] = idx_col
            elif 'APELAC' in valor_str and 'APELACIÓN' not in mapa_etapas:
                mapa_etapas['APELACIÓN'] = idx_col

    # Detección automática para bloques multi-etapa:
    # Si se detectaron etapas (como FISCALIZACIÓN, INSTRUCCIÓN, DECISIÓN) pero no 'RESULTADO_ACTUAL'
    # (porque la primera tabla a la izquierda tiene el título general del quinquenio en lugar del rótulo de etapa),
    # se asigna automáticamente RESULTADO_ACTUAL a la primera tabla a la izquierda (columna 4).
    if len(mapa_etapas) > 0 and 'RESULTADO_ACTUAL' not in mapa_etapas:
        mapa_etapas['RESULTADO_ACTUAL'] = 4

    es_historico = len(mapa_etapas) <= 1
    if es_historico:
        # En periodos históricos la tabla única empieza en columna 5 o 6
        col_inicio_metas = 5
        mapa_etapas = {
            'FISCALIZACIÓN': col_inicio_metas,
            'RESULTADO_ACTUAL': col_inicio_metas
        }

    # 2. Buscar la fila donde están los encabezados de Años ('Año 1', 'Año 2'...)
    r_anios = None
    for r in range(r_ban + 1, min(r_ban + 6, len(df))):
        for c in range(4, min(35, len(df.columns))):
            t = str(df.iloc[r, c]).strip().upper()
            if 'AÑO 1' in t or t == '1' or 'ANO 1' in t:
                r_anios = r
                break
        if r_anios is not None:
            break
            
    if r_anios is None:
        r_anios = r_ban + 2

    # 3. Mapear columnas de métricas
    columnas_metricas = {}
    
    if es_historico:
        etapas_a_procesar = [('FISCALIZACIÓN', 4, len(df.columns)), ('RESULTADO_ACTUAL', 4, len(df.columns))]
    else:
        etapas_ordenadas = sorted(mapa_etapas.items(), key=lambda x: x[1])
        etapas_a_procesar = []
        for idx_e, (etapa, col_inicio_etapa) in enumerate(etapas_ordenadas):
            col_fin_etapa = etapas_ordenadas[idx_e + 1][1] if idx_e + 1 < len(etapas_ordenadas) else len(df.columns)
            etapas_a_procesar.append((etapa, col_inicio_etapa, col_fin_etapa))

    for etapa, col_start, col_end in etapas_a_procesar:
        if es_historico and etapa == 'RESULTADO_ACTUAL' and 'FISCALIZACIÓN' in columnas_metricas:
            columnas_metricas['RESULTADO_ACTUAL'] = columnas_metricas['FISCALIZACIÓN']
            continue
            
        metricas = {
            'Base': None,
            'Meta': {},
            'Ejecutado': {},
            'ICI': {},
            'Acumulado_Meta': None,
            'Acumulado_Ejecutado': None
        }
        
        # Buscar Base
        for c in range(max(0, col_start - 3), min(col_start + 4, len(df.columns))):
            for r in range(max(0, r_anios - 2), r_anios + 1):
                if 'BASE' in str(df.iloc[r, c] or '').upper():
                    metricas['Base'] = c
                    break
            if metricas['Base'] is not None:
                break
                
        # Detectar secciones en filas r_anios - 2 hasta r_anios
        sec_row = [None] * len(df.columns)
        for r_sec in range(max(0, r_anios - 2), r_anios):
            for c in range(col_start, col_end):
                val = str(df.iloc[r_sec, c] or '').strip().upper()
                if 'META' in val and 'BASE' not in val and 'UNIDAD' not in val:
                    sec_row[c] = 'Meta'
                elif 'EJEC' in val or 'OBTENIDO' in val:
                    sec_row[c] = 'Ejecutado'
                elif 'ICI' in val or 'CUMPLIMIENTO' in val:
                    sec_row[c] = 'ICI'
                    
        has_sec = any(sec_row[c] is not None for c in range(col_start, col_end))
        
        if has_sec:
            curr_sec = None
            for c in range(col_start, col_end):
                if sec_row[c]: curr_sec = sec_row[c]
                else: sec_row[c] = curr_sec
                
            for c in range(col_start, col_end):
                sec = sec_row[c]
                if not sec: continue
                t = str(df.iloc[r_anios, c] or '').strip().upper()
                if not t or t == 'NAN':
                    if r_anios + 1 < len(df):
                        t = str(df.iloc[r_anios + 1, c] or '').strip().upper()
                if not t or t == 'NAN': continue
                
                m_pt = re.search(r'PT\s*(\d+)', t)
                m_a = re.search(r'(?:AÑO|ANO)?\s*([1-9])\b', t)
                if 'ACUM' in t or 'ACUM' in str(df.iloc[r_anios - 1, c] or '').upper():
                    if sec == 'Meta' and metricas['Acumulado_Meta'] is None:
                        metricas['Acumulado_Meta'] = c
                    elif sec in ('Ejecutado', 'ICI') and metricas['Acumulado_Ejecutado'] is None:
                        metricas['Acumulado_Ejecutado'] = c
                elif m_pt:
                    metricas[sec][f'PT {m_pt.group(1)}'] = c
                elif m_a:
                    metricas[sec][int(m_a.group(1))] = c
        else:
            # Fallback counting
            contadores_anio = {i: 0 for i in range(1, 10)}
            contadores_pt = {}
            for c in range(col_start, col_end):
                t = str(df.iloc[r_anios, c] or '').strip().upper()
                if not t or t == 'NAN':
                    if r_anios + 1 < len(df):
                        t = str(df.iloc[r_anios + 1, c] or '').strip().upper()
                if not t or t == 'NAN': continue
                
                m_pt = re.search(r'PT\s*(\d+)', t)
                m_a = re.search(r'(?:AÑO|ANO)?\s*([1-9])\b', t)
                if 'ACUM' in t or 'ACUM' in str(df.iloc[r_anios - 1, c] or '').upper():
                    if metricas['Acumulado_Meta'] is None:
                        metricas['Acumulado_Meta'] = c
                    elif metricas['Acumulado_Ejecutado'] is None:
                        metricas['Acumulado_Ejecutado'] = c
                elif m_pt:
                    pt_k = f"PT {m_pt.group(1)}"
                    contadores_pt[pt_k] = contadores_pt.get(pt_k, 0) + 1
                    ap = contadores_pt[pt_k]
                    if ap == 1: metricas['Ejecutado'][pt_k] = c
                    elif ap == 2: metricas['ICI'][pt_k] = c
                elif m_a:
                    a_num = int(m_a.group(1))
                    contadores_anio[a_num] += 1
                    ap = contadores_anio[a_num]
                    if ap == 1: metricas['Meta'][a_num] = c
                    elif ap == 2: metricas['Ejecutado'][a_num] = c
                    elif ap == 3: metricas['ICI'][a_num] = c

        columnas_metricas[etapa] = metricas

    # Determinar fila de inicio de metas
    r_start_metas = r_anios + 1
    for r_check in range(r_anios + 1, min(r_anios + 4, len(df))):
        c2 = str(df.iloc[r_check, 1]).strip()
        c3 = str(df.iloc[r_check, 2]).strip()
        if c2.isdigit() or (c3 and c3.lower() not in ('nan', '') and len(c3) > 3 and not any(k in c3.upper() for k in ['AÑO', 'META', 'UNIDAD'])):
            r_start_metas = r_check
            break
            
    return mapa_etapas, columnas_metricas, r_start_metas

def extraer_todas_las_eps_dinamico():
    file_path = "Compilatorio ICI_ICG_EPS TOTALES_ACT EN PROCESO.xlsx"
    print("Iniciando extracción multi-periodo nacional (todos los periodos regulatorios por EPS)...")
    
    # 1. Cargar metadatos de informes linkeados
    dict_inf, dict_eps_meta = cargar_informes_totales(file_path)
    
    try:
        xls = pd.ExcelFile(file_path)
    except Exception as e:
        print(f"Error al cargar el archivo Excel: {e}")
        return
        
    # Incluir todas las hojas numéricas Y la EPS 008-052 (ATUSA)
    hojas_eps = [hoja for hoja in xls.sheet_names if hoja.isdigit() or hoja == '008-052']
    print(f"Total de hojas EPS a procesar: {len(hojas_eps)}")
    
    datos_extraidos_totales = []
    total_bloques_procesados = 0
    
    for hoja in hojas_eps:
        df = pd.read_excel(xls, sheet_name=hoja, header=None)
        
        cod_ep = hoja
        nombre_eps = str(df.iloc[1, 0]).strip() if pd.notna(df.iloc[1, 0]) else f"EPS {hoja}"
        cod_ep_num = norm_cod(cod_ep)
        
        # 1. Encontrar todos los bloques de periodos regulatorios en la hoja
        bloques = []
        vistos_san = []
        vistos_as = []
        for r in range(len(df)):
            for c in range(min(5, len(df.columns))):
                val = str(df.iloc[r, c] or '').strip().replace('\n', ' ')
                if "RESULTADOS DEL CUMPLIMIENTO" in val.upper() or "METAS DE SERVICIO MYGUAS" in val.upper():
                    es_as = 'SUBTERR' in val.upper() or 'MYGUAS' in val.upper() or 'AGUAS 059' in val.upper() or 'AGUAS 065' in val.upper()
                    if 'AGUA Y SANEAMIENTO' in val.upper():
                        es_as = False
                    vistos_act = vistos_as if es_as else vistos_san
                    pr, tipo_srv = parse_periodo_banner(val, vistos_act, cod_ep_num)
                    if pr:
                        if tipo_srv == 'Aguas Subterráneas':
                            vistos_as.append(pr)
                        else:
                            vistos_san.append(pr)
                        bloques.append((r, pr, tipo_srv))
                    break
                    
        # Fallback si no se detectó ningún banner: usar celdas fijas tradicionales
        if not bloques:
            pr_fallback = str(df.iloc[2, 0]).strip() if pd.notna(df.iloc[2, 0]) else "III PR"
            bloques = [(3, pr_fallback, 'Agua y Saneamiento')]
            
        total_bloques_procesados += len(bloques)
        
        # 2. Procesar cada bloque (periodo regulatorio) de la EPS
        for idx_b, (r_ban, periodo_reg, tipo_servicio) in enumerate(bloques):
            r_fin_bloque = bloques[idx_b + 1][0] if idx_b + 1 < len(bloques) else len(df)
            periodo_reg_romano = norm_periodo(periodo_reg)
            
            mapa_etapas, columnas_metricas, r_start = detectar_columnas_bloque(df, r_ban, r_fin_bloque, tipo_servicio)
            
            meta_eps_gen = dict_eps_meta.get((cod_ep_num, periodo_reg_romano, tipo_servicio)) or dict_eps_meta.get((cod_ep_num, periodo_reg_romano), {})
            departamento_val = meta_eps_gen.get('Departamento')
            tamano_val = meta_eps_gen.get('Tamano_EPS')
            
            memoria_id_meta = ""
            memoria_meta_principal = ""
            registros_por_etapa = {etapa: [] for etapa in mapa_etapas.keys()}
            
            for row_idx in range(r_start, r_fin_bloque):
                id_meta_crudo = str(df.iloc[row_idx, 1]).strip()
                desc_meta_crudo = str(df.iloc[row_idx, 2]).strip()
                unidad_medida_cruda = str(df.iloc[row_idx, 3]).strip()
                if unidad_medida_cruda.lower() in ('nan', '-'): unidad_medida_cruda = None
                
                texto_combinado = (id_meta_crudo + " " + desc_meta_crudo).lower()
                
                es_fila_icg = False
                if 'índice de cumplimiento global' in texto_combinado or 'indice de cumplimiento global' in texto_combinado or 'icg' in texto_combinado:
                    es_fila_icg = True
                elif any(k in texto_combinado for k in ['fuente:', 'elaboración:', 'elaboracion:', 'nota:']):
                    break
                    
                if (id_meta_crudo.lower() in ('nan', '')) and (desc_meta_crudo.lower() in ('nan', '')) and not es_fila_icg:
                    continue
                    
                if es_fila_icg:
                    nivel = "EPS"
                    id_meta_crudo = "ICG"
                    memoria_meta_principal = "Índice de Cumplimiento Global (ICG)"
                    desc_especifica = "Índice de Cumplimiento Global (ICG)"
                    unidad_medida_cruda = "%"
                else:
                    if id_meta_crudo not in ('nan', ''):
                        nivel = "EPS"
                        memoria_id_meta = id_meta_crudo
                        memoria_meta_principal = desc_meta_crudo
                        desc_especifica = desc_meta_crudo
                    else:
                        nivel = "Localidad"
                        id_meta_crudo = memoria_id_meta
                        desc_especifica = desc_meta_crudo
                        
                for etapa in mapa_etapas.keys():
                    metricas = columnas_metricas.get(etapa)
                    if not metricas: continue
                    
                    def agregar_registro(anio_etiqueta, v_meta, v_ejec, v_ici):
                        if v_meta is None and v_ejec is None and v_ici is None:
                            return
                        info_cruce = dict_inf.get((cod_ep_num, periodo_reg_romano, anio_etiqueta, tipo_servicio)) or dict_inf.get((cod_ep_num, periodo_reg_romano, anio_etiqueta), {})
                        
                        inf_etapa = None
                        inf_etapa_link = None
                        if etapa == 'FISCALIZACIÓN':
                            inf_etapa = info_cruce.get('Inf_Fiscalizacion') or info_cruce.get('Inf_Fisc_Final') or info_cruce.get('Inf_Fisc_Inicial')
                            inf_etapa_link = info_cruce.get('Inf_Fiscalizacion_Link') or info_cruce.get('Inf_Fisc_Final_Link') or info_cruce.get('Inf_Fisc_Inicial_Link')
                        elif etapa == 'INSTRUCCIÓN':
                            inf_etapa = info_cruce.get('Inf_PAS_Instruccion')
                            inf_etapa_link = info_cruce.get('Inf_PAS_Instruccion_Link')
                        elif etapa == 'DECISIÓN':
                            inf_etapa = info_cruce.get('Inf_PAS_Decision')
                            inf_etapa_link = info_cruce.get('Inf_PAS_Decision_Link')
                        elif etapa == 'RECONSIDERACIÓN':
                            inf_etapa = info_cruce.get('Recurso_Reconsideracion')
                            inf_etapa_link = info_cruce.get('Recurso_Reconsideracion_Link')
                        elif etapa == 'APELACIÓN':
                            inf_etapa = info_cruce.get('Recurso_Apelacion')
                            inf_etapa_link = info_cruce.get('Recurso_Apelacion_Link')
                        elif etapa == 'RESULTADO_ACTUAL':
                            inf_etapa = info_cruce.get('Inf_Fiscalizacion') or info_cruce.get('Inf_Fisc_Final') or info_cruce.get('Inf_Fisc_Inicial')
                            inf_etapa_link = info_cruce.get('Inf_Fiscalizacion_Link') or info_cruce.get('Inf_Fisc_Final_Link') or info_cruce.get('Inf_Fisc_Inicial_Link')
                            
                        registros_por_etapa[etapa].append({
                            'Cod_EP': cod_ep,
                            'Nombre_EPS': nombre_eps,
                            'Periodo_Regulatorio': periodo_reg,
                            'Tipo_Servicio': tipo_servicio,
                            'Departamento': info_cruce.get('Departamento') or departamento_val,
                            'Tamano_EPS': info_cruce.get('Tamano_EPS') or tamano_val,
                            'Estado_Evaluacion': info_cruce.get('Estado_Evaluacion'),
                            'Quinquenio': info_cruce.get('Quinquenio'),
                            'Rango_Anio': info_cruce.get('Rango_Anio'),
                            'ID_Meta_General': id_meta_crudo,
                            'Meta_Principal': memoria_meta_principal,
                            'Nivel_Evaluacion': nivel,
                            'Descripcion_Especifica': desc_especifica,
                            'Unidad_Medida': unidad_medida_cruda,
                            'Etapa': etapa,
                            'Año_Regulatorio': anio_etiqueta,
                            'Valor_Exigido': v_meta,
                            'Valor_Ejecutado': v_ejec,
                            'ICI': v_ici,
                            'Informe_Etapa': inf_etapa,
                            'Informe_Etapa_Link': inf_etapa_link,
                            'Inf_Fisc_Inicial': info_cruce.get('Inf_Fisc_Inicial'),
                            'Inf_Fisc_Inicial_Link': info_cruce.get('Inf_Fisc_Inicial_Link'),
                            'Inf_Fisc_Final': info_cruce.get('Inf_Fisc_Final'),
                            'Inf_Fisc_Final_Link': info_cruce.get('Inf_Fisc_Final_Link'),
                            'Inf_Fiscalizacion': info_cruce.get('Inf_Fiscalizacion'),
                            'Inf_Fiscalizacion_Link': info_cruce.get('Inf_Fiscalizacion_Link'),
                            'Inf_Fisc_Complementario': info_cruce.get('Inf_Fisc_Complementario'),
                            'Inf_Fisc_Complementario_Link': info_cruce.get('Inf_Fisc_Complementario_Link'),
                            'Inf_Fisc_MedidasCorrectivas': info_cruce.get('Inf_Fisc_MedidasCorrectivas'),
                            'Inf_Fisc_MedidasCorrectivas_Link': info_cruce.get('Inf_Fisc_MedidasCorrectivas_Link'),
                            'Inf_PAS_Instruccion': info_cruce.get('Inf_PAS_Instruccion'),
                            'Inf_PAS_Instruccion_Link': info_cruce.get('Inf_PAS_Instruccion_Link'),
                            'Inf_PAS_Complementario': info_cruce.get('Inf_PAS_Complementario'),
                            'Inf_PAS_Complementario_Link': info_cruce.get('Inf_PAS_Complementario_Link'),
                            'Inf_PAS_Decision': info_cruce.get('Inf_PAS_Decision'),
                            'Inf_PAS_Decision_Link': info_cruce.get('Inf_PAS_Decision_Link'),
                            'Recurso_Reconsideracion': info_cruce.get('Recurso_Reconsideracion'),
                            'Recurso_Reconsideracion_Link': info_cruce.get('Recurso_Reconsideracion_Link'),
                            'Recurso_Apelacion': info_cruce.get('Recurso_Apelacion'),
                            'Recurso_Apelacion_Link': info_cruce.get('Recurso_Apelacion_Link')
                        })
                        
                    # 1. AÑO BASE
                    if not es_fila_icg and metricas['Base'] is not None:
                        val_base = limpiar_valor(df.iloc[row_idx, metricas['Base']], unidad_medida_cruda)
                        agregar_registro('Año Base', val_base, None, None)
                        
                    # 2. AÑOS REGULATORIOS (1..5) Y AÑOS TRANSITORIOS (PT 1..N)
                    anios_nums = set()
                    for s in ('Meta', 'Ejecutado', 'ICI'):
                        for k in metricas[s].keys():
                            if isinstance(k, int):
                                anios_nums.add(k)
                    tiene_en_informes = (cod_ep_num, periodo_reg_romano, "Año 1", tipo_servicio) in dict_inf
                    anios_ordenados = [
                        f"Año {a}" for a in sorted(anios_nums)
                        if not tiene_en_informes or (cod_ep_num, periodo_reg_romano, f"Año {a}", tipo_servicio) in dict_inf
                    ]
                    
                    pts_encontrados = set()
                    for s in ('Meta', 'Ejecutado', 'ICI'):
                        for k in metricas[s].keys():
                            if isinstance(k, str) and k.startswith('PT'):
                                pts_encontrados.add(k)
                                
                    def orden_pt(pt_str):
                        m = re.search(r'\d+', pt_str)
                        return int(m.group()) if m else 99
                        
                    for pt in sorted(pts_encontrados, key=orden_pt):
                        anios_ordenados.append(pt)
                        
                    for etiqueta_anio in anios_ordenados:
                        if etiqueta_anio.startswith("Año "):
                            clave_k = int(etiqueta_anio.replace("Año ", ""))
                        else:
                            clave_k = etiqueta_anio
                            
                        idx_meta = metricas['Meta'].get(clave_k)
                        idx_ejec = metricas['Ejecutado'].get(clave_k)
                        idx_ici = metricas['ICI'].get(clave_k)
                        
                        if es_fila_icg:
                            val_meta = None
                            val_ejec = None
                            val_ici = limpiar_valor(df.iloc[row_idx, idx_ici], '%', es_ici=True) if idx_ici else None
                        else:
                            val_meta = limpiar_valor(df.iloc[row_idx, idx_meta], unidad_medida_cruda) if idx_meta else None
                            val_ejec = limpiar_valor(df.iloc[row_idx, idx_ejec], unidad_medida_cruda) if idx_ejec else None
                            val_ici = limpiar_valor(df.iloc[row_idx, idx_ici], unidad_medida_cruda, es_ici=True) if idx_ici else None
                            
                        agregar_registro(etiqueta_anio, val_meta, val_ejec, val_ici)
                        
                    # 3. ACUMULADO
                    if not es_fila_icg:
                        idx_acum_m = metricas['Acumulado_Meta']
                        idx_acum_e = metricas['Acumulado_Ejecutado']
                        val_acum_m = limpiar_valor(df.iloc[row_idx, idx_acum_m], unidad_medida_cruda) if idx_acum_m else None
                        val_acum_e = limpiar_valor(df.iloc[row_idx, idx_acum_e], unidad_medida_cruda) if idx_acum_e else None
                        agregar_registro('Acumulado', val_acum_m, val_acum_e, None)
                        
                if es_fila_icg:
                    break
                    
            for etapa, regs in registros_por_etapa.items():
                if etapa in ('RECONSIDERACIÓN', 'APELACIÓN'):
                    tiene_ici = any(
                        r.get('ICI') is not None
                        and str(r.get('ICI')).strip() not in ('', '-')
                        and r.get('ID_Meta_General') != 'ICG'
                        for r in regs
                    )
                    if not tiene_ici:
                        continue
                datos_extraidos_totales.extend(regs)

    if datos_extraidos_totales:
        df_final = pd.DataFrame(datos_extraidos_totales)
        output_name = "Base_EPS_Nacional_Estructurada_Final.xlsx"
        print(f"Escribiendo resultado en '{output_name}'...")
        df_final.to_excel(output_name, index=False)
        print(f"¡Éxito total! Se extrajeron {len(df_final)} registros enriquecidos.")
        print(f"EPS procesadas: {df_final['Cod_EP'].nunique()}")
        print(f"Total bloques/periodos procesados: {total_bloques_procesados}")
        print(f"Periodos regulatorios encontrados: {df_final['Periodo_Regulatorio'].unique()}")
        print(f"Años presentes: {df_final['Año_Regulatorio'].unique()}")
        print(f"Registros con informe vinculado: {df_final['Informe_Etapa'].notna().sum()}")

if __name__ == "__main__":
    extraer_todas_las_eps_dinamico()
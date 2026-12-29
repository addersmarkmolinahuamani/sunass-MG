import os
import re
import json
from datetime import datetime, date
import pandas as pd
import numpy as np

from extractor import (
    cargar_matriz_informes_completa,
    norm_cod,
    norm_periodo,
    norm_anio,
)

MESES_NOMBRES_ES = [
    '', 'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
]


def _normalizar_cod3(val):
    cod = norm_cod(val)
    return str(cod).zfill(3) if cod is not None else ''


def _normalizar_periodo_etiqueta(per):
    rom = norm_periodo(per)
    return f"{rom} PR" if rom in ('I', 'II', 'III', 'IV', 'V') else (str(per).strip() if per else '')


def _limpiar_nan(val):
    if val is None:
        return None
    if isinstance(val, float) and np.isnan(val):
        return None
    return val


def generar_fechas_informes(matriz_informes, df_metas, ruta_salida='fechas_informes.js'):
    """
    Genera automáticamente fechas_informes.js con:
      - MAPA_QUINQUENIOS
      - MAPA_RANGOS_ANIOS
      - MAPA_ANIOS_PERIODO
    a partir de la matriz completa de informes (ya normalizada) y el DataFrame de metas.
    """
    mapa_quinquenios = {}
    mapa_rangos_anios = {}
    anios_por_grupo = {}

    # Preferir 'Agua y Saneamiento' para las claves cortas sin tipo_servicio
    matriz_ordenada = sorted(
        matriz_informes,
        key=lambda x: (0 if (x.get('Tipo_Servicio') or 'Agua y Saneamiento') == 'Agua y Saneamiento' else 1)
    )

    for reg in matriz_ordenada:
        cod3 = _normalizar_cod3(reg.get('Cod_EP'))
        per = _normalizar_periodo_etiqueta(reg.get('Periodo_Regulatorio'))
        anio = str(reg.get('Año_Regulatorio') or '').strip()
        srv = str(reg.get('Tipo_Servicio') or 'Agua y Saneamiento').strip()
        if not cod3 or not per:
            continue

        quinq = reg.get('Quinquenio')
        if quinq and str(quinq).strip() not in ('', '-', 'None', 'nan'):
            q_clean = str(quinq).strip()
            clave_q_srv = f"{cod3}_{per}_{srv}"
            clave_q = f"{cod3}_{per}"
            if srv == 'Aguas Subterráneas':
                mapa_quinquenios[clave_q_srv] = q_clean
            if clave_q not in mapa_quinquenios:
                mapa_quinquenios[clave_q] = q_clean

        rango = reg.get('Rango_Anio')
        if anio and rango and str(rango).strip() not in ('', '-', 'None', 'nan'):
            r_clean = str(rango).strip()
            if srv == 'Aguas Subterráneas':
                mapa_rangos_anios[f"{cod3}_{per}_{anio}_{srv}"] = r_clean
            clave_r = f"{cod3}_{per}_{anio}"
            if clave_r not in mapa_rangos_anios:
                mapa_rangos_anios[clave_r] = r_clean

        m_a = re.match(r'^Año\s+([1-9])$', anio)
        if m_a:
            anios_por_grupo.setdefault((cod3, per, srv), set()).add(int(m_a.group(1)))

    # Complementar años por periodo desde metas si algún periodo no aparece en matriz_informes
    if df_metas is not None and not df_metas.empty:
        cols_req = ['Cod_EP', 'Periodo_Regulatorio', 'Año_Regulatorio']
        if all(c in df_metas.columns for c in cols_req):
            subset = df_metas[['Cod_EP', 'Periodo_Regulatorio', 'Año_Regulatorio'] + (['Tipo_Servicio'] if 'Tipo_Servicio' in df_metas.columns else [])].drop_duplicates()
            for _, row in subset.iterrows():
                cod3 = _normalizar_cod3(row['Cod_EP'])
                per = _normalizar_periodo_etiqueta(row['Periodo_Regulatorio'])
                anio = str(row['Año_Regulatorio'] or '').strip()
                srv = str(row['Tipo_Servicio'] or 'Agua y Saneamiento').strip() if 'Tipo_Servicio' in subset.columns else 'Agua y Saneamiento'
                m_a = re.match(r'^Año\s+([1-9])$', anio)
                if cod3 and per and m_a:
                    gk = (cod3, per, srv)
                    if gk not in anios_por_grupo:
                        anios_por_grupo[gk] = set()
                    anios_por_grupo[gk].add(int(m_a.group(1)))

    mapa_anios_periodo = {}
    for (cod3, per, srv) in sorted(anios_por_grupo.keys(), key=lambda t: (t[0], t[1], 0 if t[2] == 'Agua y Saneamiento' else 1)):
        lista_anios = sorted(anios_por_grupo[(cod3, per, srv)])
        mapa_anios_periodo[f"{cod3}_{per}_{srv}"] = lista_anios
        clave_corta = f"{cod3}_{per}"
        if clave_corta not in mapa_anios_periodo:
            mapa_anios_periodo[clave_corta] = lista_anios

    with open(ruta_salida, 'w', encoding='utf-8') as f:
        f.write('// Mapeos oficiales de Quinquenios y Rangos de Años Regulatorios\n')
        f.write('// Generado automáticamente desde Compilatorio ICI_ICG_EPS TOTALES_ACT EN PROCESO.xlsx\n')
        f.write('const MAPA_QUINQUENIOS = ')
        json.dump(mapa_quinquenios, f, ensure_ascii=False, separators=(',', ':'))
        f.write(';\n\n')
        f.write('const MAPA_RANGOS_ANIOS = ')
        json.dump(mapa_rangos_anios, f, ensure_ascii=False, separators=(',', ':'))
        f.write(';\n\n')
        f.write('const MAPA_ANIOS_PERIODO = ')
        json.dump(mapa_anios_periodo, f, ensure_ascii=False, separators=(',', ':'))
        f.write(';\n')

    print(
        f"Generado '{ruta_salida}': {len(mapa_quinquenios)} quinquenios, "
        f"{len(mapa_rangos_anios)} rangos de año, {len(mapa_anios_periodo)} entradas de años por periodo."
    )
    return mapa_quinquenios, mapa_rangos_anios, mapa_anios_periodo


def exportar_base_web(
    ruta_excel="Base_EPS_Nacional_Estructurada_Final.xlsx",
    ruta_compilatorio="Compilatorio ICI_ICG_EPS TOTALES_ACT EN PROCESO.xlsx",
    ruta_salida="datos_sunass.js",
    ruta_fechas="fechas_informes.js",
):
    print(f"Leyendo la base de datos consolidada: {ruta_excel}...")
    df = pd.read_excel(ruta_excel)
    df = df.astype(object).where(pd.notna(df), None)

    # 1. Dataset de Metas e Indicadores (empaquetado columnar/diccionario ~90% más liviano)
    dict_cols_preferidas = [
        'Cod_EP', 'Nombre_EPS', 'Periodo_Regulatorio', 'Tipo_Servicio',
        'Departamento', 'Tamano_EPS', 'Estado_Evaluacion',
        'ID_Meta_General', 'Meta_Principal', 'Nivel_Evaluacion',
        'Descripcion_Especifica', 'Unidad_Medida', 'Etapa', 'Año_Regulatorio'
    ]
    val_cols_preferidas = ['Valor_Exigido', 'Valor_Ejecutado', 'ICI']

    dict_cols = [c for c in dict_cols_preferidas if c in df.columns]
    val_cols = [c for c in val_cols_preferidas if c in df.columns]

    diccionarios = {}
    mapas_indice = {}
    for col in dict_cols:
        valores_col = [_limpiar_nan(v) for v in df[col].tolist()]
        unicos = list(dict.fromkeys(valores_col))
        diccionarios[col] = unicos
        mapas_indice[col] = {v: i for i, v in enumerate(unicos)}

    columnas_listas_idx = [
        [mapas_indice[col][_limpiar_nan(v)] for v in df[col].tolist()]
        for col in dict_cols
    ]
    columnas_listas_val = [
        [_limpiar_nan(v) for v in df[col].tolist()]
        for col in val_cols
    ]

    n_filas = len(df)
    filas_empaquetadas = []
    for i in range(n_filas):
        fila = [col_lst[i] for col_lst in columnas_listas_idx]
        fila.extend(col_lst[i] for col_lst in columnas_listas_val)
        filas_empaquetadas.append(fila)

    pack = {
        'c': dict_cols,
        'n': val_cols,
        'v': [diccionarios[col] for col in dict_cols],
        'r': filas_empaquetadas,
    }

    # 2. Matriz completa de Informes desde 'INFORMES TOTALES' (preserva Suspendidos, En curso y futuros)
    matriz_informes, fecha_act = cargar_matriz_informes_completa(ruta_compilatorio)

    claves_grupos_excel = set()
    for reg in matriz_informes:
        c_n = norm_cod(reg.get('Cod_EP'))
        p_r = norm_periodo(reg.get('Periodo_Regulatorio'))
        s_t = reg.get('Tipo_Servicio') or 'Agua y Saneamiento'
        if c_n and p_r:
            claves_grupos_excel.add((c_n, p_r, s_t))

    # Complementar únicamente periodos históricos presentes en Excel estructurado que no estén en INFORMES TOTALES
    cols_informes = [
        'Cod_EP', 'Nombre_EPS', 'Periodo_Regulatorio', 'Año_Regulatorio', 'Tipo_Servicio', 'Estado_Evaluacion',
        'Quinquenio', 'Rango_Anio',
        'Inf_Fisc_Inicial', 'Inf_Fisc_Inicial_Link',
        'Inf_Fisc_Final', 'Inf_Fisc_Final_Link',
        'Inf_Fiscalizacion', 'Inf_Fiscalizacion_Link',
        'Inf_Fisc_Complementario', 'Inf_Fisc_Complementario_Link',
        'Inf_Fisc_MedidasCorrectivas', 'Inf_Fisc_MedidasCorrectivas_Link',
        'Inf_PAS_Instruccion', 'Inf_PAS_Instruccion_Link',
        'Inf_PAS_Complementario', 'Inf_PAS_Complementario_Link',
        'Inf_PAS_Decision', 'Inf_PAS_Decision_Link',
        'Recurso_Reconsideracion', 'Recurso_Reconsideracion_Link',
        'Recurso_Apelacion', 'Recurso_Apelacion_Link'
    ]
    cols_inf_presentes = [c for c in cols_informes if c in df.columns]
    subset_cols = ['Cod_EP', 'Periodo_Regulatorio', 'Año_Regulatorio']
    if 'Tipo_Servicio' in cols_inf_presentes:
        subset_cols.append('Tipo_Servicio')
    df_inf_extra = df[cols_inf_presentes].drop_duplicates(subset=subset_cols)
    df_inf_extra = df_inf_extra[~df_inf_extra['Año_Regulatorio'].isin(['Año Base', 'Acumulado'])]

    extras_agregados = 0
    for rec in df_inf_extra.to_dict(orient='records'):
        c_n = norm_cod(rec.get('Cod_EP'))
        p_r = norm_periodo(rec.get('Periodo_Regulatorio'))
        a_n = norm_anio(rec.get('Año_Regulatorio'))
        s_t = rec.get('Tipo_Servicio') or 'Agua y Saneamiento'
        if not (c_n and p_r and a_n) or a_n in ('Año Base', 'Acumulado'):
            continue
        if (c_n, p_r, s_t) not in claves_grupos_excel:
            rec_clean = {k: _limpiar_nan(v) for k, v in rec.items()}
            rec_clean['Cod_EP'] = c_n
            rec_clean['Periodo_Regulatorio'] = f"{p_r} PR" if p_r in ('I', 'II', 'III', 'IV', 'V') else p_r
            rec_clean['Año_Regulatorio'] = a_n
            matriz_informes.append(rec_clean)
            extras_agregados += 1

    # 3. Metadatos del compilatorio
    mtime = datetime.fromtimestamp(os.path.getmtime(ruta_compilatorio)).date() if os.path.exists(ruta_compilatorio) else date.today()
    if fecha_act is None or fecha_act < mtime:
        # Priorizar fecha de modificación si es más reciente que la celda estática de cabecera
        fecha_meta = mtime if fecha_act is None else fecha_act
    else:
        fecha_meta = fecha_act
    # Conservar la fecha de corte oficial de INFORMES TOTALES si existe; si no, mtime
    fecha_display = fecha_meta
    fecha_texto = f"{MESES_NOMBRES_ES[fecha_display.month]} {fecha_display.year}"

    total_eps = int(df['Cod_EP'].apply(norm_cod).nunique()) if 'Cod_EP' in df.columns else 0
    total_suspendidos = sum(
        1 for x in matriz_informes
        if x.get('Estado_Evaluacion') and 'suspend' in str(x.get('Estado_Evaluacion')).lower()
    )

    metadatos = {
        'fecha_actualizacion': fecha_display.isoformat(),
        'fecha_actualizacion_excel': mtime.isoformat(),
        'fecha_actualizacion_texto': fecha_texto,
        'generado_en': datetime.now().strftime('%Y-%m-%d %H:%M'),
        'total_metas': n_filas,
        'total_informes': len(matriz_informes),
        'total_suspendidos': total_suspendidos,
        'total_eps': total_eps,
    }

    # 4. Escribir datos_sunass.js compacto con decodificador inline 100% compatible con file://
    print(
        f"Escribiendo {n_filas} metas (compactadas) y {len(matriz_informes)} informes "
        f"(extras históricos: {extras_agregados}, suspendidos: {total_suspendidos}) en '{ruta_salida}'..."
    )
    decodificador_js = (
        "const baseDatosNacional = (function(p){\n"
        "  const c = p.c, n = p.n, v = p.v, r = p.r, cl = c.length, nl = n.length;\n"
        "  const out = new Array(r.length);\n"
        "  for (let i = 0; i < r.length; i++) {\n"
        "    const row = r[i], o = {};\n"
        "    for (let j = 0; j < cl; j++) o[c[j]] = v[j][row[j]];\n"
        "    for (let j = 0; j < nl; j++) o[n[j]] = row[cl + j];\n"
        "    out[i] = o;\n"
        "  }\n"
        "  return out;\n"
        "})(__sunassPack);\n"
    )

    with open(ruta_salida, "w", encoding="utf-8") as f:
        f.write("// Base de datos generada automáticamente desde Python (formato compacto)\n")
        f.write("const METADATOS_COMPILATORIO = ")
        json.dump(metadatos, f, ensure_ascii=False, separators=(',', ':'))
        f.write(";\n\n")
        f.write("const __sunassPack = ")
        json.dump(pack, f, ensure_ascii=False, separators=(',', ':'), allow_nan=False)
        f.write(";\n")
        f.write(decodificador_js)
        f.write("\n// Matriz de informes y resoluciones linkeados por EPS, Periodo y Año\n")
        f.write("const matrizInformesNacional = ")
        json.dump(matriz_informes, f, ensure_ascii=False, separators=(',', ':'), allow_nan=False)
        f.write(";\n")

    size_mb = os.path.getsize(ruta_salida) / (1024 * 1024)
    print(f"¡Éxito! '{ruta_salida}' generado ({size_mb:.2f} MB).")

    # 5. Generar fechas_informes.js automáticamente
    generar_fechas_informes(matriz_informes, df, ruta_salida=ruta_fechas)

    return metadatos, matriz_informes


if __name__ == "__main__":
    exportar_base_web()
    try:
        from generar_estudios_tarifarios import generar_estudios_tarifarios
        generar_estudios_tarifarios()
    except Exception as e:
        print(f"Nota: No se pudo generar estudios_tarifarios.js: {e}")

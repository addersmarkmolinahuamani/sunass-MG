import os
import re
import json
from datetime import datetime

from extractor import extraer_todas_las_eps_dinamico, _parse_rango_meses, _es_rango_valido_12m
from script_exportador_web import exportar_base_web
from generar_estudios_tarifarios import generar_estudios_tarifarios


def actualizar_cache_buster_html(ruta_html='index.html', version_tag=None):
    if version_tag is None:
        version_tag = datetime.now().strftime('%Y%m%d_%H%M')
    with open(ruta_html, 'r', encoding='utf-8') as f:
        contenido = f.read()

    patron = r'((?:(?:fechas_informes|estudios_tarifarios|resoluciones_cd|datos_sunass)\.js|css/(?:tailwind\.min|styles)\.css|js/[a-z]+\.js)\?v=)[^"\']+'
    nuevo, count = re.subn(patron, rf'\g<1>{version_tag}', contenido)
    if count == 0:
        print("Advertencia: no se encontraron etiquetas ?v=... para los archivos JS en index.html.")
        return version_tag, 0

    with open(ruta_html, 'w', encoding='utf-8') as f:
        f.write(nuevo)
    print(f"Cache-buster actualizado a '?v={version_tag}' en {count} referencias de {ruta_html}.")
    return version_tag, count


def validar_rangos_js(ruta_fechas='fechas_informes.js', matriz_informes=None):
    with open(ruta_fechas, 'r', encoding='utf-8') as f:
        txt = f.read()
    m = re.search(r'const MAPA_RANGOS_ANIOS = (\{.*?\});', txt)
    anomalias_mapa = []
    if m:
        mapa = json.loads(m.group(1))
        for k, v in mapa.items():
            if 'PT ' in k:
                continue
            parsed = _parse_rango_meses(v)
            if not _es_rango_valido_12m(parsed):
                anomalias_mapa.append((k, v))

    anomalias_matriz = []
    if matriz_informes:
        for reg in matriz_informes:
            anio = str(reg.get('Año_Regulatorio') or '')
            if not anio.startswith('Año '):
                continue
            rango = reg.get('Rango_Anio')
            if not rango:
                continue
            parsed = _parse_rango_meses(rango)
            if not _es_rango_valido_12m(parsed):
                anomalias_matriz.append((reg.get('Cod_EP'), reg.get('Periodo_Regulatorio'), anio, rango))

    return anomalias_mapa, anomalias_matriz


def main():
    print("=" * 72)
    print("ACTUALIZACIÓN INTEGRAL DEL TABLERO SUNASS")
    print("=" * 72)

    # 1. Extraer metas y cruzar informes desde el Excel compilatorio
    print("\n[1/5] Extrayendo hojas EPS e INFORMES TOTALES...")
    extraer_todas_las_eps_dinamico()

    # 2. Exportar datos_sunass.js (compacto) y fechas_informes.js
    print("\n[2/5] Exportando datos_sunass.js compacto y fechas_informes.js...")
    metadatos, matriz_informes = exportar_base_web()

    # 3. Extraer Estudios Tarifarios (ET) y RCD
    print("\n[3/5] Generando estudios_tarifarios.js y resoluciones_cd.js...")
    total_et, total_rcd = generar_estudios_tarifarios()

    # 4. Actualizar versión (?v=...) en index.html
    print("\n[4/5] Actualizando cache-buster en index.html...")
    version_tag, refs = actualizar_cache_buster_html('index.html')

    # 5. Validaciones automáticas
    print("\n[5/5] Ejecutando validaciones automáticas...")
    anomalias_mapa, anomalias_matriz = validar_rangos_js('fechas_informes.js', matriz_informes)
    size_mb = os.path.getsize('datos_sunass.js') / (1024 * 1024)

    print("\n" + "=" * 72)
    print("RESUMEN DE VALIDACIÓN")
    print("=" * 72)
    print(f"  Fecha corte (Excel):       {metadatos['fecha_actualizacion']} ({metadatos['fecha_actualizacion_texto']})")
    print(f"  Archivo modificado:        {metadatos['fecha_actualizacion_excel']}")
    print(f"  EPS procesadas:            {metadatos['total_eps']}")
    print(f"  Registros de metas:        {metadatos['total_metas']:,}")
    print(f"  Registros de informes:     {metadatos['total_informes']:,}")
    print(f"  Informes suspendidos:      {metadatos['total_suspendidos']:,}")
    print(f"  Estudios Tarifarios (ET):  {total_et:,}")
    print(f"  Resoluciones CD (RCD):     {total_rcd:,}")
    print(f"  Tamaño datos_sunass.js:    {size_mb:.2f} MB")
    print(f"  Cache-buster index.html:   ?v={version_tag} ({refs} refs)")
    print(f"  Anomalías MAPA_RANGOS:     {len(anomalias_mapa)}")
    print(f"  Anomalías matrizInformes:  {len(anomalias_matriz)}")
    if anomalias_mapa:
        print("  Ejemplos MAPA_RANGOS:", anomalias_mapa[:10])
    if anomalias_matriz:
        print("  Ejemplos matrizInformes:", anomalias_matriz[:10])
    print("=" * 72)


if __name__ == '__main__':
    main()

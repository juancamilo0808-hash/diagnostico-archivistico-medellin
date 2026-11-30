"""Contraste entre el Diagnóstico Territorial Archivístico y el FURAG.

El FURAG (Formulario Único de Reporte y Avance de Gestión, Función Pública) mide el
desempeño institucional. Este módulo lee los resultados de la política de Gestión
Documental desde un CSV editable en Excel y los compara, componente por componente,
con el diagnóstico de cada entidad.
"""
import csv
import io
import os
import re
import unicodedata

ARCHIVO_FURAG = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'furag_gestion_documental.csv')

# Diferencia máxima, en puntos, para considerar coherentes el diagnóstico y el FURAG.
UMBRAL_CONTRASTE_FURAG = 15

# Columnas del CSV (en este orden) y clave de cada componente en la herramienta.
COLUMNAS = ['Código', 'Entidad', 'NIT', 'Vigencia', 'IDI', 'Gestión documental',
            'Estratégico', 'Administración de archivos', 'Procesos de la gestión documental',
            'Tecnológico', 'Cultural', 'Fuente']
COLUMNA_COMPONENTE = {
    'estrategico': 'Estratégico',
    'administracion_archivos': 'Administración de archivos',
    'procesos_documentales': 'Procesos de la gestión documental',
    'tecnologico': 'Tecnológico',
    'cultural': 'Cultural',
}
COLUMNAS_PUNTAJE = ['IDI', 'Gestión documental'] + list(COLUMNA_COMPONENTE.values())

LECTURA_COHERENTE = 'Coherente'
LECTURA_MAS_ALTO = 'El diagnóstico da más alto que el FURAG: revisar evidencias'
LECTURA_MAS_BAJO = 'El diagnóstico da más bajo que el FURAG: revisar respuestas'
LECTURA_SIN_DATO = 'Sin dato para comparar'

_cache = {'mtime': None, 'filas': []}


def normalizar_nombre(texto):
    """Sin tildes, sin mayúsculas y sin signos: «Alcaldía de Medellín» → «alcaldia de medellin»."""
    texto = unicodedata.normalize('NFD', str(texto or '').strip().lower())
    texto = ''.join(c for c in texto if unicodedata.category(c) != 'Mn')
    texto = ''.join(c if c.isalnum() else ' ' for c in texto)
    return ' '.join(texto.split())


def normalizar_nit(nit):
    """Solo los dígitos del NIT, sin el dígito de verificación: «890.905.211-1» → «890905211»."""
    base = str(nit or '').split('-')[0]
    return re.sub(r'\D', '', base)


def leer_numero(valor):
    """Acepta «72,4», «72.4», «72,4 %» o «1.234,5». Celda vacía o texto = sin dato (None)."""
    texto = str(valor or '').strip().replace('%', '').replace(' ', '').replace(' ', '')
    if not texto or texto in {'-', '—', 'N/A', 'n/a', 'ND', 'nd'}:
        return None
    if ',' in texto and '.' in texto:          # 1.234,5 → 1234.5
        texto = texto.replace('.', '').replace(',', '.')
    else:
        texto = texto.replace(',', '.')
    try:
        return float(texto)
    except ValueError:
        return None


def _leer_texto(ruta):
    with open(ruta, 'rb') as f:
        crudo = f.read()
    for codificacion in ('utf-8-sig', 'cp1252', 'latin-1'):   # Excel en Windows guarda en cp1252
        try:
            return crudo.decode(codificacion)
        except UnicodeDecodeError:
            continue
    return crudo.decode('utf-8', errors='replace')


def leer_furag(ruta=None):
    """Filas del CSV con los puntajes ya convertidos a número. Acepta separador «;» o «,»."""
    ruta = ruta or ARCHIVO_FURAG
    if not os.path.exists(ruta):
        return []
    mtime = os.path.getmtime(ruta)
    if ruta == ARCHIVO_FURAG and _cache['mtime'] == mtime:
        return _cache['filas']
    texto = _leer_texto(ruta)
    primera = texto.splitlines()[0] if texto else ''
    separador = ';' if primera.count(';') >= primera.count(',') else ','
    filas = []
    for fila in csv.DictReader(io.StringIO(texto), delimiter=separador):
        fila = {(k or '').strip(): (v or '').strip() for k, v in fila.items() if k}
        if not (fila.get('Código') or fila.get('Entidad') or fila.get('NIT')):
            continue
        datos = {c: fila.get(c, '') for c in ('Código', 'Entidad', 'NIT', 'Vigencia', 'Fuente')}
        for c in COLUMNAS_PUNTAJE:
            datos[c] = leer_numero(fila.get(c))
        datos['tiene_datos'] = any(datos[c] is not None for c in COLUMNAS_PUNTAJE)
        filas.append(datos)
    if ruta == ARCHIVO_FURAG:
        _cache.update(mtime=mtime, filas=filas)
    return filas


def buscar_fila(filas, codigo=None, nombre=None, nit=None):
    """Fila del FURAG de una entidad: por código CDA, luego por nombre normalizado y, por último,
    por NIT, solo si ese NIT no lo comparten varias entidades del archivo.
    Devuelve (fila, criterio) o (None, None)."""
    codigo = (codigo or '').strip().upper()
    if codigo:
        for f in filas:
            if f['Código'].strip().upper() == codigo:
                return f, 'código CDA'
    clave = normalizar_nombre(nombre)
    if clave:
        for f in filas:
            if normalizar_nombre(f['Entidad']) == clave:
                return f, 'nombre'
    nit = normalizar_nit(nit)
    if nit:
        coincidencias = [f for f in filas if normalizar_nit(f['NIT']) == nit]
        if len(coincidencias) == 1:
            return coincidencias[0], 'NIT'
    return None, None


def lectura(diferencia, umbral=UMBRAL_CONTRASTE_FURAG):
    if diferencia is None:
        return LECTURA_SIN_DATO, 'na'
    if diferencia > umbral:
        return LECTURA_MAS_ALTO, 'alto'
    if diferencia < -umbral:
        return LECTURA_MAS_BAJO, 'bajo'
    return LECTURA_COHERENTE, 'ok'


def contrastar(componentes_diagnostico, componentes_nombres, fila, umbral=UMBRAL_CONTRASTE_FURAG):
    """componentes_diagnostico: clave → valor 0-1 (o None). componentes_nombres: [(clave, nombre)].
    Devuelve las filas de la tabla y el resumen."""
    tabla = []
    for i, (clave, nombre) in enumerate(componentes_nombres, start=1):
        v = componentes_diagnostico.get(clave)
        diag = round(v * 100, 1) if v is not None else None
        furag = fila.get(COLUMNA_COMPONENTE.get(clave)) if fila else None
        dif = round(diag - furag, 1) if diag is not None and furag is not None else None
        texto, tipo = lectura(dif, umbral)
        tabla.append({'num': i, 'nombre': nombre, 'diagnostico': diag, 'furag': furag,
                      'diferencia': dif, 'lectura': texto, 'tipo': tipo})
    comparables = [t for t in tabla if t['tipo'] != 'na']
    resumen = {
        'comparables': len(comparables),
        'coherentes': sum(1 for t in comparables if t['tipo'] == 'ok'),
        'alto': sum(1 for t in comparables if t['tipo'] == 'alto'),
        'bajo': sum(1 for t in comparables if t['tipo'] == 'bajo'),
        'sin_dato': len(tabla) - len(comparables),
        'total': len(tabla),
    }
    return tabla, resumen


def texto_resumen(r):
    """«2 de 4 componentes comparables son coherentes. 1 da más alto…»."""
    if not r['comparables']:
        return 'Ningún componente tiene datos del diagnóstico y del FURAG para comparar.'
    partes = [f"{r['coherentes']} de {r['comparables']} componentes comparables "
              f"{'es coherente' if r['coherentes'] == 1 else 'son coherentes'}."]
    detalle = []
    if r['alto']:
        detalle.append(f"{r['alto']} da{'n' if r['alto'] > 1 else ''} más alto que el FURAG (revisar evidencias)")
    if r['bajo']:
        detalle.append(f"{r['bajo']} da{'n' if r['bajo'] > 1 else ''} más bajo (revisar respuestas)")
    if r['sin_dato']:
        detalle.append(f"{r['sin_dato']} no tiene{'n' if r['sin_dato'] > 1 else ''} dato para comparar")
    if detalle:
        texto = ', '.join(detalle[:-1]) + (' y ' if len(detalle) > 1 else '') + detalle[-1]
        partes.append(texto[0].upper() + texto[1:] + '.')
    return ' '.join(partes)

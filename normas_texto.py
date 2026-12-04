"""Texto de las normas por artículo, para el buscador del micrositio.

La administración carga el PDF (o un .txt) con el texto oficial de una norma; aquí se extrae el texto
y se divide en artículos («ARTÍCULO 2.8.2.5.8. Instrumentos archivísticos…», «Artículo 11.», «ART. 12o.»).
"""
import re
from io import BytesIO

# Encabezado de artículo al comienzo de una línea. El número puede llevar puntos (2.8.2.5.8), «°», «o» o «bis».
PATRON_ARTICULO = re.compile(
    r'(?m)^[ \t]*(?:ART[ÍI]CULO|Art[íi]culo|ART\.|Art\.)[ \t]+(\d+(?:\.\d+)*)[ \t]*(?:[°º]|o\b)?[ \t]*(bis\b|BIS\b)?[ \t]*[.\-–:]?[ \t]*')
# Líneas que son encabezados o pies de página del PDF y no hacen parte del texto.
RUIDO = [
    re.compile(r'^\s*(p[áa]g(ina)?\.?\s*)?\d+\s*(de\s*\d+)?\s*$', re.I),
    re.compile(r'^\s*https?://\S+\s*$', re.I),
    re.compile(r'(gestor\s*normativo|funcionpublica\.gov\.co|suin-juriscol|archivogeneral\.gov\.co)', re.I),
    re.compile(r'^\s*\d{1,2}/\d{1,2}/\d{2,4},?\s+\d{1,2}:\d{2}', re.I),   # fecha y hora de impresión del navegador
]
# Títulos de capítulo o sección que quedan entre un artículo y el siguiente.
ENCABEZADO_SECCION = re.compile(r'^\s*(LIBRO|PARTE|T[ÍI]TULO|CAP[ÍI]TULO|SECCI[ÓO]N|SUBSECCI[ÓO]N)\s+([IVXLC]+|\d+|[ÚU]NIC[OA])\b', re.I)
INICIO_LISTA = re.compile(r'^\s*([a-zA-Z]\)|\d{1,2}[.)]|[ivxIVX]{1,5}\)|[-•·]\s|PAR[ÁA]GRAFO|Par[áa]grafo)')


def extraer_texto(datos, nombre=''):
    """Texto plano del archivo: PDF con texto (no escaneado) o .txt en UTF-8 o Latin-1."""
    if nombre.lower().endswith('.txt') or not datos.startswith(b'%PDF'):
        for codificacion in ('utf-8-sig', 'cp1252', 'latin-1'):
            try:
                return datos.decode(codificacion)
            except UnicodeDecodeError:
                continue
        return datos.decode('utf-8', errors='ignore')
    from pypdf import PdfReader
    lector = PdfReader(BytesIO(datos))
    return '\n'.join((pagina.extract_text() or '') for pagina in lector.pages)


def _limpiar(texto):
    """Quita encabezados y pies de página y une las líneas cortadas por el PDF, conservando párrafos y literales."""
    lineas = [l.rstrip() for l in texto.replace('\r\n', '\n').replace('\r', '\n').split('\n')]
    lineas = [l for l in lineas if not any(r.search(l) for r in RUIDO)]
    # Títulos de capítulo («CAPÍTULO V») y su nombre en mayúsculas («INSTRUMENTOS ARCHIVÍSTICOS»).
    lineas = [l for l in lineas if not ENCABEZADO_SECCION.match(l)
              and not (l.strip() and l.strip() == l.strip().upper() and any(c.isalpha() for c in l)
                       and not l.strip().upper().startswith('PAR') and not l.strip().endswith(('.', ':', ';', ')'))
                       and len(l.strip()) < 120)]
    salida = []
    for linea in lineas:
        limpia = ' '.join(linea.split())
        if not limpia:
            if salida and salida[-1] != '':
                salida.append('')
            continue
        if salida and salida[-1] and not INICIO_LISTA.match(limpia) and not salida[-1].endswith((':', ';')) \
                and not (salida[-1].endswith('.') and limpia[:1].isupper() and len(salida[-1]) < 60):
            anterior = salida[-1]
            if anterior.endswith('-') and not anterior.endswith(' -'):
                salida[-1] = anterior[:-1] + limpia          # palabra cortada con guion al final de la línea
            else:
                salida[-1] = anterior + ' ' + limpia
        else:
            salida.append(limpia)
    return '\n'.join(salida).strip()


def _epigrafe(texto):
    """Título corto del artículo («Instrumentos archivísticos para la gestión documental») si lo tiene."""
    m = re.match(r'([A-ZÁÉÍÓÚÑ][^.\n]{2,140}?)\.\s+(?=\S)', texto)
    if m and not re.search(r'\b(será|serán|deberá|deberán|podrá|podrán|es|son|tiene|tendrá|se)\b', m.group(1)[:60]):
        return m.group(1).strip(), texto[m.end():].strip()
    return '', texto.strip()


def dividir_articulos(texto):
    """Lista de artículos [{numero, titulo, texto}] en el orden del documento. Si un número aparece varias
    veces (índices o referencias), se conserva el texto más completo."""
    marcas = list(PATRON_ARTICULO.finditer(texto))
    articulos, posicion = [], {}
    for i, m in enumerate(marcas):
        fin = marcas[i + 1].start() if i + 1 < len(marcas) else len(texto)
        cuerpo = _limpiar(texto[m.end():fin])
        if len(cuerpo) < 15:
            continue
        numero = m.group(1) + (' bis' if m.group(2) else '')
        titulo, cuerpo = _epigrafe(cuerpo)
        art = {'numero': numero, 'titulo': titulo, 'texto': cuerpo}
        if numero in posicion:
            previo = articulos[posicion[numero]]
            if len(cuerpo) > len(previo['texto']):
                articulos[posicion[numero]] = art
            continue
        posicion[numero] = len(articulos)
        articulos.append(art)
    return articulos


def numero_consultado(consulta):
    """Número de artículo pedido en la búsqueda: «artículo 2.8.2.5.8», «art. 11», «art 12 ley 594» o «2.8.2.5.8»."""
    m = re.search(r'\bart(?:[íi]culo|\.)?\s*(\d+(?:\.\d+)*)(\s*bis)?\b', consulta or '', re.I)
    if m:
        return m.group(1) + (' bis' if m.group(2) else '')
    m = re.search(r'(?<![\d.])(\d+(?:\.\d+){2,})(?![\d.])', consulta or '')
    return m.group(1) if m else None

"""Texto de las normas por artículo, para el buscador del micrositio.

El micrositio descarga por sí solo el texto oficial de cada norma desde su fuente (Repositorio Normativo
del Archivo General de la Nación, Gestor Normativo de Función Pública, SUIN-Juriscol o el normograma de la
entidad que la expidió), extrae el texto y lo divide en artículos («ARTÍCULO 2.8.2.5.8. Instrumentos
archivísticos…», «Artículo 11.», «ART. 12o.»). Si ninguna fuente responde, la administración puede cargar
el PDF o un .txt.
"""
import re
import unicodedata
import urllib.request
from html.parser import HTMLParser
from io import BytesIO

# Encabezado de artículo al comienzo de una línea. El número puede llevar puntos (2.8.2.5.8), «°», «o» o «bis».
PATRON_ARTICULO = re.compile(
    r'(?m)^[ \t]*[.·]?[ \t]*(?:ART[ÍI]CULO|Art[íi]culo|ART\.|Art\.)[ \t]*:?[ \t]*(\d+(?:\.\d+)*(?:[A-Z]\b)?)[ \t]*(?:[°º]|o\b)?[ \t]*(bis\b|BIS\b)?[ \t]*[.\-–:]?[ \t]*')
# Líneas que son encabezados o pies de página del PDF y no hacen parte del texto.
RUIDO = [
    re.compile(r'^\s*(p[áa]g(ina)?\.?\s*)?\d+\s*(de\s*\d+)?\s*$', re.I),
    re.compile(r'^\s*https?://\S+\s*$', re.I),
    re.compile(r'(gestor\s*normativo|funcionpublica\.gov\.co|suin-juriscol|archivogeneral\.gov\.co)', re.I),
    re.compile(r'^\s*\d{1,2}/\d{1,2}/\d{2,4},?\s+\d{1,2}:\d{2}', re.I),   # fecha y hora de impresión del navegador
    # PDF del Repositorio Normativo del AGN y del Gestor Normativo de Función Pública
    re.compile(r'Este PDF fue generado por el Repositorio Normativo', re.I),
    re.compile(r'^\s*General de la Naci[oó]n el \d{2}-\d{2}-\d{4}', re.I),
    re.compile(r'^\s*-*\s*(LEY|DECRETO|ACUERDO|RESOLUCI[ÓO]N|CIRCULAR)\b[^|\n]{0,60}\|\s*\d+\s*$', re.I),
    re.compile(r'^\s*(NOTAS DE VIGENCIA|Vigente|Ver en SUIN-JURISCOL|Ir al inicio|Inicio|Documento PDF Imprimir)\s*$', re.I),
    re.compile(r'EVA - Gestor Normativo|Departamento Administrativo de la Funci[oó]n P[uú]blica$', re.I),
    re.compile(r'^\s*--\s*$'),
    re.compile(r'^\s*Texto del Proyecto de Ley( Anterior)?\s*$', re.I),
    re.compile(r'^\s*\((Ver|V[ée]ase|Consultar)\b[^()]*(\([^()]*\)[^()]*)*\)\s*$', re.I),   # remisiones del editor: «(Ver Sentencia C-274 de 2013)»
]
# Fuentes oficiales del texto de cada norma, en el orden en que se intentan. La clave es el nombre de la norma
# tal como aparece en la página de Normatividad.
_FP = 'https://www.funcionpublica.gov.co/eva/gestornormativo/'
_AGN = 'https://normativa.archivogeneral.gov.co/'
_MT = 'https://normograma.mintic.gov.co/mintic/compilacion/docs/'
# Función Pública y SUIN-Juriscol no envían completa su cadena de certificados, por lo que la conexión segura
# falla desde un servidor; van de últimas, por si lo corrigen.
FUENTES_OFICIALES = {
    'Decreto 1080 de 2015': [
        ('Función Pública', _FP + 'norma.php?i=76833'),
        ('Archivo General de la Nación', _AGN + 'decreto-1080-de-2015/'),
        ('Archivo General de la Nación', _AGN + 'decreto-1080-de-2015/?pdf=33'),
        ('Función Pública', _FP + 'norma.php?i=76833'),
    ],
    'Ley 594 de 2000': [
        ('Archivo General de la Nación', _AGN + 'ley-594-de-2000/?pdf=41'),
        ('Ministerio TIC', 'https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_0594_2000.htm'),
        ('Función Pública', _FP + 'norma.php?i=4275'),
    ],
    'Acuerdo No. 001 de 2024': [
        ('Archivo General de la Nación', _AGN + 'wp-content/uploads/2024/04/2024-02_29_AcuerdoAGN-FIRMADO.pdf'),
    ],
    'Ley 1712 de 2014': [
        ('Archivo General de la Nación', _AGN + 'ley-1712-de-2014/'),
        ('Archivo General de la Nación', _AGN + 'ley-1712-de-2014/?pdf=418'),
        ('Función Pública', _FP + 'norma.php?i=56882'),
    ],
    'Resolución MinTIC 1519 de 2020': [
        ('Ministerio TIC', 'https://normograma.mintic.gov.co/mintic/compilacion/docs/resolucion_mintic_1519_2020.htm'),
    ],
    'Ley 1409 de 2010': [('Archivo General de la Nación', _AGN + 'ley-1409-de-2010/')],
    'Ley 527 de 1999': [('Archivo General de la Nación', _AGN + 'ley-527-de-1999/'), ('Ministerio TIC', _MT + 'ley_0527_1999.htm')],
    'Ley 1437 de 2011': [('Ministerio TIC', _MT + 'ley_1437_2011.htm'), ('Archivo General de la Nación', _AGN + 'ley-1437-de-2011/')],
    'Ley 1755 de 2015': [('Ministerio TIC', _MT + 'ley_1755_2015.htm')],
    'Ley 397 de 1997': [('Ministerio TIC', _MT + 'ley_0397_1997.htm'), ('Archivo General de la Nación', _AGN + 'ley-397-de-1997/')],
    'Ley 1185 de 2008': [('Ministerio TIC', _MT + 'ley_1185_2008.htm'), ('Archivo General de la Nación', _AGN + 'ley-1185-de-2008/')],
    'Constitución Política de Colombia': [('Ministerio TIC', _MT + 'constitucion_politica_1991.htm')],
    'Resolución 031 de 2017': [('Unidad para las Víctimas', 'https://www.unidadvictimas.gov.co/wp-content/uploads/Documentos/resoluciones/'
                                                            'RESOLUCI%c3%93N_31_2017.pdf')],
    'Ley 1448 de 2011': [('Ministerio TIC', _MT + 'ley_1448_2011.htm')],
    'Ley 80 de 1989': [('Ministerio TIC', _MT + 'ley_0080_1989.htm'), ('Archivo General de la Nación', _AGN + 'ley-80-de-1989/')],
    'Decreto 1081 de 2015': [('Ministerio TIC', _MT + 'decreto_1081_2015.htm')],
    'Decreto 1083 de 2015': [('Ministerio TIC', _MT + 'decreto_1083_2015.htm')],
    'Decreto 1074 de 2015': [('Ministerio TIC', _MT + 'decreto_1074_2015.htm')],
    'Decreto 1078 de 2015': [('Ministerio TIC', _MT + 'decreto_1078_2015.htm')],
    'Decreto 2106 de 2019': [('Ministerio TIC', _MT + 'decreto_2106_2019.htm'), ('Archivo General de la Nación', _AGN + 'decreto-2106-de-2019/')],
    'Circular Externa 007 de 2025 de Colombia Compra Eficiente': [('Ministerio TIC', _MT + 'circular_ancp_0007_2025.htm')],
    # Archivos de derechos humanos, memoria histórica y conflicto armado.
    'Ley 975 de 2005': [('Jurisdicción Especial para la Paz', 'https://jurinfo.jep.gov.co/Normograma/Compilacion/docs/ley_0975_2005.htm')],
    'Ley 1424 de 2010': [('Función Pública', _FP + 'norma.php?i=41055')],
    'Ley 1957 de 2019': [('Ministerio TIC', _MT + 'ley_1957_2019.htm')],
    'Ley 2421 de 2024': [('Función Pública', _FP + 'norma.php?i=250056')],
    'Decreto 1084 de 2015': [('Ministerio TIC', _MT + 'decreto_1084_2015.htm')],
    'Decreto 4803 de 2011': [('Función Pública', _FP + 'norma.php?i=45078')],
    'Ley 1581 de 2012': [
        ('Ministerio TIC', 'https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_1581_2012.htm'),
        ('Secretaría General del Senado', 'http://www.secretariasenado.gov.co/senado/basedoc/ley_1581_2012.html'),
        ('Función Pública', _FP + 'norma.php?i=49981'),
    ],
}
# Circulares del AGN (no tienen artículos: se guardan como un solo texto con su asunto).
for _nombre, _ruta in [('Circular 004 de 2003', 'circular-004-de-2003/'), ('Circular 012 de 2004', 'circular-012-de-2004-2/'),
                       ('Circular Externa 001 de 2006', 'circular-externa-001-de-2006/'), ('Circular Externa 003 de 2010', 'circular-externa-0003-de-2010/'),
                       ('Circular Externa 001 de 2013', 'circular-externa-001-de-2013/'), ('Circular Externa 001 de 2014', 'circular-externa-001-de-2014/'),
                       ('Circular Externa 002 de 2012', 'circular-externa-002-de-2012/'), ('Circular Externa 005 de 2012', 'circular-externa-005-de-2012/'),
                       ('Circular Externa 001 de 2015', 'circular-externa-001-de-2015/'), ('Circular Externa 003 de 2015', 'circular-externa-003-de-2015/'),
                       ('Circular Externa 001 de 2018', 'circular-externa-001/'), ('Circular Externa 001 de 2019', 'circular-externa-001-de-2019/'),
                       ('Circular Externa 001 de 2020', 'circular-externa-001-de-2020-1/'), ('Circular Externa 002 de 2020', 'circular-externa-002-de-2020-2/'),
                       ('Circular Externa 001 de 2021', 'circular-externa-001-de-2021-1/'),
                       ('Circular Externa 001 de 2017', 'circular-externa-001-de-2017/')]:
    FUENTES_OFICIALES[_nombre] = [('Archivo General de la Nación', _AGN + _ruta)]

# De los decretos únicos reglamentarios solo se toma la parte que tiene que ver con archivos y gestión de la información.
FILTROS = {
    # Con un conjunto se incluyen exactamente esos artículos; con una tupla, los que empiezan por esos prefijos.
    'Constitución Política de Colombia': frozenset({'8', '15', '20', '23', '70', '71', '72', '74', '209'}),
    'Decreto 1081 de 2015': ('2.1.1.',),
    'Decreto 1083 de 2015': ('2.2.22.',),
    'Decreto 1074 de 2015': ('2.2.2.25.', '2.2.2.26.'),
    'Decreto 1078 de 2015': ('2.2.9.', '2.2.17.'),
    'Decreto 1084 de 2015': ('2.2.7.6.',),
}
ALCANCES = {
    'Decreto 1084 de 2015': 'Se incluye el capítulo de medidas de satisfacción (artículos 2.2.7.6), con el Programa de Derechos '
                            'Humanos y Memoria Histórica, el registro especial de archivos y el protocolo de gestión documental.',
    'Constitución Política de Colombia': 'Se incluyen los artículos sobre el patrimonio cultural de la Nación (8, 70, 71 y 72), el acceso '
                                         'a la información y a los documentos públicos (15, 20, 23 y 74) y los principios de la función '
                                         'administrativa (209).',
    'Decreto 1081 de 2015': 'Se incluye el título que reglamenta la Ley 1712 de 2014: transparencia y acceso a la información pública (artículos 2.1.1).',
    'Decreto 1083 de 2015': 'Se incluye el título del Modelo Integrado de Planeación y Gestión, MIPG (artículos 2.2.22).',
    'Decreto 1074 de 2015': 'Se incluyen los capítulos que reglamentan la protección de datos personales (artículos 2.2.2.25 y 2.2.2.26).',
    'Decreto 1078 de 2015': 'Se incluyen los títulos de Gobierno Digital y de servicios ciudadanos digitales (artículos 2.2.9 y 2.2.17).',
}


# Leyes que modifican otras y transcriben los artículos modificados («… el cual quedará así: Artículo 145. …»): solo
# es artículo propio el que sigue la numeración de la ley (1, 2, 3…); los transcritos quedan dentro del artículo que
# los modifica, en lugar de abrir uno nuevo con el número de la otra ley.
NUMERACION_SECUENCIAL = {'Ley 2421 de 2024'}


def _solo_articulos_propios(texto):
    texto = texto.replace('\xa0', ' ').replace('\u202f', ' ')
    partes, desde, esperado = [], 0, 1
    for m in PATRON_ARTICULO.finditer(texto):
        if m.group(1) == str(esperado) and not m.group(2):
            esperado += 1
            continue
        partes.append(texto[desde:m.start()])
        partes.append('› ' + texto[m.start():m.end()].lstrip(' \t.·'))
        desde = m.end()
    partes.append(texto[desde:])
    return ''.join(partes)


def articulos_de(norma, texto):
    """Artículos de una norma a partir de su texto completo, con las reglas propias de cada una."""
    if es_documento_unico(norma):
        return documento_completo(texto)
    if norma in NUMERACION_SECUENCIAL:
        texto = _solo_articulos_propios(texto)
    return filtrar(norma, dividir_articulos(texto))


def filtrar(norma, articulos):
    prefijos = FILTROS.get(norma)
    if isinstance(prefijos, frozenset):
        return [a for a in articulos if a['numero'] in prefijos]
    return [a for a in articulos if a['numero'].startswith(prefijos)] if prefijos else articulos


def es_documento_unico(norma):
    return norma.lower().startswith('circular')


# Guías técnicas incluidas en el buscador, divididas por secciones en lugar de artículos (nombre corto para los resultados).
GUIAS = {
    'Guía para la creación y funcionamiento de las instancias articuladoras en el territorio': 'Guía de instancias articuladoras (AGN, 2024)',
}
# Documentos que estuvieron en el micrositio y se retiraron: se borran de la base de datos al arrancar.
RETIRADOS = ['Procedimiento para la declaratoria de Bienes de Interés Cultural de Carácter Documental Archivístico (BIC-CDA)']
# Cómo se presenta cada documento: «guía» o «procedimiento», con su año si lo tiene.
GUIAS_INFO = {
    'Guía para la creación y funcionamiento de las instancias articuladoras en el territorio':
        {'etiqueta': 'Guía técnica', 'de': 'de la guía publicada por el', 'anio': '2024'},
}


def info_guia(norma):
    return GUIAS_INFO.get(norma, {'etiqueta': 'Guía técnica', 'de': 'de la guía publicada por el', 'anio': ''})


def es_guia(norma):
    return norma in GUIAS or norma.lower().startswith('guía')


def documento_completo(texto):
    """Documento sin artículos (una circular): un solo bloque con el asunto como título, sin encabezado ni firmas."""
    texto = texto.replace('\xa0', ' ')
    m = re.search(r'(?im)^\s*ASUNTO\s*:?\s*(.+)$', texto)
    titulo = ' '.join(m.group(1).split()).rstrip('.') if m else ''
    cuerpo = texto[m.end():] if m else texto
    cuerpo = re.sub(r'(?im)^\s*(FECHA|DE|PARA)\s*:.*$', '', cuerpo)
    for patron in (PIE_PAGINA, re.compile(r'(?im)^\s*(Cordialmente|Atentamente|Cordial saludo,?\s*$|PUBL[ÍI]QUESE|COMUN[ÍI]QUESE)'),
                   re.compile(r'(?m)^\s*(Director|Directora|DIRECTOR|DIRECTORA)( General| GENERAL)?\s*$')):
        cierre = patron.search(cuerpo)
        if cierre:
            cuerpo = cuerpo[:cierre.start()]
    cuerpo = _limpiar(cuerpo)
    if titulo and titulo.isupper():
        titulo = titulo.capitalize()
    return [{'numero': 'texto', 'titulo': titulo[:200], 'texto': cuerpo}] if len(cuerpo) > 200 else []


# Repositorios oficiales para consultar las normas que no están en el micrositio.
REPOSITORIOS = [
    ('Repositorio Normativo del Archivo General de la Nación', 'https://normativa.archivogeneral.gov.co/'),
    ('Gestor Normativo de Función Pública', 'https://www.funcionpublica.gov.co/eva/gestornormativo/'),
    ('SUIN-Juriscol (Ministerio de Justicia)', 'https://www.suin-juriscol.gov.co/'),
]
# Nombres con que se conoce una norma.
ALIAS = {
    'ley general de archivos': 'Ley 594 de 2000',
    'ley de transparencia': 'Ley 1712 de 2014',
    'ley de proteccion de datos': 'Ley 1581 de 2012', 'habeas data': 'Ley 1581 de 2012',
    'decreto unico reglamentario del sector cultura': 'Decreto 1080 de 2015', 'dur cultura': 'Decreto 1080 de 2015',
    'acuerdo unico de la funcion archivistica': 'Acuerdo No. 001 de 2024',
    'protocolo de gestion documental de los archivos referidos': 'Resolución 031 de 2017',
    'ley de victimas': 'Ley 1448 de 2011',
    'ley de justicia y paz': 'Ley 975 de 2005',
    'estatutaria de la jep': 'Ley 1957 de 2019', 'estatutaria de la jurisdiccion especial para la paz': 'Ley 1957 de 2019',
    'decreto unico reglamentario del sector de inclusion social': 'Decreto 1084 de 2015', 'dur inclusion social': 'Decreto 1084 de 2015',
    'estructura del centro de memoria historica': 'Decreto 4803 de 2011',
    'registro especial de archivos de derechos humanos': 'Circular Externa 002 de 2020',
}

# Firmas y fórmulas de cierre que quedan pegadas al último artículo.
CIERRE = re.compile(r'PUBL[ÍI]QUESE[,]? (Y )?C[ÚU]MPLASE|COMUN[ÍI]QUESE[,]? (PUBL[ÍI]QUESE )?Y C[ÚU]MPLASE|Publ[íi]quese y c[úu]mplase|'
                    r'Comun[íi]quese,? publ[íi]quese y c[úu]mplase|El Presidente del honorable Senado|Dad[oa] en Bogot[áa]|'
                    r'(?m:^\s*(EL|LA) (SECRETARI[OA]|PRESIDENT[EA]) (GENERAL )?DE(L)? (LA )?(H\. |HONORABLE )?(SENADO|C[ÁA]MARA))')

# Pie de las páginas web de donde se toma el texto (contacto, accesibilidad, mapa del sitio).
PIE_PAGINA = re.compile(r'(?im)^\s*(Contacto|Tel[eé]fono conmutador|Horario de atenci[oó]n|Mapa del sitio|Modo oscuro|Centro de relevo|'
                        r'Pol[ií]tica de privacidad|Copyright|©|Volver arriba|Ocultar anotaciones|Ir al contenido|Compilaci[oó]n Jur[ií]dica)\b')

# Notas editoriales que algunas compilaciones ponen después del texto del artículo: se dejan por fuera.
NOTAS_EDITORIALES = re.compile(r'(?m)^\s*(Notas? de Vigencia|Resumen de Notas de Vigencia|Concordancias|Jurisprudencia( Vigencia| Concordante)?|'
                               r'Legislaci[oó]n Anterior|Notas del Editor|Doctrina Concordante)\s*:?\s*$', re.I)
def _sin_encabezados_finales(cuerpo):
    """El cuerpo sin los títulos de capítulo o sección (en mayúsculas) que quedaron al final."""
    lineas = [l for l in cuerpo.strip().split('\n')]
    while len(lineas) > 1 and (not lineas[-1].strip() or ENCABEZADO_SECCION.match(lineas[-1])
                               or (lineas[-1].strip() == lineas[-1].strip().upper() and len(lineas[-1].strip()) < 120)):
        lineas.pop()
    return '\n'.join(lineas).strip()


DEROGADO = re.compile(r'^[^<]{0,300}<\s*Art[íi]culo\s+(derogado|subrogado|INEXEQUIBLE|declarado INEXEQUIBLE)\b[^>]*>\s*$', re.I | re.S)
# Títulos de capítulo o sección que quedan entre un artículo y el siguiente.
ENCABEZADO_SECCION = re.compile(r'^\s*(LIBRO|PARTE|T[ÍI]TULO|CAP[ÍI]TULO|SECCI[ÓO]N|SUBSECCI[ÓO]N)\s+([IVXLC]+|\d+|[ÚU]NIC[OA])\b', re.I)
# Línea que empieza un término definido («Archivo total. Concepto que…»), típico de los artículos de definiciones.
TERMINO_DEFINIDO = re.compile(r'^[A-ZÁÉÍÓÚÑ][a-záéíóúñü]+(?: [a-záéíóúñüA-ZÁÉÍÓÚÑ]+){0,5}\.\s+[A-ZÁÉÍÓÚÑ]')
INICIO_LISTA = re.compile(r'^\s*([a-zA-Z]\)|\d{1,2}[.)]|[ivxIVX]{1,5}\)|[-•·]\s|PAR[ÁA]GRAFO|Par[áa]grafo)')


class _TextoHTML(HTMLParser):
    """Texto de una página HTML, con un salto de línea por párrafo, título, fila o elemento de lista."""
    BLOQUES = {'p', 'div', 'br', 'li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'tr', 'table', 'section', 'article', 'blockquote'}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.partes, self.omitir = [], 0

    def handle_starttag(self, tag, attrs):
        if tag in ('script', 'style', 'noscript', 'head'):
            self.omitir += 1
        elif tag in self.BLOQUES:
            self.partes.append('\n')

    def handle_endtag(self, tag):
        if tag in ('script', 'style', 'noscript', 'head'):
            self.omitir = max(self.omitir - 1, 0)
        elif tag in self.BLOQUES:
            self.partes.append('\n')

    def handle_data(self, data):
        if not self.omitir:
            self.partes.append(data.replace('\n', ' '))


# Recuadros de las compilaciones de Avance Jurídico (normogramas del MinTIC, la JEP y otros): notas de vigencia,
# jurisprudencia, concordancias, notas del editor y legislación anterior. No son texto vigente de la norma; si se
# dejan, el texto anterior de un numeral modificado queda dentro del artículo como si siguiera vigente.
_RECUADROS = re.compile(r'<(div|a|span|p)\b[^>]*class=["\']?caja_vja_encabezado["\']?[^>]*>.*?</\1>|'
                        r'<table[^>]*class=["\']?caja_vja[\w-]*["\']?[^>]*>.*?</table>', re.S | re.I)


def texto_de_html(html):
    html = _RECUADROS.sub('\n', html)
    lector = _TextoHTML()
    lector.feed(html)
    return ''.join(lector.partes)


def descargar(url, limite=25 * 1024 * 1024, tiempo=45):
    """Descarga el texto oficial de una norma (PDF o página HTML) desde su fuente."""
    pedido = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (compatible; MicrositioCDA-Medellin/1.0)',
                                                  'Accept': 'application/pdf,text/html;q=0.9,*/*;q=0.5'})
    with urllib.request.urlopen(pedido, timeout=tiempo) as r:
        datos = r.read(limite + 1)
    if len(datos) > limite:
        raise ValueError('El archivo de la fuente supera el tamaño permitido.')
    return datos


def extraer_texto(datos, nombre=''):
    """Texto plano del archivo: PDF con texto (no escaneado), página HTML o .txt en UTF-8 o Latin-1."""
    cabeza = datos[:2000].lower()
    if not datos.startswith(b'%PDF') and (b'<html' in cabeza or b'<!doctype html' in cabeza or nombre.lower().endswith(('.htm', '.html'))):
        # Primero UTF-8 estricto: hay páginas que declaran ISO-8859-1 pero vienen en UTF-8.
        m = re.search(rb'charset=["\']?([\w-]+)', cabeza)
        html = None
        for codificacion in ('utf-8', m.group(1).decode() if m else None, 'cp1252', 'latin-1'):
            if not codificacion:
                continue
            try:
                html = datos.decode(codificacion)
                break
            except (LookupError, UnicodeDecodeError):
                continue
        return texto_de_html(html)
    if nombre.lower().endswith('.txt') or not datos.startswith(b'%PDF'):
        for codificacion in ('utf-8-sig', 'cp1252', 'latin-1'):
            try:
                return datos.decode(codificacion)
            except UnicodeDecodeError:
                continue
        return datos.decode('utf-8', errors='ignore')
    from pypdf import PdfReader
    lector = PdfReader(BytesIO(datos))
    paginas = [(pagina.extract_text() or '') for pagina in lector.pages]
    # Membrete y pie de página: líneas que se repiten en la mitad o más de las páginas.
    if len(paginas) >= 3:
        from collections import Counter
        veces = Counter(l for p in paginas for l in {x.strip() for x in p.split('\n') if x.strip()})
        repetidas = {l for l, n in veces.items() if n >= max(3, len(paginas) // 2) and not PATRON_ARTICULO.match(l)}
        paginas = ['\n'.join(x for x in p.split('\n') if x.strip() not in repetidas) for p in paginas]
    return '\n'.join(paginas)


def _limpiar(texto):
    """Quita encabezados y pies de página y une las líneas cortadas por el PDF, conservando párrafos y literales."""
    texto = unicodedata.normalize('NFKC', texto)          # ligaduras de los PDF: «ﬁ» → «fi», «ﬂ» → «fl»
    texto = re.sub(r'<[^<>\n]{3,400}>\s*', '', texto)       # notas del compilador: «<Ver en Jurisprudencia…>»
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
                and not (salida[-1].endswith('.') and limpia[:1].isupper() and (len(salida[-1]) < 60 or TERMINO_DEFINIDO.match(limpia))):
            anterior = salida[-1]
            if anterior.endswith('-') and not anterior.endswith(' -'):
                salida[-1] = anterior[:-1] + limpia          # palabra cortada con guion al final de la línea
            else:
                salida[-1] = anterior + ' ' + limpia
        else:
            salida.append(limpia)
    return '\n'.join(l for l in salida if l).strip()     # un párrafo por línea


def _epigrafe(texto):
    """Título corto del artículo («Instrumentos archivísticos para la gestión documental») si lo tiene."""
    m = re.match(r'([A-ZÁÉÍÓÚÑ][^.\n]{2,140}?)\.\s+(?=\S)', texto)
    if m and not re.search(r'\b(será|serán|deberá|deberán|podrá|podrán|es|son|tiene|tendrá|se)\b', m.group(1)[:60]):
        titulo = m.group(1).strip()
        if titulo.isupper():                     # «ÁMBITO DE APLICACIÓN» → «Ámbito de aplicación»
            titulo = titulo.capitalize()
        return titulo, texto[m.end():].strip()
    return '', texto.strip()


def dividir_articulos(texto):
    """Lista de artículos [{numero, titulo, texto}] en el orden del documento. Si un número aparece varias
    veces, se conserva la primera aparición con texto completo: las siguientes suelen ser el texto anterior
    de un artículo modificado; si la primera es solo una entrada de índice, se reemplaza."""
    texto = texto.replace('\xa0', ' ').replace('\u202f', ' ')     # espacios duros de las páginas web
    # Líneas que se repiten muchas veces (membretes y pies de página que quedaron en el texto).
    from collections import Counter
    veces = Counter(l.strip() for l in texto.split('\n') if len(l.strip()) >= 8)
    repetidas = {l for l, n in veces.items() if n >= 12 and not PATRON_ARTICULO.match(l)}
    if repetidas:
        texto = '\n'.join(l for l in texto.split('\n') if l.strip() not in repetidas)
    marcas = list(PATRON_ARTICULO.finditer(texto))
    articulos, posicion = [], {}
    for i, m in enumerate(marcas):
        fin = marcas[i + 1].start() if i + 1 < len(marcas) else len(texto)
        cuerpo = texto[m.end():fin]
        pie = PIE_PAGINA.search(cuerpo)
        if pie:
            cuerpo = cuerpo[:pie.start()]
        nota = NOTAS_EDITORIALES.search(cuerpo)
        if nota:
            cuerpo = cuerpo[:nota.start()]
        # Artículo derogado o declarado inexequible: en las compilaciones solo queda su título con la anotación
        # («COMISIÓN NACIONAL… <Artículo derogado por el artículo 208 de la Ley 1448 de 2011>»). No se muestra.
        if DEROGADO.match(_sin_encabezados_finales(cuerpo)):
            continue
        cierre = CIERRE.search(cuerpo)
        if cierre:                    # firmas: la norma terminó; lo que sigue son notas, sentencias o anexos
            cuerpo = cuerpo[:cierre.start()]
            ultimo = True
        else:
            ultimo = False
        cuerpo = _limpiar(cuerpo)
        # Título de la sección siguiente que quedó al final («Planeación de la función archivística»).
        lineas = cuerpo.split('\n')
        while len(lineas) > 1 and len(lineas[-1]) < 120 and (not lineas[-1].rstrip().endswith(('.', ';', ':', ')', '”', '"'))
                                                         or (lineas[-1] == lineas[-1].upper() and len(lineas[-1]) < 120
                                                             and sum(c.isalpha() for c in lineas[-1]) > 6)) \
                and not INICIO_LISTA.match(lineas[-1]):
            lineas.pop()
        cuerpo = '\n'.join(lineas)
        if len(cuerpo) < 15:
            if ultimo:
                break
            continue
        numero = m.group(1) + (' bis' if m.group(2) else '')
        # Errata de la fuente: un número repetido que encaja como el siguiente («Artículo 5» después del 14 es el 15).
        if numero in posicion and numero.isdigit() and articulos and articulos[-1]['numero'].isdigit():
            siguiente = str(int(articulos[-1]['numero']) + 1)
            despues = marcas[i + 1].group(1) if i + 1 < len(marcas) else ''
            if siguiente not in posicion and siguiente.endswith(numero) and despues == str(int(siguiente) + 1):
                numero = siguiente
        titulo, cuerpo = _epigrafe(cuerpo)
        art = {'numero': numero, 'titulo': titulo, 'texto': cuerpo}
        if numero in posicion:
            previo = articulos[posicion[numero]]
            if len(previo['texto']) < 80 and len(cuerpo) > len(previo['texto']):
                articulos[posicion[numero]] = art
            if ultimo:
                break
            continue
        posicion[numero] = len(articulos)
        articulos.append(art)
        if ultimo:
            break
    # Si casi todos los artículos tienen número simple (1, 2, 3…), los numerados con puntos son citas de otra
    # norma o numerales de un anexo, no artículos propios.
    simples = sum(1 for a in articulos if '.' not in a['numero'])
    if articulos and simples >= 0.6 * len(articulos):
        articulos = [a for a in articulos if '.' not in a['numero']]
    elif articulos and simples <= 0.02 * len(articulos):
        articulos = [a for a in articulos if '.' in a['numero']]      # erratas como «ARTÍCULO 2 7 .1.1.» en un decreto único
    return articulos


def numero_consultado(consulta):
    """Número de artículo pedido en la búsqueda: «artículo 2.8.2.5.8», «art. 11», «art 12 ley 594» o «2.8.2.5.8»."""
    m = re.search(r'\bart(?:[íi]culo|\.)?\s*(\d+(?:\.\d+)*(?:[A-NP-Za-np-z](?![A-Za-zÁÉÍÓÚáéíóúñ]))?)(\s*bis)?\b', consulta or '', re.I)
    if m:
        return m.group(1).upper() + (' bis' if m.group(2) else '')
    m = re.search(r'(?<![\d.])(\d+(?:\.\d+){2,})(?![\d.])', consulta or '')
    return m.group(1) if m else None


def texto_desde_fuentes(fuentes, descargar_url=None, norma=''):
    """Descarga el texto de la primera fuente que responda con artículos. Devuelve (artículos, nombre de la
    fuente, dirección) y la lista de fallas de las fuentes anteriores."""
    descargar_url = descargar_url or descargar
    fallas = []
    for nombre, url in fuentes:
        try:
            datos = descargar_url(url)
            texto = extraer_texto(datos, url.split('?')[0])
            articulos = articulos_de(norma, texto)
        except Exception as e:
            fallas.append(f'{nombre}: {type(e).__name__} {str(e)[:80]}'.strip())
            continue
        if len(articulos) >= (1 if es_documento_unico(norma) else 3):
            return (articulos, nombre, url), fallas
        fallas.append(f'{nombre}: no se encontraron artículos en el documento')
    return None, fallas


def _plano(texto):
    texto = unicodedata.normalize('NFKD', (texto or '').lower())
    return ''.join(c for c in texto if not unicodedata.combining(c))


_TIPOS = r'(ley|decreto|acuerdo|resolucion|circular|directiva|ordenanza)'
PATRON_NORMA = re.compile(
    _TIPOS + r'\b(?:\s+(?:distrital|nacional|municipal|externa|interna|conjunta|mintic|agn|no\.?|n\.?\s*[o°º]\.?|numero|nro\.?))*\s*'
    r'(\d{1,5})(?:\s*(?:de|del|/|-)\s*(?:\d{1,2}\s+de\s+[a-z]+\s+de\s+)?((?:19|20)\d{2}))?\b')


def norma_consultada(consulta):
    """Norma que nombra la búsqueda: «ley 594», «Decreto 1080 de 2015», «acuerdo No. 001 de 2024»,
    «ley general de archivos». Devuelve {'tipo', 'numero', 'anio'} o None."""
    plano = _plano(consulta)
    # «artículo 74 de la Constitución», «Constitución Política»; no «constitución del bien» (criterio de valoración).
    m = re.search(r'\bconstitucion(?:\s+(?:politica(?:\s+de\s+colombia)?|nacional|de\s+1991))?\b(?!\s+del?\b)', plano)
    if m:
        return dict(datos_norma('Constitución Política de Colombia'), resto=plano[:m.start()] + ' ' + plano[m.end():])
    for alias, norma in ALIAS.items():
        if alias in plano:
            return dict(datos_norma(norma), resto=plano.replace(alias, ' '))
    m = PATRON_NORMA.search(plano)
    if not m:
        return None
    return {'tipo': m.group(1), 'numero': str(int(m.group(2))), 'anio': m.group(3), 'escrito': m.group(2),
            'resto': plano[:m.start()] + ' ' + plano[m.end():]}     # lo que se busca dentro de la norma


def datos_norma(titulo):
    if _plano(titulo).startswith('constitucion'):
        return {'tipo': 'constitucion', 'numero': '1991', 'anio': None}
    m = PATRON_NORMA.search(_plano(titulo))
    return {'tipo': m.group(1), 'numero': str(int(m.group(2))), 'anio': m.group(3)} if m else None


def coincide_norma(titulo, ref):
    """¿El nombre de la norma corresponde a la norma consultada? El año solo se compara si se escribió."""
    if not ref:
        return False
    propia = datos_norma(titulo)
    return bool(propia and propia['tipo'] == ref['tipo'] and propia['numero'] == ref['numero']
                and (not ref['anio'] or propia['anio'] == ref['anio']))


def nombre_norma(ref):
    if ref['tipo'] == 'constitucion':
        return 'Constitución Política de Colombia'
    nombres = {'ley': 'Ley', 'decreto': 'Decreto', 'acuerdo': 'Acuerdo', 'resolucion': 'Resolución', 'circular': 'Circular',
               'directiva': 'Directiva', 'ordenanza': 'Ordenanza'}
    return f"{nombres[ref['tipo']]} {ref.get('escrito') or ref['numero']}" + (f" de {ref['anio']}" if ref['anio'] else '')


def compilado_en(texto, ref, numero):
    """¿El artículo cita como origen el «artículo N» (o, sin número, cualquier artículo) de la norma consultada?
    Los decretos únicos reglamentarios terminan cada artículo con su origen: «(Decreto 2609 de 2012, artículo 8)»."""
    if not ref:
        return False
    tipo = {'resolucion': 'resoluci[oó]n'}.get(ref['tipo'], ref['tipo'])
    anio = ref['anio'] or r'\d{4}'
    patron = (rf'\(\s*{tipo}\s+(?:n[uú]mero\s+|No\.?\s*)?0*{ref["numero"]}\s+de\s+{anio}\s*,?\s*'
              rf'(?:art[íi]culos?|art\.)\s+' + (rf'(?:[\d°º,\s]*\by\s+)?{re.escape(numero)}(?:[°º]|o\b)?(?![\d.])' if numero else r'\d'))
    return re.search(patron, texto or '', re.I) is not None


def menciona_norma(texto, ref):
    """¿El texto cita la norma consultada («Ley 594 de 2000», «Ley 594», «Decreto número 1080 de 2015»)?"""
    if not ref:
        return False
    tipo = {'resolucion': 'resoluci[oó]n'}.get(ref['tipo'], ref['tipo'])
    anio = rf'\s+de\s+{ref["anio"]}' if ref['anio'] else ''
    return re.search(rf'\b{tipo}\s+(?:n[uú]mero\s+|No\.?\s*)?0*{ref["numero"]}\b{anio}', texto or '', re.I) is not None


# Acuerdos del AGN derogados por el artículo 10.1 del Acuerdo 001 de 2024 (Acuerdo Único de la Función Archivística).
DEROGADOS_ACUERDO_001_2024 = [
    ('007', '1994'), ('011', '1996'), ('047', '2000'), ('049', '2000'), ('056', '2000'), ('060', '2001'), ('038', '2002'),
    ('042', '2002'), ('002', '2004'), ('027', '2006'), ('006', '2011'), ('007', '2012'), ('005', '2013'), ('002', '2014'),
    ('006', '2014'), ('007', '2014'), ('008', '2014'), ('003', '2015'), ('004', '2015'), ('006', '2015'), ('003', '2018'),
    ('005', '2018'), ('008', '2018'), ('009', '2018'), ('010', '2018'), ('001', '2019'), ('002', '2019'), ('004', '2019'),
    ('006', '2019'), ('001', '2020'), ('002', '2021'),
]


# Acuerdos del AGN que dejaron de regir antes del Acuerdo 001 de 2024.
SUSTITUIDOS = {
    ('003', '2017'): 'fue sustituido por el Acuerdo 006 de 2019, que a su vez fue derogado por el artículo 10.1 del Acuerdo 001 de 2024',
}
# Normas modificatorias cuyo texto ya está incorporado en la norma que modificaron.
INCORPORADAS = {
    ('decreto', '2358', '2019'): ('Decreto 1080 de 2015', 'modificó y adicionó el Decreto 1080 de 2015 en lo relacionado con el patrimonio '
                                  'cultural material e inmaterial (Parte IV: bienes de interés cultural, declaratorias y PEMP)'),
    ('ley', '2080', '2021'): ('Ley 1437 de 2011', 'reformó el Código de Procedimiento Administrativo y de lo Contencioso Administrativo (Ley 1437 de 2011)'),
}


def acuerdos_derogados(ref):
    """Avisos para acuerdos del AGN que ya no rigen y que corresponden a la consulta («Acuerdo 004 de 2019», «acuerdo 42»):
    una frase por acuerdo, lista para mostrar."""
    if not ref or ref['tipo'] != 'acuerdo':
        return []
    coincide = lambda n, a: int(n) == int(ref['numero']) and (not ref['anio'] or ref['anio'] == a)
    avisos = [f'El Acuerdo {n} de {a} del Archivo General de la Nación {frase}.' for (n, a), frase in SUSTITUIDOS.items() if coincide(n, a)]
    derogados = [f'{n} de {a}' for n, a in DEROGADOS_ACUERDO_001_2024 if coincide(n, a)]
    if len(derogados) == 1:
        avisos.append(f'El Acuerdo {derogados[0]} del Archivo General de la Nación fue derogado por el artículo 10.1 del Acuerdo 001 de 2024, '
                      'el Acuerdo Único de la Función Archivística, que regula hoy esos temas.')
    elif derogados:
        avisos.append(f"Los Acuerdos {', '.join(derogados[:-1])} y {derogados[-1]} del Archivo General de la Nación fueron derogados por el "
                      'artículo 10.1 del Acuerdo 001 de 2024, el Acuerdo Único de la Función Archivística, que regula hoy esos temas.')
    return avisos


def norma_incorporada(ref):
    """(norma que la recoge, aviso) si la consulta nombra una norma modificatoria ya incorporada en otra."""
    if not ref:
        return None
    for (tipo, numero, anio), (destino, frase) in INCORPORADAS.items():
        if ref['tipo'] == tipo and ref['numero'] == numero and (not ref['anio'] or ref['anio'] == anio):
            nombre = nombre_norma({'tipo': tipo, 'numero': numero, 'anio': anio})
            return destino, f'{"El" if tipo in ("decreto", "acuerdo") else "La"} {nombre} {frase}. Su texto ya está incorporado en {"el" if destino.startswith("Decreto") else "la"} {destino}, que puede consultar aquí artículo por artículo.'
    return None

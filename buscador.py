"""Buscador del micrositio.

Indexa por secciones el contenido principal de las páginas públicas (lo que está dentro de <main>,
sin menú ni pie) y busca sin distinguir mayúsculas ni tildes. Los resultados llevan un fragmento con
las palabras buscadas resaltadas.
"""
import re
import unicodedata
from html.parser import HTMLParser

from markupsafe import Markup, escape

# Palabras que por sí solas no identifican lo buscado: en una coincidencia parcial no bastan.
GENERICOS = {'articulo', 'articulos', 'art', 'decreto', 'decretos', 'ley', 'leyes', 'acuerdo', 'acuerdos', 'resolucion',
             'resoluciones', 'numero', 'norma', 'normas', 'paragrafo', 'literal', 'numeral', 'inciso'}
PALABRAS_VACIAS = {'a', 'al', 'con', 'de', 'del', 'el', 'en', 'es', 'la', 'las', 'lo', 'los', 'o', 'para', 'por', 'que',
                   'se', 'su', 'sus', 'un', 'una', 'y'}


def normalizar(texto):
    """Minúsculas y sin tildes (la ñ queda como n), conservando la longitud del texto."""
    texto = unicodedata.normalize('NFD', texto or '')
    return ''.join(c for c in texto if unicodedata.category(c) != 'Mn').lower()


SUFIJOS = ('aciones', 'iciones', 'ciones', 'acion', 'icion', 'cion', 'adas', 'ados', 'idas', 'idos', 'ada', 'ado', 'ida',
           'ido', 'ar', 'er', 'ir', 'es', 's')


def raiz(termino):
    """Raíz sencilla para encontrar plurales y familias de palabras (convalidar, convalidadas, convalidación)."""
    if termino.isdigit() or len(termino) < 5:
        return termino
    for sufijo in SUFIJOS:
        if termino.endswith(sufijo) and len(termino) - len(sufijo) >= 4:
            return termino[:-len(sufijo)]
    return termino


def terminos_de(consulta):
    palabras = re.findall(r'[\wáéíóúüñÁÉÍÓÚÜÑ.-]+', consulta or '')
    terminos = [normalizar(p).strip('.-') for p in palabras]
    terminos = [t for t in terminos if t and (len(t) > 1 or t.isdigit())]
    utiles = [t for t in terminos if t not in PALABRAS_VACIAS]
    return utiles or terminos


class _Secciones(HTMLParser):
    """Divide el <main> de una página en secciones, una por cada título (h1 a h3). Omite formularios,
    scripts y elementos ocultos (cuenta solo las etiquetas del mismo nombre para saber dónde terminan)."""
    OMITIR = {'script', 'style', 'noscript', 'form', 'svg', 'button', 'select', 'template', 'textarea'}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.en_main = 0
        self.omitir_tag, self.omitir_n = None, 0
        self.en_titulo = None
        self.ultimo_id = ''
        self.secciones = [{'titulo': '', 'ancla': '', 'texto': []}]

    def handle_starttag(self, tag, attrs):
        if self.omitir_tag:
            if tag == self.omitir_tag:
                self.omitir_n += 1
            return
        attrs = dict(attrs)
        if tag == 'main':
            self.en_main += 1
            return
        if not self.en_main:
            return
        if tag in self.OMITIR or 'hidden' in attrs or 'visually-hidden' in (attrs.get('class') or '').split():
            self.omitir_tag, self.omitir_n = tag, 1
            return
        if attrs.get('id'):
            self.ultimo_id = attrs['id']
        if tag in ('h1', 'h2', 'h3'):
            self.en_titulo = tag
            self.secciones.append({'titulo': '', 'ancla': attrs.get('id') or self.ultimo_id, 'texto': []})

    def handle_startendtag(self, tag, attrs):
        if not self.omitir_tag and self.en_main and dict(attrs).get('id'):
            self.ultimo_id = dict(attrs)['id']

    def handle_endtag(self, tag):
        if self.omitir_tag:
            if tag == self.omitir_tag:
                self.omitir_n -= 1
                if not self.omitir_n:
                    self.omitir_tag = None
            return
        if tag == 'main':
            self.en_main = max(self.en_main - 1, 0)
        elif tag == self.en_titulo:
            self.en_titulo = None

    def handle_data(self, data):
        if not self.en_main or self.omitir_tag:
            return
        texto = ' '.join(data.split())
        if not texto:
            return
        seccion = self.secciones[-1]
        if self.en_titulo:
            seccion['titulo'] = (seccion['titulo'] + ' ' + texto).strip()
        else:
            seccion['texto'].append(texto)


def secciones_de_pagina(html, pagina, url):
    """Documentos buscables de una página: uno por sección con título y texto."""
    lector = _Secciones()
    lector.feed(html or '')
    documentos = []
    for s in lector.secciones:
        texto = re.sub(r'\s+([.,;:)])', r'\1', ' '.join(s['texto'])).strip()
        if not (s['titulo'] or texto):
            continue
        documentos.append({'tipo': 'pagina', 'pagina': pagina, 'titulo': s['titulo'] or pagina,
                           'url': url + (f"#{s['ancla']}" if s['ancla'] else ''), 'texto': texto})
    return documentos


def coincidencias(documento, terminos, todos=True):
    """Puntaje del documento. Con todos=True vale 0 si falta alguno de los términos.
    El título pesa más que el texto y la palabra completa más que su raíz."""
    # Texto normalizado guardado en el documento: los índices en memoria lo calculan una sola vez.
    if '_nt' not in documento:
        documento['_nt'] = normalizar(documento.get('titulo', '') + ' ' + documento.get('pagina', ''))
        documento['_nx'] = normalizar(documento.get('texto', '') + ' ' + documento.get('extra', ''))
    titulo, texto = documento['_nt'], documento['_nx']
    puntos, especificos = 0, 0
    for t in terminos:
        r = raiz(t)
        en_titulo, en_texto = titulo.count(r), texto.count(r)
        if not (en_titulo or en_texto):
            if todos:
                return 0
            continue
        especificos += t not in GENERICOS
        puntos += 6 * min(en_titulo, 3) + min(en_texto, 10) + (3 if t in titulo or t in texto else 0)
    if not todos and not especificos:
        return 0
    frase = ' '.join(terminos)
    if len(terminos) > 1 and (frase in titulo or frase in texto):
        puntos += 8
    return puntos


def fragmento(texto, terminos, largo=230):
    """Pedazo del texto alrededor de la primera coincidencia, con los términos resaltados (<mark>)."""
    texto = unicodedata.normalize('NFC', texto or '')
    plano = normalizar(texto)
    if len(plano) != len(texto):      # caracteres raros que cambian de largo: se resalta sin quitar tildes
        plano = texto.lower() if len(texto.lower()) == len(texto) else texto
    posiciones = [plano.find(raiz(t)) for t in terminos if plano.find(raiz(t)) >= 0]
    inicio = max(min(posiciones) - 70, 0) if posiciones else 0
    if inicio:
        espacio = texto.find(' ', inicio)
        inicio = espacio + 1 if 0 <= espacio < inicio + 20 else inicio
    fin = min(inicio + largo, len(texto))
    if fin < len(texto):
        espacio = texto.rfind(' ', inicio, fin)
        fin = espacio if espacio > inicio + largo // 2 else fin
    trozo, trozo_plano = texto[inicio:fin], plano[inicio:fin]
    marcas = []
    for t in sorted({raiz(t) for t in terminos}, key=len, reverse=True):
        desde = 0
        while True:
            i = trozo_plano.find(t, desde)
            if i < 0:
                break
            j = i + len(t)
            while j < len(trozo_plano) and trozo_plano[j].isalnum():   # resalta la palabra completa
                j += 1
            if not any(a < j and i < b for a, b in marcas):
                marcas.append((i, j))
            desde = j
    partes, actual = [], 0
    for a, b in sorted(marcas):
        partes.append(escape(trozo[actual:a]))
        partes.append(Markup('<mark>') + escape(trozo[a:b]) + Markup('</mark>'))
        actual = b
    partes.append(escape(trozo[actual:]))
    return Markup(('… ' if inicio else '')) + Markup('').join(partes) + Markup(' …' if fin < len(texto) else '')


def buscar(documentos, consulta, limite=80):
    """Devuelve (resultados, términos, parcial). Si ningún documento tiene todas las palabras,
    muestra los que tienen alguna (parcial=True)."""
    terminos = terminos_de(consulta)
    if not terminos:
        return [], terminos, False
    for todos in ((True, False) if len(terminos) > 1 else (True,)):
        resultados, vistos = [], set()
        for d in documentos:
            puntos = coincidencias(d, terminos, todos)
            if puntos and d['tipo'] == 'pagina':
                puntos = int(puntos * 1.6) + 4      # las páginas del micrositio explican el tema: van antes que los artículos sueltos
            if puntos and (d['url'], d['titulo']) not in vistos:
                vistos.add((d['url'], d['titulo']))
                r = dict(d)
                r['puntos'] = puntos
                resultados.append(r)
        if resultados:
            resultados.sort(key=lambda r: (-r['puntos'], r.get('orden', 9), r['titulo']))
            resultados = resultados[:limite]
            for r in resultados:      # el fragmento resaltado solo para los que se muestran
                r['fragmento'] = fragmento(r.get('texto') or r.get('extra') or '', terminos)
            return resultados, terminos, not todos
    return [], terminos, False

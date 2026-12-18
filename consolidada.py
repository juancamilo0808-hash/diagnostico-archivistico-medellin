"""Matriz consolidada del Diagnóstico Territorial Archivístico.

Base con todas las respuestas de todos los diagnósticos (incluidos los anteriores de cada entidad),
con el mismo estilo de la matriz de priorización: una fila por diagnóstico organizada por bloques
(registro, caracterización, resultados y las preguntas de cada componente con su información
complementaria y su evidencia), más un diccionario que explica cada columna.
"""
from datetime import datetime
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

import cuestionario as cq
from priorizacion import (ALTO, ALTO_TXT, AZUL, AZUL_MEDIO, BAJO, BAJO_TXT, CAJA, DORADO, EVID, EVOL, FONDO, GESTION, GRIS,
                          GRIS_NA, MEDIO, MEDIO_TXT, _bandas, _celdas, _encabezado, _f, _formato, _reglas_nivel,
                          _reglas_porcentaje, _relleno, _seguro, _titulo, poner_logo)

COLOR_COMPONENTE = [AZUL, AZUL_MEDIO, EVOL, EVID, GESTION]
CARACTERIZACION = '56687A'
SUBENCABEZADO = 'E3EAF2'   # encabezado de la información complementaria de cada pregunta
FILA_DATOS = 9
ALTO_FILA = 30             # dos líneas visibles; el texto completo se ve al seleccionar la celda

_DIRECTORIO = ('Directorio', [('correcciones_directorio', 'Datos corregidos frente al directorio', 30),
                              ('nombre_reportado', 'Nombre que reporta la entidad', 30), ('nit_reportado', 'NIT que reporta la entidad', 16)])
_REPRESENTANTE = [('rep_nombre', 'Nombre', 26), ('rep_cargo', 'Cargo', 22), ('rep_correo', 'Correo', 28), ('rep_telefono', 'Teléfono', 16)]
_RESPONSABLE = [('responsable_nombre', 'Nombre', 26), ('responsable_cargo', 'Cargo', 22), ('responsable_dependencia', 'Dependencia', 22),
                ('responsable_correo', 'Correo', 28), ('telefono_responsable', 'Teléfono', 16)]
_FECHAS = [('fecha_inicial', 'Fecha inicial', 12), ('fecha_final', 'Fecha final', 12), ('fechas_desconocidas', 'Fecha desconocida', 11),
           ('fechas_observaciones', 'Observaciones', 28)]

# Caracterización del cuestionario vigente (C1 a C10).
GRUPOS_CARACTERIZACION = [
    ('C1 a C7. Datos de la entidad', [('naturaleza', 'C1. Naturaleza jurídica', 18), ('codigo_sigep', 'C2. Código SIGEP', 14),
                                      ('sector', 'C3. Sector', 26), ('sector_otro', 'C3. Otro sector', 18),
                                      ('nivel_vinculacion', 'C4. Nivel de vinculación', 24), ('direccion_entidad', 'C5. Dirección', 28),
                                      ('telefono_entidad', 'C6. Teléfono institucional', 16), ('sitio_web', 'C7. Sitio web', 26)]),
    ('C8. Representante legal', _REPRESENTANTE),
    ('C9. Responsable de gestión documental y archivos', _RESPONSABLE),
    ('C10. Fechas extremas de la documentación', _FECHAS),
    _DIRECTORIO,
]
# Caracterización del formulario de 72 preguntas (C1 a C9).
GRUPOS_CARACTERIZACION_72 = [
    ('C1 a C6. Datos de la entidad', [('naturaleza', 'C1. Naturaleza jurídica', 18), ('codigo_sigep', 'C2. Código SIGEP', 14),
                                      ('sector', 'C3. Sector', 26),
                                      ('sector_otro', 'C3. Otro sector', 18), ('direccion_entidad', 'C4. Dirección', 28),
                                      ('telefono_entidad', 'C5. Teléfono institucional', 16), ('sitio_web', 'C6. Sitio web', 26)]),
    ('C7. Representante legal', _REPRESENTANTE),
    ('C8. Responsable de gestión documental y archivos', _RESPONSABLE),
    ('C9. Fechas extremas de la documentación', _FECHAS),
    _DIRECTORIO,
]


# Componentes de los formularios anteriores (sus diagnósticos guardan estas claves).
COMPONENTES_ANTERIORES = [(c['clave'], f"{c['num']}. {c['nombre']}") for c in cq.cuestionario_v04.COMPONENTES]


def _texto(valor):
    if isinstance(valor, (list, tuple)):
        return '; '.join(str(v).strip() for v in valor if str(v).strip())
    return str(valor).strip() if valor not in (None, '') else ''


def _clasificacion(ima, umbral_bajo, umbral_medio):
    if ima is None:
        return ''
    return 'Bajo' if ima <= umbral_bajo else ('Medio' if ima <= umbral_medio else 'Alto')


class _Hoja:
    """Hoja con encabezado de tres filas (bloque, grupo y columna) y una fila por registro."""

    def __init__(self, ws):
        self.ws = ws
        self.columnas = []   # dicts: bloque, color, grupo, titulo, ancho, valor, tipo, color_col, dicc

    def col(self, bloque, color, grupo, titulo, ancho, valor, tipo='texto', color_col=None, dicc=None):
        self.columnas.append(dict(bloque=bloque, color=color, grupo=grupo, titulo=titulo, ancho=ancho, valor=valor,
                                  tipo=tipo, color_col=color_col or color, dicc=dicc))

    def encabezados(self):
        ws = self.ws
        # Fila 6: bloques; fila 7: grupos (pregunta o grupo de datos); fila 8: columnas
        j = 2
        bandas, grupos = [], []
        for c in self.columnas:
            c['j'] = j
            j += 1
        for clave in ('bloque', 'grupo'):
            actual, inicio = None, None
            lista = bandas if clave == 'bloque' else grupos
            for c in self.columnas + [None]:
                marca = (c[clave], c['color'], c['bloque']) if c else None
                if marca != actual:
                    if actual is not None:
                        lista.append((inicio, anterior['j'], actual[0], actual[1]))
                    actual, inicio = marca, (c['j'] if c else None)
                anterior = c
        _bandas(ws, 6, [(a, b, t, color, 'left' if k == 0 else 'center') for k, (a, b, t, color) in enumerate(bandas)])
        for a, b, t, color in grupos:
            if b > a:
                ws.merge_cells(start_row=7, start_column=a, end_row=7, end_column=b)
            for jj in range(a, b + 1):
                _encabezado(ws.cell(row=7, column=jj), color)
            ws.cell(row=7, column=a, value=t).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for c in self.columnas:
            cel = ws.cell(row=8, column=c['j'], value=c['titulo'])
            if c['color_col'] == SUBENCABEZADO:
                _encabezado(cel, SUBENCABEZADO)
                cel.font = _f(9, True, AZUL)
            else:
                _encabezado(cel, c['color_col'])
                cel.font = _f(9, True, 'FFFFFF')
            ws.column_dimensions[get_column_letter(c['j'])].width = c['ancho']
        ws.row_dimensions[6].height = 22
        ws.row_dimensions[7].height = 70
        ws.row_dimensions[8].height = 58
        ws.column_dimensions['A'].width = 2

    def filas(self, registros):
        ws = self.ws
        vinculo = _f(10, color='1D4ED8')
        vinculo.underline = 'single'
        for i, reg in enumerate(registros):
            r = FILA_DATOS + i
            for c in self.columnas:
                valor = c['valor'](reg)
                fondo = tinta = None
                enlace = None
                if c['tipo'] == 'respuesta':
                    valor, categoria = valor
                    fondo, tinta = {1: (ALTO, ALTO_TXT), 0.5: (MEDIO, MEDIO_TXT), 0: (BAJO, BAJO_TXT),
                                    'na': (GRIS_NA, GRIS)}.get(categoria, (None, None))
                elif c['tipo'] == 'url' and isinstance(valor, str) and valor.lower().startswith(('http://', 'https://')):
                    enlace = valor.split()[0]
                cel = ws.cell(row=r, column=c['j'], value=valor)
                if c['tipo'] in ('texto', 'url', 'respuesta', 'entidad'):
                    _seguro(cel)
                if c['tipo'] == 'fecha':
                    cel.number_format = 'dd/mm/yyyy'
                elif c['tipo'] == 'pct':
                    cel.number_format = '0.0%'
                izquierda = c['tipo'] in ('texto', 'url', 'entidad')
                _formato(cel, negrita=c['tipo'] in ('entidad', 'respuesta'), fondo=fondo, izquierda=izquierda,
                         ajustar=c['tipo'] in ('texto', 'url', 'entidad', 'respuesta'), tinta=tinta or ('0B2D50' if c['tipo'] == 'entidad' else '1F2937'),
                         vertical='top')
                if enlace:
                    cel.hyperlink = enlace
                    cel.font = vinculo
            ws.row_dimensions[r].height = ALTO_FILA
        ultima = FILA_DATOS + max(len(registros), 1) - 1
        fin = get_column_letter(self.columnas[-1]['j'])
        if registros:
            ws.auto_filter.ref = f'B8:{fin}{ultima}'
        ws.freeze_panes = f'D{FILA_DATOS}'
        return ultima

    def letra(self, tipo):
        return [get_column_letter(c['j']) for c in self.columnas if c['tipo'] == tipo]


def generar_matriz_consolidada(registros, valor_hija, umbral_bajo=40, umbral_medio=75, ficha_anterior=None,
                               etiquetas_anterior=None, legado=None):
    """Devuelve un BytesIO con el libro.

    registros: dicts con entidad, nit, codigo, fecha (datetime), mas_reciente (bool), es_actual (bool), respuestas,
      componentes {clave: 0..1 o None}, ima (0-100) y, para los registros muy antiguos, legado {encabezado: valor}.
    valor_hija(h, respuestas): texto de una pregunta complementaria, como en la ficha.
    ficha_anterior / etiquetas_anterior: estructura y etiquetas del formulario anterior (hoja «Formulario anterior»).
    legado: encabezados de las columnas del registro inicial (P5 a P21) para los registros más antiguos.
    """
    hoy = datetime.now()
    actuales = [r for r in registros if r['es_actual']]
    de72 = [r for r in registros if not r['es_actual'] and r.get('es_72')]
    anteriores = [r for r in registros if not r['es_actual'] and not r.get('es_72')]
    entidades = len({(r['entidad'] or '').casefold() for r in registros})

    wb = Workbook()
    contenido = wb.active
    contenido.title = 'Contenido'
    ws = wb.create_sheet('Diagnósticos')
    ws72 = wb.create_sheet('Formulario de 72 preguntas') if de72 else None
    ws_ant = wb.create_sheet('Formulario anterior') if anteriores else None
    ws_dic = wb.create_sheet('Diccionario de columnas')

    # ---------------------------------------------------------------- Diagnósticos
    def bloque_registro(hoja):
        hoja.col('Registro', AZUL, 'Entidad y diagnóstico', 'Entidad', 40, lambda r: r['entidad'], 'entidad',
                 dicc=('Registro', '', 'Entidad', 'Nombre de la entidad (C2).', '', 'No'))
        hoja.col('Registro', AZUL, 'Entidad y diagnóstico', 'NIT', 14, lambda r: r['nit'], 'texto',
                 dicc=('Registro', '', 'NIT', 'NIT de la entidad.', '', 'No'))
        hoja.col('Registro', AZUL, 'Entidad y diagnóstico', 'Fecha del diagnóstico', 13,
                 lambda r: r['fecha'].replace(tzinfo=None) if r['fecha'] else None, 'fecha',
                 dicc=('Registro', '', 'Fecha del diagnóstico', 'Fecha en que la entidad envió el diagnóstico.', '', 'No'))
        hoja.col('Registro', AZUL, 'Entidad y diagnóstico', 'Vigencia', 9, lambda r: r['fecha'].year if r['fecha'] else None, 'numero',
                 dicc=('Registro', '', 'Vigencia', 'Año del diagnóstico.', '', 'No'))
        hoja.col('Registro', AZUL, 'Entidad y diagnóstico', 'Diagnóstico más reciente', 12, lambda r: 'Sí' if r['mas_reciente'] else 'No',
                 'centro', dicc=('Registro', '', 'Diagnóstico más reciente',
                                 '«Sí» en el último diagnóstico de cada entidad; «No» en sus diagnósticos anteriores. Filtre por «Sí» para ver una fila por entidad.',
                                 'Sí · No', 'No'))
        hoja.col('Registro', AZUL, 'Entidad y diagnóstico', 'Código en el directorio', 14, lambda r: r['codigo'], 'texto',
                 dicc=('Registro', '', 'Código en el directorio', 'Código de la entidad en el directorio de entidades.', '', 'No'))

    def bloque_resultados(hoja, comps):
        for clave, nombre in comps:
            hoja.col('Resultados', EVOL, 'Resultado por componente', f'{nombre} (%)', 14,
                     lambda r, k=clave: round(r['componentes'].get(k), 4) if r['componentes'].get(k) is not None else None, 'pct',
                     dicc=('Resultados', '', f'{nombre} (%)', 'Promedio de los puntajes de las preguntas del componente.', '', ''))
        hoja.col('Resultados', EVOL, 'Resultado general', 'Nivel de madurez (%)', 14,
                 lambda r: round((r['ima'] or 0) / 100, 4) if r['ima'] is not None else None, 'pct',
                 dicc=('Resultados', '', 'Nivel de madurez (%)', 'Promedio de los cinco componentes (cada uno pesa 20 %).', '', ''))
        hoja.col('Resultados', EVOL, 'Resultado general', 'Clasificación', 13,
                 lambda r: _clasificacion(r['ima'], umbral_bajo, umbral_medio), 'centro',
                 dicc=('Resultados', '', 'Clasificación', f'Bajo: 0 a {umbral_bajo} %. Medio: más de {umbral_bajo} hasta {umbral_medio} %. '
                                                         f'Alto: más de {umbral_medio} hasta 100 %.', 'Bajo · Medio · Alto', ''))

    def hoja_cuestionario(ws, Q, regs, grupos, titulo, color_hoja):
        """Hoja con una fila por diagnóstico y una columna por pregunta del cuestionario Q."""
        h = _Hoja(ws)
        comps = [(c['clave'], f"{c['num']}. {c['nombre']}") for c in Q.COMPONENTES]
        bloque_registro(h)
        for grupo, campos in grupos:
            for campo, titulo, ancho in campos:
                if campo == 'fechas_desconocidas':
                    valor = (lambda r, c=campo: 'Sí' if r['respuestas'].get(c) else '')
                else:
                    valor = (lambda r, c=campo: _texto(r['respuestas'].get(c)))
                con_codigo = len(titulo) > 1 and titulo[0] == 'C' and titulo[1].isdigit()
                h.col('Caracterización', CARACTERIZACION, grupo, titulo, ancho, valor, 'texto',
                      dicc=('Caracterización', '', titulo if con_codigo else f'{grupo} · {titulo}', '', '', 'No'))
        bloque_resultados(h, comps)

        for k, comp in enumerate(Q.COMPONENTES):
            color = COLOR_COMPONENTE[k % len(COLOR_COMPONENTE)]
            banda = f"Componente {comp['num']}. {comp['nombre']}"
            for sub in comp['subcomponentes']:
                for p in sub['preguntas']:
                    grupo = f"P{p['n']}. {p['tema']}"

                    def respuesta(r, p=p):
                        codigo = r['respuestas'].get(p['campo'])
                        if not codigo:
                            return '', None
                        puntos = Q.puntaje_pregunta(p, r['respuestas'])
                        return Q.etiqueta_opcion(p, codigo), ('na' if puntos is None else puntos)
                    opciones = ' · '.join(et for _, et in p['opciones'])
                    h.col(banda, color, grupo, 'Respuesta', 16 if p['hijas'] else 22, respuesta, 'respuesta',
                          dicc=(comp['nombre'], f"P{p['n']}", 'Respuesta', p['texto'], opciones,
                                'No (pregunta informativa)' if p.get('informativa') else 'Sí (Sí = 1; Parcialmente = 0,5; No = 0; N/A no se cuenta)',
                                sub['nombre'], p.get('criterio') or ''))
                    for i, fila in enumerate(p.get('filas') or []):  # pregunta en tabla: una columna por fila
                        def respuesta_fila(r, p=p, i=i):
                            codigo = r['respuestas'].get(f"{p['campo']}_{i}")
                            if not codigo:
                                return '', None
                            return dict(p['opciones']).get(codigo, codigo), Q.PUNTOS.get(codigo)
                        h.col(banda, color, grupo, fila, 22, respuesta_fila, 'respuesta', color_col=SUBENCABEZADO,
                              dicc=(comp['nombre'], f"P{p['n']}", fila, f"Actividad de la pregunta {p['n']}. La pregunta vale el promedio "
                                    'de sus actividades.', opciones, 'Sí (promedio de las actividades)', sub['nombre'], ''))
                    for hija in p['hijas']:
                        def complementaria(r, p=p, hija=hija):
                            if not Q.hija_visible(hija, r['respuestas'], p):
                                return ''
                            return _texto(valor_hija(hija, r['respuestas']))
                        es_url = hija['tipo'] == 'url'
                        titulo = 'Evidencia (enlace)' if es_url else hija['etiqueta']
                        ancho = 30 if es_url else (40 if hija['tipo'] == 'matriz' else (34 if hija['tipo'] == 'textarea' else 26))
                        cuando = hija.get('cuando')
                        if isinstance(cuando, (list, tuple)):
                            etiquetas = dict(p['opciones'])
                            hijas_p = {x['id']: x for x in p['hijas']}
                            cuando = ', '.join(f"{hijas_p[x[0]]['etiqueta'] if x[0] in hijas_p else x[0]}: {x[1]}"
                                               if isinstance(x, tuple) else etiquetas.get(x, x) for x in cuando)
                        opciones_h = hija.get('opciones') or hija.get('filas') or []
                        h.col(banda, color, grupo, titulo, ancho, complementaria, 'url' if es_url else 'texto', color_col=SUBENCABEZADO,
                              dicc=(comp['nombre'], f"P{p['n']}", titulo, hija['etiqueta'] + (f' (se pide cuando la respuesta es: {cuando})' if cuando else ''),
                                    ' · '.join(map(str, opciones_h)), 'No (información complementaria)', sub['nombre'], ''))
        h.encabezados()
        ultima = h.filas(regs)
        _titulo(ws, titulo,
                f'Consejo Distrital de Archivos de Medellín · {len(regs)} diagnósticos · Una fila por diagnóstico, incluidos los anteriores de cada entidad', len(h.columnas))
        ws['B5'] = ('Respuestas en verde (Sí), amarillo (Parcialmente), rojo (No) y gris (no se cuenta). Los encabezados claros son la información '
                    'complementaria y la evidencia de cada pregunta. Filtre «Diagnóstico más reciente» = «Sí» para ver una fila por entidad.')
        ws['B5'].font = _f(9, italic=True, color=GRIS)
        if regs:
            for letra in h.letra('pct'):
                _reglas_porcentaje(ws, f'{letra}{FILA_DATOS}:{letra}{ultima}', f'{letra}{FILA_DATOS}', umbral_bajo / 100, umbral_medio / 100)
            clas = [get_column_letter(c['j']) for c in h.columnas if c['titulo'] == 'Clasificación'][0]
            _reglas_nivel(ws, f'{clas}{FILA_DATOS}:{clas}{ultima}')
        else:
            ws.cell(row=FILA_DATOS, column=2, value='No hay diagnósticos con este cuestionario.').font = _f(10, italic=True, color=GRIS)
        ws.sheet_properties.tabColor = color_hoja
        return h


    h = hoja_cuestionario(ws, cq, actuales, GRUPOS_CARACTERIZACION, 'Diagnósticos · Cuestionario vigente', AZUL)
    h72 = None
    if ws72 is not None:
        h72 = hoja_cuestionario(ws72, cq.cuestionario_v04, de72, GRUPOS_CARACTERIZACION_72,
                                'Diagnósticos · Formulario de 72 preguntas', GRIS)

    # -------------------------------------------------------- Formulario anterior
    h_ant = None
    if ws_ant is not None:
        h_ant = _Hoja(ws_ant)
        bloque_registro(h_ant)
        bloque_resultados(h_ant, [(c, n) for c, n in COMPONENTES_ANTERIORES])
        etiquetas_anterior = etiquetas_anterior or {}
        for k, seccion in enumerate(ficha_anterior or []):
            color = CARACTERIZACION if seccion.get('componente') is None else COLOR_COMPONENTE[(k - 1) % len(COLOR_COMPONENTE)]
            banda = f"{seccion['letra']}. {seccion['nombre']}"
            for titulo_preg, campos in seccion['preguntas']:
                for n_campo, campo in enumerate(campos):
                    if campo.startswith('evidencia_'):
                        titulo, tipo = 'Evidencia', 'texto'
                    elif n_campo == 0 and len(campos) > 1 and seccion.get('componente') is not None:
                        titulo, tipo = 'Respuesta', 'texto'
                    else:
                        titulo, tipo = etiquetas_anterior.get(campo, titulo_preg if len(campos) == 1 else campo), 'texto'
                    h_ant.col(banda, color, titulo_preg, titulo, 24, lambda r, c=campo: _texto(r['respuestas'].get(c)), tipo,
                              color_col=color if titulo in ('Respuesta',) or len(campos) == 1 else SUBENCABEZADO)
        if legado and any(r.get('legado') for r in anteriores):
            for titulo in legado:
                h_ant.col('Registro inicial', GRIS, 'Respuestas del registro inicial', titulo, 18,
                          lambda r, t=titulo: _texto((r.get('legado') or {}).get(t)), 'texto')
        h_ant.encabezados()
        ultima_ant = h_ant.filas(anteriores)
        _titulo(ws_ant, 'Diagnósticos · Formulario anterior',
                f'Consejo Distrital de Archivos de Medellín · {len(anteriores)} diagnósticos hechos con el formulario anterior · '
                'Sus resultados no son comparables con los del cuestionario vigente', len(h_ant.columnas))
        ws_ant['B5'] = 'Diagnósticos hechos antes del cuestionario vigente, con las preguntas y respuestas de ese formulario.'
        ws_ant['B5'].font = _f(9, italic=True, color=GRIS)
        for letra in h_ant.letra('pct'):
            _reglas_porcentaje(ws_ant, f'{letra}{FILA_DATOS}:{letra}{ultima_ant}', f'{letra}{FILA_DATOS}', umbral_bajo / 100, umbral_medio / 100)
        ws_ant.sheet_properties.tabColor = GRIS

    # ------------------------------------------------------ Diccionario de columnas
    d = ws_dic
    enc = ['Columna', 'Bloque o componente', 'Subcomponente', 'Pregunta', 'Encabezado', 'Texto completo', 'Opciones de respuesta',
           'Cuenta para el puntaje', 'Criterio de verificación']
    _titulo(d, 'Diccionario de columnas', 'Qué contiene cada columna de la hoja «Diagnósticos»', len(enc))
    d['B5'] = 'Use la letra de la columna para ubicarla en la hoja «Diagnósticos».'
    d['B5'].font = _f(9, italic=True, color=GRIS)
    for jj, t in enumerate(enc, start=2):
        _encabezado(d.cell(row=6, column=jj, value=t))
    d.row_dimensions[6].height = 30
    r = 7
    for c in h.columnas:
        info = c['dicc'] or (c['bloque'], '', c['titulo'], '', '', '')
        bloque, pregunta, encabezado, texto, opciones, cuenta = info[:6]
        subcomp = info[6] if len(info) > 6 else ''
        criterio = info[7] if len(info) > 7 else ''
        if bloque == 'Caracterización':
            texto = texto or c['grupo']
        valores = [get_column_letter(c['j']), bloque, subcomp, pregunta, encabezado, texto, opciones, cuenta, criterio]
        for jj, v in enumerate(valores, start=2):
            d.cell(row=r, column=jj, value=v)
        _celdas(d, r, 2, 10, izquierda=(3, 4, 6, 7, 8, 9, 10), ajustar=(3, 4, 6, 7, 8, 9, 10))
        if encabezado == 'Respuesta':
            for jj in range(2, 11):
                d.cell(row=r, column=jj).fill = _relleno(FONDO)
            d.cell(row=r, column=5).font = _f(10, True, AZUL)
        r += 1
    if r > 7:
        d.auto_filter.ref = f'B6:J{r - 1}'
    for letra, w in {'A': 2, 'B': 9, 'C': 24, 'D': 26, 'E': 9, 'F': 30, 'G': 60, 'H': 40, 'I': 24, 'J': 44}.items():
        d.column_dimensions[letra].width = w
    d.freeze_panes = 'B7'
    d.sheet_properties.tabColor = AZUL_MEDIO

    # ----------------------------------------------------------------- Contenido
    co = contenido
    _titulo(co, 'Matriz consolidada · Diagnóstico Territorial Archivístico',
            f'Consejo Distrital de Archivos de Medellín · {len(registros)} diagnósticos de {entidades} entidades · Generada el {hoy:%d/%m/%Y %H:%M}', 2)
    co['B5'] = 'Haga clic en el nombre de una hoja para abrirla.'
    co['B5'].font = _f(9, italic=True, color=GRIS)
    for jj, t in enumerate(['Hoja', 'Qué contiene'], start=2):
        _encabezado(co.cell(row=6, column=jj, value=t))
    hojas = [('Diagnósticos', 'Una fila por diagnóstico hecho con el cuestionario vigente, incluidos los anteriores de cada entidad: registro, '
                              'caracterización (C1 a C10), resultado por componente y nivel de madurez, y todas las preguntas en el orden del '
                              'cuestionario, cada una con su información complementaria y su evidencia.')]
    if ws72 is not None:
        hojas.append(('Formulario de 72 preguntas', 'Diagnósticos hechos con el formulario de 72 preguntas, con sus preguntas y respuestas. '
                                                    'Sus resultados no son comparables con los del cuestionario vigente.'))
    if ws_ant is not None:
        hojas.append(('Formulario anterior', 'Diagnósticos hechos con el formulario anterior, con sus preguntas y respuestas. '
                                             'Sus resultados no son comparables con los del cuestionario vigente.'))
    hojas.append(('Diccionario de columnas', 'Texto completo de cada pregunta, sus opciones de respuesta, si cuenta para el puntaje y el criterio de verificación.'))
    vinculo = _f(11, True, '1D4ED8')
    vinculo.underline = 'single'
    for i, (nombre, desc) in enumerate(hojas):
        fila = 7 + i
        c = co.cell(row=fila, column=2, value=nombre)
        c.hyperlink = f"#'{nombre}'!A1"
        co.cell(row=fila, column=3, value=desc)
        _celdas(co, fila, 2, 3, izquierda=(2, 3), ajustar=(3,))
        c.font = vinculo
    rc = 7 + len(hojas) + 1
    co.cell(row=rc, column=2, value='Convenciones de color').font = _f(13, True, AZUL)
    convenciones = [('Sí', ALTO, ALTO_TXT, 'Respuesta que cumple (1 punto).'),
                    ('Parcialmente', MEDIO, MEDIO_TXT, 'Avance parcial (0,5 puntos).'),
                    ('No', BAJO, BAJO_TXT, 'No cumple (0 puntos).'),
                    ('N/A', GRIS_NA, GRIS, 'No aplica o no se cuenta para el puntaje.'),
                    ('Encabezado claro', SUBENCABEZADO, AZUL, 'Información complementaria y evidencia de la pregunta; no suma puntaje.'),
                    ('Nivel de madurez', None, None, f'Bajo: 0 a {umbral_bajo} %. Medio: más de {umbral_bajo} hasta {umbral_medio} %. Alto: más de {umbral_medio} hasta 100 %.')]
    for i, (etq, fondo, tinta, desc) in enumerate(convenciones):
        fila = rc + 1 + i
        a = co.cell(row=fila, column=2, value=etq)
        co.cell(row=fila, column=3, value=desc)
        _celdas(co, fila, 2, 3, izquierda=(3,), ajustar=(3,))
        if fondo:
            a.fill = _relleno(fondo)
            a.font = _f(10, True, tinta)
        else:
            a.font = _f(10, True, AZUL)
    ru = rc + len(convenciones) + 2
    co.merge_cells(start_row=ru, start_column=2, end_row=ru, end_column=3)
    aviso = co.cell(row=ru, column=2, value=('Uso interno del Consejo Distrital de Archivos de Medellín. Este libro contiene datos personales de contacto '
                                             'del representante legal y del responsable de gestión documental de cada entidad (Ley 1581 de 2012): '
                                             'no debe publicarse ni compartirse fuera del Consejo.'))
    aviso.font = _f(10, True, BAJO_TXT)
    aviso.fill = _relleno(BAJO)
    aviso.alignment = Alignment(wrap_text=True, vertical='center', indent=1)
    co.row_dimensions[ru].height = 36
    co.column_dimensions['A'].width = 2
    co.column_dimensions['B'].width = 30
    co.column_dimensions['C'].width = 110
    co.sheet_properties.tabColor = DORADO

    for hoja in wb.worksheets:
        poner_logo(hoja)
        hoja.sheet_view.zoomScale = 90
        hoja.page_setup.orientation = 'landscape'
        hoja.page_setup.fitToWidth = 1
        hoja.page_setup.fitToHeight = 0
        hoja.sheet_properties.pageSetUpPr.fitToPage = True
    wb.active = 0
    salida = BytesIO()
    wb.save(salida)
    salida.seek(0)
    return salida

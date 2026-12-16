"""Matriz de priorización en Excel.

Genera un libro con el diagnóstico más reciente de cada entidad: resultado por
componente, nivel de madurez, clasificación (mapa de calor), prioridad de atención,
evolución frente al diagnóstico anterior, instrumentos archivísticos, revisión de
evidencias, gestión con el Consejo y contacto; más resúmenes que se recalculan con
fórmulas (por sector, por naturaleza, por componente, por subcomponente, por pregunta
y por vigencia) y una ficha interactiva por entidad.

La función principal recibe datos ya calculados (lista de diccionarios), así que no
depende de la base de datos y se puede probar por separado.
"""
import os
from copy import copy
from datetime import datetime
from io import BytesIO

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.legend import Legend
from openpyxl.chart.series import DataPoint
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.text import CharacterProperties, Font as FuenteDibujo, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.drawing.image import Image as ImagenXL
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU

RUTA_LOGO = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'static', 'logo_alcaldia.png')

# Paleta institucional y del mapa de calor.
AZUL = '0B2D50'
AZUL_MEDIO = '123B65'
DORADO = 'C99A2E'
GRIS = '56687A'
FONDO = 'F5F8FB'
BORDE = 'DCE4EC'
BAJO, BAJO_TXT = 'FBE3E1', '9B1C1C'
MEDIO, MEDIO_TXT = 'FFF1C2', '7A5A00'
ALTO, ALTO_TXT = 'DDF3E4', '17633A'
BAJO_FUERTE, MEDIO_FUERTE, ALTO_FUERTE = 'D64545', 'E3B341', '2F9E5B'

FUENTE = 'Arial'
LINEA = Side(style='thin', color=BORDE)
CAJA = Border(left=LINEA, right=LINEA, top=LINEA, bottom=LINEA)
INSTR = '35546E'   # encabezado del bloque de instrumentos archivísticos
EVOL = '1F5F8B'    # evolución frente al diagnóstico anterior
EVID = '2D6A5A'    # revisión de evidencias
GESTION = '7A5C14' # gestión con el Consejo
GRIS_NA = 'EEF2F6'
# Respuestas guardadas como número (para promediar) y mostradas como texto.
FORMATO_RESPUESTA = '[=1]"Sí";[=0]"No";"Parcial"'
FORMATO_VARIACION = '+0.0;-0.0;0.0'
COLOR_INSTR = {'falta': (BAJO, BAJO_TXT), 'parcial': (MEDIO, MEDIO_TXT), 'ok': (ALTO, ALTO_TXT)}

PRIMERA_FILA = 7  # encabezado de la tabla de la matriz (la fila 6 lleva los bloques)


def _f(size=11, bold=False, color='1F2937', italic=False):
    return Font(name=FUENTE, size=size, bold=bold, color=color, italic=italic)


def _relleno(color):
    return PatternFill('solid', fgColor=color)


def _titulo(ws, texto, subtitulo, ancho_cols):
    ws.sheet_view.showGridLines = False
    ws['B2'] = texto
    ws['B2'].font = _f(18, True, AZUL)
    ws['B2'].alignment = Alignment(vertical='center')
    ws['B3'] = subtitulo
    ws['B3'].font = _f(10, color=GRIS)
    ws['B3'].alignment = Alignment(vertical='center')
    ws.row_dimensions[2].height = 33
    ws.row_dimensions[3].height = 20
    for col in range(2, ancho_cols + 2):
        ws.cell(row=4, column=col).border = Border(top=Side(style='medium', color=DORADO))
    ws._ancho_titulo = ancho_cols   # para ubicar el logo cuando ya estén definidos los anchos


def _px_columna(ws, letra):
    dim = ws.column_dimensions[letra] if letra in ws.column_dimensions else None
    ancho = dim.width if dim is not None and dim.width else 8.43
    return int(ancho * 7 + 5)


_LOGOS = {}


def _logo_png(alto):
    """Logo oficial reducido al doble del tamaño en que se muestra (se ve nítido y pesa menos en cada hoja)."""
    if alto not in _LOGOS:
        from PIL import Image as ImagenPIL
        im = ImagenPIL.open(RUTA_LOGO)
        im = im.resize((round(im.width * 2 * alto / im.height), 2 * alto), ImagenPIL.LANCZOS)
        buf = BytesIO()
        im.save(buf, 'PNG', optimize=True)
        _LOGOS[alto] = buf.getvalue()
    return _LOGOS[alto]


def poner_logo(ws, ancho_cols=None, alto=60, limite=1700):
    """Logo de la Alcaldía de Medellín arriba a la derecha del encabezado (filas 2 y 3), al final de la
    línea dorada del título. En hojas muy anchas va después del título, para que se vea al abrirlas."""
    ancho_cols = ancho_cols or getattr(ws, '_ancho_titulo', None)
    if not ancho_cols or not os.path.exists(RUTA_LOGO):
        return
    try:
        logo = ImagenXL(BytesIO(_logo_png(alto)))
    except ImportError:   # sin Pillow el libro se genera igual, sin logo
        return
    logo.width, logo.height = round(logo.width * alto / logo.height), alto
    fin = sum(_px_columna(ws, get_column_letter(j)) for j in range(1, ancho_cols + 2))
    if fin <= limite:
        objetivo = fin - logo.width - 6
    else:   # después del texto más largo del encabezado (título de 18 pt o subtítulo de 10 pt)
        texto = max(len(str(ws['B2'].value or '')) * 12.5, len(str(ws['B3'].value or '')) * 6.3)
        objetivo = _px_columna(ws, 'A') + int(texto) + 60
    objetivo = max(objetivo, 0)
    col, inicio = 1, 0
    while True:
        px = _px_columna(ws, get_column_letter(col))
        if inicio + px > objetivo:
            break
        inicio += px
        col += 1
    logo.anchor = OneCellAnchor(_from=AnchorMarker(col=col - 1, colOff=pixels_to_EMU(objetivo - inicio), row=1, rowOff=pixels_to_EMU(2)),
                                ext=XDRPositiveSize2D(pixels_to_EMU(logo.width), pixels_to_EMU(logo.height)))
    ws.add_image(logo)


def _encabezado(celda, color=AZUL):
    celda.font = _f(10, True, 'FFFFFF')
    celda.fill = _relleno(color)
    celda.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    celda.border = CAJA


def _etiquetas(formato=None):
    """Etiquetas de datos solo con el valor (sin nombre de serie ni de categoría)."""
    e = DataLabelList()
    e.showVal = True
    e.showSerName = e.showCatName = e.showLegendKey = e.showPercent = e.showLeaderLines = False
    if formato:
        e.numFmt = formato
    return e


def _props_texto(sz=900, negrita=False, color='374151'):
    return CharacterProperties(sz=sz, b=negrita, solidFill=color, latin=FuenteDibujo(typeface='Arial'))


def _rich(sz=900, negrita=False, color='374151'):
    cp = _props_texto(sz, negrita, color)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _pulir_grafico(g, titulo):
    """Título fuera del área del gráfico, letra Arial uniforme y leyenda sin superponerse."""
    cp = _props_texto(1100, True, '0B2D50')
    g.title = Title(tx=Text(rich=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=titulo)])])), overlay=False)
    g.roundedCorners = False
    if g.legend is not None:
        g.legend.overlay = False
        g.legend.txPr = _rich(900)
    for eje in (getattr(g, 'x_axis', None), getattr(g, 'y_axis', None)):
        if eje is not None:
            eje.txPr = _rich(900)
    if getattr(g, 'dataLabels', None) is not None:
        g.dataLabels.txPr = _rich(900, False, '1F2937')


def _normalizar_texto(valor):
    """Quita espacios sobrantes y pone mayúscula inicial («cultura» → «Cultura») para que
    los resúmenes no separen el mismo grupo por cómo se escribió."""
    t = ' '.join(str(valor or '').split())
    return t[:1].upper() + t[1:] if t else ''


def _frente_al_promedio(r):
    """«31,8 puntos por encima» / «24,4 puntos por debajo» (FIXED usa la coma decimal del Excel del usuario)."""
    d = f'ROUND((C{r}-E{r})*100,1)'
    return (f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(E{r})),IF({d}>0,FIXED({d},1)&" puntos por encima",'
            f'IF({d}<0,FIXED(-{d},1)&" puntos por debajo","Igual al promedio")),"")')


def _puesto(r, rango):
    """Puesto de la entidad entre todas (1 = mejor resultado): «2 de 7»."""
    return f'=IF(ISNUMBER(C{r}),RANK(C{r},{rango},0)&" de "&COUNT({rango}),"")'


def _nivel_formula(ref, umbral_bajo, umbral_medio):
    return (f'=IF({ref}="","Sin dato",IF({ref}<={umbral_bajo},"Bajo",'
            f'IF({ref}<={umbral_medio},"Medio","Alto")))')


def _reglas_nivel(ws, rango):
    """Colorea las celdas de clasificación según el mapa de calor."""
    for texto, fondo, tinta in (('Bajo', BAJO, BAJO_TXT), ('Medio', MEDIO, MEDIO_TXT), ('Alto', ALTO, ALTO_TXT)):
        ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=[f'"{texto}"'],
                                                       fill=_relleno(fondo), font=Font(color=tinta, bold=True)))


def _reglas_porcentaje(ws, rango, primera_celda, umbral_bajo, umbral_medio):
    """Fondo de mapa de calor para celdas con porcentaje (0 a 1)."""
    c = primera_celda
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f'AND(ISNUMBER({c}),{c}<={umbral_bajo})'], fill=_relleno(BAJO), font=Font(color=BAJO_TXT)))
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f'AND(ISNUMBER({c}),{c}>{umbral_bajo},{c}<={umbral_medio})'], fill=_relleno(MEDIO), font=Font(color=MEDIO_TXT)))
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f'AND(ISNUMBER({c}),{c}>{umbral_medio})'], fill=_relleno(ALTO), font=Font(color=ALTO_TXT)))


def _mas_debil(valores, componentes):
    validos = [(nm, valores.get(k)) for k, nm in componentes if valores.get(k) is not None]
    if not validos:
        return 'Sin dato'
    minimo = min(v for _, v in validos)
    emp = [nm for nm, v in validos if abs(v - minimo) < 1e-9]
    if len(emp) == 1:
        return emp[0]
    return 'Todos los componentes' if len(emp) == len(validos) else ' · '.join(emp)




def _bandas(ws, fila, grupos):
    """Fila de bloques sobre un encabezado: grupos = [(primera_col, última_col, título, color, alinear)]."""
    for a, b, titulo, color, alinear in grupos:
        if b > a:
            ws.merge_cells(start_row=fila, start_column=a, end_row=fila, end_column=b)
        for j in range(a, b + 1):
            _encabezado(ws.cell(row=fila, column=j), color)
        c = ws.cell(row=fila, column=a, value=titulo)
        c.alignment = Alignment(horizontal=alinear, vertical='center', wrap_text=False, indent=1 if alinear == 'left' else 0)


def _formato(cel, negrita=False, fondo=None, izquierda=False, ajustar=False, tinta='1F2937', vertical='center'):
    """Borde, letra y alineación de una celda de datos. El estilo se registra una sola vez por combinación
    y luego se copia, porque asignarlo celda por celda es muy lento en libros con miles de filas.
    Conserva el formato de número que ya tenga la celda."""
    cache = getattr(cel.parent.parent, '_estilos_datos', None)
    if cache is None:
        cache = {}
        cel.parent.parent._estilos_datos = cache
    clave = (negrita, fondo, izquierda, ajustar, tinta, vertical)
    numero = cel._style.numFmtId if cel._style is not None else 0
    base = cache.get(clave)
    if base is None:
        cel.border = CAJA
        cel.font = _f(10, negrita, tinta)
        cel.alignment = Alignment(horizontal='left' if izquierda else 'center', vertical=vertical, wrap_text=ajustar)
        if fondo:
            cel.fill = _relleno(fondo)
        base = copy(cel._style)
        cache[clave] = base
    else:
        cel._style = copy(base)
    cel._style.numFmtId = numero


def _celdas(ws, fila, col_ini, col_fin, negrita=False, fondo=None, izquierda=(), ajustar=()):
    for j in range(col_ini, col_fin + 1):
        _formato(ws.cell(row=fila, column=j), negrita, fondo, j in izquierda, j in ajustar)


def _seguro(celda):
    """Texto escrito por las entidades: si empieza por «=», se guarda como texto y no como fórmula."""
    if isinstance(celda.value, str) and celda.data_type == 'f':
        celda.data_type = 's'
    return celda


def _reglas_respuesta(ws, rango, primera):
    """Sí verde, Parcial amarillo, No rojo, N/A gris (las celdas vacías no se colorean)."""
    c = primera
    for cond, fondo, tinta in ((f'AND(ISNUMBER({c}),{c}=1)', ALTO, ALTO_TXT), (f'AND(ISNUMBER({c}),{c}=0.5)', MEDIO, MEDIO_TXT),
                               (f'AND(ISNUMBER({c}),{c}=0)', BAJO, BAJO_TXT), (f'{c}="N/A"', GRIS_NA, GRIS)):
        ws.conditional_formatting.add(rango, FormulaRule(formula=[cond], fill=_relleno(fondo), font=Font(color=tinta)))


def _reglas_variacion(ws, rango, primera):
    c = primera
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f'AND(ISNUMBER({c}),{c}>0)'], font=Font(color=ALTO_TXT, bold=True)))
    ws.conditional_formatting.add(rango, FormulaRule(formula=[f'AND(ISNUMBER({c}),{c}<0)'], font=Font(color=BAJO_TXT, bold=True)))


def _reglas_tendencia(ws, rango):
    for texto, tinta in (('Mejoró', ALTO_TXT), ('Disminuyó', BAJO_TXT)):
        ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=[f'"{texto}"'], font=Font(color=tinta, bold=True)))


def clave_orden(e, umbral_bajo=40):
    """Nivel de madurez de menor a mayor. Desempate: más componentes en nivel bajo;
    si persiste, el componente más débil más bajo; por último, el nombre."""
    ub = umbral_bajo / 100
    valores = [v for v in e['componentes'].values() if v is not None]
    en_bajo = sum(1 for v in valores if v <= ub)
    return (round(e['ima'], 4) if e['ima'] is not None else 999, -en_bajo,
            min(valores) if valores else 999, e['nombre'])


def _puesto_texto(valor, valores):
    """Puesto como lo calcula RANK en Excel (1 = mayor valor): «3 de 40»."""
    nums = [round(v, 4) for v in valores if v is not None]
    if valor is None or not nums:
        return ''
    valor = round(valor, 4)
    return f'{1 + sum(1 for v in nums if v > valor)} de {len(nums)}'


def calcular_referencia(entidades, entidad, umbral_bajo=40):
    """Promedios y puestos calculados con todas las entidades, para el libro de una sola entidad.
    Se escriben como valores fijos: el libro no lleva datos de otras entidades."""
    def prom(xs):
        xs = [x for x in xs if x is not None]
        return (sum(xs) / len(xs)) if xs else None
    ordenadas = sorted(entidades, key=lambda e: clave_orden(e, umbral_bajo))
    ref = {'total': len(entidades), 'prioridad': next(i + 1 for i, e in enumerate(ordenadas) if e is entidad)}
    comps = {}
    for e in entidades:
        for k, v in e['componentes'].items():
            comps.setdefault(k, []).append(round(v, 4) if v is not None else None)
    ref['componentes'] = {k: prom(vs) for k, vs in comps.items()}
    ref['puestos'] = {k: _puesto_texto(entidad['componentes'].get(k), vs) for k, vs in comps.items()}
    imas = [round((e['ima'] or 0) / 100, 4) for e in entidades]
    ref['ima'] = prom(imas)
    ref['puesto_ima'] = _puesto_texto(round((entidad['ima'] or 0) / 100, 4), imas)
    subs = {}
    for e in entidades:
        for k, v in (e.get('subcomponentes') or {}).items():
            subs.setdefault(k, []).append(round(v, 4) if v is not None else None)
    ref['subcomponentes'] = {k: prom(vs) for k, vs in subs.items()}
    ref['puestos_sub'] = {k: _puesto_texto((entidad.get('subcomponentes') or {}).get(k), vs) for k, vs in subs.items()}
    pregs = {}
    for e in entidades:
        for k, v in (e.get('preguntas') or {}).items():
            if isinstance(v, (int, float)):
                pregs.setdefault(k, []).append(v)
    ref['preguntas'] = {k: prom(vs) for k, vs in pregs.items()}
    vig = {}
    for e in entidades:
        for a, v in (e.get('vigencias') or {}).items():
            vig.setdefault(a, []).append(round(v / 100, 4))
    ref['vigencias'] = {a: prom(vs) for a, vs in vig.items()}
    ref['vigencias_n'] = {a: len(vs) for a, vs in vig.items()}
    return ref


def generar_matriz_priorizacion(entidades, componentes, umbral_bajo=40, umbral_medio=75, instrumentos=None, estructura=None,
                                textos=None, referencia=None):
    """Devuelve un BytesIO con el libro Excel.

    entidades: lista de dicts con nombre, nit, codigo, sector, naturaleza, fecha (datetime),
      version, ima (0-100), componentes {clave: 0..1 o None} y, si existen: conteos
      {clave: {'si','parcial','no','na'}}, instrumentos, instrumentos_pendientes, anterior
      (0-100), fecha_anterior, diagnosticos, vigencias {año: 0-100}, evidencias
      {'total','aprobadas','no_aprobadas','pendientes'}, convalidaciones, solicitudes,
      contacto {'responsable','cargo','correo','telefono','direccion'}, preguntas
      {n: 1 | 0.5 | 0 | 'N/A' | None} y subcomponentes {(clave, nombre): 0..1 o None}.
    componentes: lista de (clave, nombre) en orden.
    estructura: [(clave, nombre, [(subcomponente, [(n, tema), ...]), ...]), ...] del cuestionario vigente.
    textos: {n: texto completo de la pregunta} para la hoja «Detalle de respuestas».
    referencia: si se indica, el libro es de una sola entidad (entidades = [esa entidad]) y los promedios
      y puestos frente a todas las entidades vienen de calcular_referencia() como valores fijos.
    """
    ub, um = umbral_bajo / 100, umbral_medio / 100
    solo = referencia is not None
    ordenadas = sorted(entidades, key=lambda e: clave_orden(e, umbral_bajo))
    puesto = {id(e): i + 1 for i, e in enumerate(ordenadas)}
    n = len(ordenadas)
    nc = len(componentes)
    hoy = datetime.now()
    instrumentos = instrumentos or []
    estructura = estructura or []
    textos = textos or {}
    lista_sub = [(cc, cn, sn) for cc, cn, subs in estructura for sn, _ in subs]
    lista_preg = [(cc, cn, sn, np_, tema) for cc, cn, subs in estructura for sn, pregs in subs for np_, tema in pregs]

    wb = Workbook()
    contenido = wb.active
    contenido.title = 'Contenido'
    if solo:
        resumen = sector = hoja_cumpl = None
        ficha = wb.create_sheet('Ficha de la entidad')
        matriz = wb.create_sheet('Matriz de priorización')
    else:
        resumen = wb.create_sheet('Resumen')
        matriz = wb.create_sheet('Matriz de priorización')
        ficha = wb.create_sheet('Ficha por entidad')
        sector = wb.create_sheet('Por sector y naturaleza')
    hoja_vig = wb.create_sheet('Comparativo por vigencia')
    hoja_sub = wb.create_sheet('Resultados por subcomponente')
    if not solo:
        hoja_cumpl = wb.create_sheet('Cumplimiento por pregunta')
    hoja_preg = wb.create_sheet('Respuestas por pregunta')
    hoja_det = wb.create_sheet('Detalle de respuestas')
    respuestas = wb.create_sheet('Respuestas por componente')
    metodo = wb.create_sheet('Metodología')

    # ------------------------------------------------------------------ Matriz
    m = matriz
    columnas = []   # (clave, título, bloque, ancho)

    def col(clave, titulo, bloque, ancho=15):
        columnas.append((clave, titulo, bloque, ancho))

    col('prioridad', 'Prioridad', 'ident', 10)
    col('entidad', 'Entidad', 'ident', 42)
    col('nit', 'NIT', 'ident', 14)
    col('sector', 'Sector', 'ident', 24)
    col('naturaleza', 'Naturaleza jurídica', 'ident', 22)
    col('fecha', 'Fecha del diagnóstico', 'ident', 13)
    col('vigencia', 'Vigencia', 'ident', 10)
    col('formulario', 'Formulario', 'ident', 12)
    for clave, nombre in componentes:
        col(('pct', clave), f'{nombre} (%)', 'comp')
        col(('niv', clave), f'{nombre} · nivel', 'comp')
    col('ima', 'Nivel de madurez (%)', 'general')
    col('clas', 'Clasificación', 'general')
    col('prio', 'Prioridad de atención', 'general')
    col('debil', 'Componente más débil', 'general', 34)
    col('en_bajo', 'Componentes en nivel bajo', 'general')
    col('fecha_ant', 'Diagnóstico anterior', 'evol', 13)
    col('ant', 'Resultado anterior (%)', 'evol', 13)
    col('var', 'Variación (puntos)', 'evol', 12)
    col('tend', 'Tendencia', 'evol', 18)
    for clave_i, nombre_i in instrumentos:
        col(('instr', clave_i), nombre_i, 'instr', 21)
    if instrumentos:
        col('pend', f'Instrumentos pendientes (de {len(instrumentos)})', 'instr', 21)
    col('conv', 'TRD / TVD convalidadas (registro del Consejo)', 'instr', 22)
    col('ev_total', 'Evidencias reportadas', 'evid', 12)
    col('ev_ok', 'Aprobadas', 'evid', 11)
    col('ev_no', 'No aprobadas', 'evid', 11)
    col('ev_pend', 'Sin revisar', 'evid', 11)
    col('ev_estado', 'Estado de la revisión', 'evid', 14)
    col('acomp', 'Acompañamiento', 'gestion', 17)
    col('solic', 'Solicitudes abiertas', 'gestion', 38)
    col('resp', 'Responsable de gestión documental', 'contacto', 28)
    col('cargo', 'Cargo', 'contacto', 24)
    col('correo', 'Correo', 'contacto', 30)
    col('tel', 'Teléfono', 'contacto', 18)
    col('dir', 'Dirección de la sede principal', 'contacto', 32)
    J = {c[0]: 2 + i for i, c in enumerate(columnas)}
    L = {k: get_column_letter(v) for k, v in J.items()}
    total_cols = len(columnas)
    IZQ = {'entidad', 'sector', 'naturaleza', 'solic', 'resp', 'cargo', 'correo', 'tel', 'dir'}
    DE_LA_ENTIDAD = IZQ | {'nit'}
    AJUSTE = IZQ | {'debil', 'pend', 'conv', 'tend'}
    BLOQUES = [('ident', 'Identificación', AZUL), ('comp', 'Resultado por componente', AZUL_MEDIO),
               ('general', 'Resultado general', AZUL), ('evol', 'Evolución frente al diagnóstico anterior', EVOL),
               ('instr', 'Instrumentos archivísticos', INSTR), ('evid', 'Revisión de evidencias', EVID),
               ('gestion', 'Gestión con el Consejo', GESTION), ('contacto', 'Contacto de la entidad', GRIS)]
    color_bloque = {b: c for b, _, c in BLOQUES}

    if solo:
        _titulo(m, 'Matriz de priorización · ' + (ordenadas[0]['nombre'] if n else ''),
                f'Consejo Distrital de Archivos de Medellín · Diagnóstico Territorial Archivístico · '
                f'Diagnóstico más reciente de la entidad · Generada el {hoy:%d/%m/%Y %H:%M}', total_cols)
        m['B5'] = (f'Fila de la entidad en la matriz de priorización. «Prioridad» es su puesto entre las {referencia["total"]} entidades '
                   'diagnosticadas, de menor a mayor nivel de madurez (1 = requiere atención primero).')
    else:
        _titulo(m, 'Matriz de priorización de entidades',
                f'Consejo Distrital de Archivos de Medellín · Diagnóstico Territorial Archivístico · '
                f'Diagnóstico más reciente de cada entidad · Generada el {hoy:%d/%m/%Y %H:%M}', total_cols)
        m['B5'] = ('Ordenada de menor a mayor nivel de madurez: las primeras filas son las entidades que requieren atención prioritaria. '
                   'Use los filtros del encabezado para ver un sector, una clasificación, una prioridad o una vigencia.')
    m['B5'].font = _f(9, italic=True, color=GRIS)
    fila0 = PRIMERA_FILA
    grupos = []
    for bloque, titulo, color in BLOQUES:
        js = [J[c[0]] for c in columnas if c[2] == bloque]
        if js:
            grupos.append((min(js), max(js), titulo, color, 'left' if bloque == 'ident' else 'center'))
    _bandas(m, fila0 - 1, grupos)
    m.row_dimensions[fila0 - 1].height = 22
    for clave, titulo, bloque, _ in columnas:
        if bloque in ('ident', 'comp', 'general'):
            color = AZUL if 'nivel' not in titulo.lower() or titulo.startswith('Nivel de madurez') else AZUL_MEDIO
        else:
            color = color_bloque[bloque]
        _encabezado(m.cell(row=fila0, column=J[clave], value=titulo), color)
    m.row_dimensions[fila0].height = 62

    col_comp = {clave: (L[('pct', clave)], L[('niv', clave)]) for clave, _ in componentes}
    letras_pct = [col_comp[k][0] for k, _ in componentes]
    for i, e in enumerate(ordenadas):
        r = fila0 + 1 + i

        def poner(clave, valor, formato=None):
            c = m.cell(row=r, column=J[clave], value=valor)
            if formato:
                c.number_format = formato
            if clave in DE_LA_ENTIDAD:
                _seguro(c)
            return c

        fecha = e['fecha'].replace(tzinfo=None) if e.get('fecha') else None
        poner('prioridad', referencia['prioridad'] if solo else i + 1)
        poner('entidad', e['nombre'])
        poner('nit', e.get('nit') or '')
        poner('sector', _normalizar_texto(e.get('sector')) or 'Sin sector')
        poner('naturaleza', e.get('naturaleza') or 'Sin dato')
        poner('fecha', fecha, 'dd/mm/yyyy')
        poner('vigencia', fecha.year if fecha else None)
        poner('formulario', 'Anterior' if e.get('version') == 'Anterior' else 'Actual')
        for clave, _ in componentes:
            v = e['componentes'].get(clave)
            pct = col_comp[clave][0]
            poner(('pct', clave), round(v, 4) if v is not None else None, '0.0%')
            poner(('niv', clave), _nivel_formula(f'{pct}{r}', ub, um))
        poner('ima', round((e['ima'] or 0) / 100, 4), '0.0%')
        poner('clas', _nivel_formula(f"{L['ima']}{r}", ub, um))
        poner('prio', f'=IF({L["clas"]}{r}="Bajo","Alta",IF({L["clas"]}{r}="Medio","Media","Baja"))')
        # Componente más débil: el de menor porcentaje; si varios empatan, se nombran todos.
        poner('debil', e.get('componente_debil') or _mas_debil(e['componentes'], componentes))
        poner('en_bajo', '=' + '+'.join(f'({l}{r}<={ub})*ISNUMBER({l}{r})' for l in letras_pct))
        # Evolución frente al diagnóstico anterior comparable
        ant, fecha_ant = e.get('anterior'), e.get('fecha_anterior')
        poner('fecha_ant', fecha_ant.replace(tzinfo=None) if fecha_ant else None, 'dd/mm/yyyy')
        poner('ant', round(ant / 100, 4) if ant is not None else None, '0.0%')
        la, lv = L['ant'], L['var']
        poner('var', f'=IF(ISNUMBER({la}{r}),ROUND(({L["ima"]}{r}-{la}{r})*100,1),"")', FORMATO_VARIACION)
        sin_anterior = 'Sin diagnóstico comparable' if (e.get('diagnosticos') or 1) > 1 else 'Primer diagnóstico'
        poner('tend', f'=IF(ISNUMBER({la}{r}),IF({lv}{r}>0,"Mejoró",IF({lv}{r}<0,"Disminuyó","Se mantuvo")),"{sin_anterior}")')
        poner('conv', e.get('convalidaciones') or 'Sin registro')
        ev = e.get('evidencias') or {}
        poner('ev_total', ev.get('total', 0))
        poner('ev_ok', ev.get('aprobadas', 0))
        poner('ev_no', ev.get('no_aprobadas', 0))
        poner('ev_pend', ev.get('pendientes', 0))
        lt, lp = L['ev_total'], L['ev_pend']
        poner('ev_estado', f'=IF({lt}{r}=0,"Sin evidencias",IF({lp}{r}=0,"Terminada",IF({lp}{r}={lt}{r},"Sin iniciar","En curso")))')
        poner('acomp', e.get('acompanamiento') or 'Sin iniciar')
        poner('solic', e.get('solicitudes') or 'Ninguna')
        ct = e.get('contacto') or {}
        poner('resp', ct.get('responsable') or '')
        poner('cargo', ct.get('cargo') or '')
        poner('correo', ct.get('correo') or '')
        poner('tel', ct.get('telefono') or '')
        poner('dir', ct.get('direccion') or '')
        for clave, _, bloque, _ in columnas:
            _formato(m.cell(row=r, column=J[clave]), izquierda=clave in IZQ, ajustar=clave in AJUSTE or bloque == 'instr')
        m.cell(row=r, column=J['entidad']).font = _f(10, True, AZUL)
        # Instrumentos archivísticos: estado de cada uno y número de pendientes
        estados = e.get('instrumentos') or {}
        for clave_i, _ in instrumentos:
            texto, cat = estados.get(clave_i, ('Sin dato', 'na'))
            ci = poner(('instr', clave_i), texto)
            if cat in COLOR_INSTR:
                fondo, tinta = COLOR_INSTR[cat]
                ci.fill = _relleno(fondo)
                ci.font = _f(10, cat != 'ok', tinta)
        if instrumentos:
            poner('pend', e.get('instrumentos_pendientes')).font = _f(10, True, AZUL)

    ultima = fila0 + max(n, 1)
    letra_fin = get_column_letter(total_cols + 1)
    col_ima, col_clas, col_prio, col_debil = L['ima'], L['clas'], L['prio'], L['debil']
    if n:
        tabla = Table(displayName='TablaPriorizacion', ref=f'B{fila0}:{letra_fin}{ultima}')
        tabla.tableStyleInfo = TableStyleInfo(name='TableStyleLight1', showRowStripes=True)
        m.add_table(tabla)
        rango = lambda k: f'{L[k]}{fila0 + 1}:{L[k]}{ultima}'
        for k, _ in componentes:
            pct, niv = col_comp[k]
            _reglas_porcentaje(m, f'{pct}{fila0 + 1}:{pct}{ultima}', f'{pct}{fila0 + 1}', ub, um)
            _reglas_nivel(m, f'{niv}{fila0 + 1}:{niv}{ultima}')
        _reglas_nivel(m, rango('clas'))
        m.conditional_formatting.add(rango('ima'), DataBarRule(start_type='num', start_value=0, end_type='num', end_value=1, color='4F81BD', showValue=True))
        for texto, fondo, tinta in (('Alta', BAJO, BAJO_TXT), ('Media', MEDIO, MEDIO_TXT), ('Baja', ALTO, ALTO_TXT)):
            m.conditional_formatting.add(rango('prio'), CellIsRule(operator='equal', formula=[f'"{texto}"'], fill=_relleno(fondo), font=Font(color=tinta, bold=True)))
        _reglas_porcentaje(m, rango('ant'), f"{L['ant']}{fila0 + 1}", ub, um)
        _reglas_variacion(m, rango('var'), f"{L['var']}{fila0 + 1}")
        _reglas_tendencia(m, rango('tend'))
        if instrumentos:
            rango_pend = rango('pend')
            m.conditional_formatting.add(rango_pend, CellIsRule(operator='greaterThanOrEqual', formula=['4'], fill=_relleno(BAJO), font=Font(color=BAJO_TXT, bold=True)))
            m.conditional_formatting.add(rango_pend, CellIsRule(operator='between', formula=['1', '3'], fill=_relleno(MEDIO), font=Font(color=MEDIO_TXT, bold=True)))
            m.conditional_formatting.add(rango_pend, CellIsRule(operator='equal', formula=['0'], fill=_relleno(ALTO), font=Font(color=ALTO_TXT, bold=True)))
        m.conditional_formatting.add(rango('conv'), CellIsRule(operator='equal', formula=['"Sin registro"'], font=Font(color=GRIS, italic=True)))
        m.conditional_formatting.add(rango('ev_ok'), CellIsRule(operator='greaterThan', formula=['0'], font=Font(color=ALTO_TXT, bold=True)))
        m.conditional_formatting.add(rango('ev_no'), CellIsRule(operator='greaterThan', formula=['0'], fill=_relleno(BAJO), font=Font(color=BAJO_TXT, bold=True)))
        for texto, fondo, tinta in (('Terminada', ALTO, ALTO_TXT), ('En curso', MEDIO, MEDIO_TXT), ('Sin iniciar', BAJO, BAJO_TXT)):
            m.conditional_formatting.add(rango('ev_estado'), CellIsRule(operator='equal', formula=[f'"{texto}"'], fill=_relleno(fondo), font=Font(color=tinta, bold=True)))
        m.conditional_formatting.add(rango('solic'), CellIsRule(operator='equal', formula=['"Ninguna"'], font=Font(color=GRIS, italic=True)))
    for clave, _, _, ancho in columnas:
        m.column_dimensions[L[clave]].width = ancho
    m.column_dimensions['A'].width = 2
    m.freeze_panes = f'D{fila0 + 1}'
    m.sheet_properties.tabColor = AZUL

    ref = lambda letra: f"'Matriz de priorización'!${letra}${fila0 + 1}:${letra}${ultima}"
    R_IMA, R_CLAS, R_SECT, R_NAT, R_ENT = ref(col_ima), ref(col_clas), ref(L['sector']), ref(L['naturaleza']), ref(L['entidad'])

    # ------------------------------------------- Resultados por subcomponente
    con_detalle = [e for e in ordenadas if e.get('subcomponentes') or e.get('preguntas')]
    sc = hoja_sub
    ns = len(lista_sub)
    _titulo(sc, 'Resultados por subcomponente',
            'Promedio de las preguntas de cada subcomponente del MGDA · Diagnósticos hechos con el cuestionario vigente', 3 + ns)
    sc['B5'] = 'Mismo orden de la matriz de priorización. Sí = 1; Parcialmente = 0,5; No = 0; N/A no se cuenta.'
    sc['B5'].font = _f(9, italic=True, color=GRIS)
    _bandas(sc, 6, [(2, 4, 'Entidad', AZUL, 'left')])
    for c0, titulo in ((2, 'Prioridad'), (3, 'Entidad'), (4, 'Sector')):
        _encabezado(sc.cell(row=7, column=c0, value=titulo))
    col_sub = {}
    j = 5
    for k, (cc, cn, subs) in enumerate(estructura):
        color = AZUL_MEDIO if k % 2 == 0 else AZUL
        _bandas(sc, 6, [(j, j + len(subs) - 1, cn, color, 'center')])
        for sn, _ in subs:
            _encabezado(sc.cell(row=7, column=j, value=sn), color)
            col_sub[(cc, sn)] = get_column_letter(j)
            sc.column_dimensions[get_column_letter(j)].width = 14
            j += 1
    sc.row_dimensions[6].height = 22
    sc.row_dimensions[7].height = 76
    filas_sub = [e for e in con_detalle if e.get('subcomponentes')]
    for i, e in enumerate(filas_sub):
        r = 8 + i
        sc.cell(row=r, column=2, value=puesto[id(e)])
        _seguro(sc.cell(row=r, column=3, value=e['nombre']))
        _seguro(sc.cell(row=r, column=4, value=_normalizar_texto(e.get('sector')) or 'Sin sector'))
        for (cc, cn, sn) in lista_sub:
            v = e['subcomponentes'].get((cc, sn))
            c = sc[f'{col_sub[(cc, sn)]}{r}']
            c.value = round(v, 4) if v is not None else None
            c.number_format = '0.0%'
        _celdas(sc, r, 2, 4 + ns, izquierda=(3, 4), ajustar=(3, 4))
        sc.cell(row=r, column=3).font = _f(10, True, AZUL)
    ult_sub = 7 + max(len(filas_sub), 1)
    fila_prom_sub = ult_sub + 1
    fin_sub = get_column_letter(4 + ns)
    if filas_sub:
        sc.cell(row=fila_prom_sub, column=3, value='Promedio de todas las entidades' if solo else 'Promedio de las entidades')
        for (cc, cn, sn) in lista_sub:
            letra = col_sub[(cc, sn)]
            c = sc[f'{letra}{fila_prom_sub}']
            if solo:
                v = referencia['subcomponentes'].get((cc, sn))
                c.value = round(v, 4) if v is not None else None
            else:
                c.value = f'=IFERROR(AVERAGE({letra}8:{letra}{ult_sub}),"")'
            c.number_format = '0.0%'
        _celdas(sc, fila_prom_sub, 2, 4 + ns, negrita=True, fondo=FONDO, izquierda=(3,))
        if ns:
            _reglas_porcentaje(sc, f'E8:{fin_sub}{fila_prom_sub}', 'E8', ub, um)
            sc.auto_filter.ref = f'B7:{fin_sub}{ult_sub}'
    else:
        sc.cell(row=8, column=3, value='No hay diagnósticos con el cuestionario vigente.').font = _f(10, italic=True, color=GRIS)
    sc.column_dimensions['A'].width = 2
    sc.column_dimensions['B'].width = 10
    sc.column_dimensions['C'].width = 42
    sc.column_dimensions['D'].width = 22
    sc.freeze_panes = 'D8'
    sc.sheet_properties.tabColor = AZUL_MEDIO

    # ------------------------------------------------- Respuestas por pregunta
    pp = hoja_preg
    npg = len(lista_preg)
    _titulo(pp, 'Respuestas por pregunta',
            'Respuesta de cada entidad a cada pregunta · Diagnósticos hechos con el cuestionario vigente', 3 + npg)
    pp['B5'] = 'Sí = 1; Parcial = 0,5; No = 0; N/A: no aplica (no se cuenta); celda vacía: sin respuesta. El tema de cada pregunta está en el encabezado.'
    pp['B5'].font = _f(9, italic=True, color=GRIS)
    pp.merge_cells('B6:D7')
    for rr in (6, 7):
        for cc_ in (2, 3, 4):
            _encabezado(pp.cell(row=rr, column=cc_), AZUL)
    pp['B6'] = 'Entidad'
    pp['B6'].alignment = Alignment(horizontal='left', vertical='bottom', indent=1)
    for c0, titulo in ((2, 'Prioridad'), (3, 'Entidad'), (4, 'Sector')):
        _encabezado(pp.cell(row=8, column=c0, value=titulo))
    col_preg = {}
    j = 5
    for k, (cc, cn, subs) in enumerate(estructura):
        color = AZUL_MEDIO if k % 2 == 0 else AZUL
        pregs = [x for _, ps in subs for x in ps]
        _bandas(pp, 6, [(j, j + len(pregs) - 1, cn, color, 'center')])
        for np_, tema in pregs:
            letra = get_column_letter(j)
            t = pp.cell(row=7, column=j, value=tema)
            t.font = _f(8, color='1F2937')
            t.fill = _relleno(FONDO)
            t.border = CAJA
            t.alignment = Alignment(textRotation=90, horizontal='center', vertical='bottom', wrap_text=True)
            _encabezado(pp.cell(row=8, column=j, value=f'P{np_}'), color)
            col_preg[np_] = letra
            pp.column_dimensions[letra].width = 7
            j += 1
    pp.row_dimensions[6].height = 22
    pp.row_dimensions[7].height = 128
    filas_preg = [e for e in con_detalle if e.get('preguntas')]
    for i, e in enumerate(filas_preg):
        r = 9 + i
        pp.cell(row=r, column=2, value=puesto[id(e)])
        _seguro(pp.cell(row=r, column=3, value=e['nombre']))
        _seguro(pp.cell(row=r, column=4, value=_normalizar_texto(e.get('sector')) or 'Sin sector'))
        for (_, _, _, np_, _) in lista_preg:
            v = e['preguntas'].get(np_)
            c = pp[f'{col_preg[np_]}{r}']
            c.value = v
            if isinstance(v, (int, float)):
                c.number_format = FORMATO_RESPUESTA
        _celdas(pp, r, 2, 4 + npg, izquierda=(3, 4))
        pp.cell(row=r, column=3).font = _f(10, True, AZUL)
    ult_preg = 8 + max(len(filas_preg), 1)
    fila_prom_preg = ult_preg + 1
    if filas_preg and npg:
        pp.cell(row=fila_prom_preg, column=3, value='Cumplimiento promedio de todas las entidades' if solo else 'Cumplimiento promedio')
        for (_, _, _, np_, _) in lista_preg:
            letra = col_preg[np_]
            c = pp[f'{letra}{fila_prom_preg}']
            if solo:
                v = referencia['preguntas'].get(np_)
                c.value = round(v, 4) if v is not None else None
            else:
                c.value = f'=IFERROR(AVERAGE({letra}9:{letra}{ult_preg}),"")'
            c.number_format = '0%'
        _celdas(pp, fila_prom_preg, 2, 4 + npg, negrita=True, fondo=FONDO, izquierda=(3,))
        fin = get_column_letter(4 + npg)
        _reglas_respuesta(pp, f'E9:{fin}{ult_preg}', 'E9')
        _reglas_porcentaje(pp, f'E{fila_prom_preg}:{fin}{fila_prom_preg}', f'E{fila_prom_preg}', ub, um)
        pp.auto_filter.ref = f'B8:{fin}{ult_preg}'
    else:
        pp.cell(row=9, column=3, value='No hay diagnósticos con el cuestionario vigente.').font = _f(10, italic=True, color=GRIS)
    pp.column_dimensions['A'].width = 2
    pp.column_dimensions['B'].width = 10
    pp.column_dimensions['C'].width = 42
    pp.column_dimensions['D'].width = 22
    pp.freeze_panes = 'D9'
    pp.sheet_properties.tabColor = AZUL_MEDIO

    # ----------------------------------------------- Cumplimiento por pregunta
    if not solo:
        cu = hoja_cumpl
        _titulo(cu, 'Cumplimiento por pregunta',
                'Respuestas de las entidades a cada pregunta y cumplimiento promedio · Cuestionario vigente', 10)
        cu['B5'] = 'Ordene o filtre la tabla para ver los temas con menor cumplimiento. Sí = 1; Parcialmente = 0,5; No = 0; N/A no se cuenta.'
        cu['B5'].font = _f(9, italic=True, color=GRIS)
        enc = ['N.º', 'Componente', 'Subcomponente', 'Tema', 'Sí', 'Parcial', 'No', 'N/A', 'Cumplimiento promedio', 'Clasificación']
        for jj, h in enumerate(enc, start=2):
            _encabezado(cu.cell(row=6, column=jj, value=h))
        cu.row_dimensions[6].height = 36
        hp = "'Respuestas por pregunta'"
        for i, (cc, cn, sn, np_, tema) in enumerate(lista_preg):
            r = 7 + i
            letra = col_preg[np_]
            rng = f'{hp}!${letra}$9:${letra}${ult_preg}'
            cu.cell(row=r, column=2, value=np_)
            cu.cell(row=r, column=3, value=cn)
            cu.cell(row=r, column=4, value=sn)
            cu.cell(row=r, column=5, value=tema)
            cu.cell(row=r, column=6, value=f'=COUNTIF({rng},1)')
            cu.cell(row=r, column=7, value=f'=COUNTIF({rng},0.5)')
            cu.cell(row=r, column=8, value=f'=COUNTIF({rng},0)')
            cu.cell(row=r, column=9, value=f'=COUNTIF({rng},"N/A")')
            c = cu.cell(row=r, column=10, value=f'=IFERROR(AVERAGE({rng}),"")')
            c.number_format = '0.0%'
            cu.cell(row=r, column=11, value=_nivel_formula(f'J{r}', ub, um))
            _celdas(cu, r, 2, 11, izquierda=(3, 4, 5), ajustar=(3, 4, 5))
        fin_cu = 6 + max(npg, 1)
        if npg:
            tabla_p = Table(displayName='TablaPreguntas', ref=f'B6:K{fin_cu}')
            tabla_p.tableStyleInfo = TableStyleInfo(name='TableStyleLight1', showRowStripes=True)
            cu.add_table(tabla_p)
            _reglas_porcentaje(cu, f'J7:J{fin_cu}', 'J7', ub, um)
            _reglas_nivel(cu, f'K7:K{fin_cu}')
            cu.conditional_formatting.add(f'H7:H{fin_cu}', DataBarRule(start_type='num', start_value=0, end_type='max', color=BAJO_TXT, showValue=True))
            cu.conditional_formatting.add(f'F7:F{fin_cu}', DataBarRule(start_type='num', start_value=0, end_type='max', color=ALTO_TXT, showValue=True))
        for letra, w in {'A': 2, 'B': 7, 'C': 24, 'D': 30, 'E': 52, 'F': 9, 'G': 9, 'H': 9, 'I': 9, 'J': 14, 'K': 14}.items():
            cu.column_dimensions[letra].width = w
        cu.freeze_panes = 'B7'
        cu.sheet_properties.tabColor = AZUL_MEDIO

    # --------------------------------------------------- Detalle de respuestas
    dt = hoja_det
    enc = ['Prioridad', 'Entidad', 'NIT', 'Sector', 'Componente', 'Subcomponente', 'N.º', 'Tema', 'Pregunta', 'Respuesta',
           'Puntaje', 'Información complementaria', 'Evidencia', 'Revisión de la evidencia', 'Fecha de revisión']
    _titulo(dt, 'Detalle de respuestas',
            'Respuesta, información complementaria y evidencia de cada entidad en cada pregunta · Cuestionario vigente', len(enc))
    dt['B5'] = ('Filtre por entidad para ver su diagnóstico completo o por pregunta para comparar a las entidades. '
                'Los enlaces de evidencia se abren con un clic; la revisión es la que registra el equipo del Consejo en la ficha del diagnóstico.')
    dt['B5'].font = _f(9, italic=True, color=GRIS)
    for jj, h in enumerate(enc, start=2):
        _encabezado(dt.cell(row=6, column=jj, value=h))
    dt.row_dimensions[6].height = 34
    filas_det = [e for e in con_detalle if e.get('detalle')]
    vinculo = _f(10, color='1D4ED8')
    vinculo.underline = 'single'
    r = 7
    for e in filas_det:
        sector_e = _normalizar_texto(e.get('sector')) or 'Sin sector'
        for (cc, cn, sn, np_, tema) in lista_preg:
            d = e['detalle'].get(np_) or {}
            punt = (e.get('preguntas') or {}).get(np_)
            fecha_rev = d.get('fecha_revision')
            valores = [puesto[id(e)], e['nombre'], e.get('nit') or '', sector_e, cn, sn, np_, tema, textos.get(np_, ''),
                       d.get('respuesta') or '', punt, d.get('complemento') or '', d.get('evidencia') or '',
                       d.get('revision') or '', fecha_rev.replace(tzinfo=None) if fecha_rev else None]
            for jj, v in enumerate(valores, start=2):
                c = dt.cell(row=r, column=jj, value=v)
                if jj in (3, 4, 5, 13, 14):
                    _seguro(c)
            dt.cell(row=r, column=12).number_format = '0.0'
            dt.cell(row=r, column=16).number_format = 'dd/mm/yyyy'
            _celdas(dt, r, 2, 16, izquierda=(3, 5, 6, 7, 9, 10, 13, 14), ajustar=(3, 5, 6, 7, 9, 10, 11, 13, 14))
            enlace = (d.get('evidencia') or '').split('\n')[0].strip()
            if enlace.lower().startswith(('http://', 'https://')):
                ce = dt.cell(row=r, column=14)
                ce.hyperlink = enlace
                ce.font = vinculo
            r += 1
    fin_det = max(r - 1, 7)
    if filas_det:
        tabla_d = Table(displayName='TablaDetalle', ref=f'B6:P{fin_det}')
        tabla_d.tableStyleInfo = TableStyleInfo(name='TableStyleLight1', showRowStripes=True)
        dt.add_table(tabla_d)
        for cond, fondo, tinta in (('AND(ISNUMBER($L7),$L7=1)', ALTO, ALTO_TXT), ('AND(ISNUMBER($L7),$L7=0.5)', MEDIO, MEDIO_TXT),
                                   ('AND(ISNUMBER($L7),$L7=0)', BAJO, BAJO_TXT), ('$L7="N/A"', GRIS_NA, GRIS)):
            dt.conditional_formatting.add(f'K7:L{fin_det}', FormulaRule(formula=[cond], fill=_relleno(fondo), font=Font(color=tinta, bold=True)))
        for texto, fondo, tinta in (('Aprobada', ALTO, ALTO_TXT), ('No aprobada', BAJO, BAJO_TXT), ('Sin revisar', MEDIO, MEDIO_TXT)):
            dt.conditional_formatting.add(f'O7:O{fin_det}', CellIsRule(operator='equal', formula=[f'"{texto}"'], fill=_relleno(fondo), font=Font(color=tinta, bold=True)))
    else:
        dt.cell(row=7, column=3, value='No hay diagnósticos con el cuestionario vigente.').font = _f(10, italic=True, color=GRIS)
    for jj, w in enumerate([9, 34, 13, 20, 20, 24, 6, 30, 52, 17, 9, 44, 40, 14, 12], start=2):
        dt.column_dimensions[get_column_letter(jj)].width = w
    dt.column_dimensions['A'].width = 2
    dt.freeze_panes = 'D7'
    dt.sheet_properties.tabColor = AZUL_MEDIO

    # -------------------------------------------------- Comparativo por vigencia
    cv = hoja_vig
    anios = sorted({a for e in ordenadas for a in (e.get('vigencias') or {})} | set((referencia or {}).get('vigencias') or {}))
    filas_v = [e for e in ordenadas if e.get('vigencias')]
    na = len(anios)
    _titulo(cv, 'Comparativo por vigencia',
            ('Nivel de madurez de la entidad por año frente al promedio de todas las entidades' if solo else
             'Nivel de madurez de cada entidad y de cada sector por año') + ' · Diagnósticos hechos con el cuestionario vigente', 5 + na)
    cv['B5'] = ('Para cada año se toma el diagnóstico más reciente de la entidad. Los diagnósticos del formulario anterior '
                'no se incluyen porque sus resultados no son comparables.')
    cv['B5'].font = _f(9, italic=True, color=GRIS)
    enc = ['Prioridad', 'Entidad', 'Sector'] + [str(a) for a in anios] + ['Variación entre la primera y la última vigencia (puntos)', 'Tendencia']
    for jj, h in enumerate(enc, start=2):
        _encabezado(cv.cell(row=6, column=jj, value=h))
    cv.row_dimensions[6].height = 48
    col_anio = {a: get_column_letter(5 + k) for k, a in enumerate(anios)}
    c_var, c_tend = 5 + na, 6 + na
    l_var = get_column_letter(c_var)
    for i, e in enumerate(filas_v):
        r = 7 + i
        cv.cell(row=r, column=2, value=puesto[id(e)])
        _seguro(cv.cell(row=r, column=3, value=e['nombre']))
        _seguro(cv.cell(row=r, column=4, value=_normalizar_texto(e.get('sector')) or 'Sin sector'))
        vig = e['vigencias']
        for a in anios:
            if a in vig:
                c = cv[f'{col_anio[a]}{r}']
                c.value = round(vig[a] / 100, 4)
                c.number_format = '0.0%'
        con_valor = [a for a in anios if a in vig]
        if len(con_valor) >= 2:
            primero, ultimo = col_anio[con_valor[0]], col_anio[con_valor[-1]]
            cv.cell(row=r, column=c_var, value=f'=ROUND(({ultimo}{r}-{primero}{r})*100,1)').number_format = FORMATO_VARIACION
            cv.cell(row=r, column=c_tend, value=f'=IF({l_var}{r}>0,"Mejoró",IF({l_var}{r}<0,"Disminuyó","Se mantuvo"))')
        else:
            cv.cell(row=r, column=c_tend, value='Una sola vigencia')
        _celdas(cv, r, 2, c_tend, izquierda=(3, 4), ajustar=(3, 4))
        cv.cell(row=r, column=3).font = _f(10, True, AZUL)
    ult_v = 6 + max(len(filas_v), 1)
    if filas_v:
        for fila_res, etiqueta, plantilla, formato, fijo in (
                (ult_v + 1, 'Promedio de las entidades diagnosticadas', 'IFERROR(AVERAGE({l}7:{l}{u}),"")', '0.0%', 'vigencias'),
                (ult_v + 2, 'Entidades diagnosticadas', 'COUNT({l}7:{l}{u})', '0', 'vigencias_n')):
            cv.cell(row=fila_res, column=3, value=etiqueta)
            for a in anios:
                l = col_anio[a]
                c = cv[f'{l}{fila_res}']
                if solo:
                    v = referencia[fijo].get(a)
                    c.value = (round(v, 4) if fijo == 'vigencias' else v) if v is not None else None
                else:
                    c.value = '=' + plantilla.format(l=l, u=ult_v)
                c.number_format = formato
            _celdas(cv, fila_res, 2, c_tend, negrita=True, fondo=FONDO, izquierda=(3,))
        if na:
            fin = get_column_letter(4 + na)
            _reglas_porcentaje(cv, f'E7:{fin}{ult_v + 1}', 'E7', ub, um)
        _reglas_variacion(cv, f'{l_var}7:{l_var}{ult_v}', f'{l_var}7')
        _reglas_tendencia(cv, f'{get_column_letter(c_tend)}7:{get_column_letter(c_tend)}{ult_v}')
        if na >= 2:
            g4 = LineChart()
            if solo:
                g4.series.append(Series(Reference(cv, min_col=5, max_col=4 + na, min_row=7), title=ordenadas[0]['nombre'][:80]))
            g4.add_data(Reference(cv, min_col=5, max_col=4 + na, min_row=ult_v + 1), from_rows=True, titles_from_data=False)
            g4.set_categories(Reference(cv, min_col=5, max_col=4 + na, min_row=6))
            g4.legend = None
            g4.y_axis.number_format = '0%'
            g4.y_axis.scaling.min = 0
            g4.y_axis.scaling.max = 1
            g4.y_axis.delete = False
            g4.x_axis.delete = False
            for k_s, color_s in enumerate((AZUL_MEDIO, DORADO) if solo else (AZUL_MEDIO,)):
                g4.series[k_s].graphicalProperties.line.solidFill = color_s
                g4.series[k_s].graphicalProperties.line.width = 28575
            if solo:
                from openpyxl.chart.series import SeriesLabel
                g4.series[1].tx = SeriesLabel(v='Promedio de todas las entidades')
                g4.legend = Legend()
                g4.legend.position = 'b'
            g4.dataLabels = _etiquetas('0.0%')
            g4.dataLabels.position = 't'
            g4.height, g4.width = 7.5, 16
            _pulir_grafico(g4, 'Nivel de madurez de la entidad frente al promedio' if solo else 'Nivel de madurez promedio por vigencia')
            cv.add_chart(g4, f'C{ult_v + 6}')
        if not solo:
            # Promedio por sector en cada vigencia
            bs = ult_v + 5 + (19 if na >= 2 else 0)
            cv.cell(row=bs, column=3, value='Promedio por sector en cada vigencia').font = _f(13, True, AZUL)
            cv.cell(row=bs + 1, column=3, value='Promedio del nivel de madurez de las entidades de cada sector diagnosticadas en el año.').font = _f(9, italic=True, color=GRIS)
            enc_s = ['Sector', 'Entidades'] + [str(a) for a in anios] + ['Variación entre la primera y la última vigencia (puntos)', 'Tendencia']
            for jj, h in enumerate(enc_s, start=3):
                _encabezado(cv.cell(row=bs + 2, column=jj, value=h))
            cv.row_dimensions[bs + 2].height = 48
            sectores_v = sorted({_normalizar_texto(e.get('sector')) or 'Sin sector' for e in filas_v})
            rango_sector = f'$D$7:$D${ult_v}'
            for i, sec in enumerate(sectores_v):
                r = bs + 3 + i
                _seguro(cv.cell(row=r, column=3, value=sec))
                cv.cell(row=r, column=4, value=f'=COUNTIF({rango_sector},$C{r})')
                for a in anios:
                    l = col_anio[a]
                    c = cv[f'{l}{r}']
                    c.value = f'=IFERROR(AVERAGEIFS({l}$7:{l}${ult_v},{rango_sector},$C{r}),"")'
                    c.number_format = '0.0%'
                con_dato = [a for a in anios if any(a in (e.get('vigencias') or {}) for e in filas_v
                                                      if (_normalizar_texto(e.get('sector')) or 'Sin sector') == sec)]
                if len(con_dato) >= 2:
                    primero, ultimo = col_anio[con_dato[0]], col_anio[con_dato[-1]]
                    cv.cell(row=r, column=c_var, value=f'=ROUND(({ultimo}{r}-{primero}{r})*100,1)').number_format = FORMATO_VARIACION
                    cv.cell(row=r, column=c_tend, value=f'=IF({l_var}{r}>0,"Mejoró",IF({l_var}{r}<0,"Disminuyó","Se mantuvo"))')
                else:
                    cv.cell(row=r, column=c_tend, value='Una sola vigencia')
                _celdas(cv, r, 3, c_tend, izquierda=(3,), ajustar=(3,))
                cv.cell(row=r, column=3).font = _f(10, True, AZUL)
            fin_s = bs + 2 + len(sectores_v)
            if na and sectores_v:
                _reglas_porcentaje(cv, f'E{bs + 3}:{get_column_letter(4 + na)}{fin_s}', f'E{bs + 3}', ub, um)
                _reglas_variacion(cv, f'{l_var}{bs + 3}:{l_var}{fin_s}', f'{l_var}{bs + 3}')
                _reglas_tendencia(cv, f'{get_column_letter(c_tend)}{bs + 3}:{get_column_letter(c_tend)}{fin_s}')
    else:
        cv.cell(row=7, column=3, value='No hay diagnósticos con el cuestionario vigente.').font = _f(10, italic=True, color=GRIS)
    for letra, w in {'A': 2, 'B': 10, 'C': 42, 'D': 24}.items():
        cv.column_dimensions[letra].width = w
    for a in anios:
        cv.column_dimensions[col_anio[a]].width = 11
    cv.column_dimensions[l_var].width = 20
    cv.column_dimensions[get_column_letter(c_tend)].width = 18
    cv.freeze_panes = 'D7'
    cv.sheet_properties.tabColor = AZUL_MEDIO

    if not solo:
        # ----------------------------------------------------------------- Resumen
        s = resumen
        _titulo(s, 'Resumen de la priorización',
                f'Diagnóstico Territorial Archivístico · {n} entidades diagnosticadas · Generado el {hoy:%d/%m/%Y %H:%M}', 10)
        kpis = [
            ('Entidades diagnosticadas', f'=COUNTA({R_ENT})', '0'),
            ('Nivel de madurez promedio', f'=IFERROR(AVERAGE({R_IMA}),0)', '0.0%'),
            ('Prioridad alta (nivel bajo)', f'=COUNTIF({R_CLAS},"Bajo")', '0'),
            ('Nivel medio', f'=COUNTIF({R_CLAS},"Medio")', '0'),
            ('Nivel alto', f'=COUNTIF({R_CLAS},"Alto")', '0'),
        ]
        colores_kpi = [AZUL, AZUL_MEDIO, BAJO_FUERTE, MEDIO_FUERTE, ALTO_FUERTE]
        for i, (etq, formula, fmt) in enumerate(kpis):
            c0 = 2 + i * 2
            s.merge_cells(start_row=6, start_column=c0, end_row=6, end_column=c0 + 1)
            s.merge_cells(start_row=7, start_column=c0, end_row=7, end_column=c0 + 1)
            v = s.cell(row=6, column=c0, value=formula)
            v.number_format = fmt
            v.font = _f(22, True, 'FFFFFF')
            v.alignment = Alignment(horizontal='center', vertical='center')
            t = s.cell(row=7, column=c0, value=etq)
            t.font = _f(9, True, 'FFFFFF')
            t.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            for rr in (6, 7):
                for cc in (c0, c0 + 1):
                    s.cell(row=rr, column=cc).fill = _relleno(colores_kpi[i])
        s.row_dimensions[6].height = 40
        s.row_dimensions[7].height = 30

        # Resultado por componente
        s['B10'] = 'Resultado por componente'
        s['B10'].font = _f(13, True, AZUL)
        for jj, h in enumerate(['Componente', 'Promedio', 'Clasificación', 'Entidades en nivel bajo', '% en nivel bajo'], start=2):
            _encabezado(s.cell(row=11, column=jj, value=h))
        for i, (clave, nombre) in enumerate(componentes):
            r = 12 + i
            pct = col_comp[clave][0]
            s.cell(row=r, column=2, value=nombre)
            c = s.cell(row=r, column=3, value=f'=IFERROR(AVERAGE({ref(pct)}),"")')
            c.number_format = '0.0%'
            s.cell(row=r, column=4, value=_nivel_formula(f'C{r}', ub, um))
            s.cell(row=r, column=5, value=f'=COUNTIFS({ref(pct)},"<="&{ub})')
            p = s.cell(row=r, column=6, value=f'=IFERROR(E{r}/COUNT({ref(pct)}),0)')
            p.number_format = '0.0%'
        fin_comp = 11 + nc
        tr = fin_comp + 1
        s.cell(row=tr, column=2, value='Nivel de madurez')
        c = s.cell(row=tr, column=3, value=f'=IFERROR(AVERAGE({R_IMA}),"")')
        c.number_format = '0.0%'
        s.cell(row=tr, column=4, value=_nivel_formula(f'C{tr}', ub, um))
        s.cell(row=tr, column=5, value=f'=COUNTIF({R_CLAS},"Bajo")')
        p = s.cell(row=tr, column=6, value=f'=IFERROR(E{tr}/COUNTA({R_ENT}),0)')
        p.number_format = '0.0%'
        for r in range(12, tr + 1):
            for jj in range(2, 7):
                cel = s.cell(row=r, column=jj)
                cel.border = CAJA
                cel.font = _f(10, r == tr)
                cel.alignment = Alignment(horizontal='left' if jj == 2 else 'center', vertical='center')
                if r == tr:
                    cel.fill = _relleno(FONDO)
        _reglas_nivel(s, f'D12:D{tr}')
        _reglas_porcentaje(s, f'C12:C{tr}', 'C12', ub, um)

        # Distribución por clasificación
        s['H10'] = 'Distribución por nivel de madurez'
        s['H10'].font = _f(13, True, AZUL)
        for jj, h in enumerate(['Nivel', 'Rango', 'Entidades', '%'], start=8):
            _encabezado(s.cell(row=11, column=jj, value=h))
        rangos = [('Bajo', f'0 – {umbral_bajo} %'), ('Medio', f'más de {umbral_bajo} – {umbral_medio} %'), ('Alto', f'más de {umbral_medio} – 100 %')]
        for i, (niv, rango_txt) in enumerate(rangos):
            r = 12 + i
            s.cell(row=r, column=8, value=niv)
            s.cell(row=r, column=9, value=rango_txt)
            s.cell(row=r, column=10, value=f'=COUNTIF({R_CLAS},"{niv}")')
            p = s.cell(row=r, column=11, value=f'=IFERROR(J{r}/SUM($J$12:$J$14),0)')
            p.number_format = '0.0%'
            for jj in range(8, 12):
                s.cell(row=r, column=jj).border = CAJA
                s.cell(row=r, column=jj).font = _f(10)
                s.cell(row=r, column=jj).alignment = Alignment(horizontal='center')
        _reglas_nivel(s, 'H12:H14')

        # Entidades con prioridad (las 10 primeras de la matriz)
        top = min(10, n)
        base_top = tr + 3
        s.cell(row=base_top, column=2, value='Entidades que requieren atención prioritaria')
        s.cell(row=base_top, column=2).font = _f(13, True, AZUL)
        s.cell(row=base_top + 1, column=2, value='Las diez entidades con menor nivel de madurez, tomadas de la matriz.').font = _f(9, italic=True, color=GRIS)
        enc = ['Prioridad', 'Entidad', 'Sector', 'Nivel de madurez', 'Clasificación', 'Componente más débil']
        for jj, h in enumerate(enc, start=2):
            _encabezado(s.cell(row=base_top + 2, column=jj, value=h))
        hoja = "'Matriz de priorización'"
        for i in range(top):
            r = base_top + 3 + i
            fm = fila0 + 1 + i
            vals = [f'={hoja}!{L["prioridad"]}{fm}', f'={hoja}!{L["entidad"]}{fm}', f'={hoja}!{L["sector"]}{fm}',
                    f'={hoja}!{col_ima}{fm}', f'={hoja}!{col_clas}{fm}', f'={hoja}!{col_debil}{fm}']
            for jj, v in enumerate(vals, start=2):
                cel = s.cell(row=r, column=jj, value=v)
                cel.border = CAJA
                cel.font = _f(10, jj == 3, AZUL if jj == 3 else '1F2937')
                cel.alignment = Alignment(horizontal='left' if jj in (3, 4, 7) else 'center', vertical='center', wrap_text=jj == 3)
            s.cell(row=r, column=5).number_format = '0.0%'
        if top:
            _reglas_nivel(s, f'F{base_top + 3}:F{base_top + 2 + top}')

        for letra, w in {'A': 2, 'B': 30, 'C': 44, 'D': 26, 'E': 16, 'F': 16, 'G': 30, 'H': 12, 'I': 18, 'J': 12, 'K': 10, 'L': 4}.items():
            s.column_dimensions[letra].width = w

        # Gráficos del resumen
        g1 = BarChart()
        g1.type = 'bar'
        g1.style = 10
        g1.title = 'Promedio por componente'
        g1.roundedCorners = False
        g1.y_axis.title = None
        g1.y_axis.number_format = '0%'
        g1.y_axis.scaling.min = 0
        g1.y_axis.scaling.max = 1
        g1.y_axis.majorGridlines = None
        g1.add_data(Reference(s, min_col=3, min_row=11, max_row=fin_comp), titles_from_data=True)
        g1.set_categories(Reference(s, min_col=2, min_row=12, max_row=fin_comp))
        g1.legend = None
        g1.x_axis.delete = False
        g1.x_axis.scaling.orientation = 'maxMin'
        g1.y_axis.delete = True
        g1.y_axis.scaling.max = 1.1
        g1.gapWidth = 70
        g1.series[0].graphicalProperties.solidFill = AZUL_MEDIO
        g1.dataLabels = _etiquetas('0.0%')
        g1.height, g1.width = 7.5, 15
        _pulir_grafico(g1, 'Promedio por componente')
        fila_graficos = base_top + 5 + top
        s.add_chart(g1, f'B{fila_graficos}')

        g2 = DoughnutChart()
        g2.roundedCorners = False
        g2.title = 'Entidades por nivel de madurez'
        g2.add_data(Reference(s, min_col=10, min_row=11, max_row=14), titles_from_data=True)
        g2.set_categories(Reference(s, min_col=8, min_row=12, max_row=14))
        for idx, color in enumerate((BAJO_FUERTE, MEDIO_FUERTE, ALTO_FUERTE)):
            pt = DataPoint(idx=idx)
            pt.graphicalProperties.solidFill = color
            g2.series[0].dPt.append(pt)
        g2.dataLabels = _etiquetas()
        g2.holeSize = 55
        g2.height, g2.width = 7.5, 11
        _pulir_grafico(g2, 'Entidades por nivel de madurez')
        s.add_chart(g2, f'E{fila_graficos}')

        # Preguntas con menor cumplimiento (cuestionario vigente)
        promedios = []
        for (cc, cn, sn, np_, tema) in lista_preg:
            valores = [e['preguntas'].get(np_) for e in filas_preg]
            num = [v for v in valores if isinstance(v, (int, float))]
            if num:
                promedios.append((sum(num) / len(num), np_, tema, cn, sum(1 for v in num if v == 0), len(num)))
        promedios.sort(key=lambda x: (x[0], x[1]))
        if promedios:
            bp = fila_graficos + 17
            s.cell(row=bp, column=2, value='Preguntas con menor cumplimiento').font = _f(13, True, AZUL)
            s.cell(row=bp + 1, column=2, value=('Las diez preguntas con menor cumplimiento promedio entre las entidades diagnosticadas '
                                                'con el cuestionario vigente. Todas las preguntas están en la hoja «Cumplimiento por pregunta».')).font = _f(9, italic=True, color=GRIS)
            enc = ['Pregunta', 'Tema', 'Componente', 'Cumplimiento promedio', 'Clasificación', 'Entidades que respondieron No']
            for jj, h in enumerate(enc, start=2):
                _encabezado(s.cell(row=bp + 2, column=jj, value=h))
            s.row_dimensions[bp + 2].height = 30
            for i, (prom, np_, tema, cn, n_no, _) in enumerate(promedios[:10]):
                r = bp + 3 + i
                s.cell(row=r, column=2, value=f'P{np_}')
                s.cell(row=r, column=3, value=tema)
                s.cell(row=r, column=4, value=cn)
                s.cell(row=r, column=5, value=round(prom, 4)).number_format = '0.0%'
                s.cell(row=r, column=6, value=_nivel_formula(f'E{r}', ub, um))
                s.cell(row=r, column=7, value=n_no)
                _celdas(s, r, 2, 7, izquierda=(3, 4), ajustar=(3, 4))
            fin_p = bp + 2 + min(10, len(promedios))
            _reglas_porcentaje(s, f'E{bp + 3}:E{fin_p}', f'E{bp + 3}', ub, um)
            _reglas_nivel(s, f'F{bp + 3}:F{fin_p}')
        s.sheet_properties.tabColor = DORADO

    # -------------------------------------------------------- Ficha por entidad
    f = ficha
    if solo:
        _titulo(f, 'Ficha de la entidad', f'Resultados de la entidad frente al promedio de las {referencia["total"]} entidades diagnosticadas · '
                                         f'Generada el {hoy:%d/%m/%Y %H:%M}', 6)
    else:
        _titulo(f, 'Ficha por entidad', 'Elija una entidad en la celda amarilla: los resultados y el gráfico se actualizan solos.', 6)
    f['B6'] = 'Entidad'
    f['B6'].font = _f(11, True, AZUL)
    f.merge_cells('C6:G6')
    f['C6'] = ordenadas[0]['nombre'] if n else ''
    _seguro(f['C6'])
    if not solo:
        f['C6'].fill = _relleno('FFF7D6')
    f['C6'].font = _f(12, True, AZUL)
    f['C6'].border = Border(bottom=Side(style='medium', color=DORADO))
    rango_ent = f"'Matriz de priorización'!${L['entidad']}${fila0 + 1}:${L['entidad']}${ultima}"
    if n and not solo:
        dv = DataValidation(type='list', formula1=f'={rango_ent}', allow_blank=False)
        dv.error, dv.errorTitle = 'Elija una entidad de la lista.', 'Entidad no válida'
        dv.prompt, dv.promptTitle = 'Despliegue la lista y elija la entidad.', 'Ficha por entidad'
        f.add_data_validation(dv)
        dv.add('C6')
    fila_ent = f'MATCH($C$6,{rango_ent},0)'

    def dato(letra):
        """Valor de la matriz para la entidad elegida; vacío si la celda no tiene dato (INDEX devolvería 0)."""
        celda = f"INDEX('Matriz de priorización'!${letra}${fila0 + 1}:${letra}${ultima},{fila_ent})"
        return f'=IFERROR(IF({celda}="","",{celda}),"")'

    datos = [('NIT', L['nit'], None), ('Sector', L['sector'], None), ('Naturaleza jurídica', L['naturaleza'], None),
             ('Fecha del diagnóstico', L['fecha'], 'dd/mm/yyyy'),
             ('Prioridad en la matriz', L['prioridad'], f'0" de {referencia["total"]}"' if solo else '0'),
             ('Prioridad de atención', col_prio, None), ('Responsable de gestión documental', L['resp'], None)]
    entidad_unica = ordenadas[0] if (solo and n) else None
    textos_ficha = {}
    if entidad_unica:
        ct_ = entidad_unica.get('contacto') or {}
        textos_ficha = {L['sector']: _normalizar_texto(entidad_unica.get('sector')) or '', L['naturaleza']: entidad_unica.get('naturaleza') or '',
                        L['resp']: ct_.get('responsable') or '', L['solic']: entidad_unica.get('solicitudes') or '',
                        L['conv']: entidad_unica.get('convalidaciones') or ''}
    lineas_fila = {}
    for i, (etq, letra, fmt) in enumerate(datos):
        r = 8 + i
        etiqueta_ = f.cell(row=r, column=2, value=etq)
        etiqueta_.font = _f(10, True, GRIS)
        etiqueta_.alignment = Alignment(vertical='top', wrap_text=True)
        f.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c = f.cell(row=r, column=3, value=dato(letra))
        c.font = _f(10)
        c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=bool(entidad_unica))
        if fmt:
            c.number_format = fmt
        lineas_fila[r] = max(lineas_fila.get(r, 1), -(-len(textos_ficha.get(letra, '')) // 34) or 1)
    for texto, fondo, tinta in (('Alta', BAJO, BAJO_TXT), ('Media', MEDIO, MEDIO_TXT), ('Baja', ALTO, ALTO_TXT)):
        f.conditional_formatting.add('C13', CellIsRule(operator='equal', formula=[f'"{texto}"'], fill=_relleno(fondo), font=Font(color=tinta, bold=True)))
    seguimiento = [('Resultado anterior', L['ant'], '0.0%'), ('Variación (puntos)', L['var'], FORMATO_VARIACION),
                   ('Tendencia', L['tend'], None), ('Revisión de evidencias', L['ev_estado'], None),
                   ('TRD / TVD convalidadas', L['conv'], None), ('Acompañamiento', L['acomp'], None),
                   ('Solicitudes abiertas', L['solic'], None)]
    for i, (etq, letra, fmt) in enumerate(seguimiento):
        r = 8 + i
        etiqueta_ = f.cell(row=r, column=5, value=etq)
        etiqueta_.font = _f(10, True, GRIS)
        etiqueta_.alignment = Alignment(vertical='top', wrap_text=True)
        f.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        c = f.cell(row=r, column=6, value=dato(letra))
        c.font = _f(10)
        c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=bool(entidad_unica))
        if fmt:
            c.number_format = fmt
        lineas_fila[r] = max(lineas_fila.get(r, 1), -(-len(textos_ficha.get(letra, '')) // 46) or 1)
    if entidad_unica:
        for r, lineas in lineas_fila.items():
            if lineas > 1:
                f.row_dimensions[r].height = 13.5 * lineas + 2
    _reglas_variacion(f, 'F9', 'F9')
    _reglas_tendencia(f, 'F10')

    base = 16
    for jj, h in enumerate(['Componente', 'Resultado de la entidad', 'Clasificación',
                            'Promedio de todas las entidades' if solo else 'Promedio de las entidades',
                            'Frente al promedio', 'Puesto entre las entidades'], start=2):
        _encabezado(f.cell(row=base, column=jj, value=h))
    f.row_dimensions[base].height = 44
    for i, (clave, nombre) in enumerate(componentes):
        r = base + 1 + i
        pct = col_comp[clave][0]
        f.cell(row=r, column=2, value=nombre)
        c = f.cell(row=r, column=3, value=dato(pct)); c.number_format = '0.0%'
        f.cell(row=r, column=4, value=_nivel_formula(f'C{r}', ub, um))
        if solo:
            v = referencia['componentes'].get(clave)
            c = f.cell(row=r, column=5, value=round(v, 4) if v is not None else None)
        else:
            c = f.cell(row=r, column=5, value=f"=Resumen!C{12 + i}")
        c.number_format = '0.0%'
        f.cell(row=r, column=6, value=_frente_al_promedio(r))
        f.cell(row=r, column=7, value=referencia['puestos'].get(clave, '') if solo else _puesto(r, ref(pct)))
    rt = base + 1 + nc
    f.cell(row=rt, column=2, value='Nivel de madurez')
    c = f.cell(row=rt, column=3, value=dato(col_ima)); c.number_format = '0.0%'
    f.cell(row=rt, column=4, value=_nivel_formula(f'C{rt}', ub, um))
    if solo:
        c = f.cell(row=rt, column=5, value=round(referencia['ima'], 4) if referencia['ima'] is not None else None)
    else:
        c = f.cell(row=rt, column=5, value=f'=Resumen!C{tr}')
    c.number_format = '0.0%'
    f.cell(row=rt, column=6, value=_frente_al_promedio(rt))
    f.cell(row=rt, column=7, value=referencia['puesto_ima'] if solo else _puesto(rt, R_IMA))
    for r in range(base + 1, rt + 1):
        for jj in range(2, 8):
            cel = f.cell(row=r, column=jj)
            cel.border = CAJA
            cel.font = _f(10, r == rt)
            cel.alignment = Alignment(horizontal='left' if jj == 2 else 'center')
            if r == rt:
                cel.fill = _relleno(FONDO)
    _reglas_nivel(f, f'D{base + 1}:D{rt}')
    _reglas_porcentaje(f, f'C{base + 1}:C{rt}', f'C{base + 1}', ub, um)
    f.conditional_formatting.add(f'F{base + 1}:F{rt}', FormulaRule(formula=[f'ISNUMBER(SEARCH("debajo",F{base + 1}))'], font=Font(color=BAJO_TXT, bold=True)))
    f.conditional_formatting.add(f'F{base + 1}:F{rt}', FormulaRule(formula=[f'ISNUMBER(SEARCH("encima",F{base + 1}))'], font=Font(color=ALTO_TXT, bold=True)))

    g3 = BarChart()
    g3.type = 'bar'                       # barras horizontales: los nombres largos caben a la izquierda
    g3.style = 10
    g3.roundedCorners = False
    g3.title = 'Resultado por componente frente al promedio'
    g3.add_data(Reference(f, min_col=3, max_col=3, min_row=base, max_row=rt - 1), titles_from_data=True)
    g3.add_data(Reference(f, min_col=5, max_col=5, min_row=base, max_row=rt - 1), titles_from_data=True)
    g3.set_categories(Reference(f, min_col=2, min_row=base + 1, max_row=rt - 1))
    g3.series[0].graphicalProperties.solidFill = AZUL_MEDIO
    g3.series[0].graphicalProperties.line.noFill = True
    g3.series[1].graphicalProperties.solidFill = DORADO
    g3.series[1].graphicalProperties.line.noFill = True
    g3.dataLabels = _etiquetas('0.0%')
    g3.gapWidth = 60
    g3.x_axis.scaling.orientation = 'maxMin'   # mismo orden que la tabla, de arriba abajo
    g3.x_axis.delete = False
    g3.y_axis.delete = True                     # los valores van sobre las barras
    g3.y_axis.scaling.min = 0
    g3.y_axis.scaling.max = 1.1
    g3.y_axis.majorGridlines = None
    g3.height, g3.width = 10, 19
    g3.legend.position = 'b'
    _pulir_grafico(g3, 'Resultado por componente frente al promedio')
    f.add_chart(g3, f'B{rt + 3}')

    # Resultado por subcomponente de la entidad elegida (solo cuestionario vigente)
    fin_ficha = rt + 24
    if lista_sub:
        bs = rt + 25
        f.cell(row=bs, column=2, value='Resultado por subcomponente').font = _f(13, True, AZUL)
        f.cell(row=bs + 1, column=2, value='Solo para diagnósticos hechos con el cuestionario vigente.').font = _f(9, italic=True, color=GRIS)
        for jj, h in enumerate(['Subcomponente', 'Resultado de la entidad', 'Clasificación',
                                'Promedio de todas las entidades' if solo else 'Promedio de las entidades',
                                'Frente al promedio', 'Puesto entre las entidades'], start=2):
            _encabezado(f.cell(row=bs + 2, column=jj, value=h))
        f.row_dimensions[bs + 2].height = 44
        hs = "'Resultados por subcomponente'"
        fila_sub = f'MATCH($C$6,{hs}!$C$8:$C${ult_sub},0)'
        r = bs + 3
        primera_sub = r
        for cc, cn, subs in estructura:
            f.cell(row=r, column=2, value=cn)
            _celdas(f, r, 2, 7, negrita=True, fondo=FONDO, izquierda=(2,))
            f.cell(row=r, column=2).font = _f(10, True, AZUL)
            r += 1
            for sn, _ in subs:
                letra = col_sub[(cc, sn)]
                celda = f'INDEX({hs}!${letra}$8:${letra}${ult_sub},{fila_sub})'
                f.cell(row=r, column=2, value=sn)
                f.cell(row=r, column=3, value=f'=IFERROR(IF({celda}="","",{celda}),"")').number_format = '0.0%'
                f.cell(row=r, column=4, value=_nivel_formula(f'C{r}', ub, um))
                f.cell(row=r, column=5, value=f'={hs}!{letra}{fila_prom_sub}' if filas_sub else '').number_format = '0.0%'
                f.cell(row=r, column=6, value=_frente_al_promedio(r))
                f.cell(row=r, column=7, value=referencia['puestos_sub'].get((cc, sn), '') if solo else _puesto(r, f'{hs}!${letra}$8:${letra}${ult_sub}'))
                _celdas(f, r, 2, 7, izquierda=(2,), ajustar=(2,))
                f.cell(row=r, column=2).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)
                r += 1
        fin_ficha = r - 1
        _reglas_porcentaje(f, f'C{primera_sub}:C{fin_ficha}', f'C{primera_sub}', ub, um)
        _reglas_nivel(f, f'D{primera_sub}:D{fin_ficha}')
        f.conditional_formatting.add(f'F{primera_sub}:F{fin_ficha}', FormulaRule(formula=[f'ISNUMBER(SEARCH("debajo",F{primera_sub}))'], font=Font(color=BAJO_TXT, bold=True)))
        f.conditional_formatting.add(f'F{primera_sub}:F{fin_ficha}', FormulaRule(formula=[f'ISNUMBER(SEARCH("encima",F{primera_sub}))'], font=Font(color=ALTO_TXT, bold=True)))
    for letra, w in {'A': 2, 'B': 34, 'C': 16, 'D': 14, 'E': 22, 'F': 26, 'G': 16}.items():
        f.column_dimensions[letra].width = w
    f.sheet_properties.tabColor = AZUL_MEDIO

    if not solo:
        # ---------------------------------------------------- Por sector y naturaleza
        p = sector
        _titulo(p, 'Resultados por sector y por naturaleza jurídica',
                'Resúmenes calculados con fórmulas a partir de la matriz (equivalen a una tabla dinámica).', 7 + nc)

        def bloque(fila, titulo, rango_grupo, grupos_):
            p.cell(row=fila, column=2, value=titulo).font = _f(13, True, AZUL)
            enc_ = (['Grupo', 'Entidades', 'Nivel de madurez promedio'] + [nm for _, nm in componentes]
                    + ['Nivel bajo', 'Nivel medio', 'Nivel alto', 'Puesto (1 = mayor nivel de madurez)'])
            for jj, h in enumerate(enc_, start=2):
                _encabezado(p.cell(row=fila + 1, column=jj, value=h))
            p.row_dimensions[fila + 1].height = 42
            fin = fila + 1 + len(grupos_)
            for i, g in enumerate(grupos_):
                r = fila + 2 + i
                _seguro(p.cell(row=r, column=2, value=g))
                p.cell(row=r, column=3, value=f'=COUNTIF({rango_grupo},B{r})')
                c = p.cell(row=r, column=4, value=f'=IFERROR(AVERAGEIFS({R_IMA},{rango_grupo},B{r}),"")'); c.number_format = '0.0%'
                for k, (clave, _) in enumerate(componentes):
                    c = p.cell(row=r, column=5 + k, value=f'=IFERROR(AVERAGEIFS({ref(col_comp[clave][0])},{rango_grupo},B{r}),"")')
                    c.number_format = '0.0%'
                for k, niv in enumerate(('Bajo', 'Medio', 'Alto')):
                    p.cell(row=r, column=5 + nc + k, value=f'=COUNTIFS({rango_grupo},B{r},{R_CLAS},"{niv}")')
                p.cell(row=r, column=8 + nc, value=f'=IF(ISNUMBER(D{r}),RANK(D{r},$D${fila + 2}:$D${fin},0),"")')
                for jj in range(2, 9 + nc):
                    cel = p.cell(row=r, column=jj)
                    cel.border = CAJA
                    cel.font = _f(10)
                    cel.alignment = Alignment(horizontal='left' if jj == 2 else 'center', wrap_text=jj == 2)
            if grupos_:
                _reglas_porcentaje(p, f'D{fila + 2}:{get_column_letter(4 + nc)}{fin}', f'D{fila + 2}', ub, um)
            return fin

        sectores = sorted({_normalizar_texto(e.get('sector')) or 'Sin sector' for e in ordenadas})
        naturalezas = sorted({e.get('naturaleza') or 'Sin dato' for e in ordenadas})
        fin1 = bloque(6, 'Por sector', R_SECT, sectores)
        bloque(fin1 + 3, 'Por naturaleza jurídica', R_NAT, naturalezas)
        p.column_dimensions['A'].width = 2
        p.column_dimensions['B'].width = 40
        for jj in range(3, 9 + nc):
            p.column_dimensions[get_column_letter(jj)].width = 15
        p.sheet_properties.tabColor = AZUL_MEDIO

    # ----------------------------------------------- Respuestas por componente
    q = respuestas
    _titulo(q, 'Respuestas por componente',
            'Cuántas respuestas Sí, Parcialmente, No y N/A dio cada entidad en cada componente.', 1 + 4 * nc)
    q.merge_cells(start_row=6, start_column=2, end_row=7, end_column=2)
    _encabezado(q.cell(row=6, column=2, value='Entidad'))
    _encabezado(q.cell(row=7, column=2))
    for k, (clave, nombre) in enumerate(componentes):
        c0 = 3 + k * 4
        q.merge_cells(start_row=6, start_column=c0, end_row=6, end_column=c0 + 3)
        _encabezado(q.cell(row=6, column=c0, value=nombre), AZUL if k % 2 == 0 else AZUL_MEDIO)
        for jj, h in enumerate(('Sí', 'Parcial', 'No', 'N/A')):
            _encabezado(q.cell(row=7, column=c0 + jj, value=h), AZUL if k % 2 == 0 else AZUL_MEDIO)
            q.column_dimensions[get_column_letter(c0 + jj)].width = 8
    fila_q = 8
    for e in ordenadas:
        conteos = e.get('conteos') or {}
        if not conteos:
            continue
        _seguro(q.cell(row=fila_q, column=2, value=e['nombre'])).font = _f(10, True, AZUL)
        for k, (clave, _) in enumerate(componentes):
            cc_ = conteos.get(clave, {})
            for jj, llave in enumerate(('si', 'parcial', 'no', 'na')):
                cel = q.cell(row=fila_q, column=3 + k * 4 + jj, value=cc_.get(llave, 0))
                cel.alignment = Alignment(horizontal='center')
                cel.font = _f(10)
        for jj in range(2, 3 + 4 * nc):
            q.cell(row=fila_q, column=jj).border = CAJA
        fila_q += 1
    if fila_q == 8:
        q.cell(row=8, column=2, value='No hay diagnósticos con el cuestionario vigente.').font = _f(10, italic=True, color=GRIS)
    else:
        for k in range(nc):
            c0 = 3 + k * 4
            for jj, color in ((0, ALTO_TXT), (2, BAJO_TXT)):
                letra = get_column_letter(c0 + jj)
                q.conditional_formatting.add(f'{letra}8:{letra}{fila_q - 1}', DataBarRule(start_type='num', start_value=0, end_type='max', color=color, showValue=True))
    q.column_dimensions['A'].width = 2
    q.column_dimensions['B'].width = 42
    q.freeze_panes = 'C8'

    # -------------------------------------------------------------- Metodología
    t = metodo
    _titulo(t, 'Metodología', 'Cómo se calculan los resultados de esta matriz.', 2)
    t.column_dimensions['A'].width = 2
    t.column_dimensions['B'].width = 30
    t.column_dimensions['C'].width = 100
    filas = [
        ('Fuente', 'Diagnóstico Territorial Archivístico del Consejo Distrital de Archivos de Medellín. Se toma el diagnóstico más reciente de cada entidad.'),
        ('Puntaje de cada respuesta', 'Sí = 1; Parcialmente = 0,5; No = 0. «N/A – No aplica» no se cuenta. Las preguntas de caracterización (C1 a C10), las preguntas informativas y las preguntas complementarias no suman puntaje.'),
        ('Resultado por componente', 'Suma de los puntos del componente dividida entre las preguntas que cuentan, expresada en porcentaje.'),
        ('Nivel de madurez', 'Promedio de los cinco componentes del cuestionario: estratégico, documental, tecnológico, cultura archivística, y derechos humanos y bienes de interés cultural. Cada componente pesa 20 %.'),
        ('Clasificación (mapa de calor)', f'Bajo: 0 a {umbral_bajo} %. Medio: más de {umbral_bajo} hasta {umbral_medio} %. Alto: más de {umbral_medio} hasta 100 %. Se aplica igual a cada componente, a cada subcomponente, a cada pregunta y al nivel de madurez.'),
        ('Prioridad de atención', 'Alta para las entidades en nivel bajo, media para las de nivel medio y baja para las de nivel alto. La columna «Prioridad» ordena a las entidades de menor a mayor nivel de madurez.'),
        ('Desempate', 'Si dos entidades tienen el mismo nivel de madurez, va primero la que tenga más componentes en nivel bajo; si siguen empatadas, la que tenga el componente más débil con menor porcentaje.'),
        ('Componente más débil', 'El componente con menor porcentaje en la entidad. Si varios empatan en el mínimo, se nombran todos; si empatan los cinco, se indica «Todos los componentes».'),
        ('Componentes en nivel bajo', f'Cuántos componentes de la entidad están en {umbral_bajo} % o menos.'),
        ('Vigencia', 'Año en que la entidad presentó el diagnóstico.'),
        ('Evolución frente al diagnóstico anterior', 'Compara el nivel de madurez con el diagnóstico anterior de la misma entidad hecho con el mismo cuestionario. «Variación» está en puntos porcentuales: positiva si el nivel subió y negativa si bajó. «Primer diagnóstico»: la entidad no tiene diagnósticos anteriores. «Sin diagnóstico comparable»: el anterior se hizo con el formulario anterior.'),
        ('Instrumentos archivísticos', 'Estado de cada instrumento según las respuestas del diagnóstico: política de gestión documental (pregunta 13), Diagnóstico Integral de Archivos (pregunta 11), PGD (pregunta 16), PINAR (pregunta 20), TRD con su avance (pregunta 22), TVD (pregunta 23), inventarios documentales en FUID (pregunta 40) y SIC (pregunta 18). Verde: el instrumento existe y se aplica (en TRD, también cuando están convalidadas). Amarillo: está en elaboración, desactualizado, aprobado sin convalidar o se aplica parcialmente. Rojo: la entidad no cuenta con él o no lo aplica.'),

        ('Instrumentos pendientes', 'Número de instrumentos en amarillo o rojo. Sirve para dar prelación a las entidades donde los instrumentos faltan, están desactualizados o no se aplican. «No aplica» y «Sin dato» no se cuentan. La TVD se cuenta cuando la entidad indica que no cuenta con ella; si no la requiere, el equipo del Consejo lo verifica en la revisión técnica. Los diagnósticos del formulario anterior no tienen este dato.'),
        ('TRD / TVD convalidadas (registro del Consejo)', 'Tablas registradas en el listado de TRD y TVD convalidadas de la herramienta, cruzadas por NIT, con el año de la convalidación más reciente de cada una. Permite contrastar lo que la entidad respondió en las preguntas 22 y 23 con el registro del Consejo. «Sin registro»: no hay convalidaciones registradas con ese NIT.'),
        ('Revisión de evidencias', 'Enlaces de evidencia (o «Enlace no disponible») que la entidad reportó en el diagnóstico y su revisión por el equipo del Consejo en la ficha del diagnóstico: aprobadas, no aprobadas y sin revisar. Estado: «Terminada» cuando todas están revisadas, «En curso» cuando hay algunas revisadas, «Sin iniciar» cuando no se ha revisado ninguna y «Sin evidencias» cuando la entidad no reportó enlaces.'),
        ('Acompañamiento', 'Estado del acompañamiento técnico registrado en la herramienta: sin iniciar, en curso o cerrado.'),
        ('Solicitudes abiertas', 'Solicitudes de Servicios en línea hechas con el NIT de la entidad que no están cerradas, con su tipo, tema y estado.'),
        ('Contacto de la entidad', 'Datos de la caracterización del diagnóstico (C5, C6 y C9): responsable de gestión documental y archivos, cargo, correo, teléfono y dirección de la sede principal. Si no hay teléfono del responsable, se muestra el teléfono institucional.'),
        ('Formulario', '«Actual»: diagnóstico hecho con el cuestionario vigente. «Anterior»: formularios usados antes (de 10 y de 72 preguntas); sus resultados no son comparables con los actuales.'),
        ('Ficha por entidad', 'Compara cada componente y cada subcomponente de la entidad elegida con el promedio de todas las entidades. «Frente al promedio» dice cuántos puntos está por encima o por debajo; «Puesto» indica su lugar entre las entidades (1 = mejor resultado). También reúne la evolución, la revisión de evidencias, las convalidaciones, el acompañamiento y las solicitudes abiertas de la entidad.'),
        ('Resultados por subcomponente', 'Promedio de las preguntas de cada subcomponente del MGDA, con el mismo puntaje de las respuestas. Solo incluye diagnósticos hechos con el cuestionario vigente.'),
        ('Respuestas por pregunta', 'Respuesta de cada entidad a cada pregunta: Sí, Parcial, No o N/A; la celda vacía indica que la pregunta no se respondió. La última fila muestra el cumplimiento promedio de cada pregunta.'),
        ('Detalle de respuestas', 'Una fila por entidad y pregunta: respuesta, puntaje, información complementaria (las preguntas que dependen de la principal), enlace de evidencia y su revisión por el equipo del Consejo, con la fecha. Filtre por entidad para ver un diagnóstico completo o por pregunta para comparar a las entidades.'),
        ('Cumplimiento por pregunta', 'Cuántas entidades respondieron Sí, Parcialmente, No o N/A en cada pregunta y su cumplimiento promedio. Permite ver los temas en los que más entidades presentan dificultades. El Resumen muestra las diez preguntas con menor cumplimiento.'),
        ('Comparativo por vigencia', 'Nivel de madurez de cada entidad en cada año (el diagnóstico más reciente del año), la variación entre la primera y la última vigencia y el promedio de las entidades diagnosticadas en cada año. Incluye el promedio de cada sector por año con su variación y su tendencia.'),
        ('Puesto del sector o grupo', 'En «Por sector y naturaleza», lugar de cada grupo según su nivel de madurez promedio (1 = mayor nivel).'),
        ('Tablas dinámicas', 'La matriz («TablaPriorizacion»), el cumplimiento por pregunta («TablaPreguntas») y el detalle de respuestas («TablaDetalle») están en formato de tabla de Excel: para crear una tabla dinámica propia, ubíquese en la tabla y use Insertar > Tabla dinámica. Las hojas «Resumen», «Ficha por entidad», «Por sector y naturaleza» y «Comparativo por vigencia» se recalculan solas con fórmulas.'),
        ('Datos personales', 'El libro contiene datos de contacto de los responsables en las entidades. Es de uso interno del Consejo y su tratamiento se rige por la Ley 1581 de 2012; no debe publicarse.'),
        ('Alcance', 'Los resultados se calculan con las respuestas de las entidades y no constituyen una certificación de cumplimiento normativo; deben validarse con las evidencias en la revisión técnica.'),
    ]
    if solo:
        fuera = {'Ficha por entidad', 'Cumplimiento por pregunta', 'Puesto del sector o grupo', 'Tablas dinámicas', 'Desempate'}
        filas = [x for x in filas if x[0] not in fuera]
        filas[0] = ('Fuente', 'Diagnóstico Territorial Archivístico del Consejo Distrital de Archivos de Medellín. Se toma el diagnóstico más reciente de la entidad y su historial.')
        filas.insert(1, ('Promedios y puestos', f'Los promedios y los puestos se calcularon con las {referencia["total"]} entidades diagnosticadas el {hoy:%d/%m/%Y} '
                                                 'y se incluyen como valores fijos: este libro no contiene datos de otras entidades. «Puesto» va de 1 (mayor resultado) '
                                                 'al total de entidades; «Prioridad» va de 1 (menor nivel de madurez, se atiende primero) al total.'))
        filas.insert(2, ('Ficha de la entidad', 'Compara cada componente y cada subcomponente de la entidad con el promedio de todas las entidades. «Frente al promedio» dice cuántos puntos está por encima o por debajo. También reúne la evolución, la revisión de evidencias, las convalidaciones, el acompañamiento y las solicitudes abiertas.'))
    for i, (a, b) in enumerate(filas):
        r = 6 + i
        ca = t.cell(row=r, column=2, value=a)
        cb = t.cell(row=r, column=3, value=b)
        ca.font = _f(10, True, AZUL)
        cb.font = _f(10)
        for c in (ca, cb):
            c.alignment = Alignment(vertical='top', wrap_text=True)
            c.border = CAJA
        t.row_dimensions[r].height = 15 * max(1, -(-len(b) // 115), -(-len(a) // 28)) + 8   # alto según el largo del texto

    # ---------------------------------------------------------------- Contenido
    co = contenido
    if solo:
        _titulo(co, 'Matriz de la entidad · Diagnóstico Territorial Archivístico',
                f'Consejo Distrital de Archivos de Medellín · {ordenadas[0]["nombre"] if n else ""} · Generada el {hoy:%d/%m/%Y %H:%M}', 2)
    else:
        _titulo(co, 'Matriz de priorización · Diagnóstico Territorial Archivístico',
                f'Consejo Distrital de Archivos de Medellín · {n} entidades · Generada el {hoy:%d/%m/%Y %H:%M}', 2)
    co['B5'] = 'Haga clic en el nombre de una hoja para abrirla.'
    co['B5'].font = _f(9, italic=True, color=GRIS)
    for jj, h in enumerate(['Hoja', 'Qué contiene'], start=2):
        _encabezado(co.cell(row=6, column=jj, value=h))
    hojas = [
        ('Resumen', 'Indicadores generales, resultado por componente, distribución por nivel de madurez, entidades que requieren atención prioritaria y preguntas con menor cumplimiento.'),
        ('Matriz de priorización', 'Una fila por entidad, de menor a mayor nivel de madurez: resultado por componente, evolución frente al diagnóstico anterior, instrumentos archivísticos, TRD y TVD convalidadas, revisión de evidencias, gestión con el Consejo y contacto.'),
        ('Ficha por entidad', 'Elija una entidad y vea sus resultados por componente y por subcomponente frente al promedio, con su evolución y su seguimiento.'),
        ('Por sector y naturaleza', 'Promedios y niveles por sector administrativo y por naturaleza jurídica, con el puesto de cada grupo.'),
        ('Comparativo por vigencia', 'Nivel de madurez de cada entidad y de cada sector por año, con su variación y su tendencia.'),
        ('Resultados por subcomponente', 'Resultado de cada entidad en los subcomponentes del MGDA, con mapa de calor y promedio.'),
        ('Cumplimiento por pregunta', 'Cuántas entidades respondieron Sí, Parcialmente, No o N/A en cada pregunta, y su cumplimiento promedio.'),
        ('Respuestas por pregunta', 'Mapa de calor con la respuesta de cada entidad a cada pregunta.'),
        ('Detalle de respuestas', 'Una fila por entidad y pregunta: respuesta, información complementaria, enlace de evidencia y su revisión.'),
        ('Respuestas por componente', 'Cuántas respuestas Sí, Parcialmente, No y N/A dio cada entidad en cada componente.'),
        ('Metodología', 'Cómo se calcula cada resultado y qué significa cada columna.'),
    ]
    if solo:
        hojas = [
            ('Ficha de la entidad', 'Resultados por componente y por subcomponente frente al promedio de todas las entidades, con su puesto, su evolución y su seguimiento.'),
            ('Matriz de priorización', 'La fila de la entidad en la matriz: resultado por componente, evolución, instrumentos archivísticos, TRD y TVD convalidadas, revisión de evidencias, gestión con el Consejo y contacto.'),
            ('Comparativo por vigencia', 'Nivel de madurez de la entidad en cada año frente al promedio de todas las entidades.'),
            ('Resultados por subcomponente', 'Resultado de la entidad en cada subcomponente del MGDA y el promedio de todas las entidades.'),
            ('Respuestas por pregunta', 'Respuesta de la entidad a cada pregunta y el cumplimiento promedio de todas las entidades.'),
            ('Detalle de respuestas', 'Una fila por pregunta: respuesta, información complementaria, enlace de evidencia y su revisión.'),
            ('Respuestas por componente', 'Cuántas respuestas Sí, Parcialmente, No y N/A dio la entidad en cada componente.'),
            ('Metodología', 'Cómo se calcula cada resultado y qué significa cada columna.'),
        ]
    vinculo_hoja = _f(11, True, '1D4ED8')
    vinculo_hoja.underline = 'single'
    for i, (nombre_h, desc) in enumerate(hojas):
        r = 7 + i
        c = co.cell(row=r, column=2, value=nombre_h)
        c.hyperlink = f"#'{nombre_h}'!A1"
        d = co.cell(row=r, column=3, value=desc)
        _celdas(co, r, 2, 3, izquierda=(2, 3), ajustar=(3,))
        c.font = vinculo_hoja
    rc = 7 + len(hojas) + 1
    co.cell(row=rc, column=2, value='Convenciones de color').font = _f(13, True, AZUL)
    convenciones = [
        ('Bajo', BAJO, BAJO_TXT, f'Nivel bajo: 0 a {umbral_bajo} %. Prioridad de atención alta.'),
        ('Medio', MEDIO, MEDIO_TXT, f'Nivel medio: más de {umbral_bajo} hasta {umbral_medio} %. Prioridad media.'),
        ('Alto', ALTO, ALTO_TXT, f'Nivel alto: más de {umbral_medio} hasta 100 %. Prioridad baja.'),
        ('Sí · Parcial · No', None, None, 'En las respuestas: verde Sí, amarillo Parcialmente, rojo No y gris N/A (no aplica).'),
        ('Instrumentos', None, None, 'Verde: existe y se aplica. Amarillo: en elaboración, desactualizado o aplicado parcialmente. Rojo: no se tiene o no se aplica.'),
    ]
    for i, (etq, fondo, tinta, desc) in enumerate(convenciones):
        r = rc + 1 + i
        a = co.cell(row=r, column=2, value=etq)
        co.cell(row=r, column=3, value=desc)
        _celdas(co, r, 2, 3, izquierda=(3,), ajustar=(3,))
        if fondo:
            a.fill = _relleno(fondo)
            a.font = _f(10, True, tinta)
        else:
            a.font = _f(10, True, AZUL)
    ru = rc + len(convenciones) + 2
    co.merge_cells(start_row=ru, start_column=2, end_row=ru, end_column=3)
    aviso = co.cell(row=ru, column=2, value=('Uso interno del Consejo Distrital de Archivos de Medellín. Este libro contiene datos personales de contacto '
                                             'de los responsables en las entidades (Ley 1581 de 2012): no debe publicarse ni compartirse fuera del Consejo.'))
    aviso.font = _f(10, True, BAJO_TXT)
    aviso.fill = _relleno(BAJO)
    aviso.alignment = Alignment(wrap_text=True, vertical='center', indent=1)
    co.row_dimensions[ru].height = 36
    co.column_dimensions['A'].width = 2
    co.column_dimensions['B'].width = 32
    co.column_dimensions['C'].width = 110
    co.sheet_properties.tabColor = DORADO

    for hoja_ in wb.worksheets:
        poner_logo(hoja_)
        hoja_.sheet_view.zoomScale = 90
        hoja_.page_setup.orientation = 'landscape'
        hoja_.page_setup.fitToWidth = 1
        hoja_.page_setup.fitToHeight = 0
        hoja_.sheet_properties.pageSetUpPr.fitToPage = True
    wb.active = wb.worksheets.index(ficha) if solo else 0
    if solo:
        contenido.sheet_view.tabSelected = False
        ficha.sheet_view.tabSelected = True
    # Que Excel calcule todas las fórmulas al abrir el archivo, aunque esté en cálculo manual.
    wb.calculation.calcMode = 'auto'
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

    # Imprimir la ficha solo con la entidad elegida: área de impresión de la ficha.
    ficha.print_area = f'B2:G{fin_ficha + 1}'

    salida = BytesIO()
    wb.save(salida)
    salida.seek(0)
    return salida

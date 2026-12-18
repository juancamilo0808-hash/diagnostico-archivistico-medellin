"""Cuestionario vigente del Diagnóstico Territorial Archivístico (V05).

Fuente: documento «Preguntas diagnóstico consolidado por componentes (final)» del
Consejo Distrital de Archivos. El formulario, el puntaje, la ficha, la exportación y
los tableros se generan a partir de estos datos: para cambiar una pregunta, una opción
o una pregunta hija basta con editar este archivo.

Puntaje: cada pregunta evaluativa vale No = 0, Parcialmente = 0,5 y Sí = 1. «N/A – No
aplica» no se cuenta. El puntaje de cada componente es el promedio de sus preguntas y
el nivel de madurez es el promedio de los cinco componentes (20 % cada uno).
Las preguntas de caracterización (C1–C10), las preguntas hijas y las preguntas
marcadas como informativas no suman puntaje.

Los diagnósticos enviados con el formulario de 72 preguntas se leen con
cuestionario_v04.py (ver definicion()).
"""
import sys

import cuestionario_v04

VERSION = 'V05'

PUNTOS = {'no': 0.0, 'parcial': 0.5, 'act': 0.5, 'si': 1.0, 'na': None}

# ----- Opciones de respuesta -----------------------------------------------------
NO = ('no', 'No')
SI = ('si', 'Sí')
PARCIAL = ('parcial', 'Parcialmente')
NA = ('na', 'N/A – No aplica')
EN_PROCESO = ('parcial', 'En proceso de elaboración')
EN_ACTUALIZACION = ('act', 'En proceso de actualización')

SN = [NO, SI]
SNP = [NO, SI, PARCIAL]
SNP_NA = [NO, SI, PARCIAL, NA]


def opciones_lista(etiquetas):
    """Opciones de una pregunta de selección única con varias respuestas posibles (códigos o1, o2…)."""
    return [(f'o{i}', e) for i, e in enumerate(etiquetas, start=1)]


# ----- Preguntas hijas ---------------------------------------------------------------
# `cuando` es la lista de condiciones que muestran una pregunta hija: un código de la respuesta
# principal ('si', 'parcial'…) o una pareja (id de otra pregunta hija, opción marcada en ella).
def url(etiqueta, cuando=('si', 'parcial')):
    """Enlace de evidencia: campo URL con la opción «Enlace no disponible»."""
    return {'id': 'url', 'tipo': 'url', 'etiqueta': etiqueta, 'cuando': cuando}


def justificacion(cuando=('parcial',), etiqueta='Justificación', requerido=True):
    return {'id': 'just', 'tipo': 'textarea', 'etiqueta': etiqueta, 'cuando': cuando,
            'requerido': requerido, 'max': 500}


def just_na(etiqueta='Justificación de N/A'):
    return {'id': 'just_na', 'tipo': 'textarea', 'etiqueta': etiqueta, 'cuando': ('na',),
            'requerido': True, 'max': 500}


def sel(id_, etiqueta, opciones, cuando=('si', 'parcial'), otro=None):
    """Lista desplegable. `otro` es la opción que habilita el campo «¿Cuál?» («¿Cuáles?» si la opción es Otros u Otras)."""
    return {'id': id_, 'tipo': 'select', 'etiqueta': etiqueta, 'opciones': opciones, 'cuando': cuando,
            'otro': otro}


def multi(id_, etiqueta, opciones, cuando=('si', 'parcial'), otro=None):
    """Selección múltiple. `otro` es la opción que habilita el campo «¿Cuáles?»."""
    return {'id': id_, 'tipo': 'multi', 'etiqueta': etiqueta, 'opciones': opciones,
            'cuando': cuando, 'otro': otro}


def texto(id_, etiqueta, cuando=('si', 'parcial'), max_=500, requerido=False):
    return {'id': id_, 'tipo': 'textarea', 'etiqueta': etiqueta, 'cuando': cuando, 'max': max_,
            'requerido': requerido}


def pregunta(n, texto_, opciones, criterio, tema, hijas=(), ayuda=None, excluir=None,
             tipo='snp', informativa=False, opcional=False, filas=None):
    """tipo: 'snp' (botones), 'unica' (lista de opciones), 'multi' (casillas), 'texto' (respuesta abierta)
    o 'matriz' (cada fila de `filas` se responde con las opciones; la pregunta vale el promedio de sus filas).
    informativa: se responde, pero no suma puntaje. opcional: puede quedar sin respuesta."""
    return {'n': n, 'campo': f'p{n}', 'texto': texto_, 'opciones': list(opciones),
            'criterio': criterio, 'tema': tema, 'hijas': list(hijas), 'ayuda': ayuda,
            'excluir': excluir, 'tipo': tipo, 'informativa': informativa, 'opcional': opcional,
            'filas': list(filas) if filas else None}


def informativa_multi(n, texto_, opciones, tema, ayuda=None, opcional=False):
    return pregunta(n, texto_, [(o, o) for o in opciones], None, tema, ayuda=ayuda, tipo='multi',
                    informativa=True, opcional=opcional)


def informativa_unica(n, texto_, opciones, tema, hijas=(), ayuda=None, opcional=False, criterio=None):
    return pregunta(n, texto_, opciones, criterio, tema, hijas=hijas, ayuda=ayuda, tipo='unica',
                    informativa=True, opcional=opcional)


PROGRAMAS_PGD = [
    'Programa de normalización de formas y formularios electrónicos',
    'Programa de documentos vitales o esenciales',
    'Programa de gestión de documentos electrónicos',
    'Programa de archivos descentralizados',
    'Programa de reprografía',
    'Programa de documentos especiales',
    'Plan Institucional de Capacitación',
    'Programa de auditoría y control',
]
ESTADOS_PROGRAMA = ['Formulado e implementado', 'Formulado sin implementación', 'En formulación',
                    'No identificado como necesario']
ESTADOS_PARCIAL_POLITICA = ['Elaborada y no aprobada', 'Elaborada, aprobada y desactualizada',
                            'En proceso de elaboración']
# PGD y PINAR: estados en el orden del documento; «En proceso de actualización» se agrega al final.
ESTADOS_PLAN = ['Elaborado y no aprobado', 'Elaborado, aprobado y desactualizado', 'En proceso de elaboración',
                'Aprobado en implementación', 'Elaborado, aprobado y publicado en la página web',
                'En proceso de actualización']
ESTADOS_SIC = ['Elaborado y no aprobado', 'Elaborado, aprobado y desactualizado', 'En proceso de elaboración',
               'En proceso de actualización', 'Aprobado en implementación']
AVANCE_TRD = [
    'Las elaboró',
    'Las aprobó el Comité Interno de Archivo, el Comité Institucional de Gestión y Desempeño o quien haga sus veces',
    'Analizó si cuenta con series y subseries documentales de los archivos de derechos humanos, memoria histórica y '
    'conflicto armado, para su protección y conservación',
    'Identificó en las TRD los documentos audiovisuales (video, audio, fotográficos) en cualquier soporte y medio '
    '(análogo, digital, electrónico) que hacen parte de las series y subseries documentales',
    'Tramitó el proceso de convalidación ante el órgano competente',
    'Obtuvo el Certificado de convalidación por el órgano competente',
    'Las implementó para la organización de los archivos de gestión y central',
    'Las publicó en el sitio web de la entidad',
    'Las inscribió en el Registro Único de series documentales',
    'No tiene TRD',
    'En proceso de actualización',
]
PORCENTAJES_FUID = opciones_lista([
    'En menos del 30% de la documentación',
    'Entre el 30% y 59% de la documentación',
    'Entre el 60% y 89% de la documentación',
    'Entre el 90% o más de la documentación',
    'No tiene inventario de la documentación',
])
NA_ELIMINACION = ('na', 'No aplica (no realizó eliminación documental en la vigencia)')
NA_DDHH = ('na', 'No aplica (la entidad no identificó archivos de DD.HH., DIH, paz y reconciliación)')
URL_INSTRUMENTO = 'Enlace (URL) donde se puede consultar el instrumento y el acto administrativo de aprobación'


# ----- Caracterización (C1–C10): informativa, sin puntaje ----------------------------
NATURALEZAS = ['Pública', 'Privada con función pública', 'Mixta']
SECTORES = ['Administración Central y Órganos de Control',
            'Servicios Públicos Domiciliarios',
            'Movilidad, Transporte e Infraestructura',
            'Educación Superior, Ciencia y Tecnología',
            'Salud y Protección Social',
            'Hábitat, Urbanismo, Vivienda y Valorización',
            'Cultura, Recreación, Deporte y Medio Ambiente',
            'Económico, Inversión, Ferias y Medios',
            'Otro']
SECTOR_OTRO_ETIQUETA = 'Otros sectores (especifique)'
NIVELES_VINCULACION = ['Entidades vinculadas', 'Entidades adscritas',
                       'Entidades indirectas del conglomerado público de Medellín']
NOTA_CARACTERIZACION = (
    'Estas preguntas recopilan información general sobre la naturaleza jurídica, la estructura '
    'administrativa, los datos de contacto, los responsables de la gestión documental y las '
    'características de los archivos de la entidad. Son informativas: no generan puntuación ni '
    'inciden en el nivel de madurez archivística.')


# ----- Componentes evaluativos -------------------------------------------------------
COMPONENTES = [
    {'clave': 'estrategico', 'num': 1, 'nombre': 'Estratégico', 'peso': 20, 'subcomponentes': [
        {'nombre': 'Aseguramiento de los recursos para la gestión documental',
         'preguntas': [
            pregunta(1, '¿La entidad tiene formalizadas las responsabilidades de gestión documental?', SN,
                     'Acto administrativo de creación o asignación de funciones de la dependencia, manual específico de funciones '
                     'y competencias laborales o instrumento equivalente vigente.',
                     'Responsabilidades de gestión documental formalizadas'),
            pregunta(2, '¿La entidad cuenta con el personal idóneo para el proceso de la gestión documental conforme a las '
                        'competencias específicas contempladas en la Resolución 629 de 2018 de Función Pública?', SNP,
                     'Perfiles, plan o registros de capacitación.', 'Personal idóneo para la gestión documental',
                     hijas=[justificacion()]),
            pregunta(3, '¿La entidad cuenta con Comité Institucional de Gestión y Desempeño, Comité de Archivo?', SN,
                     'URL del acto administrativo de creación del comité o comités, o de las actas de sesiones.',
                     'Comité Institucional de Gestión y Desempeño o Comité de Archivo',
                     hijas=[url('Enlace (URL) del acto administrativo de creación del comité o comités, o de las actas de sesiones', ('si',))]),
            pregunta(4, '¿La entidad asigna recursos financieros para la ejecución y desarrollo de las actividades de gestión documental?',
                     [NO, SI, ('parcial', 'Parcialmente porque no cubre todas las necesidades')],
                     'Presupuesto institucional, planes de inversión, contratos, otros.',
                     'Recursos financieros para la gestión documental',
                     hijas=[multi('fuentes', 'Fuente de los recursos',
                                  ['Presupuesto institucional', 'Planes de inversión', 'Contratos', 'Otros'], otro='Otros')]),
            informativa_multi(5, 'Dentro de la planeación estratégica y operativa de la vigencia evaluada, ¿para cuáles de los '
                                 'siguientes instrumentos archivísticos la entidad incluyó recursos presupuestales para su elaboración '
                                 'o actualización?',
                              ['Plan Institucional de Archivos', 'Programa de Gestión Documental', 'Sistema Integrado de Conservación',
                               'Banco Terminológico', 'Modelo de Requisitos de Documentos Electrónicos de Archivo',
                               'Tablas de Retención Documental – TRD', 'Tablas de Valoración Documental – TVD',
                               'Inventarios Documentales', 'Ninguna de las anteriores'],
                              'Instrumentos con recursos presupuestales en la vigencia'),
            pregunta(6, '¿La entidad cuenta con servicios tercerizados de custodia y conservación de los documentos?', SNP,
                     'Informe de verificación de seguimiento.', 'Servicios tercerizados de custodia y conservación',
                     hijas=[sel('seguimiento', '¿Realiza seguimiento técnico a los servicios de custodia y conservación que tiene tercerizados?', ['Sí', 'No'])]),
            pregunta(7, '¿La entidad ha definido y aplica controles archivísticos para los archivos ubicados en diferentes sedes, '
                        'dependencias o servicios de custodia, cuando esta modalidad existe?', SNP,
                     'Inventario de ubicaciones, responsabilidades, condiciones de custodia y seguimiento.',
                     'Controles para archivos en distintas sedes o servicios de custodia',
                     excluir=('descentralizados', 'No'),
                     hijas=[sel('descentralizados', '¿Existen archivos descentralizados?', ['Sí', 'No']),
                            sel('controles', 'Controles', ['Controles aplicados en todas las ubicaciones', 'Controles aplicados parcialmente',
                                                          'Controles documentados sin ejecución', 'Sin controles']),
                            url('Enlace al programa de archivos descentralizados, procedimiento de administración o registros de supervisión')]),
            pregunta(8, 'Respecto a las condiciones de trabajo del personal de archivo, la entidad: ¿Identificó los riesgos laborales '
                        'acordes con las diferentes actividades ejecutadas en el área de archivo?', SNP,
                     'Articuló los riesgos identificados con las actividades ejecutadas en el área de archivo con el Plan Anual de '
                     'Seguridad y Salud en el Trabajo; Suministró los elementos de protección personal para las actividades ejecutadas '
                     'en el área de archivo; Contó con el mobiliario e infraestructura para el personal que ejecuta las actividades en '
                     'el área de archivo y de gestión documental.',
                     'Riesgos laborales del área de archivo identificados'),
            pregunta(9, '¿La entidad suministra al personal que desarrolla actividades de gestión documental y archivo los elementos '
                        'de protección personal (EPP) requeridos, de acuerdo con los riesgos identificados, y verifica su uso adecuado?', SNP,
                     'Matriz de peligros y valoración de riesgos, registros de entrega de EPP, capacitación en su utilización y '
                     'evidencias de seguimiento.',
                     'Elementos de protección personal (EPP)',
                     hijas=[multi('epp', '¿Qué elementos de protección personal suministra la entidad?',
                                  ['Guantes de protección', 'Protección respiratoria según el riesgo', 'Gafas de protección',
                                   'Ropa de protección', 'Calzado de seguridad', 'Otros'], otro='Otros')]),
            pregunta(10, '¿La entidad garantiza que el personal que realiza actividades archivísticas consideradas trabajo en alturas '
                         'cuenta con la capacitación, autorización y medidas de prevención y protección exigidas por la normativa vigente?', SNP_NA,
                     'Identificación de tareas y riesgos, certificados de formación cuando sean exigibles, procedimientos de trabajo '
                     'seguro, registros de inspección y medidas de prevención y protección, curso de alturas cuando aplique.',
                     'Trabajo en alturas en actividades archivísticas',
                     hijas=[multi('medidas', '¿Qué medidas implementa la entidad para desarrollar actividades archivísticas que constituyan trabajo en alturas?',
                                  ['Capacitación y entrenamiento exigibles', 'Autorización del personal',
                                   'Equipos de acceso y protección adecuados', 'Procedimientos documentados',
                                   'Inspección y mantenimiento de equipos', 'Otras'], otro='Otras'),
                            just_na('Justificación de N/A (la entidad no desarrolla actividades archivísticas que constituyan trabajo en alturas)')]),
         ]},
        {'nombre': 'Diagnóstico Integral de Archivos',
         'preguntas': [
            pregunta(11, '¿La entidad dispone de un Diagnóstico Integral de Archivos (DIA) actualizado?', [NO, SI, EN_PROCESO, EN_ACTUALIZACION],
                     'Documento del Diagnóstico Integral de Archivos.', 'Diagnóstico Integral de Archivos (DIA) actualizado',
                     hijas=[sel('estado', 'Estado del diagnóstico', ['Elaborado, actualizado y aprobado', 'Elaborado y no actualizado',
                                                                     'Elaborado y no aprobado'], ('no', 'si', 'parcial', 'act')),
                            url('Indique el enlace (URL) donde se puede consultar diagnóstico integral de archivos vigente. El enlace debe '
                                'permitir consultar también los planes de conservación documental y de preservación digital a largo plazo '
                                'derivados del diagnóstico, cuando existan'),
                            justificacion(('no', 'parcial', 'act'), 'Si responde No, En proceso de elaboración o En proceso de actualización, indique las razones')]),
            pregunta(12, '¿La entidad realizó seguimiento y control al Diagnóstico Integral de Archivo de acuerdo con las herramientas '
                         'de medición y evaluación previstas?',
                     [('si', 'Sí, y cuenta con las evidencias'), ('parcial', 'Parcialmente, y cuenta con las evidencias'), NO],
                     'Informes de seguimiento y control.', 'Seguimiento y control al Diagnóstico Integral de Archivos',
                     hijas=[url('Enlace (URL) donde se pueden consultar los informes de seguimiento y control del Diagnóstico '
                                'Integral de Archivos')],
                     tipo='unica', informativa=True),
         ]},
        {'nombre': 'Política institucional de gestión documental',
         'preguntas': [
            pregunta(13, '¿La entidad cuenta con una política de gestión documental aprobada y vigente?', SNP,
                     'Política formalizada y actualizada; la publicación y alcance se verifican como evidencia.',
                     'Política de gestión documental aprobada y vigente',
                     hijas=[sel('estado', 'Estado de la política', ESTADOS_PARCIAL_POLITICA, ('parcial',)),
                            url('Enlace (URL) donde se puede consultar la política institucional de archivos y gestión documental y su acto de aprobación')]),
            pregunta(14, '¿La entidad articula la Política de Gestión Documental con la planeación institucional y los sistemas de gestión de la entidad?', SNP,
                     'Revisar la condición descrita en la pregunta principal y, cuando exista, su pregunta hija específica.',
                     'Articulación de la política con la planeación y los sistemas de gestión',
                     hijas=[multi('instrumentos', '¿Con cuáles instrumentos de planeación o políticas aplicables está articulada la gestión documental?',
                                  ['Planeación institucional', 'Gestión de riesgos', 'Transparencia', 'Seguridad digital',
                                   'Gestión del conocimiento', 'Otra'], otro='Otra')]),
            pregunta(15, '¿La entidad evalúa los resultados de la Política de Gestión Documental y utiliza sus hallazgos para formular '
                         'y establecer acciones de mejora institucional?', SN,
                     'Indicadores, actas, responsables, informes de seguimiento.', 'Evaluación de la política y acciones de mejora',
                     hijas=[url('Enlace (URL) donde se pueden consultar los indicadores, actas o informes de seguimiento de la '
                                'evaluación de la política', ('si',))]),
         ]},
        {'nombre': 'Programa de Gestión Documental (PGD)',
         'preguntas': [
            pregunta(16, '¿La entidad cuenta con el Programa de Gestión Documental (PGD)?', SNP,
                     'Confirmar la condición indicada en la pregunta y revisar la evidencia correspondiente.', 'Programa de Gestión Documental (PGD)',
                     hijas=[sel('estado', 'Estado del PGD', ESTADOS_PLAN, ('parcial',)),
                            url('Enlace (URL) donde se puede consultar el Programa de Gestión Documental (PGD) aprobado y vigente, y el acta o acto administrativo de aprobación'),
                            justificacion(('no', ('estado', 'En proceso de elaboración'), ('estado', 'En proceso de actualización')),
                                          'Si responde No o si el PGD se encuentra en proceso de elaboración o actualización, indique las razones')]),
            pregunta(17, '¿El PGD de la entidad identifica y desarrolla los programas específicos requeridos según sus necesidades y '
                         'características documentales?', SNP,
                     'Programas documentados.', 'Programas específicos del PGD',
                     hijas=[{'id': 'prog', 'tipo': 'matriz', 'etiqueta': 'Estado de cada programa específico',
                             'filas': PROGRAMAS_PGD, 'opciones': ESTADOS_PROGRAMA, 'cuando': ('si', 'parcial')},
                            texto('prog_just', 'Justificación de los programas no identificados como necesarios'),
                            url('Enlace al PGD y a la sección de programas específicos')]),
         ]},
        {'nombre': 'Sistema Integrado de Conservación (SIC)',
         'preguntas': [
            pregunta(18, '¿La entidad cuenta con el Sistema Integrado de Conservación (SIC), se encuentra aprobado por el Comité '
                         'Institucional de Gestión y Desempeño o quien haga sus veces y se implementa?', SNP,
                     'SIC, planes de conservación y preservación, registros de ejecución.',
                     'Sistema Integrado de Conservación (SIC) aprobado e implementado',
                     # En el documento el desplegable va como opción aparte («Parcialmente (0,5); (Desplegable…)»),
                     # igual que en la pregunta 20: se muestra con cualquier respuesta.
                     hijas=[sel('estado', 'Estado del SIC', ESTADOS_SIC, ('no', 'si', 'parcial')),
                            sel('planes', 'Indique cuál de los dos planes tiene e implementa',
                                ['Plan de Conservación Documental', 'Plan de Preservación Digital a Largo Plazo'], ('parcial',)),
                            url('Enlace (URL) donde se puede consultar el Sistema Integrado de Conservación (SIC) y los registros '
                                'de su implementación')]),
            pregunta(19, '¿La entidad tiene publicado el SIC en su sitio web oficial en la sección de “Transparencia y acceso a información pública”?', SN,
                     'Enlace de la página web donde se encuentra publicado.', 'SIC publicado en la sección de transparencia',
                     hijas=[url('Enlace (URL) de la página web donde se encuentra publicado el SIC', ('si',))]),
         ]},
        {'nombre': 'Plan Institucional de Archivos (PINAR)',
         'preguntas': [
            pregunta(20, '¿El Plan Institucional de Archivos (PINAR) se encuentra elaborado, aprobado, publicado, vigente y en ejecución?', SN,
                     'PINAR y acto o acta de aprobación.', 'Plan Institucional de Archivos (PINAR)',
                     hijas=[sel('estado', 'Estado del PINAR', ESTADOS_PLAN, ('no', 'si')),
                            url('Indique el enlace (URL) donde se puede consultar Plan Institucional de Archivos (PINAR)',
                                ('si',) + tuple(('estado', e) for e in ESTADOS_PLAN if e != 'En proceso de elaboración')),
                            justificacion(('no', ('estado', 'En proceso de elaboración'), ('estado', 'En proceso de actualización')),
                                          'Si responde No o si el PINAR se encuentra en proceso de elaboración o actualización, indique las razones')]),
            pregunta(21, '¿La entidad ejecuta actividades de auditoría y control sobre la gestión documental y realiza seguimiento a '
                         'los hallazgos y acciones de mejora?', SNP,
                     'Programa específico o mecanismo equivalente, informes, hallazgos y cierre de acciones.',
                     'Auditoría y control sobre la gestión documental',
                     hijas=[sel('tipo_si', 'Mecanismo', ['Auditorías y seguimiento realizados', 'Plan de mejoramiento'], ('si',)),
                            sel('tipo_parcial', 'Situación', ['Auditorías realizadas sin seguimiento completo',
                                                              'Programa formulado sin ejecución', 'En formulación'], ('parcial',)),
                            url('Enlace al programa, informes de auditoría o plan de mejoramiento')]),
         ]},
    ]},
    {'clave': 'documental', 'num': 2, 'nombre': 'Documental', 'peso': 20, 'subcomponentes': [
        {'nombre': 'Planeación técnica',
         'preguntas': [
            pregunta(22, '¿La entidad cuenta con las Tablas de Retención Documental – TRD?', SNP,
                     'Confirmar la condición indicada en la pregunta y revisar la evidencia correspondiente.', 'Tablas de Retención Documental (TRD)',
                     hijas=[sel('avance', 'Estado de las TRD', AVANCE_TRD, ('parcial',)),
                            url('Indique el enlace (URL) donde se pueden consultar las Tablas de Retención Documental aprobadas y vigentes'),
                            justificacion(('no', ('avance', 'No tiene TRD'), ('avance', 'En proceso de actualización')),
                                          'Si responde No, o si las TRD no están elaboradas o se encuentran en proceso de actualización, indique las razones')]),
            pregunta(23, '¿La entidad cuenta con las Tablas de Valoración Documental – TVD?', SNP,
                     'Confirmar la condición indicada en la pregunta y revisar la evidencia correspondiente.', 'Tablas de Valoración Documental (TVD)',
                     hijas=[sel('estado', 'Estado de las TVD', ['Elaboradas y no aprobadas', 'Elaboradas, aprobadas y desactualizadas',
                                                                'En proceso de elaboración', 'Aprobadas, convalidadas en implementación',
                                                                'Elaboradas, aprobadas, convalidadas, implementadas y publicadas en la página web'], ('parcial',)),
                            url('Enlace (URL) donde se pueden consultar las Tablas de Valoración Documental aprobadas y vigentes')]),
            pregunta(24, '¿La entidad produce documentos electrónicos de archivo?', SN,
                     'Modelo de requisitos, SGDEA o muestra de documentos electrónicos producidos.',
                     'Producción de documentos electrónicos de archivo', informativa=True,
                     hijas=[url('Enlace (URL) donde se puede consultar el Modelo de Requisitos para la Gestión de Documentos Electrónicos o el SGDEA de la entidad', ('si',)),
                            justificacion(('no',), 'Justifique por qué la entidad no produce documentos electrónicos de archivo')]),
            pregunta(25, '¿La entidad dispone del Modelo de Requisitos para la Gestión de Documentos Electrónicos (MOREQ)?', [NO, SI, EN_PROCESO],
                     'Vínculo del instrumento.', 'Modelo de Requisitos para la Gestión de Documentos Electrónicos (MoReq)',
                     hijas=[url(URL_INSTRUMENTO)]),
            pregunta(26, '¿La entidad dispone de los mapas de procesos, flujos documentales y la descripción de las funciones de las '
                         'unidades administrativas?', [NO, SI, EN_PROCESO],
                     'Vínculo del instrumento.', 'Mapas de procesos, flujos documentales y funciones',
                     hijas=[url(URL_INSTRUMENTO)]),
            pregunta(27, '¿La entidad tiene Fondo Documental Acumulado – FDA?', [SI, NO], None, 'Fondo Documental Acumulado (FDA)',
                     informativa=True, hijas=[texto('metros', 'Cantidad de metros lineales', ('si',), 50)]),
            informativa_multi(28, '¿Qué acciones realizó la entidad para organizar el Fondo Documental Acumulado – FDA durante la vigencia evaluada?',
                              ['Elaboró el inventario del Fondo Documental Acumulado',
                               'Elaboró y aprobó las Tablas de Valoración Documental – TVD',
                               'Tramitó el proceso de convalidación de las Tablas de Valoración Documental – TVD',
                               'Obtuvo el Certificado de Convalidación por el órgano competente',
                               'Implementó las Tablas de Valoración Documental – TVD',
                               'Publicó las Tablas de Valoración Documental – TVD en la página web',
                               'Ninguna de las anteriores', 'No tiene Fondos Documentales Acumulados – FDA'],
                              'Acciones para organizar el Fondo Documental Acumulado'),
            pregunta(29, '¿La entidad cuenta con Tablas de Control de Acceso u otro instrumento documentado que establezca permisos y '
                         'restricciones de acceso a documentos y expedientes según roles y disposiciones legales?', SNP,
                     'Tablas de control de acceso.', 'Tablas de Control de Acceso (TCA)',
                     hijas=[sel('estado', 'Estado del instrumento', ['Formalizado y aplicado', 'Formalizado con aplicación parcial', 'En elaboración']),
                            url('Enlace a las TCA o matriz de permisos, sin exponer información protegida')]),
            pregunta(30, '¿La entidad dispone de un banco terminológico de series, subseries y tipos documentales y lo utiliza para '
                         'normalizar la denominación y descripción de sus documentos?', SN,
                     'Banco terminológico (BANTER).', 'Banco terminológico (BANTER)',
                     hijas=[sel('estado', 'Estado del banco terminológico', ['Elaborado', 'Actualizado', 'Aplicado'], ('si',)),
                            url('Enlace (URL) donde se puede consultar el banco terminológico de series, subseries y tipos documentales', ('si',))]),
         ]},
        {'nombre': 'Producción documental',
         'preguntas': [
            pregunta(31, '¿La entidad establece y aplica criterios y directrices archivísticas, funcionales, administrativos, legales y '
                         'tecnológicos para la creación, diseño y modificación de documentos y formatos, así como para la conformación '
                         'de expedientes y la planificación de los procedimientos de producción documental?', SN,
                     'Proceso o procedimiento de planeación documental o lineamientos de diseño.',
                     'Criterios para la creación y el diseño de documentos',
                     hijas=[url('Enlace al procedimiento de planeación documental o lineamientos de diseño', ('si',))]),
            pregunta(32, '¿La entidad aplica criterios de autenticidad, integridad, identificación, fiabilidad, disponibilidad y control '
                         'de versiones en la creación de documentos electrónicos?', SNP,
                     'Programa específico de normalización de formas y formularios electrónicos.',
                     'Criterios para la creación de documentos electrónicos', hijas=[justificacion()]),
            pregunta(33, '¿La entidad ha definido y aplica criterios técnicos para la reproducción, digitalización o microfilmación de '
                         'documentos, asegurando calidad, identificación y control de las copias?', SNP,
                     'Programa específico de reprografía y evidencias de implementación. No confundir digitalización con preservación '
                     'digital a largo plazo.', 'Reproducción, digitalización o microfilmación',
                     hijas=[sel('estado', 'Estado de los criterios', ['Criterios definidos y aplicados', 'Aplicación parcial', 'En formulación']),
                            multi('tecnologias', 'Tecnologías utilizadas', ['Digitalización', 'Microfilmación', 'Fotocopiado', 'Otras'], otro='Otras')]),
            pregunta(34, '¿La entidad ejecuta las actividades del Programa Específico de Gestión de Documentos Electrónicos previstas en '
                         'su Programa de Gestión de Documentos PGD?', SNP,
                     'Avance de actividades del programa, informes de seguimiento.',
                     'Programa específico de gestión de documentos electrónicos',
                     hijas=[sel('estado', 'Estado del programa', ['Programa en ejecución y seguimiento', 'Ejecución parcial',
                                                                  'Formulado sin ejecución', 'En formulación'], ('parcial',))]),
         ]},
        {'nombre': 'Gestión y trámite',
         'preguntas': [
            pregunta(35, '¿La entidad documentó e implementó el Procedimiento de gestión y trámite en lo relacionado con la ventanilla única?', SNP,
                     None, 'Procedimiento de ventanilla única', hijas=[justificacion()]),
            pregunta(36, '¿La entidad controla la recepción, radicación, distribución y seguimiento de sus comunicaciones oficiales?', SNP,
                     None, 'Control de las comunicaciones oficiales', hijas=[justificacion()]),
            pregunta(37, '¿La entidad dispone de mecanismos documentados para consultar, prestar y recuperar expedientes, y controlar su '
                         'devolución o cierre, preservando las restricciones legales de acceso?', SN,
                     'Registros de consulta y préstamo.', 'Consulta, préstamo y recuperación de expedientes'),
         ]},
        {'nombre': 'Organización',
         'preguntas': [
            pregunta(38, '¿Los expedientes se conforman y organizan conforme a las series documentales y al principio de procedencia?', SN,
                     'Imágenes del almacenamiento y conservación de los expedientes.',
                     'Expedientes conformados por series y principio de procedencia'),
            pregunta(39, '¿La entidad dispone de mecanismos para asegurar la entrega de archivos y la continuidad del conocimiento '
                         'archivístico cuando cambia el personal?', SNP_NA,
                     'Inventarios de entrega y registros de copias de seguridad, acta de entrega de puesto de trabajo o empalme.',
                     'Entrega de archivos y continuidad ante cambios de personal', hijas=[just_na()]),
            pregunta(40, '¿La entidad aplica inventarios documentales y controles de foliación u ordenación, según el soporte, para '
                         'localizar y verificar expedientes?', SNP,
                     'URL del FUID.', 'Inventarios y controles de foliación u ordenación',
                     hijas=[sel('situacion', 'Situación', ['Inventariado y no foliado', 'Foliado y no inventariado'], ('parcial',)),
                            url('Enlace (URL) donde se puede consultar el inventario documental (FUID)')]),
            informativa_unica(41, 'La totalidad de las dependencias de la entidad tienen inventariada la documentación de sus archivos de '
                                  'gestión en el Formato Único de Inventario Documental - FUID:', PORCENTAJES_FUID,
                              'Inventario FUID de los archivos de gestión',
                              hijas=[url('Enlace (URL) donde se pueden consultar los inventarios documentales (FUID) de los archivos de gestión',
                                         ('o1', 'o2', 'o3', 'o4'))]),
            informativa_unica(42, 'La entidad tiene inventariada la totalidad de la documentación de su archivo central en el Formato Único '
                                  'de Inventario Documental - FUID:', PORCENTAJES_FUID, 'Inventario FUID del archivo central'),
            pregunta(43, '¿La entidad aplica criterios normalizados de descripción documental que permitan identificar, localizar y '
                         'recuperar sus unidades documentales, más allá de la elaboración de inventarios?', SN,
                     'Hoja de control, índices electrónicos.', 'Descripción documental normalizada'),
            informativa_multi(44, 'Frente a la Descripción Documental, la entidad durante la vigencia evaluada:',
                              ['Elaboró el Formato Único de Inventario Documental – FUID para la descripción de las unidades documentales en los archivos de gestión',
                               'Elaboró las hojas de control para las unidades documentales complejas o expedientes, en los archivos de gestión',
                               'Elaboró catálogos e índices para las series y subseries documentales de conservación total',
                               'Cuenta con los inventarios de las series documentales relacionadas con derechos humanos',
                               'No realizó procesos de descripción'],
                              'Descripción documental en la vigencia'),
            pregunta(45, '¿La entidad ha identificado documentos en soportes o formatos especiales y aplica medidas diferenciadas para '
                         'su organización, conservación, acceso y preservación?', SN,
                     'Programa específico de documentos especiales, inventarios, procedimientos por soporte y registros de tratamiento.',
                     'Documentos en soportes o formatos especiales',
                     hijas=[sel('estado', 'Estado', ['Identificados y gestionados con medidas diferenciadas',
                                                     'Identificados con medidas parciales', 'En identificación'], ('si',)),
                            multi('soportes', '¿Cuáles?', ['Fotográfico', 'Audiovisual', 'Sonoro', 'Cartográfico', 'Otros'], ('si',), otro='Otros')]),
         ]},
        {'nombre': 'Transferencias documentales',
         'preguntas': [
            pregunta(46, '¿La entidad realiza transferencias documentales primarias conforme a un procedimiento y con inventarios verificados?', SNP,
                     'Cronogramas, plan de transferencias, actas e inventarios de transferencias realizadas.', 'Transferencias primarias',
                     hijas=[justificacion(),
                            multi('tipo', 'Transferencias en la vigencia', ['Primaria de documentos electrónicos', 'Ninguna durante la vigencia']),
                            url('Enlace (URL) donde se puede consultar el procedimiento y el acta o inventario de una transferencia documental realizada')]),
            pregunta(47, '¿La entidad realiza transferencias documentales secundarias conforme a un procedimiento y con inventarios verificados?', SNP,
                     'Cronogramas, plan de transferencias, actas e inventarios de transferencias realizadas.', 'Transferencias secundarias',
                     hijas=[justificacion(),
                            multi('tipo', 'Transferencias en la vigencia', ['Secundaria de documentos electrónicos', 'Ninguna durante la vigencia']),
                            url('Enlace (URL) donde se puede consultar el procedimiento y el acta o inventario de una transferencia documental realizada')]),
            informativa_unica(48, 'En caso de que la entidad realice transferencias secundarias, ¿a qué archivo se efectuó la transferencia documental secundaria?',
                              opciones_lista(['Archivo General de la Nación – AGN', 'Archivo General Departamental',
                                              'Archivo General Municipal', 'Archivo Histórico de Medellín']),
                              'Archivo que recibió la transferencia secundaria', opcional=True,
                              ayuda='Responda solo si la entidad realiza transferencias secundarias.'),
            informativa_unica(49, 'Para la transferencia documental secundaria, ¿elaboró la base de datos con la descripción documental basada en la ISAD-G?',
                              opciones_lista(['Sí, y cuenta con las evidencias',
                                              'No se efectuó ningún proceso de descripción conforme a la ISAD-G']),
                              'Descripción ISAD(G) en la transferencia secundaria', opcional=True,
                              ayuda='Responda solo si la entidad realiza transferencias secundarias.'),
            pregunta(50, '¿La entidad verifica y documenta la integridad, correspondencia y condiciones de los expedientes recibidos en '
                         'las transferencias primarias?', SN,
                     'Imágenes de evidencias.', 'Verificación de los expedientes recibidos en transferencias primarias',
                     hijas=[sel('verifica', 'Verificación', ['Verifica', 'No verifica'], ('si',))]),
            pregunta(51, '¿La entidad tiene formalizado y aplica el procedimiento de transferencia secundaria de fondos de conservación '
                         'permanente al Archivo Histórico de Medellín o al archivo histórico territorial competente, cuando corresponda?', SNP,
                     'Procedimiento, cronograma, inventarios, actas de transferencia.',
                     'Transferencia secundaria al archivo histórico competente',
                     hijas=[sel('estado', 'Estado de las transferencias', ['Cronograma y transferencias ejecutadas',
                                                                           'Procedimiento formalizado con rezago',
                                                                           'Fondos históricos en custodia sin transferencia',
                                                                           'No se han programado transferencias'])]),
         ]},
        {'nombre': 'Disposición final',
         'preguntas': [
            pregunta(52, '¿La entidad aplica las decisiones de disposición final establecidas en las TRD o TVD, una vez cumplidos los '
                         'tiempos de retención documental, y conserva las evidencias que soportan su ejecución?', SN,
                     'Inventarios de los documentos a eliminar, comprobante de publicación de los inventarios a eliminar en la página web, '
                     'comprobante de picado certificado conforme al Sistema de Gestión Ambiental (si aplica), actas y procedimientos de eliminación.',
                     'Aplicación de la disposición final'),
            informativa_unica(53, '¿La entidad realizó eliminación documental durante la vigencia evaluada?',
                              opciones_lista(['Sí, y cuenta con las evidencias',
                                              'No realizó eliminación documental durante la vigencia evaluada',
                                              'No aplica por el poco tiempo de creación de la entidad']),
                              'Eliminación documental en la vigencia'),
            informativa_multi(54, 'Frente a la eliminación documental:',
                              ['Se efectuó aplicando TVD (Tabla de Valoración Documental)',
                               'Se efectuó aplicando TRD (Tablas de Retención Documental)',
                               'No aplicó ningún criterio técnico'],
                              'Criterio técnico de la eliminación documental', opcional=True,
                              ayuda='Responda solo si la entidad realizó eliminación documental.'),
            informativa_unica(55, 'Frente a la eliminación documental realizada durante la vigencia evaluada, ¿se presentaron observaciones '
                                  'de la ciudadanía a los inventarios de eliminación publicados?',
                              [SI, NO, NA_ELIMINACION], 'Observaciones de la ciudadanía a los inventarios de eliminación',
                              criterio='Observaciones radicadas por la ciudadanía, solicitud y concepto técnico.',
                              hijas=[url('Enlace (URL) donde se puede consultar el concepto técnico emitido por el Consejo Distrital de '
                                         'Archivos o la instancia competente sobre las observaciones presentadas', ('si',))]),
            pregunta(56, '¿La entidad cuenta con las evidencias del proceso de eliminación documental realizado durante la vigencia evaluada?',
                     [NO, SI, PARCIAL, NA_ELIMINACION],
                     'RUSD, CCD, acta de eliminación, inventarios documentales y comprobante de publicación de los inventarios en la página web.',
                     'Evidencias de la eliminación documental',
                     hijas=[url('Enlace (URL) donde se pueden consultar las evidencias: Registro Único de Series Documentales (RUSD), '
                                'Cuadro de Clasificación Documental (CCD), acta de eliminación e inventarios de los documentos eliminados')]),
         ]},
        {'nombre': 'Preservación',
         'preguntas': [
            pregunta(57, '¿Los espacios de archivo cuentan con condiciones adecuadas de almacenamiento, estantería y control de acceso?', SNP,
                     'Evidencias de verificación o seguimiento de las condiciones físicas.',
                     'Condiciones de almacenamiento, estantería y control de acceso'),
            pregunta(58, '¿La entidad aplica medidas de conservación preventiva y de prevención y atención de emergencias para sus documentos físicos?', SNP,
                     'Sistema Integrado de Conservación (SIC), plan y acciones de conservación y emergencias según riesgos, informes de '
                     'implementación de los programas del SIC.', 'Conservación preventiva y atención de emergencias'),
            # Cada actividad se responde No / Sí / Parcialmente y la pregunta vale el promedio de las actividades.
            # La opción «No realizó actividades de conservación documental de los soportes físicos» no va como fila:
            # se expresa respondiendo No en todas.
            pregunta(59, 'Frente a la conservación documental de los soportes físicos, la entidad durante la vigencia evaluada:', SNP,
                     None, 'Actividades de conservación de los soportes físicos', tipo='matriz',
                     filas=['Realizó capacitación y sensibilización en referencia a la conservación documental (Cronograma)',
                            'Realizó mantenimiento a los sistemas de almacenamiento e instalaciones físicas (reparación locativa, limpieza)',
                            'Realizó saneamiento ambiental de áreas de archivo (fumigación, desinfección, desratización, desinsectación)',
                            'Realizó monitoreo y control (con equipos de medición) de las condiciones ambientales',
                            'Realizó almacenamiento y re-almacenamiento en unidades adecuadas (cajas, carpetas, estantería)',
                            'Realizó actividades de prevención de emergencias y atención de desastres en archivos']),
            pregunta(60, '¿La entidad cuenta con depósitos de archivo con la capacidad de almacenamiento suficiente de acuerdo a sus necesidades?', SNP,
                     'Informe de depósitos de archivo y su capacidad.', 'Capacidad de los depósitos de archivo',
                     hijas=[multi('capacidad', 'Capacidad de recepción', ['Con capacidad de recepción', 'Sin capacidad de recepción', 'Otros'], otro='Otros')]),
            pregunta(61, '¿Los documentos presentan situación de riesgo ocasionada por fenómenos naturales?', SNP,
                     None, 'Riesgo por fenómenos naturales',
                     hijas=[texto('cuales', 'Especifique cuáles', ('si',)), url('Enlace (URL) de la evidencia', ('si',))]),
            pregunta(62, '¿Los documentos presentan situación de riesgo ocasionada por otras razones?', [SI, NO],
                     None, 'Riesgo por otras razones', informativa=True,
                     hijas=[texto('cuales', 'Especifique cuáles', ('si',)), url('Enlace (URL) de la evidencia', ('si',))]),
            pregunta(63, '¿La entidad verifica periódicamente la integridad y disponibilidad de sus documentos y expedientes electrónicos, '
                         'y controla sus formatos y el riesgo de obsolescencia conforme al Plan de Preservación Digital a Largo Plazo?', SNP,
                     'Informes de seguimiento e implementación del plan de preservación.',
                     'Integridad, formatos y obsolescencia de los documentos electrónicos',
                     hijas=[multi('acciones', 'Acciones que aplica', ['Verificación de integridad', 'Identificación y control de formatos',
                                                                     'Migración o normalización', 'Copias en ubicaciones distintas',
                                                                     'Repositorio de preservación', 'Otra'], otro='Otra')]),
         ]},
        {'nombre': 'Valoración documental',
         'preguntas': [
            pregunta(64, '¿La entidad identifica sus documentos vitales o esenciales y aplica medidas específicas para protegerlos y '
                         'recuperarlos ante emergencias o interrupciones?', SN,
                     'Programa específico de documentos vitales o esenciales, informes de implementación.',
                     'Documentos vitales o esenciales'),
         ]},
    ]},
    {'clave': 'tecnologico', 'num': 3, 'nombre': 'Tecnológico', 'peso': 20, 'subcomponentes': [
        {'nombre': 'Articulación tecnológica',
         'preguntas': [
            pregunta(65, '¿El Sistema de Gestión de Documentos Electrónicos de Archivo (SGDEA) de la entidad se encuentra articulado con '
                         'la Política de Archivos y Gestión Documental, el PGD, el PINAR, el SIC, TRD, TVD, y los demás instrumentos '
                         'archivísticos aplicables según las prioridades institucionales y las responsabilidades de Gestión Documental y '
                         'Tecnologías de la Información?', SNP,
                     'Manual de procedimiento del SGDEA.', 'Articulación del SGDEA con los instrumentos archivísticos',
                     hijas=[multi('instrumentos', 'Instrumentos con los que está articulado',
                                  ['Cuadro de Clasificación Documental (CCD)', 'Tablas de Retención Documental (TRD)',
                                   'Programa de Gestión Documental (PGD)', 'Plan Institucional de Archivos (PINAR)',
                                   'Formato Único de Inventario Documental (FUID)', 'Tablas de Control de Acceso (TCA)',
                                   'Banco Terminológico (BANTER)', 'Índices de Gestión de la Información Pública (IGIP)',
                                   'Sistema Integrado de Conservación (SIC)', 'Tablas de Valoración Documental (TVD)',
                                   'Modelo de Requisitos Electrónicos (MOREQ)'])]),
            pregunta(66, '¿La entidad documenta y valida las migraciones o transferencias de documentos entre plataformas para evitar '
                         'pérdida de estructura, obsolescencia, metadatos o contexto?', SNP,
                     'Protocolos de migración, controles de integridad y actas de validación.',
                     'Migraciones entre plataformas documentadas y validadas', hijas=[justificacion()]),
         ]},
        {'nombre': 'Implementación de un Sistema de Gestión de Documentos Electrónicos de Archivo (SGDEA)',
         'preguntas': [
            pregunta(67, '¿La entidad cuenta con un SGDEA para la administración, trámite y preservación de sus expedientes y documentos '
                         'electrónicos que responde a las necesidades de la entidad?', SNP,
                     'Enlace del SGDEA.', 'SGDEA que responde a las necesidades de la entidad',
                     hijas=[url('Enlace (URL) del SGDEA'),
                            justificacion(etiqueta='Justifique por qué la respuesta es Parcialmente')]),
            pregunta(68, '¿El Sistema de Gestión de Documentos Electrónicos de Archivo (SGDEA) de la entidad cuenta con todos los '
                         'parámetros establecidos por el Modelo de Requisitos Electrónicos (MOREQ)?', SNP,
                     'MoReq, manual de procesos y procedimientos del SGDEA.', 'SGDEA conforme al MoReq', hijas=[justificacion()]),
            informativa_multi(69, 'Frente a la gestión de documentos electrónicos en los procesos, procedimientos, trámites o servicios, '
                                  'la entidad durante la vigencia evaluada:',
                              ['Identificó los documentos electrónicos que hacen parte del flujo documental en desarrollo de los procesos, procedimientos, trámites y servicios',
                               'Definió esquemas de validación y metadatos, para los documentos electrónicos en los procesos, procedimientos, trámites o servicios automatizados',
                               'Elaboró el modelo de requisitos para la gestión de documentos electrónicos',
                               'Ninguna de las anteriores'],
                              'Gestión de documentos electrónicos en procesos y trámites'),
            pregunta(70, '¿Los sistemas que gestionan documentos físicos y electrónicos de archivo aplican controles de acceso según roles '
                         'y la clasificación de la información (pública, clasificada o reservada)?', SN,
                     'Índice de información clasificada y reservada, tablas de control de acceso.',
                     'Controles de acceso por roles y clasificación de la información'),
            pregunta(71, '¿La entidad realiza respaldos de los documentos electrónicos de archivo y cuenta con procedimientos probados de '
                         'recuperación, respuesta a incidentes y continuidad ante pérdida, alteración, acceso no autorizado, '
                         'indisponibilidad o código malicioso?', SN,
                     'Procedimiento de copias de seguridad y respaldo.', 'Respaldos, recuperación y continuidad',
                     hijas=[sel('frecuencia', '¿Con qué frecuencia se hacen los respaldos?', ['Diaria', 'Semanal', 'Mensual', 'Otra'], ('si',), otro='Otra'),
                            texto('donde', '¿Dónde se almacena la información del respaldo?', ('si',))]),
            pregunta(72, '¿La entidad identifica los sistemas de información que producen o gestionan documentos de archivo y, cuando existe '
                         'intercambio entre ellos (trámites compartidos), dispone de mecanismos de interoperabilidad para transferir '
                         'documentos y metadatos conservando identificación, estructura, contexto, integridad y trazabilidad?', SNP,
                     'Inventario de sistemas y relación de cuáles son interoperables entre sí.',
                     'Interoperabilidad entre sistemas de información', hijas=[justificacion()]),
            informativa_multi(73, 'Para el almacenamiento de los documentos que se gestionan a través del Sistema de Gestión de documentos '
                                  'electrónicos de archivo - SGDEA, la entidad cuenta con:',
                              ['Sistema de Preservación Digital', 'Almacenamiento en la nube', 'Repositorios digitales', 'No cuenta'],
                              'Almacenamiento de los documentos del SGDEA'),
            pregunta(74, '¿La entidad realiza seguimiento y evaluación periódica de la gestión de documentos electrónicos y del SGDEA, '
                         'con indicadores o informes que permitan corregir desviaciones y planear mejoras?', SN,
                     'Informes, indicadores y planes de mejora.', 'Seguimiento a la gestión de documentos electrónicos y al SGDEA'),
         ]},
        {'nombre': 'Firmas digitales o electrónicas',
         'preguntas': [
            pregunta(75, '¿La entidad tiene implementadas firmas electrónicas y/o digitales en la producción, trámite y gestión de sus documentos?', SNP,
                     'Acto administrativo (resolución, política o procedimiento) que adopta y regula el uso de firmas electrónicas o '
                     'digitales; contrato, orden de compra o certificado vigente con la entidad de certificación digital (solo si usa '
                     'firma digital); muestra de documentos firmados en la que se pueda validar la firma; inclusión de las firmas en el '
                     'PGD, en el SIC (componente de preservación digital) o en el modelo de requisitos del SGDEA; listado de '
                     'funcionarios autorizados para firmar y de los tipos documentales que se firman electrónicamente.',
                     'Firmas electrónicas o digitales',
                     ayuda='Sí, firma digital: usa firma con certificado digital emitido por una entidad de certificación acreditada ante '
                           'ONAC. Sí, firma electrónica: usa otros mecanismos, como usuario y contraseña, códigos o firma en el SGDEA, y '
                           'tiene una política o acto que los regula. Ambas: usa firma digital y firma electrónica según el tipo de '
                           'documento o trámite. Parcialmente: las usa solo en algunas dependencias o procesos, o sin un acto '
                           'administrativo que las regule. No: los documentos se firman solo de forma manuscrita.'),
            pregunta(76, '¿En qué procesos o tipos de documentos se usan las firmas electrónicas y/o digitales? Por ejemplo: actos '
                         'administrativos, comunicaciones oficiales, contratos o historias laborales.', [], None,
                     'Procesos o documentos con firma electrónica o digital', tipo='texto', informativa=True, opcional=True,
                     ayuda='Responda solo si la entidad usa firmas electrónicas o digitales.'),
         ]},
        {'nombre': 'Gestión de metadatos',
         'preguntas': [
            pregunta(77, '¿La entidad cuenta con un esquema de metadatos aprobado para sus documentos y expedientes electrónicos?', SNP,
                     'Esquema o política de metadatos, acta del Comité Institucional de Gestión y Desempeño que lo aprueba y su '
                     'inclusión en el PGD o en el modelo de requisitos del SGDEA.', 'Esquema de metadatos aprobado',
                     hijas=[sel('estado', 'Estado del esquema', ['Aprobado e implementado', 'Aprobado pero sin implementar', 'En elaboración'], ('parcial',))]),
         ]},
        {'nombre': 'Índice electrónico',
         'preguntas': [
            pregunta(78, '¿Los documentos electrónicos de archivo se capturan e incorporan a expedientes electrónicos según la TRD, con '
                         'índice electrónico, disposición final, metadatos definidos en un esquema aprobado y mecanismos de autenticidad '
                         'e integridad?', SNP,
                     'Esquema de metadatos aprobado, expediente con índice electrónico y mecanismos de autenticidad.',
                     'Expedientes electrónicos con índice electrónico',
                     hijas=[texto('elementos', '¿Qué elementos aplica la entidad?')]),
         ]},
    ]},
    {'clave': 'cultura', 'num': 4, 'nombre': 'Cultura archivística', 'peso': 20, 'subcomponentes': [
        {'nombre': 'Gestión del conocimiento',
         'preguntas': [
            pregunta(79, '¿La entidad utiliza los documentos y archivos para la gestión del conocimiento, la innovación y la memoria '
                         'pública, articulándolos con las políticas institucionales aplicables?', SNP,
                     'Informe de seguimiento e implementación de las políticas institucionales.',
                     'Archivos para la gestión del conocimiento y la memoria', hijas=[justificacion()]),
            pregunta(80, '¿La entidad desarrolla actividades de sensibilización o formación sobre la importancia de los archivos y la memoria institucional?', SN,
                     'Asistencias a las actividades de sensibilización o formación.', 'Sensibilización sobre archivos y memoria institucional'),
            pregunta(81, '¿La entidad articuló los temas de gestión documental con el Plan Institucional de Capacitación?', SNP,
                     'Plan de capacitación, registros de participación y evaluación.',
                     'Gestión documental en el Plan Institucional de Capacitación', hijas=[justificacion()]),
            pregunta(82, '¿La entidad evalúa los resultados de la capacitación específica en gestión documental y ajusta sus contenidos '
                         'según las necesidades detectadas?', SN,
                     'Evaluaciones de las capacitaciones.', 'Evaluación de la capacitación en gestión documental'),
            informativa_multi(83, 'Frente a la documentación de carácter histórico, la entidad:',
                              ['Cuenta con documentos en la fase de archivo histórico',
                               'Generó acciones para la conformación del archivo histórico',
                               'Generó acciones para la conservación y preservación de los documentos de carácter histórico',
                               'Ha generado acciones para promover y divulgar la información con fines culturales, de los documentos de carácter histórico',
                               'Ninguna de las anteriores',
                               'No aplica porque no cuenta con documentación de carácter histórico'],
                              'Acciones sobre la documentación de carácter histórico'),
         ]},
        {'nombre': 'Rendición de cuentas',
         'preguntas': [
            pregunta(84, 'Mencione los temas sobre los cuales la entidad publicó y divulgó información en los espacios de participación '
                         'ciudadana y/o rendición de cuentas, durante la vigencia evaluada (Los aspectos que dan cuenta del cumplimiento '
                         'en gestión documental y administración de archivos):', [], None,
                     'Temas divulgados en participación ciudadana y rendición de cuentas', tipo='texto', informativa=True),
            pregunta(85, '¿La entidad incorpora necesidades de la ciudadanía y de los grupos de valor en sus acciones de acceso y '
                         'divulgación documental, articuladas con las políticas institucionales aplicables?', SNP,
                     'Mecanismos de participación o retroalimentación.', 'Necesidades de la ciudadanía en el acceso y la divulgación',
                     hijas=[justificacion(('no', 'si', 'parcial'), requerido=False)]),
         ]},
        {'nombre': 'Protección del ambiente',
         'preguntas': [
            pregunta(86, '¿La entidad aplica medidas para reducir el impacto ambiental asociado a la producción y gestión de documentos?', SNP,
                     'Acciones verificables de uso racional de papel y otros recursos.', 'Reducción del impacto ambiental',
                     hijas=[justificacion(('no', 'si', 'parcial'), requerido=False)]),
            pregunta(87, '¿La entidad realiza seguimiento a medidas de uso eficiente de papel, insumos y recursos asociados a la gestión documental?', SNP,
                     'Indicadores o registros de consumo y acciones de mejora.', 'Seguimiento al uso eficiente de papel e insumos',
                     hijas=[justificacion(('no', 'si', 'parcial'), requerido=False)]),
         ]},
    ]},
    {'clave': 'ddhh_bic', 'num': 5, 'nombre': 'Derechos humanos y bienes de interés cultural', 'peso': 20, 'subcomponentes': [
        {'nombre': 'Archivos de derechos humanos, derecho internacional humanitario, memoria y paz',
         'preguntas': [
            pregunta(88, '¿La entidad conoce el «Protocolo de gestión documental de los archivos referidos a las graves y manifiestas '
                         'violaciones a los Derechos Humanos e infracciones al Derecho Internacional Humanitario, ocurridas con ocasión del '
                         'conflicto armado interno» y ha oficializado su implementación?',
                     [NO, ('parcial', 'Sí, lo conoce pero no ha oficializado su implementación'),
                      ('si', 'Sí, lo conoce y ha oficializado su implementación')],
                     'Acta de comité, plan de trabajo u otro documento que oficialice la implementación del Protocolo.',
                     'Protocolo de gestión documental de archivos de DD. HH. y DIH', tipo='unica',
                     hijas=[texto('oficializacion', 'Indique de qué manera se ha oficializado la implementación del Protocolo (por ejemplo, '
                                                    'acta del Comité Institucional de Gestión y Desempeño o plan de trabajo)', ('si',)),
                            url('Enlace (URL) donde se puede consultar el soporte', ('si',)),
                            justificacion(('no',), 'Acciones que la entidad prevé realizar para conocer y formalizar la implementación del Protocolo')]),
            pregunta(89, '¿La entidad ha llevado a cabo actividades de identificación y localización en su(s) fondo(s) documental(es) de '
                         'archivos de DD.HH., DIH, paz y reconciliación, aplicando los criterios de identificación definidos en el '
                         'Protocolo y en el Acuerdo 001 de 2024 del AGN?', SNP,
                     'Documento técnico o informe de resultados de la identificación y listado de series, subseries o asuntos identificados.',
                     'Identificación de archivos de DD. HH., DIH, paz y reconciliación',
                     ayuda='La identificación debe permitir a la entidad generar el listado de series, subseries documentales o asuntos '
                           'que cumplan al menos un criterio de identificación.',
                     hijas=[url('Enlace (URL) donde se puede consultar la evidencia del proceso de identificación (documento técnico o '
                                'informe de resultados) y el listado de series, subseries o asuntos que cumplen al menos un criterio'),
                            justificacion(('no',), 'Razones (si respondió No)')]),
            pregunta(90, '¿La entidad ha ajustado sus inventarios documentales, indicando en el área de «Notas» del FUID las unidades '
                         'documentales identificadas como archivos de DD.HH., DIH, paz y reconciliación?', [NO, SI, PARCIAL, NA_DDHH],
                     'Inventarios documentales (FUID) con la anotación en el área de «Notas».',
                     'Inventarios FUID ajustados con archivos de DD. HH.',
                     hijas=[url('Enlace (URL) donde se pueden consultar los inventarios documentales (FUID) ajustados')]),
            pregunta(91, '¿La entidad ha ajustado o actualizado en las Tablas de Retención Documental (TRD) y en las Tablas de Valoración '
                         'Documental (TVD) la valoración, los tiempos de retención y la disposición final de las series, subseries o '
                         'asuntos identificados como archivos de DD.HH., DIH, paz y reconciliación?', [NO, SI, PARCIAL, NA_DDHH],
                     'TRD o TVD ajustadas, fichas de valoración y acto de aprobación o convalidación.',
                     'TRD y TVD ajustadas para archivos de DD. HH.',
                     hijas=[url('Enlace (URL) donde se pueden consultar las TRD o TVD ajustadas y su acto de aprobación o convalidación')]),
            pregunta(92, '¿La entidad ha inscrito las series o subseries documentales identificadas como relativas a DD.HH., DIH, paz y '
                         'reconciliación en el Registro Especial de Archivos de Derechos Humanos (READH) ante el Centro Nacional de '
                         'Memoria Histórica, según lo establecido en la Circular Externa AGN 002 de 2020?', [NO, SI, PARCIAL, NA_DDHH],
                     'Constancia o certificado de inscripción en el READH expedido por el Centro Nacional de Memoria Histórica.',
                     'Inscripción en el READH',
                     hijas=[url('Enlace (URL) donde se puede consultar la constancia o certificado de inscripción en el READH'),
                            justificacion(('no',), 'Razones (si respondió No)')]),
            pregunta(93, '¿La entidad aplica medidas de protección para documentos de valor patrimonial o relacionados con derechos '
                         'humanos, memoria y paz, cuando corresponde?', SNP,
                     'Medidas de protección, acceso y conservación según la naturaleza documental.',
                     'Protección de documentos patrimoniales y de DD. HH.', hijas=[justificacion()]),
            pregunta(94, '¿Los acervos patrimoniales custodiados incorporan archivos vinculados con la memoria del conflicto armado, los '
                         'derechos humanos o procesos de interés histórico local del Distrito de Medellín, y se gestionan con los '
                         'controles de acceso y protección aplicables?', SNP,
                     'Inventarios temáticos, protocolos de consulta, clasificación de acceso y medidas de no revictimización.',
                     'Acervos de memoria del conflicto y DD. HH. con controles de acceso',
                     hijas=[sel('identificacion', 'Estado de identificación', ['Identificados', 'En proceso de identificación', 'No identificados']),
                            sel('protocolos', 'Protocolos de acceso', ['Protocolo institucional específico de DD. HH. y memoria',
                                                                      'Aplicación de reglas generales de acceso', 'En formulación',
                                                                      'Sin protocolo'])]),
         ]},
        {'nombre': 'Bienes de Interés Cultural de Carácter Documental Archivístico (BIC-CDA)',
         'preguntas': [
            pregunta(95, '¿La entidad dispone de personal con competencias especializadas para gestionar fondos documentales de valor '
                         'histórico o BIC-CDA?', SNP_NA,
                     'Perfiles, asignación de funciones y soportes de competencias.',
                     'Personal especializado para fondos históricos o BIC-CDA',
                     hijas=[multi('modalidad', 'Modalidad de atención', ['Personal de planta especializado',
                                                                        'Contratación externa por prestación de servicios',
                                                                        'Personal técnico de archivo general sin especialización',
                                                                        'No cuenta con personal asignado']),
                            multi('perfiles', 'Precise los perfiles', ['Conservación', 'Restauración', 'Archivística histórica', 'Paleografía'])]),
            pregunta(96, '¿La entidad ha identificado e inventariado los fondos o documentos de especial valor histórico, cultural, social, '
                         'científico, de Derechos Humanos (DDHH), Derecho Internacional Humanitario (DIH) o de conservación permanente, '
                         'bajo su custodia, control o responsabilidad?', SNP,
                     'Inventarios, estudios de valoración patrimonial, TRD, TVD, CCD y soportes de identificación.',
                     'Fondos de especial valor identificados e inventariados',
                     hijas=[multi('situacion', 'Situación de la identificación', ['Cuentan con estudio de valoración patrimonial formalizado',
                                                                                  'Están identificados en TRD, TVD o CCD',
                                                                                  'Identificados empíricamente sin acto administrativo de valoración',
                                                                                  'En proceso de identificación'], ('parcial',))]),
            pregunta(97, '¿La entidad tiene criterios documentados para identificar, valorar y gestionar fondos documentales con posible interés patrimonial?', SNP,
                     'Criterios de identificación, inventarios y registros de valoración.',
                     'Criterios para fondos con posible interés patrimonial', hijas=[justificacion()]),
            pregunta(98, '¿Los acervos patrimoniales o BIC-CDA de la entidad se encuentran organizados y descritos mediante instrumentos y '
                         'estándares de descripción archivística aplicables?', SNP_NA,
                     'Inventarios normalizados, guías, catálogos, instrumentos descriptivos.',
                     'Organización y descripción de acervos patrimoniales o BIC-CDA',
                     hijas=[sel('cobertura', 'Cobertura de descripción', ['Total', 'Parcialmente', 'Iniciado', 'Solo FUID ordinario o sin inventariar']),
                            multi('estandares', 'Indique los estándares utilizados, cuando aplique', ['ISAD(G)', 'ISDIAH', 'ISAAR(CPF)', 'Otros'],
                                  otro='Otros'),
                            just_na()]),
            pregunta(99, '¿La entidad aplica acciones periódicas de conservación preventiva, restauración o intervención técnica sobre sus '
                         'acervos patrimoniales o BIC-CDA?', SNP,
                     'Plan de conservación, diagnósticos, registros de intervención, bitácoras ambientales e inspecciones.',
                     'Conservación de acervos patrimoniales o BIC-CDA',
                     hijas=[multi('acciones', 'Acciones implementadas', ['Plan formalizado con intervenciones periódicas',
                                                                        'Limpieza y monitoreo ambiental puntuales',
                                                                        'Diagnóstico de deterioro sin intervenciones', 'Ninguna acción']),
                            sel('monitoreo', '¿Se miden temperatura, humedad relativa y plagas? ¿Cómo?',
                                ['Sí, con equipos y bitácoras', 'Parcialmente', 'No'],
                                (('acciones', 'Limpieza y monitoreo ambiental puntuales'),))]),
            pregunta(100, '¿La entidad dispone de copias digitales de seguridad y estrategias de preservación digital a largo plazo para '
                          'sus documentos históricos o BIC-CDA, cuando corresponda?', SNP,
                     'Inventarios de copias, especificaciones técnicas, repositorios, procedimientos de consulta y plan de preservación digital.',
                     'Copias digitales y preservación de documentos históricos o BIC-CDA',
                     hijas=[sel('digitalizacion', 'Estado de digitalización', ['100 % con repositorio seguro', 'Digitalizados parcialmente',
                                                                              'Proyecto de digitalización en curso', 'No digitalizados']),
                            sel('consulta', '¿La consulta se realiza prioritariamente sobre copias digitales para reducir la manipulación del original?',
                                ['Sí', 'Parcialmente', 'No'],
                                tuple(('digitalizacion', e) for e in ['100 % con repositorio seguro', 'Digitalizados parcialmente',
                                                                       'Proyecto de digitalización en curso']))]),
            pregunta(101, '¿La entidad ha adelantado gestiones o trámites de postulación, inclusión o declaratoria de sus acervos '
                          'patrimoniales en la Lista Indicativa de Candidatos a Bienes de Interés Cultural (LICBIC-CDA) o en el Registro '
                          'BIC-CDA ante las autoridades competentes?', SNP,
                     'Resoluciones, actos de declaratoria, constancias de inclusión o radicados de postulación.',
                     'Trámites ante la LICBIC-CDA o el Registro BIC-CDA',
                     hijas=[sel('tramite', 'Estado del trámite', ['Solicitud de inclusión en la LICBIC-CDA', 'Solicitud de subsanación de requisitos',
                                                                  'Rechazo por incumplimiento de subsanación', 'Concepto favorable del Consejo Territorial de Archivos',
                                                                  'Inclusión en la Lista Indicativa de Candidatos', 'Solicitud de elaboración del PEMP (si se requiere)',
                                                                  'Solicitud de subsanación del PEMP', 'Aprobación del PEMP',
                                                                  'Acto administrativo de inclusión en la LICBIC-CDA, aprobación del PEMP y declaratoria del BIC-CDA',
                                                                  'No ha iniciado trámites']),
                            url('Enlace (URL) donde se puede consultar el acto, registro, constancia o radicado del trámite BIC-CDA')]),
            pregunta(102, '¿La entidad ha formulado, aprobado o implementado un Plan Especial de Manejo y Protección de Carácter '
                          'Documental Archivístico (PEMP-CDA), cuando corresponde?', SNP,
                     'Documento del plan, acto de aprobación, informes de implementación o soportes de formulación.',
                     'Plan Especial de Manejo y Protección (PEMP-CDA)',
                     hijas=[sel('estado', 'Estado del PEMP-CDA', ['Aprobado e implementado', 'Aprobado sin implementación completa',
                                                                  'En formulación o actualización', 'No cuenta con PEMP-CDA'])]),
            informativa_unica(103, '¿La autoridad competente ha autorizado la salida de algún BIC-CDA de la entidad?',
                              [SI, ('no', 'No se han presentado actuaciones de salida'), ('na', 'No aplica (la entidad no posee BIC-CDA)')],
                              'Autorización de salida de BIC-CDA',
                              criterio='Acto administrativo de autorización de salida emitido por la autoridad competente.',
                              hijas=[url('Enlace (URL) donde se puede consultar el acto administrativo de autorización de salida del BIC-CDA', ('si',))]),
            pregunta(104, '¿La entidad desarrolla programas de divulgación, proyección social o pedagogía orientados a la visibilización '
                          'y puesta en valor de sus acervos documentales históricos y BIC-CDA ante la ciudadanía de Medellín?', SNP_NA,
                     'Programas, cronogramas, publicaciones, registros de actividades y medidas de acceso.',
                     'Divulgación de acervos históricos y BIC-CDA',
                     hijas=[multi('actividades', 'Tipo y frecuencia de actividades', ['Exposiciones físicas o virtuales', 'Publicaciones',
                                                                                     'Guías pedagógicas', 'Talleres de memoria',
                                                                                     'Actividades esporádicas en fechas conmemorativas', 'Ninguna']),
                            just_na()]),
         ]},
    ]},
]


# ----- Enlaces de evidencia -----------------------------------------------------------
# Preguntas a las que el documento de preguntas agrega «Campo URL (http/https); permitir «Enlace no disponible»;
# no adjuntar archivos; no puntuable» después del criterio de verificación. El enlace se pide con Sí y, si la
# pregunta la tiene, con Parcialmente; va antes de la justificación.
ENLACES_EVIDENCIA = {
    32: 'Enlace (URL) donde se puede consultar el programa de normalización de formas y formularios electrónicos',
    34: 'Enlace (URL) donde se pueden consultar el avance de las actividades del programa y los informes de seguimiento',
    38: 'Enlace (URL) donde se pueden consultar las imágenes del almacenamiento y la conservación de los expedientes',
    39: 'Enlace (URL) donde se pueden consultar los inventarios de entrega, los registros de copias de seguridad o las actas de '
        'entrega del puesto de trabajo o empalme',
    43: 'Enlace (URL) donde se pueden consultar la hoja de control o los índices electrónicos',
    50: 'Enlace (URL) donde se pueden consultar las imágenes de las evidencias',
    52: 'Enlace (URL) donde se pueden consultar los inventarios, actas y soportes de la eliminación documental',
    57: 'Enlace (URL) donde se pueden consultar las evidencias de verificación o seguimiento de las condiciones físicas',
    58: 'Enlace (URL) donde se pueden consultar el SIC, el plan de conservación y emergencias y los informes de implementación',
    64: 'Enlace (URL) donde se pueden consultar el programa de documentos vitales o esenciales y sus informes de implementación',
    65: 'Enlace (URL) donde se puede consultar el manual de procedimiento del SGDEA',
    66: 'Enlace (URL) donde se pueden consultar los protocolos de migración, los controles de integridad y las actas de validación',
    68: 'Enlace (URL) donde se pueden consultar los requisitos (MoReq) y el manual de procesos y procedimientos del SGDEA',
    70: 'Enlace (URL) donde se pueden consultar el índice de información clasificada y reservada y las tablas de control de acceso',
    72: 'Enlace (URL) donde se puede consultar el inventario de sistemas y su interoperabilidad',
    74: 'Enlace (URL) donde se pueden consultar los informes, indicadores y planes de mejora',
    75: 'Enlace (URL) donde se pueden consultar el acto administrativo que regula el uso de firmas electrónicas o digitales y '
        'sus soportes',
    77: 'Enlace (URL) donde se pueden consultar el esquema o la política de metadatos y el acta que lo aprueba',
    78: 'Enlace (URL) donde se pueden consultar el esquema de metadatos, el expediente con índice electrónico y los mecanismos '
        'de autenticidad',
    79: 'Enlace (URL) donde se puede consultar el informe de seguimiento e implementación de las políticas institucionales',
    80: 'Enlace (URL) donde se pueden consultar las asistencias a las actividades de sensibilización o formación',
    82: 'Enlace (URL) donde se pueden consultar las evaluaciones de las capacitaciones',
    85: 'Enlace (URL) donde se pueden consultar los mecanismos de participación o retroalimentación',
    87: 'Enlace (URL) donde se pueden consultar los indicadores o registros de consumo y las acciones de mejora',
    93: 'Enlace (URL) donde se pueden consultar las medidas de protección, acceso y conservación',
    97: 'Enlace (URL) donde se pueden consultar los criterios de identificación, los inventarios y los registros de valoración',
    98: 'Enlace (URL) donde se pueden consultar los inventarios, guías, catálogos o instrumentos descriptivos',
    99: 'Enlace (URL) donde se pueden consultar el plan de conservación, los registros de intervención y las bitácoras ambientales',
    100: 'Enlace (URL) donde se pueden consultar los inventarios de copias, los repositorios y el plan de preservación digital',
}


def _agregar_enlace(p, etiqueta):
    if any(h['tipo'] == 'url' for h in p['hijas']):
        return
    codigos = {c for c, _ in p['opciones']}
    hija = url(etiqueta, ('si', 'parcial') if 'parcial' in codigos else ('si',))
    pos = next((i for i, h in enumerate(p['hijas']) if h['id'] in ('just', 'just_na')), len(p['hijas']))
    p['hijas'].insert(pos, hija)


# ----- Índices y utilidades ----------------------------------------------------------
def _indexar():
    preguntas = []
    for comp in COMPONENTES:
        for sub in comp['subcomponentes']:
            for p in sub['preguntas']:
                p['componente'] = comp['clave']
                p['subcomponente'] = sub['nombre']
                if p['n'] in ENLACES_EVIDENCIA:
                    _agregar_enlace(p, ENLACES_EVIDENCIA[p['n']])
                for h in p['hijas']:
                    h['campo'] = f"{p['campo']}_{h['id']}"
                    h['show'] = ','.join(f"{p['campo']}_{c[0]}={c[1]}" if isinstance(c, tuple) else f"{p['campo']}={c}"
                                         for c in h['cuando'])
                preguntas.append(p)
    return preguntas


PREGUNTAS = _indexar()
POR_CAMPO = {p['campo']: p for p in PREGUNTAS}
TOTAL_PREGUNTAS = len(PREGUNTAS)
PREGUNTAS_PUNTUABLES = [p for p in PREGUNTAS if not p['informativa']]
assert [p['n'] for p in PREGUNTAS] == list(range(1, 105)), 'La numeración de las preguntas debe ir de 1 a 104'


def definicion(respuestas):
    """Cuestionario con el que se envió un diagnóstico: este módulo, el de 72 preguntas o None (formularios anteriores)."""
    if not isinstance(respuestas, dict):
        return None
    if respuestas.get('version') == VERSION:
        return sys.modules[__name__]
    if cuestionario_v04.es_v04(respuestas):
        return cuestionario_v04
    return None


def es_actual(respuestas):
    """Diagnóstico enviado con el cuestionario vigente."""
    return isinstance(respuestas, dict) and respuestas.get('version') == VERSION


def es_estructurado(respuestas):
    """Diagnóstico con preguntas numeradas (cuestionario vigente o de 72 preguntas)."""
    return definicion(respuestas) is not None


def etiqueta_opcion(p, codigo):
    if isinstance(codigo, list):
        etiquetas = dict(p['opciones'])
        return '; '.join(etiquetas.get(c, c) for c in codigo if c)
    if p.get('tipo') == 'texto':
        return codigo or ''
    return dict(p['opciones']).get(codigo, codigo or '')


def puntaje_pregunta(p, respuestas):
    """0, 0,5 o 1; None si es informativa, no aplica, no se respondió o se excluye."""
    if p.get('informativa'):
        return None
    codigo = respuestas.get(p['campo'], '')
    if p['excluir']:
        hija, valor = p['excluir']
        if respuestas.get(f"{p['campo']}_{hija}") == valor:
            return None
    if p.get('filas'):
        filas = [PUNTOS.get(respuestas.get(f"{p['campo']}_{i}", '')) for i in range(len(p['filas']))]
        if filas and all(v is not None for v in filas):
            return sum(filas) / len(filas)
    return PUNTOS.get(codigo) if isinstance(codigo, str) else None


def codigo_matriz(p, respuestas):
    """Respuesta resumida de una pregunta en tabla: Sí si todas las filas son Sí, No si todas son No; si no, Parcialmente."""
    codigos = [respuestas.get(f"{p['campo']}_{i}", '') for i in range(len(p['filas']))]
    if not all(c in dict(p['opciones']) for c in codigos):
        return ''
    return 'si' if all(c == 'si' for c in codigos) else 'no' if all(c == 'no' for c in codigos) else 'parcial'


def filas_respondidas(p, respuestas):
    """[(actividad, respuesta legible)] de una pregunta en tabla."""
    if not p.get('filas'):
        return []
    etiquetas = dict(p['opciones'])
    return [(f, etiquetas.get(respuestas.get(f"{p['campo']}_{i}", ''), '')) for i, f in enumerate(p['filas'])
            if respuestas.get(f"{p['campo']}_{i}")]


def puntajes_componentes(respuestas):
    resultado = {}
    for comp in COMPONENTES:
        valores = [v for p in PREGUNTAS if p['componente'] == comp['clave']
                   for v in [puntaje_pregunta(p, respuestas)] if v is not None]
        resultado[comp['clave']] = (sum(valores) / len(valores)) if valores else None
    return resultado


def _valores(respuestas, campo):
    if hasattr(respuestas, 'getlist'):
        return respuestas.getlist(campo)
    v = respuestas.get(campo)
    return v if isinstance(v, list) else ([v] if v else [])


def hija_visible(h, respuestas, p):
    """Si la pregunta hija se muestra: por la respuesta principal o por lo marcado en otra pregunta hija visible."""
    hijas = {x['id']: x for x in p['hijas']}
    for c in h['cuando']:
        if isinstance(c, tuple):
            otra = hijas.get(c[0])
            if otra is not None and otra is not h and hija_visible(otra, respuestas, p) \
                    and c[1] in _valores(respuestas, f"{p['campo']}_{c[0]}"):
                return True
        elif respuestas.get(p['campo'], '') == c:
            return True
    return False


def respondida(p, formulario):
    """Si la pregunta tiene respuesta válida. `formulario` es request.form o un dict de respuestas."""
    if p['tipo'] == 'multi':
        valores = formulario.getlist(p['campo']) if hasattr(formulario, 'getlist') else formulario.get(p['campo'])
        valores = valores if isinstance(valores, list) else ([valores] if valores else [])
        validas = {o for o, _ in p['opciones']}
        return any(v in validas for v in valores)
    if p['tipo'] == 'texto':
        return bool((formulario.get(p['campo']) or '').strip())
    if p['tipo'] == 'matriz':
        return all(formulario.get(f"{p['campo']}_{i}", '') in dict(p['opciones']) for i in range(len(p['filas'])))
    return formulario.get(p['campo'], '') in dict(p['opciones'])


def campos_formulario():
    """Nombres de todos los campos del cuestionario, en orden (para Excel)."""
    campos = []
    for p in PREGUNTAS:
        campos.append((p['campo'], f"P{p['n']}. {p['tema']}"))
        for i, fila in enumerate(p.get('filas') or []):
            campos.append((f"{p['campo']}_{i}", f"P{p['n']} · {fila}"))
        for h in p['hijas']:
            if h['tipo'] == 'matriz':
                for i, fila in enumerate(h['filas']):
                    campos.append((f"{h['campo']}_{i}", f"P{p['n']} · {fila}"))
            else:
                campos.append((h['campo'], f"P{p['n']} · {h['etiqueta']}"))
                if h['tipo'] == 'url':
                    campos.append((f"{h['campo']}_nd", f"P{p['n']} · Enlace no disponible"))
                if h.get('otro'):
                    campos.append((f"{h['campo']}_otro", f"P{p['n']} · {h['otro']} ({'¿cuál?' if h['tipo'] == 'select' and h['otro'] not in ('Otros', 'Otras') else '¿cuáles?'})"))
    return campos

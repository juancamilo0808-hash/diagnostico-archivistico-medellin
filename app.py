from flask import Flask, render_template, render_template as flask_render_template, request, redirect, url_for, flash, session, send_file, jsonify, abort
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import inspect as sqlalchemy_inspect
from sqlalchemy.orm import deferred
from datetime import date, datetime, timedelta
from pathlib import Path
from functools import wraps
from werkzeug.security import generate_password_hash, check_password_hash
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import hashlib
import hmac
import io
import json
import math
import time
import os
import csv
import unicodedata
import re
import cuestionario as cq
from priorizacion import calcular_referencia, generar_matriz_priorizacion
from consolidada import generar_matriz_consolidada
import buscador

BASE_DIR = Path(__file__).resolve().parent
app = Flask(__name__)

# Selección segura de la base de datos:
# 1) Si Render/entorno define DATABASE_URL, se usa esa base de datos administrada.
# 2) Si define DB_PATH, se usa esa ruta (por ejemplo, /var/data/consejo.cda.db
#    si se configura un disco persistente en Render).
# 3) En ejecución local, se prioriza la base histórica consejo.cda.db.
# 4) Si no existe la histórica pero sí la actual, se conserva diagnostico_archivistico.db.
# No se copian, borran ni sobrescriben bases de datos automáticamente.
_database_url = os.environ.get("DATABASE_URL", "").strip()
_db_path_env = os.environ.get("DB_PATH", "").strip()

if _database_url:
    _database_uri = _database_url.replace("postgres://", "postgresql://", 1)
else:
    if _db_path_env:
        _db_path = Path(_db_path_env).expanduser()
        if not _db_path.is_absolute():
            _db_path = BASE_DIR / _db_path
    else:
        _legacy_db = BASE_DIR / "consejo.cda.db"
        _current_db = BASE_DIR / "diagnostico_archivistico.db"
        if _legacy_db.exists():
            _db_path = _legacy_db
        elif _current_db.exists():
            _db_path = _current_db
        else:
            _db_path = _legacy_db
    _database_uri = "sqlite:///" + _db_path.as_posix()

def _clave_sesiones():
    """Clave con la que se firman las sesiones. Si SECRET_KEY no está configurada, en el servidor se deriva de
    valores que solo existen en la configuración privada (base de datos y contraseña de administración), para no
    usar nunca una clave conocida; así es estable entre reinicios y entre servicios que comparten la configuración."""
    clave = os.environ.get("SECRET_KEY", "").strip()
    if clave:
        return clave
    privados = os.environ.get("DATABASE_URL", "") + "|" + os.environ.get("ADMIN_PASSWORD", "")
    if privados.strip("|"):
        import hashlib
        return hashlib.sha256(("cda-sesiones|" + privados).encode("utf-8")).hexdigest()
    return "solo-desarrollo-cambiar-SECRET_KEY"


app.config.update(
    SECRET_KEY=_clave_sesiones(),
    SQLALCHEMY_DATABASE_URI=_database_uri,
    SQLALCHEMY_TRACK_MODIFICATIONS=False,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("RENDER", "").lower() == "true",
    # Límite de carga: PDF de actas y convalidaciones de hasta 10 MB.
    MAX_CONTENT_LENGTH=12 * 1024 * 1024,
    # Recupera conexiones inactivas o cerradas por Neon antes de usarlas.
    SQLALCHEMY_ENGINE_OPTIONS={
        "pool_pre_ping": True,
        "pool_recycle": 300,
    },
)

if os.environ.get("RENDER", "").lower() == "true" and not _database_url and not _db_path_env:
    app.logger.warning(
        "La aplicación usa SQLite dentro de la carpeta del proyecto en Render. "
        "Ese almacenamiento puede perderse al desplegar o reiniciar. Configure "
        "DATABASE_URL o DB_PATH apuntando a almacenamiento persistente."
    )

if os.environ.get("RENDER", "").lower() == "true" and not os.environ.get("SECRET_KEY"):
    app.logger.error(
        "SECRET_KEY no está configurada en Render: las sesiones usan una clave derivada de la configuración privada. "
        "Se recomienda definir SECRET_KEY en Environment con un valor aleatorio largo."
    )

app.logger.info("Almacén de datos configurado: %s", "DATABASE_URL" if _database_url else _db_path)
db = SQLAlchemy(app)

# En Render configura SECRET_KEY y ADMIN_PASSWORD en Environment.
# Para conservar datos en producción, configura DATABASE_URL o DB_PATH en un disco persistente.

class Censo(db.Model):
    # codigo_entidad vincula cada registro al directorio oficial; respuestas_json guarda
    # las 10 preguntas nuevas y sus respuestas condicionales sin perder información.
    id=db.Column(db.Integer,primary_key=True); fecha=db.Column(db.DateTime,default=datetime.now,nullable=False)
    nombre_entidad=db.Column(db.String(300),nullable=False); naturaleza=db.Column(db.String(200),nullable=False); sector=db.Column(db.String(150),nullable=False); responsable=db.Column(db.String(300),nullable=False)
    q5=db.Column(db.String(200)); q6_json=db.Column(db.Text); q7=db.Column(db.String(250)); q8=db.Column(db.String(200)); q9=db.Column(db.String(250)); q10=db.Column(db.String(250))
    q11=db.Column(db.Text); q12=db.Column(db.Text); q13=db.Column(db.Text); q14=db.Column(db.String(250)); q15=db.Column(db.String(100)); q16=db.Column(db.String(200)); q17=db.Column(db.Text); q18=db.Column(db.String(100)); q19=db.Column(db.String(200)); q20=db.Column(db.Text); q21=db.Column(db.String(100)); respuestas_json=db.Column(db.Text); codigo_entidad=db.Column(db.String(50))
    puntaje_obtenido=db.Column(db.Float,default=0); variables_aplicables=db.Column(db.Float,default=0); ima=db.Column(db.Float,default=0); nivel=db.Column(db.String(100))

class BorradorDiagnostico(db.Model):
    """Almacena respuestas parciales sin alterar diagnósticos finalizados."""
    __tablename__ = 'borrador_diagnostico'
    id = db.Column(db.String(80), primary_key=True)
    datos_json = db.Column(db.Text, nullable=False, default='{}')
    estado = db.Column(db.String(20), nullable=False, default='borrador')
    creado_en = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    actualizado_en = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)
    censo_id = db.Column(db.Integer, nullable=True)
    # Entidad dueña del borrador cuando el diagnóstico exige ingreso con código.
    entidad_clave = db.Column(db.String(120), nullable=True, index=True)


class UbicacionEntidad(db.Model):
    """Caché persistente de ubicaciones resueltas bajo demanda desde una dirección.

    Es una tabla independiente; no modifica ni elimina registros de Censo.
    """
    __tablename__ = 'ubicacion_entidad'
    codigo_entidad = db.Column(db.String(50), primary_key=True)
    latitud = db.Column(db.Float, nullable=False)
    longitud = db.Column(db.Float, nullable=False)
    direccion_geocodificada = db.Column(db.Text)
    fuente = db.Column(db.String(100), default='Nominatim / OpenStreetMap')
    actualizado_en = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)


INSTRUMENTOS=["CCD","TRD","TVD","PGD","PINAR","Inventarios documentales","Banco terminológico","Modelo de requisitos para documentos electrónicos","Sistema Integrado de Conservación (SIC)","Plan de Conservación Documental","Plan de Preservación Digital a Largo Plazo"]
INSTRUMENTO_OPCIONES=[("0","No cuenta"),("0.5","En elaboración, actualización o implementación parcial"),("1","Vigente / implementado"),("NA","N/A")]

# Rangos del mapa de calor del nivel de madurez (porcentaje).
# Bajo: 0 a 40 · Medio: más de 40 hasta 75 · Alto: más de 75 hasta 100.
UMBRAL_BAJO = 40
UMBRAL_MEDIO = 75

# Ordenada por jerarquía normativa (nivel 1 = leyes) y, dentro de cada nivel, por año.
NIVELES_NORMATIVOS = {
    1: "Constitución y leyes",
    2: "Decretos nacionales",
    3: "Acuerdos y resoluciones de autoridades nacionales",
    4: "Normas distritales",
    5: "Circulares y directrices",
    6: "Guías, instrumentos y referentes técnicos",
}

NORMATIVIDAD=[
    {
        "categoria": "Constitución",
        "titulo": "Constitución Política de Colombia",
        "descripcion": "Norma superior del Estado: protección del patrimonio cultural de la Nación, acceso a la información y a los documentos públicos, y principios de la función administrativa.",
        "estado": "Vigente",
        "icono": "bi-bank",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/constitucion_politica_1991.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 594 de 2000",
        "descripcion": "Ley General de Archivos y marco general de la función archivística del Estado.",
        "estado": "Vigente",
        "icono": "bi-journal-text",
        "web": "https://normativa.archivogeneral.gov.co/ley-594-de-2000/",
        "pdf": "https://normativa.archivogeneral.gov.co/ley-594-de-2000/?pdf=41",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1581 de 2012",
        "descripcion": "Ley Estatutaria de protección de datos personales, aplicable a los documentos y bases de datos que gestionan las entidades.",
        "estado": "Vigente",
        "icono": "bi-person-lock",
        "web": "https://www.funcionpublica.gov.co/eva/gestornormativo/norma.php?i=49981",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1712 de 2014",
        "descripcion": "Transparencia y derecho de acceso a la información pública nacional.",
        "estado": "Vigente",
        "icono": "bi-shield-check",
        "web": "https://normativa.archivogeneral.gov.co/ley-1712-de-2014/",
        "pdf": "https://normativa.archivogeneral.gov.co/ley-1712-de-2014/?pdf=418",
        "nivel": 1
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 1080 de 2015",
        "descripcion": "Decreto Único Reglamentario del Sector Cultura, con disposiciones aplicables a la gestión documental.",
        "estado": "Vigente",
        "icono": "bi-file-earmark-ruled",
        "web": "https://normativa.archivogeneral.gov.co/decreto-1080-de-2015/",
        "pdf": "https://normativa.archivogeneral.gov.co/decreto-1080-de-2015/?pdf=33",
        "nivel": 2
    },
    {
        "categoria": "Resolución",
        "titulo": "Resolución MinTIC 1519 de 2020",
        "descripcion": "Lineamientos de publicación, accesibilidad web, transparencia, seguridad digital y datos abiertos.",
        "estado": "Fuente normativa oficial",
        "icono": "bi-gear",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/resolucion_mintic_1519_2020.htm",
        "pdf": "",
        "nivel": 3
    },
    {
        "categoria": "Resolución conjunta AGN y CNMH",
        "titulo": "Resolución 031 de 2017",
        "descripcion": "Expide y adopta el Protocolo de gestión documental de los archivos referidos a las graves y manifiestas violaciones a los Derechos Humanos e infracciones al Derecho Internacional Humanitario, ocurridas con ocasión del conflicto armado interno.",
        "estado": "Vigente",
        "icono": "bi-shield-exclamation",
        "web": "https://www.unidadvictimas.gov.co/wp-content/uploads/Documentos/resoluciones/RESOLUCI%c3%93N_31_2017.pdf",
        "pdf": "",
        "nivel": 3
    },
    {
        "categoria": "Acuerdo",
        "titulo": "Acuerdo No. 001 de 2024",
        "descripcion": "Acuerdo Único de la Función Archivística y criterios técnicos y jurídicos para su implementación.",
        "estado": "Vigente",
        "icono": "bi-file-earmark-medical",
        "web": "https://normativa.archivogeneral.gov.co/acuerdo-no-001-del-2024/",
        "pdf": "https://normativa.archivogeneral.gov.co/wp-content/uploads/2024/04/2024-02_29_AcuerdoAGN-FIRMADO.pdf",
        "nivel": 3
    },
    {
        "categoria": "Decreto distrital",
        "titulo": "Decreto Distrital 0673 de 2024",
        "descripcion": "Crea y reglamenta el Consejo Distrital de Archivos de Medellín: integración, funciones, Presidencia, Secretaría Técnica, sesiones, quórum y actas.",
        "estado": "Vigente · texto oficial en la Gaceta Oficial del Distrito",
        "icono": "bi-buildings",
        "web": "",
        "pdf": "",
        "nivel": 4
    },
    {
        "categoria": "Circular",
        "titulo": "Circulares y directrices archivísticas del AGN",
        "descripcion": "Consulta las circulares y orientaciones oficiales emitidas para la función archivística. Las principales circulares del AGN se pueden leer completas desde el buscador del micrositio.",
        "estado": "Repositorio oficial de circulares",
        "icono": "bi-file-earmark",
        "web": "https://normativa.archivogeneral.gov.co/inicio/circulares/",
        "pdf": "",
        "nivel": 5
    },
    {
        "categoria": "Guía técnica del AGN · 2024",
        "titulo": "Guía para la creación y funcionamiento de las instancias articuladoras en el territorio",
        "descripcion": "Orienta la creación, el funcionamiento y las responsabilidades de los Archivos Generales Territoriales y de los Consejos Territoriales de Archivos: acciones propuestas para cada función, rol de cada integrante del Consejo y modelo de acto administrativo para crear el Archivo General.",
        "estado": "Archivo General de la Nación",
        "icono": "bi-diagram-3",
        "web": "",
        "pdf": "/static/documentos/guia-instancias-articuladoras-agn-2024.pdf",
        "nivel": 6
    },
    {
        "categoria": "Guía y manual",
        "titulo": "Guías y manuales de gestión documental",
        "descripcion": "Material técnico de orientación para organizar, conservar y administrar documentos y archivos.",
        "estado": "Repositorio oficial de publicaciones",
        "icono": "bi-book",
        "web": "https://www.archivogeneral.gov.co/consulte/recursos/publicaciones",
        "pdf": "",
        "nivel": 6
    },
    {
        "categoria": "Instrumento archivístico",
        "titulo": "Instrumentos archivísticos: TRD, TVD, PGD y PINAR",
        "descripcion": "Referentes y recursos para la elaboración e implementación de instrumentos archivísticos.",
        "estado": "Portal oficial de instrumentos",
        "icono": "bi-stack",
        "web": "https://www.archivogeneral.gov.co/instrumentos-archivisticos",
        "pdf": "",
        "nivel": 6
    },
    {
        "categoria": "Referente técnico",
        "titulo": "MGDA – Modelo de Gestión Documental y Administración de Archivos",
        "descripcion": "Referente técnico del AGN para diagnóstico, gestión y desarrollo de la función archivística. La copia oficial disponible corresponde a la versión 2.0 (2020).",
        "estado": "Documento técnico",
        "icono": "bi-diagram-3",
        "web": "https://www.archivogeneral.gov.co/",
        "pdf": "https://www.archivogeneral.gov.co/sites/default/files/Estructura_Web/5_Consulte/Recursos/Publicacionees/V3_MGDA-min.pdf",
        "nivel": 6
    },
    {
        "categoria": "Documento formativo",
        "titulo": "Material formativo en gestión documental y archivos",
        "descripcion": "Recursos de capacitación, cartillas, infografías y materiales pedagógicos para fortalecer conocimientos archivísticos.",
        "estado": "Repositorio oficial de publicaciones",
        "icono": "bi-mortarboard",
        "web": "https://www.archivogeneral.gov.co/consulte/recursos/publicaciones",
        "pdf": "",
        "nivel": 6
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1409 de 2010",
        "descripcion": "Reglamenta el ejercicio profesional de la archivística y dicta el Código de Ética del archivista.",
        "estado": "Vigente",
        "icono": "bi-person-badge",
        "web": "https://normativa.archivogeneral.gov.co/ley-1409-de-2010/",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 527 de 1999",
        "descripcion": "Acceso y uso de los mensajes de datos, el comercio electrónico y las firmas digitales: base de la validez del documento electrónico.",
        "estado": "Vigente",
        "icono": "bi-envelope-paper",
        "web": "https://normativa.archivogeneral.gov.co/ley-527-de-1999/",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1437 de 2011",
        "descripcion": "Código de Procedimiento Administrativo y de lo Contencioso Administrativo (CPACA): actuaciones administrativas, derecho de petición y expediente.",
        "estado": "Vigente",
        "icono": "bi-bank",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_1437_2011.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1755 de 2015",
        "descripcion": "Regula el derecho fundamental de petición y sustituye un título del Código de Procedimiento Administrativo.",
        "estado": "Vigente",
        "icono": "bi-chat-left-text",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_1755_2015.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 397 de 1997",
        "descripcion": "Ley General de Cultura: patrimonio cultural de la Nación y bienes de interés cultural, con las modificaciones de la Ley 1185 de 2008.",
        "estado": "Vigente",
        "icono": "bi-palette",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_0397_1997.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1185 de 2008",
        "descripcion": "Modifica y adiciona la Ley General de Cultura en materia de patrimonio cultural.",
        "estado": "Vigente",
        "icono": "bi-palette2",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_1185_2008.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1448 de 2011",
        "descripcion": "Ley de Víctimas y Restitución de Tierras, con las medidas de memoria histórica y los archivos de derechos humanos.",
        "estado": "Vigente",
        "icono": "bi-people",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_1448_2011.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 80 de 1989",
        "descripcion": "Crea el Archivo General de la Nación y le asigna sus funciones.",
        "estado": "Vigente",
        "icono": "bi-building",
        "web": "https://normativa.archivogeneral.gov.co/ley-80-de-1989/",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 1081 de 2015",
        "descripcion": "Decreto Único Reglamentario del Sector Presidencia: reglamenta la Ley 1712 de 2014 sobre transparencia y acceso a la información pública.",
        "estado": "Vigente",
        "icono": "bi-file-earmark-ruled",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/decreto_1081_2015.htm",
        "pdf": "",
        "nivel": 2
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 1083 de 2015",
        "descripcion": "Decreto Único Reglamentario del Sector Función Pública: Modelo Integrado de Planeación y Gestión (MIPG), que incluye la política de gestión documental.",
        "estado": "Vigente",
        "icono": "bi-file-earmark-ruled",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/decreto_1083_2015.htm",
        "pdf": "",
        "nivel": 2
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 1074 de 2015",
        "descripcion": "Decreto Único Reglamentario del Sector Comercio: reglamenta la protección de datos personales de la Ley 1581 de 2012.",
        "estado": "Vigente",
        "icono": "bi-file-earmark-ruled",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/decreto_1074_2015.htm",
        "pdf": "",
        "nivel": 2
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 1078 de 2015",
        "descripcion": "Decreto Único Reglamentario del Sector TIC: Gobierno Digital y servicios ciudadanos digitales.",
        "estado": "Vigente",
        "icono": "bi-file-earmark-ruled",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/decreto_1078_2015.htm",
        "pdf": "",
        "nivel": 2
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 2106 de 2019",
        "descripcion": "Simplifica, suprime y reforma trámites, procesos y procedimientos innecesarios en la administración pública.",
        "estado": "Vigente",
        "icono": "bi-file-earmark-ruled",
        "web": "https://normativa.archivogeneral.gov.co/decreto-2106-de-2019/",
        "pdf": "",
        "nivel": 2
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 975 de 2005",
        "descripcion": "Ley de Justicia y Paz. Su capítulo X fija el deber de memoria, el deber judicial de memoria y las medidas para preservar los archivos, impedir su sustracción, destrucción o falsificación y facilitar su acceso (artículos 56 a 58).",
        "estado": "Vigente",
        "icono": "bi-hammer",
        "web": "https://jurinfo.jep.gov.co/Normograma/Compilacion/docs/ley_0975_2005.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 1424 de 2010",
        "descripcion": "Disposiciones de justicia transicional. Crea el mecanismo no judicial de contribución a la verdad y la memoria histórica, que recolecta, sistematiza y preserva la información de los Acuerdos de Contribución a la Verdad (artículo 4).",
        "estado": "Vigente",
        "icono": "bi-chat-square-quote",
        "web": "https://www.funcionpublica.gov.co/eva/gestornormativo/norma.php?i=41055",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley estatutaria",
        "titulo": "Ley 1957 de 2019",
        "descripcion": "Estatutaria de la Jurisdicción Especial para la Paz. Regula el acceso a documentos, el archivo de la JEP y las medidas cautelares para preservar documentos del conflicto en archivos públicos o privados (artículos 109, 116 y 117).",
        "estado": "Vigente",
        "icono": "bi-bank2",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_1957_2019.htm",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Ley",
        "titulo": "Ley 2421 de 2024",
        "descripcion": "Modifica la Ley 1448 de 2011. Fortalece las acciones de memoria histórica y las funciones del Centro Nacional de Memoria Histórica para reunir, preservar y poner a disposición documentos y testimonios (artículos 41 a 43).",
        "estado": "Vigente",
        "icono": "bi-people-fill",
        "web": "https://www.funcionpublica.gov.co/eva/gestornormativo/norma.php?i=250056",
        "pdf": "",
        "nivel": 1
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 1084 de 2015",
        "descripcion": "Decreto Único Reglamentario del Sector de Inclusión Social y Reconciliación. Reglamenta el Programa de Derechos Humanos y Memoria Histórica: registro especial de archivos, protocolo de gestión documental, articulación con el Sistema Nacional de Archivos y entrega de archivos (artículos 2.2.7.6.20 a 2.2.7.6.22).",
        "estado": "Vigente",
        "icono": "bi-diagram-3",
        "web": "https://normograma.mintic.gov.co/mintic/compilacion/docs/decreto_1084_2015.htm",
        "pdf": "",
        "nivel": 2
    },
    {
        "categoria": "Decreto",
        "titulo": "Decreto 4803 de 2011",
        "descripcion": "Establece la estructura del Centro Nacional de Memoria Histórica y las funciones de su Dirección de Archivo de los Derechos Humanos (artículo 12).",
        "estado": "Vigente",
        "icono": "bi-building-check",
        "web": "https://www.funcionpublica.gov.co/eva/gestornormativo/norma.php?i=45078",
        "pdf": "",
        "nivel": 2
    },
    {
        "categoria": "Circular del AGN",
        "titulo": "Circular Externa 001 de 2017",
        "descripcion": "Suspensión temporal de la eliminación de documentos identificados como de derechos humanos y derecho internacional humanitario, planeación de la gestión documental y actualización de los instrumentos archivísticos.",
        "estado": "Vigente",
        "icono": "bi-pause-circle",
        "web": "https://normativa.archivogeneral.gov.co/circular-externa-001-de-2017/",
        "pdf": "",
        "nivel": 5
    },
    {
        "categoria": "Circular del AGN y el CNMH",
        "titulo": "Circular Externa 002 de 2020",
        "descripcion": "Lineamientos para implementar el Registro Especial de Archivos de Derechos Humanos y Memoria Histórica (READH). La inscripción en el registro no equivale a declarar los archivos como bienes de interés cultural.",
        "estado": "Vigente",
        "icono": "bi-journal-plus",
        "web": "https://normativa.archivogeneral.gov.co/circular-externa-002-de-2020-2/",
        "pdf": "",
        "nivel": 5
    },
    {
        "categoria": "Protocolo técnico del AGN y el CNMH · 2022",
        "titulo": "Protocolo de gestión documental de los archivos de derechos humanos, memoria histórica y conflicto armado (versión II)",
        "descripcion": "Actualiza el protocolo adoptado por la Resolución 031 de 2017: identificación, protección, valoración, acceso y preservación de los archivos referidos a graves violaciones a los derechos humanos e infracciones al DIH ocurridas con ocasión del conflicto armado interno.",
        "estado": "Vigente",
        "icono": "bi-shield-check",
        "web": "https://centrodememoriahistorica.gov.co/wp-content/uploads/2022/09/PROTOCOLO_2022.pdf",
        "pdf": "",
        "nivel": 6
    }
]


def calcular(form):
    total=aplicables=0.0; q6={}
    def add(v,m):
        nonlocal total,aplicables
        if v in m and m[v] is not None: total+=m[v]; aplicables+=1
    add(form.get('q5'),{'No (0)':0,'En proceso / Parcialmente (0,5)':.5,'Sí (1)':1})
    for i,n in enumerate(INSTRUMENTOS):
        v=form.get(f'q6_{i}',''); q6[n]=v; add(v,{'0':0,'0.5':.5,'1':1,'NA':None})
    add(form.get('q7'),{'No existen (0)':0,'En elaboración, actualización, trámite de convalidación o requieren actualización (0,5)':.5,'Convalidadas y vigentes (1)':1})
    add(form.get('q8'),{'No / No se ha verificado (0)':0,'Parcialmente (0,5)':.5,'Sí (1)':1})
    add(form.get('q9'),{'No existe (0)':0,'En elaboración, actualización, implementación o aprobado pero desactualizado (0,5)':.5,'Aprobado, vigente e implementado (1)':1})
    add(form.get('q10'),{'No existe (0)':0,'En elaboración, actualización, implementación o aprobado pero desactualizado (0,5)':.5,'Aprobado, vigente e implementado (1)':1})
    add(form.get('q14'),{'Con rezago significativo / No se ha diagnosticado (0)':0,'Parcialmente o mayormente organizados (0,5)':.5,'Organizados e inventariados (1)':1})
    add(form.get('q15'),{'No (0)':0,'Parcialmente (0,5)':.5,'Sí (1)':1,'No aplica (N/A)':None})
    add(form.get('q16'),{'Inadecuadas / No se ha evaluado (0)':0,'Parcialmente adecuadas (0,5)':.5,'Adecuadas (1)':1})
    add(form.get('q18'),{'No (0)':0,'Parcialmente (0,5)':.5,'Sí (1)':1,'No aplica (N/A)':None})
    add(form.get('q19'),{'No (0)':0,'En proceso / Implementación parcial (0,5)':.5,'Sí, implementado (1)':1})
    ima=round(total/aplicables*100,2) if aplicables else 0
    if ima <= UMBRAL_BAJO: nivel = 'Bajo'
    elif ima <= UMBRAL_MEDIO: nivel = 'Medio'
    else: nivel = 'Alto'
    return total,aplicables,ima,nivel,q6

@app.context_processor
def _umbrales():
    # es_admin: la forma de calificar (pesos, puntos y cálculo) solo la ve la administración.
    return {'UMBRAL_BAJO': UMBRAL_BAJO, 'UMBRAL_MEDIO': UMBRAL_MEDIO, 'cuestionario_version': cq.VERSION,
            'es_admin': bool(session.get('admin_authenticated'))}


@app.route('/')
def index():
    # Cifras públicas de la portada: solo totales, nunca resultados de una entidad.
    try:
        diagnosticadas = db.session.query(db.func.count(db.distinct(db.func.coalesce(Censo.codigo_entidad, Censo.nombre_entidad)))).scalar() or 0
        cifras = {
            'entidades': len(obtener_directorio()),
            'diagnosticos': diagnosticadas,
            'convalidaciones': _convalidaciones_publicadas().count(),
            'actas': _actas_publicadas().count(),
        }
    except Exception:
        db.session.rollback()
        cifras = None
    conteos = {'actas': cifras['actas'] if cifras else 0,
               'convalidaciones': cifras['convalidaciones'] if cifras else 0,
               'documentos': 0}
    try:
        conteos['documentos'] = PublicacionCDA.query.filter(PublicacionCDA.publicado.is_(True),
                                                            PublicacionCDA.categoria.in_([k for k in PUB_CATEGORIAS if k != 'acta'])).count()
    except Exception:
        db.session.rollback()
    # La página de inicio es la del Consejo Distrital de Archivos (Sistema Distrital).
    return render_template('consejo.html', cifras=cifras, conteos=conteos)



# ============================================================
# DIRECTORIO DE ENTIDADES
# Búsqueda por nombre o sigla desde el archivo CSV
# ============================================================

def normalizar_texto(texto):
    """Normaliza texto para buscar sin distinguir mayúsculas ni tildes."""
    texto = str(texto or '').strip().lower()
    texto = unicodedata.normalize('NFD', texto)
    return ''.join(
        caracter for caracter in texto
        if unicodedata.category(caracter) != 'Mn'
    )


def clave_entidad(texto):
    """Clave comparable para vincular nombres del directorio y registros históricos."""
    texto = str(texto or '').split(' | NIT:', 1)[0]
    texto = normalizar_texto(texto)
    # Uniforma puntuación y espacios sin alterar el nombre que se muestra.
    texto = ''.join(caracter if caracter.isalnum() else ' ' for caracter in texto)
    return ' '.join(texto.split())


def _huella_directorio():
    """Identifica la versión del directorio: si cambia, las sesiones de entidades abiertas antes se cierran
    (un código del directorio anterior podría corresponder ahora a otra entidad)."""
    try:
        return hashlib.sha256((BASE_DIR / 'directorio_entidades.csv').read_bytes()).hexdigest()[:16]
    except OSError:
        return ''


def _leer_directorio_csv():
    """Lee el directorio CSV ubicado junto a app.py."""
    ruta = BASE_DIR / 'directorio_entidades.csv'

    if not ruta.exists():
        app.logger.warning(
            "No se encontró el archivo del directorio: %s", ruta
        )
        return []

    try:
        with ruta.open(
            mode='r',
            encoding='utf-8-sig',
            newline=''
        ) as archivo:
            lector = csv.DictReader(archivo)

            if not lector.fieldnames:
                return []

            return [
                {
                    str(clave).strip(): str(valor or '').strip()
                    for clave, valor in fila.items()
                    if clave
                }
                for fila in lector
            ]

    except (OSError, csv.Error):
        app.logger.exception(
            "No fue posible leer el directorio de entidades."
        )
        return []


def _leer_no_obligados():
    """Sujetos no obligados del directorio (datos/directorio_no_obligados.csv). Solo se consultan en la administración:
    no tienen NIT ni ingresan al diagnóstico."""
    ruta = BASE_DIR / 'datos' / 'directorio_no_obligados.csv'
    if not ruta.exists():
        return []
    try:
        with ruta.open(mode='r', encoding='utf-8-sig', newline='') as archivo:
            return [{str(k).strip(): str(v or '').strip() for k, v in fila.items() if k} for fila in csv.DictReader(archivo)]
    except (OSError, csv.Error):
        app.logger.exception('No fue posible leer el directorio de sujetos no obligados.')
        return []


def obtener_directorio():
    """Directorio del CSV con el NIT que el administrador registre y los datos que cada entidad actualizó al
    guardar su diagnóstico (tabla directorio_dato)."""
    filas = _leer_directorio_csv()
    try:
        nits = {e.entidad_clave: e.nit for e in EntidadAcceso.query.filter(EntidadAcceso.nit.isnot(None)).all()}
        datos = {}
        for d in DirectorioDato.query.all():
            datos.setdefault(d.entidad_clave, {})[d.campo] = d.valor
    except Exception:
        db.session.rollback()
        nits, datos = {}, {}
    for fila in filas:
        clave = clave_de_fila(fila)
        fila.setdefault('NIT', '')
        nit = nits.get(clave)
        if nit:
            fila['NIT'] = nit
        for campo, valor in datos.get(clave, {}).items():
            if valor is not None:
                fila[campo] = valor
    return filas


class DirectorioDato(db.Model):
    """Dato del directorio actualizado por la entidad al guardar su diagnóstico. Reemplaza el del CSV."""
    __tablename__ = 'directorio_dato'
    entidad_clave = db.Column(db.String(120), primary_key=True)
    campo = db.Column(db.String(80), primary_key=True)
    valor = db.Column(db.Text)
    actualizado = db.Column(db.DateTime, default=datetime.utcnow)


class DirectorioCambio(db.Model):
    """Historial de cambios al directorio: qué dato, valor anterior, valor nuevo, cuándo y desde qué diagnóstico."""
    __tablename__ = 'directorio_cambio'
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.DateTime, default=datetime.utcnow, index=True)
    entidad_clave = db.Column(db.String(120), index=True)
    campo = db.Column(db.String(80))
    anterior = db.Column(db.Text)
    nuevo = db.Column(db.Text)
    censo_id = db.Column(db.Integer)
    origen = db.Column(db.String(60))
    revertido = db.Column(db.Boolean, default=False)


# Campos de la caracterización que actualizan el directorio cuando la entidad los corrige. El NIT no está: es el
# usuario de ingreso y lo corrige la administración en Accesos.
DIRECTORIO_DESDE_FORMULARIO = {
    'nombre_entidad': 'Entidad', 'codigo_sigep': 'Código SIGEP', 'direccion_entidad': 'Dirección',
    'sitio_web': 'Sitio web / fuente', 'rep_nombre': 'Gerente/Director de la entidad',
    'rep_correo': 'Contacto Gerente/Director', 'responsable_nombre': 'Responsable de gestión documental',
    'responsable_cargo': 'Cargo Responsable GD', 'responsable_correo': 'Correo Responsable GD',
    'telefono_responsable': 'Teléfono Responsable GD',
}


def _cambios_directorio(fila, formulario):
    """[(columna, valor actual, valor nuevo)] de los datos que la entidad corrigió o completó en la caracterización."""
    corregidos = set((formulario.get('campos_corregidos') or '').split(','))
    cambios = []
    for campo_form, columna in DIRECTORIO_DESDE_FORMULARIO.items():
        if columna == 'Correo Responsable GD' and modo_acceso() in ('correo', 'prueba'):
            continue  # en esos modos el correo es el usuario de ingreso
        if columna == 'Entidad' and not str(fila.get('Código', '')).strip():
            continue  # sin código, el nombre identifica a la entidad
        nuevo = re.sub(r'\s+', ' ', formulario.get(campo_form) or '').strip()[:300]
        actual = (fila.get(columna) or '').strip()
        if not nuevo or (actual and campo_form not in corregidos):
            continue
        if normalizar_texto(nuevo) == normalizar_texto(actual):
            continue
        cambios.append((columna, actual, nuevo))
    return cambios


def buscar_entidades_directorio(termino):
    """Busca coincidencias por nombre de entidad o sigla."""
    busqueda = normalizar_texto(termino)

    if len(busqueda) < 2:
        return []

    resultados = []

    for fila in obtener_directorio():
        campos = {
            normalizar_texto(clave): valor
            for clave, valor in fila.items()
        }

        nombre = next(
            (
                valor for clave, valor in campos.items()
                if 'entidad' in clave or 'nombre' in clave
            ),
            ''
        )

        sigla = next(
            (
                valor for clave, valor in campos.items()
                if 'sigla' in clave
            ),
            ''
        )

        if (
            busqueda in normalizar_texto(nombre)
            or busqueda in normalizar_texto(sigla)
        ):
            resultados.append({
                'nombre': nombre,
                'sigla': sigla,
                'datos': fila
            })

        if len(resultados) >= 10:
            break

    return resultados


CAMPOS_DIRECTORIO_PUBLICOS = {'Código', 'Entidad', 'Sigla', 'NIT', 'Código SIGEP', 'Grupo / relación con el Distrito',
                               'Gerente/Director de la entidad', 'Contacto Gerente/Director',
                               'Clasificación preliminar', 'Ámbito', 'Responsable de gestión documental',
                               'Cargo Responsable GD', 'Correo Responsable GD', 'Teléfono Responsable GD',
                               'Sitio web / fuente', 'Dirección'}
# Campos del formulario que se precargan desde el directorio y la entidad puede corregir.
CAMPOS_CORREGIBLES = {'grupo_relacion': 'Grupo / relación', 'clasificacion_preliminar': 'Clasificación preliminar',
                      'ambito': 'Ámbito', 'responsable_nombre': 'Responsable', 'responsable_cargo': 'Cargo',
                      'responsable_correo': 'Correo', 'telefono_responsable': 'Teléfono',
                      'sitio_web': 'Sitio web', 'direccion_entidad': 'Dirección',
                      'nombre_entidad': 'Nombre de la entidad', 'nit_entidad': 'NIT', 'codigo_sigep': 'Código SIGEP',
                      'rep_nombre': 'Representante legal', 'rep_correo': 'Correo del representante legal'}


@app.route('/api/buscar-entidades')
def api_buscar_entidades():
    """Devuelve coincidencias para el buscador del formulario."""
    termino = request.args.get('q', '').strip()

    if len(termino) < 2:
        return jsonify([])

    resultados = buscar_entidades_directorio(termino)

    # Solo se entregan las columnas del directorio, que son datos de contacto
    # institucional de servidores públicos (Ley 1712 de 2014, art. 9, lit. c).
    # La entidad puede corregirlos en el formulario.
    return jsonify([
        {
            'nombre': resultado['nombre'],
            'sigla': resultado['sigla'],
            'datos': {k: v for k, v in resultado['datos'].items() if k in CAMPOS_DIRECTORIO_PUBLICOS}
        }
        for resultado in resultados
    ])


# ============================================================
# AUTOGUARDADO Y RECUPERACIÓN DE BORRADORES
# La clave es un token aleatorio de alta entropía que actúa como código privado.
# Estas rutas solo crean/actualizan la tabla nueva; no alteran Censo ni ubicaciones.
# ============================================================


def validar_codigo_borrador(codigo):
    codigo = str(codigo or '').strip()
    return codigo if re.fullmatch(r'[A-Za-z0-9_-]{20,80}', codigo) else None


def _borrador_ajeno(borrador):
    """True si el borrador pertenece a otra entidad distinta de la que tiene la sesión."""
    if borrador is None or not borrador.entidad_clave or session.get('admin_authenticated'):
        return False
    entidad = session.get('entidad') or {}
    return entidad.get('clave') != borrador.entidad_clave


@app.route('/api/borrador/<codigo>', methods=['GET'])
def api_obtener_borrador(codigo):
    codigo = validar_codigo_borrador(codigo)
    if not codigo:
        return jsonify({'ok': False, 'mensaje': 'El código de recuperación no es válido.'}), 400
    try:
        borrador = db.session.get(BorradorDiagnostico, codigo)
        if borrador is None or _borrador_ajeno(borrador):
            return jsonify({'ok': True, 'existe': False, 'datos': {}})
        if borrador.estado != 'borrador':
            return jsonify({'ok': True, 'existe': True, 'finalizado': True, 'datos': {}})
        try:
            datos = json.loads(borrador.datos_json or '{}')
            if not isinstance(datos, dict):
                datos = {}
        except (TypeError, ValueError):
            datos = {}
        return jsonify({'ok': True, 'existe': True, 'finalizado': False,
                        'datos': datos, 'actualizado_en': borrador.actualizado_en.isoformat() if borrador.actualizado_en else None})
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudo recuperar el borrador')
        return jsonify({'ok': False, 'mensaje': 'No fue posible consultar el borrador en este momento.'}), 500


@app.route('/api/borrador/<codigo>', methods=['POST'])
def api_guardar_borrador(codigo):
    codigo = validar_codigo_borrador(codigo)
    if not codigo:
        return jsonify({'ok': False, 'mensaje': 'El código de recuperación no es válido.'}), 400
    payload = request.get_json(silent=True) or {}
    datos = payload.get('datos')
    if not isinstance(datos, dict):
        return jsonify({'ok': False, 'mensaje': 'El contenido del borrador no tiene un formato válido.'}), 400
    # No se guardan identificadores internos de control dentro de las respuestas.
    datos = {str(k)[:120]: v for k, v in datos.items() if k != 'borrador_id'}
    try:
        serializado = json.dumps(datos, ensure_ascii=False)
        if len(serializado.encode('utf-8')) > 500_000:
            return jsonify({'ok': False, 'mensaje': 'El borrador supera el tamaño permitido.'}), 413
        borrador = db.session.get(BorradorDiagnostico, codigo)
        if _borrador_ajeno(borrador):
            return jsonify({'ok': False, 'mensaje': 'Este borrador pertenece a otra entidad.'}), 403
        if borrador is None:
            borrador = BorradorDiagnostico(id=codigo, datos_json=serializado, estado='borrador',
                                           entidad_clave=(session.get('entidad') or {}).get('clave'))
            db.session.add(borrador)
        elif borrador.estado != 'borrador':
            return jsonify({'ok': False, 'finalizado': True,
                            'mensaje': 'Este diagnóstico ya fue finalizado y no admite más cambios.'}), 409
        else:
            borrador.datos_json = serializado
            borrador.actualizado_en = datetime.utcnow()
        db.session.commit()
        return jsonify({'ok': True, 'guardado': True,
                        'actualizado_en': borrador.actualizado_en.isoformat() if borrador.actualizado_en else None})
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudo guardar el borrador')
        return jsonify({'ok': False, 'mensaje': 'No se pudo guardar en la base de datos. Se conservará una copia local si hay espacio disponible.'}), 500


def _contexto_diagnostico(entidad):
    """Con ingreso por código: datos del directorio de la entidad y su borrador en curso."""
    if not entidad:
        return {}
    borrador = (BorradorDiagnostico.query.filter_by(entidad_clave=entidad['clave'], estado='borrador')
                .order_by(BorradorDiagnostico.actualizado_en.desc()).first())
    if borrador is None:
        borrador = BorradorDiagnostico(id=secrets.token_urlsafe(24), datos_json='{}', estado='borrador',
                                       entidad_clave=entidad['clave'])
        db.session.add(borrador)
        db.session.commit()
    fila = fila_por_clave(entidad['clave']) or {'Entidad': entidad['nombre']}
    return {'entidad_directorio': {k: fila.get(k, '') for k in CAMPOS_DIRECTORIO_PUBLICOS}, 'borrador_entidad': borrador.id}


@app.route('/diagnostico', methods=['GET', 'POST'])
def censo():
    entidad = None
    if acceso_requerido():
        entidad = entidad_en_sesion()
        if not entidad:
            return redirect(url_for('acceso_entidad', next=url_for('censo')))

    def render_template(plantilla, **kw):  # noqa: F811 - añade el contexto de la entidad
        return flask_render_template(plantilla, **_contexto_diagnostico(entidad), cuestionario=cq, **kw)

    if request.method == 'POST':
        obligatorios = ['nombre_entidad', 'nit_entidad', 'naturaleza', 'sector', 'direccion_entidad',
                        'responsable_nombre', 'responsable_cargo', 'responsable_correo']
        if any(not request.form.get(k, '').strip() for k in obligatorios):
            flash('Complete los campos obligatorios de la caracterización (C1 a C9).', 'danger')
            return render_template('diagnostico.html')
        sin_responder = [str(p['n']) for p in cq.PREGUNTAS
                         if not p.get('opcional') and not cq.respondida(p, request.form)]
        if sin_responder:
            flash(f'Faltan respuestas en las preguntas: {", ".join(sin_responder)}.', 'danger')
            return render_template('diagnostico.html')
        sin_justificar = [str(p['n']) for p in cq.PREGUNTAS for h in p['hijas']
                          if h.get('requerido') and cq.hija_visible(h, request.form, p)
                          and not request.form.get(h['campo'], '').strip()]
        if sin_justificar:
            flash(f'Falta la justificación en las preguntas: {", ".join(sin_justificar)}.', 'danger')
            return render_template('diagnostico.html')
        if request.form.get('sector') == 'Otro' and not request.form.get('sector_otro', '').strip():
            flash('Escriba cuál es el sector de la entidad (C3).', 'danger')
            return render_template('diagnostico.html')
        if not request.form.get('autoriza_datos'):
            flash('Debe autorizar el tratamiento de los datos personales para guardar el diagnóstico.', 'danger')
            return render_template('diagnostico.html')
        correo = request.form.get('responsable_correo', '').strip()
        if '@' not in correo or '.' not in correo.rsplit('@', 1)[-1]:
            flash('Ingrese un correo institucional válido.', 'danger')
            return render_template('diagnostico.html')

        # Vincula el registro al código del directorio solo si corresponde al nombre
        # seleccionado. Si se escribió el nombre manualmente, busca una coincidencia
        # exacta en el directorio; nunca conserva un código obsoleto de otra entidad.
        nombre = request.form.get('nombre_entidad', '').strip()
        nombre_form, nit_form = nombre, request.form.get('nit_entidad', '').strip()
        codigo_enviado = request.form.get('codigo_entidad', '').strip()
        cambios_directorio = []
        fila_sesion = {}
        if entidad:
            # Con ingreso por código, la entidad la define la sesión y no el formulario.
            fila_sesion = fila_por_clave(entidad['clave']) or {}
            nombre = fila_sesion.get('Entidad') or entidad['nombre']
            codigo_enviado = str(fila_sesion.get('Código', '')).strip()
            # Los datos que la entidad corrigió o completó actualizan el directorio al guardar.
            if fila_sesion:
                cambios_directorio = _cambios_directorio(fila_sesion, request.form)
                nombre = next((nuevo for columna, _, nuevo in cambios_directorio if columna == 'Entidad'), nombre)
        nit_entidad = request.form.get('nit_entidad', '').strip()
        if entidad and (fila_por_clave(entidad['clave']) or {}).get('NIT'):
            nit_entidad = fila_por_clave(entidad['clave'])['NIT']
        filas_directorio = obtener_directorio()
        fila_codigo = next((fila for fila in filas_directorio
                            if str(fila.get('Código', '')).strip() == codigo_enviado), None)
        fila_nombre = next((fila for fila in filas_directorio
                            if clave_entidad(fila.get('Entidad', '')) == clave_entidad(nombre)), None)
        if entidad and str(fila_sesion.get('Código', '')).strip():
            fila_vinculo = fila_sesion
        elif fila_codigo and clave_entidad(fila_codigo.get('Entidad', '')) == clave_entidad(nombre):
            fila_vinculo = fila_codigo
        else:
            fila_vinculo = fila_nombre
        codigo_entidad = str(fila_vinculo.get('Código', '')).strip() if fila_vinculo else ''

        # Todas las respuestas del cuestionario (principales, hijas y caracterización) se
        # conservan en JSON. Las hijas que quedaron ocultas no se envían (campos deshabilitados).
        excluir = {'borrador_id', 'autoriza_datos', 'campos_corregidos', 'version_cuestionario'}
        respuestas = {k: (request.form.getlist(k) if len(request.form.getlist(k)) > 1 else request.form.get(k, ''))
                      for k in request.form.keys() if k not in excluir}
        for p in cq.PREGUNTAS:  # las selecciones múltiples se guardan siempre como lista
            if p.get('tipo') == 'multi':
                respuestas[p['campo']] = [v for v in request.form.getlist(p['campo']) if v]
            if p.get('tipo') == 'matriz':  # respuesta resumida (Sí, Parcialmente o No); el puntaje es el promedio de las filas
                respuestas[p['campo']] = cq.codigo_matriz(p, respuestas)
            for h in p['hijas']:
                if h['tipo'] == 'multi' and h['campo'] in respuestas and not isinstance(respuestas[h['campo']], list):
                    respuestas[h['campo']] = [respuestas[h['campo']]] if respuestas[h['campo']] else []
        sector = request.form.get('sector', '')
        if sector == 'Otro' and request.form.get('sector_otro', '').strip():
            sector = f"Otros sectores: {request.form.get('sector_otro', '').strip()}"
        respuestas.update({
            'version': cq.VERSION,
            'codigo_entidad': codigo_entidad,
            'correo_acceso': entidad['correo'] if entidad else '',
            'nit_entidad': nit_entidad,
            'nombre_entidad': nombre,
            'correcciones_directorio': ', '.join(CAMPOS_CORREGIBLES[c] for c in request.form.get('campos_corregidos', '').split(',')
                                                 if c in CAMPOS_CORREGIBLES),
            'responsable_correo': correo,
            'directorio_actualizado': ', '.join(columna for columna, _, _ in cambios_directorio),
        })
        # Con ingreso por NIT, el diagnóstico queda asociado a la entidad de la sesión; si la entidad corrigió
        # su nombre o su NIT, la corrección se guarda aparte para actualizar el directorio.
        if entidad and nombre_form and clave_entidad(nombre_form) != clave_entidad(nombre):
            respuestas['nombre_reportado'] = nombre_form[:250]
        if entidad and nit_form and re.sub(r'\D', '', nit_form) != re.sub(r'\D', '', nit_entidad):
            respuestas['nit_reportado'] = nit_form[:40]
        total, aplicables, ima, nivel = calcular_diagnostico_nuevo(respuestas)
        nombre_y_nit = f"{nombre} | NIT: {nit_entidad}"
        responsable = ' | '.join([request.form.get('responsable_nombre','').strip(),
                                  request.form.get('responsable_cargo','').strip(), correo])
        r = Censo(
            nombre_entidad=nombre_y_nit,
            codigo_entidad=codigo_entidad or None,
            naturaleza=request.form.get('naturaleza','')[:200],
            sector=sector[:150], responsable=responsable[:300],
            respuestas_json=json.dumps(respuestas, ensure_ascii=False),
            puntaje_obtenido=total, variables_aplicables=aplicables, ima=ima, nivel=nivel)
        try:
            db.session.add(r)
            codigo_borrador = validar_codigo_borrador(request.form.get('borrador_id', ''))
            if codigo_borrador:
                borrador = db.session.get(BorradorDiagnostico, codigo_borrador)
                if borrador is not None and borrador.estado == 'borrador':
                    borrador.estado = 'finalizado'
                    borrador.censo_id = None  # se completa después del INSERT del registro
                    borrador.actualizado_en = datetime.utcnow()
            db.session.flush()
            if codigo_borrador:
                borrador = db.session.get(BorradorDiagnostico, codigo_borrador)
                if borrador is not None and borrador.estado == 'finalizado':
                    borrador.censo_id = r.id
            for columna, anterior, nuevo in cambios_directorio:
                dato = db.session.get(DirectorioDato, (entidad['clave'], columna))
                if dato is None:
                    dato = DirectorioDato(entidad_clave=entidad['clave'], campo=columna)
                    db.session.add(dato)
                dato.valor, dato.actualizado = nuevo, datetime.utcnow()
                db.session.add(DirectorioCambio(entidad_clave=entidad['clave'], campo=columna, anterior=anterior,
                                                nuevo=nuevo, censo_id=r.id, origen='Diagnóstico de la entidad'))
            db.session.commit()
            session['mis_diagnosticos'] = (session.get('mis_diagnosticos', []) + [r.id])[-10:]
            flash('Diagnóstico guardado correctamente.', 'success')
            return redirect(url_for('resultado', censo_id=r.id))
        except Exception:
            db.session.rollback()
            app.logger.exception('No fue posible guardar el diagnóstico nuevo')
            flash('No fue posible guardar el diagnóstico. Revisa los registros de la aplicación.', 'danger')
            return render_template('diagnostico.html'), 500
    return render_template('diagnostico.html')


# Equivalencias de respuestas a puntaje por componente, en escala de tres valores:
# 0 = no cumple, 0,5 = avance parcial, 1 = cumple. «No se tiene información» y
# «No aplica» no se cuentan. Se comparten entre el cálculo del diagnóstico, la
# ficha de cada entidad y los indicadores del Sistema Distrital de Archivos.
MAPAS_COMPONENTES = {
        'estrategico': [
            ('q1_politica', {'No existe': 0, 'En desarrollo': 0.5, 'Aprobada': 0.5,
                             'En implementación': 0.5, 'Implementada y con seguimiento': 1,
                             'No se tiene información': None}),
            ('q2_seguimiento', {'No': 0, 'Parcialmente': 0.5, 'Sí': 1,
                                'No se tiene información': None}),
        ],
        'administracion_archivos': [
            ('q4_depositos', {'No': 0, 'Parcialmente': 0.5, 'Sí': 1,
                              'No se tiene información': None}),
        ],
        'procesos_documentales': [
            ('q5_trd', {'No elaboradas': 0, 'En elaboración': 0.5, 'En evaluación': 0.5,
                        'Convalidadas': 0.5, 'En implementación': 0.5, 'Implementadas': 1,
                        'Requieren actualización': 0.5, 'No aplica': None,
                        'No se tiene información': None}),
        ],
        'tecnologico': [
            ('q7_sgdea', {'No': 0, 'Parcialmente': 0.5, 'Sí': 1,
                          'No se tiene información': None}),
        ],
        'cultural': [
            ('q9_capacitacion', {'No se realiza': 0, 'Ocasional': 0.5,
                                 'Planificada y periódica': 1, 'No se tiene información': None}),
        ],
}


class _ComponentesAnteriores(dict):
    """Puntajes de un formulario anterior. Al consultarlos con la clave de un componente del cuestionario
    vigente que tiene equivalente (Documental ← Procesos de gestión documental; Cultura archivística ←
    Cultural), devuelve el valor equivalente, para que los tableros no pierdan esos diagnósticos.
    No agrega claves: el promedio general sigue calculándose solo con los componentes propios."""
    EQUIVALENTES = {'documental': 'procesos_documentales', 'cultura': 'cultural'}

    def get(self, clave, defecto=None):
        if clave not in self and clave in self.EQUIVALENTES:
            return super().get(self.EQUIVALENTES[clave], defecto)
        return super().get(clave, defecto)


def puntajes_componentes(form):
    """Puntaje de 0 a 1 de cada componente (None si no hay respuestas puntuables).

    Los diagnósticos con el cuestionario vigente o con el de 72 preguntas se calculan con su
    propio cuestionario; los anteriores, con las equivalencias de MAPAS_COMPONENTES.
    """
    Q = cq.definicion(form)
    if Q is cq:
        return cq.puntajes_componentes(form)
    if Q is not None:
        return _ComponentesAnteriores(Q.puntajes_componentes(form))
    componentes = _ComponentesAnteriores()
    for componente, preguntas in MAPAS_COMPONENTES.items():
        valores = []
        for campo, opciones in preguntas:
            valor = opciones.get(form.get(campo, ''))
            if valor is not None:
                valores.append(valor)
        componentes[componente] = (sum(valores) / len(valores)) if valores else None
    return componentes


def calcular_diagnostico_nuevo(form):
    """Nivel de madurez: promedio de los cinco componentes (20 % cada uno).

    Cada componente es el promedio de sus preguntas (No = 0, Parcialmente = 0,5,
    Sí = 1); «N/A – No aplica» no se cuenta. Las preguntas de caracterización y las
    hijas son informativas y no suman puntaje.
    """
    componentes = puntajes_componentes(form)
    puntajes = [v for v in componentes.values() if v is not None]
    ima = round((sum(puntajes) / len(puntajes)) * 100, 2) if puntajes else 0
    total = round(sum(puntajes), 2)
    aplicables = float(len(puntajes))
    if ima <= UMBRAL_BAJO: nivel = 'Bajo'
    elif ima <= UMBRAL_MEDIO: nivel = 'Medio'
    else: nivel = 'Alto'
    return total, aplicables, ima, nivel

@app.route('/resultado/<int:censo_id>')
def resultado(censo_id):
    # Solo lo ve la persona que envió el diagnóstico (en su sesión) o el equipo administrador.
    registro = Censo.query.get_or_404(censo_id)
    if not _puede_ver_censo(registro):
        abort(404)
    respuestas, actual, componentes = _puntajes_de(registro)
    return render_template('resultado.html', censo=registro, formulario_actual=actual,
                           tabla_componentes=tabla_componentes(respuestas, componentes) if actual else [])

@app.route('/normatividad')
def normatividad():
    textos = {t.norma: t.id for t in TextoNorma.query.filter_by(estado='listo').all()}
    return render_template('normatividad.html', normatividad=NORMATIVIDAD, niveles=NIVELES_NORMATIVOS, textos=textos,
                           guias=normas_texto.GUIAS)

@app.route('/ayuda')
def ayuda():
    return render_template('ayuda.html')


@app.route('/patrimonio-documental')
def patrimonio_documental():
    # Las citas de artículos de la página llevan al texto del Acuerdo 001 de 2024 y del Decreto 1080 de 2015.
    ids = {t.norma: t.id for t in TextoNorma.query.filter(
        TextoNorma.estado == 'listo', TextoNorma.norma.in_(['Acuerdo No. 001 de 2024', 'Decreto 1080 de 2015', 'Ley 397 de 1997', 'Ley 1185 de 2008',
                                                            'Ley 594 de 2000', 'Ley 1437 de 2011', 'Constitución Política de Colombia',
                                                            'Resolución 031 de 2017', 'Ley 1448 de 2011', 'Decreto 1084 de 2015'])).all()}
    return render_template('patrimonio.html', ids=ids, acuerdo_id=ids.get('Acuerdo No. 001 de 2024'), decreto_id=ids.get('Decreto 1080 de 2015'))


@app.route('/archivos-derechos-humanos')
def archivos_ddhh():
    return render_template('archivos_ddhh.html')


@app.route('/diagnostico/guia')
def guia_diagnostico():
    return render_template('guia_diagnostico.html', cuestionario=cq)



ADMIN_INACTIVIDAD_SEG = 60 * 60
_INTENTOS_LOGIN = {}  # IP -> lista de marcas de tiempo de intentos fallidos


def _ip_cliente():
    return (request.headers.get('X-Forwarded-For', request.remote_addr or '').split(',')[0]).strip()


def destino_seguro(ruta, defecto):
    """Ruta local a la que se puede volver con GET. Evita redirecciones externas y que, tras
    iniciar sesión, el navegador abra con GET una dirección que solo recibe formularios
    (eso producía «Method Not Allowed»)."""
    ruta = (ruta or '').strip()
    if not ruta.startswith('/') or ruta.startswith('//'):
        return defecto
    try:
        app.url_map.bind('localhost').match(ruta.split('?')[0], method='GET')
    except Exception:
        return defecto
    return ruta


def _volver_tras_login():
    """Para un GET, la misma página; para un formulario (POST), la página desde donde se envió."""
    if request.method == 'GET':
        return request.full_path.rstrip('?')
    ref = request.referrer or ''
    if ref.startswith(request.host_url):
        return '/' + ref[len(request.host_url):]
    return url_for('admin')


def admin_required(view):
    """Exige una sesión administrativa válida para las rutas protegidas."""
    @wraps(view)
    def wrapped_view(*args, **kwargs):
        if not session.get("admin_authenticated"):
            if request.method != 'GET':
                flash("Su sesión administrativa terminó. Ingrese de nuevo y vuelva a guardar los cambios.", "warning")
            return redirect(url_for("admin_login", next=_volver_tras_login()))
        # Cierre automático tras 60 minutos sin actividad.
        if time.time() - session.get("admin_ultima_actividad", 0) > ADMIN_INACTIVIDAD_SEG:
            session.clear()
            flash("La sesión administrativa se cerró por inactividad." + (" Ingrese de nuevo y vuelva a guardar los cambios." if request.method != 'GET' else ""), "warning")
            return redirect(url_for("admin_login", next=_volver_tras_login()))
        session["admin_ultima_actividad"] = time.time()
        return view(*args, **kwargs)
    return wrapped_view


# MÓDULO NUEVO: mapa de entidades. No modifica las rutas existentes.
@app.route('/admin/mapa-entidades')
@admin_required
def mapa_entidades():
    # La clave es pública en el navegador: restríngela por dominio en Google Cloud.
    # No almacena coordenadas de Google de forma permanente; el mapa consulta la ubicación al seleccionar una entidad.
    return render_template(
        'mapa_entidades.html',
        google_maps_api_key=os.environ.get('GOOGLE_MAPS_API_KEY', '').strip()
    )


@app.route('/api/admin/mapa-entidades')
@admin_required
def api_mapa_entidades():
    """Entrega al mapa el directorio y el último diagnóstico por código de entidad.

    El código del directorio es el vínculo principal. Para registros históricos que
    no tengan código, se usa como respaldo el nombre normalizado de la entidad.
    Las coordenadas verificadas en el directorio tienen prioridad; las ubicaciones
    geocodificadas bajo demanda se conservan en una tabla independiente.
    """
    directorio = obtener_directorio()
    registros = Censo.query.order_by(Censo.fecha.desc(), Censo.id.desc()).all()

    clave_nombre = clave_entidad

    por_codigo = {}
    por_nombre = {}

    # Al venir en orden descendente, setdefault conserva el diagnóstico más reciente.
    for registro in registros:
        try:
            respuestas = json.loads(registro.respuestas_json or '{}')
            if not isinstance(respuestas, dict):
                respuestas = {}
        except (TypeError, ValueError):
            respuestas = {}

        codigo = str(registro.codigo_entidad or respuestas.get('codigo_entidad', '') or '').strip()
        nombre = clave_nombre(registro.nombre_entidad)
        diagnostico = {
            'id': registro.id,
            'ima': round(float(registro.ima or 0), 2),
            'nivel': registro.nivel or 'Sin clasificar',
            'fecha': registro.fecha.strftime('%Y-%m-%d') if registro.fecha else '',
            'nombre_registrado': registro.nombre_entidad or ''
        }
        if codigo:
            por_codigo.setdefault(codigo, diagnostico)
        if nombre:
            por_nombre.setdefault(nombre, diagnostico)

    def leer_coordenada(fila, posibles_nombres, minimo, maximo):
        raw = next((fila.get(nombre) for nombre in posibles_nombres if fila.get(nombre)), '')
        try:
            valor = float(str(raw).strip().replace(',', '.'))
            return valor if minimo <= valor <= maximo else None
        except (TypeError, ValueError):
            return None

    salida = []
    ubicaciones_guardadas = {
        ubicacion.codigo_entidad: ubicacion
        for ubicacion in UbicacionEntidad.query.all()
    }
    for fila in directorio:
        codigo = str(fila.get('Código', '') or '').strip()
        nombre = str(fila.get('Entidad', '') or '').strip()
        diagnostico = por_codigo.get(codigo) if codigo else None
        if diagnostico is None:
            diagnostico = por_nombre.get(clave_nombre(nombre))

        # Si el directorio ya tiene coordenadas, estas tienen prioridad. Si no,
        # se utilizan las coordenadas geocodificadas y guardadas previamente.
        latitud = leer_coordenada(fila, ['Latitud', 'latitud', 'Latitude'], -90, 90)
        longitud = leer_coordenada(fila, ['Longitud', 'longitud', 'Longitude'], -180, 180)
        fuente_ubicacion = 'directorio' if latitud is not None and longitud is not None else ''
        direccion_geocodificada = ''
        ubicacion_guardada = ubicaciones_guardadas.get(codigo) if codigo else None
        if (latitud is None or longitud is None) and ubicacion_guardada:
            latitud = ubicacion_guardada.latitud
            longitud = ubicacion_guardada.longitud
            fuente_ubicacion = ubicacion_guardada.fuente or 'Nominatim / OpenStreetMap'
            direccion_geocodificada = ubicacion_guardada.direccion_geocodificada or ''

        salida.append({
            'codigo': codigo,
            'nombre': nombre,
            'sigla': fila.get('Sigla', ''),
            'clasificacion': fila.get('Clasificación preliminar', 'Sin clasificación'),
            'ambito': fila.get('Ámbito', ''),
            'grupo': fila.get('Grupo / relación con el Distrito', ''),
            'direccion': fila.get('Dirección', ''),
            'responsable': fila.get('Responsable de gestión documental', ''),
            'cargo': fila.get('Cargo Responsable GD', ''),
            'correo': fila.get('Correo Responsable GD', ''),
            'telefono': fila.get('Teléfono Responsable GD', ''),
            'web': fila.get('Sitio web / fuente', ''),
            'latitud': latitud,
            'longitud': longitud,
            'ubicacion_fuente': fuente_ubicacion,
            'direccion_geocodificada': direccion_geocodificada,
            'diagnostico': diagnostico
        })

    con_diagnostico = sum(1 for entidad in salida if entidad['diagnostico'] is not None)
    return jsonify({
        'entidades': salida,
        'total': len(salida),
        'con_diagnostico': con_diagnostico,
        'sin_diagnostico': len(salida) - con_diagnostico
    })


@app.route('/api/admin/mapa-entidades/ubicacion', methods=['POST'])
@admin_required
def api_guardar_ubicacion_entidad():
    """Guarda en una tabla independiente la ubicación encontrada para una entidad.

    Solo acepta códigos presentes en directorio_entidades.csv y coordenadas válidas.
    No modifica el registro del diagnóstico ni el directorio original.
    """
    datos = request.get_json(silent=True) or {}
    codigo = str(datos.get('codigo', '') or '').strip()
    if not codigo:
        return jsonify({'error': 'Falta el código de la entidad.'}), 400

    fila = next((f for f in obtener_directorio()
                 if str(f.get('Código', '') or '').strip() == codigo), None)
    if not fila:
        return jsonify({'error': 'El código no existe en el directorio.'}), 404

    try:
        latitud = float(datos.get('latitud'))
        longitud = float(datos.get('longitud'))
    except (TypeError, ValueError):
        return jsonify({'error': 'Las coordenadas no son válidas.'}), 400

    if not (-90 <= latitud <= 90 and -180 <= longitud <= 180):
        return jsonify({'error': 'Las coordenadas están fuera de rango.'}), 400

    ubicacion = UbicacionEntidad.query.filter_by(codigo_entidad=codigo).first()
    if ubicacion is None:
        ubicacion = UbicacionEntidad(codigo_entidad=codigo)
    ubicacion.latitud = latitud
    ubicacion.longitud = longitud
    ubicacion.direccion_geocodificada = str(datos.get('direccion_geocodificada', '') or '')[:2000]
    ubicacion.fuente = 'Nominatim / OpenStreetMap'

    try:
        db.session.add(ubicacion)
        db.session.commit()
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudo guardar la ubicación de la entidad %s', codigo)
        return jsonify({'error': 'No se pudo guardar la ubicación.'}), 500

    return jsonify({
        'ok': True,
        'codigo': codigo,
        'latitud': ubicacion.latitud,
        'longitud': ubicacion.longitud,
        'fuente': ubicacion.fuente
    })


@app.route('/api/admin/mapa-entidades/ubicaciones', methods=['DELETE'])
@admin_required
def api_reiniciar_ubicaciones_entidades():
    """Borra solamente la caché de coordenadas geocodificadas.

    No elimina ni modifica diagnósticos, ni el CSV del directorio.
    Se usa para corregir ubicaciones guardadas incorrectamente.
    """
    try:
        cantidad = UbicacionEntidad.query.delete(synchronize_session=False)
        db.session.commit()
        return jsonify({'ok': True, 'eliminadas': cantidad})
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudo reiniciar la caché de ubicaciones')
        return jsonify({'error': 'No se pudo limpiar la caché de coordenadas.'}), 500


@app.route('/admin/login', methods=['GET', 'POST'])
def admin_login():
    if request.method == 'POST':
        configured_password = os.environ.get('ADMIN_PASSWORD', '')
        if not configured_password:
            flash('El acceso administrativo no está configurado. Contacte al administrador técnico.', 'danger')
            return render_template('admin_login.html'), 503

        ip = _ip_cliente()
        recientes = [t for t in _INTENTOS_LOGIN.get(ip, []) if time.time() - t < 900]
        _INTENTOS_LOGIN[ip] = recientes
        if len(recientes) >= 5:
            flash('Demasiados intentos fallidos. Espere 15 minutos e intente de nuevo.', 'danger')
            return render_template('admin_login.html'), 429

        if hmac.compare_digest(request.form.get('password', '').encode(), configured_password.encode()):
            _INTENTOS_LOGIN.pop(ip, None)
            session.clear()
            session['admin_authenticated'] = True
            session['admin_ultima_actividad'] = time.time()
            flash('Acceso administrativo autorizado.', 'success')
            # Solo rutas locales que se abran con GET (nunca la dirección de un formulario).
            return redirect(destino_seguro(request.args.get('next', ''), url_for('admin')))

        _INTENTOS_LOGIN[ip].append(time.time())
        app.logger.warning('Intento fallido de acceso administrativo desde %s', ip)
        flash('Contraseña incorrecta.', 'danger')

    return render_template('admin_login.html')


@app.route('/admin/logout', methods=['POST'])
def admin_logout():
    session.clear()
    flash('Sesión administrativa cerrada.', 'success')
    return redirect(url_for('admin_login'))


@app.route('/admin')
@admin_required
def admin():
    # Del más crítico al más avanzado: índice ascendente; a igual índice, el más reciente primero.
    registros=Censo.query.order_by(Censo.ima.asc(), Censo.fecha.desc(), Censo.id.desc()).all()
    promedio=round(sum(x.ima for x in registros)/len(registros),2) if registros else 0
    niveles={}
    sectores=sorted({(x.sector or 'Sin sector') for x in registros})
    for x in registros:
        niveles[x.nivel or 'Sin clasificar']=niveles.get(x.nivel or 'Sin clasificar',0)+1

    def semaforo(ima):
        # Clasificación simplificada en tres niveles: Bajo, Medio y Alto.
        if ima <= UMBRAL_BAJO: return {'label':'Bajo','color':'#dc3545','class':'low','texto':'#b42318'}
        if ima <= UMBRAL_MEDIO: return {'label':'Medio','color':'#e0a800','class':'medium','texto':'#7a5a00'}
        return {'label':'Alto','color':'#198754','class':'high','texto':'#14532d'}

    semaforos={
        'Bajo':sum(1 for x in registros if (x.ima or 0) <= UMBRAL_BAJO),
        'Medio':sum(1 for x in registros if UMBRAL_BAJO < (x.ima or 0) <= UMBRAL_MEDIO),
        'Alto':sum(1 for x in registros if (x.ima or 0) > UMBRAL_MEDIO),
    }
    ranking=[{'nombre':_sda_nombre(x),'ima':round(x.ima or 0,2),'nivel':semaforo(x.ima or 0)['label'],'semaforo':semaforo(x.ima or 0)['label']} for x in sorted(registros,key=lambda r:r.ima or 0,reverse=True)]

    # Avance promedio por componente, calculado con las respuestas del formulario vigente.
    # Si no hay respuestas nuevas, se usa el promedio de instrumentos (pregunta 6) de
    # los censos anteriores para no perder esos registros.
    sumas={clave:[0.0,0] for clave,_ in SDA_COMPONENTES}
    instrumentos_totales={nombre:[0.0,0] for nombre in INSTRUMENTOS}
    for x in registros:
        try: respuestas=json.loads(x.respuestas_json or '{}')
        except (TypeError,ValueError): respuestas={}
        if isinstance(respuestas, dict) and respuestas:
            comps=puntajes_componentes(respuestas)
            for clave in sumas:
                valor=comps.get(clave)
                if valor is not None:
                    sumas[clave][0]+=valor; sumas[clave][1]+=1
        try: antiguas=json.loads(x.q6_json or '{}')
        except (TypeError,ValueError): antiguas={}
        if isinstance(antiguas, dict):
            for nombre,valor in antiguas.items():
                if nombre in instrumentos_totales and valor in ('0','0.5','1'):
                    instrumentos_totales[nombre][0]+=float(valor); instrumentos_totales[nombre][1]+=1
    instrumentos_labels=[]; instrumentos_valores=[]
    for clave,nombre in SDA_COMPONENTES:
        suma,cantidad=sumas[clave]
        if cantidad:
            instrumentos_labels.append(nombre); instrumentos_valores.append(round(suma/cantidad*100,2))
    if not instrumentos_labels:
        for nombre,(suma,cantidad) in instrumentos_totales.items():
            if cantidad:
                instrumentos_labels.append(nombre); instrumentos_valores.append(round(suma/cantidad*100,2))
    # Evolución: entidades con dos o más diagnósticos, primer resultado frente al último.
    por_entidad = {}
    for x in sorted(registros, key=lambda r: (r.fecha or datetime.min, r.id)):
        por_entidad.setdefault(_ficha_clave(x), []).append(x)
    evolucion = []
    for lista in por_entidad.values():
        if len(lista) > 1:
            primero, ultimo = lista[0], lista[-1]
            evolucion.append({'nombre': _sda_nombre(ultimo), 'id': ultimo.id, 'n': len(lista),
                              'inicial': primero.ima or 0, 'actual': ultimo.ima or 0,
                              'cambio': round((ultimo.ima or 0) - (primero.ima or 0), 1)})
    evolucion.sort(key=lambda e: -e['cambio'])
    resumen_evolucion = {'mejoraron': sum(1 for e in evolucion if e['cambio'] > 0),
                         'iguales': sum(1 for e in evolucion if e['cambio'] == 0),
                         'bajaron': sum(1 for e in evolucion if e['cambio'] < 0),
                         'promedio': round(sum(e['cambio'] for e in evolucion) / len(evolucion), 1) if evolucion else 0}
    return render_template('admin.html',registros=registros,promedio=promedio,niveles=niveles,
        sectores=sectores,semaforos=semaforos,ranking=ranking,instrumentos_labels=instrumentos_labels,
        instrumentos_valores=instrumentos_valores,semaforo_fn=semaforo,evolucion=evolucion,
        resumen_evolucion=resumen_evolucion, clave_de=_ficha_clave,
        analisis=_analisis_seguro(), total_directorio=len(obtener_directorio()),
        estados_acomp={k: _estado_acompanamiento(v) for k, v in _acompanamientos_por_entidad().items()})


@app.route('/admin/eliminar-diagnostico/<int:censo_id>', methods=['POST'])
@admin_required
def eliminar_diagnostico(censo_id):
    """Elimina solo el diagnóstico seleccionado, previa confirmación en el panel."""
    registro = db.session.get(Censo, censo_id)
    if registro is None:
        flash('El diagnóstico seleccionado ya no existe.', 'warning')
        return redirect(url_for('admin'))

    nombre = registro.nombre_entidad
    try:
        db.session.delete(registro)
        db.session.commit()
        flash(f'Se eliminó el diagnóstico de «{nombre}».', 'success')
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudo eliminar el diagnóstico %s', censo_id)
        flash('No fue posible eliminar el diagnóstico. No se realizaron cambios.', 'danger')
    return redirect(url_for('admin'))


def _campos_evidencia(respuestas):
    """Campos con enlace de evidencia (o «Enlace no disponible») que la administración revisa en la ficha."""
    Q = cq.definicion(respuestas)
    if Q is not None:
        return [h['campo'] for p in Q.PREGUNTAS for h in p['hijas']
                if h['tipo'] == 'url' and Q.hija_visible(h, respuestas, p) and _valor_hija(h, respuestas)]
    return [c for c, v in respuestas.items() if c.startswith('evidencia_') and v]


def _detalle_puntajes(respuestas):
    """Puntaje por pregunta (1, 0,5, 0, «N/A» o None si no se respondió) y por subcomponente (0 a 1)."""
    preguntas, subcomponentes = {}, {}
    for comp in cq.COMPONENTES:
        for sub in comp['subcomponentes']:
            valores = []
            for p in sub['preguntas']:
                v = cq.puntaje_pregunta(p, respuestas)
                if v is None:
                    preguntas[p['n']] = ('Informativa' if p.get('informativa') else 'N/A') if respuestas.get(p['campo']) else None
                else:
                    preguntas[p['n']] = v
                    valores.append(v)
            subcomponentes[(comp['clave'], sub['nombre'])] = (sum(valores) / len(valores)) if valores else None
    return preguntas, subcomponentes


def _detalle_respuestas(respuestas, revision):
    """Por pregunta del cuestionario vigente: respuesta, información complementaria, evidencia y su revisión.
    revision: {campo: (verificada, fecha)} de VerificacionEvidencia."""
    filas = {}
    for p in cq.PREGUNTAS:
        codigo = respuestas.get(p['campo'], '')
        complementos, enlaces, estados, fechas = [], [], [], []
        complementos += [f"{fila}: {valor}" for fila, valor in cq.filas_respondidas(p, respuestas)]
        for h in p['hijas']:
            if not cq.hija_visible(h, respuestas, p):
                continue
            v = _valor_hija(h, respuestas)
            if not v:
                continue
            if h['tipo'] == 'url':
                enlaces.append(str(v))
                verificada, fecha = revision.get(h['campo'], (None, None))
                estados.append('Aprobada' if verificada is True else 'No aprobada' if verificada is False else 'Sin revisar')
                if fecha:
                    fechas.append(fecha)
            else:
                texto = '; '.join(v) if isinstance(v, list) else str(v)
                complementos.append(f"{h['etiqueta']}: {' '.join(texto.split()) if h['tipo'] != 'matriz' else texto}")
        filas[p['n']] = {'respuesta': cq.etiqueta_opcion(p, codigo) if codigo else '',
                         'complemento': '\n'.join(complementos), 'evidencia': '\n'.join(enlaces),
                         'revision': ' · '.join(estados), 'fecha_revision': max(fechas) if fechas else None}
    return filas


def _solicitudes_abiertas_por_nit():
    """Solicitudes de Servicios en línea que no están cerradas, por NIT: «Asistencia técnica: tema · estado»."""
    mapa = {}
    for s in SolicitudSistema.query.filter(SolicitudSistema.estado != 'Cerrada').order_by(SolicitudSistema.creado_en).all():
        tipo = SDA_TIPOS.get(s.tipo, {}).get('nombre', s.tipo)
        mapa.setdefault(nit_base(s.nit), []).append(f'{tipo}: {s.tema} · {s.estado}')
    return {k: '; '.join(v) for k, v in mapa.items() if k}


def _convalidaciones_por_nit():
    """TRD y TVD convalidadas registradas por el Consejo, por NIT, con el año de la más reciente de cada una."""
    mapa = {}
    for c in ConvalidacionCDA.query.order_by(ConvalidacionCDA.fecha_convalidacion.desc(), ConvalidacionCDA.id.desc()).all():
        instr = mapa.setdefault(nit_base(c.nit), {})
        if c.instrumento not in instr and c.fecha_convalidacion:
            instr[c.instrumento] = f'{c.instrumento} {c.fecha_convalidacion.year}'
    return {k: ' · '.join(v[i] for i in ('TRD', 'TVD') if i in v) for k, v in mapa.items() if k and v}


def _entidades_para_matriz():
    """Datos de la matriz de priorización: diagnóstico más reciente de cada entidad, por componente, con su
    evolución, revisión de evidencias, convalidaciones, solicitudes abiertas y datos de contacto.
    Cada entidad lleva '_clave' (la misma de la ficha) para ubicarla."""
    acomp = _acompanamientos_por_entidad()
    solicitudes = _solicitudes_abiertas_por_nit()
    convalidaciones = _convalidaciones_por_nit()
    revisiones = {}
    for v in VerificacionEvidencia.query.all():
        revisiones.setdefault(v.censo_id, {})[v.campo] = (v.verificada, v.actualizado)
    grupos, orden = {}, []
    for r in Censo.query.order_by(Censo.fecha.desc(), Censo.id.desc()).all():
        clave = (r.codigo_entidad or '').strip() or clave_entidad(_sda_nombre(r))
        if clave not in grupos:
            orden.append(clave)
        grupos.setdefault(clave, []).append(r)
    entidades = []
    for clave in orden:
        historial = grupos[clave]
        r = historial[0]
        respuestas, actual, componentes = _puntajes_de(r)
        if not actual:
            continue  # registros muy antiguos sin respuestas por componente
        es_actual = cq.es_actual(respuestas)
        conteos = {}
        if es_actual:
            for fila, (clave_c, _) in zip(tabla_componentes(respuestas, componentes), SDA_COMPONENTES):
                conteos[clave_c] = {'si': fila['si'], 'parcial': fila['parcial'], 'no': fila['no'], 'na': fila['na']}
        nit = respuestas.get('nit_entidad') or ''
        if not nit and '| NIT:' in (r.nombre_entidad or ''):
            nit = r.nombre_entidad.split('| NIT:')[-1].strip()
        # Diagnóstico anterior comparable: el más reciente anterior hecho con el mismo cuestionario.
        anterior = None
        for x in historial[1:]:
            resp_x, actual_x, _ = _puntajes_de(x)
            if actual_x and _version_de(resp_x) == _version_de(respuestas):
                anterior = x
                break
        # Serie por vigencia: el diagnóstico más reciente de cada año, solo con el cuestionario vigente.
        vigencias = {}
        for x in historial:
            if x.fecha and x.fecha.year not in vigencias and cq.es_actual(_puntajes_de(x)[0]):
                vigencias[x.fecha.year] = x.ima or 0
        campos_ev = _campos_evidencia(respuestas)
        rev = revisiones.get(r.id, {})
        aprobadas = sum(1 for c in campos_ev if rev.get(c, (None,))[0] is True)
        no_aprobadas = sum(1 for c in campos_ev if rev.get(c, (None,))[0] is False)
        def dato(campo):
            return ' '.join(str(respuestas.get(campo) or '').split())
        entidad = {
            'nombre': _sda_nombre(r), 'nit': nit, 'codigo': r.codigo_entidad or '',
            'sector': (r.sector or '').strip() or 'Sin sector',
            'naturaleza': (r.naturaleza or '').strip() or 'Sin dato',
            'fecha': r.fecha, 'version': cq.VERSION if es_actual else 'Anterior',
            'ima': r.ima or 0, 'componentes': componentes, 'conteos': conteos,
            'acompanamiento': _estado_acompanamiento(acomp.get(clave)),
            'componente_debil': texto_mas_debil([(n, componentes.get(c)) for c, n in SDA_COMPONENTES]),
            'anterior': (anterior.ima or 0) if anterior else None,
            'fecha_anterior': anterior.fecha if anterior else None,
            'vigencias': vigencias,
            'evidencias': {'total': len(campos_ev), 'aprobadas': aprobadas, 'no_aprobadas': no_aprobadas,
                           'pendientes': len(campos_ev) - aprobadas - no_aprobadas},
            'solicitudes': solicitudes.get(nit_base(nit), '') if nit_base(nit) else '',
            'convalidaciones': convalidaciones.get(nit_base(nit), '') if nit_base(nit) else '',
            'diagnosticos': len(historial),
            'contacto': {'responsable': dato('responsable_nombre') or (r.responsable or '').strip(),
                         'cargo': dato('responsable_cargo'), 'correo': dato('responsable_correo'),
                         'telefono': dato('telefono_responsable') or dato('telefono_entidad'),
                         'direccion': dato('direccion_entidad')},
        }
        if es_actual:
            entidad['instrumentos'], entidad['instrumentos_pendientes'] = _estado_instrumentos(respuestas)
            entidad['preguntas'], entidad['subcomponentes'] = _detalle_puntajes(respuestas)
            entidad['detalle'] = _detalle_respuestas(respuestas, rev)
        entidad['_clave'] = clave
        entidades.append(entidad)
    return entidades


def _matriz_xlsx(entidades, referencia=None):
    # Solo las preguntas que suman puntaje: las informativas no tienen cumplimiento que comparar.
    estructura = [(c['clave'], c['nombre'], [(s['nombre'], [(p['n'], p['tema']) for p in s['preguntas'] if not p.get('informativa')])
                                             for s in c['subcomponentes']]) for c in cq.COMPONENTES]
    textos = {p['n']: p['texto'] for p in cq.PREGUNTAS}
    return generar_matriz_priorizacion(entidades, SDA_COMPONENTES, UMBRAL_BAJO, UMBRAL_MEDIO, instrumentos=INSTRUMENTOS_MATRIZ,
                                       estructura=estructura, textos=textos, referencia=referencia)


XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'


@app.route('/admin/exportar-priorizacion')
@admin_required
def exportar_priorizacion():
    """Matriz de priorización de todas las entidades."""
    salida = _matriz_xlsx(_entidades_para_matriz())
    nombre = f"Matriz_priorizacion_CDA_{datetime.now():%Y-%m-%d}.xlsx"
    return send_file(salida, as_attachment=True, download_name=nombre, mimetype=XLSX_MIME)


@app.route('/admin/diagnostico/<int:censo_id>/matriz-excel')
@admin_required
def exportar_matriz_entidad(censo_id):
    """Matriz de una sola entidad, con el formato de la matriz de priorización, para uso interno del Consejo.
    Toma el diagnóstico más reciente de la entidad; los promedios y puestos frente a todas las entidades
    van como valores fijos, sin datos de otras entidades."""
    censo = db.session.get(Censo, censo_id) or abort(404)
    entidades = _entidades_para_matriz()
    clave = _ficha_clave(censo)
    entidad = next((e for e in entidades if e['_clave'] == clave), None)
    if entidad is None:
        flash('Esta entidad no tiene un diagnóstico con resultados por componente para generar la matriz.', 'warning')
        return redirect(url_for('ficha_diagnostico', censo_id=censo_id))
    salida = _matriz_xlsx([entidad], referencia=calcular_referencia(entidades, entidad, UMBRAL_BAJO))
    from werkzeug.utils import secure_filename
    base = secure_filename(entidad['nombre'].replace(' ', '_'))[:60] or 'entidad'
    return send_file(salida, as_attachment=True, download_name=f'Matriz_{base}_{datetime.now():%Y-%m-%d}.xlsx', mimetype=XLSX_MIME)


@app.route('/admin/exportar-excel')
@admin_required
def exportar_excel():
    """Matriz consolidada: todas las respuestas de todos los diagnósticos, con el estilo de la matriz de priorización."""
    legado_enc = (['P5 - Instrumentos archivísticos'] + [f'P6 - {nombre}' for nombre in INSTRUMENTOS]
                  + ['P7 - TRD', 'P8 - Organización del archivo', 'P9 - PGD', 'P10 - PINAR', 'P11', 'P12', 'P13',
                     'P14 - Organización e inventarios', 'P15', 'P16 - Conservación', 'P17', 'P18', 'P19', 'P20', 'P21',
                     'Puntaje obtenido', 'Variables aplicables'])
    vistos, registros = set(), []
    for r in Censo.query.order_by(Censo.fecha.desc(), Censo.id.desc()).all():
        respuestas, _, componentes = _puntajes_de(r)
        clave = _ficha_clave(r)
        nit = respuestas.get('nit_entidad') or ''
        if not nit and '| NIT:' in (r.nombre_entidad or ''):
            nit = r.nombre_entidad.split('| NIT:')[-1].strip()
        legado = None
        if not cq.es_estructurado(respuestas) and not respuestas.get('q1_politica'):
            try:
                instrumentos = json.loads(r.q6_json or '{}')
                instrumentos = instrumentos if isinstance(instrumentos, dict) else {}
            except (TypeError, ValueError):
                instrumentos = {}
            valores = ([r.q5] + [instrumentos.get(nombre, '') for nombre in INSTRUMENTOS]
                       + [r.q7, r.q8, r.q9, r.q10, r.q11, r.q12, r.q13, r.q14, r.q15, r.q16, r.q17, r.q18, r.q19, r.q20, r.q21,
                          r.puntaje_obtenido, r.variables_aplicables])
            legado = dict(zip(legado_enc, valores))
        registros.append({'entidad': _sda_nombre(r), 'nit': nit, 'codigo': r.codigo_entidad or respuestas.get('codigo_entidad', ''),
                          'fecha': r.fecha, 'mas_reciente': clave not in vistos, 'es_actual': cq.es_actual(respuestas),
                          'es_72': cq.definicion(respuestas) is cq.cuestionario_v04,
                          'respuestas': respuestas, 'componentes': componentes or {}, 'ima': r.ima, 'legado': legado})
        vistos.add(clave)
    # Una entidad tras otra (en orden alfabético) y, dentro de cada una, del diagnóstico más reciente al más antiguo.
    registros.sort(key=lambda x: ((x['entidad'] or '').casefold(), -(x['fecha'].timestamp() if x['fecha'] else 0)))
    salida = generar_matriz_consolidada(registros, _valor_hija, UMBRAL_BAJO, UMBRAL_MEDIO,
                                        ficha_anterior=[s_ for s_ in FICHA_COMPONENTES_ANTERIOR],
                                        etiquetas_anterior=FICHA_ETIQUETAS, legado=legado_enc)
    return send_file(salida, as_attachment=True, download_name=f"Matriz_consolidada_CDA_{datetime.now():%Y-%m-%d}.xlsx",
                     mimetype=XLSX_MIME)


# ---------------------------------------------------------------------------
# MÓDULO NUEVO: Sistema Distrital de Archivos (tablero público).
# Solo lee los diagnósticos existentes; no crea tablas ni modifica registros.
# ---------------------------------------------------------------------------
# Mínimo de entidades para publicar indicadores agregados sin exponer a una
# entidad individual. El panel de administración siempre ve los datos.
SDA_MIN_ENTIDADES_PUBLICO = int(os.environ.get('SDA_MIN_ENTIDADES_PUBLICO', '3'))

# Componentes del cuestionario vigente (tableros, priorización, acompañamiento).
SDA_COMPONENTES = [(c['clave'], c['nombre']) for c in cq.COMPONENTES]
# Componentes de los formularios anteriores (de 10 y de 72 preguntas).
SDA_COMPONENTES_ANTERIOR = [
    ('estrategico', 'Estratégico'),
    ('administracion_archivos', 'Administración de archivos'),
    ('procesos_documentales', 'Procesos de gestión documental'),
    ('tecnologico', 'Tecnológico'),
    ('cultural', 'Cultural'),
]

# Etapa de las TRD en el orden del ciclo que acompaña el Consejo (pregunta 22 y su avance).
SDA_ETAPAS_TRD = [
    ('sin', 'Sin TRD'),
    ('elaboracion', 'En elaboración'),
    ('aprobada', 'Aprobada'),
    ('convalidada', 'Convalidada'),
    ('cuenta', 'Cuenta con TRD'),
]
TRD_PREGUNTA = 'p22'


def _etapa_trd(respuestas):
    """Etapa de las TRD según la pregunta 22: «Sí», «No» o el estado elegido con «Parcialmente»."""
    respuesta = respuestas.get(TRD_PREGUNTA)
    if respuesta == 'si':
        return 'cuenta'
    if respuesta == 'no':
        return 'sin'
    if respuesta != 'parcial':
        return 'Sin dato'
    avance = ' '.join(_sda_lista(respuestas.get(f'{TRD_PREGUNTA}_avance'))).lower()
    if 'no tiene trd' in avance:
        return 'sin'
    if any(t in avance for t in ('certificado de convalidación', 'las implementó', 'las publicó', 'las inscribió')):
        return 'convalidada'
    if any(t in avance for t in ('las aprobó', 'tramitó el proceso de convalidación')):
        return 'aprobada'
    return 'elaboracion'

# Temas de normalización: (clave, tema, instrumento o lineamiento sugerido, pregunta del cuestionario).
# Hay brecha cuando la entidad responde «No» a la pregunta.
SDA_TEMAS_NORMALIZACION = [
    ('politica', 'Política de Gestión Documental', 'Guía para formular, aprobar y hacer seguimiento a la política', 'p13'),
    ('pgd', 'Programa de Gestión Documental', 'Lineamiento para elaborar y ejecutar el PGD', 'p16'),
    ('pinar', 'Plan Institucional de Archivos', 'Modelo de PINAR y su actualización', 'p20'),
    ('depositos', 'Depósitos y condiciones de almacenamiento', 'Lineamiento de condiciones de depósitos', 'p57'),
    ('trd', 'Tablas de Retención Documental', 'Guía de elaboración y presentación de TRD y TVD', 'p22'),
    ('sic', 'Sistema Integrado de Conservación', 'Guía del Plan de Conservación y del Plan de Preservación Digital', 'p18'),
    ('sgdea', 'Documento electrónico y SGDEA', 'Lineamiento de requisitos para SGDEA', 'p67'),
    ('preservacion', 'Preservación digital', 'Guía del Plan de Preservación Digital a Largo Plazo', 'p63'),
    ('capacitacion', 'Capacitación en gestión documental', 'Plan distrital de capacitación en gestión documental', 'p81'),
    ('patrimonio', 'Patrimonio documental y archivos de DDHH', 'Lineamiento de identificación de fondos patrimoniales y de DDHH', 'p96'),
]

# Procesos de la gestión documental: subcomponentes del componente Documental del cuestionario.
SDA_PROCESOS = [sub for comp in cq.COMPONENTES if comp['clave'] == 'documental'
                for sub in comp['subcomponentes']]


def _sda_lista(valor):
    if isinstance(valor, list):
        return valor
    return [valor] if valor else []


def _sda_pct(parte, total):
    return round(parte * 100 / total, 1) if total else 0


def _sda_nombre(registro):
    return (registro.nombre_entidad or '').split(' | NIT')[0].strip() or 'Entidad sin nombre'


def indicadores_sistema_distrital():
    """Agrega los diagnósticos más recientes de cada entidad en indicadores por función."""
    registros = Censo.query.order_by(Censo.fecha.desc()).all()
    vistos, entidades = set(), []
    for r in registros:  # se conserva solo el diagnóstico más reciente por entidad
        clave = (r.codigo_entidad or '').strip() or clave_entidad(_sda_nombre(r))
        if clave in vistos:
            continue
        vistos.add(clave)
        try:
            respuestas = json.loads(r.respuestas_json or '{}')
        except (TypeError, ValueError):
            respuestas = {}
        if not isinstance(respuestas, dict):
            respuestas = {}
        entidades.append({
            'id': r.id, 'nombre': _sda_nombre(r), 'sector': (r.sector or 'Sin sector').strip() or 'Sin sector',
            'ima': round(r.ima or 0, 2), 'fecha': r.fecha, 'respuestas': respuestas,
            'componentes': puntajes_componentes(respuestas),
        })

    n = len(entidades)
    try:
        en_curso = BorradorDiagnostico.query.filter_by(estado='borrador').count()
    except Exception:
        en_curso = 0

    def nivel(ima):
        return 'Bajo' if ima <= UMBRAL_BAJO else ('Medio' if ima <= UMBRAL_MEDIO else 'Alto')

    niveles = {'Bajo': 0, 'Medio': 0, 'Alto': 0}
    for e in entidades:
        niveles[nivel(e['ima'])] += 1

    # SEGUIMIENTO: promedio por componente y por sector.
    componentes = []
    for clave, etiqueta in SDA_COMPONENTES:
        valores = [e['componentes'].get(clave) for e in entidades if e['componentes'].get(clave) is not None]
        criticas = sum(1 for v in valores if v < 0.5)
        componentes.append({
            'clave': clave, 'etiqueta': etiqueta, 'respondidas': len(valores),
            'promedio': round(sum(valores) / len(valores) * 100, 1) if valores else None,
            'brecha_critica': criticas, 'brecha_pct': _sda_pct(criticas, len(valores)),
        })
    sectores = {}
    for e in entidades:
        s = sectores.setdefault(e['sector'], {'sector': e['sector'], 'entidades': 0, 'suma': 0.0})
        s['entidades'] += 1
        s['suma'] += e['ima']
    sectores = sorted(({'sector': s['sector'], 'entidades': s['entidades'],
                        'promedio': round(s['suma'] / s['entidades'], 1)} for s in sectores.values()),
                      key=lambda s: (-s['entidades'], s['sector']))

    # ASISTENCIA TÉCNICA: prioridad de acompañamiento y componente más débil.
    prioridades = {'Alta': [], 'Media': [], 'Baja': []}
    for e in entidades:
        p = {'Bajo': 'Alta', 'Medio': 'Media', 'Alto': 'Baja'}[nivel(e['ima'])]
        debil = texto_mas_debil([(et, e['componentes'].get(c)) for c, et in SDA_COMPONENTES])
        prioridades[p].append({'id': e['id'], 'nombre': e['nombre'], 'ima': e['ima'],
                               'sector': e['sector'], 'componente_debil': debil, 'fecha': e['fecha']})
    for lista in prioridades.values():
        lista.sort(key=lambda x: x['ima'])
    focos = sorted([c for c in componentes if c['brecha_critica']], key=lambda c: -c['brecha_pct'])

    # NORMALIZACIÓN: temas con mayor proporción de entidades que responden «No».
    # Solo cuentan los diagnósticos del cuestionario vigente.
    con_dato = [e for e in entidades if cq.es_actual(e['respuestas'])]
    temas = []
    for clave, tema, instrumento, campo in SDA_TEMAS_NORMALIZACION:
        brecha = sum(1 for e in con_dato if e['respuestas'].get(campo) == 'no')
        temas.append({'clave': clave, 'tema': tema, 'instrumento': instrumento,
                      'entidades': brecha, 'pct': _sda_pct(brecha, len(con_dato))})
    temas.sort(key=lambda t: -t['pct'])
    procesos = []
    for sub in SDA_PROCESOS:
        valores = [v for e in con_dato for p in sub['preguntas']
                   for v in [cq.puntaje_pregunta(p, e['respuestas'])] if v is not None]
        procesos.append({'proceso': sub['nombre'], 'entidades': len(con_dato),
                         'pct': round(sum(valores) / len(valores) * 100, 1) if valores else 0})
    procesos.sort(key=lambda p: p['pct'])

    # EVALUACIÓN: ciclo de las TRD (pregunta 22).
    estados = {}
    for e in con_dato:
        estado = _etapa_trd(e['respuestas'])
        estados[estado] = estados.get(estado, 0) + 1
    etapas = [{'estado': est, 'etiqueta': et, 'entidades': estados.get(est, 0),
               'pct': _sda_pct(estados.get(est, 0), len(con_dato))} for est, et in SDA_ETAPAS_TRD]
    otros_trd = {k: v for k, v in estados.items() if k not in dict(SDA_ETAPAS_TRD)}
    con_trd_avanzada = [e for e in con_dato if _etapa_trd(e['respuestas']) in ('convalidada', 'cuenta')]
    con_evidencia = sum(1 for e in con_trd_avanzada if str(e['respuestas'].get(f'{TRD_PREGUNTA}_url', '')).startswith('http'))
    requieren_actualizacion = sum(1 for e in con_dato if e['respuestas'].get(TRD_PREGUNTA) in ('no', 'parcial'))

    return {
        'n': n, 'en_curso': en_curso, 'diagnosticos_totales': len(registros),
        'promedio': round(sum(e['ima'] for e in entidades) / n, 1) if n else None,
        'niveles': niveles, 'niveles_pct': {k: _sda_pct(v, n) for k, v in niveles.items()},
        'componentes': componentes, 'sectores': sectores,
        'prioridades': prioridades, 'focos': focos,
        'temas': temas, 'procesos': procesos, 'n_formulario_actual': len(con_dato),
        'etapas_trd': etapas, 'otros_trd': otros_trd,
        'trd_avanzada': len(con_trd_avanzada), 'trd_con_evidencia': con_evidencia,
        'trd_actualizacion': requieren_actualizacion,
        'actualizado': max((e['fecha'] for e in entidades), default=None),
    }


# ----- Indicadores del Sistema: solo administración -----
def _analisis_seguro():
    try:
        return indicadores_sistema_distrital()
    except Exception:
        app.logger.exception('No fue posible calcular el análisis del diagnóstico')
        return None


@app.route('/admin/sistema-distrital')
@admin_required
def admin_sistema_distrital():
    """Los indicadores se integraron al panel de Diagnósticos (sección «Análisis del diagnóstico»)."""
    return redirect(url_for('admin') + '#analisis')


@app.route('/api/admin/sistema-distrital/indicadores')
@admin_required
def api_sistema_distrital():
    """Indicadores agregados en JSON para uso administrativo (sin nombres de entidades)."""
    datos = indicadores_sistema_distrital()
    salida = {k: v for k, v in datos.items() if k not in ('prioridades', 'actualizado')}
    salida['prioridades'] = {k: len(v) for k, v in datos['prioridades'].items()}
    salida['actualizado'] = datos['actualizado'].isoformat() if datos['actualizado'] else None
    return jsonify(ok=True, **salida)


# ---------------------------------------------------------------------------
# Servicios en línea del Sistema Distrital: solicitudes de asistencia técnica y
# radicación de TRD/TVD para evaluación, con seguimiento por radicado.
# Tablas nuevas (se crean solas con db.create_all; no alteran las existentes).
# ---------------------------------------------------------------------------
class SolicitudSistema(db.Model):
    __tablename__ = 'solicitud_sistema'
    id = db.Column(db.Integer, primary_key=True)
    radicado = db.Column(db.String(40), unique=True, index=True)
    tipo = db.Column(db.String(20), nullable=False)          # asistencia | evaluacion
    entidad = db.Column(db.String(300), nullable=False)
    nit = db.Column(db.String(40), nullable=False)
    contacto_nombre = db.Column(db.String(200), nullable=False)
    contacto_cargo = db.Column(db.String(200))
    correo = db.Column(db.String(200), nullable=False)
    telefono = db.Column(db.String(60))
    tema = db.Column(db.String(200), nullable=False)          # tema de asistencia o instrumento
    modalidad = db.Column(db.String(60))
    enlace_documentos = db.Column(db.String(600))
    personas = db.Column(db.Integer)                          # personas a capacitar (solicitudes de capacitación)
    descripcion = db.Column(db.Text, nullable=False)
    estado = db.Column(db.String(60), nullable=False)
    nota_interna = db.Column(db.Text)
    creado_en = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    actualizado_en = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)


class SolicitudEvento(db.Model):
    __tablename__ = 'solicitud_evento'
    id = db.Column(db.Integer, primary_key=True)
    solicitud_id = db.Column(db.Integer, db.ForeignKey('solicitud_sistema.id'), nullable=False, index=True)
    fecha = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    estado = db.Column(db.String(60), nullable=False)
    observacion = db.Column(db.Text)                          # visible para la entidad


SDA_TIPOS = {
    'asistencia': {
        'prefijo': 'AT', 'nombre': 'Asistencia técnica',
        'temas': ['Política y Programa de Gestión Documental', 'Tablas de Retención y Valoración Documental',
                  'Organización de archivos', 'Conservación y depósitos', 'Documento electrónico y SGDEA',
                  'Preservación digital', 'Transferencias documentales', 'Capacitación', 'Otro'],
        'modalidades': ['Virtual', 'Presencial', 'Mesa técnica'],
        'estados': ['Recibida', 'Asignada', 'En atención', 'Atendida', 'Cerrada'],
    },
    'capacitacion': {
        'prefijo': 'CAP', 'nombre': 'Capacitación',
        'temas': ['Gestión documental y función archivística', 'Política y Programa de Gestión Documental',
                  'Tablas de Retención y Valoración Documental', 'Organización de archivos y transferencias',
                  'Conservación y preservación documental', 'Documento electrónico y SGDEA',
                  'Archivos de derechos humanos y DIH', 'Archivos declarados BIC-CDA', 'Otro'],
        'modalidades': ['Virtual', 'Presencial'],
        'estados': ['Recibida', 'En revisión', 'Programada', 'Realizada', 'Cerrada'],
    },
    'evaluacion': {
        'prefijo': 'EV', 'nombre': 'Evaluación de instrumentos',
        'temas': ['TRD – presentación por primera vez', 'TRD – actualización', 'TVD'],
        'modalidades': [],
        'estados': ['Recibida', 'Revisión preliminar', 'Mesa técnica', 'Requiere ajustes',
                    'Para sesión del Consejo', 'Concepto emitido', 'Cerrada'],
    },
}
SDA_MAX_SOLICITUDES_SESION = 5
CAP_MIN_PERSONAS = 10        # una entidad solicita capacitación para grupos de al menos 10 personas


@app.template_filter('hora_col')
def hora_colombia(valor, formato='%d/%m/%Y %H:%M'):
    """Fechas guardadas en UTC mostradas en hora de Colombia (UTC-5, sin horario de verano)."""
    if not valor:
        return ''
    return (valor - timedelta(hours=5)).strftime(formato)
# Anillo decorativo de entidades en el diagrama de la página pública (no son datos).
app.jinja_env.globals['sda_anillo'] = [
    (round(320 + 285 * math.cos(i * 2 * math.pi / 44), 1), round(320 + 285 * math.sin(i * 2 * math.pi / 44), 1),
     5 if i % 3 == 0 else 3.5, '#f1c75b' if i % 7 == 0 else '#8fc1f0', round((i * 0.37) % 4, 2))
    for i in range(44)]
_CORREO_RE = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')


def nit_base(nit):
    """Dígitos del NIT sin el dígito de verificación (890905211-1 -> 890905211)."""
    return re.sub(r'\D', '', (nit or '').split('-')[0])


def generar_radicado(prefijo, nit):
    """Radicado del Consejo Distrital de Archivos: CDA-<tipo>-<NIT>-<año>-<consecutivo>.
    El consecutivo es independiente por tipo de solicitud y se reinicia cada año."""
    anio = datetime.utcnow().year
    patron = f'CDA-{prefijo}-%-{anio}-%'
    n = SolicitudSistema.query.filter(SolicitudSistema.radicado.like(patron)).count() + 1
    while True:
        radicado = f'CDA-{prefijo}-{nit_base(nit)}-{anio}-{n:04d}'
        if not SolicitudSistema.query.filter_by(radicado=radicado).first():
            return radicado
        n += 1


def _sda_radicados_sesion():
    return list(session.get('sda_radicados', []))


def _notificar_solicitud(s):
    """Envía al solicitante el número de su solicitud. Corre en segundo plano para no demorar la respuesta;
    si no hay servicio de correo configurado en Render, no hace nada."""
    if not correo_configurado():
        return False
    from xml.sax.saxutils import escape
    tipo = SDA_TIPOS.get(s.tipo, {}).get('nombre', 'Solicitud').lower()
    consulta = _cap_enlace('sistema_distrital_tramite', radicado=s.radicado)
    datos = [('Número de solicitud', s.radicado), ('Servicio', tipo.capitalize()), ('Entidad', s.entidad),
             ('Tema', s.tema)]
    if s.personas:
        datos.append(('Personas a capacitar', str(s.personas)))
    if s.modalidad:
        datos.append(('Modalidad preferida', s.modalidad))
    datos.append(('Fecha de recepción', hora_colombia(s.creado_en) + ' (hora de Colombia)'))
    asunto = f'Solicitud {s.radicado} recibida - Consejo Distrital de Archivos de Medellín'
    texto = (f'Cordial saludo, {s.contacto_nombre}.\n\n'
             f'El Consejo Distrital de Archivos de Medellín recibió su solicitud de {tipo}.\n\n'
             + '\n'.join(f'{k}: {v}' for k, v in datos)
             + f'\n\nPuede consultar el estado de su solicitud en {consulta} con este número y el correo con el que la '
             'registró.\n\n'
             'Si tiene preguntas, escriba a consejodarchivo@medellin.gov.co.\n\nCordialmente,\n\n'
             'Consejo Distrital de Archivos de Medellín')
    filas = ''.join(f'<tr><td style="padding:6px 12px 6px 0;color:#5b6875;white-space:nowrap">{escape(k)}</td>'
                    f'<td style="padding:6px 0;color:#1f2d3d;font-weight:{"700" if i == 0 else "400"}">{escape(v)}</td></tr>'
                    for i, (k, v) in enumerate(datos))
    html = (f'<div style="font-family:Arial,sans-serif;font-size:15px;color:#1f2d3d;max-width:560px">'
            f'<p>Cordial saludo, {escape(s.contacto_nombre)}.</p>'
            f'<p>El Consejo Distrital de Archivos de Medellín recibió su solicitud de {escape(tipo)}.</p>'
            f'<table style="border-collapse:collapse;margin:12px 0 18px">{filas}</table>'
            f'<p><a href="{escape(consulta)}" style="background:#0b2d50;color:#fff;padding:10px 16px;border-radius:8px;'
            f'text-decoration:none;display:inline-block">Consultar mi solicitud</a></p>'
            f'<p style="color:#5b6875;font-size:13px">Para consultarla necesitará este número y el correo con el que la registró. '
            f'Si tiene preguntas, escriba a consejodarchivo@medellin.gov.co.</p>'
            f'<p>Cordialmente,<br>Consejo Distrital de Archivos de Medellín</p></div>')
    destino, radicado = s.correo, s.radicado

    def enviar():
        try:
            enviar_correo(destino, asunto, texto, html)
            app.logger.info('Notificación de la solicitud %s enviada', radicado)
        except Exception:
            app.logger.exception('No fue posible enviar la notificación de la solicitud %s', radicado)
    threading.Thread(target=enviar, daemon=True).start()
    return True


@app.route('/sistema-distrital')
def sistema_distrital():
    # La información del Sistema y del Consejo ahora es la página de inicio.
    return redirect(url_for('index'), code=301)


# Servicios que las entidades pueden solicitar en línea. La evaluación de TRD y TVD
# no se tramita por la herramienta: se presenta por el canal de correspondencia.
SERVICIOS_PUBLICOS = ('asistencia', 'capacitacion')


@app.route('/servicios-en-linea')
def servicios_en_linea():
    servicio = request.args.get('servicio', '')
    return render_template('servicios_en_linea.html', tipos=SDA_TIPOS, valores={}, errores={},
                           tipo_activo=servicio if servicio in SERVICIOS_PUBLICOS + ('consulta',) else '')


@app.route('/sistema-distrital/solicitud', methods=['POST'])
def sistema_distrital_solicitud():
    f = request.form
    tipo = f.get('tipo', '')
    if tipo not in SERVICIOS_PUBLICOS:
        abort(400)
    if f.get('sitio_web_alterno'):          # campo trampa contra robots
        return redirect(url_for('sistema_distrital'))
    cfg = SDA_TIPOS[tipo]
    v = {k: (f.get(k, '') or '').strip() for k in
         ['entidad', 'nit', 'contacto_nombre', 'contacto_cargo', 'correo', 'telefono',
          'tema', 'modalidad', 'enlace_documentos', 'descripcion', 'personas']}
    errores = {}
    for campo, etiqueta in [('entidad', 'el nombre de la entidad'), ('nit', 'el NIT'),
                            ('contacto_nombre', 'el nombre de contacto'), ('correo', 'el correo'),
                            ('descripcion', 'la descripción')]:
        if not v[campo]:
            errores[campo] = f'Ingrese {etiqueta}.'
    if v['correo'] and not _CORREO_RE.match(v['correo']):
        errores['correo'] = 'Ingrese un correo válido.'
    if v['tema'] not in cfg['temas']:
        errores['tema'] = 'Seleccione una opción.'
    if cfg['modalidades'] and v['modalidad'] not in cfg['modalidades']:
        errores['modalidad'] = 'Seleccione una modalidad.'
    if tipo == 'evaluacion':
        if not re.match(r'^https://\S+$', v['enlace_documentos']):
            errores['enlace_documentos'] = 'Ingrese un enlace https a la carpeta con los documentos.'
    elif v['enlace_documentos'] and not re.match(r'^https?://\S+$', v['enlace_documentos']):
        errores['enlace_documentos'] = 'El enlace debe comenzar por https://'
    if v['nit'] and not 6 <= len(nit_base(v['nit'])) <= 10:
        errores['nit'] = 'Ingrese un NIT válido, por ejemplo 890905211-1.'
    personas = None
    if tipo == 'capacitacion':
        if v['personas'].isdigit() and CAP_MIN_PERSONAS <= int(v['personas']) <= 500:
            personas = int(v['personas'])
        else:
            errores['personas'] = (f'Indique cuántas personas se capacitarán: mínimo {CAP_MIN_PERSONAS}'
                                   if not v['personas'].isdigit() or int(v['personas']) < CAP_MIN_PERSONAS
                                   else 'El máximo es 500 personas por solicitud.')
    if not f.get('autoriza_datos'):
        errores['autoriza_datos'] = 'Debe autorizar el tratamiento de datos para enviar la solicitud.'
    limites = {'entidad': 300, 'nit': 40, 'contacto_nombre': 200, 'contacto_cargo': 200, 'correo': 200,
               'telefono': 60, 'enlace_documentos': 600, 'descripcion': 4000}
    for campo, maximo in limites.items():
        if len(v[campo]) > maximo:
            errores[campo] = f'Máximo {maximo} caracteres.'
    if len(_sda_radicados_sesion()) >= SDA_MAX_SOLICITUDES_SESION:
        errores['general'] = 'Se alcanzó el número máximo de solicitudes desde este navegador. Intente más tarde.'
    if errores:
        return render_template('servicios_en_linea.html', tipos=SDA_TIPOS,
                               valores=v, errores=errores, tipo_activo=tipo), 400
    try:
        s = SolicitudSistema(tipo=tipo, entidad=v['entidad'], nit=v['nit'], contacto_nombre=v['contacto_nombre'],
                             contacto_cargo=v['contacto_cargo'], correo=v['correo'].lower(), telefono=v['telefono'],
                             tema=v['tema'], modalidad=v['modalidad'] or None,
                             enlace_documentos=v['enlace_documentos'] or None, personas=personas,
                             descripcion=v['descripcion'], estado='Recibida')
        db.session.add(s)
        db.session.flush()
        s.radicado = generar_radicado(cfg['prefijo'], v['nit'])
        db.session.add(SolicitudEvento(solicitud_id=s.id, estado='Recibida',
                                       observacion='Solicitud recibida por el Consejo Distrital de Archivos.'))
        db.session.commit()
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible radicar la solicitud del Sistema Distrital')
        errores['general'] = 'No fue posible registrar la solicitud en este momento. Intente de nuevo.'
        return render_template('servicios_en_linea.html', tipos=SDA_TIPOS,
                               valores=v, errores=errores, tipo_activo=tipo), 500
    session['sda_radicados'] = (_sda_radicados_sesion() + [s.radicado])[-20:]
    _notificar_solicitud(s)
    return redirect(url_for('sistema_distrital_tramite', radicado=s.radicado, nuevo=1))


@app.route('/sistema-distrital/tramite', methods=['GET', 'POST'])
def sistema_distrital_tramite():
    radicado = (request.values.get('radicado', '') or '').strip().upper()
    correo = (request.form.get('correo', '') or '').strip().lower()
    solicitud, error = None, None
    if radicado and (request.method == 'POST' or radicado in _sda_radicados_sesion()):
        candidata = SolicitudSistema.query.filter_by(radicado=radicado).first()
        # Se exige el correo registrado, salvo para quien acaba de radicar desde este navegador.
        if candidata and (radicado in _sda_radicados_sesion() or candidata.correo == correo):
            solicitud = candidata
        else:
            error = 'No encontramos una solicitud con ese número y correo. Verifique los datos.'
    eventos = []
    if solicitud:
        eventos = SolicitudEvento.query.filter_by(solicitud_id=solicitud.id).order_by(SolicitudEvento.fecha.asc()).all()
    return render_template('sistema_distrital_tramite.html', solicitud=solicitud, eventos=eventos,
                           tipos=SDA_TIPOS, radicado=radicado, error=error, correo_activo=bool(correo_configurado()),
                           nuevo=bool(request.args.get('nuevo')) and solicitud is not None)


@app.route('/admin/solicitudes')
@admin_required
def admin_solicitudes():
    tipo = request.args.get('tipo', '')
    estado = request.args.get('estado', '')
    q = SolicitudSistema.query
    if tipo in SDA_TIPOS:
        q = q.filter_by(tipo=tipo)
    if estado:
        q = q.filter_by(estado=estado)
    solicitudes = q.order_by(SolicitudSistema.creado_en.desc()).all()
    eventos = {}
    if solicitudes:
        for e in SolicitudEvento.query.filter(SolicitudEvento.solicitud_id.in_([s.id for s in solicitudes])) \
                .order_by(SolicitudEvento.fecha.asc()).all():
            eventos.setdefault(e.solicitud_id, []).append(e)
    abiertas = SolicitudSistema.query.filter(SolicitudSistema.estado.notin_(['Cerrada'])).count()
    capacitaciones = {c.solicitud_id: c for c in Capacitacion.query.filter(Capacitacion.solicitud_id.isnot(None),
                                                                          Capacitacion.estado != 'Cancelada').all()}
    return render_template('admin_solicitudes.html', solicitudes=solicitudes, eventos=eventos, tipos=SDA_TIPOS,
                           filtro_tipo=tipo, filtro_estado=estado, abiertas=abiertas, capacitaciones=capacitaciones)


@app.route('/admin/solicitudes/<int:solicitud_id>', methods=['POST'])
@admin_required
def admin_actualizar_solicitud(solicitud_id):
    s = db.session.get(SolicitudSistema, solicitud_id) or abort(404)
    nuevo_estado = request.form.get('estado', '')
    observacion = (request.form.get('observacion', '') or '').strip()[:4000]
    s.nota_interna = (request.form.get('nota_interna', '') or '').strip()[:4000] or None
    if nuevo_estado not in SDA_TIPOS[s.tipo]['estados']:
        flash('Estado no válido.', 'danger')
        return redirect(url_for('admin_solicitudes'))
    try:
        if nuevo_estado != s.estado or observacion:
            db.session.add(SolicitudEvento(solicitud_id=s.id, estado=nuevo_estado, observacion=observacion or None))
            s.estado = nuevo_estado
        db.session.commit()
        flash(f'Solicitud {s.radicado} actualizada.', 'success')
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible actualizar la solicitud')
        flash('No fue posible actualizar la solicitud.', 'danger')
    return redirect(url_for('admin_solicitudes', tipo=request.args.get('tipo', ''),
                            estado=request.args.get('estado', '')) + f'#sol-{s.id}')

# ---------------------------------------------------------------------------
# Capacitaciones: trazabilidad desde la solicitud hasta la encuesta de satisfacción.
# Una capacitación nace de una solicitud de entidad (Servicios en línea) o la programa
# el Consejo. El día de la sesión cada asistente registra su asistencia con un enlace
# o código QR y, al final, califica al expositor. Si la capacitación viene de una
# solicitud, cada etapa queda también en el historial que la entidad consulta.
# ---------------------------------------------------------------------------
import segno

CAP_ESTADOS = ['Programada', 'Realizada', 'Cerrada', 'Cancelada']
CAP_MODALIDADES = ['Presencial', 'Virtual', 'Mixta']
CAP_TIPOS_REUNION = ['Capacitación', 'Entrenamiento', 'Formación', 'Informativa', 'Seguimiento',
                     'Toma de decisiones', 'Otra']
CAP_TIPOS_DOCUMENTO = ['Cédula de Ciudadanía', 'Cédula de Extranjería', 'Tarjeta de Identidad', 'Pasaporte',
                       'Permiso por Protección Temporal']
# Formato institucional de la Alcaldía para la planilla de asistencia que se descarga en PDF.
CAP_FORMATO_CODIGO = 'FO-GINF-0762'
CAP_FORMATO_VERSION = '9'
CAP_FORMATO_TITULO = 'FO-GINF Asistencia a reuniones, eventos y capacitaciones - Con autorización del Titular'
CAP_DEPENDENCIA = 'Secretaría de Innovación Digital'
CAP_ORGANIZADOR = 'Consejo Distrital de Archivos de Medellín'
CAP_AVISO_PRIVACIDAD = (
    'En cumplimiento de la Ley 1581 de 2012 y sus normas reglamentarias y complementarias autorizo al Distrito '
    'Especial de Ciencia, Tecnología e Innovación de Medellín identificado con NIT 890.905.211-1 y con domicilio en '
    'el Centro Administrativo Distrital (CAD), Calle 44 N° 52-165, y contacto en la Línea Única (+57) 6044444144, '
    'como Responsable para tratar mis datos personales conforme a su Política de Tratamiento de Datos Personales '
    'Decreto 0268 de 2025 disponible en www.medellin.gov.co, con las finalidades: Registro de asistencia a eventos, '
    'reuniones o actividades institucionales; para comunicaciones, notificaciones o requerimientos relacionados con '
    'trámites administrativos del Distrito de Medellín y además el envío y la consolidación de la encuesta de '
    'satisfacción de la capacitación. Con la presente autorización se recolectarán datos sensibles y entiendo que su '
    'entrega es facultativa y por lo tanto puedo abstenerme de suministrarlos, teniendo siempre presente el derecho a '
    'no responder este tipo de preguntas conforme a lo establecido en la Ley 1581 de 2012 y sus normas '
    'reglamentarias. La información personal suministrada podrá ser almacenada de forma segura en archivos o bases '
    'de datos del Distrito de Medellín para los fines indicados; también, podrá ser transmitida a terceros encargados '
    'del tratamiento, con quienes el Distrito tenga relación contractual o legal, para cumplir con las finalidades '
    'aquí descritas y las obligaciones legales del Distrito. En esa medida declaro que esta información es correcta, '
    'veraz, verificable y actualizada y podrá ser sometida a operaciones de recolección, almacenamiento, uso, '
    'circulación, indexación y/o analítica dentro del marco legal aplicable. He sido informado sobre mi derecho a '
    'conocer, consultar, actualizar, rectificar y suprimir mi información; acceder a ella de forma gratuita; solicitar '
    'prueba de esta autorización y revocarla; presentar quejas ante la Superintendencia de Industria y Comercio (SIC), '
    'los que puedo ejercer gratuitamente a través de los canales de atención habilitados para el efecto, relacionados '
    'en la Política de Tratamiento de Datos Personales (Decreto 0268 de 2025), disponible en el portal web '
    'www.medellin.gov.co. MI AUTORIZACIÓN SE PERFECCIONA al momento de diligenciar y/o firmar el presente documento.')
CAP_VINCULOS = ['Equipo del Consejo Distrital de Archivos', 'Invitado externo']
CAP_CRITERIOS = [
    ('dominio', 'Dominio del tema por parte del expositor'),
    ('claridad', 'Claridad de la explicación'),
    ('tiempo', 'Manejo del tiempo'),
    ('preguntas', 'Respuesta a las preguntas e inquietudes'),
    ('material', 'Calidad del material de apoyo'),
    ('utilidad', 'Utilidad para el trabajo de su entidad'),
    ('general', 'Calificación general del expositor'),
]
CAP_ESCALA = [(1, 'Deficiente'), (2, 'Insuficiente'), (3, 'Aceptable'), (4, 'Bueno'), (5, 'Excelente')]
CAP_MAX_ASISTENTES = 500
CAP_EVIDENCIAS = [('enlace_presentacion', 'Presentación'), ('enlace_acta', 'Acta o relatoría'),
                  ('enlace_grabacion', 'Grabación'), ('enlace_otros', 'Otros soportes')]
_DIAS = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado', 'domingo']
_MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre',
          'octubre', 'noviembre', 'diciembre']


class Capacitacion(db.Model):
    __tablename__ = 'capacitacion_cda'
    id = db.Column(db.Integer, primary_key=True)
    codigo = db.Column(db.String(30), unique=True, index=True, nullable=False)
    solicitud_id = db.Column(db.Integer, index=True)              # solicitud de la entidad, si existe
    origen = db.Column(db.String(40), nullable=False)             # Solicitud de entidad | Programada por el Consejo
    tema = db.Column(db.String(200), nullable=False)
    objetivo = db.Column(db.Text)
    publico = db.Column(db.String(300))
    expositor = db.Column(db.String(200), nullable=False)
    expositor_vinculo = db.Column(db.String(60), nullable=False)
    expositor_cargo = db.Column(db.String(200))
    fecha = db.Column(db.Date, nullable=False)
    hora_inicio = db.Column(db.String(5), nullable=False)
    hora_fin = db.Column(db.String(5), nullable=False)
    modalidad = db.Column(db.String(20), nullable=False)
    lugar = db.Column(db.String(600))                             # dirección o enlace de la sesión
    tipo_reunion = db.Column(db.String(40))                       # casillas del formato de asistencia
    dependencia = db.Column(db.String(200))
    organizador = db.Column(db.String(200))
    responsable = db.Column(db.String(200))
    cupos = db.Column(db.Integer)                                 # límite de personas
    cupos_entidad = db.Column(db.Integer)                         # límite de personas por entidad
    estado = db.Column(db.String(20), nullable=False, default='Programada')
    token = db.Column(db.String(40), unique=True, index=True, nullable=False)
    asistencia_abierta = db.Column(db.Boolean, nullable=False, default=False)
    encuesta_abierta = db.Column(db.Boolean, nullable=False, default=False)
    enlace_presentacion = db.Column(db.String(600))
    enlace_acta = db.Column(db.String(600))
    enlace_grabacion = db.Column(db.String(600))
    enlace_otros = db.Column(db.String(600))
    observaciones = db.Column(db.Text)
    observacion_cierre = db.Column(db.Text)
    creado = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    actualizado = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)


class AsistenteCapacitacion(db.Model):
    __tablename__ = 'capacitacion_asistente'
    id = db.Column(db.Integer, primary_key=True)
    capacitacion_id = db.Column(db.Integer, index=True, nullable=False)
    nombre = db.Column(db.String(200), nullable=False)
    cargo = db.Column(db.String(200))
    entidad = db.Column(db.String(300), nullable=False)
    entidad_codigo = db.Column(db.String(20))                     # código del directorio, si coincide
    correo = db.Column(db.String(200), nullable=False)
    tipo_documento = db.Column(db.String(40))
    numero_documento = db.Column(db.String(30), index=True)
    telefono = db.Column(db.String(40))
    firma = deferred(db.Column(db.Text))                          # PNG en base64, dibujada al registrar la asistencia
    ip = db.Column(db.String(64))
    registrado = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)


class EncuestaCapacitacion(db.Model):
    __tablename__ = 'capacitacion_encuesta'
    id = db.Column(db.Integer, primary_key=True)
    capacitacion_id = db.Column(db.Integer, index=True, nullable=False)
    asistente_id = db.Column(db.Integer, index=True, nullable=False, unique=True)
    entidad = db.Column(db.String(300))
    dominio = db.Column(db.Integer, nullable=False)
    claridad = db.Column(db.Integer, nullable=False)
    tiempo = db.Column(db.Integer, nullable=False)
    preguntas = db.Column(db.Integer, nullable=False)
    material = db.Column(db.Integer, nullable=False)
    utilidad = db.Column(db.Integer, nullable=False)
    general = db.Column(db.Integer, nullable=False)
    comentario = db.Column(db.Text)
    creado = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)


class CapacitacionEvento(db.Model):
    __tablename__ = 'capacitacion_evento'
    id = db.Column(db.Integer, primary_key=True)
    capacitacion_id = db.Column(db.Integer, index=True, nullable=False)
    fecha = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    accion = db.Column(db.String(80), nullable=False)
    detalle = db.Column(db.Text)


@app.template_filter('fecha_larga')
def fecha_larga(valor):
    """martes 30 de diciembre de 2026"""
    if not valor:
        return ''
    return f'{_DIAS[valor.weekday()]} {valor.day} de {_MESES[valor.month - 1]} de {valor.year}'


@app.template_filter('nota')
def formato_nota(valor):
    """Promedio de 1 a 5 con coma decimal."""
    return '' if valor is None else ('%.1f' % valor).replace('.', ',')


def _cap_enlace(endpoint, **kwargs):
    """Enlace público completo (en Render el sitio se sirve por https detrás de un proxy)."""
    url = url_for(endpoint, _external=True, **kwargs)
    if os.environ.get('RENDER', '').lower() == 'true' and url.startswith('http://'):
        url = 'https://' + url[len('http://'):]
    return url


def _cap_codigo():
    anio = datetime.utcnow().year
    n = Capacitacion.query.filter(Capacitacion.codigo.like(f'CAP-{anio}-%')).count() + 1
    while Capacitacion.query.filter_by(codigo=f'CAP-{anio}-{n:03d}').first():
        n += 1
    return f'CAP-{anio}-{n:03d}'


def _cap_evento(cap, accion, detalle=None):
    db.session.add(CapacitacionEvento(capacitacion_id=cap.id, accion=accion, detalle=detalle or None))


def _cap_solicitud_evento(cap, estado, observacion):
    """Lleva la etapa al historial de la solicitud que la entidad consulta con su número."""
    if not cap.solicitud_id:
        return
    s = db.session.get(SolicitudSistema, cap.solicitud_id)
    if not s:
        return
    if estado in SDA_TIPOS.get(s.tipo, {}).get('estados', []):
        s.estado = estado
    db.session.add(SolicitudEvento(solicitud_id=s.id, estado=s.estado, observacion=observacion))


def _cap_datos_sesion(cap):
    lugar = ''
    if cap.lugar:
        lugar = (' Enlace de la sesión: ' if cap.modalidad == 'Virtual' else ' Lugar: ') + cap.lugar + '.'
    return (f'{fecha_larga(cap.fecha).capitalize()}, de {cap.hora_inicio} a {cap.hora_fin}, modalidad '
            f'{cap.modalidad.lower()}.{lugar} Expositor: {cap.expositor}.')


def _cap_resumen(cap, asistentes=None, encuestas=None):
    if asistentes is None:
        asistentes = AsistenteCapacitacion.query.filter_by(capacitacion_id=cap.id).all()
    if encuestas is None:
        encuestas = EncuestaCapacitacion.query.filter_by(capacitacion_id=cap.id).all()
    promedios = {c: (sum(getattr(e, c) for e in encuestas) / len(encuestas)) if encuestas else None
                 for c, _ in CAP_CRITERIOS}
    entidades = sorted({a.entidad.strip() for a in asistentes if a.entidad}, key=normalizar_texto)
    return {
        'asistentes': len(asistentes),
        'entidades': len(entidades),
        'lista_entidades': entidades,
        'encuestas': len(encuestas),
        'respuesta': (len(encuestas) * 100 / len(asistentes)) if asistentes else None,
        'promedios': promedios,
        'general': promedios['general'],
    }


def _cap_leer_form(f):
    campos = ['tema', 'objetivo', 'publico', 'expositor', 'expositor_vinculo', 'expositor_cargo', 'fecha',
              'hora_inicio', 'hora_fin', 'modalidad', 'lugar', 'cupos', 'cupos_entidad', 'observaciones',
              'tipo_reunion', 'dependencia', 'organizador', 'responsable']
    v = {k: (f.get(k, '') or '').strip() for k in campos}
    errores = []
    if not v['tema']:
        errores.append('Escriba el tema de la capacitación.')
    if not v['expositor']:
        errores.append('Escriba el nombre del expositor.')
    if v['expositor_vinculo'] not in CAP_VINCULOS:
        errores.append('Seleccione si el expositor es del equipo del Consejo o invitado externo.')
    fecha = None
    try:
        fecha = datetime.strptime(v['fecha'], '%Y-%m-%d').date()
    except ValueError:
        errores.append('Indique la fecha de la capacitación.')
    horas_ok = all(re.fullmatch(r'([01]\d|2[0-3]):[0-5]\d', v[h]) for h in ('hora_inicio', 'hora_fin'))
    if not horas_ok:
        errores.append('Indique la hora de inicio y la hora de fin.')
    elif v['hora_fin'] <= v['hora_inicio']:
        errores.append('La hora de fin debe ser posterior a la de inicio.')
    if v['modalidad'] not in CAP_MODALIDADES:
        errores.append('Seleccione la modalidad.')
    if v['tipo_reunion'] not in CAP_TIPOS_REUNION:
        errores.append('Seleccione el tipo de reunión.')
    if v['modalidad'] == 'Virtual' and v['lugar'] and not re.match(r'^https://\S+$', v['lugar']):
        errores.append('En la modalidad virtual, el enlace de la sesión debe comenzar por https://')
    cupos = None
    if v['cupos']:
        if v['cupos'].isdigit() and 1 <= int(v['cupos']) <= CAP_MAX_ASISTENTES:
            cupos = int(v['cupos'])
        else:
            errores.append(f'El límite de personas debe ser un número entre 1 y {CAP_MAX_ASISTENTES}.')
    v['cupos_entidad_n'] = None
    if v['cupos_entidad']:
        if v['cupos_entidad'].isdigit() and 1 <= int(v['cupos_entidad']) <= CAP_MAX_ASISTENTES:
            v['cupos_entidad_n'] = int(v['cupos_entidad'])
            if cupos and v['cupos_entidad_n'] > cupos:
                errores.append('El límite por entidad no puede ser mayor que el límite de personas.')
        else:
            errores.append(f'El límite por entidad debe ser un número entre 1 y {CAP_MAX_ASISTENTES}.')
    limites = {'tema': 200, 'publico': 300, 'expositor': 200, 'expositor_cargo': 200, 'lugar': 600,
               'objetivo': 4000, 'observaciones': 4000, 'dependencia': 200, 'organizador': 200, 'responsable': 200}
    for campo, maximo in limites.items():
        if len(v[campo]) > maximo:
            errores.append(f'El campo {campo.replace("_", " ")} admite máximo {maximo} caracteres.')
    return v, fecha, cupos, errores


def _cap_pendientes():
    """Solicitudes de capacitación sin una capacitación vigente programada."""
    vigentes = {c.solicitud_id for c in Capacitacion.query.filter(Capacitacion.solicitud_id.isnot(None),
                                                                     Capacitacion.estado != 'Cancelada').all()}
    return [s for s in SolicitudSistema.query.filter_by(tipo='capacitacion')
            .filter(SolicitudSistema.estado.in_(['Recibida', 'En revisión']))
            .order_by(SolicitudSistema.creado_en.asc()).all() if s.id not in vigentes]


def _cap_vista_lista(valores=None, errores=None, solicitud=None):
    caps = Capacitacion.query.order_by(Capacitacion.fecha.desc(), Capacitacion.id.desc()).all()
    asistentes, encuestas = {}, {}
    for a in AsistenteCapacitacion.query.all():
        asistentes.setdefault(a.capacitacion_id, []).append(a)
    for e in EncuestaCapacitacion.query.all():
        encuestas.setdefault(e.capacitacion_id, []).append(e)
    resumenes = {c.id: _cap_resumen(c, asistentes.get(c.id, []), encuestas.get(c.id, [])) for c in caps}
    todas_enc = [e for lista in encuestas.values() for e in lista]
    todos_asis = [a for lista in asistentes.values() for a in lista]
    por_expositor = {}
    for c in caps:
        if c.estado == 'Cancelada':
            continue
        fila = por_expositor.setdefault(c.expositor.strip(), {'vinculo': c.expositor_vinculo, 'caps': 0,
                                                               'asistentes': 0, 'notas': []})
        fila['caps'] += 1
        fila['asistentes'] += resumenes[c.id]['asistentes']
        fila['notas'] += [e.general for e in encuestas.get(c.id, [])]
    expositores = sorted(({'nombre': k, **f, 'encuestas': len(f['notas']),
                           'promedio': (sum(f['notas']) / len(f['notas'])) if f['notas'] else None}
                          for k, f in por_expositor.items()), key=lambda x: normalizar_texto(x['nombre']))
    kpi = {
        'total': len([c for c in caps if c.estado != 'Cancelada']),
        'realizadas': len([c for c in caps if c.estado in ('Realizada', 'Cerrada')]),
        'asistentes': len(todos_asis),
        'entidades': len({normalizar_texto(a.entidad) for a in todos_asis if a.entidad}),
        'encuestas': len(todas_enc),
        'general': (sum(e.general for e in todas_enc) / len(todas_enc)) if todas_enc else None,
    }
    valores = {'tipo_reunion': 'Capacitación', 'dependencia': CAP_DEPENDENCIA, 'organizador': CAP_ORGANIZADOR,
               **(valores or {})}
    return render_template('admin_capacitaciones.html', caps=caps, resumenes=resumenes, kpi=kpi,
                           expositores=expositores, pendientes=_cap_pendientes(), valores=valores,
                           errores=errores or [], solicitud=solicitud, modalidades=CAP_MODALIDADES,
                           vinculos=CAP_VINCULOS, temas=SDA_TIPOS['capacitacion']['temas'],
                           tipos_reunion=CAP_TIPOS_REUNION, correo_activo=bool(correo_configurado()))


@app.route('/admin/capacitaciones')
@admin_required
def admin_capacitaciones():
    solicitud = None
    sid = request.args.get('solicitud', '')
    valores = {}
    if sid.isdigit():
        solicitud = db.session.get(SolicitudSistema, int(sid))
        if solicitud and solicitud.tipo == 'capacitacion':
            valores = {'tema': solicitud.tema if solicitud.tema != 'Otro' else '',
                       'modalidad': solicitud.modalidad or '', 'publico': solicitud.entidad,
                       'objetivo': solicitud.descripcion, 'cupos': str(solicitud.personas or '')}
        else:
            solicitud = None
    return _cap_vista_lista(valores=valores, solicitud=solicitud)


@app.route('/admin/capacitaciones/nueva', methods=['POST'])
@admin_required
def admin_capacitacion_nueva():
    v, fecha, cupos, errores = _cap_leer_form(request.form)
    solicitud = None
    sid = request.form.get('solicitud_id', '')
    if sid.isdigit():
        solicitud = db.session.get(SolicitudSistema, int(sid))
        if not solicitud or solicitud.tipo != 'capacitacion':
            solicitud = None
        elif solicitud.id not in {s.id for s in _cap_pendientes()}:
            errores.append('Esa solicitud ya tiene una capacitación programada.')
    if errores:
        return _cap_vista_lista(valores=v, errores=errores, solicitud=solicitud), 400
    try:
        cap = Capacitacion(codigo=_cap_codigo(), solicitud_id=solicitud.id if solicitud else None,
                           origen='Solicitud de entidad' if solicitud else 'Programada por el Consejo',
                           tema=v['tema'], objetivo=v['objetivo'] or None, publico=v['publico'] or None,
                           expositor=v['expositor'], expositor_vinculo=v['expositor_vinculo'],
                           expositor_cargo=v['expositor_cargo'] or None, fecha=fecha, hora_inicio=v['hora_inicio'],
                           hora_fin=v['hora_fin'], modalidad=v['modalidad'], lugar=v['lugar'] or None, cupos=cupos,
                           cupos_entidad=v['cupos_entidad_n'],
                           observaciones=v['observaciones'] or None, estado='Programada',
                           tipo_reunion=v['tipo_reunion'], dependencia=v['dependencia'] or None,
                           organizador=v['organizador'] or None, responsable=v['responsable'] or None,
                           token=secrets.token_urlsafe(12))
        db.session.add(cap)
        db.session.flush()
        _cap_evento(cap, 'Programada', _cap_datos_sesion(cap) + (f' Solicitud {solicitud.radicado}.' if solicitud else ''))
        _cap_solicitud_evento(cap, 'Programada', 'Capacitación programada. ' + _cap_datos_sesion(cap) +
                              ' El día de la sesión cada asistente registrará su asistencia en: ' +
                              _cap_enlace('capacitacion_asistencia', token=cap.token))
        db.session.commit()
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible programar la capacitación')
        return _cap_vista_lista(valores=v, errores=['No fue posible guardar la capacitación. Intente de nuevo.'],
                                solicitud=solicitud), 500
    flash(f'Capacitación {cap.codigo} programada.', 'success')
    return redirect(url_for('admin_capacitacion', cap_id=cap.id))


@app.route('/admin/capacitaciones/<int:cap_id>')
@admin_required
def admin_capacitacion(cap_id):
    cap = db.session.get(Capacitacion, cap_id) or abort(404)
    asistentes = AsistenteCapacitacion.query.filter_by(capacitacion_id=cap.id).order_by(AsistenteCapacitacion.registrado).all()
    encuestas = EncuestaCapacitacion.query.filter_by(capacitacion_id=cap.id).order_by(EncuestaCapacitacion.creado).all()
    solicitud = db.session.get(SolicitudSistema, cap.solicitud_id) if cap.solicitud_id else None
    linea = [{'fecha': e.fecha, 'accion': e.accion, 'detalle': e.detalle, 'origen': 'Capacitación'}
             for e in CapacitacionEvento.query.filter_by(capacitacion_id=cap.id).all()]
    if solicitud:
        linea += [{'fecha': e.fecha, 'accion': e.estado, 'detalle': e.observacion, 'origen': 'Solicitud'}
                  for e in SolicitudEvento.query.filter_by(solicitud_id=solicitud.id).all()
                  if e.estado in ('Recibida', 'En revisión')]
    linea.sort(key=lambda x: x['fecha'])
    enlaces = {'asistencia': _cap_enlace('capacitacion_asistencia', token=cap.token),
               'encuesta': _cap_enlace('capacitacion_encuesta', token=cap.token)}
    qr = {k: segno.make(u, error='m').svg_inline(scale=5, dark='#0b2d50', border=2) for k, u in enlaces.items()}
    encuesta_por_asistente = {e.asistente_id: e for e in encuestas}
    valores = {k: getattr(cap, k) or '' for k in ('tema', 'objetivo', 'publico', 'expositor', 'expositor_vinculo',
                                                  'expositor_cargo', 'hora_inicio', 'hora_fin', 'modalidad', 'lugar',
                                                  'observaciones', 'tipo_reunion', 'dependencia', 'organizador',
                                                  'responsable')}
    valores['tipo_reunion'] = valores['tipo_reunion'] or 'Capacitación'
    valores.update({'fecha': cap.fecha.isoformat(), 'cupos': str(cap.cupos or ''),
                    'cupos_entidad': str(cap.cupos_entidad or '')})
    return render_template('admin_capacitacion.html', cap=cap, asistentes=asistentes, encuestas=encuestas,
                           valores=valores, temas=SDA_TIPOS['capacitacion']['temas'], tipos_reunion=CAP_TIPOS_REUNION,
                           encuesta_por_asistente=encuesta_por_asistente, solicitud=solicitud, linea=linea,
                           enlaces=enlaces, qr=qr, resumen=_cap_resumen(cap, asistentes, encuestas),
                           criterios=CAP_CRITERIOS, modalidades=CAP_MODALIDADES, vinculos=CAP_VINCULOS,
                           evidencias=CAP_EVIDENCIAS, datos_sesion=_cap_datos_sesion(cap))


@app.route('/admin/capacitaciones/<int:cap_id>/pantalla/<tipo>')
@admin_required
def admin_capacitacion_pantalla(cap_id, tipo):
    """Código QR a pantalla completa para proyectarlo en la sesión."""
    cap = db.session.get(Capacitacion, cap_id) or abort(404)
    if tipo not in ('asistencia', 'encuesta'):
        abort(404)
    enlace = _cap_enlace('capacitacion_' + tipo, token=cap.token)
    return render_template('capacitacion_pantalla.html', cap=cap, tipo=tipo, enlace=enlace,
                           qr=segno.make(enlace, error='m').svg_inline(scale=12, dark='#0b2d50', border=2))


@app.route('/admin/capacitaciones/<int:cap_id>/editar', methods=['POST'])
@admin_required
def admin_capacitacion_editar(cap_id):
    cap = db.session.get(Capacitacion, cap_id) or abort(404)
    if cap.estado in ('Cerrada', 'Cancelada'):
        flash('La capacitación ya está cerrada o cancelada; no se puede modificar.', 'warning')
        return redirect(url_for('admin_capacitacion', cap_id=cap.id))
    v, fecha, cupos, errores = _cap_leer_form(request.form)
    if errores:
        for e in errores:
            flash(e, 'danger')
        return redirect(url_for('admin_capacitacion', cap_id=cap.id) + '#datos')
    antes = (cap.fecha, cap.hora_inicio, cap.hora_fin, cap.modalidad, cap.lugar or '')
    cap.tema, cap.objetivo, cap.publico = v['tema'], v['objetivo'] or None, v['publico'] or None
    cap.expositor, cap.expositor_vinculo, cap.expositor_cargo = v['expositor'], v['expositor_vinculo'], v['expositor_cargo'] or None
    cap.fecha, cap.hora_inicio, cap.hora_fin, cap.modalidad = fecha, v['hora_inicio'], v['hora_fin'], v['modalidad']
    cap.lugar, cap.cupos, cap.observaciones = v['lugar'] or None, cupos, v['observaciones'] or None
    cap.cupos_entidad = v['cupos_entidad_n']
    cap.tipo_reunion, cap.dependencia = v['tipo_reunion'], v['dependencia'] or None
    cap.organizador, cap.responsable = v['organizador'] or None, v['responsable'] or None
    try:
        if antes != (cap.fecha, cap.hora_inicio, cap.hora_fin, cap.modalidad, cap.lugar or ''):
            _cap_evento(cap, 'Reprogramada', _cap_datos_sesion(cap))
            _cap_solicitud_evento(cap, 'Programada', 'La capacitación cambió de fecha, hora o lugar. ' + _cap_datos_sesion(cap))
        else:
            _cap_evento(cap, 'Datos actualizados')
        db.session.commit()
        flash('Datos de la capacitación actualizados.', 'success')
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible actualizar la capacitación')
        flash('No fue posible guardar los cambios.', 'danger')
    return redirect(url_for('admin_capacitacion', cap_id=cap.id))


@app.route('/admin/capacitaciones/<int:cap_id>/accion', methods=['POST'])
@admin_required
def admin_capacitacion_accion(cap_id):
    cap = db.session.get(Capacitacion, cap_id) or abort(404)
    accion = request.form.get('accion', '')
    texto = (request.form.get('observacion', '') or '').strip()[:4000]
    activa = cap.estado in ('Programada', 'Realizada')
    mensaje = None
    try:
        if accion in ('abrir_asistencia', 'cerrar_asistencia') and activa:
            cap.asistencia_abierta = accion == 'abrir_asistencia'
            _cap_evento(cap, 'Registro de asistencia ' + ('abierto' if cap.asistencia_abierta else 'cerrado'))
            mensaje = 'Registro de asistencia ' + ('abierto.' if cap.asistencia_abierta else 'cerrado.')
        elif accion in ('abrir_encuesta', 'cerrar_encuesta') and activa:
            cap.encuesta_abierta = accion == 'abrir_encuesta'
            _cap_evento(cap, 'Encuesta de satisfacción ' + ('abierta' if cap.encuesta_abierta else 'cerrada'))
            mensaje = 'Encuesta ' + ('abierta.' if cap.encuesta_abierta else 'cerrada.')
        elif accion == 'evidencias' and cap.estado != 'Cancelada':
            cambios = []
            for campo, etiqueta in CAP_EVIDENCIAS:
                valor = (request.form.get(campo, '') or '').strip()
                if valor and not re.match(r'^https://\S+$', valor):
                    flash(f'{etiqueta}: el enlace debe comenzar por https://', 'danger')
                    return redirect(url_for('admin_capacitacion', cap_id=cap.id) + '#evidencias')
                if (getattr(cap, campo) or '') != valor:
                    setattr(cap, campo, valor[:600] or None)
                    cambios.append(etiqueta.lower())
            if cambios:
                _cap_evento(cap, 'Evidencias registradas', 'Se actualizó: ' + ', '.join(cambios) + '.')
            mensaje = 'Evidencias guardadas.' if cambios else 'No hubo cambios en las evidencias.'
        elif accion == 'realizada' and cap.estado == 'Programada':
            cap.estado = 'Realizada'
            r = _cap_resumen(cap)
            _cap_evento(cap, 'Realizada', f'{r["asistentes"]} asistentes de {r["entidades"]} entidades.' + (f' {texto}' if texto else ''))
            _cap_solicitud_evento(cap, 'Realizada', f'La capacitación se realizó el {fecha_larga(cap.fecha)} con '
                                  f'{r["asistentes"]} asistentes. Los asistentes pueden responder la encuesta de satisfacción en: '
                                  + _cap_enlace('capacitacion_encuesta', token=cap.token))
            mensaje = 'Capacitación marcada como realizada.'
        elif accion == 'cerrar' and cap.estado == 'Realizada':
            cap.estado = 'Cerrada'
            cap.asistencia_abierta = cap.encuesta_abierta = False
            cap.observacion_cierre = texto or None
            r = _cap_resumen(cap)
            resumen = (f'{r["asistentes"]} asistentes de {r["entidades"]} entidades; {r["encuestas"]} encuestas respondidas'
                       + (f'; calificación general del expositor: {formato_nota(r["general"])} de 5' if r['general'] is not None else '')
                       + '.')
            _cap_evento(cap, 'Cerrada', resumen + (f' {texto}' if texto else ''))
            _cap_solicitud_evento(cap, 'Cerrada', 'Capacitación cerrada. ' + resumen + (f' {texto}' if texto else ''))
            mensaje = 'Capacitación cerrada.'
        elif accion == 'cancelar' and cap.estado == 'Programada':
            if not texto:
                flash('Escriba el motivo de la cancelación.', 'danger')
                return redirect(url_for('admin_capacitacion', cap_id=cap.id) + '#acciones')
            cap.estado = 'Cancelada'
            cap.asistencia_abierta = cap.encuesta_abierta = False
            _cap_evento(cap, 'Cancelada', texto)
            _cap_solicitud_evento(cap, 'En revisión', 'La capacitación programada se canceló: ' + texto)
            mensaje = 'Capacitación cancelada.'
        else:
            flash('Esa acción no está disponible en el estado actual de la capacitación.', 'warning')
            return redirect(url_for('admin_capacitacion', cap_id=cap.id))
        db.session.commit()
        flash(mensaje, 'success')
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible ejecutar la acción %s en la capacitación', accion)
        flash('No fue posible guardar el cambio.', 'danger')
    return redirect(url_for('admin_capacitacion', cap_id=cap.id))


@app.route('/admin/capacitaciones/<int:cap_id>/asistentes/<int:asistente_id>/retirar', methods=['POST'])
@admin_required
def admin_capacitacion_retirar_asistente(cap_id, asistente_id):
    cap = db.session.get(Capacitacion, cap_id) or abort(404)
    a = db.session.get(AsistenteCapacitacion, asistente_id)
    if not a or a.capacitacion_id != cap.id:
        abort(404)
    try:
        EncuestaCapacitacion.query.filter_by(asistente_id=a.id).delete()
        _cap_evento(cap, 'Registro de asistencia retirado', f'{a.nombre} ({a.entidad}).')
        db.session.delete(a)
        db.session.commit()
        flash('Registro retirado.', 'success')
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible retirar el registro de asistencia')
        flash('No fue posible retirar el registro.', 'danger')
    return redirect(url_for('admin_capacitacion', cap_id=cap.id) + '#asistentes')


def _cap_borrar(cap):
    """Borra la capacitación con sus asistentes, encuestas y trazabilidad (no hace commit)."""
    for modelo in (EncuestaCapacitacion, AsistenteCapacitacion, CapacitacionEvento):
        modelo.query.filter_by(capacitacion_id=cap.id).delete(synchronize_session=False)
    db.session.delete(cap)


@app.route('/admin/capacitaciones/<int:cap_id>/eliminar', methods=['POST'])
@admin_required
def admin_capacitacion_eliminar(cap_id):
    cap = db.session.get(Capacitacion, cap_id) or abort(404)
    codigo = cap.codigo
    solicitud = db.session.get(SolicitudSistema, cap.solicitud_id) if cap.solicitud_id else None
    con_solicitud = bool(solicitud) and request.form.get('con_solicitud') == '1'
    otras = solicitud and Capacitacion.query.filter(Capacitacion.solicitud_id == solicitud.id,
                                                    Capacitacion.id != cap.id).count()
    try:
        _cap_borrar(cap)
        if solicitud:
            if con_solicitud and not otras:
                SolicitudEvento.query.filter_by(solicitud_id=solicitud.id).delete(synchronize_session=False)
                db.session.delete(solicitud)
            elif not con_solicitud and solicitud.estado != 'Cerrada':
                solicitud.estado = 'En revisión'
                db.session.add(SolicitudEvento(solicitud_id=solicitud.id, estado='En revisión',
                                               observacion='La capacitación programada se retiró; la solicitud vuelve a revisión.'))
        db.session.commit()
        app.logger.warning('Capacitación %s eliminada desde la administración%s', codigo,
                           f' junto con la solicitud {solicitud.radicado}' if con_solicitud and not otras else '')
        flash(f'Capacitación {codigo} eliminada' + (f' junto con la solicitud {solicitud.radicado}.' if con_solicitud and not otras else '.'), 'success')
        if con_solicitud and otras:
            flash('La solicitud se conservó porque tiene otras capacitaciones.', 'warning')
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible eliminar la capacitación %s', codigo)
        flash('No fue posible eliminar la capacitación.', 'danger')
        return redirect(url_for('admin_capacitacion', cap_id=cap_id))
    return redirect(url_for('admin_capacitaciones'))


@app.route('/admin/solicitudes/<int:solicitud_id>/eliminar', methods=['POST'])
@admin_required
def admin_eliminar_solicitud(solicitud_id):
    s = db.session.get(SolicitudSistema, solicitud_id) or abort(404)
    radicado = s.radicado
    caps = Capacitacion.query.filter_by(solicitud_id=s.id).all()
    try:
        for cap in caps:
            _cap_borrar(cap)
        SolicitudEvento.query.filter_by(solicitud_id=s.id).delete(synchronize_session=False)
        db.session.delete(s)
        db.session.commit()
        app.logger.warning('Solicitud %s eliminada desde la administración (%d capacitaciones)', radicado, len(caps))
        flash(f'Solicitud {radicado} eliminada' + (f' junto con {len(caps)} capacitación{"es" if len(caps) != 1 else ""}.' if caps else '.'), 'success')
    except Exception:
        db.session.rollback()
        app.logger.exception('No fue posible eliminar la solicitud %s', radicado)
        flash('No fue posible eliminar la solicitud.', 'danger')
    return redirect(url_for('admin_solicitudes', tipo=request.args.get('tipo', ''), estado=request.args.get('estado', '')))


_MESES_CORTOS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic']


def _cap_horas(cap):
    try:
        h1, m1 = map(int, cap.hora_inicio.split(':'))
        h2, m2 = map(int, cap.hora_fin.split(':'))
        return max((h2 * 60 + m2) - (h1 * 60 + m1), 0) / 60
    except (ValueError, AttributeError):
        return 0


def _cap_fecha_param(nombre):
    try:
        return datetime.strptime(request.args.get(nombre, ''), '%Y-%m-%d').date()
    except ValueError:
        return None


def _cap_ranking(conteo, nombres, limite=10):
    """[(etiqueta, valor)] de mayor a menor; lo que pasa del límite se agrupa en «Otras»."""
    orden = sorted(conteo.items(), key=lambda kv: (-kv[1], normalizar_texto(nombres.get(kv[0], kv[0]))))
    filas = [(nombres.get(k, k), v) for k, v in orden[:limite]]
    resto = orden[limite:]
    if resto:
        filas.append((f'Otras ({len(resto)})', sum(v for _, v in resto)))
    return filas


@app.route('/admin/capacitaciones/informe')
@admin_required
def admin_capacitaciones_informe():
    desde, hasta = _cap_fecha_param('desde'), _cap_fecha_param('hasta')
    # Cuenta las capacitaciones realizadas o cerradas y también las programadas que ya tienen asistencia
    # firmada: el registro de asistencia solo se abre durante la sesión. El período es la fecha de la sesión.
    q = Capacitacion.query.filter(Capacitacion.estado != 'Cancelada')
    if desde:
        q = q.filter(Capacitacion.fecha >= desde)
    if hasta:
        q = q.filter(Capacitacion.fecha <= hasta)
    del_periodo = q.order_by(Capacitacion.fecha, Capacitacion.id).all()
    con_asistencia = {i for (i,) in db.session.query(AsistenteCapacitacion.capacitacion_id).filter(
        AsistenteCapacitacion.capacitacion_id.in_([c.id for c in del_periodo])).distinct()} if del_periodo else set()
    caps = [c for c in del_periodo if c.estado in ('Realizada', 'Cerrada') or c.id in con_asistencia]
    sin_asistencia = [c for c in del_periodo if c not in caps]
    ids = [c.id for c in caps]
    asistentes = AsistenteCapacitacion.query.filter(AsistenteCapacitacion.capacitacion_id.in_(ids)).all() if ids else []
    encuestas = EncuestaCapacitacion.query.filter(EncuestaCapacitacion.capacitacion_id.in_(ids)).all() if ids else []
    por_cap = {c.id: c for c in caps}
    directorio = obtener_directorio()
    fila_dir = {f.get('Código'): f for f in directorio if f.get('Código')}

    def persona(a):
        return (a.numero_documento or a.correo or '').strip().lower()

    nombres_ent = {}
    for a in asistentes:
        clave = _cap_clave_entidad(a)
        if clave not in nombres_ent:
            nombres_ent[clave] = fila_dir.get(a.entidad_codigo, {}).get('Entidad') or a.entidad.strip()
    personas_por_entidad = {}
    for a in asistentes:
        personas_por_entidad.setdefault(_cap_clave_entidad(a), set()).add(persona(a))
    obligados = {a.entidad_codigo for a in asistentes if a.entidad_codigo}

    # Por mes, desde el primer hasta el último mes con capacitaciones.
    meses = []
    if caps:
        a_m = (caps[0].fecha.year, caps[0].fecha.month)
        fin = (caps[-1].fecha.year, caps[-1].fecha.month)
        while a_m <= fin:
            meses.append(a_m)
            a_m = (a_m[0] + (a_m[1] == 12), a_m[1] % 12 + 1)
    mes_de = lambda a: (por_cap[a.capacitacion_id].fecha.year, por_cap[a.capacitacion_id].fecha.month)
    serie_mes = []
    for ym in meses:
        del_mes = [a for a in asistentes if mes_de(a) == ym]
        serie_mes.append({'etiqueta': f'{_MESES_CORTOS[ym[1] - 1]} {ym[0]}',
                          'personas': len({persona(a) for a in del_mes}),
                          'entidades': len({_cap_clave_entidad(a) for a in del_mes}),
                          'capacitaciones': len([c for c in caps if (c.fecha.year, c.fecha.month) == ym])})

    sector_ent = {}
    for a in asistentes:
        sector = fila_dir.get(a.entidad_codigo, {}).get('Sector', '') if a.entidad_codigo else ''
        sector = re.sub(r'^\d+\.\s*', '', sector).strip() or 'Fuera del directorio de sujetos obligados'
        sector_ent.setdefault(sector, set()).add(_cap_clave_entidad(a))
    por_tema, por_modalidad = {}, {}
    for a in asistentes:
        c = por_cap[a.capacitacion_id]
        por_tema.setdefault(c.tema.strip(), set()).add(persona(a))
        por_modalidad.setdefault(c.modalidad, set()).add(persona(a))

    solicitudes = {s.id: s for s in SolicitudSistema.query.filter(
        SolicitudSistema.id.in_([c.solicitud_id for c in caps if c.solicitud_id])).all()} if caps else {}
    detalle = []
    for c in caps:
        r = _cap_resumen(c, [a for a in asistentes if a.capacitacion_id == c.id],
                         [e for e in encuestas if e.capacitacion_id == c.id])
        s_ = solicitudes.get(c.solicitud_id)
        detalle.append({'cap': c, 'r': r, 'horas': _cap_horas(c), 'solicitadas': s_.personas if s_ else None,
                        'entidad_solicitante': s_.entidad if s_ else None})
    con_solicitud = [d for d in detalle if d['solicitadas']]
    promedios = {k: (sum(getattr(e, k) for e in encuestas) / len(encuestas)) if encuestas else None for k, _ in CAP_CRITERIOS}
    kpi = {
        'personas': len({persona(a) for a in asistentes}),
        'asistencias': len(asistentes),
        'entidades': len(personas_por_entidad),
        'obligados': len(obligados),
        'total_obligados': len(directorio),
        'cobertura': (len(obligados) * 100 / len(directorio)) if directorio else None,
        'capacitaciones': len(caps),
        'horas': sum(_cap_horas(c) for c in caps),
        'encuestas': len(encuestas),
        'general': promedios['general'],
        'solicitadas': sum(d['solicitadas'] for d in con_solicitud),
        'capacitadas_solicitud': sum(d['r']['asistentes'] for d in con_solicitud),
        'con_solicitud': len(con_solicitud),
    }
    graficos = {
        'mes': serie_mes,
        'entidades_top': _cap_ranking({k: len(v) for k, v in personas_por_entidad.items()}, nombres_ent),
        'sectores': _cap_ranking({k: len(v) for k, v in sector_ent.items()}, {}, limite=12),
        'temas': _cap_ranking({k: len(v) for k, v in por_tema.items()}, {}),
        'modalidades': [(m, len(por_modalidad.get(m, set()))) for m in CAP_MODALIDADES if por_modalidad.get(m)],
        'criterios': [(etq, round(promedios[k], 2)) for k, etq in CAP_CRITERIOS if promedios[k] is not None],
    }
    return render_template('admin_capacitaciones_informe.html', kpi=kpi, graficos=graficos, detalle=detalle,
                           desde=desde, hasta=hasta, generado=hora_colombia(datetime.utcnow()),
                           sin_asistencia=sin_asistencia)


@app.route('/admin/capacitaciones.xlsx')
@admin_required
def admin_capacitaciones_excel():
    caps = Capacitacion.query.order_by(Capacitacion.fecha.asc(), Capacitacion.id.asc()).all()
    por_id = {c.id: c for c in caps}
    solicitudes = {s.id: s for s in SolicitudSistema.query.filter_by(tipo='capacitacion').all()}
    asistentes = AsistenteCapacitacion.query.order_by(AsistenteCapacitacion.capacitacion_id, AsistenteCapacitacion.registrado).all()
    encuestas = EncuestaCapacitacion.query.order_by(EncuestaCapacitacion.capacitacion_id, EncuestaCapacitacion.creado).all()
    asis_por_cap, enc_por_cap = {}, {}
    for a in asistentes:
        asis_por_cap.setdefault(a.capacitacion_id, []).append(a)
    for e in encuestas:
        enc_por_cap.setdefault(e.capacitacion_id, []).append(e)
    nombre_asistente = {a.id: a for a in asistentes}

    libro = Workbook()
    h1 = libro.active
    h1.title = 'Capacitaciones'
    h1.append(['Código', 'Solicitud', 'Origen', 'Tema', 'Público', 'Expositor', 'Vínculo del expositor', 'Fecha',
               'Hora', 'Modalidad', 'Lugar o enlace', 'Estado', 'Personas solicitadas', 'Límite de personas',
               'Asistentes', 'Entidades', 'Encuestas',
               '% de respuesta'] + [etq for _, etq in CAP_CRITERIOS] + ['Evidencias', 'Observación de cierre'])
    for c in caps:
        r = _cap_resumen(c, asis_por_cap.get(c.id, []), enc_por_cap.get(c.id, []))
        s = solicitudes.get(c.solicitud_id)
        h1.append([c.codigo, s.radicado if s else '', c.origen, c.tema, c.publico or '', c.expositor, c.expositor_vinculo,
                   c.fecha.strftime('%d/%m/%Y'), f'{c.hora_inicio} a {c.hora_fin}', c.modalidad, c.lugar or '', c.estado,
                   (s.personas or '') if s else '', c.cupos or '', r['asistentes'], r['entidades'], r['encuestas'],
                   round(r['respuesta'], 1) if r['respuesta'] is not None else '']
                  + [round(r['promedios'][k], 2) if r['promedios'][k] is not None else '' for k, _ in CAP_CRITERIOS]
                  + ['; '.join(getattr(c, k) for k, _ in CAP_EVIDENCIAS if getattr(c, k)), c.observacion_cierre or ''])
    h2 = libro.create_sheet('Asistentes')
    h2.append(['Capacitación', 'Tema', 'Fecha', 'Tipo de documento', 'Número de documento', 'Nombres y apellidos',
               'Cargo', 'Entidad', 'Código del directorio', 'Teléfono', 'Correo', 'Registro (hora Colombia)',
               'Firmó', 'Respondió la encuesta'])
    respondio = {e.asistente_id for e in encuestas}
    firmaron = {i for (i,) in db.session.query(AsistenteCapacitacion.id).filter(AsistenteCapacitacion.firma.isnot(None))}
    for a in asistentes:
        c = por_id.get(a.capacitacion_id)
        if not c:
            continue
        h2.append([c.codigo, c.tema, c.fecha.strftime('%d/%m/%Y'), a.tipo_documento or '', a.numero_documento or '',
                   a.nombre, a.cargo or '', a.entidad, a.entidad_codigo or '', a.telefono or '', a.correo,
                   hora_colombia(a.registrado), 'Sí' if a.id in firmaron else 'No', 'Sí' if a.id in respondio else 'No'])
    h3 = libro.create_sheet('Encuestas')
    h3.append(['Capacitación', 'Expositor', 'Asistente', 'Entidad'] + [etq for _, etq in CAP_CRITERIOS]
              + ['Comentario', 'Fecha (hora Colombia)'])
    for e in encuestas:
        c = por_id.get(e.capacitacion_id)
        a = nombre_asistente.get(e.asistente_id)
        if not c:
            continue
        h3.append([c.codigo, c.expositor, a.nombre if a else '', e.entidad or ''] + [getattr(e, k) for k, _ in CAP_CRITERIOS]
                  + [e.comentario or '', hora_colombia(e.creado)])
    h4 = libro.create_sheet('Trazabilidad')
    h4.append(['Capacitación', 'Fecha y hora (Colombia)', 'Origen', 'Etapa o acción', 'Detalle'])
    filas = [(e.capacitacion_id, e.fecha, 'Capacitación', e.accion, e.detalle or '')
             for e in CapacitacionEvento.query.all()]
    for c in caps:
        if c.solicitud_id:
            filas += [(c.id, e.fecha, 'Solicitud', e.estado, e.observacion or '')
                      for e in SolicitudEvento.query.filter_by(solicitud_id=c.solicitud_id).all()
                      if e.estado in ('Recibida', 'En revisión')]
    for cap_id, fecha, origen, accion, detalle in sorted(filas, key=lambda x: (por_id[x[0]].codigo if x[0] in por_id else '', x[1])):
        if cap_id in por_id:
            h4.append([por_id[cap_id].codigo, hora_colombia(fecha), origen, accion, detalle])
    nota = libro.create_sheet('Notas')
    for linea in ['Capacitaciones del Consejo Distrital de Archivos de Medellín.',
                  f'Generado el {hora_colombia(datetime.utcnow())} (hora de Colombia).',
                  'Las calificaciones van de 1 (deficiente) a 5 (excelente); cada asistente responde una encuesta.',
                  'La hoja Trazabilidad reúne la solicitud de la entidad, si existe, y cada etapa de la capacitación.']:
        nota.append([linea])
    for ws in (h1, h2, h3, h4):
        for celda in ws[1]:
            celda.font = Font(bold=True, color='FFFFFF')
            celda.fill = PatternFill('solid', fgColor='3A3A3A')
            celda.alignment = Alignment(wrap_text=True, vertical='center')
        ws.freeze_panes = 'A2'
        for i, col in enumerate(ws.columns, start=1):
            ancho = max((len(str(x.value or '')) for x in col), default=10)
            ws.column_dimensions[get_column_letter(i)].width = min(max(12, ancho + 2), 60)
    salida = BytesIO()
    libro.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True,
                     download_name=f'capacitaciones_cda_{datetime.utcnow():%Y%m%d}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


def _cap_pdf_asistencia(cap):
    """Planilla de asistencia en el formato institucional FO-GINF-0762, con firmas e historial del evento."""
    import base64
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import letter, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import (BaseDocTemplate, Frame, PageTemplate, Paragraph, Table, TableStyle, Image as RLImage,
                                    Spacer, PageBreak, Flowable, NextPageTemplate)
    from xml.sax.saxutils import escape

    from sqlalchemy.orm import undefer
    asistentes = (AsistenteCapacitacion.query.options(undefer(AsistenteCapacitacion.firma))
                  .filter_by(capacitacion_id=cap.id).order_by(AsistenteCapacitacion.registrado).all())
    eventos = CapacitacionEvento.query.filter_by(capacitacion_id=cap.id).order_by(CapacitacionEvento.fecha).all()
    huella = hashlib.sha256('|'.join([cap.codigo] + [f'{a.id}:{a.numero_documento}:{a.registrado.isoformat()}'
                                                     for a in asistentes]).encode()).hexdigest()[:8]

    ancho_pag, alto_pag = landscape(letter)
    margen = 0.4 * inch
    ancho = ancho_pag - 2 * margen
    negro = colors.HexColor('#222222')
    borde = colors.HexColor('#555555')

    def estilo(nombre, tam=7.5, negrita=False, centro=False, interlineado=None):
        return ParagraphStyle(nombre, fontName='Helvetica-Bold' if negrita else 'Helvetica', fontSize=tam,
                              leading=interlineado or tam * 1.18, textColor=negro,
                              alignment=TA_CENTER if centro else 0)
    e_lab = estilo('lab', 7.5, True)
    e_val = estilo('val', 7.5)
    e_cab = estilo('cab', 7.5, True, True)
    e_cel = estilo('cel', 7.5, False, True)
    e_aviso = estilo('aviso', 6.9, interlineado=8.1)

    def P(texto, est=e_val):
        return Paragraph(escape(str(texto or '')), est)

    class Casilla(Flowable):
        def __init__(self, marcada):
            super().__init__()
            self.marcada, self.width, self.height = marcada, 9, 9

        def draw(self):
            c = self.canv
            c.setStrokeColor(borde)
            c.setLineWidth(0.7)
            if self.marcada:
                c.setFillColor(colors.HexColor('#2b2b2b'))
                c.roundRect(0, 0, 9, 9, 1.5, stroke=1, fill=1)
                c.setStrokeColor(colors.white)
                c.setLineWidth(1.3)
                c.lines([(2, 4.6, 3.9, 2.5), (3.9, 2.5, 7.2, 6.8)])
            else:
                c.roundRect(0, 0, 9, 9, 1.5, stroke=1, fill=0)

    def encabezado(canv, doc):
        canv.saveState()
        logo = BASE_DIR / 'static' / 'logo_alcaldia.png'
        celda_logo = RLImage(str(logo), width=46, height=32.5) if logo.exists() else ''
        titulo = Paragraph('Formato<br/>' + escape(CAP_FORMATO_TITULO), estilo('tit', 10.5, True, True, 13))
        t = Table([[Paragraph(f'Cód. {CAP_FORMATO_CODIGO}', estilo('c1', 10, True, True)), titulo, celda_logo],
                   [Paragraph(f'Versión {CAP_FORMATO_VERSION}', estilo('c2', 10, True, True)), '', '']],
                  colWidths=[135, ancho - 135 - 62, 62], rowHeights=[22, 22])
        t.setStyle(TableStyle([('GRID', (0, 0), (-1, -1), 0.6, borde), ('SPAN', (1, 0), (1, 1)), ('SPAN', (2, 0), (2, 1)),
                               ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('ALIGN', (2, 0), (2, 1), 'CENTER')]))
        _, h = t.wrapOn(canv, ancho, 60)
        t.drawOn(canv, margen, alto_pag - margen - h)
        canv.restoreState()
        pie(canv, doc)

    def pie(canv, doc):
        canv.saveState()
        canv.setFont('Helvetica', 6.5)
        canv.setFillColor(colors.HexColor('#777777'))
        canv.drawRightString(ancho_pag - margen, margen - 12, f'{huella} · Página {doc.page}')
        canv.restoreState()

    doc = BaseDocTemplate(BytesIO(), pagesize=landscape(letter), leftMargin=margen, rightMargin=margen,
                          topMargin=margen + 44, bottomMargin=margen, title=f'Asistencia {cap.codigo} - {cap.tema}',
                          author=cap.organizador or CAP_ORGANIZADOR, subject=CAP_FORMATO_TITULO, creator=CAP_ORGANIZADOR)
    sin_relleno = dict(leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([
        PageTemplate(id='planilla', frames=[Frame(margen, margen, ancho, alto_pag - 2 * margen - 44, id='f', **sin_relleno)],
                     onPage=encabezado),
        PageTemplate(id='historial', frames=[Frame(margen, margen, ancho, alto_pag - 2 * margen, id='h', **sin_relleno)],
                     onPage=pie)])
    historia = []

    # ---------------- datos del evento
    alto_fila = 27
    responsable = cap.responsable or cap.expositor
    ancho_izq = ancho * 0.53
    ancho_tipo = ancho * 0.30
    ancho_mod = ancho - ancho_izq - ancho_tipo
    estilo_grid = [('GRID', (0, 0), (-1, -1), 0.6, borde), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                   ('LEFTPADDING', (0, 0), (-1, -1), 3), ('RIGHTPADDING', (0, 0), (-1, -1), 3),
                   ('TOPPADDING', (0, 0), (-1, -1), 1), ('BOTTOMPADDING', (0, 0), (-1, -1), 1)]

    def fila(celdas, pesos):
        total = sum(pesos)
        t = Table([celdas], colWidths=[ancho_izq * p / total for p in pesos], rowHeights=[alto_fila])
        t.setStyle(TableStyle(estilo_grid))
        return t
    lugar = cap.lugar or ''
    filas_izq = [
        fila([P('Tema', e_lab), P(cap.tema)], [1, 4.5]),
        fila([P('Dependencia', e_lab), P(cap.dependencia or CAP_DEPENDENCIA), P('Organizador', e_lab),
              P(cap.organizador or CAP_ORGANIZADOR)], [1, 1.75, 0.85, 1.9]),
        fila([P('Responsable', e_lab), P(responsable), P('Departamento', e_lab), P('Antioquia'), P('Ciudad', e_lab),
              P('Medellín')], [1, 1.25, 0.95, 0.95, 0.55, 0.85]),
        fila([P('Fecha', e_lab), P(cap.fecha.strftime('%d/%m/%Y')), P('Lugar', e_lab), P(lugar), P('Hora inicia', e_lab),
              P(cap.hora_inicio), P('Hora termina', e_lab), P(cap.hora_fin)], [1, 0.75, 0.5, 1.35, 0.7, 0.45, 0.55, 0.45]),
    ]
    izq = Table([[f] for f in filas_izq], colWidths=[ancho_izq], rowHeights=[alto_fila] * 4)
    izq.setStyle(TableStyle([('LEFTPADDING', (0, 0), (-1, -1), 0), ('RIGHTPADDING', (0, 0), (-1, -1), 0),
                             ('TOPPADDING', (0, 0), (-1, -1), 0), ('BOTTOMPADDING', (0, 0), (-1, -1), 0)]))
    tipo = cap.tipo_reunion or 'Capacitación'
    c = lambda nombre: Casilla(tipo == nombre)
    tabla_tipo = Table([
        [P('Tipo de Reunión', e_lab), P('Capacitación', e_lab), c('Capacitación'), P('Seguimiento', e_lab), c('Seguimiento')],
        ['', P('Entrenamiento', e_lab), c('Entrenamiento'), P('Toma de decisiones', e_lab), c('Toma de decisiones')],
        ['', P('Formación', e_lab), c('Formación'), '', ''],
        ['', P('Informativa', e_lab), c('Informativa'), P('Otra', e_lab), c('Otra')],
    ], colWidths=[ancho_tipo * x for x in (0.22, 0.31, 0.08, 0.31, 0.08)], rowHeights=[alto_fila] * 4)
    tabla_tipo.setStyle(TableStyle(estilo_grid + [('SPAN', (0, 0), (0, 3)), ('SPAN', (3, 1), (3, 2)), ('SPAN', (4, 1), (4, 2)),
                                                  ('ALIGN', (2, 0), (2, 3), 'CENTER'), ('ALIGN', (4, 0), (4, 3), 'CENTER')]))
    m = lambda nombre: Casilla(cap.modalidad == nombre)
    tabla_mod = Table([
        [P('Modalidad Reunión', e_lab), P('Presencial', e_lab), m('Presencial')],
        ['', P('Virtual', e_lab), m('Virtual')],
        ['', P('Mixta', e_lab), m('Mixta')],
        ['', '', ''],
    ], colWidths=[ancho_mod * x for x in (0.42, 0.40, 0.18)], rowHeights=[alto_fila] * 4)
    tabla_mod.setStyle(TableStyle(estilo_grid + [('SPAN', (0, 0), (0, 3)), ('SPAN', (1, 2), (1, 3)), ('SPAN', (2, 2), (2, 3)),
                                                 ('ALIGN', (2, 0), (2, 3), 'CENTER')]))
    bloque = Table([[izq, tabla_tipo, tabla_mod]], colWidths=[ancho_izq, ancho_tipo, ancho_mod])
    bloque.setStyle(TableStyle([('LEFTPADDING', (0, 0), (-1, -1), 0), ('RIGHTPADDING', (0, 0), (-1, -1), 0),
                                ('TOPPADDING', (0, 0), (-1, -1), 0), ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
                                ('VALIGN', (0, 0), (-1, -1), 'TOP')]))
    historia.append(bloque)
    aviso = Table([[Paragraph('<b>AVISO DE PRIVACIDAD Y AUTORIZACIÓN:</b> ' + escape(CAP_AVISO_PRIVACIDAD), e_aviso)]],
                  colWidths=[ancho])
    aviso.setStyle(TableStyle([('GRID', (0, 0), (-1, -1), 0.6, borde), ('LEFTPADDING', (0, 0), (-1, -1), 3),
                               ('RIGHTPADDING', (0, 0), (-1, -1), 3), ('TOPPADDING', (0, 0), (-1, -1), 2),
                               ('BOTTOMPADDING', (0, 0), (-1, -1), 3)]))
    historia.append(aviso)

    # ---------------- asistentes
    pesos = [55, 98, 76, 150, 70, 126, 105, 190, 150]
    anchos = [ancho * p / sum(pesos) for p in pesos]
    datos = [[P(t, e_cab) for t in ('N°', 'Tipo de Documento', 'Número de Documento', 'Nombres y Apellidos',
                                    'Cargo / Empleo/ Calidad en la que actúa', 'Empresa / Entidad / Dependencia / Organización',
                                    'Teléfono Fijo / Número Celular', 'Correo Electrónico', 'Firma')]]
    for i, a in enumerate(asistentes, start=1):
        firma = ''
        if a.firma:
            try:
                crudo = base64.b64decode(a.firma)
                from PIL import Image as PILImage
                w, h = PILImage.open(BytesIO(crudo)).size
                escala = min((anchos[8] - 8) / w, 46 / h)
                firma = RLImage(BytesIO(crudo), width=w * escala, height=h * escala)
            except Exception:
                firma = ''
        datos.append([P(i, e_cel), P(a.tipo_documento or '', e_cel), P(a.numero_documento or '', e_cel),
                      P(a.nombre, e_cel), P(a.cargo or '', e_cel), P(a.entidad, e_cel), P(a.telefono or '', e_cel),
                      P(a.correo, e_cel), firma])
    if not asistentes:
        datos.append([P('Todavía no hay asistentes registrados.', e_cel)] + [''] * 8)
    tabla = Table(datos, colWidths=anchos, repeatRows=1,
                  rowHeights=[42] + [56] * (len(datos) - 1))
    estilo_t = [('GRID', (0, 0), (-1, -1), 0.6, borde), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('ALIGN', (8, 1), (8, -1), 'CENTER'), ('LEFTPADDING', (0, 0), (-1, -1), 2),
                ('RIGHTPADDING', (0, 0), (-1, -1), 2)]
    if not asistentes:
        estilo_t.append(('SPAN', (0, 1), (-1, 1)))
    tabla.setStyle(TableStyle(estilo_t))
    historia.append(tabla)

    # ---------------- historial del evento
    actor = cap.responsable or cap.organizador or CAP_ORGANIZADOR
    mensajes = {
        'Programada': f'{actor} creó el evento',
        'Reprogramada': f'{actor} actualizó los detalles del evento',
        'Datos actualizados': f'{actor} actualizó los detalles del evento',
        'Registro de asistencia abierto': f'{actor} abrió el registro de asistencia',
        'Registro de asistencia cerrado': f'{actor} cerró el registro de asistencia',
        'Encuesta de satisfacción abierta': f'{actor} abrió la encuesta de satisfacción',
        'Encuesta de satisfacción cerrada': f'{actor} cerró la encuesta de satisfacción',
        'Evidencias registradas': f'{actor} registró las evidencias del evento',
        'Realizada': f'{actor} registró el evento como realizado',
        'Cerrada': f'{actor} cerró el evento',
        'Cancelada': f'{actor} canceló el evento',
    }
    filas_h = [(e.fecha, mensajes.get(e.accion, f'{actor}: {e.accion.lower()}')
                + (f' ({e.detalle})' if e.accion == 'Registro de asistencia retirado' and e.detalle else ''), '')
               for e in eventos]
    filas_h += [(a.registrado, f'{a.nombre} firmó la asistencia al evento', a.ip or '') for a in asistentes]
    filas_h.sort(key=lambda x: x[0])
    historia += [NextPageTemplate('historial'), PageBreak(), Paragraph('Historial del evento', estilo('h', 18, True, interlineado=22)), Spacer(1, 10)]
    e_h = estilo('hc', 8)
    datos_h = [[P(t, estilo('hh', 9, True)) for t in ('#', 'Mensaje', 'Fecha', 'Ciudad', 'Dirección IP')]]
    datos_h += [[P(i, e_h), P(msg, e_h), P(hora_colombia(f, '%d-%m-%Y %H:%M'), e_h), P('', e_h), P(ip, e_h)]
                for i, (f, msg, ip) in enumerate(filas_h, start=1)]
    th = Table(datos_h, colWidths=[ancho * x for x in (0.03, 0.56, 0.155, 0.095, 0.16)], repeatRows=1)
    th.setStyle(TableStyle([('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#d9d9d9')),
                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#f1e7cd')),
                            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('TOPPADDING', (0, 0), (-1, -1), 7),
                            ('BOTTOMPADDING', (0, 0), (-1, -1), 7)]))
    historia.append(th)
    doc.build(historia)
    return doc.filename.getvalue()


@app.route('/admin/capacitaciones/<int:cap_id>/asistencia.pdf')
@admin_required
def admin_capacitacion_asistencia_pdf(cap_id):
    cap = db.session.get(Capacitacion, cap_id) or abort(404)
    try:
        contenido = _cap_pdf_asistencia(cap)
    except Exception:
        app.logger.exception('No fue posible generar la planilla de asistencia de %s', cap.codigo)
        flash('No fue posible generar la planilla de asistencia.', 'danger')
        return redirect(url_for('admin_capacitacion', cap_id=cap.id) + '#asistentes')
    return send_file(BytesIO(contenido), as_attachment=True, mimetype='application/pdf',
                     download_name=f'Asistencia_{cap.codigo}_{cap.fecha:%d%m%Y}.pdf')


def _cap_por_token(token):
    cap = Capacitacion.query.filter_by(token=token).first()
    if not cap or cap.estado == 'Cancelada':
        abort(404)
    return cap


def _cap_clave_entidad(asistente):
    """Identifica la entidad de un asistente: código del directorio o, si no coincide, el nombre normalizado."""
    return asistente.entidad_codigo or ' '.join(normalizar_texto(asistente.entidad).split())


def _cap_codigo_directorio(nombre):
    clave = normalizar_texto(nombre)
    for fila in obtener_directorio():
        if normalizar_texto(fila.get('Entidad', '')) == clave:
            return fila.get('Código') or None
    return None


def _cap_procesar_firma(dato):
    """Valida la firma dibujada (PNG en base64) y la guarda recortada, en escala de grises y de tamaño moderado."""
    import base64
    from PIL import Image
    prefijo = 'data:image/png;base64,'
    if not dato or not dato.startswith(prefijo) or len(dato) > 600_000:
        return None
    try:
        crudo = base64.b64decode(dato[len(prefijo):], validate=True)
        imagen = Image.open(BytesIO(crudo))
        if imagen.format != 'PNG' or imagen.width > 4000 or imagen.height > 3000:
            return None
        imagen = imagen.convert('RGBA')
    except Exception:
        return None
    fondo = Image.new('RGBA', imagen.size, (255, 255, 255, 255))
    fondo.alpha_composite(imagen)
    gris = fondo.convert('L')
    caja = gris.point(lambda p: 255 if p < 200 else 0).getbbox()
    if not caja or max(caja[2] - caja[0], caja[3] - caja[1]) < 20:
        return None                                   # vacía o apenas un punto
    margen = 8
    caja = (max(caja[0] - margen, 0), max(caja[1] - margen, 0),
            min(caja[2] + margen, gris.width), min(caja[3] + margen, gris.height))
    gris = gris.crop(caja)
    gris.thumbnail((600, 220))
    salida = BytesIO()
    gris.save(salida, 'PNG')
    return base64.b64encode(salida.getvalue()).decode('ascii')


def _cap_ip_cliente():
    reenviada = (request.headers.get('X-Forwarded-For', '') or '').split(',')[0].strip()
    return (reenviada or request.remote_addr or '')[:64]


@app.route('/capacitaciones/<token>/asistencia', methods=['GET', 'POST'])
def capacitacion_asistencia(token):
    cap = _cap_por_token(token)
    v, errores, registro, ya_estaba = {}, {}, None, False
    if request.method == 'POST' and cap.asistencia_abierta:
        f = request.form
        if f.get('sitio_web_alterno'):
            return redirect(url_for('capacitacion_asistencia', token=token))
        v = {k: (f.get(k, '') or '').strip() for k in ('tipo_documento', 'numero_documento', 'nombre', 'cargo',
                                                       'entidad', 'telefono', 'correo')}
        v['correo'] = v['correo'].lower()
        v['numero_documento'] = re.sub(r'[\s.]', '', v['numero_documento']).upper()
        if v['tipo_documento'] not in CAP_TIPOS_DOCUMENTO:
            errores['tipo_documento'] = 'Seleccione el tipo de documento.'
        if not re.fullmatch(r'[0-9A-Z-]{4,20}', v['numero_documento']):
            errores['numero_documento'] = 'Escriba el número de documento, sin puntos.'
        if not v['nombre']:
            errores['nombre'] = 'Escriba sus nombres y apellidos.'
        if not v['cargo']:
            errores['cargo'] = 'Escriba su cargo, empleo o la calidad en la que actúa.'
        if not v['entidad']:
            errores['entidad'] = 'Escriba la entidad a la que pertenece.'
        if not re.fullmatch(r'[0-9 +()-]{7,20}', v['telefono']):
            errores['telefono'] = 'Escriba un teléfono fijo o celular.'
        if not _CORREO_RE.match(v['correo']):
            errores['correo'] = 'Escriba un correo válido.'
        firma = _cap_procesar_firma(f.get('firma', ''))
        if not firma:
            errores['firma'] = 'Firme en el recuadro con el dedo o el mouse.'
        if not f.get('autoriza_datos'):
            errores['autoriza_datos'] = 'Debe autorizar el tratamiento de datos para registrar su asistencia.'
        for campo, maximo in (('nombre', 200), ('cargo', 200), ('entidad', 300), ('correo', 200)):
            if len(v[campo]) > maximo:
                errores[campo] = f'Máximo {maximo} caracteres.'
        if not errores:
            registro = AsistenteCapacitacion.query.filter_by(capacitacion_id=cap.id, correo=v['correo']).first() or \
                AsistenteCapacitacion.query.filter_by(capacitacion_id=cap.id, numero_documento=v['numero_documento']).first()
            ya_estaba = registro is not None
            if not registro:
                inscritos = AsistenteCapacitacion.query.filter_by(capacitacion_id=cap.id).all()
                codigo_ent = _cap_codigo_directorio(v['entidad'])
                clave_ent = codigo_ent or ' '.join(normalizar_texto(v['entidad']).split())
                de_su_entidad = sum(1 for a in inscritos if _cap_clave_entidad(a) == clave_ent)
                if len(inscritos) >= (cap.cupos or CAP_MAX_ASISTENTES):
                    errores['general'] = (f'Se completó el límite de {cap.cupos or CAP_MAX_ASISTENTES} personas de esta '
                                          'capacitación. Informe al equipo del Consejo.')
                elif cap.cupos_entidad and de_su_entidad >= cap.cupos_entidad:
                    errores['general'] = (f'Su entidad ya completó el límite de {cap.cupos_entidad} '
                                          f'persona{"s" if cap.cupos_entidad != 1 else ""} para esta capacitación. '
                                          'Informe al equipo del Consejo.')
                else:
                    try:
                        registro = AsistenteCapacitacion(
                            capacitacion_id=cap.id, nombre=v['nombre'], cargo=v['cargo'], entidad=v['entidad'],
                            correo=v['correo'], tipo_documento=v['tipo_documento'],
                            numero_documento=v['numero_documento'], telefono=v['telefono'], firma=firma,
                            ip=_cap_ip_cliente(), entidad_codigo=codigo_ent)
                        db.session.add(registro)
                        db.session.commit()
                    except Exception:
                        db.session.rollback()
                        app.logger.exception('No fue posible registrar la asistencia')
                        registro = None
                        errores['general'] = 'No fue posible registrar su asistencia. Intente de nuevo.'
    entidades = sorted({f.get('Entidad', '') for f in obtener_directorio() if f.get('Entidad')}, key=normalizar_texto)
    total_inscritos = AsistenteCapacitacion.query.filter_by(capacitacion_id=cap.id).count()
    return render_template('capacitacion_publica.html', modo='asistencia', cap=cap, v=v, errores=errores,
                           disponibles=max((cap.cupos or CAP_MAX_ASISTENTES) - total_inscritos, 0),
                           registro=registro if not errores else None, ya_estaba=ya_estaba, entidades=entidades,
                           criterios=CAP_CRITERIOS, escala=CAP_ESCALA, tipos_documento=CAP_TIPOS_DOCUMENTO,
                           aviso=CAP_AVISO_PRIVACIDAD), (400 if errores else 200)


@app.route('/capacitaciones/<token>/encuesta', methods=['GET', 'POST'])
def capacitacion_encuesta(token):
    cap = _cap_por_token(token)
    v, errores, respondida = {}, {}, False
    if request.method == 'POST' and cap.encuesta_abierta:
        f = request.form
        if f.get('sitio_web_alterno'):
            return redirect(url_for('capacitacion_encuesta', token=token))
        v = {'correo': (f.get('correo', '') or '').strip().lower(), 'comentario': (f.get('comentario', '') or '').strip()}
        asistente = None
        if not _CORREO_RE.match(v['correo']):
            errores['correo'] = 'Escriba el correo con el que registró su asistencia.'
        else:
            asistente = AsistenteCapacitacion.query.filter_by(capacitacion_id=cap.id, correo=v['correo']).first()
            if not asistente:
                errores['correo'] = ('Ese correo no aparece en el registro de asistencia de esta capacitación. '
                                     'Use el mismo correo con el que registró su asistencia.')
            elif EncuestaCapacitacion.query.filter_by(asistente_id=asistente.id).first():
                errores['general'] = 'Ya se registró una encuesta con este correo. Gracias por su respuesta.'
        notas = {}
        for clave, _ in CAP_CRITERIOS:
            valor = f.get(clave, '')
            v[clave] = valor
            if valor not in ('1', '2', '3', '4', '5'):
                errores[clave] = 'Seleccione una calificación.'
            else:
                notas[clave] = int(valor)
        if len(v['comentario']) > 2000:
            errores['comentario'] = 'Máximo 2000 caracteres.'
        if not errores:
            try:
                db.session.add(EncuestaCapacitacion(capacitacion_id=cap.id, asistente_id=asistente.id,
                                                    entidad=asistente.entidad, comentario=v['comentario'] or None, **notas))
                db.session.commit()
                respondida = True
            except Exception:
                db.session.rollback()
                app.logger.exception('No fue posible guardar la encuesta de la capacitación')
                errores['general'] = 'No fue posible guardar su respuesta. Intente de nuevo.'
    return render_template('capacitacion_publica.html', modo='encuesta', cap=cap, v=v, errores=errores,
                           respondida=respondida, criterios=CAP_CRITERIOS, escala=CAP_ESCALA,
                           entidades=[]), (400 if errores else 200)


# ---------------------------------------------------------------------------
# Ficha de diagnóstico por entidad (administración y la propia entidad).
# Muestra el resultado por componente y cada respuesta con sus preguntas hijas y
# evidencias. Solo lee datos; no modifica registros.
# ---------------------------------------------------------------------------
FICHA_PROCESOS = ['Planeación', 'Producción', 'Gestión y trámite', 'Organización', 'Transferencias',
                  'Disposición final', 'Preservación a largo plazo', 'Valoración']
FICHA_PROTECCIONES = ['Copias de seguridad verificadas', 'Controles de acceso', 'Registros de auditoría',
                      'Verificación de integridad', 'Migración de formatos', 'Plan de preservación digital']

# Componentes de la ficha para los diagnósticos del formulario anterior (secciones A–F).
FICHA_COMPONENTES_ANTERIOR = [
    {'clave': 'identificacion', 'letra': 'A', 'nombre': 'Identificación y caracterización', 'componente': None,
     'preguntas': [
         ('Responsable de gestión documental', ['responsable_nombre', 'responsable_cargo', 'responsable_correo', 'telefono_responsable']),
         ('Naturaleza jurídica', ['naturaleza']), ('Sector', ['sector']),
         ('Grupo / relación con el Distrito', ['grupo_relacion']), ('Clasificación preliminar', ['clasificacion_preliminar']),
         ('Ámbito', ['ambito']), ('Dirección', ['direccion_entidad']), ('Sitio web', ['sitio_web']),
         ('Datos corregidos frente al directorio', ['correcciones_directorio']),
     ]},
    {'clave': 'estrategico', 'letra': 'B', 'nombre': 'Estratégico', 'componente': 'estrategico',
     'preguntas': [
         ('1. Estado de la Política de Gestión Documental', ['q1_politica', 'q1_acto', 'q1_acto_detalle', 'q1_etapa', 'q1_razon', 'evidencia_q1']),
         ('2. Seguimiento al PGD y acciones de mejora', ['q2_seguimiento', 'q2_mecanismo', 'q2_pgd_formulado', 'evidencia_q2']),
     ]},
    {'clave': 'administracion_archivos', 'letra': 'C', 'nombre': 'Administración de archivos', 'componente': 'administracion_archivos',
     'preguntas': [
         ('3. Personas en gestión documental y archivo', ['q3_personal', 'q3_observaciones']),
         ('4. Condiciones de los depósitos de archivo', ['q4_depositos', 'q4_riesgos', 'evidencia_q4']),
     ]},
    {'clave': 'procesos_documentales', 'letra': 'D', 'nombre': 'Procesos de gestión documental', 'componente': 'procesos_documentales',
     'preguntas': [
         ('5. Estado de las Tablas de Retención Documental', ['q5_trd', 'q5_avance', 'q5_evaluacion', 'q5_evidencia_estado', 'q5_actualizacion', 'evidencia_q5']),
         ('6. Procesos con procedimientos documentados', ['q6_procesos', 'evidencia_q6']),
     ]},
    {'clave': 'tecnologico', 'letra': 'E', 'nombre': 'Tecnológico', 'componente': 'tecnologico',
     'preguntas': [
         ('7. SGDEA o sistema equivalente', ['q7_sgdea', 'q7_sistema_detalle', 'q7_soporte', 'q7_limitacion', 'evidencia_q7']),
         ('8. Seguridad y preservación digital', ['q8_protecciones', 'evidencia_q8']),
     ]},
    {'clave': 'cultural', 'letra': 'F', 'nombre': 'Cultural', 'componente': 'cultural',
     'preguntas': [
         ('9. Capacitación y sensibilización', ['q9_capacitacion', 'q9_detalle', 'q9_barreras', 'evidencia_q9']),
         ('10. Acción prioritaria para el acceso y uso de la información', ['q10_prioridad', 'evidencia_q10']),
     ]},
]

FICHA_ETIQUETAS = {
    'responsable_nombre': 'Nombre', 'responsable_cargo': 'Cargo', 'responsable_correo': 'Correo',
    'telefono_responsable': 'Teléfono', 'correcciones_directorio': 'Datos corregidos frente al directorio', 'q1_acto': 'Acto administrativo', 'q1_acto_detalle': 'Número y fecha del acto',
    'q1_etapa': 'Etapa', 'q1_razon': 'Razón por la que no existe', 'q2_mecanismo': 'Mecanismo de seguimiento',
    'q2_pgd_formulado': 'PGD formulado', 'q3_observaciones': 'Observaciones', 'q4_riesgos': 'Deficiencias identificadas',
    'q5_avance': 'Avance pendiente', 'q5_evaluacion': 'Instancia y fecha de evaluación',
    'q5_evidencia_estado': 'Constancia de convalidación e implementación', 'q5_actualizacion': 'Motivo de actualización',
    'q7_sistema_detalle': 'Sistema y procesos que cubre', 'q7_soporte': 'Documentación o soporte',
    'q7_limitacion': 'Principal limitación', 'q9_detalle': 'Temas, población y frecuencia', 'q9_barreras': 'Barreras',
}

def _ficha_valor(r, campo):
    valor = r.get(campo, '')
    if isinstance(valor, list):
        return [str(v).strip() for v in valor if str(v).strip()]
    return str(valor or '').strip()


def _ficha_clave(registro):
    return (registro.codigo_entidad or '').strip() or clave_entidad(_sda_nombre(registro))


def texto_mas_debil(valores_por_nombre):
    """Componente con menor porcentaje. Si varios empatan en el mínimo, los nombra todos;
    si empatan los cinco, lo dice. valores_por_nombre: lista (nombre, valor 0-1 o None)."""
    validos = [(n, v) for n, v in valores_por_nombre if v is not None]
    if not validos:
        return 'Sin información suficiente'
    minimo = min(v for _, v in validos)
    empatados = [n for n, v in validos if abs(v - minimo) < 1e-9]
    if len(empatados) == 1:
        return empatados[0]
    if len(empatados) == len(validos):
        return 'Todos los componentes'
    return ' · '.join(empatados)


def _puntajes_de(censo):
    """Respuestas y puntaje por componente de un diagnóstico guardado."""
    try:
        respuestas = json.loads(censo.respuestas_json or '{}')
    except (TypeError, ValueError):
        respuestas = {}
    if not isinstance(respuestas, dict):
        respuestas = {}
    actual = cq.es_estructurado(respuestas) or bool(respuestas.get('q1_politica'))
    return respuestas, actual, (puntajes_componentes(respuestas) if actual else {})


def _version_de(respuestas):
    Q = cq.definicion(respuestas)
    return Q.VERSION if Q is not None else 'anterior'


def _nivel_de(pct):
    if pct is None:
        return 'Sin respuestas puntuables'
    return 'Bajo' if pct <= UMBRAL_BAJO else ('Medio' if pct <= UMBRAL_MEDIO else 'Alto')


def tabla_componentes(respuestas, componentes):
    """Filas de la tabla de resultados: una por componente con su porcentaje."""
    filas = []
    Q = cq.definicion(respuestas)
    if Q is not None:
        for comp in Q.COMPONENTES:
            preguntas = [p for p in Q.PREGUNTAS if p['componente'] == comp['clave']]
            puntos = [v for p in preguntas for v in [Q.puntaje_pregunta(p, respuestas)] if v is not None]
            v = componentes.get(comp['clave'])
            pct = None if v is None else round(v * 100, 1)
            filas.append({'num': comp['num'], 'nombre': comp['nombre'], 'peso': comp['peso'],
                          'preguntas': len(preguntas), 'aplicables': len(puntos),
                          'puntos': round(sum(puntos), 1), 'pct': pct, 'nivel': _nivel_de(pct),
                          # Respuestas que suman: 1 punto (Sí), entre 0 y 1 (Parcialmente, en proceso o promedio de una tabla) y 0 (No).
                          'si': sum(1 for v in puntos if v == 1),
                          'parcial': sum(1 for v in puntos if 0 < v < 1),
                          'no': sum(1 for v in puntos if v == 0),
                          'informativas': sum(1 for p in preguntas if p.get('informativa')),
                          'na': len(preguntas) - len(puntos) - 0})
        for f in filas:  # N/A y excluidas = preguntas evaluativas que no cuentan en el puntaje
            f['na'] = f['preguntas'] - f['aplicables'] - f['informativas']
    else:
        for n, (clave, nombre) in enumerate(SDA_COMPONENTES_ANTERIOR, start=1):
            v = componentes.get(clave)
            pct = None if v is None else round(v * 100, 1)
            filas.append({'num': n, 'nombre': nombre, 'peso': 20, 'preguntas': None, 'aplicables': None,
                          'puntos': None, 'pct': pct, 'nivel': _nivel_de(pct),
                          'si': None, 'parcial': None, 'no': None, 'na': None})
    return filas


def _valor_hija(h, respuestas):
    """Valor legible de una pregunta hija para la ficha."""
    if h['tipo'] == 'matriz':
        base = h['campo']
        filas = [f"{fila}: {respuestas.get(base + '_' + str(i))}" for i, fila in enumerate(h['filas'])
                 if respuestas.get(base + '_' + str(i))]
        return '\n'.join(filas)
    valor = _ficha_valor(respuestas, h['campo'])
    if h['tipo'] == 'multi':
        valor = valor if isinstance(valor, list) else ([valor] if valor else [])
        otro = _ficha_valor(respuestas, f"{h['campo']}_otro")
        if otro:
            valor = [f"{v}: {otro}" if v == h.get('otro') else v for v in valor]
    if h['tipo'] == 'url' and not valor and respuestas.get(f"{h['campo']}_nd"):
        valor = 'Enlace no disponible (para revisión)'
    return valor


def _componentes_ficha_v04(respuestas, componentes, componentes_previos):
    """Ficha de los diagnósticos con preguntas numeradas: cuestionario vigente o de 72 preguntas."""
    r = respuestas
    Q = cq.definicion(r) or cq
    vigente = Q is cq
    fechas = 'Fecha desconocida' if r.get('fechas_desconocidas') else ' – '.join(
        x for x in [_ficha_valor(r, 'fecha_inicial'), _ficha_valor(r, 'fecha_final')] if x)
    anio = re.search(r'(\d{4})', _ficha_valor(r, 'fecha_inicial'))
    datos = [
        ('Naturaleza jurídica', _ficha_valor(r, 'naturaleza'), []),
        ('Nombre de la entidad', _ficha_valor(r, 'nombre_entidad'),
         [('NIT', _ficha_valor(r, 'nit_entidad')), ('Código SIGEP', _ficha_valor(r, 'codigo_sigep'))]),
        ('Sector', _ficha_valor(r, 'sector'), [('¿Cuál?', _ficha_valor(r, 'sector_otro'))]),
    ] + ([('Nivel de vinculación con el Distrito de Medellín', _ficha_valor(r, 'nivel_vinculacion'), [])] if vigente else []) + [
        ('Dirección de la sede principal', _ficha_valor(r, 'direccion_entidad'), []),
        ('Teléfono institucional', _ficha_valor(r, 'telefono_entidad'), []),
        ('Sitio web institucional', _ficha_valor(r, 'sitio_web'), []),
        ('Representante legal', _ficha_valor(r, 'rep_nombre'),
         [('Cargo', _ficha_valor(r, 'rep_cargo')), ('Correo', _ficha_valor(r, 'rep_correo')), ('Teléfono', _ficha_valor(r, 'rep_telefono'))]),
        ('Responsable de gestión documental y archivos', _ficha_valor(r, 'responsable_nombre'),
         [('Cargo', _ficha_valor(r, 'responsable_cargo')), ('Dependencia', _ficha_valor(r, 'responsable_dependencia')),
          ('Correo', _ficha_valor(r, 'responsable_correo')), ('Teléfono', _ficha_valor(r, 'telefono_responsable'))]),
        ('Fechas extremas de los documentos', fechas,
         [('Observaciones', _ficha_valor(r, 'fechas_observaciones')),
          ('Alerta', 'Documentos anteriores a 1911: revisar posible interés patrimonial (BIC-CDA).'
           if anio and int(anio.group(1)) < 1911 else '')]),
    ]
    caracterizacion = [(f'C{i}. {t}', v, det) for i, (t, v, det) in enumerate(datos, start=1)] + [
        ('Datos corregidos frente al directorio', _ficha_valor(r, 'correcciones_directorio'),
         [('Datos actualizados en el directorio', _ficha_valor(r, 'directorio_actualizado')),
          ('Nombre que reporta la entidad', _ficha_valor(r, 'nombre_reportado')), ('NIT que reporta la entidad', _ficha_valor(r, 'nit_reportado'))]),
    ]
    secciones = [{'clave': 'identificacion', 'letra': 'C', 'nombre': 'Identificación y caracterización institucional',
             'componente': None, 'puntaje': None, 'anterior': None, 'cambio': None, 'extra': None,
             'preguntas': [{'titulo': t, 'sub': None, 'valor': v, 'etiqueta_principal': None,
                            'detalles': [{'etiqueta': e, 'valor': x, 'es_evidencia': False} for e, x in det if x]}
                           for t, v, det in caracterizacion]}]
    for comp in Q.COMPONENTES:
        preguntas = []
        for sub in comp['subcomponentes']:
            for n, p in enumerate(sub['preguntas']):
                detalles = [{'etiqueta': fila, 'valor': valor, 'es_evidencia': False}
                            for fila, valor in (Q.filas_respondidas(p, r) if hasattr(Q, 'filas_respondidas') else [])]
                for h in p['hijas']:
                    if not Q.hija_visible(h, r, p):
                        continue
                    v = _valor_hija(h, r)
                    if v:
                        detalles.append({'etiqueta': 'Evidencia' if h['tipo'] == 'url' else h['etiqueta'],
                                         'valor': v, 'es_evidencia': h['tipo'] == 'url', 'campo': h['campo']})
                puntos = Q.puntaje_pregunta(p, r)
                preguntas.append({'titulo': f"{p['n']}. {p['texto']}", 'sub': sub['nombre'] if n == 0 else None,
                                  'valor': Q.etiqueta_opcion(p, r.get(p['campo'], '')),
                                  'puntos': puntos, 'informativa': bool(p.get('informativa')),
                                  'etiqueta_principal': None, 'detalles': detalles})
        v, prev = componentes.get(comp['clave']), componentes_previos.get(comp['clave'])
        pct = None if v is None else round(v * 100, 1)
        pct_prev = None if prev is None else round(prev * 100, 1)
        secciones.append({'clave': comp['clave'], 'letra': str(comp['num']), 'nombre': comp['nombre'],
                     'componente': comp['clave'], 'puntaje': pct, 'anterior': pct_prev,
                     'cambio': None if pct is None or pct_prev is None else round(pct - pct_prev, 1),
                     'preguntas': preguntas, 'extra': None})
    return secciones


def _contexto_ficha(censo):
    """Datos de la ficha que comparten la vista del Consejo y la de la entidad."""
    respuestas, formulario_actual, componentes = _puntajes_de(censo)
    version = _version_de(respuestas)

    todos = Censo.query.order_by(Censo.fecha.desc(), Censo.id.desc()).all()
    clave = _ficha_clave(censo)
    historial = [x for x in todos if _ficha_clave(x) == clave]
    # Diagnóstico anterior con la misma versión del formulario, para comparar por componente.
    anterior, componentes_previos = None, {}
    posicion = next((n for n, x in enumerate(historial) if x.id == censo.id), None)
    if posicion is not None:
        for x in historial[posicion + 1:]:
            resp_x, actual_x, comp_x = _puntajes_de(x)
            if actual_x and _version_de(resp_x) == version:
                anterior, componentes_previos = x, comp_x
                break

    if cq.es_estructurado(respuestas):
        componentes_ficha = _componentes_ficha_v04(respuestas, componentes, componentes_previos)
    else:
        componentes_ficha = _componentes_ficha_anteriores(respuestas, componentes, componentes_previos)
    return dict(censo=censo, nombre=_sda_nombre(censo), respuestas=respuestas, version=version,
                estructurado=cq.es_estructurado(respuestas),
                formulario_actual=formulario_actual, componentes_ficha=componentes_ficha,
                tabla_componentes=tabla_componentes(respuestas, componentes) if formulario_actual else [],
                historial=historial, nombre_de=_sda_nombre, anterior=anterior)


def _componentes_ficha_anteriores(respuestas, componentes, componentes_previos):
    """Ficha de los diagnósticos hechos con el formulario anterior (preguntas 1 a 10)."""
    componentes_ficha = []
    for d in FICHA_COMPONENTES_ANTERIOR:
        puntaje = componentes.get(d['componente']) if d['componente'] else None
        previo = componentes_previos.get(d['componente']) if d['componente'] else None
        preguntas = []
        for titulo, campos in d['preguntas']:
            principal = _ficha_valor(respuestas, campos[0])
            detalles = []
            for c in campos[1:]:
                v = _ficha_valor(respuestas, c)
                if v:
                    detalles.append({'campo': c, 'etiqueta': 'Evidencia' if c.startswith('evidencia_') else FICHA_ETIQUETAS.get(c, c),
                                     'valor': v, 'es_evidencia': c.startswith('evidencia_')})
            preguntas.append({'titulo': titulo, 'campo': campos[0], 'sub': None,
                              'etiqueta_principal': FICHA_ETIQUETAS.get(campos[0]) if d['clave'] == 'identificacion' and len(campos) > 1 else None,
                              'valor': principal, 'detalles': detalles})
        extra = None
        if d['clave'] == 'procesos_documentales':
            sel = set(_sda_lista(respuestas.get('q6_procesos')))
            extra = {'tipo': 'checklist', 'titulo': 'Procesos', 'elementos': [(p, p in sel) for p in FICHA_PROCESOS]}
        elif d['clave'] == 'tecnologico':
            sel = set(_sda_lista(respuestas.get('q8_protecciones')))
            extra = {'tipo': 'checklist', 'titulo': 'Mecanismos', 'elementos': [(p, p in sel) for p in FICHA_PROTECCIONES]}
        pct = None if puntaje is None else round(puntaje * 100, 1)
        pct_prev = None if previo is None else round(previo * 100, 1)
        componentes_ficha.append({**d, 'puntaje': pct, 'anterior': pct_prev,
                            'cambio': None if pct is None or pct_prev is None else round(pct - pct_prev, 1),
                            'preguntas': preguntas, 'extra': extra})
    return componentes_ficha


def _puede_ver_censo(censo):
    """El Consejo, quien envió el diagnóstico en esta sesión o la entidad dueña."""
    if session.get('admin_authenticated') or censo.id in session.get('mis_diagnosticos', []):
        return True
    entidad = entidad_en_sesion()
    return bool(entidad and censo in _diagnosticos_de(entidad))


@app.route('/admin/diagnostico/<int:censo_id>')
@admin_required
def ficha_diagnostico(censo_id):
    censo = db.session.get(Censo, censo_id) or abort(404)
    contexto = _contexto_ficha(censo)
    opciones = sorted(Censo.query.all(), key=lambda x: (_sda_nombre(x).lower(), -x.id))
    _, _, componentes = _puntajes_de(censo)
    acomp = {'lista': _acompanamientos_por_entidad().get(_ficha_clave(censo), []),
             'debiles': _componentes_mas_debiles(componentes), 'tipo': _tipo_acompanamiento(componentes),
             'texto_debil': texto_mas_debil([(n, componentes.get(c)) for c, n in SDA_COMPONENTES]),
             'componentes': SDA_COMPONENTES, 'nombres': NOMBRE_COMPONENTE, 'hoy': date.today().isoformat(),
             'avances': _avances_por_acompanamiento()}
    # Revisión de evidencias: verificada=True es «Aprobado» y False es «No aprobado»; sin registro, pendiente.
    revisiones = {v.campo: v for v in VerificacionEvidencia.query.filter_by(censo_id=censo.id).all()}
    return render_template('admin_ficha.html', vista='admin', opciones=opciones, acomp=acomp,
                           revisiones=revisiones, **contexto)



@app.route('/admin/diagnostico/<int:censo_id>/evidencia', methods=['POST'])
@admin_required
def marcar_evidencia(censo_id):
    """Marca la evidencia de una pregunta como «Aprobado» o «No aprobado» (o la deja pendiente)."""
    censo = db.session.get(Censo, censo_id) or abort(404)
    campo = (request.form.get('campo') or '').strip()[:80]
    # Formulario actual (p2_url…) y formulario anterior (evidencia_q1…).
    if not re.fullmatch(r'p\d+(_[a-z0-9_]+)?|evidencia_q\d+', campo):
        abort(400)
    estado = (request.form.get('estado') or '').strip()
    if estado not in ('aprobado', 'no_aprobado', ''):
        abort(400)
    reg = VerificacionEvidencia.query.filter_by(censo_id=censo.id, campo=campo).first()
    if estado:
        if reg is None:
            reg = VerificacionEvidencia(censo_id=censo.id, campo=campo)
            db.session.add(reg)
        reg.verificada, reg.actualizado = (estado == 'aprobado'), datetime.now()
    elif reg is not None:
        db.session.delete(reg)
    db.session.commit()
    if request.headers.get('X-Requested-With') == 'fetch':
        return jsonify(ok=True, estado=estado, fecha=datetime.now().strftime('%d/%m/%Y') if estado else '')
    return redirect(url_for('ficha_diagnostico', censo_id=censo.id) + f'#ev-{campo}')

@app.route('/mi-diagnostico/<int:censo_id>')
def ficha_entidad(censo_id):
    censo = db.session.get(Censo, censo_id) or abort(404)
    if not _puede_ver_censo(censo):
        if acceso_requerido() and not entidad_en_sesion():
            return redirect(url_for('acceso_entidad', next=request.path))
        abort(404)
    return render_template('admin_ficha.html', vista='entidad', opciones=[], **_contexto_ficha(censo))


# ============================================================
# TRANSPARENCIA, ACTAS Y CONVALIDACIONES
# Publicación de las actas y documentos del Consejo Distrital de Archivos y registro
# público de las TRD y TVD convalidadas (Ley 1712 de 2014, Res. MinTIC 1519 de 2020,
# Acuerdo AGN 001 de 2024). Los archivos PDF se guardan en la base de datos para que
# no se pierdan al desplegar en Render.
# ============================================================

PUB_CATEGORIAS = {
    'acta': {'nombre': 'Actas de sesión', 'singular': 'Acta', 'icono': 'bi-journal-check'},
    'plan_accion': {'nombre': 'Plan de acción', 'singular': 'Plan de acción', 'icono': 'bi-calendar2-check'},
    'informe_semestral': {'nombre': 'Informes semestrales al AGN', 'singular': 'Informe semestral', 'icono': 'bi-clipboard-data'},
    'reglamento': {'nombre': 'Reglamento interno y actos de creación', 'singular': 'Reglamento', 'icono': 'bi-bank'},
}
# La categoría «Otros documentos» se retiró: era demasiado amplia y no la exige la norma. Los registros
# antiguos con esa categoría se conservan en la base de datos, pero ya no se publican.
PUB_TIPOS_SESION = ['Ordinaria', 'Extraordinaria']
PUB_MODALIDADES = ['Presencial', 'Virtual', 'Mixta']
CONV_INSTRUMENTOS = {'TRD': 'Tabla de Retención Documental', 'TVD': 'Tabla de Valoración Documental'}
CONV_TRAMITES = ['Primera vez', 'Actualización']
CONV_NATURALEZAS = ['Pública', 'Privada']
CONV_ESTADOS_RUSD = ['Pendiente de solicitud', 'Solicitada al AGN', 'Inscrita en el RUSD', 'Devuelta por el AGN']
PDF_MAX_BYTES = 10 * 1024 * 1024


class PublicacionCDA(db.Model):
    __tablename__ = 'publicacion_cda'
    id = db.Column(db.Integer, primary_key=True)
    categoria = db.Column(db.String(30), nullable=False, index=True)
    titulo = db.Column(db.String(250), nullable=False)
    numero = db.Column(db.Integer)
    anio = db.Column(db.Integer, index=True)
    fecha = db.Column(db.Date)
    tipo_sesion = db.Column(db.String(20))
    modalidad = db.Column(db.String(20))
    resumen = db.Column(db.Text)
    palabras_clave = db.Column(db.String(250))
    enlace = db.Column(db.String(500))
    archivo_nombre = db.Column(db.String(200))
    archivo_tamano = db.Column(db.Integer)
    archivo_hash = db.Column(db.String(64))
    archivo = deferred(db.Column(db.LargeBinary))
    publicado = db.Column(db.Boolean, default=True, nullable=False)
    fecha_publicacion = db.Column(db.DateTime)
    creado = db.Column(db.DateTime, default=datetime.utcnow)
    actualizado = db.Column(db.DateTime, default=datetime.utcnow)

    @property
    def nombre_acta(self):
        if self.categoria != 'acta':
            return self.titulo
        return f'Acta N.º {self.numero or 0:02d} de {self.anio}'


class TextoNorma(db.Model):
    """Texto oficial de una norma, dividido por artículos, para buscar artículos en el micrositio."""
    __tablename__ = 'texto_norma'
    id = db.Column(db.Integer, primary_key=True)
    norma = db.Column(db.String(200), nullable=False, index=True)
    fuente = db.Column(db.String(500))
    archivo_nombre = db.Column(db.String(200))
    archivo = deferred(db.Column(db.LargeBinary))
    estado = db.Column(db.String(20), default='procesando', nullable=False)   # procesando · listo · error
    mensaje = db.Column(db.String(300))
    articulos_json = deferred(db.Column(db.Text))
    total_articulos = db.Column(db.Integer, default=0)
    cargado = db.Column(db.DateTime, default=datetime.now)
    actualizado = db.Column(db.DateTime, default=datetime.now)
    origen = db.Column(db.String(120))       # fuente de la descarga automática (vacío: archivo cargado a mano)
    origen_url = db.Column(db.String(500))
    alcance = db.Column(db.String(300))       # qué parte de la norma se incluye, si no es completa


class ConvalidacionCDA(db.Model):
    __tablename__ = 'convalidacion_cda'
    id = db.Column(db.Integer, primary_key=True)
    entidad = db.Column(db.String(250), nullable=False)
    nit = db.Column(db.String(30), nullable=False)
    naturaleza = db.Column(db.String(20))               # Pública | Privada
    instrumento = db.Column(db.String(5), nullable=False)
    tramite = db.Column(db.String(30))
    version = db.Column(db.String(40))
    fecha_aprobacion_comite = db.Column(db.Date)
    fecha_convalidacion = db.Column(db.Date, nullable=False)
    acta_id = db.Column(db.Integer, db.ForeignKey('publicacion_cda.id'))
    acta = db.relationship('PublicacionCDA')
    acuerdo_acta = db.Column(db.String(150))            # acuerdo o acta de convalidación, como aparece en el listado
    numero_concepto = db.Column(db.String(60))
    radicado = db.Column(db.String(40))
    estado_rusd = db.Column(db.String(40), default='Pendiente de solicitud')
    fecha_rusd = db.Column(db.Date)
    observaciones = db.Column(db.Text)
    enlace = db.Column(db.String(500))
    archivo_nombre = db.Column(db.String(200))
    archivo_tamano = db.Column(db.Integer)
    archivo_hash = db.Column(db.String(64))
    archivo = deferred(db.Column(db.LargeBinary))
    publicado = db.Column(db.Boolean, default=True, nullable=False)
    creado = db.Column(db.DateTime, default=datetime.utcnow)
    actualizado = db.Column(db.DateTime, default=datetime.utcnow)


class AcompanamientoEntidad(db.Model):
    """Acompañamiento técnico del Consejo a una entidad priorizada (paso 5 del ciclo de la matriz)."""
    __tablename__ = 'acompanamiento_entidad'
    id = db.Column(db.Integer, primary_key=True)
    entidad_clave = db.Column(db.String(120), nullable=False, index=True)
    entidad_nombre = db.Column(db.String(300), nullable=False)
    censo_id = db.Column(db.Integer, nullable=False)              # diagnóstico con el que se inició
    nivel_inicial = db.Column(db.Float)                           # nivel de madurez de ese diagnóstico
    componente = db.Column(db.String(60), nullable=False)
    tipo = db.Column(db.String(20), nullable=False)               # Integral | Puntual
    responsable = db.Column(db.String(200), nullable=False)
    fecha_inicio = db.Column(db.Date, nullable=False)
    fecha_cierre = db.Column(db.Date)
    estado = db.Column(db.String(20), nullable=False, default='En curso')   # En curso | Cerrado
    observaciones = db.Column(db.Text)
    observacion_cierre = db.Column(db.Text)
    creado = db.Column(db.DateTime, default=datetime.utcnow)


class VerificacionEvidencia(db.Model):
    """Marca de la administración: la evidencia (enlace o referencia) de una pregunta ya se revisó."""
    __tablename__ = 'verificacion_evidencia'
    __table_args__ = (db.UniqueConstraint('censo_id', 'campo', name='uq_verificacion_censo_campo'),)
    id = db.Column(db.Integer, primary_key=True)
    censo_id = db.Column(db.Integer, nullable=False, index=True)
    campo = db.Column(db.String(80), nullable=False)
    verificada = db.Column(db.Boolean, nullable=False, default=True)
    actualizado = db.Column(db.DateTime, default=datetime.now)

class AccionPlan(db.Model):
    """Acción del plan de trabajo de un acompañamiento, ligada a una pregunta con respuesta «No» o «Parcialmente»."""
    __tablename__ = 'accion_plan'
    id = db.Column(db.Integer, primary_key=True)
    acompanamiento_id = db.Column(db.Integer, nullable=False, index=True)
    pregunta = db.Column(db.Integer, nullable=False)
    componente = db.Column(db.String(60), nullable=False)
    texto_pregunta = db.Column(db.Text, nullable=False)
    respuesta = db.Column(db.String(60))
    accion = db.Column(db.Text)
    responsable = db.Column(db.String(200))
    fecha_compromiso = db.Column(db.Date)
    estado = db.Column(db.String(30), nullable=False, default='Pendiente')
    actualizado = db.Column(db.DateTime, default=datetime.utcnow)

def _fecha_form(valor):
    try:
        return datetime.strptime((valor or '').strip(), '%Y-%m-%d').date()
    except ValueError:
        return None


def _entero_form(valor):
    try:
        return int((valor or '').strip())
    except ValueError:
        return None


def _enlace_form(valor):
    valor = (valor or '').strip()[:500]
    return valor if valor.startswith(('https://', 'http://')) else ''


def _leer_pdf(campo='archivo'):
    """Devuelve (bytes, nombre, error). Solo acepta PDF reales de hasta 10 MB."""
    archivo = request.files.get(campo)
    if not archivo or not archivo.filename:
        return None, None, None
    datos = archivo.read(PDF_MAX_BYTES + 1)
    if len(datos) > PDF_MAX_BYTES:
        return None, None, 'El archivo supera 10 MB.'
    if not datos.startswith(b'%PDF-'):
        return None, None, 'El archivo debe ser un PDF.'
    nombre = re.sub(r'[^A-Za-z0-9._-]+', '_', unicodedata.normalize('NFKD', archivo.filename)
                    .encode('ascii', 'ignore').decode())[-150:] or 'documento.pdf'
    if not nombre.lower().endswith('.pdf'):
        nombre += '.pdf'
    return datos, nombre, None


def _asignar_pdf(obj, datos, nombre):
    obj.archivo, obj.archivo_nombre = datos, nombre
    obj.archivo_tamano, obj.archivo_hash = len(datos), hashlib.sha256(datos).hexdigest()


def _enviar_pdf(obj):
    if not obj.archivo_nombre:
        abort(404)
    respuesta = send_file(BytesIO(obj.archivo), mimetype='application/pdf',
                          download_name=obj.archivo_nombre, as_attachment=False)
    respuesta.headers['Cache-Control'] = 'public, max-age=3600'
    return respuesta


def _anios(columna):
    return sorted({a for (a,) in db.session.query(columna).distinct() if a}, reverse=True)


@app.template_filter('tamano')
def tamano_legible(n):
    if not n:
        return ''
    return f'{n / 1024:.0f} KB' if n < 1024 * 1024 else f'{n / 1024 / 1024:.1f} MB'


@app.template_filter('fecha_larga')
def fecha_larga(valor):
    if not valor:
        return ''
    meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
             'septiembre', 'octubre', 'noviembre', 'diciembre']
    return f'{valor.day} de {meses[valor.month - 1]} de {valor.year}'


def _actas_publicadas():
    return (PublicacionCDA.query.filter_by(categoria='acta', publicado=True)
            .order_by(PublicacionCDA.anio.desc(), PublicacionCDA.numero.desc()))


def _convalidaciones_publicadas():
    return (ConvalidacionCDA.query.filter_by(publicado=True)
            .order_by(ConvalidacionCDA.fecha_convalidacion.desc(), ConvalidacionCDA.id.desc()))


# ---------- Páginas públicas ----------

@app.route('/transparencia')
def transparencia():
    ultima = [x for x in (
        db.session.query(db.func.max(PublicacionCDA.fecha_publicacion)).filter(PublicacionCDA.publicado.is_(True)).scalar(),
        db.session.query(db.func.max(ConvalidacionCDA.actualizado)).filter(ConvalidacionCDA.publicado.is_(True)).scalar(),
    ) if x]
    conteos = {
        'actas': _actas_publicadas().count(),
        'convalidaciones': _convalidaciones_publicadas().count(),
        'documentos': PublicacionCDA.query.filter(PublicacionCDA.categoria.in_([k for k in PUB_CATEGORIAS if k != 'acta']), PublicacionCDA.publicado.is_(True)).count(),
    }
    return render_template('transparencia.html', conteos=conteos, ultima=max(ultima) if ultima else None)


@app.route('/transparencia/actas')
def actas_publicas():
    consulta = _actas_publicadas()
    anio = _entero_form(request.args.get('anio'))
    tipo = request.args.get('tipo', '')
    texto = request.args.get('q', '').strip()[:80]
    if anio:
        consulta = consulta.filter(PublicacionCDA.anio == anio)
    if tipo in PUB_TIPOS_SESION:
        consulta = consulta.filter(PublicacionCDA.tipo_sesion == tipo)
    if texto:
        patron = f'%{texto}%'
        consulta = consulta.filter(db.or_(PublicacionCDA.resumen.ilike(patron), PublicacionCDA.palabras_clave.ilike(patron),
                                          PublicacionCDA.titulo.ilike(patron)))
    actas = consulta.all()
    convalidadas = {}
    for c in ConvalidacionCDA.query.filter(ConvalidacionCDA.publicado.is_(True), ConvalidacionCDA.acta_id.isnot(None)).all():
        convalidadas.setdefault(c.acta_id, []).append(c)
    return render_template('actas.html', actas=actas, anios=_anios(PublicacionCDA.anio), tipos=PUB_TIPOS_SESION,
                           filtro={'anio': anio, 'tipo': tipo, 'q': texto}, convalidadas=convalidadas)


def _convalidaciones_filtradas(args):
    """Convalidaciones publicadas con los filtros de la consulta pública (entidad o NIT, instrumento, año, RUSD)."""
    consulta = _convalidaciones_publicadas()
    instrumento = args.get('instrumento', '')
    estado = args.get('estado', '')
    anio = _entero_form(args.get('anio'))
    texto = args.get('q', '').strip()[:80]
    if instrumento in CONV_INSTRUMENTOS:
        consulta = consulta.filter(ConvalidacionCDA.instrumento == instrumento)
    if estado in CONV_ESTADOS_RUSD:
        consulta = consulta.filter(ConvalidacionCDA.estado_rusd == estado)
    if anio:
        consulta = consulta.filter(db.extract('year', ConvalidacionCDA.fecha_convalidacion) == anio)
    if texto:
        patron = f'%{texto}%'
        consulta = consulta.filter(db.or_(ConvalidacionCDA.entidad.ilike(patron), ConvalidacionCDA.nit.ilike(patron)))
    return consulta, {'instrumento': instrumento, 'estado': estado, 'anio': anio, 'q': texto}


def _corte_convalidaciones():
    """Fecha de la última actualización del registro público de convalidaciones."""
    fechas = [c.actualizado or c.creado for c in _convalidaciones_publicadas().all() if (c.actualizado or c.creado)]
    return (max(fechas) - timedelta(hours=5)) if fechas else None   # se guardan en UTC; se muestra en hora de Colombia


def _fecha_col(c):
    """Última actualización de una convalidación, en hora de Colombia (se guarda en UTC)."""
    f = c.actualizado or c.creado
    return (f - timedelta(hours=5)) if f else None


def _naturalezas_por_nit():
    """Pública o privada según la naturaleza jurídica declarada en el diagnóstico más reciente de cada NIT."""
    equivalencias = {'Pública': 'Pública', 'Privada': 'Privada', 'Privada con función pública': 'Privada'}
    mapa = {}
    for r in Censo.query.order_by(Censo.fecha.asc()).all():
        nit = ''
        try:
            nit = (json.loads(r.respuestas_json or '{}') or {}).get('nit_entidad') or ''
        except (ValueError, TypeError):
            pass
        if not nit and '| NIT:' in (r.nombre_entidad or ''):
            nit = r.nombre_entidad.split('| NIT:')[-1].strip()
        valor = equivalencias.get((r.naturaleza or '').strip())
        if nit_base(nit) and valor:
            mapa[nit_base(nit)] = valor
    return mapa


def _acuerdo_acta_conv(c):
    """Acuerdo o acta de convalidación: el registrado o, en su defecto, el acta de la sesión con su fecha."""
    if c.acuerdo_acta:
        return c.acuerdo_acta
    if not c.acta:
        return ''
    if c.acta.fecha:
        meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
                 'septiembre', 'octubre', 'noviembre', 'diciembre']
        return f'{c.acta.nombre_acta} ({c.acta.fecha.day} de {meses[c.acta.fecha.month - 1]})'
    return c.acta.nombre_acta


def _titulo_listado_conv(anio, corte, todos_los_anios):
    """Título del listado según el periodo, al estilo de los listados históricos de convalidaciones."""
    if not anio:
        rango = f'{min(todos_los_anios)}–{max(todos_los_anios)}' if len(todos_los_anios) > 1 else f'{todos_los_anios[0]}' if todos_los_anios else ''
        return f'Listado histórico de TRD y TVD convalidadas ({rango})' if rango else 'Listado histórico de TRD y TVD convalidadas'
    if anio == datetime.now().year and corte:
        return f'Listado de TRD y TVD convalidadas – Corte al {fecha_larga(corte)}'
    return f'Listado de TRD y TVD convalidadas – Cierre {anio}'


@app.route('/transparencia/convalidaciones')
def convalidaciones_publicas():
    """Listados de TRD y TVD convalidadas por periodo, para descargar en Excel (las tablas no se publican)."""
    todas = _convalidaciones_publicadas().all()
    por_anio = {}
    for c in todas:
        if c.fecha_convalidacion:
            por_anio.setdefault(c.fecha_convalidacion.year, []).append(c)
    anios = sorted(por_anio, reverse=True)
    periodo = _entero_form(request.args.get('anio'))
    listados = []
    if todas and len(anios) > 1 and not periodo:
        fechas = [f for f in (_fecha_col(c) for c in todas) if f]
        listados.append({'anio': None, 'periodo': f'{min(anios)}–{max(anios)}', 'n': len(todas), 'publicado': max(fechas) if fechas else None,
                         'titulo': _titulo_listado_conv(None, None, anios),
                         'descripcion': 'Consulte el registro histórico de las Tablas de Retención Documental (TRD) y Tablas de Valoración Documental (TVD) convalidadas por el Consejo Distrital de Archivos de Medellín en todos los periodos. Incluye el NIT y el nombre de la entidad, el tipo de tabla (TRD o TVD), si la entidad es pública o privada y el acuerdo o acta de convalidación.'})
    for a in anios:
        if periodo and a != periodo:
            continue
        fechas = [f for f in (_fecha_col(c) for c in por_anio[a]) if f]
        corte = max(fechas) if fechas else None
        actual = a == datetime.now().year
        listados.append({'anio': a, 'periodo': str(a), 'n': len(por_anio[a]), 'publicado': corte,
                         'titulo': _titulo_listado_conv(a, corte, anios),
                         'descripcion': (f'Consulte las Tablas de Retención Documental (TRD) y Tablas de Valoración Documental (TVD) convalidadas por el Consejo Distrital de Archivos de Medellín '
                                         + (f'en {a}. Listado actualizado hasta la última sesión registrada. ' if actual else f'durante {a}. ')
                                         + 'Incluye el NIT y el nombre de la entidad, el tipo de tabla (TRD o TVD), si la entidad es pública o privada y el acuerdo o acta de convalidación.')})
    return render_template('convalidaciones.html', listados=listados, anios=anios, periodo=periodo, total=len(todas))


@app.route('/transparencia/convalidaciones/listado.xlsx')
def convalidaciones_excel():
    """Listado de TRD y TVD convalidadas en Excel: NIT, entidad, TRD/TVD, pública o privada y acuerdo o acta."""
    from openpyxl.styles import Border, Side
    from openpyxl.worksheet.table import Table, TableStyleInfo
    consulta, filtro = _convalidaciones_filtradas(request.args)
    registros = sorted(consulta.all(), key=lambda c: (c.fecha_convalidacion, (c.entidad or '').lower(), c.id))
    hoy = datetime.now()
    fechas = [f for f in (_fecha_col(c) for c in registros) if f]
    corte = max(fechas) if fechas else (_corte_convalidaciones() or hoy)
    anios = sorted({c.fecha_convalidacion.year for c in _convalidaciones_publicadas().all() if c.fecha_convalidacion})
    naturalezas = _naturalezas_por_nit() if any(not c.naturaleza for c in registros) else {}
    wb = Workbook(); ws = wb.active; ws.title = 'TRD y TVD convalidadas'
    azul = '0B2D50'; gris = '56687A'
    cols = ['NIT', 'Entidad', 'TRD / TVD', 'Pública / Privada', 'Acuerdo / Acta']
    ultima_col = get_column_letter(len(cols) + 1)
    periodo = filtro['anio'] or (f'{anios[0]}–{anios[-1]}' if len(anios) > 1 else (anios[0] if anios else '—'))
    encabezado = [('Consejo Distrital de Archivos de Medellín', Font(name='Arial', size=11, bold=True, color=azul), 22),
                  (_titulo_listado_conv(filtro['anio'], corte, anios), Font(name='Arial', size=14, bold=True, color=azul), 26),
                  (f'Periodo de referencia: {periodo} · Corte al {fecha_larga(corte)} · Autor: Consejo Distrital de Archivos de Medellín'
                   f' · Generado el {hoy:%d/%m/%Y %H:%M}', Font(name='Arial', size=9, italic=True, color=gris), 30)]
    for fila, (texto, fuente, alto) in enumerate(encabezado, start=2):
        ws.merge_cells(f'C{fila}:{ultima_col}{fila}')
        cel = ws.cell(row=fila, column=3, value=texto)
        cel.font = fuente; cel.alignment = Alignment(vertical='center', wrap_text=True, indent=1)
        ws.row_dimensions[fila].height = alto
    # Logo de la Alcaldía de Medellín (archivo oficial, escalado sin deformarlo)
    ruta_logo = os.path.join(app.root_path, 'static', 'logo_alcaldia.png')
    if os.path.exists(ruta_logo):
        from openpyxl.drawing.image import Image as ImagenXL
        from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
        from openpyxl.drawing.xdr import XDRPositiveSize2D
        from openpyxl.utils.units import pixels_to_EMU
        try:
            logo = ImagenXL(ruta_logo)
        except ImportError:   # sin Pillow el listado se genera igual, sin logo
            logo = None
    if os.path.exists(ruta_logo) and logo is not None:
        alto_logo = 84
        logo.width, logo.height = round(logo.width * alto_logo / logo.height), alto_logo
        # Centrado en la columna B (unos 140 px de ancho) y en las tres filas del encabezado
        logo.anchor = OneCellAnchor(_from=AnchorMarker(col=1, colOff=pixels_to_EMU(10), row=1, rowOff=pixels_to_EMU(9)),
                                    ext=XDRPositiveSize2D(pixels_to_EMU(logo.width), pixels_to_EMU(logo.height)))
        ws.add_image(logo)
    fila0 = 6
    linea = Side(style='thin', color='C9D4E0'); caja = Border(left=linea, right=linea, top=linea, bottom=linea)
    for j, nombre in enumerate(cols, start=2):
        c = ws.cell(row=fila0, column=j, value=nombre)
        c.font = Font(name='Arial', size=10, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=azul)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = caja
    ws.row_dimensions[fila0].height = 30
    for i, c in enumerate(registros, start=1):
        r = fila0 + i
        valores = [c.nit, c.entidad, c.instrumento, c.naturaleza or naturalezas.get(nit_base(c.nit), ''), _acuerdo_acta_conv(c)]
        for j, v in enumerate(valores, start=2):
            cel = ws.cell(row=r, column=j, value=v)
            cel.font = Font(name='Arial', size=10); cel.border = caja
            cel.alignment = Alignment(horizontal='left' if j in (3, 6) else 'center', vertical='center', wrap_text=j in (3, 6))
    ultima = fila0 + len(registros)
    if registros:
        tabla = Table(displayName='Convalidaciones', ref=f'B{fila0}:{ultima_col}{ultima}')
        tabla.tableStyleInfo = TableStyleInfo(name='TableStyleLight1', showRowStripes=True)
        ws.add_table(tabla)
        trd = sum(1 for c in registros if c.instrumento == 'TRD'); tvd = len(registros) - trd
        total = f'Total de tablas convalidadas: {len(registros)} (TRD: {trd} · TVD: {tvd})'
    else:
        total = 'No hay TRD ni TVD convalidadas en este periodo.'
    ws.merge_cells(f'B{ultima + 1}:{ultima_col}{ultima + 1}')
    cel = ws.cell(row=ultima + 1, column=2, value=total)
    cel.font = Font(name='Arial', size=10, bold=True, color=azul)
    cel.fill = PatternFill('solid', fgColor='E8EEF5'); cel.alignment = Alignment(vertical='center')
    ws.row_dimensions[ultima + 1].height = 20
    for j, a in enumerate([2, 19, 54, 11, 17, 38], start=1):
        ws.column_dimensions[get_column_letter(j)].width = a
    ws.freeze_panes = f'A{fila0 + 1}'
    # Impresión: vertical, ajustada al ancho de la página
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f'{fila0}:{fila0}'
    ws.cell(row=ultima + 3, column=2, value='Fuente: registro de convalidaciones del Consejo Distrital de Archivos de Medellín. '
            'Las tablas no se publican en este listado; para consultarlas, diríjase a la entidad que las produjo.').font = Font(name='Arial', size=9, italic=True, color=gris)
    salida = io.BytesIO(); wb.save(salida); salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f"TRD_TVD_convalidadas_{filtro['anio'] or 'historico'}_corte_{corte:%Y-%m-%d}.xlsx",
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


def _documentos_de(categorias):
    docs = (PublicacionCDA.query.filter(PublicacionCDA.categoria.in_(categorias), PublicacionCDA.publicado.is_(True))
            .order_by(PublicacionCDA.fecha.desc().nullslast(), PublicacionCDA.id.desc()).all())
    return {k: [d for d in docs if d.categoria == k] for k in categorias}


@app.route('/transparencia/documentos')
def documentos_publicos():
    return render_template('documentos_cda.html', grupos=_documentos_de(['plan_accion', 'informe_semestral']),
                           categorias=PUB_CATEGORIAS, titulo='Planes e informes',
                           descripcion='Plan de acción del Consejo e informes semestrales remitidos al Archivo General de la Nación.')


@app.route('/transparencia/reglamento')
def reglamento_publico():
    return render_template('documentos_cda.html', grupos=_documentos_de(['reglamento']),
                           categorias=PUB_CATEGORIAS, titulo='Reglamento interno',
                           descripcion='Reglamento interno de funcionamiento del Consejo Distrital de Archivos de Medellín y actos de creación.')


@app.route('/transparencia/documento/<int:pub_id>')
def documento_publicacion(pub_id):
    pub = PublicacionCDA.query.get_or_404(pub_id)
    if (not pub.publicado or pub.categoria not in PUB_CATEGORIAS) and not session.get('admin_authenticated'):
        abort(404)
    return _enviar_pdf(pub)


@app.route('/transparencia/convalidaciones/<int:conv_id>/documento')
def documento_convalidacion(conv_id):
    # El concepto o certificado se archiva para uso interno: solo lo consulta la administración.
    conv = ConvalidacionCDA.query.get_or_404(conv_id)
    if not session.get('admin_authenticated'):
        abort(404)
    return _enviar_pdf(conv)


@app.route('/accesibilidad')
def accesibilidad():
    return render_template('politica.html', pagina='accesibilidad')


@app.route('/politica-de-tratamiento-de-datos')
def politica_datos():
    return render_template('politica.html', pagina='datos')


@app.route('/terminos-y-condiciones')
def terminos():
    return render_template('politica.html', pagina='terminos')


@app.route('/mapa-del-sitio')
def mapa_del_sitio():
    return render_template('mapa_sitio.html')


# ---------- Textos de normas por artículo ----------
import threading
import normas_texto

_ARTICULOS_CACHE = {}   # id del texto -> (actualizado, artículos)


def _procesar_texto_norma(texto_id):
    """Extrae el texto del archivo y lo divide por artículos. Corre aparte para no demorar la página."""
    with app.app_context():
        t = db.session.get(TextoNorma, texto_id)
        if t is None:
            return
        try:
            articulos = normas_texto.dividir_articulos(normas_texto.extraer_texto(t.archivo or b'', t.archivo_nombre or ''))
            if articulos:
                t.articulos_json = json.dumps(articulos, ensure_ascii=False)
                t.total_articulos, t.estado = len(articulos), 'listo'
                t.mensaje = None
            else:
                t.articulos_json, t.total_articulos, t.estado = None, 0, 'error'
                t.mensaje = ('No se encontraron artículos. Verifique que el PDF tenga texto seleccionable (no escaneado) '
                             'y que los artículos empiecen con «ARTÍCULO» o «Artículo» seguido del número.')
        except Exception as e:
            app.logger.exception('No se pudo procesar el texto de la norma %s', texto_id)
            t.estado, t.mensaje = 'error', f'No se pudo leer el archivo ({type(e).__name__}).'
        t.actualizado = datetime.now()
        db.session.commit()


def _articulos_de(texto):
    previo = _ARTICULOS_CACHE.get(texto.id)
    if previo and previo[0] == texto.actualizado:
        return previo[1]
    articulos = json.loads(db.session.query(TextoNorma.articulos_json).filter_by(id=texto.id).scalar() or '[]')
    _ARTICULOS_CACHE[texto.id] = (texto.actualizado, articulos)
    return articulos


_DOCS_ARTICULOS = {}   # id del texto -> (actualizado, documentos del buscador)


def _docs_articulos(t):
    """Artículos de una norma como documentos del buscador (se arman una vez por cada versión del texto)."""
    previo = _DOCS_ARTICULOS.get(t.id)
    if previo and previo[0] == t.actualizado:
        return previo[1]
    if normas_texto.es_guia(t.norma):
        # Guía técnica: cada sección es un resultado propio («3.2 · Función 6 de los Consejos Territoriales…»).
        corto = normas_texto.GUIAS.get(t.norma, t.norma)
        docs = [{'tipo': 'guia', 'pagina': t.norma, 'numero': a['numero'], 'orden': 1,
                 'titulo': f"{a['titulo']} · {corto}", 'texto': a['texto'], 'extra': f"guía {corto} {a['titulo']}",
                 'url': url_for('norma_articulo', texto_id=t.id, numero=a['numero']), 'pdf': t.fuente}
                for a in _articulos_de(t)]
        _DOCS_ARTICULOS[t.id] = (t.actualizado, docs)
        return docs
    docs = [{'tipo': 'articulo', 'pagina': t.norma, 'numero': a['numero'], 'orden': 0,
             'titulo': (f"{t.norma} · {a['titulo']}" if a['numero'] == 'texto' else
                        f"Artículo {a['numero']} · {t.norma}" + (f" · {a['titulo']}" if a['titulo'] else '')),
             'texto': a['texto'], 'extra': f"artículo {a['numero']} {a['titulo']}",
             'url': url_for('norma_articulo', texto_id=t.id, numero=a['numero']), 'externo': t.fuente}
            for a in _articulos_de(t)]
    _DOCS_ARTICULOS[t.id] = (t.actualizado, docs)
    return docs


def _textos_listos():
    return TextoNorma.query.filter_by(estado='listo').order_by(TextoNorma.norma).all()


# Descarga automática de los textos oficiales: la primera visita después de cada arranque revisa, en segundo
# plano, qué normas del catálogo (normas_texto.FUENTES_OFICIALES) no tienen texto o lo tienen hace más de
# 30 días, y los descarga de su fuente. Nadie tiene que cargar archivos.
TEXTOS_AUTOMATICOS = os.environ.get('TEXTOS_AUTOMATICOS', '1') != '0'
_DESCARGA = {'iniciada': False}
_DESCARGA_CANDADO = threading.Lock()


def _requiere_descarga(t, forzar=False):
    if t is None:
        return True
    edad = datetime.now() - (t.actualizado or datetime.now())
    if t.estado == 'procesando':
        return edad > timedelta(minutes=20)          # quedó a medias por un reinicio
    if forzar:
        return True
    if t.estado == 'error':
        return edad > timedelta(hours=6)
    return bool(t.origen) and edad > timedelta(days=30)   # los cargados a mano no se tocan


def _descargar_textos_oficiales(solo=None, forzar=False):
    """Descarga desde su fuente oficial el texto de las normas del catálogo y lo divide por artículos."""
    with app.app_context():
        for norma, fuentes in normas_texto.FUENTES_OFICIALES.items():
            if solo and norma != solo:
                continue
            try:
                t = TextoNorma.query.filter_by(norma=norma).first()
                if not _requiere_descarga(t, forzar):
                    continue
                web = next((x.get('web') for x in NORMATIVIDAD if x['titulo'] == norma), None)
                if t is not None and t.estado == 'listo' and t.origen_url:
                    # Se renueva desde la misma fuente del texto que ya está: si no responde, se conserva el texto,
                    # nunca se cambia por el de una fuente menos actualizada.
                    fuentes = [(t.origen or 'Fuente oficial', t.origen_url)]
                if t is None:
                    t = TextoNorma(norma=norma, fuente=web, estado='procesando', cargado=datetime.now(), actualizado=datetime.now())
                    db.session.add(t)
                elif t.estado != 'listo':
                    t.estado, t.actualizado = 'procesando', datetime.now()
                db.session.commit()
                encontrado, fallas = normas_texto.texto_desde_fuentes(fuentes, norma=norma)
                if encontrado:
                    articulos, nombre, url = encontrado
                    t.articulos_json = json.dumps(articulos, ensure_ascii=False)
                    t.total_articulos, t.estado, t.mensaje = len(articulos), 'listo', None
                    t.origen, t.origen_url, t.fuente = nombre, url, web or url
                    t.alcance = normas_texto.ALCANCES.get(norma)
                    t.archivo, t.archivo_nombre = None, None
                    t.cargado = t.actualizado = datetime.now()
                    app.logger.warning('Texto de %s descargado de %s: %s artículos', norma, nombre, len(articulos))
                elif t.estado == 'listo':
                    t.mensaje = ('No se pudo actualizar desde la fuente; se conserva el texto anterior. ' + ' · '.join(fallas))[:300]
                else:
                    t.estado, t.actualizado = 'error', datetime.now()
                    t.mensaje = ('No respondió ninguna fuente oficial. ' + ' · '.join(fallas))[:300]
                    app.logger.warning('No se pudo descargar el texto de %s: %s', norma, fallas)
                db.session.commit()
            except Exception:
                db.session.rollback()
                app.logger.exception('Descarga del texto de %s', norma)


def _cargar_textos_incluidos():
    """Carga en la base de datos los textos oficiales que vienen con el micrositio (datos/normas/*.json.gz), ya
    divididos por artículos. Así el buscador de artículos funciona desde el arranque, aunque las fuentes no
    respondan. No reemplaza un texto cargado a mano ni uno descargado después."""
    import glob
    import gzip
    try:
        if TextoNorma.query.filter(TextoNorma.norma.in_(normas_texto.RETIRADOS)).delete(synchronize_session=False):
            db.session.commit()
        for ruta in sorted(glob.glob(os.path.join(app.root_path, 'datos', 'normas', '*.json.gz'))):
            with gzip.open(ruta, 'rt', encoding='utf-8') as f:
                paquete = json.load(f)
            norma, fecha = paquete['norma'], datetime.fromisoformat(paquete['fecha'])
            filas = TextoNorma.query.filter_by(norma=norma).order_by(TextoNorma.id).all()
            for sobrante in filas[1:]:
                db.session.delete(sobrante)
            t = filas[0] if filas else None
            if t is not None and t.estado == 'listo' and (not t.origen or (t.actualizado and t.actualizado >= fecha)):
                continue
            if t is None:
                t = TextoNorma(norma=norma)
                db.session.add(t)
            t.articulos_json = json.dumps(paquete['articulos'], ensure_ascii=False)
            t.total_articulos, t.estado, t.mensaje = len(paquete['articulos']), 'listo', None
            t.origen, t.origen_url, t.alcance = paquete['origen'], paquete['url'], paquete.get('alcance')
            t.fuente = next((x.get('web') for x in NORMATIVIDAD if x['titulo'] == norma), None) or paquete['url']
            t.archivo, t.archivo_nombre = None, None
            t.cargado = t.actualizado = fecha
            app.logger.warning('Texto de %s cargado desde el micrositio: %s artículos', norma, len(paquete['articulos']))
        db.session.commit()
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudieron cargar los textos de normas incluidos')


@app.before_request
def _arrancar_descarga_textos():
    if _DESCARGA['iniciada'] or not TEXTOS_AUTOMATICOS:
        return
    with _DESCARGA_CANDADO:
        if _DESCARGA['iniciada']:
            return
        _DESCARGA['iniciada'] = True
    threading.Thread(target=_descargar_textos_oficiales, daemon=True).start()


@app.route('/admin/normas-buscador/descargar', methods=['POST'])
@admin_required
def admin_descargar_normas():
    norma = (request.form.get('norma') or '').strip()
    if norma and norma not in normas_texto.FUENTES_OFICIALES:
        abort(404)
    threading.Thread(target=_descargar_textos_oficiales, kwargs={'solo': norma or None, 'forzar': True}, daemon=True).start()
    flash(f'Se está descargando de la fuente oficial el texto de {norma}.' if norma
          else 'Se están descargando de sus fuentes oficiales los textos de las normas.', 'info')
    return redirect(url_for('admin_normas_buscador'))


@app.route('/admin/normas-buscador', methods=['GET', 'POST'])
@admin_required
def admin_normas_buscador():
    if request.method == 'POST':
        f = request.form
        norma = (f.get('norma_otra') or '').strip() if f.get('norma') == '__otra' else (f.get('norma') or '').strip()
        archivo = request.files.get('archivo')
        if not norma:
            flash('Indique la norma.', 'danger')
        elif not archivo or not archivo.filename:
            flash('Adjunte el PDF o el archivo .txt con el texto oficial de la norma.', 'danger')
        elif not archivo.filename.lower().endswith(('.pdf', '.txt')):
            flash('El archivo debe ser PDF o .txt.', 'danger')
        else:
            t = TextoNorma.query.filter_by(norma=norma[:200]).first() or TextoNorma(norma=norma[:200])
            t.fuente = _enlace_form(f.get('fuente')) or next((x.get('web') for x in NORMATIVIDAD if x['titulo'] == norma), None)
            t.archivo, t.archivo_nombre = archivo.read(), archivo.filename[:200]
            t.origen = t.origen_url = None
            t.estado, t.mensaje, t.total_articulos, t.articulos_json = 'procesando', None, 0, None
            t.cargado = t.actualizado = datetime.now()
            if not t.id:
                db.session.add(t)
            db.session.commit()
            threading.Thread(target=_procesar_texto_norma, args=(t.id,), daemon=True).start()
            flash(f'Se cargó el texto de {norma}. En unos segundos queda dividido por artículos.', 'success')
            return redirect(url_for('admin_normas_buscador'))
    textos = TextoNorma.query.order_by(TextoNorma.norma).all()
    por_norma = {t.norma: t for t in textos}
    catalogo = [(n, por_norma.get(n), f) for n, f in normas_texto.FUENTES_OFICIALES.items()]
    otros = [t for t in textos if t.norma not in normas_texto.FUENTES_OFICIALES]
    return render_template('admin_normas.html', catalogo=catalogo, otros=otros, normas=[x['titulo'] for x in NORMATIVIDAD],
                           procesando=any(t.estado == 'procesando' for t in textos))


@app.route('/admin/normas-buscador/<int:texto_id>/procesar', methods=['POST'])
@admin_required
def admin_reprocesar_norma(texto_id):
    t = TextoNorma.query.get_or_404(texto_id)
    t.estado, t.mensaje, t.actualizado = 'procesando', None, datetime.now()
    db.session.commit()
    threading.Thread(target=_procesar_texto_norma, args=(t.id,), daemon=True).start()
    flash(f'Se está procesando de nuevo el texto de {t.norma}.', 'info')
    return redirect(url_for('admin_normas_buscador'))


@app.route('/admin/normas-buscador/<int:texto_id>/eliminar', methods=['POST'])
@admin_required
def admin_eliminar_norma(texto_id):
    t = TextoNorma.query.get_or_404(texto_id)
    db.session.delete(t)
    db.session.commit()
    _ARTICULOS_CACHE.pop(texto_id, None)
    flash(f'Se retiró del buscador el texto de {t.norma}.', 'success')
    return redirect(url_for('admin_normas_buscador'))


@app.route('/normatividad/texto/<int:texto_id>')
def norma_articulos(texto_id):
    t = TextoNorma.query.filter_by(id=texto_id, estado='listo').first_or_404()
    articulos = _articulos_de(t)
    if len(articulos) == 1 and articulos[0]['numero'] == 'texto':      # circular: se abre directamente su texto
        return redirect(url_for('norma_articulo', texto_id=t.id, numero='texto'))
    return render_template('norma_articulos.html', t=t, articulos=articulos, guia=normas_texto.es_guia(t.norma),
                           guia_info=normas_texto.info_guia(t.norma))


def _bloques_texto(texto, guia=False):
    """Párrafos del texto para mostrarlo: las líneas «• …» seguidas forman una lista y, en las guías, las líneas
    cortas que terminan en «:» son subtítulos («Acciones propuestas:»)."""
    bloques = []
    for linea in (x.strip() for x in texto.split('\n')):
        if not linea:
            continue
        if linea.startswith('• '):
            if bloques and bloques[-1][0] == 'lista':
                bloques[-1][1].append(linea[2:])
            else:
                bloques.append(('lista', [linea[2:]]))
        elif guia and linea.endswith(':') and len(linea) < 120:
            bloques.append(('subtitulo', linea[:-1]))
        else:
            bloques.append(('parrafo', linea))
    return bloques


@app.route('/normatividad/texto/<int:texto_id>/ir')
def norma_ir(texto_id):
    """«Ir al artículo»: abre el artículo escrito («2.8.2.5.8», «art. 11», «11°») o vuelve al índice."""
    t = TextoNorma.query.filter_by(id=texto_id, estado='listo').first_or_404()
    escrito = (request.args.get('n') or '').strip()
    numero = normas_texto.numero_consultado(escrito) or normas_texto.numero_consultado('artículo ' + escrito)
    if numero and any(a['numero'] == numero for a in _articulos_de(t)):
        return redirect(url_for('norma_articulo', texto_id=t.id, numero=numero))
    if escrito:
        flash(f'{t.norma} no tiene un artículo «{escrito[:30]}» en el texto del micrositio.', 'warning')
    return redirect(url_for('norma_articulos', texto_id=t.id))


@app.route('/normatividad/texto/<int:texto_id>/articulo/<path:numero>')
def norma_articulo(texto_id, numero):
    t = TextoNorma.query.filter_by(id=texto_id, estado='listo').first_or_404()
    articulos = _articulos_de(t)
    i = next((k for k, a in enumerate(articulos) if a['numero'] == numero), None)
    if i is None:
        abort(404)
    guia = normas_texto.es_guia(t.norma)
    return render_template('norma_articulo.html', t=t, a=articulos[i], guia=guia, bloques=_bloques_texto(articulos[i]['texto'], guia),
                           guia_info=normas_texto.info_guia(t.norma),
                           anterior=articulos[i - 1] if i > 0 else None,
                           siguiente=articulos[i + 1] if i + 1 < len(articulos) else None)


@app.route('/en')
@app.route('/en/<path:resto>')
def en_direccion_retirada(resto=''):
    """La versión en inglés se retiró; sus direcciones llevan a la portada."""
    return redirect(url_for('index'), code=301)


# ---------- Buscador del micrositio ----------
# Páginas públicas cuyo contenido se indexa por secciones (actas, documentos, normas y convalidaciones
# se buscan directamente en sus datos).
PAGINAS_BUSCABLES = [
    ('index', 'Consejo Distrital de Archivos'), ('acceso_entidad', 'Diagnóstico · Acceso de las entidades'),
    ('censo', 'Diagnóstico Territorial Archivístico'), ('guia_diagnostico', 'Guía del diagnóstico'),
    ('servicios_en_linea', 'Servicios en línea'), ('patrimonio_documental', 'Patrimonio documental'),
    ('archivos_ddhh', 'Archivos de derechos humanos'), ('ayuda', 'Ayuda y preguntas frecuentes'),
    ('transparencia', 'Transparencia y acceso a la información'), ('convalidaciones_publicas', 'Listado de TRD y TVD convalidadas'),
    ('politica_datos', 'Política de tratamiento de datos'), ('terminos', 'Términos y condiciones'),
    ('accesibilidad', 'Declaración de accesibilidad'),
]
BUSQUEDA_TIPOS = {'articulo': ('Artículos de normas', 'bi-paragraph', 0), 'guia': ('Guías técnicas', 'bi-book', 1),
                  'pagina': ('Páginas', 'bi-file-earmark-text', 1), 'norma': ('Normatividad', 'bi-journal-text', 2),
                  'acta': ('Actas del Consejo', 'bi-journal-check', 3), 'documento': ('Planes, informes y reglamento', 'bi-folder2-open', 4),
                  'convalidacion': ('TRD y TVD convalidadas', 'bi-patch-check', 5)}
_INDICE_PAGINAS = {'creado': 0, 'docs': []}


def _indice_paginas():
    """Secciones de las páginas públicas, armadas con su HTML y guardadas diez minutos."""
    import time
    if _INDICE_PAGINAS['docs'] and time.time() - _INDICE_PAGINAS['creado'] < 600:
        return _INDICE_PAGINAS['docs']
    docs = []
    for endpoint, nombre in PAGINAS_BUSCABLES:
        vista = app.view_functions.get(endpoint)
        if vista is None:
            continue
        try:
            ruta = url_for(endpoint)
            with app.test_request_context(ruta):
                html = vista()
        except Exception:
            app.logger.exception('Buscador: no se pudo leer la página %s', endpoint)
            continue
        if isinstance(html, str):
            docs.extend(buscador.secciones_de_pagina(html, nombre, ruta))
    _INDICE_PAGINAS.update(creado=time.time(), docs=docs)
    return docs


def _documentos_buscables():
    docs = list(_indice_paginas())
    for norma in NORMATIVIDAD:
        docs.append({'tipo': 'norma', 'pagina': 'Normatividad', 'titulo': norma['titulo'], 'texto': norma.get('descripcion', ''),
                     'extra': f"{norma.get('categoria', '')} {norma.get('estado', '')}",
                     'url': url_for('normatividad') + f"#nivel-{norma.get('nivel', 1)}", 'externo': norma.get('web')})
    for a in _actas_publicadas().all():
        docs.append({'tipo': 'acta', 'pagina': 'Actas del Consejo', 'titulo': a.nombre_acta,
                     'texto': a.resumen or '', 'extra': f"{a.titulo or ''} {a.palabras_clave or ''} sesión {a.tipo_sesion or ''} {a.anio or ''}",
                     'url': url_for('actas_publicas', anio=a.anio) + f'#acta-{a.id}',
                     'pdf': url_for('documento_publicacion', pub_id=a.id) if a.archivo_nombre else None})
    rutas_doc = {'reglamento': 'reglamento_publico'}
    for d in (PublicacionCDA.query.filter(PublicacionCDA.categoria.in_([k for k in PUB_CATEGORIAS if k != 'acta']),
                                          PublicacionCDA.publicado.is_(True)).all()):
        docs.append({'tipo': 'documento', 'pagina': PUB_CATEGORIAS[d.categoria]['nombre'], 'titulo': d.titulo,
                     'texto': d.resumen or '', 'extra': f"{d.palabras_clave or ''} {d.anio or ''}",
                     'url': url_for(rutas_doc.get(d.categoria, 'documentos_publicos')) + f'#doc-{d.id}',
                     'pdf': url_for('documento_publicacion', pub_id=d.id) if d.archivo_nombre else None})
    for c in _convalidaciones_publicadas().all():
        fecha = c.fecha_convalidacion.strftime('%d/%m/%Y') if c.fecha_convalidacion else ''
        docs.append({'tipo': 'convalidacion', 'pagina': 'Listado de TRD y TVD convalidadas', 'titulo': f'{c.entidad} · {c.instrumento}',
                     'texto': f"{c.instrumento} convalidada el {fecha}. NIT {c.nit or ''}. {_acuerdo_acta_conv(c) or ''}".strip(),
                     'extra': 'tabla de retención documental' if c.instrumento == 'TRD' else 'tabla de valoración documental',
                     'url': url_for('convalidaciones_publicas'),
                     'excel': url_for('convalidaciones_excel', q=c.nit) if c.nit else None})
    for t in _textos_listos():
        docs.extend(_docs_articulos(t))
    for d in docs:
        d['orden'] = BUSQUEDA_TIPOS[d['tipo']][2]
    return docs


@app.route('/buscar')
def buscar():
    consulta = ' '.join((request.args.get('q') or '').split())[:80]
    tipo = request.args.get('tipo', '')
    documentos = _documentos_buscables() if consulta else []
    resultados, terminos, parcial = buscador.buscar(documentos, consulta) if consulta else ([], [], False)
    # La consulta puede nombrar una norma («Ley 594», «Decreto 1080 de 2015», «ley general de archivos»), un
    # artículo («artículo 2.8.2.5.8», «art. 11») o los dos («art. 11 ley 594»).
    numero = normas_texto.numero_consultado(consulta)
    ref = normas_texto.norma_consultada(consulta) if consulta else None
    textos = {t.norma: t for t in TextoNorma.query.all()} if consulta else {}
    destacadas = []
    if ref:
        for n in NORMATIVIDAD:
            if normas_texto.coincide_norma(n['titulo'], ref):
                destacadas.append(_norma_destacada(n['titulo'], textos.get(n['titulo']), n))
        for nombre, t in textos.items():     # textos cargados de normas que no están en la página de Normatividad
            if t.estado == 'listo' and nombre not in {d['titulo'] for d in destacadas} and normas_texto.coincide_norma(nombre, ref):
                destacadas.append(_norma_destacada(nombre, t, {}))
    exactos, compilados = [], []
    if numero:
        exactos = [d for d in documentos if d['tipo'] == 'articulo' and d['numero'] == numero
                   and (not ref or normas_texto.coincide_norma(d['pagina'], ref))]
    derogados = normas_texto.acuerdos_derogados(ref) if ref and not destacadas else []
    vigente = None
    if derogados:
        # Acuerdo del AGN que ya no rige: se muestra el Acuerdo Único que lo reemplazó.
        destacadas.append(_norma_destacada('Acuerdo No. 001 de 2024', textos.get('Acuerdo No. 001 de 2024'),
                                           next((n for n in NORMATIVIDAD if n['titulo'] == 'Acuerdo No. 001 de 2024'), {})))
        t_vigente = textos.get('Acuerdo No. 001 de 2024')
        vigente = url_for('norma_articulo', texto_id=t_vigente.id, numero='10.1') if t_vigente and t_vigente.estado == 'listo' else None
    incorporada = normas_texto.norma_incorporada(ref) if ref and not destacadas else None
    if incorporada:
        # Norma modificatoria ya incorporada (Decreto 2358 de 2019 → Decreto 1080 de 2015).
        destino = incorporada[0]
        destacadas.append(_norma_destacada(destino, textos.get(destino), next((n for n in NORMATIVIDAD if n['titulo'] == destino), {})))
        derogados = [incorporada[1]]
    if ref and not destacadas:
        # Norma que no está en el micrositio, pero cuyos artículos quedaron compilados en un decreto único
        # («artículo 8 del Decreto 2609 de 2012» → artículo 2.8.2.5.8 del Decreto 1080 de 2015).
        compilados = [d for d in documentos if d['tipo'] == 'articulo' and normas_texto.compilado_en(d['texto'], ref, numero)]
        exactos = exactos or (compilados if numero else [])
    if exactos:
        pista = [w for w in buscador.terminos_de(consulta) if w not in buscador.GENERICOS and not numero.startswith(w)
                 and not w.startswith(buscador.normalizar(numero))]
        primeros = []
        for d in exactos:
            r = dict(d)
            r['puntos'] = 1000 + sum(10 for w in pista if w in buscador.normalizar(d['pagina']))
            r['fragmento'] = buscador.fragmento(d['texto'], [])
            r['compilado'] = d in compilados
            primeros.append(r)
        primeros.sort(key=lambda r: -r['puntos'])
        if len(primeros) <= 3:
            # Respuesta directa: el texto del artículo buscado se muestra completo, con sus fuentes oficiales.
            for r in primeros:
                r['completo'], r['recortado'] = _parrafos_respuesta(r['texto'])
                r['fuentes'] = _fuentes_de_norma(r['pagina'])
        vistos = {r['url'] for r in primeros}
        # Las secciones de guías solo acompañan al artículo si lo citan con su número («artículo 2.8.2.1.9»).
        cita = re.compile(r'(?<![\d.])' + re.escape(numero) + r'(?![\d])') if '.' in numero else None
        resultados = primeros + [r for r in resultados if r['url'] not in vistos and r['tipo'] != 'articulo'
                                 and (r['tipo'] != 'guia' or (cita and cita.search(r['texto'])))]
        exactos = primeros
    elif compilados:
        vistos = {d['url'] for d in compilados}
        resultados = [dict(d, fragmento=buscador.fragmento(d['texto'], terminos), compilado=True) for d in compilados] \
            + [r for r in resultados if r['url'] not in vistos]
    if destacadas:
        nombres = {d['titulo'] for d in destacadas}
        resultados = [r for r in resultados if not (r['tipo'] == 'norma' and r['titulo'] in nombres)]
        if not numero:
            # «Ley 594» sola: la tarjeta de la norma basta (su índice tiene todos los artículos). «Ley 594 tablas de
            # retención»: primero los artículos de esa norma que tratan el tema.
            de_la_norma = lambda d: d['tipo'] == 'articulo' and normas_texto.coincide_norma(d['pagina'], ref)
            tema = ' '.join(w for w in buscador.terminos_de(ref['resto']) if w not in buscador.GENERICOS)
            internos = buscador.buscar([d for d in documentos if de_la_norma(d)], tema)[0] if tema else []
            # De las demás normas, solo los artículos que la citan («…de que trata la Ley 594 de 2000»).
            resultados = internos + [r for r in resultados if not de_la_norma(r) and
                                     (r['tipo'] != 'articulo' or normas_texto.menciona_norma(r['texto'], ref))]
    parecidos = _articulos_parecidos(documentos, numero, ref, exactos) if numero and '.' in numero else []
    conteo = {}
    for r in resultados:
        conteo[r['tipo']] = conteo.get(r['tipo'], 0) + 1
    visibles = [r for r in resultados if r['tipo'] == tipo] if tipo in BUSQUEDA_TIPOS else resultados
    return render_template('buscar.html', consulta=consulta, resultados=visibles, total=len(resultados), conteo=conteo,
                           tipos=BUSQUEDA_TIPOS, tipo=tipo if tipo in BUSQUEDA_TIPOS else '', parcial=parcial and not exactos,
                           corta=bool(consulta) and not terminos and not ref, numero=numero, exactos=bool(exactos),
                           ref=ref, nombre_ref=normas_texto.nombre_norma(ref) if ref else '', destacadas=destacadas,
                           art_ref='el' if ref and ref['tipo'] in ('decreto', 'acuerdo') else 'la',
                           compilados=bool(compilados), repositorios=normas_texto.REPOSITORIOS, derogados=derogados, vigente=vigente,
                           hay_textos=sum(1 for t in textos.values() if t.estado == 'listo'),
                           preparando=any(t.estado == 'procesando' for t in textos.values()),
                           parecidos=parecidos, es_admin=bool(session.get('admin_authenticated')))


def _articulos_parecidos(documentos, numero, ref, exactos):
    """Artículos cuyo número tiene las mismas cifras en otro orden («2.8.2.9.5» y «2.8.9.2.5»): es fácil
    confundirlos, y así se ofrece el otro por si era el que se buscaba."""
    partes = numero.split('.')
    variantes = set()
    for i in range(len(partes)):
        for j in range(i + 1, len(partes)):
            otra = partes[:]
            otra[i], otra[j] = otra[j], otra[i]
            variantes.add('.'.join(otra))
    variantes.discard(numero)
    normas = {d['pagina'] for d in exactos}
    salida = []
    for d in documentos:
        if d['tipo'] == 'articulo' and d['numero'] in variantes and (not normas or d['pagina'] in normas) \
                and (not ref or normas_texto.coincide_norma(d['pagina'], ref)):
            titulo = d['titulo'].split(' · ', 2)[2] if d['titulo'].count(' · ') >= 2 else ''
            salida.append({'numero': d['numero'], 'norma': d['pagina'], 'titulo': titulo, 'url': d['url']})
    return salida[:3]


def _parrafos_respuesta(texto, limite=2200):
    """Párrafos del artículo para la respuesta directa del buscador; los muy largos se recortan."""
    parrafos, total = [], 0
    for p in (x.strip() for x in texto.split('\n')):
        if not p:
            continue
        if parrafos and total + len(p) > limite:
            return parrafos, True
        parrafos.append(p)
        total += len(p)
    return parrafos, False


def _fuentes_de_norma(norma):
    """Páginas oficiales donde se puede leer la norma (una por entidad, sin los PDF)."""
    salida, vistos = [], set()
    for nombre, url in normas_texto.FUENTES_OFICIALES.get(norma, []):
        if nombre in vistos or '?pdf' in url or url.lower().endswith('.pdf'):
            continue
        vistos.add(nombre)
        salida.append(('Ver en el ' + nombre if nombre.startswith('Archivo') else 'Ver en ' + nombre, url))
    return salida


def _norma_destacada(titulo, t, n):
    listo = t is not None and t.estado == 'listo'
    return {'titulo': titulo, 'descripcion': n.get('descripcion', ''), 'categoria': n.get('categoria', ''), 'estado': n.get('estado', ''),
            'web': n.get('web') or (t.fuente if t else None), 'pdf': n.get('pdf'),
            'id': t.id if listo else None, 'total': t.total_articulos if listo else 0,
            'preparando': t is not None and t.estado == 'procesando', 'alcance': t.alcance if listo else None,
            'unico': normas_texto.es_documento_unico(titulo)}


# ---------- Administración ----------

def _formulario_publicacion(pub):
    f = request.form
    categoria = f.get('categoria', 'acta')
    if categoria not in PUB_CATEGORIAS:
        return 'Seleccione una categoría válida.'
    pub.categoria = categoria
    pub.anio = _entero_form(f.get('anio'))
    pub.fecha = _fecha_form(f.get('fecha'))
    pub.resumen = f.get('resumen', '').strip()[:4000]
    pub.palabras_clave = f.get('palabras_clave', '').strip()[:250]
    pub.enlace = _enlace_form(f.get('enlace'))
    pub.publicado = f.get('publicado') == '1'
    if categoria == 'acta':
        pub.numero = _entero_form(f.get('numero'))
        pub.tipo_sesion = f.get('tipo_sesion') if f.get('tipo_sesion') in PUB_TIPOS_SESION else None
        pub.modalidad = f.get('modalidad') if f.get('modalidad') in PUB_MODALIDADES else None
        if not (pub.numero and pub.anio and pub.fecha and pub.tipo_sesion):
            return 'Para un acta indique número, año, fecha de la sesión y tipo de sesión.'
        duplicada = PublicacionCDA.query.filter(PublicacionCDA.categoria == 'acta', PublicacionCDA.numero == pub.numero,
                                                PublicacionCDA.anio == pub.anio, PublicacionCDA.id != (pub.id or 0)).first()
        if duplicada:
            return f'Ya existe el {duplicada.nombre_acta}.'
        pub.titulo = f'Acta N.º {pub.numero:02d} de {pub.anio} · Sesión {pub.tipo_sesion.lower()}'
    else:
        pub.numero = pub.tipo_sesion = pub.modalidad = None
        pub.titulo = f.get('titulo', '').strip()[:250]
        if not pub.titulo:
            return 'Escriba el título del documento.'
    datos, nombre, error = _leer_pdf()
    if error:
        return error
    if datos:
        _asignar_pdf(pub, datos, nombre)
    if not pub.archivo_nombre and not pub.enlace:
        return 'Adjunte el PDF o indique un enlace al documento.'
    if pub.publicado and not pub.fecha_publicacion:
        pub.fecha_publicacion = datetime.utcnow()
    pub.actualizado = datetime.utcnow()
    return None


@app.route('/admin/transparencia', methods=['GET', 'POST'])
@admin_required
def admin_publicaciones():
    pub = None
    if request.method == 'POST':
        pub_id = _entero_form(request.form.get('id'))
        pub = db.session.get(PublicacionCDA, pub_id) if pub_id else PublicacionCDA()
        if pub is None:
            abort(404)
        error = _formulario_publicacion(pub)
        if error:
            flash(error, 'danger')
        else:
            if not pub.id:
                db.session.add(pub)
            db.session.commit()
            flash(f'«{pub.titulo}» guardado{" y publicado" if pub.publicado else " sin publicar"}.', 'success')
            return redirect(url_for('admin_publicaciones'))
    elif request.args.get('editar'):
        pub = db.session.get(PublicacionCDA, _entero_form(request.args.get('editar')) or 0)
    items = PublicacionCDA.query.order_by(PublicacionCDA.categoria, PublicacionCDA.anio.desc().nullslast(),
                                          PublicacionCDA.numero.desc().nullslast(), PublicacionCDA.id.desc()).all()
    return render_template('admin_transparencia.html', items=items, pub=pub, categorias=PUB_CATEGORIAS,
                           tipos=PUB_TIPOS_SESION, modalidades=PUB_MODALIDADES, hoy=datetime.utcnow().date())


@app.route('/admin/transparencia/<int:pub_id>/eliminar', methods=['POST'])
@admin_required
def admin_eliminar_publicacion(pub_id):
    pub = PublicacionCDA.query.get_or_404(pub_id)
    if ConvalidacionCDA.query.filter_by(acta_id=pub.id).count():
        flash('No se puede eliminar: hay convalidaciones asociadas a esta acta. Despublíquela si es necesario.', 'danger')
    else:
        db.session.delete(pub)
        db.session.commit()
        flash('Documento eliminado.', 'success')
    return redirect(url_for('admin_publicaciones'))


def _formulario_convalidacion(conv):
    f = request.form
    conv.entidad = f.get('entidad', '').strip()[:250]
    conv.nit = f.get('nit', '').strip()[:30]
    conv.naturaleza = f.get('naturaleza') if f.get('naturaleza') in CONV_NATURALEZAS else None
    conv.instrumento = f.get('instrumento') if f.get('instrumento') in CONV_INSTRUMENTOS else None
    conv.tramite = f.get('tramite') if f.get('tramite') in CONV_TRAMITES else None
    conv.version = f.get('version', '').strip()[:40]
    conv.fecha_aprobacion_comite = _fecha_form(f.get('fecha_aprobacion_comite'))
    conv.fecha_convalidacion = _fecha_form(f.get('fecha_convalidacion'))
    acta_id = _entero_form(f.get('acta_id'))
    conv.acta_id = acta_id if acta_id and db.session.get(PublicacionCDA, acta_id) else None
    conv.acuerdo_acta = ' '.join(f.get('acuerdo_acta', '').split())[:150] or None
    conv.numero_concepto = f.get('numero_concepto', '').strip()[:60]
    conv.radicado = f.get('radicado', '').strip().upper()[:40]
    conv.estado_rusd = f.get('estado_rusd') if f.get('estado_rusd') in CONV_ESTADOS_RUSD else CONV_ESTADOS_RUSD[0]
    conv.fecha_rusd = _fecha_form(f.get('fecha_rusd'))
    conv.observaciones = f.get('observaciones', '').strip()[:2000]
    conv.enlace = _enlace_form(f.get('enlace'))
    conv.publicado = f.get('publicado') == '1'
    if not (conv.entidad and conv.nit and conv.instrumento and conv.fecha_convalidacion):
        return 'Indique entidad, NIT, instrumento y fecha de convalidación.'
    if not conv.naturaleza:
        return 'Indique si la entidad es pública o privada.'
    if not 6 <= len(nit_base(conv.nit)) <= 10:
        return 'Ingrese un NIT válido, por ejemplo 890905211-1.'
    datos, nombre, error = _leer_pdf()
    if error:
        return error
    if datos:
        _asignar_pdf(conv, datos, nombre)
    conv.actualizado = datetime.utcnow()
    return None


@app.route('/admin/convalidaciones', methods=['GET', 'POST'])
@admin_required
def admin_convalidaciones():
    conv = None
    if request.method == 'POST':
        conv_id = _entero_form(request.form.get('id'))
        conv = db.session.get(ConvalidacionCDA, conv_id) if conv_id else ConvalidacionCDA()
        if conv is None:
            abort(404)
        error = _formulario_convalidacion(conv)
        if error:
            flash(error, 'danger')
        else:
            if not conv.id:
                db.session.add(conv)
            db.session.commit()
            flash(f'Convalidación de {conv.instrumento} de {conv.entidad} guardada.', 'success')
            return redirect(url_for('admin_convalidaciones'))
    elif request.args.get('editar'):
        conv = db.session.get(ConvalidacionCDA, _entero_form(request.args.get('editar')) or 0)
    elif request.args.get('radicado'):
        # Precarga desde una solicitud de evaluación de instrumentos (CDA-EV-…).
        s = SolicitudSistema.query.filter_by(radicado=request.args.get('radicado', '').strip().upper()).first()
        if s:
            conv = ConvalidacionCDA(entidad=s.entidad, nit=s.nit, radicado=s.radicado,
                                    naturaleza=_naturalezas_por_nit().get(nit_base(s.nit)),
                                    instrumento='TVD' if 'TVD' in (s.tema or '') else 'TRD',
                                    tramite='Actualización' if 'actualización' in (s.tema or '').lower() else 'Primera vez',
                                    publicado=True)
    items = ConvalidacionCDA.query.order_by(ConvalidacionCDA.fecha_convalidacion.desc(), ConvalidacionCDA.id.desc()).all()
    actas = PublicacionCDA.query.filter_by(categoria='acta').order_by(PublicacionCDA.anio.desc(), PublicacionCDA.numero.desc()).all()
    return render_template('admin_convalidaciones.html', items=items, conv=conv, actas=actas,
                           instrumentos=CONV_INSTRUMENTOS, tramites=CONV_TRAMITES, estados=CONV_ESTADOS_RUSD,
                           naturalezas=CONV_NATURALEZAS)


@app.route('/admin/convalidaciones/<int:conv_id>/eliminar', methods=['POST'])
@admin_required
def admin_eliminar_convalidacion(conv_id):
    db.session.delete(ConvalidacionCDA.query.get_or_404(conv_id))
    db.session.commit()
    flash('Registro de convalidación eliminado.', 'success')
    return redirect(url_for('admin_convalidaciones'))


# ---------------------------------------------------------------------------
# Acompañamiento a entidades priorizadas
# ---------------------------------------------------------------------------
NOMBRE_COMPONENTE = {**dict(SDA_COMPONENTES_ANTERIOR), **dict(SDA_COMPONENTES)}
# Los acompañamientos iniciados con los formularios anteriores guardaron los componentes como números
# («1,3») en el orden de esos formularios; los nuevos guardan las claves («documental,ddhh_bic»).
NUM_COMPONENTE = {str(i): clave for i, (clave, _) in enumerate(SDA_COMPONENTES_ANTERIOR, start=1)}


@app.template_filter('componentes_acomp')
def componentes_acompanamiento(valor):
    """Nombres de los componentes de un acompañamiento: claves separadas por comas o, en los
    acompañamientos iniciados con los formularios anteriores, números de componente (\"1,3\")."""
    nombres = []
    for parte in (valor or '').split(','):
        parte = parte.strip()
        clave = NUM_COMPONENTE.get(parte, parte)
        if clave in NOMBRE_COMPONENTE:
            nombres.append(NOMBRE_COMPONENTE[clave])
    return ', '.join(nombres) or (valor or '')


def _diagnosticos_vigentes():
    """Diagnóstico más reciente de cada entidad (clave -> registro)."""
    vigentes = {}
    for r in Censo.query.order_by(Censo.fecha.desc(), Censo.id.desc()).all():
        vigentes.setdefault(_ficha_clave(r), r)
    return vigentes


def _acompanamientos_por_entidad():
    """Acompañamientos de cada entidad, el más reciente primero (clave -> lista)."""
    por_clave = {}
    for a in AcompanamientoEntidad.query.order_by(AcompanamientoEntidad.fecha_inicio.desc(), AcompanamientoEntidad.id.desc()).all():
        por_clave.setdefault(a.entidad_clave, []).append(a)
    return por_clave


# Instrumentos archivísticos para la matriz de priorización (cuestionario vigente).
# Cada instrumento devuelve (texto, categoría): ok, parcial, falta o na (no aplica / sin dato).
INSTRUMENTOS_MATRIZ = [
    ('politica', 'Política de gestión documental'),
    ('dia', 'Diagnóstico Integral de Archivos (DIA)'),
    ('pgd', 'Programa de Gestión Documental (PGD)'),
    ('pinar', 'Plan Institucional de Archivos (PINAR)'),
    ('trd', 'Tablas de Retención Documental (TRD)'),
    ('tvd', 'Tablas de Valoración Documental (TVD)'),
    ('inventarios', 'Inventarios documentales (FUID)'),
    ('sic', 'Sistema Integrado de Conservación (SIC)'),
]


def _estado_instrumentos(respuestas):
    """Estado de cada instrumento según las preguntas 11, 13, 16, 18, 20, 22, 23 y 40 del cuestionario vigente."""
    g = lambda c: (respuestas.get(c) or '').strip() if isinstance(respuestas.get(c), str) else ''
    def simple(campo, si, parcial, no):
        v = g(campo)
        if v == 'si': return (si, 'ok')
        if v == 'parcial': return (parcial, 'parcial')
        if v == 'no': return (no, 'falta')
        if v == 'na': return ('No aplica', 'na')
        return ('Sin dato', 'na')
    etapa_trd = _etapa_trd(respuestas)
    trd = {'cuenta': ('Cuenta con TRD', 'ok'), 'convalidada': ('Convalidada', 'ok'), 'aprobada': ('Aprobada', 'parcial'),
           'elaboracion': ('En elaboración', 'parcial'), 'sin': ('No cuenta', 'falta')}.get(etapa_trd, ('Sin dato', 'na'))
    sic_planes = _sda_lista(respuestas.get('p18_planes'))
    estado = {
        'politica': simple('p13', 'Aprobada y vigente', g('p13_estado') or 'Parcialmente', 'No cuenta'),
        'dia': (('En proceso de actualización', 'parcial') if g('p11') == 'act' else
                simple('p11', 'Actualizado', 'En proceso de elaboración', 'No dispone')),
        'pgd': simple('p16', 'Aprobado y vigente', g('p16_estado') or 'Parcialmente', 'No cuenta'),
        'pinar': simple('p20', 'Elaborado, aprobado y en ejecución', 'Parcialmente', g('p20_estado') or 'No cuenta'),
        'trd': trd,
        'tvd': simple('p23', 'Cuenta con TVD', g('p23_estado') or 'Parcialmente', 'No cuenta'),
        'inventarios': simple('p40', 'Los aplica', g('p40_situacion') or 'Parcialmente', 'No los aplica'),
        'sic': simple('p18', 'Aprobado e implementado',
                      ('Solo ' + ' y '.join(sic_planes)) if sic_planes else (g('p18_estado') or 'Parcialmente'),
                      g('p18_estado') or 'No cuenta'),
    }
    pendientes = sum(1 for _, cat in estado.values() if cat in ('falta', 'parcial'))
    return estado, pendientes


def _estado_acompanamiento(lista):
    if not lista:
        return 'Sin iniciar'
    return 'En curso' if any(a.estado == 'En curso' for a in lista) else 'Cerrado'


def _tipo_acompanamiento(componentes):
    """Integral si 3 o más componentes están en nivel bajo; puntual en los demás casos."""
    en_bajo = sum(1 for v in componentes.values() if v is not None and v * 100 <= UMBRAL_BAJO)
    return 'Integral' if en_bajo >= 3 else 'Puntual'


def _componentes_mas_debiles(componentes):
    """Claves de los componentes con el menor porcentaje (varias si empatan)."""
    validos = [(clave, v) for clave, _ in SDA_COMPONENTES for v in [componentes.get(clave)] if v is not None]
    if not validos:
        return []
    minimo = min(v for _, v in validos)
    return [c for c, v in validos if abs(v - minimo) < 1e-9]


def _indicadores_acompanamiento():
    """Atención prioritaria y mejora, con el diagnóstico vigente de cada entidad."""
    vigentes = _diagnosticos_vigentes()
    por_clave = _acompanamientos_por_entidad()
    prioritarias = [(k, r) for k, r in vigentes.items() if (r.ima or 0) <= UMBRAL_BAJO]
    atendidas = [k for k, r in prioritarias if any(a.censo_id == r.id or (a.fecha_inicio and r.fecha and a.fecha_inicio >= r.fecha.date()) for a in por_clave.get(k, []))]
    mejoras = []
    for k, lista in por_clave.items():
        cerrado = next((a for a in lista if a.estado == 'Cerrado' and a.fecha_cierre), None)
        actual = vigentes.get(k)
        if cerrado and actual and actual.id != cerrado.censo_id and actual.fecha and actual.fecha.date() >= cerrado.fecha_cierre:
            mejoras.append(round((actual.ima or 0) - (cerrado.nivel_inicial or 0), 1))
    return {
        'prioritarias': len(prioritarias), 'atendidas': len(atendidas),
        'porcentaje': round(len(atendidas) / len(prioritarias) * 100, 1) if prioritarias else None,
        'en_curso': sum(1 for l in por_clave.values() if _estado_acompanamiento(l) == 'En curso'),
        'cerrados': sum(1 for l in por_clave.values() for a in l if a.estado == 'Cerrado'),
        'medidas': len(mejoras), 'mejora_promedio': round(sum(mejoras) / len(mejoras), 1) if mejoras else None,
    }


@app.route('/admin/acompanamiento')
@admin_required
def admin_acompanamiento():
    vigentes = _diagnosticos_vigentes()
    por_clave = _acompanamientos_por_entidad()
    filas = []
    for k, lista in por_clave.items():
        actual = vigentes.get(k)
        for a in lista:
            mejora = None
            if a.estado == 'Cerrado' and a.fecha_cierre and actual and actual.id != a.censo_id and actual.fecha and actual.fecha.date() >= a.fecha_cierre:
                mejora = round((actual.ima or 0) - (a.nivel_inicial or 0), 1)
            filas.append({'a': a, 'componente': componentes_acompanamiento(a.componente), 'mejora': mejora,
                          'ficha': actual.id if actual else a.censo_id})
    filas.sort(key=lambda f: (f['a'].estado != 'En curso', -(f['a'].fecha_inicio.toordinal())))
    pendientes = [{'nombre': _sda_nombre(r), 'id': r.id, 'ima': r.ima or 0}
                  for k, r in sorted(vigentes.items(), key=lambda kv: kv[1].ima or 0)
                  if (r.ima or 0) <= UMBRAL_BAJO and _estado_acompanamiento(por_clave.get(k)) == 'Sin iniciar']
    return render_template('admin_acompanamiento.html', filas=filas, pendientes=pendientes,
                           ind=_indicadores_acompanamiento(), avances=_avances_por_acompanamiento())


@app.route('/admin/diagnostico/<int:censo_id>/acompanamiento', methods=['POST'])
@admin_required
def registrar_acompanamiento(censo_id):
    censo = db.session.get(Censo, censo_id) or abort(404)
    _, actual, componentes = _puntajes_de(censo)
    elegidos = [c for c, _ in SDA_COMPONENTES if c in request.form.getlist('componente')]
    responsable = (request.form.get('responsable') or '').strip()
    inicio = _fecha_form(request.form.get('fecha_inicio'))
    if not elegidos or not responsable or not inicio:
        flash('Elija al menos un componente y complete el responsable y la fecha de inicio.', 'danger')
        return redirect(url_for('ficha_diagnostico', censo_id=censo_id) + '#acompanamiento')
    db.session.add(AcompanamientoEntidad(
        entidad_clave=_ficha_clave(censo), entidad_nombre=_sda_nombre(censo), censo_id=censo.id,
        nivel_inicial=censo.ima or 0, componente=','.join(elegidos), tipo=_tipo_acompanamiento(componentes),
        responsable=responsable[:200], fecha_inicio=inicio,
        observaciones=(request.form.get('observaciones') or '').strip() or None))
    db.session.commit()
    flash('Acompañamiento registrado.', 'success')
    return redirect(url_for('ficha_diagnostico', censo_id=censo_id) + '#acompanamiento')


ESTADOS_ACCION = ['Pendiente', 'En curso', 'Cumplida', 'No se trabaja ahora']


def _claves_acompanamiento(a):
    claves = []
    for parte in (a.componente or '').split(','):
        parte = parte.strip()
        clave = NUM_COMPONENTE.get(parte, parte)
        if clave in NOMBRE_COMPONENTE:
            claves.append(clave)
    return claves


def _crear_plan(a):
    """Crea las acciones del plan con las preguntas respondidas «No» o «Parcialmente»
    en los componentes del acompañamiento (diagnóstico con el que se inició)."""
    censo = db.session.get(Censo, a.censo_id)
    if not censo:
        return False
    respuestas, _, _ = _puntajes_de(censo)
    Q = cq.definicion(respuestas)
    if Q is None:
        return False
    claves = set(_claves_acompanamiento(a))
    # En los diagnósticos de 72 preguntas, los componentes con equivalente en el cuestionario vigente
    # se reconocen por su clave anterior.
    claves |= {anterior for nueva, anterior in _ComponentesAnteriores.EQUIVALENTES.items() if nueva in claves}
    for p in Q.PREGUNTAS:
        puntos = Q.puntaje_pregunta(p, respuestas)
        if p['componente'] in claves and puntos is not None and puntos < 1:
            db.session.add(AccionPlan(acompanamiento_id=a.id, pregunta=p['n'], componente=p['componente'],
                                      texto_pregunta=p['texto'], respuesta=Q.etiqueta_opcion(p, respuestas.get(p['campo']))))
    db.session.commit()
    return True


def _avance_plan(acciones):
    aplican = [x for x in acciones if x.estado != 'No se trabaja ahora']
    cumplidas = sum(1 for x in aplican if x.estado == 'Cumplida')
    return {'total': len(acciones), 'aplican': len(aplican), 'cumplidas': cumplidas,
            'pct': round(cumplidas / len(aplican) * 100, 1) if aplican else None}


def _avances_por_acompanamiento():
    por = {}
    for x in AccionPlan.query.all():
        por.setdefault(x.acompanamiento_id, []).append(x)
    return {k: _avance_plan(v) for k, v in por.items()}


@app.route('/admin/acompanamiento/<int:aid>/plan', methods=['GET', 'POST'])
@admin_required
def plan_acompanamiento(aid):
    a = db.session.get(AcompanamientoEntidad, aid) or abort(404)
    acciones = AccionPlan.query.filter_by(acompanamiento_id=aid).order_by(AccionPlan.pregunta).all()
    if not acciones and request.method == 'GET':
        if _crear_plan(a):
            acciones = AccionPlan.query.filter_by(acompanamiento_id=aid).order_by(AccionPlan.pregunta).all()
    if request.method == 'POST':
        for x in acciones:
            pre = f'a{x.id}_'
            x.accion = (request.form.get(pre + 'accion') or '').strip()[:2000] or None
            x.responsable = (request.form.get(pre + 'responsable') or '').strip()[:200] or None
            x.fecha_compromiso = _fecha_form(request.form.get(pre + 'fecha'))
            estado = request.form.get(pre + 'estado')
            if estado in ESTADOS_ACCION:
                x.estado = estado
            x.actualizado = datetime.utcnow()
        db.session.commit()
        flash('Plan de trabajo guardado.', 'success')
        return redirect(url_for('plan_acompanamiento', aid=aid))
    grupos = []
    for clave in _claves_acompanamiento(a):
        equivalente = _ComponentesAnteriores.EQUIVALENTES.get(clave)  # acciones de diagnósticos de 72 preguntas
        items = [x for x in acciones if x.componente in (clave, equivalente)]
        if items:
            grupos.append({'nombre': NOMBRE_COMPONENTE[clave], 'acciones': items, 'avance': _avance_plan(items)})
    return render_template('admin_plan.html', a=a, grupos=grupos, avance=_avance_plan(acciones),
                           estados=ESTADOS_ACCION, sin_plan=not acciones, hoy=date.today())


@app.route('/admin/acompanamiento/<int:aid>/cerrar', methods=['POST'])
@admin_required
def cerrar_acompanamiento(aid):
    a = db.session.get(AcompanamientoEntidad, aid) or abort(404)
    cierre = _fecha_form(request.form.get('fecha_cierre'))
    destino = request.form.get('volver') or url_for('admin_acompanamiento')
    if not destino.startswith('/') or destino.startswith('//'):
        destino = url_for('admin_acompanamiento')
    if not cierre or cierre < a.fecha_inicio:
        flash('Indique una fecha de cierre igual o posterior a la de inicio.', 'danger')
        return redirect(destino)
    a.estado, a.fecha_cierre = 'Cerrado', cierre
    a.observacion_cierre = (request.form.get('observacion_cierre') or '').strip() or None
    db.session.commit()
    flash('Acompañamiento cerrado. Para medir la mejora, la entidad debe hacer un nuevo diagnóstico.', 'success')
    return redirect(destino)


@app.route('/admin/acompanamiento/<int:aid>/eliminar', methods=['POST'])
@admin_required
def eliminar_acompanamiento(aid):
    a = db.session.get(AcompanamientoEntidad, aid) or abort(404)
    AccionPlan.query.filter_by(acompanamiento_id=aid).delete()
    db.session.delete(a)
    db.session.commit()
    flash('Registro de acompañamiento eliminado.', 'success')
    destino = request.form.get('volver') or url_for('admin_acompanamiento')
    return redirect(destino if destino.startswith('/') and not destino.startswith('//') else url_for('admin_acompanamiento'))


@app.errorhandler(404)
def pagina_no_encontrada(_error):
    return render_template('error.html', codigo=404, icono='signpost-split', titulo='No encontramos esta página',
                           mensaje='La dirección no existe, cambió o no tiene permiso para verla. Si llegó desde un enlace del micrositio, escríbanos a consejodarchivo@medellin.gov.co.'), 404


@app.errorhandler(500)
def error_interno(_error):
    db.session.rollback()
    return render_template('error.html', codigo=500, icono='tools', titulo='Algo salió mal',
                           mensaje='Ocurrió un error inesperado. Intente de nuevo en unos minutos; si el problema continúa, escríbanos a consejodarchivo@medellin.gov.co.'), 500


@app.errorhandler(405)
def metodo_no_permitido(_error):
    # Pasa al abrir directamente (o con «Atrás» / «Recargar») la dirección que solo recibe un formulario.
    if request.path in (url_for('admin_logout'), url_for('salir_entidad')):
        session.clear()
        return redirect(url_for('index'))
    destino = url_for('admin') if request.path.startswith('/admin') else url_for('index')
    return render_template('error.html', codigo=405, icono='arrow-counterclockwise', titulo='Esta dirección no se abre directamente',
                           mensaje='La página a la que intentó entrar solo recibe los datos de un formulario. Vuelva a la pantalla anterior y use el botón correspondiente.',
                           volver=destino), 405


@app.errorhandler(413)
def archivo_muy_grande(_error):
    flash('El archivo supera el tamaño permitido (10 MB).', 'danger')
    return redirect(request.referrer or url_for('admin'))


# ============================================================
# PROTECCIÓN DE LA INFORMACIÓN
# ============================================================

@app.before_request
def redirigir_a_direccion_nueva():
    """Cambio de dirección del micrositio. En el servicio que conserva la dirección anterior se configura la variable
    REDIRIGIR_A con la dirección nueva (por ejemplo, https://consejo-distrital-archivos-medellin.onrender.com) y cada
    visita pasa a la misma página en la dirección nueva. En el servicio nuevo la variable no se configura."""
    destino = (os.environ.get('REDIRIGIR_A') or '').strip().rstrip('/')
    if not destino:
        return None
    from urllib.parse import urlparse
    host_destino = urlparse(destino).netloc
    if not host_destino or request.host == host_destino:
        return None
    ruta = request.full_path if request.query_string else request.path
    return redirect(destino + ruta, code=301 if request.method in ('GET', 'HEAD') else 308)


@app.after_request
def cabeceras_seguridad(respuesta):
    respuesta.headers.setdefault('X-Content-Type-Options', 'nosniff')
    respuesta.headers.setdefault('X-Frame-Options', 'SAMEORIGIN')
    respuesta.headers.setdefault('Referrer-Policy', 'strict-origin-when-cross-origin')
    respuesta.headers.setdefault('Permissions-Policy', 'camera=(), microphone=(), geolocation=(), payment=()')
    if app.config.get('SESSION_COOKIE_SECURE'):
        respuesta.headers.setdefault('Strict-Transport-Security', 'max-age=31536000; includeSubDomains')
    if request.path.startswith('/admin') or request.path.startswith('/api/') or request.path.startswith('/resultado'):
        respuesta.headers['Cache-Control'] = 'no-store'
    return respuesta


# ============================================================
# ACCESO DE LAS ENTIDADES CON CÓDIGO POR CORREO
# La entidad escribe su correo institucional y recibe un código de 6 dígitos que
# vence en 10 minutos. Pueden ingresar los correos del directorio de entidades y
# los que el administrador autorice. No se guardan contraseñas.
# ============================================================

import random
import secrets
import smtplib
import ssl
import urllib.request
from email.message import EmailMessage

CODIGO_VIGENCIA_MIN = 10
CODIGO_MAX_INTENTOS = 5
CODIGOS_POR_CORREO_15MIN = 3
SOLICITUDES_POR_IP_15MIN = 10
ENTIDAD_INACTIVIDAD_SEG = 2 * 60 * 60
_SOLICITUDES_IP = {}


class AccesoEntidad(db.Model):
    """Correos autorizados para ingresar en nombre de una entidad."""
    __tablename__ = 'acceso_entidad'
    id = db.Column(db.Integer, primary_key=True)
    correo = db.Column(db.String(200), nullable=False, index=True)
    entidad_clave = db.Column(db.String(120), nullable=False, index=True)
    entidad_nombre = db.Column(db.String(250), nullable=False)
    origen = db.Column(db.String(20), default='manual')  # directorio | manual
    activo = db.Column(db.Boolean, default=True, nullable=False)
    ultimo_ingreso = db.Column(db.DateTime)
    ingresos = db.Column(db.Integer, default=0)
    creado = db.Column(db.DateTime, default=datetime.utcnow)


class EntidadAcceso(db.Model):
    """NIT e ingresos de cada entidad del directorio. La clave inicial son los últimos 4 dígitos del NIT; en el primer
    ingreso la entidad la cambia por una clave personal y registra tres preguntas de seguridad para recuperarla."""
    __tablename__ = 'entidad_acceso'
    entidad_clave = db.Column(db.String(120), primary_key=True)
    nit = db.Column(db.String(30))
    clave_hash = db.Column(db.String(64))
    clave_sal = db.Column(db.String(32))
    intentos_fallidos = db.Column(db.Integer, default=0)
    bloqueado_hasta = db.Column(db.DateTime)
    ultimo_ingreso = db.Column(db.DateTime)
    ingresos = db.Column(db.Integer, default=0)
    actualizado = db.Column(db.DateTime, default=datetime.utcnow)
    # Clave personal y respuestas: solo el hash con sal (scrypt), nunca el texto.
    clave_personal = db.Column(db.String(255))
    clave_cambiada = db.Column(db.DateTime)
    preguntas_seguridad = db.Column(db.Text)       # JSON: [{"id": "q1", "hash": "..."}, ...]


class ControlIntentos(db.Model):
    """Intentos fallidos y bloqueo temporal por NIT (y entidad), existan o no en el directorio: así el bloqueo no
    revela si un NIT está registrado."""
    __tablename__ = 'control_intentos'
    clave = db.Column(db.String(200), primary_key=True)
    intentos = db.Column(db.Integer, default=0)
    bloqueado_hasta = db.Column(db.DateTime)


class RecuperacionIntento(db.Model):
    """Registro de cada intento de recuperación de clave: fecha y hora (UTC), IP, NIT digitado y resultado."""
    __tablename__ = 'recuperacion_intento'
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.DateTime, default=datetime.utcnow, index=True)
    ip = db.Column(db.String(64))
    nit = db.Column(db.String(30))
    entidad_clave = db.Column(db.String(120))
    resultado = db.Column(db.String(40))
    navegador = db.Column(db.String(200))


INTENTOS_NIT_MAX = 5
BLOQUEO_NIT_MIN = 15
RECUP_INTENTOS_MAX = 3
RECUP_BLOQUEO_MIN = 30
RECUP_VIGENCIA_SEG = 600
CONFIGURAR_VIGENCIA_SEG = 900
_RECUP_IP = {}

# Banco de preguntas de seguridad: datos personales que no suelen estar publicados (no cargos, entidades ni fechas
# que aparezcan en documentos públicos).
PREGUNTAS_SEGURIDAD = [
    ('q01', '¿Cuál fue el nombre de su primera mascota?'),
    ('q02', '¿Cuál era el apodo que le decían en el colegio?'),
    ('q03', '¿Cómo se llamaba su mejor amigo o amiga de la infancia?'),
    ('q04', '¿Cuál fue el primer concierto o espectáculo al que asistió?'),
    ('q05', '¿En qué calle o barrio vivía cuando tenía diez años?'),
    ('q06', '¿Cuál fue la marca de su primer teléfono celular?'),
    ('q07', '¿Cómo se llamaba su profesor o profesora favorita del colegio?'),
    ('q08', '¿Cuál es la comida que menos le gusta?'),
    ('q09', '¿Cuál fue el primer libro que leyó completo?'),
    ('q10', '¿En qué ciudad o municipio nació su abuela o abuelo materno?'),
    ('q11', '¿Cuál fue el destino de su primer viaje fuera de la ciudad?'),
    ('q12', '¿Cuál es el segundo nombre de su hermano o hermana mayor?'),
]
TEXTO_PREGUNTA = dict(PREGUNTAS_SEGURIDAD)
# Hash de referencia para comparar en tiempo parecido cuando el NIT no tiene preguntas registradas.
_HASH_REFERENCIA = generate_password_hash(secrets.token_hex(16))


def _normalizar_respuesta(texto):
    """Respuesta sin tildes, en minúsculas y sin signos: «Bogotá D.C.» y «bogota dc» cuentan igual."""
    texto = unicodedata.normalize('NFKD', texto or '')
    texto = ''.join(c for c in texto if not unicodedata.combining(c)).lower()
    texto = re.sub(r'[^a-z0-9ñ ]+', ' ', texto)
    return re.sub(r'\s+', ' ', texto).strip()


def _error_clave_nueva(nueva, confirmar, base):
    if len(nueva) < 8 or not re.search(r'[A-Za-zÁÉÍÓÚáéíóúÑñ]', nueva) or not re.search(r'\d', nueva):
        return 'La clave debe tener al menos 8 caracteres, con letras y números.'
    if base and (base in re.sub(r'\D', '', nueva) or nueva == base[-4:]):
        return 'La clave no puede contener el NIT.'
    if nueva != confirmar:
        return 'La confirmación no coincide con la clave.'
    return None


def _tiene_clave_personal(acc):
    return bool(acc and acc.clave_personal and acc.preguntas_seguridad)


def _preguntas_de(acc):
    try:
        return json.loads(acc.preguntas_seguridad or '[]')
    except ValueError:
        return []


def _candidatas_nit(usuario):
    """(NIT sin dígito de verificación, [(clave de la entidad, nombre)]). Acepta el NIT con puntos, con guion o con el
    dígito de verificación pegado al final (8909052111)."""
    digitos = nit_base(usuario)
    directorio = obtener_directorio()
    candidatas = [(clave_de_fila(f), f.get('Entidad', '')) for f in directorio if nit_base(f.get('NIT')) == digitos]
    if not candidatas and len(digitos) >= 7:
        base, dv = digitos[:-1], digitos[-1]
        candidatas = [(clave_de_fila(f), f.get('Entidad', '')) for f in directorio
                      if nit_base(f.get('NIT')) == base and re.sub(r'\D', '', (f.get('NIT') or '').partition('-')[2]) == dv]
        if candidatas:
            digitos = base
    return digitos, candidatas


def _clave_correcta(acc, base, clave):
    clave = (clave or '').strip()
    if _tiene_clave_personal(acc):
        return check_password_hash(acc.clave_personal, clave)
    return hmac.compare_digest(clave.encode('utf-8'), base[-4:].encode('utf-8'))


def _control(clave):
    c = db.session.get(ControlIntentos, clave[:200])
    if c is None:
        c = ControlIntentos(clave=clave[:200], intentos=0)
        db.session.add(c)
    return c


def _bloqueado(clave):
    c = db.session.get(ControlIntentos, clave[:200])
    return bool(c and c.bloqueado_hasta and c.bloqueado_hasta > datetime.utcnow())


def _fallo(clave, maximo, minutos):
    """Suma un intento fallido; devuelve True si con este se bloquea."""
    c = _control(clave)
    c.intentos = (c.intentos or 0) + 1
    if c.intentos >= maximo:
        c.intentos, c.bloqueado_hasta = 0, datetime.utcnow() + timedelta(minutes=minutos)
        return True
    return False


def _ingreso_por_nit(usuario, clave):
    """Devuelve (lista de (clave_entidad, nombre, requiere_configurar), mensaje_error)."""
    if not 6 <= len(nit_base(usuario)) <= 10:
        return [], 'Escriba el NIT sin dígito de verificación, por ejemplo 890905211.'
    base, candidatas = _candidatas_nit(usuario)
    validas, bloqueada = [], False
    if not candidatas:
        # El NIT no está en el directorio: se cuenta el intento igual, para que el bloqueo no revele si existe.
        llave = f'ingreso|{base}'
        bloqueada = _bloqueado(llave) or _fallo(llave, INTENTOS_NIT_MAX, BLOQUEO_NIT_MIN)
        check_password_hash(_HASH_REFERENCIA, clave or '')
    for clave_ent, nombre in candidatas:
        acc = db.session.get(EntidadAcceso, clave_ent)
        if acc and acc.bloqueado_hasta and acc.bloqueado_hasta > datetime.utcnow():
            bloqueada = True
            continue
        if _clave_correcta(acc, base, clave):
            validas.append((clave_ent, nombre, not _tiene_clave_personal(acc)))
        else:
            if acc is None:
                acc = EntidadAcceso(entidad_clave=clave_ent)
                db.session.add(acc)
            acc.intentos_fallidos = (acc.intentos_fallidos or 0) + 1
            if acc.intentos_fallidos >= INTENTOS_NIT_MAX:
                acc.bloqueado_hasta = datetime.utcnow() + timedelta(minutes=BLOQUEO_NIT_MIN)
                acc.intentos_fallidos = 0
                bloqueada = True
                app.logger.warning('Ingreso por NIT bloqueado para %s', clave_ent)
    db.session.commit()
    if validas:
        return validas, None
    if bloqueada:
        return [], f'Se superaron los intentos permitidos. Espere {BLOQUEO_NIT_MIN} minutos e intente de nuevo.'
    return [], 'El NIT o la clave no son correctos.'


def _entrar_o_configurar(clave_ent, nombre, usuario, requiere, siguiente):
    """Con la clave inicial, la entidad primero cambia la clave y registra sus preguntas de seguridad."""
    if requiere:
        session.pop('acceso_pendiente', None)
        session['configurar'] = {'clave': clave_ent, 'nombre': nombre, 'usuario': nit_base(usuario), 't': time.time()}
        return redirect(url_for('configurar_clave', next=siguiente))
    _registrar_ingreso_nit(clave_ent, nombre, usuario)
    flash(f'Ingresó como {nombre}.', 'success')
    return redirect(siguiente)


def _registrar_recuperacion(nit, entidad_clave, resultado):
    try:
        db.session.add(RecuperacionIntento(ip=_ip_cliente()[:64], nit=(nit or '')[:30], entidad_clave=entidad_clave or None,
                                           resultado=resultado, navegador=(request.headers.get('User-Agent') or '')[:200]))
        db.session.commit()
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudo registrar el intento de recuperación')


def _guardar_clave_y_preguntas(acc, nueva, preguntas):
    acc.clave_personal = generate_password_hash(nueva)
    if preguntas is not None:
        acc.preguntas_seguridad = json.dumps([{'id': pid, 'hash': generate_password_hash(_normalizar_respuesta(resp))}
                                              for pid, resp in preguntas])
    acc.clave_cambiada = datetime.utcnow()
    acc.intentos_fallidos, acc.bloqueado_hasta = 0, None
    acc.actualizado = datetime.utcnow()


def _registrar_ingreso_nit(clave_ent, nombre, usuario):
    acc = db.session.get(EntidadAcceso, clave_ent)
    if acc is None:
        acc = EntidadAcceso(entidad_clave=clave_ent)
        db.session.add(acc)
    acc.intentos_fallidos = 0
    acc.bloqueado_hasta = None
    acc.ultimo_ingreso = datetime.utcnow()
    acc.ingresos = (acc.ingresos or 0) + 1
    db.session.commit()
    session.pop('acceso_pendiente', None)
    session['entidad'] = {'clave': clave_ent, 'nombre': nombre, 'correo': '', 'usuario': nit_base(usuario),
                          't': time.time(), 'dir': _huella_directorio()}
    app.logger.info('Ingreso por NIT de la entidad %s', clave_ent)


class MigracionAplicada(db.Model):
    """Migraciones de datos ya aplicadas: cada una corre una sola vez."""
    __tablename__ = 'migracion_aplicada'
    nombre = db.Column(db.String(120), primary_key=True)
    aplicada = db.Column(db.DateTime, default=datetime.utcnow)


def _migrar_claves_directorio():
    """Cuando un directorio nuevo cambia los códigos de las entidades (datos/directorio_cambios.json), pasa los
    diagnósticos, borradores, accesos, acompañamientos y ubicaciones guardados al código nuevo de su entidad. Los de
    entidades que salieron del directorio quedan marcados como «ret:» para que no se confundan con otra entidad que
    ahora tenga ese código. Se aplica una sola vez."""
    ruta = BASE_DIR / 'datos' / 'directorio_cambios.json'
    if not ruta.exists():
        return
    datos = json.loads(ruta.read_text(encoding='utf-8'))
    marca = ('claves:' + datos['id'])[:120]
    if db.session.get(MigracionAplicada, marca):
        return
    try:
        db.session.add(MigracionAplicada(nombre=marca))
        db.session.commit()
    except Exception:
        db.session.rollback()          # otro proceso ya la está aplicando
        return
    claves = datos.get('claves') or {}
    # Entidades cuya dirección cambió: se borra su ubicación guardada para que el mapa la busque de nuevo.
    reubicar = [str(c) for c in (datos.get('reubicar') or []) if c]
    if reubicar:
        try:
            UbicacionEntidad.query.filter(UbicacionEntidad.codigo_entidad.in_(reubicar)).delete(synchronize_session=False)
            db.session.commit()
        except Exception:
            db.session.rollback()
            app.logger.exception('No se pudieron reiniciar las ubicaciones del directorio %s', datos['id'])
    tablas = [] if not claves else [(Censo, Censo.codigo_entidad, 'nulo'), (BorradorDiagnostico, BorradorDiagnostico.entidad_clave, 'marca'),
              (AccesoEntidad, AccesoEntidad.entidad_clave, 'marca'), (EntidadAcceso, EntidadAcceso.entidad_clave, 'marca'),
              (AcompanamientoEntidad, AcompanamientoEntidad.entidad_clave, 'marca'),
              (UbicacionEntidad, UbicacionEntidad.codigo_entidad, 'borrar'),
              (DirectorioDato, DirectorioDato.entidad_clave, 'borrar'),
              (DirectorioCambio, DirectorioCambio.entidad_clave, 'marca'),
              (RecuperacionIntento, RecuperacionIntento.entidad_clave, 'marca')]
    try:
        movidos = 0
        for modelo, col, retirada in tablas:
            tabla = modelo.__table__
            presentes = {v for (v,) in db.session.execute(db.select(col).where(col.in_(list(claves))))}
            if not presentes:
                continue
            # En dos pasos (clave → temporal → nueva), porque un código nuevo puede ser el código anterior de otra entidad.
            for vieja in presentes:
                db.session.execute(tabla.update().where(col == vieja).values({col.name: 'mig:' + vieja[:100]}))
            for vieja in presentes:
                nueva, temporal = claves[vieja], 'mig:' + vieja[:100]
                if nueva:
                    db.session.execute(tabla.update().where(col == temporal).values({col.name: nueva}))
                elif retirada == 'nulo':
                    db.session.execute(tabla.update().where(col == temporal).values({col.name: None}))
                elif retirada == 'borrar':
                    db.session.execute(tabla.delete().where(col == temporal))
                else:
                    db.session.execute(tabla.update().where(col == temporal).values({col.name: 'ret:' + vieja[:110]}))
                movidos += 1
        # El NIT que la administración guardó en Accesos ya no hace falta si el directorio nuevo trae el mismo.
        nits_csv = {clave_de_fila(f): nit_base(f.get('NIT')) for f in _leer_directorio_csv()}
        for acc in EntidadAcceso.query.filter(EntidadAcceso.nit.isnot(None)).all():
            if nit_base(acc.nit) and nit_base(acc.nit) == nits_csv.get(acc.entidad_clave):
                acc.nit = None
        db.session.commit()
        app.logger.warning('Directorio %s: %s claves de entidad actualizadas en los registros guardados', datos['id'], movidos)
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudieron actualizar las claves de entidad del directorio %s', datos['id'])
        try:
            MigracionAplicada.query.filter_by(nombre=marca).delete()
            db.session.commit()
        except Exception:
            db.session.rollback()


class CodigoAcceso(db.Model):
    __tablename__ = 'codigo_acceso'
    id = db.Column(db.Integer, primary_key=True)
    correo = db.Column(db.String(200), nullable=False, index=True)
    codigo_hash = db.Column(db.String(64), nullable=False)
    expira = db.Column(db.DateTime, nullable=False)
    intentos = db.Column(db.Integer, default=0)
    usado = db.Column(db.Boolean, default=False)
    ip = db.Column(db.String(64))
    creado = db.Column(db.DateTime, default=datetime.utcnow)


def _correos_en(texto):
    return [c.lower() for c in re.findall(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+', texto or '')]


def clave_de_fila(fila):
    codigo = str(fila.get('Código', '')).strip()
    return codigo or 'N:' + clave_entidad(fila.get('Entidad', ''))[:110]


def fila_por_clave(clave):
    return next((f for f in obtener_directorio() if clave_de_fila(f) == clave), None)


def entidades_para_correo(correo):
    """Entidades que puede representar un correo: del directorio y autorizaciones manuales."""
    correo = (correo or '').strip().lower()
    if not correo:
        return []
    bloqueadas = {a.entidad_clave for a in AccesoEntidad.query.filter_by(correo=correo, activo=False).all()}
    resultado = {}
    for fila in obtener_directorio():
        if correo in _correos_en(fila.get('Correo Responsable GD', '')):
            clave = clave_de_fila(fila)
            if clave not in bloqueadas:
                resultado[clave] = fila.get('Entidad', '')
    for a in AccesoEntidad.query.filter_by(correo=correo, activo=True, origen='manual').all():
        resultado[a.entidad_clave] = a.entidad_nombre
    return sorted(resultado.items(), key=lambda kv: kv[1])


def correo_configurado():
    if os.environ.get('BREVO_API_KEY'):
        return 'Brevo (API)'
    if os.environ.get('SMTP_HOST'):
        return 'SMTP ' + os.environ.get('SMTP_HOST')
    return None


def permite_mantener_clave_inicial():
    """Variable MANTENER_CLAVE_INICIAL en Render. Vacía o «si» (predeterminado, etapa de pruebas): en el primer ingreso
    la entidad puede seguir con la clave inicial. Con «no», debe cambiarla y registrar sus preguntas de seguridad."""
    return os.environ.get('MANTENER_CLAVE_INICIAL', 'si').strip().lower() not in ('no', '0', 'false')


def modo_acceso():
    """Variable ACCESO_ENTIDADES en Render:
    - vacía o «nit» (predeterminado): usuario = NIT de la entidad; clave inicial = últimos 4 dígitos
      del NIT, que la entidad cambia en el primer ingreso (con tres preguntas de seguridad para recuperarla).
    - «correo»: código de un solo uso enviado por correo (requiere servicio de correo).
    - «prueba»: como «correo», pero el código se muestra en pantalla.
    - «no»: el diagnóstico queda abierto, sin ingreso."""
    ajuste = os.environ.get('ACCESO_ENTIDADES', '').strip().lower()
    if ajuste in ('no', '0', 'false'):
        return None
    if ajuste == 'prueba':
        return 'prueba'
    if ajuste in ('correo', 'si', 'sí'):
        return 'correo'
    return 'nit'


def acceso_requerido():
    return modo_acceso() is not None


def enviar_correo(destino, asunto, texto, html):
    remitente = os.environ.get('MAIL_FROM', 'consejodarchivo@medellin.gov.co')
    nombre = os.environ.get('MAIL_FROM_NAME', 'Consejo Distrital de Archivos de Medellín')
    if os.environ.get('BREVO_API_KEY'):
        datos = json.dumps({'sender': {'email': remitente, 'name': nombre}, 'to': [{'email': destino}],
                            'subject': asunto, 'textContent': texto, 'htmlContent': html}).encode()
        req = urllib.request.Request('https://api.brevo.com/v3/smtp/email', data=datos, method='POST',
                                     headers={'api-key': os.environ['BREVO_API_KEY'], 'Content-Type': 'application/json',
                                              'Accept': 'application/json'})
        with urllib.request.urlopen(req, timeout=15) as r:
            return 200 <= r.status < 300
    if os.environ.get('SMTP_HOST'):
        msg = EmailMessage()
        msg['From'] = f'{nombre} <{remitente}>'
        msg['To'] = destino
        msg['Subject'] = asunto
        msg.set_content(texto)
        msg.add_alternative(html, subtype='html')
        puerto = int(os.environ.get('SMTP_PORT', '587'))
        contexto = ssl.create_default_context()
        if puerto == 465:
            servidor = smtplib.SMTP_SSL(os.environ['SMTP_HOST'], puerto, timeout=15, context=contexto)
        else:
            servidor = smtplib.SMTP(os.environ['SMTP_HOST'], puerto, timeout=15)
            servidor.starttls(context=contexto)
        with servidor:
            if os.environ.get('SMTP_USER'):
                servidor.login(os.environ['SMTP_USER'], os.environ.get('SMTP_PASSWORD', ''))
            servidor.send_message(msg)
        return True
    # Sin servicio de correo (solo pruebas locales): el código queda en el registro.
    app.logger.warning('Código de acceso para %s (modo de prueba, sin correo configurado): %s', destino, texto)
    return True


def _hash_codigo(correo, codigo):
    return hmac.new(app.secret_key.encode() if isinstance(app.secret_key, str) else app.secret_key,
                    f'{correo}:{codigo}'.encode(), hashlib.sha256).hexdigest()


def entidad_en_sesion():
    e = session.get('entidad')
    if not e:
        return None
    if time.time() - e.get('t', 0) > ENTIDAD_INACTIVIDAD_SEG or e.get('dir') != _huella_directorio():
        session.pop('entidad', None)
        return None
    e['t'] = time.time()
    session['entidad'] = e
    return e


@app.context_processor
def inyectar_entidad():
    return {'entidad_sesion': session.get('entidad'), 'modo_acceso_entidades': modo_acceso(),
            'mantener_clave_inicial': permite_mantener_clave_inicial()}


def _iniciar_sesion_entidad(correo, clave, nombre):
    acceso = AccesoEntidad.query.filter_by(correo=correo, entidad_clave=clave).first()
    if acceso is None:
        acceso = AccesoEntidad(correo=correo, entidad_clave=clave, entidad_nombre=nombre, origen='directorio')
        db.session.add(acceso)
    acceso.ultimo_ingreso = datetime.utcnow()
    acceso.ingresos = (acceso.ingresos or 0) + 1
    db.session.commit()
    session.pop('acceso_pendiente', None)
    session['entidad'] = {'clave': clave, 'nombre': nombre, 'correo': correo, 't': time.time(), 'dir': _huella_directorio()}
    app.logger.info('Ingreso de entidad %s con %s', clave, correo)


@app.route('/acceso', methods=['GET', 'POST'])
def acceso_entidad():
    siguiente = destino_seguro(request.values.get('next'), url_for('censo'))
    if modo_acceso() == 'nit':
        return _acceso_por_nit(siguiente)
    paso = 'correo'
    correo = (request.form.get('correo') or session.get('acceso_correo') or '').strip().lower()
    if request.method == 'POST' and request.form.get('accion') == 'enviar':
        ip = _ip_cliente()
        recientes = [t for t in _SOLICITUDES_IP.get(ip, []) if time.time() - t < 900]
        if len(recientes) >= SOLICITUDES_POR_IP_15MIN:
            flash('Se hicieron demasiadas solicitudes desde esta conexión. Espere unos minutos.', 'danger')
            return render_template('acceso.html', paso='correo', correo=correo, siguiente=siguiente), 429
        _SOLICITUDES_IP[ip] = recientes + [time.time()]
        if not re.fullmatch(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+', correo):
            flash('Escriba un correo electrónico válido.', 'danger')
            return render_template('acceso.html', paso='correo', correo=correo, siguiente=siguiente)
        hace15 = datetime.utcnow() - timedelta(minutes=15)
        if CodigoAcceso.query.filter(CodigoAcceso.correo == correo, CodigoAcceso.creado > hace15).count() >= CODIGOS_POR_CORREO_15MIN:
            flash('Ya se enviaron varios códigos a este correo. Revise su bandeja o espere 15 minutos.', 'warning')
        elif entidades_para_correo(correo):
            codigo = f'{secrets.randbelow(1000000):06d}'
            db.session.add(CodigoAcceso(correo=correo, codigo_hash=_hash_codigo(correo, codigo), ip=ip,
                                        expira=datetime.utcnow() + timedelta(minutes=CODIGO_VIGENCIA_MIN)))
            db.session.commit()
            texto = (f'Su código para ingresar al micrositio del Consejo Distrital de Archivos de Medellín es {codigo}.\n\n'
                     f'Vence en {CODIGO_VIGENCIA_MIN} minutos. Si usted no lo solicitó, ignore este mensaje.\n\n'
                     'Consejo Distrital de Archivos de Medellín')
            html = (f'<p>Su código para ingresar al micrositio del <strong>Consejo Distrital de Archivos de Medellín</strong> es:</p>'
                    f'<p style="font-size:28px;font-weight:bold;letter-spacing:6px">{codigo}</p>'
                    f'<p>Vence en {CODIGO_VIGENCIA_MIN} minutos. Si usted no lo solicitó, ignore este mensaje.</p>'
                    '<p>Consejo Distrital de Archivos de Medellín</p>')
            if modo_acceso() == 'prueba':
                flash(f'MODO DE PRUEBA · Su código es {codigo}. En producción este código llega por correo.', 'warning')
            else:
              try:
                enviar_correo(correo, f'Código de acceso {codigo} · Consejo Distrital de Archivos de Medellín', texto, html)
              except Exception:
                app.logger.exception('No se pudo enviar el código de acceso')
                flash('No fue posible enviar el correo en este momento. Intente de nuevo más tarde.', 'danger')
                return render_template('acceso.html', paso='correo', correo=correo, siguiente=siguiente)
        else:
            app.logger.info('Solicitud de código para un correo no autorizado: %s', correo)
        # La respuesta es la misma exista o no el correo, para no revelar quién está registrado.
        session['acceso_correo'] = correo
        flash(f'Si el correo está autorizado para una entidad, en unos segundos recibirá un código de 6 dígitos. Revise también la carpeta de correo no deseado.', 'info')
        paso = 'codigo'
    elif request.method == 'POST' and request.form.get('accion') == 'verificar':
        paso = 'codigo'
        digitado = re.sub(r'\D', '', request.form.get('codigo', ''))
        registro = (CodigoAcceso.query.filter(CodigoAcceso.correo == correo, CodigoAcceso.usado.is_(False),
                                              CodigoAcceso.expira > datetime.utcnow())
                    .order_by(CodigoAcceso.id.desc()).first())
        if registro is None:
            flash('El código venció o no es válido. Solicite uno nuevo.', 'danger')
            paso = 'correo'
        elif registro.intentos >= CODIGO_MAX_INTENTOS:
            registro.usado = True
            db.session.commit()
            flash('Se superó el número de intentos. Solicite un código nuevo.', 'danger')
            paso = 'correo'
        elif not hmac.compare_digest(registro.codigo_hash, _hash_codigo(correo, digitado)):
            registro.intentos += 1
            db.session.commit()
            flash(f'El código no es correcto. Le quedan {CODIGO_MAX_INTENTOS - registro.intentos} intentos.', 'danger')
        else:
            registro.usado = True
            db.session.commit()
            entidades = entidades_para_correo(correo)
            if len(entidades) == 1:
                _iniciar_sesion_entidad(correo, *entidades[0])
                flash(f'Ingresó como {entidades[0][1]}.', 'success')
                return redirect(siguiente)
            if not entidades:
                flash('Este correo ya no está autorizado para ninguna entidad.', 'danger')
                paso = 'correo'
            else:
                session['acceso_pendiente'] = {'correo': correo, 'claves': [c for c, _ in entidades], 't': time.time()}
                return render_template('acceso.html', paso='entidad', entidades=entidades, siguiente=siguiente)
    elif request.method == 'POST' and request.form.get('accion') == 'elegir':
        pendiente = session.get('acceso_pendiente') or {}
        clave = request.form.get('entidad', '')
        if pendiente and time.time() - pendiente.get('t', 0) < 600 and clave in pendiente.get('claves', []):
            nombre = dict(entidades_para_correo(pendiente['correo'])).get(clave)
            if nombre:
                _iniciar_sesion_entidad(pendiente['correo'], clave, nombre)
                flash(f'Ingresó como {nombre}.', 'success')
                return redirect(siguiente)
        flash('La selección venció. Solicite un código nuevo.', 'danger')
    elif request.args.get('nuevo'):
        session.pop('acceso_correo', None)
        correo = ''
    return render_template('acceso.html', paso=paso, correo=correo, siguiente=siguiente)


def _acceso_por_nit(siguiente):
    usuario = request.form.get('usuario', '').strip()
    if request.method == 'POST' and request.form.get('accion') == 'elegir':
        pendiente = session.get('acceso_pendiente') or {}
        clave_ent = request.form.get('entidad', '')
        opciones = {o[0]: o for o in pendiente.get('opciones', [])}
        if pendiente and time.time() - pendiente.get('t', 0) < 600 and clave_ent in opciones:
            _, nombre, requiere = opciones[clave_ent]
            return _entrar_o_configurar(clave_ent, nombre, pendiente['usuario'], requiere, siguiente)
        flash('La selección venció. Ingrese de nuevo.', 'danger')
    elif request.method == 'POST':
        ip = _ip_cliente()
        recientes = [t for t in _SOLICITUDES_IP.get(ip, []) if time.time() - t < 900]
        if len(recientes) >= 20:
            flash('Demasiados intentos desde esta conexión. Espere 15 minutos.', 'danger')
            return render_template('acceso.html', paso='nit', usuario=usuario, siguiente=siguiente), 429
        _SOLICITUDES_IP[ip] = recientes + [time.time()]
        validas, error = _ingreso_por_nit(usuario, request.form.get('clave', ''))
        if error:
            flash(error, 'danger')
        elif len(validas) == 1:
            _SOLICITUDES_IP.pop(ip, None)
            return _entrar_o_configurar(validas[0][0], validas[0][1], _candidatas_nit(usuario)[0], validas[0][2], siguiente)
        else:
            session['acceso_pendiente'] = {'usuario': _candidatas_nit(usuario)[0], 'opciones': validas, 't': time.time()}
            return render_template('acceso.html', paso='entidad', entidades=[(c, n) for c, n, _ in validas], siguiente=siguiente)
    return render_template('acceso.html', paso='nit', usuario=usuario, siguiente=siguiente)


@app.route('/acceso/clave', methods=['GET', 'POST'])
def configurar_clave():
    """Cambio de la clave inicial (obligatorio en el primer ingreso) o, con la sesión abierta, cambio de la clave
    y de las preguntas de seguridad."""
    if modo_acceso() != 'nit':
        return redirect(url_for('acceso_entidad'))
    siguiente = destino_seguro(request.values.get('next'), url_for('censo'))
    pendiente = session.get('configurar') or {}
    obligatorio = bool(pendiente) and time.time() - pendiente.get('t', 0) < CONFIGURAR_VIGENCIA_SEG
    entidad = None if obligatorio else entidad_en_sesion()
    if not obligatorio and not entidad:
        session.pop('configurar', None)
        flash('Ingrese con el NIT y la clave de la entidad.', 'warning')
        return redirect(url_for('acceso_entidad', next=siguiente))
    clave_ent = pendiente['clave'] if obligatorio else entidad['clave']
    nombre = pendiente['nombre'] if obligatorio else entidad['nombre']
    base = pendiente['usuario'] if obligatorio else (entidad.get('usuario') or '')
    elegidas = [request.form.get(f'pregunta_{i}', '') for i in (1, 2, 3)]
    if request.method == 'POST' and request.form.get('accion') == 'mantener' and obligatorio and permite_mantener_clave_inicial():
        session.pop('configurar', None)
        _registrar_ingreso_nit(clave_ent, nombre, base)
        flash(f'Ingresó como {nombre} con la clave inicial. Puede cambiarla y registrar sus preguntas de seguridad '
              'cuando quiera, desde Mi entidad.', 'success')
        return redirect(siguiente)
    if request.method == 'POST':
        acc = db.session.get(EntidadAcceso, clave_ent)
        respuestas = [request.form.get(f'respuesta_{i}', '') for i in (1, 2, 3)]
        normalizadas = [_normalizar_respuesta(r) for r in respuestas]
        nueva, confirmar = request.form.get('nueva', ''), request.form.get('confirmar', '')
        error = None
        if not obligatorio and not _clave_correcta(acc, base, request.form.get('actual', '')):
            error = 'La clave actual no es correcta.'
        elif any(p not in TEXTO_PREGUNTA for p in elegidas) or len(set(elegidas)) != 3:
            error = 'Elija tres preguntas distintas.'
        elif any(len(r) < 3 for r in normalizadas):
            error = 'Cada respuesta debe tener al menos 3 letras o números.'
        elif len(set(normalizadas)) < 3:
            error = 'Use una respuesta diferente para cada pregunta.'
        else:
            error = _error_clave_nueva(nueva, confirmar, base)
        if error:
            flash(error, 'danger')
        else:
            if acc is None:
                acc = EntidadAcceso(entidad_clave=clave_ent)
                db.session.add(acc)
            _guardar_clave_y_preguntas(acc, nueva, list(zip(elegidas, respuestas)))
            db.session.commit()
            app.logger.info('Clave personal y preguntas registradas para %s', clave_ent)
            if obligatorio:
                session.pop('configurar', None)
                _registrar_ingreso_nit(clave_ent, nombre, base)
                flash('Su clave y sus preguntas de seguridad quedaron registradas.', 'success')
                return redirect(siguiente)
            flash('Se cambiaron la clave y las preguntas de seguridad.', 'success')
            return redirect(url_for('mi_entidad'))
    return render_template('acceso_clave.html', obligatorio=obligatorio, nombre=nombre, siguiente=siguiente,
                           preguntas=PREGUNTAS_SEGURIDAD, elegidas=elegidas)


def _iniciar_reto(base, clave_ent):
    """Elige dos de las tres preguntas registradas. Si el NIT no tiene preguntas (o no está en el directorio), se
    muestran dos preguntas del banco elegidas siempre igual para ese NIT, y ninguna respuesta es válida: la pantalla
    es la misma en ambos casos."""
    acc = db.session.get(EntidadAcceso, clave_ent) if clave_ent else None
    aleatorio = secrets.SystemRandom()
    if _tiene_clave_personal(acc):
        tres = [p['id'] for p in _preguntas_de(acc)]
    else:
        semilla = hmac.new(app.secret_key.encode() if isinstance(app.secret_key, str) else app.secret_key,
                           f'{base}|{clave_ent}'.encode(), hashlib.sha256).digest()
        tres = random.Random(semilla).sample([p for p, _ in PREGUNTAS_SEGURIDAD], 3)
    session['recuperacion'] = {'nit': base, 'ent': clave_ent, 'preg': aleatorio.sample(tres, 2), 't': time.time()}
    _registrar_recuperacion(base, clave_ent, 'preguntas mostradas')


@app.route('/acceso/recuperar', methods=['GET', 'POST'])
def recuperar_clave():
    if modo_acceso() != 'nit':
        return redirect(url_for('acceso_entidad'))
    siguiente = destino_seguro(request.values.get('next'), url_for('censo'))
    accion = request.form.get('accion') if request.method == 'POST' else None
    rec = session.get('recuperacion') or {}
    vigente = bool(rec) and time.time() - rec.get('t', 0) < RECUP_VIGENCIA_SEG

    def pantalla(paso, **extra):
        preguntas = [(p, TEXTO_PREGUNTA.get(p, '')) for p in (session.get('recuperacion') or {}).get('preg', [])]
        return render_template('acceso_recuperar.html', paso=paso, siguiente=siguiente, preguntas=preguntas, **extra)

    if accion == 'nit':
        ip = _ip_cliente()
        recientes = [t for t in _RECUP_IP.get(ip, []) if time.time() - t < 900]
        if len(recientes) >= 10:
            flash('Demasiadas solicitudes desde esta conexión. Espere 15 minutos.', 'danger')
            return pantalla('nit'), 429
        _RECUP_IP[ip] = recientes + [time.time()]
        usuario = request.form.get('usuario', '')
        if not 6 <= len(nit_base(usuario)) <= 10:
            flash('Escriba el NIT sin dígito de verificación, por ejemplo 890905211.', 'danger')
            return pantalla('nit')
        base, candidatas = _candidatas_nit(usuario)
        if len(candidatas) > 1:
            session['recuperacion'] = {'nit': base, 'opciones': [c for c, _ in candidatas], 't': time.time()}
            return pantalla('entidad', entidades=candidatas)
        clave_ent = candidatas[0][0] if candidatas else ''
        if _bloqueado(f'recuperar|{base}|{clave_ent}'):
            _registrar_recuperacion(base, clave_ent, 'bloqueado')
            flash(f'La recuperación está bloqueada temporalmente. Intente de nuevo en {RECUP_BLOQUEO_MIN} minutos.', 'danger')
            return pantalla('nit')
        _iniciar_reto(base, clave_ent)
        return pantalla('preguntas')
    if accion == 'entidad':
        clave_ent = request.form.get('entidad', '')
        if not vigente or clave_ent not in rec.get('opciones', []):
            flash('La solicitud venció. Escriba de nuevo el NIT.', 'danger')
            return pantalla('nit')
        if _bloqueado(f"recuperar|{rec['nit']}|{clave_ent}"):
            _registrar_recuperacion(rec['nit'], clave_ent, 'bloqueado')
            flash(f'La recuperación está bloqueada temporalmente. Intente de nuevo en {RECUP_BLOQUEO_MIN} minutos.', 'danger')
            return pantalla('nit')
        _iniciar_reto(rec['nit'], clave_ent)
        return pantalla('preguntas')
    if accion == 'responder':
        if not vigente or len(rec.get('preg', [])) != 2:
            flash('La solicitud venció. Escriba de nuevo el NIT.', 'danger')
            return pantalla('nit')
        llave = f"recuperar|{rec['nit']}|{rec['ent']}"
        if _bloqueado(llave):
            _registrar_recuperacion(rec['nit'], rec['ent'], 'bloqueado')
            session.pop('recuperacion', None)
            flash(f'La recuperación está bloqueada temporalmente. Intente de nuevo en {RECUP_BLOQUEO_MIN} minutos.', 'danger')
            return pantalla('nit')
        acc = db.session.get(EntidadAcceso, rec['ent']) if rec['ent'] else None
        registradas = {p['id']: p['hash'] for p in _preguntas_de(acc)} if _tiene_clave_personal(acc) else {}
        correctas = True
        for pid in rec['preg']:
            respuesta = _normalizar_respuesta(request.form.get(f'r_{pid}', ''))
            correcta = check_password_hash(registradas.get(pid, _HASH_REFERENCIA), respuesta)
            correctas = correctas and correcta and pid in registradas
        if correctas:
            _control(llave).intentos = 0
            db.session.commit()
            rec.update(ok=True, t=time.time())
            session['recuperacion'] = rec
            _registrar_recuperacion(rec['nit'], rec['ent'], 'respuestas correctas')
            return pantalla('nueva')
        bloqueo = _fallo(llave, RECUP_INTENTOS_MAX, RECUP_BLOQUEO_MIN)
        db.session.commit()
        _registrar_recuperacion(rec['nit'], rec['ent'], 'bloqueado' if bloqueo else 'respuestas incorrectas')
        if bloqueo:
            session.pop('recuperacion', None)
            flash(f'Las respuestas no son correctas. Se superaron los {RECUP_INTENTOS_MAX} intentos: la recuperación '
                  f'queda bloqueada {RECUP_BLOQUEO_MIN} minutos.', 'danger')
            return pantalla('nit')
        restantes = RECUP_INTENTOS_MAX - _control(llave).intentos
        flash(f'Las respuestas no son correctas. Le quedan {restantes} {"intento" if restantes == 1 else "intentos"}.', 'danger')
        return pantalla('preguntas')
    if accion == 'nueva':
        if not vigente or not rec.get('ok') or not rec.get('ent'):
            session.pop('recuperacion', None)
            flash('La solicitud venció. Escriba de nuevo el NIT.', 'danger')
            return pantalla('nit')
        error = _error_clave_nueva(request.form.get('nueva', ''), request.form.get('confirmar', ''), rec['nit'])
        if error:
            flash(error, 'danger')
            return pantalla('nueva')
        acc = db.session.get(EntidadAcceso, rec['ent'])
        _guardar_clave_y_preguntas(acc, request.form.get('nueva', ''), None)
        db.session.commit()
        session.pop('recuperacion', None)
        _registrar_recuperacion(rec['nit'], rec['ent'], 'clave cambiada')
        flash('Su clave se cambió. Ingrese con el NIT y la nueva clave.', 'success')
        return redirect(url_for('acceso_entidad', next=siguiente))
    session.pop('recuperacion', None)
    return pantalla('nit')


@app.route('/acceso/salir', methods=['POST'])
def salir_entidad():
    session.pop('entidad', None)
    session.pop('acceso_correo', None)
    flash('Cerró la sesión de su entidad.', 'success')
    return redirect(url_for('index'))


def _diagnosticos_de(entidad):
    fila = fila_por_clave(entidad['clave'])
    codigo = str(fila.get('Código', '')).strip() if fila else ''
    nombre_clave = clave_entidad(entidad['nombre'])
    return [c for c in Censo.query.order_by(Censo.fecha.desc()).all()
            if (codigo and c.codigo_entidad == codigo) or clave_entidad((c.nombre_entidad or '').split('|')[0]) == nombre_clave]


@app.route('/mi-entidad')
def mi_entidad():
    entidad = entidad_en_sesion()
    if not entidad:
        return redirect(url_for('acceso_entidad', next=request.path))
    solicitudes = [s for s in SolicitudSistema.query.order_by(SolicitudSistema.id.desc()).all()
                   if clave_entidad(s.entidad or '') == clave_entidad(entidad['nombre'])]
    return render_template('mi_entidad.html', entidad=entidad, diagnosticos=_diagnosticos_de(entidad),
                           solicitudes=solicitudes)


def _ultimos_cambios_directorio():
    """Id del último cambio vigente de cada dato (entidad, campo): solo ese se puede deshacer."""
    ultimos = {}
    for c in DirectorioCambio.query.order_by(DirectorioCambio.id).all():
        ultimos[(c.entidad_clave, c.campo)] = c.id
    return set(ultimos.values())


@app.route('/admin/directorio', methods=['GET', 'POST'])
@admin_required
def admin_directorio():
    if request.method == 'POST' and request.form.get('accion') == 'deshacer':
        cambio = db.session.get(DirectorioCambio, request.form.get('cambio', type=int) or 0)
        if cambio is None or cambio.revertido or cambio.id not in _ultimos_cambios_directorio():
            flash('Ese cambio ya no se puede deshacer: hay uno más reciente del mismo dato.', 'warning')
        else:
            original = next((f.get(cambio.campo, '') for f in _leer_directorio_csv() if clave_de_fila(f) == cambio.entidad_clave), '')
            dato = db.session.get(DirectorioDato, (cambio.entidad_clave, cambio.campo))
            if (cambio.anterior or '').strip() == (original or '').strip():
                if dato is not None:
                    db.session.delete(dato)
            else:
                if dato is None:
                    dato = DirectorioDato(entidad_clave=cambio.entidad_clave, campo=cambio.campo)
                    db.session.add(dato)
                dato.valor, dato.actualizado = cambio.anterior, datetime.utcnow()
            cambio.revertido = True
            db.session.add(DirectorioCambio(entidad_clave=cambio.entidad_clave, campo=cambio.campo, anterior=cambio.nuevo,
                                            nuevo=cambio.anterior, origen='Deshecho por administración', revertido=True))
            db.session.commit()
            flash('Se restableció el dato anterior en el directorio.', 'success')
        return redirect(url_for('admin_directorio'))
    nombres = {clave_de_fila(f): f.get('Entidad', '') for f in obtener_directorio()}
    vigentes = _ultimos_cambios_directorio()
    cambios = [{'c': c, 'entidad': nombres.get(c.entidad_clave, c.entidad_clave), 'puede_deshacer': c.id in vigentes and not c.revertido}
               for c in DirectorioCambio.query.order_by(DirectorioCambio.id.desc()).limit(300).all()]
    return render_template('admin_directorio.html', cambios=cambios, total_entidades=len(nombres),
                           total_no_obligados=len(_leer_no_obligados()),
                           actualizadas=len({c.entidad_clave for c in DirectorioDato.query.all()}))


@app.route('/admin/directorio.xlsx')
@admin_required
def admin_directorio_excel():
    """Directorio vigente (CSV, NIT de Accesos y datos actualizados por las entidades) y su historial de cambios."""
    filas = obtener_directorio()
    columnas = list(dict.fromkeys(c for f in _leer_directorio_csv()[:1] for c in f)) or ['Código', 'Entidad', 'NIT']
    actualizados = {}
    for d in DirectorioDato.query.all():
        actualizados.setdefault(d.entidad_clave, {})[d.campo] = d.actualizado
    encabezado = Font(bold=True, color='FFFFFF')
    fondo = PatternFill('solid', fgColor='0B2D50')
    marcado = PatternFill('solid', fgColor='FFF2CC')
    libro = Workbook()
    hoja = libro.active
    hoja.title = 'Sujetos obligados'
    hoja.append(columnas + ['Actualizado por la entidad'])
    for fila in filas:
        clave = clave_de_fila(fila)
        cambios = actualizados.get(clave, {})
        ultima = max(cambios.values()) if cambios else None
        hoja.append([fila.get(c, '') for c in columnas] + [hora_colombia(ultima, '%d/%m/%Y %I:%M %p') if ultima else ''])
        for i, c in enumerate(columnas, start=1):
            if c in cambios:
                hoja.cell(row=hoja.max_row, column=i).fill = marcado
    no_obligados = _leer_no_obligados()
    hoja_no = libro.create_sheet('Sujetos no obligados')
    columnas_no = list(dict.fromkeys(c for f in no_obligados[:1] for c in f)) or ['Código', 'Organización']
    hoja_no.append(columnas_no)
    for fila in no_obligados:
        hoja_no.append([fila.get(c, '') for c in columnas_no])
    hist = libro.create_sheet('Cambios')
    hist.append(['Fecha y hora (Colombia)', 'Código', 'Entidad', 'Dato', 'Valor anterior', 'Valor nuevo', 'Origen', 'Diagnóstico N.°'])
    nombres = {clave_de_fila(f): f.get('Entidad', '') for f in filas}
    for c in DirectorioCambio.query.order_by(DirectorioCambio.id).all():
        hist.append([hora_colombia(c.fecha, '%d/%m/%Y %I:%M %p') if c.fecha else '', c.entidad_clave, nombres.get(c.entidad_clave, ''),
                     c.campo, c.anterior or '', c.nuevo or '', c.origen or '', c.censo_id or ''])
    nota = libro.create_sheet('Notas')
    for linea in ['Directorio de entidades del Consejo Distrital de Archivos de Medellín.',
                  f'Generado el {hora_colombia(datetime.utcnow(), "%d/%m/%Y %I:%M %p")} (hora de Colombia).',
                  'Las celdas en amarillo son datos que la entidad actualizó al guardar su diagnóstico.',
                  'El NIT corresponde al registrado en Administración > Accesos cuando existe; si no, al del directorio base.',
                  'La hoja «Sujetos no obligados» trae las organizaciones a las que se ofrece acompañamiento voluntario; '
                  'no tienen NIT de ingreso al diagnóstico.',
                  'La hoja «Cambios» muestra el historial: valor anterior, valor nuevo, fecha y origen.']:
        nota.append([linea])
    for ws in (hoja, hoja_no, hist):
        for celda in ws[1]:
            celda.font, celda.fill = encabezado, fondo
            celda.alignment = Alignment(vertical='center', wrap_text=True)
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), start=1):
            ancho = max((len(str(c.value or '')) for c in col), default=10)
            ws.column_dimensions[get_column_letter(i)].width = min(max(12, ancho + 2), 45)
    nota.column_dimensions['A'].width = 110
    salida = BytesIO()
    libro.save(salida)
    salida.seek(0)
    return send_file(salida, as_attachment=True, download_name=f'Directorio_entidades_CDA_{hora_colombia(datetime.utcnow(), "%Y-%m-%d")}.xlsx',
                     mimetype=XLSX_MIME)


@app.route('/admin/accesos', methods=['GET', 'POST'])
@admin_required
def admin_accesos():
    if request.method == 'POST':
        accion = request.form.get('accion')
        if accion == 'autorizar':
            correo = request.form.get('correo', '').strip().lower()
            fila = fila_por_clave(request.form.get('entidad', ''))
            if not fila or not re.fullmatch(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+', correo):
                flash('Seleccione la entidad y escriba un correo válido.', 'danger')
            else:
                clave = clave_de_fila(fila)
                a = AccesoEntidad.query.filter_by(correo=correo, entidad_clave=clave).first() or \
                    AccesoEntidad(correo=correo, entidad_clave=clave, entidad_nombre=fila.get('Entidad', ''))
                a.origen, a.activo = 'manual', True
                db.session.add(a)
                db.session.commit()
                flash(f'{correo} quedó autorizado para {a.entidad_nombre}.', 'success')
        elif accion in ('bloquear', 'activar'):
            correo = request.form.get('correo', '').strip().lower()
            clave = request.form.get('entidad', '')
            fila = fila_por_clave(clave)
            a = AccesoEntidad.query.filter_by(correo=correo, entidad_clave=clave).first()
            if a is None and fila:
                a = AccesoEntidad(correo=correo, entidad_clave=clave, entidad_nombre=fila.get('Entidad', ''), origen='directorio')
                db.session.add(a)
            if a:
                a.activo = accion == 'activar'
                db.session.commit()
                flash(f'Acceso de {correo} {"activado" if a.activo else "bloqueado"}.', 'success')
        elif accion == 'nit':
            clave_ent = request.form.get('entidad', '')
            if fila_por_clave(clave_ent) is None:
                abort(404)
            nit = request.form.get('nit', '').strip()[:30]
            if nit and not 6 <= len(nit_base(nit)) <= 10:
                flash('Ingrese un NIT válido, por ejemplo 890905211-1.', 'danger')
            else:
                acc = db.session.get(EntidadAcceso, clave_ent) or EntidadAcceso(entidad_clave=clave_ent)
                acc.nit = nit or None
                acc.actualizado = datetime.utcnow()
                db.session.add(acc)
                db.session.commit()
                flash('NIT guardado.' if nit else 'NIT eliminado.', 'success')
        elif accion == 'restablecer':
            acc = db.session.get(EntidadAcceso, request.form.get('entidad', ''))
            if acc:
                acc.intentos_fallidos, acc.bloqueado_hasta = 0, None
                db.session.commit()
                flash('Se quitó el bloqueo de ingreso.', 'success')
        elif accion == 'clave_inicial':
            acc = db.session.get(EntidadAcceso, request.form.get('entidad', ''))
            if acc:
                acc.clave_personal, acc.preguntas_seguridad, acc.clave_cambiada = None, None, None
                acc.intentos_fallidos, acc.bloqueado_hasta = 0, None
                ControlIntentos.query.filter(ControlIntentos.clave.like(f'recuperar|%|{acc.entidad_clave}')).delete(synchronize_session=False)
                db.session.add(RecuperacionIntento(ip=_ip_cliente()[:64], nit=nit_base((fila_por_clave(acc.entidad_clave) or {}).get('NIT')),
                                                   entidad_clave=acc.entidad_clave, resultado='restablecida por administración'))
                db.session.commit()
                flash('La entidad vuelve a la clave inicial; en su próximo ingreso deberá cambiarla y registrar sus preguntas.', 'success')
        elif accion == 'prueba':
            correo = request.form.get('correo', '').strip()
            try:
                enviar_correo(correo, 'Prueba de correo del micrositio', 'El servicio de correo del micrositio funciona.',
                              '<p>El servicio de correo del micrositio funciona.</p>')
                flash(f'Correo de prueba enviado a {correo}.', 'success')
            except Exception as error:
                app.logger.exception('Falló el correo de prueba')
                flash(f'No se pudo enviar el correo de prueba: {error}', 'danger')
        return redirect(url_for('admin_accesos'))
    registros = {(a.correo, a.entidad_clave): a for a in AccesoEntidad.query.all()}
    filas = []
    for fila in obtener_directorio():
        clave = clave_de_fila(fila)
        correos = [(c, 'directorio') for c in dict.fromkeys(_correos_en(fila.get('Correo Responsable GD', '')))]
        correos += [(a.correo, 'manual') for a in registros.values() if a.entidad_clave == clave and a.origen == 'manual']
        acc = db.session.get(EntidadAcceso, clave)
        filas.append({'clave': clave, 'nombre': fila.get('Entidad', ''), 'sigla': fila.get('Sigla', ''),
                      'nit': fila.get('NIT', ''), 'acceso': acc,
                      'correos': [{'correo': c, 'origen': o, 'registro': registros.get((c, clave))} for c, o in correos]})
    filas.sort(key=lambda f: (bool(f['nit']) if modo_acceso() == 'nit' else bool(f['correos']), f['nombre']))
    nombres = {f['clave']: f['nombre'] for f in filas}
    intentos = [{'fecha': i.fecha, 'ip': i.ip, 'nit': i.nit, 'entidad': nombres.get(i.entidad_clave, ''),
                 'resultado': i.resultado}
                for i in RecuperacionIntento.query.order_by(RecuperacionIntento.id.desc()).limit(100).all()]
    return render_template('admin_accesos.html', filas=filas, servicio=correo_configurado(), modo=modo_acceso(), ahora=datetime.utcnow(),
                           intentos_recuperacion=intentos)


def _sql_default(columna, dialecto):
    """Valor DEFAULT en SQL para una columna nueva, o None si no hay uno fijo."""
    default = columna.default
    if default is None:
        return None
    if getattr(default, 'is_scalar', False):
        valor = default.arg
        if isinstance(valor, bool):
            return 'TRUE' if valor else 'FALSE'
        if isinstance(valor, (int, float)):
            return str(valor)
        if isinstance(valor, str):
            return "'" + valor.replace("'", "''") + "'"
        return None
    # Fechas con default de Python (datetime.utcnow / datetime.now).
    if isinstance(columna.type, db.DateTime):
        return 'CURRENT_TIMESTAMP'
    return None


def sincronizar_esquema():
    """Agrega a cada tabla existente las columnas del modelo que le falten.

    - Columna con valor por defecto fijo: se agrega con ese DEFAULT (y NOT NULL si el
      modelo lo exige); las filas existentes reciben el valor por defecto.
    - Columna sin valor por defecto: se agrega aceptando vacíos, para no fallar con
      filas antiguas.
    - En PostgreSQL, las columnas antiguas que ya no usa el modelo y exigen valor
      (NOT NULL sin DEFAULT) pasan a aceptar vacíos, para que los INSERT nuevos no fallen.
    Nunca se borran tablas, columnas ni registros.
    """
    try:
        inspector = sqlalchemy_inspect(db.engine)
        dialecto = db.engine.dialect
        tablas_existentes = set(inspector.get_table_names())
        for tabla in db.metadata.sorted_tables:
            if tabla.name not in tablas_existentes:
                continue
            columnas_bd = {c['name']: c for c in inspector.get_columns(tabla.name)}
            for columna in tabla.columns:
                if columna.name in columnas_bd:
                    continue
                tipo = columna.type.compile(dialect=dialecto)
                default = _sql_default(columna, dialecto)
                sql = f'ALTER TABLE {tabla.name} ADD COLUMN {columna.name} {tipo}'
                relleno = None
                if default == 'CURRENT_TIMESTAMP':
                    # SQLite no admite un DEFAULT calculado al agregar columnas: se agrega
                    # la columna y se llenan las filas existentes con la fecha actual.
                    # Las filas nuevas reciben la fecha desde el modelo (Python).
                    relleno = f'UPDATE {tabla.name} SET {columna.name} = CURRENT_TIMESTAMP WHERE {columna.name} IS NULL'
                elif default is not None:
                    sql += f' DEFAULT {default}'
                    if not columna.nullable and not columna.primary_key:
                        sql += ' NOT NULL'
                try:
                    with db.engine.begin() as conexion:
                        conexion.exec_driver_sql(sql)
                        if relleno:
                            conexion.exec_driver_sql(relleno)
                    app.logger.warning('Esquema actualizado: %s', sql)
                except Exception:
                    app.logger.exception('No se pudo agregar la columna %s.%s', tabla.name, columna.name)
            if dialecto.name == 'postgresql':
                del_modelo = {c.name for c in tabla.columns}
                for nombre, info in columnas_bd.items():
                    if nombre in del_modelo or info.get('nullable', True) or info.get('default') is not None:
                        continue
                    sql = f'ALTER TABLE {tabla.name} ALTER COLUMN {nombre} DROP NOT NULL'
                    try:
                        with db.engine.begin() as conexion:
                            conexion.exec_driver_sql(sql)
                        app.logger.warning('Esquema actualizado: %s', sql)
                    except Exception:
                        app.logger.exception('No se pudo flexibilizar la columna %s.%s', tabla.name, nombre)
    except Exception:
        app.logger.exception('No se pudo sincronizar el esquema de la base de datos')


with app.app_context():
    db.create_all()
    # Migración compatible: create_all() crea tablas nuevas, pero no agrega columnas a
    # tablas que ya existían (por ejemplo, una tabla creada por una versión anterior en
    # Neon). Aquí se compara cada tabla con su modelo y se agregan las columnas que
    # falten, sin borrar ni modificar datos. Ver sincronizar_esquema().
    sincronizar_esquema()
    # Si el directorio de entidades cambió los códigos, los registros guardados pasan al código nuevo.
    _migrar_claves_directorio()
    # Textos oficiales de las normas, por artículo, que vienen con el micrositio.
    _cargar_textos_incluidos()

    # Recalcula los diagnósticos guardados con la escala vigente (0 – 0,5 – 1), para
    # que el índice guardado coincida con el de la ficha. Solo cambia puntaje_obtenido,
    # variables_aplicables, ima y nivel; las respuestas no se tocan. Aplica al cuestionario
    # V04 (si se ajusta cuestionario.py, los resultados se actualizan) y al formulario de
    # 10 preguntas. Los registros más antiguos (sin q1_politica) se dejan como están.
    try:
        actualizados = 0
        for registro in Censo.query.all():
            try:
                datos = json.loads(registro.respuestas_json or '{}')
            except (TypeError, ValueError):
                continue
            if not isinstance(datos, dict) or not (cq.es_estructurado(datos) or datos.get('q1_politica')):
                continue
            total, aplicables, ima, nivel = calcular_diagnostico_nuevo(datos)
            if (registro.ima, registro.nivel, registro.puntaje_obtenido, registro.variables_aplicables) != (ima, nivel, total, aplicables):
                registro.puntaje_obtenido, registro.variables_aplicables = total, aplicables
                registro.ima, registro.nivel = ima, nivel
                actualizados += 1
        if actualizados:
            db.session.commit()
            app.logger.info('Diagnósticos recalculados con la escala vigente: %s', actualizados)
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudieron recalcular los diagnósticos con la escala vigente')

    # Calcula la huella SHA-256 de los PDF que se cargaron sin ella, para que todos los
    # documentos publicados se puedan verificar. Solo completa el campo vacío.
    try:
        completados = 0
        for modelo in (PublicacionCDA, ConvalidacionCDA):
            for obj in modelo.query.filter(modelo.archivo_nombre.isnot(None), modelo.archivo_hash.is_(None)).all():
                if obj.archivo:
                    obj.archivo_hash = hashlib.sha256(obj.archivo).hexdigest()
                    completados += 1
        if completados:
            db.session.commit()
            app.logger.info('Huellas SHA-256 completadas: %s', completados)
    except Exception:
        db.session.rollback()
        app.logger.exception('No se pudieron completar las huellas SHA-256 de los PDF')


if __name__ == "__main__":
    app.run(debug=os.environ.get("FLASK_DEBUG", "false").lower() == "true")

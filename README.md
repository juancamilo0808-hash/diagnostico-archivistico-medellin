# Consejo Distrital de Archivos Medellín — Python v1

Aplicación web inicial para el Consejo Distrital de Archivos de Medellín.

Incluye el cuestionario de 21 preguntas, secciones A-E, matriz Q6, persistencia SQLite, cálculo IMA y panel administrativo básico.

## Instalación
```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```
Abrir http://127.0.0.1:5000

La base `consejo_cda.db` se crea automáticamente.

### Metodología
IMA = (puntaje obtenido / puntaje máximo aplicable) x 100. N/A se excluye del denominador. Preguntas evaluables: 5, 6, 7, 8, 9, 10, 14, 15, 16, 18 y 19.

Los rangos usados para los niveles corresponden al catálogo de la versión Excel de trabajo: 0–20, >20–40, >40–60, >60–80 y >80–100.

## Contraste con el FURAG

La ficha de administración de cada diagnóstico (`/admin/diagnostico/<id>`) incluye, debajo de
«Resultados por componente», la sección **Contraste con el FURAG**. Compara, componente por
componente del Modelo de Gestión Documental y Administración de Archivos (MGDA), el resultado del
diagnóstico de la entidad con su resultado en la política de Gestión Documental de la Medición del
Desempeño Institucional (FURAG, Función Pública).

- **Quién lo ve:** solo la administración. La entidad no ve esta sección en su ficha ni en su resultado.
- **Qué diagnósticos:** solo los hechos con el cuestionario vigente (`cuestionario.py`). Los del
  formulario anterior no tienen resultados por componente comparables.
- **Qué muestra:** el IDI (Índice de Desempeño Institucional), el puntaje de la política de Gestión
  Documental y una tabla con el porcentaje del diagnóstico, el índice FURAG, la diferencia en puntos
  (diagnóstico − FURAG) y una lectura:

  | Diferencia | Lectura |
  |---|---|
  | 15 puntos o menos | Coherente |
  | Más de 15 puntos por encima | El diagnóstico da más alto que el FURAG: revisar evidencias |
  | Más de 15 puntos por debajo | El diagnóstico da más bajo que el FURAG: revisar respuestas |
  | Falta uno de los dos datos | Sin dato para comparar |

  El umbral de 15 puntos está en la constante `UMBRAL_CONTRASTE_FURAG` de `furag.py`.
- **Carácter orientativo:** el FURAG es un índice estadístico de 0 a 100 y el diagnóstico es un
  porcentaje de cumplimiento; una diferencia grande indica dónde verificar, no un error.

### Archivo de datos: `furag_gestion_documental.csv`

Está junto a `app.py`, con una fila por entidad y estas columnas:

`Código; Entidad; NIT; Vigencia; IDI; Gestión documental; Estratégico; Administración de archivos;
Procesos de la gestión documental; Tecnológico; Cultural; Fuente`

- Viene precargado con las 145 entidades del directorio (`directorio_entidades.csv`) y los puntajes
  vacíos, para llenarlos a medida que se tengan los resultados.
- Se puede editar en Excel y guardar como CSV: acepta separador `;` o `,` y decimales con coma
  (`72,4`) o con punto. Una celda vacía significa «sin dato».
- **Cómo se vincula cada diagnóstico con su fila:** primero por código CDA (`CDA-001`); si no hay
  código, por nombre normalizado (sin tildes, mayúsculas ni signos); por último por NIT, solo si ese
  NIT no lo comparten varias entidades del archivo (varias usan el NIT del Distrito, 890.905.211-1).
- **Dependencias de la Administración central** (grupo «Dependencia de la Administración central» del
  directorio): no reportan FURAG por separado. Si su fila no tiene puntajes, se comparan con la fila
  de la Alcaldía de Medellín (`CDA-001`) y la ficha lo aclara.
- Si una entidad no tiene fila, la ficha lo indica y explica cómo agregarla. Después de editar el
  archivo, súbalo al repositorio; la herramienta lo vuelve a leer sola cuando cambia.

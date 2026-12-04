"""Versión en inglés de las páginas principales del micrositio.

Las páginas traducidas tienen su propia plantilla (templates/en/). El menú, la barra superior y el pie
usan el filtro «t», que devuelve el texto en inglés cuando la página está en inglés.
"""

# Página en español → página en inglés (y al revés), para el selector de idioma y el menú.
PAGINAS_EN = {
    'index': 'en_inicio',
    'servicios_en_linea': 'en_servicios',
    'transparencia': 'en_transparencia',
    'accesibilidad': 'en_accesibilidad',
}
PAGINAS_ES = {v: k for k, v in PAGINAS_EN.items()}

TEXTOS_EN = {
    # Barra superior y accesibilidad
    'Saltar al contenido principal': 'Skip to main content',
    'Buscar en el micrositio': 'Search the site (in Spanish)',
    'Buscar': 'Search',
    'Administración': 'Administration',
    'Accesibilidad': 'Accessibility',
    'Opciones de accesibilidad': 'Accessibility options',
    'Reducir el tamaño del texto': 'Decrease text size',
    'Aumentar el tamaño del texto': 'Increase text size',
    'Alto contraste': 'High contrast',
    'Subrayar enlaces': 'Underline links',
    'Restablecer': 'Reset',
    'Declaración de accesibilidad': 'Accessibility statement',
    'Idioma': 'Language',
    'Portal Único del Estado colombiano GOV.CO (abre en una pestaña nueva)': 'GOV.CO, the single portal of the Colombian State (opens in a new tab)',
    # Menú
    'Menú principal': 'Main menu',
    'Abrir menú': 'Open menu',
    'Sistema Distrital': 'District System',
    'Diagnóstico': 'Assessment',
    'Servicios en línea': 'Online services',
    'Normatividad': 'Regulations',
    'Patrimonio': 'Heritage',
    'Bienes de interés cultural (BIC-CDA)': 'Archives of cultural interest (BIC-CDA)',
    'Archivos de derechos humanos': 'Human rights archives',
    'Transparencia': 'Transparency',
    'Transparencia y acceso a la información': 'Transparency and access to information',
    'Actas del Consejo': 'Council minutes',
    'Listado de TRD y TVD convalidadas': 'Validated TRD and TVD list',
    'Reglamento interno': 'Internal rules',
    'Planes e informes': 'Plans and reports',
    'Ayuda': 'Help',
    'en español': 'in Spanish',
    # Pie de página
    'Alcaldía de Medellín · Distrito de Ciencia, Tecnología e Innovación': 'Medellín City Hall · District of Science, Technology and Innovation',
    'Correo electrónico institucional:': 'Institutional email:',
    'Dirección:': 'Address:',
    'Centro Administrativo Distrital (CAD), Calle 44 N.º 52-165, código postal 050015, Medellín, Antioquia':
        'District Administrative Center (CAD), Calle 44 N.º 52-165, postal code 050015, Medellín, Antioquia, Colombia',
    'Teléfonos:': 'Phone numbers:',
    'Línea de atención a la ciudadanía': 'Citizen service line',
    'Conmutador': 'Switchboard',
    'Horario de atención:': 'Office hours:',
    'Lunes a jueves: 7:30 a. m. - 12:00 m. y 1:30 p. m. - 5:00 p. m. · Viernes hasta las 4:00 p. m.':
        'Monday to Thursday: 7:30 a.m. – 12:00 p.m. and 1:30 p.m. – 5:00 p.m. · Fridays until 4:00 p.m. (Colombia time, UTC−5)',
    'Enlaces de pie de página': 'Footer links',
    'PQRSD de la Alcaldía': 'City Hall requests and complaints (PQRSD)',
    'Política de tratamiento de datos': 'Personal data policy',
    'Términos y condiciones': 'Terms and conditions',
    'Mapa del sitio': 'Site map',
}

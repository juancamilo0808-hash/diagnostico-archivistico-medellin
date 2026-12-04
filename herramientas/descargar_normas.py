"""Descarga de prueba de textos oficiales de normas (se ejecuta en GitHub Actions)."""
import json, os, re, sys, time
sys.path.insert(0, '.')
import normas_texto as nt

AGN = 'https://normativa.archivogeneral.gov.co/'
MT = 'https://normograma.mintic.gov.co/mintic/compilacion/docs/'
CANDIDATAS = {
    'Ley 1409 de 2010': [AGN + 'ley-1409-de-2010/', MT + 'ley_1409_2010.htm'],
    'Ley 527 de 1999': [AGN + 'ley-527-de-1999/', MT + 'ley_0527_1999.htm'],
    'Ley 1437 de 2011': [AGN + 'ley-1437-de-2011/', MT + 'ley_1437_2011.htm'],
    'Ley 1755 de 2015': [AGN + 'ley-1755-de-2015/', MT + 'ley_1755_2015.htm'],
    'Ley 2080 de 2021': [AGN + 'ley-2080-de-2021/', MT + 'ley_2080_2021.htm'],
    'Decreto 1081 de 2015': [AGN + 'decreto-1081-de-2015/', MT + 'decreto_1081_2015.htm'],
    'Ley 397 de 1997': [AGN + 'ley-397-de-1997/', MT + 'ley_0397_1997.htm'],
    'Ley 1185 de 2008': [AGN + 'ley-1185-de-2008/', MT + 'ley_1185_2008.htm'],
    'Ley 1448 de 2011': [AGN + 'ley-1448-de-2011/', MT + 'ley_1448_2011.htm'],
    'Decreto 1083 de 2015': [AGN + 'decreto-1083-de-2015/', MT + 'decreto_1083_2015.htm'],
    'Decreto 1074 de 2015': [AGN + 'decreto-1074-de-2015/', MT + 'decreto_1074_2015.htm'],
    'Decreto 1078 de 2015': [AGN + 'decreto-1078-de-2015/', MT + 'decreto_1078_2015.htm'],
    'Decreto 2106 de 2019': [AGN + 'decreto-2106-de-2019/', MT + 'decreto_2106_2019.htm'],
    'Ley 80 de 1989': [AGN + 'ley-80-de-1989/', MT + 'ley_0080_1989.htm'],
    'Circular 004 de 2003': [AGN + 'circular-004-de-2003/'],
    'Circular Externa 005 de 2012': [AGN + 'circular-externa-005-de-2012/'],
    'Circular Externa 004 de 2023': [AGN + 'circular-externa-004-de-2023/', AGN + 'circular-004-de-2023/'],
    'Circular Externa 007 de 2025 (Colombia Compra Eficiente)': [MT + 'circular_ancp_0007_2025.htm',
                                                                 'https://normativa.colpensiones.gov.co/colpensiones/compilacion/docs/circular_ancp_0007_2025.htm'],
    'Índice de circulares AGN': [AGN + 'inicio/circulares/'],
    'Índice normativo AGN': [AGN + 'indice-normativo/'],
}
os.makedirs('salida/crudos', exist_ok=True)
informe = []
for norma, urls in CANDIDATAS.items():
    clave = re.sub(r'[^a-z0-9]+', '_', nt._plano(norma)).strip('_')[:50]
    for i, url in enumerate(urls):
        base = f'salida/crudos/{clave}_{i}'
        fila = {'norma': norma, 'url': url, 'archivo': base}
        t = time.time()
        try:
            datos = nt.descargar(url)
            fila['estado'] = f'ok {len(datos)} bytes en {time.time() - t:.1f} s'
            open(base, 'wb').write(datos)
            texto = nt.extraer_texto(datos, url.split('?')[0])
            open(base + '.txt', 'w', encoding='utf-8').write(texto)
            arts = nt.dividir_articulos(texto)
            fila['articulos'] = len(arts)
            fila['muestra'] = [a['numero'] for a in arts[:4]] + [a['numero'] for a in arts[-3:]]
        except Exception as e:
            fila['estado'] = f'FALLA {type(e).__name__}: {str(e)[:200]}'
        print(json.dumps(fila, ensure_ascii=False), flush=True)
        informe.append(fila)
json.dump(informe, open('salida/informe.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

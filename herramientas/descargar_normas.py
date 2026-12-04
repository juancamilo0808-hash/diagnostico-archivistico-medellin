"""Descarga de prueba de textos oficiales de normas (se ejecuta en GitHub Actions)."""
import json, os, re, sys, time
sys.path.insert(0, '.')
import normas_texto as nt

AGN = 'https://normativa.archivogeneral.gov.co/'
MT = 'https://normograma.mintic.gov.co/mintic/compilacion/docs/'
CANDIDATAS = {
    'Circular 012 de 2004': [AGN + 'circular-012-de-2004-2/'],
    'Circular Externa 001 de 2006': [AGN + 'circular-externa-001-de-2006/'],
    'Circular Externa 003 de 2010': [AGN + 'circular-externa-0003-de-2010/'],
    'Circular Externa 002 de 2012': [AGN + 'circular-externa-002-de-2012/'],
    'Circular Externa 001 de 2015': [AGN + 'circular-externa-001-de-2015/'],
    'Circular Externa 003 de 2015': [AGN + 'circular-externa-003-de-2015/'],
    'Circular Externa 001 de 2018': [AGN + 'circular-externa-001/', AGN + 'circular-externa-001-de-2018/'],
    'Circular Externa 001 de 2019': [AGN + 'circular-externa-001-de-2019/'],
    'Circular Externa 001 de 2020': [AGN + 'circular-externa-001-de-2020-1/'],
    'Circular Externa 002 de 2020': [AGN + 'circular-externa-002-de-2020-2/'],
    'Circular Externa 001 de 2021': [AGN + 'circular-externa-001-de-2021-1/'],
    'Circular Externa 002 de 2021': [AGN + 'circular-externa-002-de-2021/', AGN + 'circular-externa-002-de-2021-1/'],
    'Ley 1755 de 2015': [AGN + 'ley-1755-de-2015-2/'],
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

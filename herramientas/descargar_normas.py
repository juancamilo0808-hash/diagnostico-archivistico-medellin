"""Descarga de prueba de los textos oficiales de las normas (se ejecuta en GitHub Actions)."""
import json, os, re, subprocess, sys, time
sys.path.insert(0, '.')
import normas_texto as nt

EXTRA = {
    'Ley 594 de 2000': [('AGN página', 'https://normativa.archivogeneral.gov.co/ley-594-de-2000/'),
                        ('Función Pública PDF', nt._FP + 'norma_pdf.php?i=4275')],
    'Ley 1712 de 2014': [('AGN página', 'https://normativa.archivogeneral.gov.co/ley-1712-de-2014/'),
                         ('Función Pública PDF', nt._FP + 'norma_pdf.php?i=56882')],
    'Decreto 1080 de 2015': [('AGN página', 'https://normativa.archivogeneral.gov.co/decreto-1080-de-2015/')],
    'Acuerdo No. 001 de 2024': [('AGN página', 'https://normativa.archivogeneral.gov.co/acuerdo-no-001-del-2024/')],
}
UA = 'Mozilla/5.0 (compatible; MicrositioCDA-Medellin/1.0)'
os.makedirs('salida/crudos', exist_ok=True)
informe = []
PRUEBA = {
    'Ley 1581 de 2012': [('Secretaría del Senado', 'http://www.secretariasenado.gov.co/senado/basedoc/ley_1581_2012.html'),
                         ('Secretaría del Senado https', 'https://www.secretariasenado.gov.co/senado/basedoc/ley_1581_2012.html'),
                         ('Alcaldía de Bogotá', 'https://www.alcaldiabogota.gov.co/sisjur/normas/Norma1.jsp?i=49981'),
                         ('MinTIC normograma', 'https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_1581_2012.htm')],
    'Ley 594 de 2000': [('MinTIC normograma', 'https://normograma.mintic.gov.co/mintic/compilacion/docs/ley_0594_2000.htm')],
}
for norma, fuentes in PRUEBA.items():
    clave = re.sub(r'[^a-z0-9]+', '_', nt._plano(norma)).strip('_')
    for i, (nombre, url) in enumerate(fuentes):
        base = f'salida/crudos/{clave}_{i}'
        fila = {'norma': norma, 'fuente': nombre, 'url': url, 'archivo': base}
        t = time.time()
        try:
            datos = nt.descargar(url)
            fila['urllib'] = f'ok {len(datos)} bytes en {time.time() - t:.1f} s; inicio {datos[:12]!r}'
            open(base, 'wb').write(datos)
            texto = nt.extraer_texto(datos, url.split('?')[0])
            open(base + '.txt', 'w', encoding='utf-8').write(texto)
            arts = nt.dividir_articulos(texto)
            fila['articulos'] = len(arts)
            fila['numeros'] = [a['numero'] for a in arts]
            json.dump(arts, open(base + '.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=0)
        except Exception as e:
            fila['urllib'] = f'FALLA {type(e).__name__}: {str(e)[:300]} ({time.time() - t:.1f} s)'
        r = subprocess.run(['curl', '-sS', '-L', '-m', '90', '-A', UA, '-o', '/dev/null', '-w',
                            '%{http_code} %{size_download} %{content_type} ssl=%{ssl_verify_result} t=%{time_total}', url],
                           capture_output=True, text=True)
        fila['curl'] = (r.stdout + ' ' + r.stderr).strip()[:400]
        print(json.dumps({k: v for k, v in fila.items() if k != 'numeros'}, ensure_ascii=False), flush=True)
        informe.append(fila)
json.dump(informe, open('salida/informe.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

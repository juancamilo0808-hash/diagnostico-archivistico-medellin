"""Descarga del Decreto 1080 de 2015 actualizado y del Decreto 2358 de 2019 desde Función Pública (GitHub Actions).
Función Pública no envía su certificado intermedio: se descarga desde la dirección que indica el propio certificado
(Authority Information Access) y se verifica la conexión con la cadena completa."""
import json, os, re, subprocess, sys
sys.path.insert(0, '.')
import normas_texto as nt


def run(cmd):
    return subprocess.run(cmd, shell=True, capture_output=True, text=True)


os.makedirs('salida/crudos', exist_ok=True)
informe = []
PAQUETE_CA = '/etc/ssl/certs/ca-certificates.crt'
for host in ['www.funcionpublica.gov.co', 'www.suin-juriscol.gov.co']:
    r = run(f'echo | openssl s_client -connect {host}:443 -servername {host} 2>/dev/null | openssl x509 -outform PEM > /tmp/{host}.pem; '
            f'openssl x509 -in /tmp/{host}.pem -noout -text | grep -A3 "Authority Information Access"')
    m = re.search(r'CA Issuers - URI:(\S+)', r.stdout)
    fila = {'host': host, 'aia': m.group(1) if m else None}
    if m:
        run(f'curl -sSL -m 60 -o /tmp/{host}.inter "{m.group(1)}"')
        run(f'(openssl x509 -inform DER -in /tmp/{host}.inter -out /tmp/{host}.inter.pem 2>/dev/null || '
            f' openssl x509 -in /tmp/{host}.inter -out /tmp/{host}.inter.pem 2>/dev/null || '
            f' openssl pkcs7 -inform DER -print_certs -in /tmp/{host}.inter -out /tmp/{host}.inter.pem)')
        run(f'cat {PAQUETE_CA} /tmp/{host}.inter.pem > /tmp/bundle_{host}.pem')
        fila['intermedio'] = run(f'openssl x509 -in /tmp/{host}.inter.pem -noout -subject -issuer').stdout.strip()
    informe.append(fila)
    print(json.dumps(fila), flush=True)

FP = 'https://www.funcionpublica.gov.co/eva/gestornormativo/'
AGN = 'https://normativa.archivogeneral.gov.co/'
CANDIDATAS = {
    'Constitución Política de Colombia': ['https://normograma.mintic.gov.co/mintic/compilacion/docs/constitucion_politica_1991.htm',
                                          FP + 'norma.php?i=4125'],
    'Resolución 031 de 2017': ['https://normograma.mintic.gov.co/mintic/compilacion/docs/resolucion_centro_memoria_historica_0031_2017.htm',
                               'https://normograma.mincultura.gov.co/compilacion/docs/resolucion_centro_memoria_historica_0031_2017.htm',
                               'https://www.unidadvictimas.gov.co/wp-content/uploads/Documentos/resoluciones/RESOLUCI%c3%93N_31_2017.pdf'],
}
AGENTE = 'Mozilla/5.0 (compatible; consulta-normativa/1.0)'
for norma, urls in CANDIDATAS.items():
    clave = re.sub(r'[^a-z0-9]+', '_', nt._plano(norma)).strip('_')
    for i, url in enumerate(urls):
        host = url.split('/')[2]
        base = f'salida/crudos/{clave}_fp{i}'
        r = run(f'curl -sS -L -m 180 -A "{AGENTE}" '
                f'-o {base} -w "%{{http_code}} %{{size_download}} %{{content_type}}" "{url}"')
        fila = {'norma': norma, 'url': url, 'curl': (r.stdout + ' ' + r.stderr).strip()[:300]}
        if os.path.exists(base) and os.path.getsize(base) > 1000:
            texto = nt.extraer_texto(open(base, 'rb').read(), url.split('?')[0] + '.html')
            open(base + '.txt', 'w', encoding='utf-8').write(texto)
            fila['articulos'] = len(nt.dividir_articulos(texto))
        print(json.dumps(fila, ensure_ascii=False), flush=True)
        informe.append(fila)
json.dump(informe, open('salida/informe.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

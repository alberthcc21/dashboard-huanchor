"""Baja del portal del COES las reprogramaciones diarias y guarda, por cada una,
el promedio del costo marginal de la barra Santa Rosa (columna
"Cmg Santa Rosa YUPANA(US$/MWh)" del archivo Reprog_DDMMX.xlsx).

Página: https://www.coes.org.pe/Portal/Operacion/ProgOperacion/RprogDiarioOp
Resultado: datos/costos_marginales/cmg_coes.csv (se agregan solo las que faltan).
Uso: python scripts/coes_cmg.py [dias_hacia_atras]   (por defecto 7)
"""
import csv, datetime as dt, html as htmllib, io, re, sys, urllib.parse, urllib.request
from pathlib import Path

import openpyxl

BASE = 'https://www.coes.org.pe/Portal/browser/'
RAIZ = 'Operación/Programa de Operación/Reprograma Diario Operación/'
COLUMNA = 'Cmg Santa Rosa YUPANA(US$/MWh)'
CSV = Path(__file__).resolve().parent.parent / 'datos' / 'costos_marginales' / 'cmg_coes.csv'
UA = {'User-Agent': 'Mozilla/5.0 (dashboard C.H. Huanchor)'}


def http(url, data=None):
    req = urllib.request.Request(url, data=data, headers=UA)
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


def listar(carpeta):
    """Devuelve las rutas (carpetas y archivos) que el explorador del COES muestra en `carpeta`."""
    body = urllib.parse.urlencode({'baseDirectory': RAIZ, 'url': carpeta}).encode()
    html = http(BASE + 'vistadatos', body).decode('utf-8', 'replace')
    return sorted({htmllib.unescape(x) for x in re.findall(r"openBlob\('([^']+)'", html)})


def promedio_santa_rosa(xlsx):
    ws = openpyxl.load_workbook(io.BytesIO(xlsx), data_only=True, read_only=True).worksheets[0]
    col = None
    vals = []
    for row in ws.iter_rows(values_only=True):
        if col is None:
            if COLUMNA in row:
                col = row.index(COLUMNA)
        elif col < len(row) and isinstance(row[col], (int, float)):
            vals.append(float(row[col]))
    if col is None:
        raise ValueError(f'no se encontró la columna "{COLUMNA}"')
    if not vals:
        raise ValueError('la columna no tiene valores')
    return sum(vals) / len(vals), len(vals)


def main(dias=7):
    hechos = set()
    if CSV.exists():
        hechos = {(x['fecha'], x['reprog']) for x in csv.DictReader(open(CSV, encoding='utf-8'))}
    nuevos, hoy = [], dt.date.today()
    for k in range(dias, -1, -1):
        d = hoy - dt.timedelta(days=k)
        meses = [m for m in listar(f'{RAIZ}{d.year}/') if re.search(rf'/{d.month:02d}_[^/]+/$', m)]
        if not meses:
            continue
        dia = [x for x in listar(meses[0]) if x.endswith(f'/Día {d.day:02d}/')]
        if not dia:
            continue
        for carpeta in listar(dia[0]):
            m = re.search(r'/Reprog (\d{4})([A-Z])/$', carpeta)
            if not m or (d.isoformat(), m.group(2)) in hechos:
                continue
            archivo = f'{carpeta}Reprog_{m.group(1)}{m.group(2)}.xlsx'
            try:
                prom, n = promedio_santa_rosa(http(BASE + 'download?url=' + urllib.parse.quote(archivo, safe='')))
            except Exception as e:  # una reprogramación mala no detiene las demás
                print(f'AVISO {d} {m.group(2)}: {e}')
                continue
            nuevos.append({'fecha': d.isoformat(), 'reprog': m.group(2), 'prom_usd_mwh': f'{prom:.4f}', 'intervalos': n})
            print(f'{d} reprog {m.group(2)}: {prom:.3f} US$/MWh ({n} intervalos)')
    if nuevos:
        CSV.parent.mkdir(parents=True, exist_ok=True)
        nuevo_archivo = not CSV.exists()
        with open(CSV, 'a', newline='', encoding='utf-8') as f:
            wr = csv.DictWriter(f, ['fecha', 'reprog', 'prom_usd_mwh', 'intervalos'])
            if nuevo_archivo:
                wr.writeheader()
            wr.writerows(nuevos)
    print(f'{len(nuevos)} reprogramaciones nuevas')


if __name__ == '__main__':
    main(int(sys.argv[1]) if len(sys.argv) > 1 else 7)

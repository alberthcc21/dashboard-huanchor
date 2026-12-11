"""Liquidación mensual de Regulación Primaria de Frecuencia (RPF, PR-21) del COES.

Fuente: https://www.coes.org.pe/Portal/mercadomayorista/liquidaciones
  02 Servicios Complementarios e Inflexibilidades Operativas / Liquidaciones LSCIO / AAAA / MM Mes /
  1. Servicios Complementarios / RPF / Salidas.zip
Guarda en datos/rpf/:
  rpf_huanchor.csv  -> fecha, unidad, periodo, cumplimiento, incentivo, cargo, transferido (S/)
  rpf_empresas.csv  -> mes, empresa, neto (S/), del Reporte Resumen
Uso: python scripts/coes_rpf.py            (baja los meses que falten)
     python scripts/coes_rpf.py CARPETA MES  (lee los xlsx de Salidas ya descomprimidos, MES = AAAA-MM)
"""
import csv, datetime as dt, html as htmllib, io, re, sys, urllib.parse, urllib.request, zipfile
from pathlib import Path

import openpyxl

BASE = 'https://www.coes.org.pe/Portal/browser/'
RAIZ = 'Mercado Mayorista/Liquidaciones del MME/'
LSCIO = RAIZ + '02 Servicios Complementarios e Inflexibilidades Operativas/Liquidaciones LSCIO/'
DIR = Path(__file__).resolve().parent.parent / 'datos' / 'rpf'
EMPRESA = 'HUANCHOR'
ARCH = {'cumplimiento': 'Cumplimiento_', 'incentivo': 'Incentivo_Incumplimiento_', 'cargo': 'Cargo_Incumplimiento_',
        'transferido': 'Cumplimiento_Transferido_'}
UA = {'User-Agent': 'Mozilla/5.0 (dashboard C.H. Huanchor)'}


def http(url, data=None):
    with urllib.request.urlopen(urllib.request.Request(url, data=data, headers=UA), timeout=120) as r:
        return r.read()


def listar(carpeta):
    body = urllib.parse.urlencode({'baseDirectory': RAIZ, 'url': carpeta}).encode()
    return sorted({htmllib.unescape(x) for x in re.findall(r"openBlob\('([^']+)'", http(BASE + 'vistadatos', body).decode('utf-8', 'replace'))})


def hoja(contenido):
    return openpyxl.load_workbook(io.BytesIO(contenido), data_only=True, read_only=True).worksheets[0]


def extraer(archivos):
    """archivos: {nombre_xlsx: bytes} de Salidas. Devuelve (filas de Huanchor, neto por empresa)."""
    def buscar(pref):
        n = [k for k in archivos if re.match(re.escape(pref) + r'\d{4}\.', Path(k).name)]  # 'Cumplimiento_' no debe tomar 'Cumplimiento_Transferido_'
        if not n:
            raise ValueError(f'falta el archivo {pref}*.xlsx')
        return archivos[n[0]]
    datos = {}
    for campo, pref in ARCH.items():
        rows = list(hoja(buscar(pref)).iter_rows(values_only=True))
        h = next(i for i, x in enumerate(rows) if x and 'Empresa' in x)
        cols = rows[h]
        c0 = cols.index('Empresa')
        fechas = [(j, v) for j, v in enumerate(cols) if isinstance(v, str) and re.fullmatch(r'\d\d/\d\d/\d{4}', v)]
        for x in rows[h + 1:]:
            if x and EMPRESA in str(x[c0]).upper():
                unidad, periodo = str(x[c0 + 2]).strip(), int(x[c0 + 3])
                for j, f in fechas:
                    d, m, a = f.split('/')
                    k = (f'{a}-{m}-{d}', unidad, periodo)
                    datos.setdefault(k, {})[campo] = x[j] if isinstance(x[j], (int, float)) else None
    if not datos:
        raise ValueError(f'no hay filas de {EMPRESA}')
    filas = [{'fecha': f, 'unidad': u, 'periodo': p, **{c: v.get(c) for c in ARCH}} for (f, u, p), v in sorted(datos.items())]
    emp = []
    rows = list(hoja(buscar('Reporte_Resumen_')).iter_rows(values_only=True))
    h = next(i for i, x in enumerate(rows) if x and 'Empresa' in x)
    c0 = rows[h].index('Empresa')
    for x in rows[h + 1:]:
        if x and x[c0] and isinstance(x[c0 + 1], (int, float)):
            emp.append({'empresa': str(x[c0]).strip(), 'neto': x[c0 + 1]})
    return filas, emp


def guardar(mes, filas, emp):
    DIR.mkdir(parents=True, exist_ok=True)
    for nombre, nuevas, campos, clave in (('rpf_huanchor.csv', filas, ['fecha', 'unidad', 'periodo', *ARCH], 'fecha'),
                                          ('rpf_empresas.csv', [{'mes': mes, **e} for e in emp], ['mes', 'empresa', 'neto'], 'mes')):
        p = DIR / nombre
        viejas = [r for r in csv.DictReader(open(p, encoding='utf-8'))] if p.exists() else []
        viejas = [r for r in viejas if not r[clave].startswith(mes)]  # el mes se reemplaza completo (reliquidaciones)
        with open(p, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, campos)
            w.writeheader()
            w.writerows(viejas + nuevas)


def meses_hechos():
    p = DIR / 'rpf_empresas.csv'
    return {r['mes'] for r in csv.DictReader(open(p, encoding='utf-8'))} if p.exists() else set()


def main():
    hechos, hoy = meses_hechos(), dt.date.today()
    for anio in (hoy.year - 1, hoy.year):
        if f'{anio}/' not in {x[len(LSCIO):] for x in listar(LSCIO)}:
            continue
        for carpeta_mes in listar(f'{LSCIO}{anio}/'):
            m = re.search(r'/(\d\d) [^/]+/$', carpeta_mes)
            mes = f'{anio}-{m.group(1)}' if m else None
            # el mes recién publicado puede reliquidarse: se vuelve a bajar el último mes disponible
            if not mes or (mes in hechos and mes != max(hechos)):
                continue
            sc = [x for x in listar(carpeta_mes) if 'Servicios Complementarios' in x]
            rpf = [x for x in listar(sc[0]) if x.rstrip('/').endswith('RPF')] if sc else []
            zipp = [x for x in listar(rpf[0]) if x.endswith('Salidas.zip')] if rpf else []
            if not zipp:
                continue
            try:
                z = zipfile.ZipFile(io.BytesIO(http(BASE + 'download?url=' + urllib.parse.quote(zipp[0], safe=''))))
                filas, emp = extraer({n: z.read(n) for n in z.namelist() if n.lower().endswith('.xlsx')})
            except Exception as e:  # un mes malo no detiene los demás
                print(f'AVISO RPF {mes}: {e}')
                continue
            guardar(mes, filas, emp)
            print(f'RPF {mes}: {len(filas)} registros de {EMPRESA}, {len(emp)} empresas')


if __name__ == '__main__':
    if len(sys.argv) == 3:
        filas, emp = extraer({p.name: p.read_bytes() for p in Path(sys.argv[1]).glob('*.xlsx')})
        guardar(sys.argv[2], filas, emp)
        print(f'RPF {sys.argv[2]}: {len(filas)} registros, {len(emp)} empresas')
    else:
        main()

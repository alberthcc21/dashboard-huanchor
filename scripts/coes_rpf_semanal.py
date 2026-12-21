"""Evaluación semanal de RPF (PR-21) del COES para las unidades de Huanchor.

Fuente: https://www.coes.org.pe/Portal/PostOperacion/Informes/ReservaRotanteRPF
  Post Operación / Informes / Reserva Rotante para Regulación Primaria de Frecuencia / AAAA / MM_MES / SEMANA nn / SEMANAnn.xlsx
  (una hoja "DÍA dd" por día; una semana operativa que cruza de mes aparece en las carpetas de los dos meses)
Actualiza datos/rpf/rpf_semanal.csv (una fila por fecha, periodo y unidad).
Uso: python scripts/coes_rpf_semanal.py                       (baja las semanas nuevas y las 2 últimas)
     python scripts/coes_rpf_semanal.py ARCHIVO.xlsx AAAA-MM N (lee un SEMANANN.xlsx ya descargado)
"""
import csv, datetime as dt, html as htmllib, io, re, sys, urllib.parse
from pathlib import Path

import openpyxl

from coes_rpf import BASE, http

RAIZ = 'Post Operación/Informes/Reserva Rotante para Regulación Primaria de Frecuencia/'
CSV = Path(__file__).resolve().parent.parent / 'datos' / 'rpf' / 'rpf_semanal.csv'
CAMPOS = ['fecha', 'semana', 'periodo', 'unidad', 'estatismo', 'banda_muerta', 'constante_tiempo', 'r2', 'rpns',
          'incumplimiento', 'consistencia_mhz', 'inconsistencia', 'inconsist_31d', 'observacion']
# columna de la hoja DÍA -> campo del CSV (se busca por el inicio del encabezado)
COLS = {'ESTATISMO': 'estatismo', 'BANDA MUERTA': 'banda_muerta', 'CONSTANTE DE TIEMPO': 'constante_tiempo',
        'COEFICIENTE DE DETERMINACI': 'r2', 'RPNS': 'rpns', 'INCUMPLIMIENTO DEL D': 'incumplimiento',
        'CONSISTENCIA DEL D': 'consistencia_mhz', '¿CORRESPONDE INCONSISTENCIA': 'inconsistencia',
        'NÚMERO INCONSISTENCIAS': 'inconsist_31d', 'OBSERVACI': 'observacion'}
PERIODOS = ['Base', 'Media', 'Punta']


def listar(carpeta):
    body = urllib.parse.urlencode({'baseDirectory': RAIZ, 'url': carpeta}).encode()
    return sorted({htmllib.unescape(x) for x in re.findall(r"openBlob\('([^']+)'", http(BASE + 'vistadatos', body).decode('utf-8', 'replace'))})


def num(v):
    if isinstance(v, (int, float)):
        v = round(float(v), 4)
        return str(int(v)) if v == int(v) else str(v)
    return '' if v in (None, '---') else str(v).strip()


def procesar(contenido, anio, mes, semana):
    """Devuelve las filas de Huanchor (G1/G2) de todas las hojas 'DÍA dd' del SEMANAnn.xlsx."""
    wb = openpyxl.load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    filas = []
    for ws in wb.worksheets:
        m = re.fullmatch(r'D[ÍI]A (\d\d)', ws.title.strip())
        if not m:
            continue
        rows = list(ws.iter_rows(values_only=True))
        cab = [re.sub(r'\s+', ' ', str(c or '')).strip().upper() for c in rows[0]]
        idx = {campo: next(i for i, c in enumerate(cab) if c.startswith(pref.upper())) for pref, campo in COLS.items()}
        fecha = dt.date(anio, mes, int(m.group(1))).isoformat()
        for x in rows[1:]:
            g = re.search(r'HUANCHOR G(\d)', str(x[2] or '').upper())
            if g and x[0] in PERIODOS:
                filas.append({'fecha': fecha, 'semana': semana, 'periodo': x[0], 'unidad': 'G' + g.group(1),
                              **{campo: num(x[i]) for campo, i in idx.items()}})
    if not filas:
        raise ValueError('no se encontraron filas de Huanchor')
    return filas


def guardar(filas):
    previas = list(csv.DictReader(open(CSV, encoding='utf-8'))) if CSV.exists() else []
    nuevas = {x['fecha'] for x in filas}
    todo = [x for x in previas if x['fecha'] not in nuevas] + [{k: str(x[k]) for k in CAMPOS} for x in filas]
    todo.sort(key=lambda x: (x['fecha'], x['unidad'], PERIODOS.index(x['periodo'])))
    with open(CSV, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, CAMPOS, lineterminator='\r\n')
        w.writeheader()
        w.writerows(todo)


def main():
    hoy = dt.date.today()
    previas = list(csv.DictReader(open(CSV, encoding='utf-8'))) if CSV.exists() else []
    hechas = {(x['fecha'][:7], x['semana']) for x in previas}
    pendientes = []  # (año, mes, semana, carpeta de la semana)
    anios = {hoy.year, (hoy.replace(day=1) - dt.timedelta(days=1)).year}
    for anio in sorted(anios):
        for cm in listar(f'{RAIZ}{anio}/'):
            mm = re.search(r'/(\d\d)_[^/]+/$', cm)
            if not mm or (anio, int(mm.group(1))) < ((hoy.replace(day=1) - dt.timedelta(days=1)).year, (hoy.replace(day=1) - dt.timedelta(days=1)).month):
                continue  # solo el mes anterior y el actual
            for cs in listar(cm):
                ms = re.search(r'SEMANA (\d+)/$', cs)
                if ms:
                    pendientes.append((anio, int(mm.group(1)), ms.group(1), cs))
    pendientes.sort()
    # se vuelven a leer las 2 últimas semanas por si el COES las corrige; las demás solo si faltan
    for anio, mes, sem, cs in [p for i, p in enumerate(pendientes) if i >= len(pendientes) - 2 or (f'{p[0]}-{p[1]:02d}', p[2]) not in hechas]:
        try:
            xl = [x for x in listar(cs) if x.lower().endswith('.xlsx')]
            filas = procesar(http(BASE + 'download?url=' + urllib.parse.quote(xl[0], safe='')), anio, mes, sem)
        except Exception as e:  # una semana mala no detiene las demás
            print(f'AVISO RPF semanal S{sem} {anio}-{mes:02d}: {e}')
            continue
        guardar(filas)
        print(f'RPF semanal S{sem} {anio}-{mes:02d}: {len(filas)} registros')


if __name__ == '__main__':
    if len(sys.argv) == 4:
        a, m = map(int, sys.argv[2].split('-'))
        guardar(procesar(Path(sys.argv[1]).read_bytes(), a, m, sys.argv[3]))
        print('ok')
    else:
        main()

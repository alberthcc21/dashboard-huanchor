"""Lee todos los formatos de datos/ y genera los JSON del dashboard en site/data/.

Se reconstruye todo desde cero en cada corrida: el histórico es la suma de los
archivos guardados en datos/. Si un archivo mensual se vuelve a subir con el
mismo nombre, reemplaza al anterior; los días repetidos se quedan con el último
archivo leído (orden alfabético de la ruta).
"""
import calendar, csv, datetime as dt, hashlib, io, json, re, shutil, struct, sys, warnings, zipfile
from pathlib import Path

import openpyxl
from PIL import Image

warnings.filterwarnings('ignore')  # openpyxl avisa por imágenes WMF que no usamos
ROOT = Path(__file__).resolve().parent.parent
DATOS, OUT = ROOT / 'datos', ROOT / 'site' / 'data'
POT_EFECTIVA_MW = 18.36  # Potencia efectiva de la central (hoja mensual del resumen semanal)
avisos = []
MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO',
         'SETIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']


def num(x):
    if isinstance(x, bool):
        return None
    if isinstance(x, (int, float)):
        return float(x)
    if isinstance(x, str):
        try:
            return float(re.sub(r'\s+', '', x).replace(',', '.'))
        except ValueError:
            return None
    return None


def iso(x):
    return x.strftime('%Y-%m-%d') if isinstance(x, (dt.datetime, dt.date)) else None


def r(x, n=3):
    return None if x is None else round(x, n)


def files(sub, *ext):
    d = DATOS / sub
    return sorted(p for p in d.rglob('*') if p.suffix.lower() in ext and not p.name.startswith('~$')) if d.exists() else []


def load(p):
    try:
        return openpyxl.load_workbook(p, data_only=True, read_only=False)
    except ValueError:
        # Algunos meses traen gráficos que openpyxl no acepta (CONTROL DE PARAMETROS ABRIL 2026).
        # Los datos no dependen de los gráficos: se reintenta sin ellos.
        import io, zipfile
        src, buf = zipfile.ZipFile(p), io.BytesIO()
        with zipfile.ZipFile(buf, 'w') as dst:
            for it in src.infolist():
                if not it.filename.startswith(('xl/drawings/', 'xl/charts/')):
                    data = src.read(it)
                    if it.filename.startswith('xl/worksheets/_rels/'):
                        data = re.sub(rb'<Relationship [^>]*/drawing"[^>]*/>', b'', data)
                    elif it.filename.startswith('xl/worksheets/sheet'):
                        data = re.sub(rb'<drawing [^>]*/>', b'', data)
                    dst.writestr(it, data)
        return openpyxl.load_workbook(buf, data_only=True, read_only=False)


def find(ws, pred, rows=None, cols=None):
    for row in ws.iter_rows(min_row=rows[0] if rows else 1, max_row=rows[1] if rows else ws.max_row,
                            max_col=cols or ws.max_column):
        for c in row:
            if isinstance(c.value, str) and pred(c.value.strip()):
                return c.row, c.column
    return None


def safe(fn, p):
    try:
        return fn(p)
    except Exception as e:  # un archivo malo no debe tumbar todo el dashboard
        avisos.append(f'{p.relative_to(DATOS)}: no se pudo leer ({type(e).__name__}: {e})')
        return None


# ---------------------------------------------------------------- reporte semanal
def leer_semanal(p):
    out = []
    for ws in load(p):
        m = re.match(r'SEMANA (\d+)$', ws.title.strip())
        if not m:
            continue
        g = {}
        for row in ws.iter_rows(min_row=1, max_row=60, max_col=12):
            for c in row:
                t = c.value.strip() if isinstance(c.value, str) else ''
                v = lambda k: num(ws.cell(c.row, k).value)
                if t == 'Huanchor G1' and 'g1' not in g:
                    g['g1'], g['md1'] = v(4), v(3)
                elif t == 'Huanchor G2' and 'g2' not in g:
                    g['g2'], g['md2'] = v(4), v(3)
                elif t.startswith('SEIN- SE. SAN MATEO') and 'sm' not in g and v(4) is not None:
                    g['sm'], g['mdsm'] = v(4), v(3)
                elif t.startswith('Perdida de energía (%)') and 'perd' not in g:
                    g['perd'] = v(3)
                elif 'rango' not in g and re.match(r'\d\d/\d\d/\d{4} al \d\d/\d\d/\d{4}', t):
                    g['rango'] = t
        q, vol = [], None
        for rr in range(28, ws.max_row + 1):
            if isinstance(ws.cell(rr, 2).value, dt.datetime) and ws.cell(rr, 3).value == 'RIMAC':
                if num(ws.cell(rr, 4).value) is not None:
                    q.append(num(ws.cell(rr, 4).value))
                vol = num(ws.cell(rr, 10).value) if num(ws.cell(rr, 10).value) is not None else vol
        if g.get('g1') is None:
            avisos.append(f'{p.name} {ws.title}: sin energía de G1, se omite')
            continue
        out.append({'semana': int(m.group(1)), 'rango': g.get('rango', ''),
                    'g1_mwh': r(g['g1'] / 1000, 2), 'g2_mwh': r((g.get('g2') or 0) / 1000, 2),
                    'total_mwh': r((g['g1'] + (g.get('g2') or 0)) / 1000, 2),
                    'sanmateo_mwh': r((g.get('sm') or 0) / 1000, 2), 'perdida_pct': r(g.get('perd')),
                    'md_sanmateo_mw': r((g.get('mdsm') or 0) / 1000), 'q_rimac_m3s': r(sum(q) / len(q)) if q else None,
                    'yura_vol_util_mmc': vol})
    return out


# ------------------------------------------- registro diario mensual (Resumen Diario)
def leer_registro_mensual(p):
    wb = load(p)
    ws = wb['Resumen Diario']
    y = re.search(r'(20\d\d)', p.name)
    mes = next((i + 1 for i, m in enumerate(MESES) if m in p.name.upper()), None) or int(num(ws['A2'].value) or 0)
    if not y or not mes:
        raise ValueError('no se reconoce mes/año en el nombre del archivo')
    out = []
    # Días ya registrados: hasta el último con generación. Así una parada (de una unidad o total) se muestra con 0,
    # pero los días futuros del mes en curso, que el formato trae en 0, no.
    ult = max((num(ws.cell(rr, 2).value) or 0 for rr in range(7, 38)
               if (num(ws.cell(rr, 5).value) or 0) + (num(ws.cell(rr, 6).value) or 0) > 0), default=0)
    for rr in range(7, 38):
        d = num(ws.cell(rr, 2).value)
        g1, g2 = num(ws.cell(rr, 5).value), num(ws.cell(rr, 6).value)
        if not d or d > ult or d > calendar.monthrange(int(y.group(1)), mes)[1]:
            continue
        g1, g2 = g1 or 0, g2 or 0
        vol = num(ws.cell(rr, 3).value)
        fecha = f'{y.group(1)}-{mes:02d}-{int(d):02d}'
        out.append({'fecha': fecha, 'g1_mwh': r(g1, 2), 'g2_mwh': r(g2, 2), 'total_mwh': r(g1 + (g2 or 0), 2),
                    'sanmateo_mwh': r(num(ws.cell(rr, 13).value), 2),
                    'md_g1_mw': r(num(ws.cell(rr, 17).value)), 'md_g2_mw': r(num(ws.cell(rr, 18).value)),
                    'md_total_mw': r(num(ws.cell(rr, 19).value)),
                    'react_imp_mvarh': r((num(ws.cell(rr, 7).value) or 0) + (num(ws.cell(rr, 8).value) or 0), 2),
                    'react_exp_mvarh': r((num(ws.cell(rr, 9).value) or 0) + (num(ws.cell(rr, 10).value) or 0), 2),
                    'vol_turb_mm3': r(vol),
                    # El caudal se calcula del volumen: la columna "Caudal Turbinado" de la hoja Caudales
                    # trae el factor de planta x10 (error de fórmula en el formato).
                    'q_turb_m3s': r(vol * 1e6 / 86400) if vol else None,
                    'fp_pct': r((g1 + (g2 or 0)) / (POT_EFECTIVA_MW * 24) * 100, 2)})
    return out


def leer_resumen_mensual(p):
    """RESUMEN MENSUAL DEL REGISTRO MES <MES> AAAA.xlsx: respaldo para meses sin el registro mensual completo."""
    ws = load(p).worksheets[0]
    out = []
    for row in ws.iter_rows(min_row=5, max_col=12, values_only=True):
        f, g1, g2 = iso(row[0]), num(row[1]), num(row[2])
        if not f or (g1 is None and g2 is None):
            continue
        g1, g2 = g1 or 0, g2 or 0
        out.append({'fecha': f, 'g1_mwh': r(g1, 2), 'g2_mwh': r(g2, 2), 'total_mwh': r(g1 + g2, 2),
                    'sanmateo_mwh': r(num(row[4]), 2), 'md_g1_mw': r(num(row[5])), 'md_g2_mw': r(num(row[6])),
                    'md_total_mw': r(num(row[7])), 'q_turb_m3s': r(num(row[11])),
                    'fp_pct': r((g1 + g2) / (POT_EFECTIVA_MW * 24) * 100, 2)})
    # El formato trae en 0 los días del mes aún sin llenar: se descartan los posteriores al último con generación,
    # igual que en leer_registro_mensual. Una parada en medio del mes sí se conserva con 0.
    ult = max((x['fecha'] for x in out if x['total_mwh'] > 0), default='')
    return [x for x in out if x['fecha'] <= ult]


def leer_hojas_dia(p):
    """Hojas DD-MM del registro mensual de operación: potencia cada 15 min, horas de operación, CMg y eventos del día."""
    out = []
    for ws in load(p).worksheets:
        if not re.fullmatch(r'\d\d-\d\d', ws.title.strip()):
            continue
        fecha = iso(ws['B5'].value)
        if not fecha:
            continue
        pot = []
        for rr in range(11, 107):
            h = num(ws.cell(rr, 1).value)
            if h is None:
                continue
            hh, mm = int(h), round((h - int(h)) * 100)  # el formato escribe 0.15 = 00:15, 1.3 = 01:30
            pot.append([f'{hh:02d}:{mm:02d}', r((num(ws.cell(rr, 2).value) or 0) / 1000), r((num(ws.cell(rr, 7).value) or 0) / 1000)])
        ev = []
        for rr in range(137, ws.max_row + 1):
            t, desc = ws.cell(rr, 1).value, ws.cell(rr, 2).value
            if isinstance(desc, str) and desc.strip():
                ev.append({'fecha': fecha, 'hora': t.strftime('%H:%M:%S') if hasattr(t, 'strftime') else str(t or ''), 'descripcion': desc.strip()})
        if not any(a or b for _, a, b in pot) and not ev:  # día aún sin llenar
            continue
        hrs = lambda rr: [r(num(ws.cell(rr, 3).value), 2), r(num(ws.cell(rr, 4).value), 2)]
        out.append({'fecha': fecha, 'pot': pot, 'eventos': ev, 'cmg_usd_mwh': r(num(ws['L130'].value)),
                    'h_operacion': hrs(130), 'h_mantenimiento': hrs(131), 'h_falla_ext': hrs(132), 'h_falla_int': hrs(133)})
    return out


# ---------------------------------- registro diario GEN-PRO-01-R2 (comparativo + eventos)
def leer_registro_dia(p):
    ws = load(p).worksheets[0]
    fecha = iso(ws['F5'].value)
    if not fecha:
        raise ValueError('sin fecha en F5')
    fila = lambda texto: find(ws, lambda t: t.startswith(texto), cols=4)
    mensual = None
    h = find(ws, lambda t: t == 'ENE', rows=(40, 60))
    if h:
        meses = [ws.cell(h[0], h[1] + i).value for i in range(12)]
        val = lambda lab: [r(num(ws.cell(fila(lab)[0], h[1] + i).value)) for i in range(12)] if fila(lab) else [None] * 12
        mensual = {'anio': int(fecha[:4]), 'meses': meses, 'real_gwh': val('Energía generada ' + fecha[:4]),
                   'proy_gwh': val('Energía Proyectada'), 'anterior_gwh': val(f'Energía generada {int(fecha[:4]) - 1}'),
                   'sein_gwh': val('Energia Entregada al SEIN')}
        gp = fila('Generada  /  Proyectada Mensual')  # el formato ajusta el mes en curso a los días transcurridos
        mensual['gen_proy_pct'] = [r(num(ws.cell(gp[0], h[1] + i).value) * 100, 2) if gp and num(ws.cell(gp[0], h[1] + i).value) else None for i in range(13)]
    ev = []
    it = find(ws, lambda t: t == 'ITEM', rows=(100, ws.max_row))
    if it:
        for rr in range(it[0] + 1, ws.max_row + 1):
            desc = ws.cell(rr, 6).value
            if desc:
                ev.append({'fecha': fecha, 'hora': str(ws.cell(rr, 4).value or ''), 'descripcion': str(desc).strip()})
    v = lambda c: num(ws[c].value)
    pct = lambda c: r(v(c) * 100, 2) if v(c) is not None and v(c) <= 1.5 else r(v(c), 2)  # unas celdas vienen en fracción y otras en %
    dia = {'fecha': fecha, 'turno_noche': ws['K6'].value, 'turno_dia': ws['K7'].value,
           'max_g1_mw': r(v('G10')), 'max_g2_mw': r(v('K10')), 'max_total_mw': r(v('P10')),
           'g1_mwh': r(v('G11'), 2), 'g2_mwh': r(v('K11'), 2), 'total_mwh': r(v('P11'), 2),
           'acum_g1_mwh': r(v('G12'), 1), 'acum_g2_mwh': r(v('K12'), 1), 'acum_total_mwh': r(v('P12'), 1),
           'disp_g1_pct': pct('G13'), 'disp_g2_pct': pct('K13'), 'disp_mes_g1_pct': pct('G14'), 'disp_mes_g2_pct': pct('K14'),
           'fp_dia_pct': pct('P13'), 'fp_mes_pct': pct('P14'), 'cmg_usd_mwh': r(v('R13')),
           'gen_proy_dia_pct': pct('I64'),
           'q_bocatoma': r(v('G69')), 'q_turbinado': r(v('J69')), 'q_ecologico': r(v('N69')), 'q_rio_mes': r(v('Q69'))}
    return {'fecha': fecha, 'mensual': mensual, 'eventos': ev, 'dia': dia}


# ------------------------------------------------------- control de parámetros G1/G2
def leer_parametros(p):
    out, lim = [], {}
    wb = load(p)
    # Nombre de cada fila según el código del sensor (col B), para recuperar filas cuyo nombre fue borrado en alguna hoja
    codigo = lambda v: re.sub(r'\s+', '', str(v or ''))
    nombres = {}
    for ws in wb:
        if re.fullmatch(r'\d\d', ws.title.strip()):
            for rr in range(5, 21):
                lab = ws.cell(rr, 1).value
                if isinstance(lab, str) and lab.strip() and codigo(ws.cell(rr, 2).value):
                    nombres.setdefault(codigo(ws.cell(rr, 2).value), lab.strip())
    for ws in wb:
        if not re.fullmatch(r'\d\d', ws.title.strip()):
            continue
        fecha = iso(ws['B2'].value)
        horas = [num(ws.cell(4, c).value) for c in range(3, 14)]
        if not fecha or None in horas:
            continue
        for rr in range(5, 21):
            lab = ws.cell(rr, 1).value
            if not isinstance(lab, str) or not lab.strip():
                lab = nombres.get(codigo(ws.cell(rr, 2).value))
                if not lab:
                    continue
            g1 = [num(ws.cell(rr, c).value) for c in range(3, 14)]
            g2 = [num(ws.cell(rr, c).value) for c in range(14, 25)]
            if not any(v for v in g1 + g2):  # día aún sin llenar
                continue
            for h, a, b in zip(horas, g1, g2):
                if not a and not b:  # hora sin llenar (las fórmulas del formato dan 0)
                    continue
                out.append({'fecha': fecha, 'hora': int(h), 'parametro': lab.strip(),
                            'unidad': str(ws.cell(rr, 2).value or '').strip(), 'g1': r(a), 'g2': r(b)})
        for rr in (22, 23):  # filas de alarma y disparo
            for c in range(1, 25):
                t = ws.cell(rr, c).value
                if isinstance(t, str) and t.startswith(('Alarma', 'Disparo')):
                    v = next((num(ws.cell(rr, k).value) for k in range(c + 1, c + 6) if num(ws.cell(rr, k).value) is not None), None)
                    lim[t.strip()] = v
    return out, lim


# -------------------------------------------------------------- temperatura trafos
def leer_trafos(p):
    ws = load(p).worksheets[0]
    fecha = iso(ws['F1'].value)
    # La fecha del nombre manda: en ~20 archivos de 2026 la celda F1 quedó con la del día anterior (formato copiado)
    m = re.search(r'(\d{1,2})\.(\d{1,2})\.(\d{4}|\d{2})(?!\d)', p.name)
    if m:
        a = int(m.group(3)) + (2000 if len(m.group(3)) == 2 else 0)
        nombre = f'{a:04d}-{int(m.group(2)):02d}-{int(m.group(1)):02d}'
        if fecha and fecha != nombre:
            avisos.append(f'{p.name}: F1 dice {fecha}, se usa la fecha del nombre')
        fecha = nombre
    horas = [ws.cell(6, c).value for c in range(6, 14)]
    if not fecha:
        raise ValueError('sin fecha en F1 ni en el nombre')
    out, equipo = [], None
    for rr in range(7, min(ws.max_row, 80) + 1):  # algunos archivos declaran 1 millón de filas vacías
        equipo = ws.cell(rr, 3).value or equipo
        lab = ws.cell(rr, 5).value
        if not isinstance(lab, str) or not lab.strip():
            lab = ws.cell(rr, 4).value  # formato hasta mayo 2026: el nombre de la medición va en la columna D
            if not isinstance(lab, str) or lab.strip().upper() in ('PIROMETRO', 'HORA', ''):
                continue
        for h, c in zip(horas, range(6, 14)):
            v = num(ws.cell(rr, c).value)
            if v is not None and h is not None:
                hh = h.strftime('%H:%M') if isinstance(h, dt.time) else str(h)
                out.append({'fecha': fecha, 'hora': hh, 'equipo': equipo or '-', 'medicion': re.sub(r'\s+', ' ', lab.replace(' - ', ' ')).strip(), 'valor': r(v, 2)})
    lim = {'alarma_aceite': num(ws['F3'].value), 'alarma_devanado': num(ws['F4'].value)}
    return out, lim


# ------------------------------------------------------------ hidrología COES/Senamhi
def leer_hidrologia(p):
    wb = load(p)
    cau = []
    if 'RESUMEN' in wb.sheetnames:
        ws = wb['RESUMEN']
        for rr in range(5, 40):
            f, boc = iso(ws.cell(rr, 2).value), num(ws.cell(rr, 5).value)
            if f and boc:
                cau.append({'fecha': f, 'q_turbinado': r(num(ws.cell(rr, 3).value)),
                            'q_vertido': r(num(ws.cell(rr, 4).value)), 'q_bocatoma': r(boc)})
    sen = {}
    for ws in wb:
        if ws.title.lower().startswith('hidrol') and isinstance(ws['G2'].value, dt.datetime):
            base = ws['G2'].value
            pr = find(ws, lambda t: t.startswith('Prom. Diario'), cols=10)
            if pr:
                for c in range(8, 40):
                    d, v = num(ws.cell(4, c).value), num(ws.cell(pr[0], c).value)
                    if d and v:
                        sen[f'{base.year}-{base.month:02d}-{int(d):02d}'] = r(v)
    for x in cau:
        x['q_senamhi'] = sen.pop(x['fecha'], None)
    cau += [{'fecha': f, 'q_senamhi': v} for f, v in sen.items()]
    return cau


# ----------------------------------------------------- potencia por segundo (CSV COES)
def leer_csv_segundo(p):
    rows = list(csv.reader(open(p, encoding='utf-8-sig')))
    fr = next(x for x in rows[:8] if x and x[0].startswith('FECHA'))
    fecha = f'{int(fr[1]):04d}-{int(fr[2]):02d}-{int(fr[3]):02d}'
    data = [x for x in rows if x and x[0].count(':') == 2 and len(x) >= 5]
    if len(data) < 3600:
        raise ValueError(f'solo {len(data)} filas')
    if len(data) != 86400:
        avisos.append(f'{p.name}: {len(data)} segundos (se esperaban 86 400)')
    by = {}
    for x in data:
        by.setdefault(x[0][:5], []).append([float(v) for v in x[1:5]])
    mins = [{'hora': k, 'g1_mw': r(sum(a[0] for a in v) / len(v)), 'g1_hz': r(sum(a[1] for a in v) / len(v)),
             'g2_mw': r(sum(a[2] for a in v) / len(v)), 'g2_hz': r(sum(a[3] for a in v) / len(v))} for k, v in sorted(by.items())]
    col = lambda i: [float(x[i]) for x in data]
    res = {'fecha': fecha, 'segundos': len(data), 'g1_mwh': r(sum(col(1)) / 3600, 2), 'g2_mwh': r(sum(col(3)) / 3600, 2),
           'g1_max_mw': max(col(1)), 'g2_max_mw': max(col(3)), 'hz_min': min(col(2) + col(4)), 'hz_max': max(col(2) + col(4))}
    return fecha, mins, res


# ------------------------------------------------------------- costos marginales
def leer_cmg_manual(p):
    ws = load(p).worksheets[0]
    out = []
    for rr in range(7, 40):
        f = iso(ws.cell(rr, 2).value)
        for i, c in enumerate(range(3, 11)):
            v = num(ws.cell(rr, c).value)
            if f and v:
                out.append({'fecha': f, 'reprog': 'ABCDEFGH'[i], 'prom_usd_mwh': r(v), 'intervalos': None, 'fuente': p.name})
    return out


def leer_cmg_csv(p):
    return [{'fecha': x['fecha'], 'reprog': x['reprog'], 'prom_usd_mwh': r(float(x['prom_usd_mwh'])),
             'intervalos': int(x['intervalos']) if x.get('intervalos') else None, 'fuente': 'COES web'}
            for x in csv.DictReader(open(p, encoding='utf-8'))]


# ------------------------------------------ factor de planta histórico (resumen semanal)
def leer_resumen_fp(p):
    out = {}
    for ws in load(p):
        m = re.match(r'([A-Z]+)\s+(20\d\d)$', ws.title.strip())
        if not m or ws.cell(11, 2).value != 'Energía REAL (MWh)':
            continue
        for c in range(3, 37):
            f, real = ws.cell(9, c).value, num(ws.cell(11, c).value)
            # Algunas hojas traen columnas con totales mensuales: solo se aceptan valores posibles en un día.
            if isinstance(f, dt.datetime) and real and real <= POT_EFECTIVA_MW * 24 * 1.1:
                out.setdefault(iso(f), {'fecha': iso(f)}).update({'total_mwh': r(real, 2), 'fp_pct': r((num(ws.cell(12, c).value) or 0) * 100, 2)})
    return list(out.values())


# ------------------------------------- volumen Yuracmayo por semana y año (resumen semanal)
def leer_descarga_yuracmayo(p):
    """DESCARGA YURACMAYO <MES> AAAA.xlsx: caudal de descarga horario y volumen diario (mmc).
    El mes sale del nombre: los títulos internos del formato no siempre se actualizan."""
    m = re.search(r'(' + '|'.join(MESES) + r')\s+(\d{4})', p.stem.upper())
    if not m:
        raise ValueError('no se reconoce mes/año en el nombre del archivo')
    anio, mes = int(m.group(2)), MESES.index(m.group(1)) + 1
    ws = load(p).worksheets[0]
    fila = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value in ('HORA', 'VOLUMEN')}
    out = []
    for d in range(1, calendar.monthrange(anio, mes)[1] + 1):
        hs = [num(ws.cell(r, d + 1).value) for r in range(fila['HORA'] + 1, fila['HORA'] + 25)]  # filas 01:00 ... 24:00
        horas = [h for h in hs if h is not None]
        vol = num(ws.cell(fila['VOLUMEN'], d + 1).value)
        if horas or vol is not None:
            out.append({'fecha': f'{anio}-{mes:02d}-{d:02d}', 'q_descarga': r(sum(horas) / len(horas)) if horas else None, 'vol_mmc': r(vol),
                        'h': [None if h is None else round(h, 3) for h in hs]})
    return out


def leer_yuracmayo(p):
    wb = load(p)
    if 'Yuracmayo' not in wb.sheetnames:
        return None
    ws = wb['Yuracmayo']
    anios = {}
    for rr in range(70, 95):  # bloque de años: col AE = año, AF..CF = semanas 1..53
        a = ws.cell(rr, 31).value
        if isinstance(a, int) and 2000 < a < 2100 and a not in anios:
            vals = [num(ws.cell(rr, c).value) for c in range(32, 85)]
            anios[a] = [r(x) if x else None for x in vals]  # 0 = semana sin dato
    band = [[r(num(ws.cell(rr, c).value)) for c in (27, 28, 29)] for rr in range(96, 149)]  # P10, P50, P90
    return {'anios': [{'anio': a, 'vol_mmc': v} for a, v in sorted(anios.items())],
            'p10': [b[0] for b in band], 'p50': [b[1] for b in band], 'p90': [b[2] for b in band]}


# ------------------------------------------------ reporte a gerencia (horas hombre, SST, MA, RS, fotos)
def emf_a_png(b):
    """PNG del mapa de bits que Excel guarda dentro de un EMF (registro 81, STRETCHDIBITS); None si no lo tiene.
    shortcut: solo 24/32 bits sin comprimir, que es lo que traen los reportes; ampliar si sale el aviso de fotos EMF."""
    o = 0
    while o + 8 <= len(b):
        tipo, tam = struct.unpack_from('<II', b, o)
        if tipo == 81:
            ini, n_cab, bits, n_bits = struct.unpack_from('<4I', b, o + 48)
            cab = b[o + ini:o + ini + n_cab]
            if struct.unpack_from('<H', cab, 14)[0] in (24, 32) and struct.unpack_from('<I', cab, 16)[0] == 0:
                bmp = b'BM' + struct.pack('<IHHI', 14 + n_cab + n_bits, 0, 0, 14 + n_cab) + cab + b[o + bits:o + bits + n_bits]
                buf = io.BytesIO(); Image.open(io.BytesIO(bmp)).convert('RGB').save(buf, 'PNG')
                return buf.getvalue()
        if tam < 8:
            break
        o += tam
    return None


def con_fotos_emf(p):
    """El .xlsx con sus fotos EMF pasadas a PNG: openpyxl descarta las EMF."""
    z = zipfile.ZipFile(p)
    if not any(n.lower().endswith('.emf') for n in z.namelist()):
        return p
    sal, malas = io.BytesIO(), 0
    with zipfile.ZipFile(sal, 'w') as w:
        for n in z.namelist():
            b = z.read(n)
            if n.lower().endswith('.emf'):
                png = emf_a_png(b)
                malas += png is None
                b = png or b
            w.writestr(n, b)
    if malas:
        avisos.append(f'{p.name}: {malas} fotos EMF no se pudieron leer y no se muestran')
    return sal


def fila_foto(ws, a):
    """Fila que ocupa la mayor parte de la foto (puede empezar unos puntos dentro de la fila de arriba)."""
    if not hasattr(a, 'to'):
        return a._from.row + 1
    alto = lambda f: (ws.row_dimensions[f].height or ws.sheet_format.defaultRowHeight or 15) * 12700  # puntos -> EMU
    tramo = lambda f: (a.to.rowOff if f == a.to.row + 1 else alto(f)) - (a._from.rowOff if f == a._from.row + 1 else 0)
    return max(range(a._from.row + 1, a.to.row + 2), key=tramo)


def guardar_foto(img, base):
    """Guarda la foto del Excel como JPEG en site/data/evidencias y devuelve su ruta."""
    (OUT / 'evidencias').mkdir(parents=True, exist_ok=True)
    foto = Image.open(io.BytesIO(img._data())).convert('RGB')
    # quita franjas negras de los bordes: columnas y filas con menos de 5 % de píxeles claros
    w, h = foto.size
    m = foto.convert('L').point(lambda v: 255 if v > 12 else 0)
    cx = m.resize((w, 1), Image.BOX).point(lambda v: 255 if v > 13 else 0).getbbox()
    cy = m.resize((1, h), Image.BOX).point(lambda v: 255 if v > 13 else 0).getbbox()
    if cx and cy:
        foto = foto.crop((cx[0], cy[1], cx[2], cy[3]))
    foto.thumbnail((1600, 1600))  # las fotos del Excel pesan ~1 MB; así la página carga rápido
    buf = io.BytesIO(); foto.save(buf, 'JPEG', quality=88)
    # el nombre lleva un resumen del contenido: si la foto cambia, el navegador no usa la copia vieja
    nombre = f'{base}_{hashlib.md5(buf.getvalue()).hexdigest()[:6]}.jpg'
    (OUT / 'evidencias' / nombre).write_bytes(buf.getvalue())
    return 'evidencias/' + nombre


def leer_salidas(wb, sem):
    """Hoja "Fallas ...": un evento por TIPO (celda combinada para las unidades que salieron juntas), con sus fotos."""
    ws = next((wb[n] for n in wb.sheetnames if 'FALLAS' in n.upper()), None)
    if ws is None:
        return []
    hora = lambda v: v.strftime('%Y-%m-%dT%H:%M') if isinstance(v, dt.datetime) else None
    sal, de = [], {}
    for f in range(3, ws.max_row + 1):
        c = lambda k: ws.cell(f, k).value
        if not c(4) or not hora(c(5)):
            continue
        if c(9) or not sal:
            sal.append({'tipo': str(c(9) or '').strip(), 'descripcion': str(c(8) or '').strip(), 'unidades': [], 'fotos': []})
        sal[-1]['unidades'].append({'unidad': str(c(4)).strip(), 'inicio': hora(c(5)), 'fin': hora(c(6)), 'horas': r(num(c(7))),
                                    'mw': r(num(c(11))), 'mwh': r(num(c(12)))})
        de[f] = sal[-1]
    for i, img in enumerate(ws._images):
        e = de.get(fila_foto(ws, img.anchor))
        if e:
            e['fotos'].append(guardar_foto(img, f'{sem or "x"}_f{i + 1}'))
    for e in sal:
        us = [u['unidad'] for u in e['unidades']]
        if len(us) > 1:
            e['descripcion'] = re.sub(r'la Unidad UG\d', 'las unidades ' + ' y '.join(us), e['descripcion'])
    return sal


def leer_gerencia(p):
    wb = openpyxl.load_workbook(con_fotos_emf(p), data_only=True)
    hh = wb['HH 2026']
    filas = {'hh_huanchor': 4, 'hh_contratistas': 5, 'hh_total': 6, 'accidentabilidad': 7, 'frecuencia': 8, 'severidad': 9}
    meses = []
    for c in range(3, 15):
        f = hh.cell(3, c).value
        if isinstance(f, dt.datetime):
            meses.append({'mes': f.strftime('%Y-%m'), **{k: r(num(hh.cell(i, c).value)) for k, i in filas.items()}})
    fch = lambda v: v.strftime('%d/%m') if isinstance(v, dt.datetime) else str(v or '').strip()
    act = {}
    for k, hoja in (('sst', 'SEGURIDAD'), ('ma', 'AMBIENTAL'), ('rs', 'RESPONSABILIDAD SOCIAL')):
        h = wb[hoja]  # columnas: fecha (B), actividad (C), estado (D); las filas con solo número no tienen actividad
        act[k] = [{'fecha': fch(h.cell(rr, 2).value), 'actividad': str(h.cell(rr, 3).value).strip(), 'estado': str(h.cell(rr, 4).value or '').strip()}
                  for rr in range(4, h.max_row + 1) if h.cell(rr, 3).value not in (None, '')]
    ev, ws = [], wb[next(n for n in wb.sheetnames if 'EVIDENCIAS' in n.upper())]
    ef = p.parent / 'empresas.json'  # empresa que hizo cada actividad (no viene en el Excel): {semana: {comentario: empresa}}
    empresas = json.loads(ef.read_text(encoding='utf-8')) if ef.exists() else {}
    m = re.search(r'S(?:EMANA)?\s*(\d{1,2})\b', p.stem, re.I)
    sem = int(m.group(1)) if m else None
    for i, img in enumerate(ws._images):
        fila = fila_foto(ws, img.anchor)
        nombre = guardar_foto(img, f'{sem or "x"}_{i + 1}')
        com = str(ws.cell(fila, 4).value or '').strip()
        ev.append({'foto': nombre, 'fecha': fch(ws.cell(fila, 2).value), 'comentario': com,
                   'empresa': empresas.get(str(sem), {}).get(com, '')})
    if sem is None and (any(act.values()) or ev):
        avisos.append(f'{p.name}: el nombre no trae la semana (ej. "... S48.xlsx"); sus actividades y fotos no se muestran')
    return {'semana': sem, 'meses': meses, 'actividades': act, 'evidencias': ev, 'salidas': leer_salidas(wb, sem)}


def main():
    if OUT.exists():
        shutil.rmtree(OUT)
    (OUT / 'minuto').mkdir(parents=True)
    w = lambda n, d: json.dump(d, open(OUT / n, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))

    sem = {}
    for p in files('reporte_semanal', '.xlsx'):
        for x in safe(leer_semanal, p) or []:
            sem[x['semana']] = x
    w('semanal.json', sorted(sem.values(), key=lambda x: x['semana']))

    ger = [x for x in (safe(leer_gerencia, p) for p in files('reporte_gerencia', '.xlsx')) if x]
    w('gerencia.json', {'meses': (ger[-1]['meses'] if ger else []), 'reportes': [{k: x[k] for k in ('semana', 'actividades', 'evidencias', 'salidas')} for x in ger if x['semana']]})

    diario = {}
    for p in files('reporte_semanal', '.xlsx'):  # histórico de factor de planta (hojas mensuales)
        for x in safe(leer_resumen_fp, p) or []:
            diario[x['fecha']] = x
    for p in files('resumen_mensual', '.xlsx'):
        for x in safe(leer_resumen_mensual, p) or []:
            diario[x['fecha']] = {**diario.get(x['fecha'], {}), **x}
    for p in files('registro_mensual', '.xlsx'):
        for x in safe(leer_registro_mensual, p) or []:
            diario[x['fecha']] = {**diario.get(x['fecha'], {}), **x}

    yura = None
    for p in files('reporte_semanal', '.xlsx'):
        yura = safe(leer_yuracmayo, p) or yura
    w('yuracmayo.json', yura or {})

    mensual, eventos, dias_reg = None, [], {}
    for p in files('registro_diario', '.xlsx'):
        x = safe(leer_registro_dia, p)
        if x:
            if x['mensual'] and (mensual is None or x['fecha'] >= mensual['_fecha']):
                mensual = {**x['mensual'], '_fecha': x['fecha']}
            eventos = [e for e in eventos if e['fecha'] != x['fecha']] + x['eventos']
            dias_reg[x['fecha']] = x['dia']
    # Días sin el Excel GEN-PRO-01-R2: eventos, horas y potencia salen de las hojas diarias del registro mensual
    (OUT / 'pot15').mkdir(exist_ok=True)
    for p in files('registro_mensual', '.xlsx'):
        for x in safe(leer_hojas_dia, p) or []:
            f = x['fecha']
            w(f'pot15/{f}.json', x['pot'])
            if not any(e['fecha'] == f for e in eventos):
                eventos += x['eventos']
            d = dias_reg.setdefault(f, {'fecha': f})
            for k in ('cmg_usd_mwh', 'h_operacion', 'h_mantenimiento', 'h_falla_ext', 'h_falla_int'):
                if d.get(k) is None:
                    d[k] = x[k]
    # Tabla mensual: real y SEIN = suma de los días del registro; proyectada y año anterior vienen del plan (datos/plan).
    pl = json.loads((DATOS / 'plan' / 'plan_mensual.json').read_text(encoding='utf-8')) if (DATOS / 'plan' / 'plan_mensual.json').exists() else None
    rows = []
    if pl:
        an = str(pl['anio'])
        rows, acu_r, acu_p = [], 0, 0
        for i, m in enumerate(pl['meses']):
            ds = [x for x in diario.values() if x['fecha'][:7] == f'{an}-{i + 1:02d}' and x.get('total_mwh') is not None]
            ult = max((x['fecha'] for x in ds if x['total_mwh'] > 0), default='')  # días futuros del mes en curso vienen en 0
            ds = [x for x in ds if x['fecha'] <= ult]
            real = sum(x['total_mwh'] for x in ds) / 1000 if ds else None
            sein = sum(x.get('sanmateo_mwh') or 0 for x in ds) / 1000 if ds else None
            proy = pl['proy_gwh'][i]
            pp = proy * len(ds) / calendar.monthrange(pl['anio'], i + 1)[1] if proy and ds else None  # proyectada a los días transcurridos
            if real is not None and pp:
                acu_r, acu_p = acu_r + real, acu_p + pp
            rows.append({'mes': m, 'real_gwh': r(real, 3), 'proy_gwh': proy, 'anterior_gwh': pl['anterior_gwh'][i],
                         'sein_gwh': r(sein, 3), 'gen_proy_pct': r(real / pp * 100, 2) if real is not None and pp else None})
        rows.append({'mes': 'TOTAL', 'real_gwh': None, 'proy_gwh': None, 'anterior_gwh': None, 'sein_gwh': None,
                     'gen_proy_pct': r(acu_r / acu_p * 100, 2) if acu_p else None})
    elif mensual:
        rows = [{'mes': m, 'real_gwh': a, 'proy_gwh': b, 'anterior_gwh': c, 'sein_gwh': d, 'gen_proy_pct': e}
                for m, a, b, c, d, e in zip(mensual['meses'] + ['TOTAL'], mensual['real_gwh'] + [None], mensual['proy_gwh'] + [None],
                                            mensual['anterior_gwh'] + [None], mensual['sein_gwh'] + [None], mensual['gen_proy_pct'])]
    w('mensual.json', rows)
    # Proyectada diaria = proyección del mes (tabla Producción mensual del registro diario) / días del mes.
    # No se usa la fila "Energía PROYECTADA" del resumen semanal: en DICIEMBRE 2026 divide entre 30.
    pm = {'anio': pl['anio'], 'proy_gwh': pl['proy_gwh']} if pl else mensual
    if pm:
        for i, gwh in enumerate(pm['proy_gwh']):
            if gwh:
                dias_mes = calendar.monthrange(pm['anio'], i + 1)[1]
                for d in range(1, dias_mes + 1):
                    f = f"{pm['anio']}-{i + 1:02d}-{d:02d}"
                    diario.setdefault(f, {'fecha': f})['proy_mwh'] = r(gwh * 1000 / dias_mes, 2)
    w('diario.json', sorted(diario.values(), key=lambda x: x['fecha']))
    ll = DATOS / 'plan' / 'eventos_lluvia.json'  # eventos de lluvia intensa: se anotan a mano, se marcan en el gráfico de caudal
    w('lluvias.json', json.loads(ll.read_text(encoding='utf-8')) if ll.exists() else [])
    w('registro_dias.json', sorted(dias_reg.values(), key=lambda x: x['fecha']))
    w('eventos.json', sorted(eventos, key=lambda e: e['fecha'], reverse=True))

    par, lim = {}, {}
    for p in files('control_parametros', '.xlsx'):
        res = safe(leer_parametros, p)
        if res:
            for x in res[0]:
                par[(x['fecha'], x['hora'], x['parametro'])] = x
            lim.update(res[1])
    w('parametros.json', sorted(par.values(), key=lambda x: (x['fecha'], x['parametro'], x['hora'])))

    tr, tlim = {}, {}
    for p in files('trafos_dia', '.json'):  # guardados por scripts/resumir_segundo.py
        x = json.load(open(p, encoding='utf-8'))
        for y in x['filas']:
            tr[(y['fecha'], y['hora'], y['equipo'], y['medicion'])] = y
        tlim = x['limites'] or tlim
    for p in files('temperatura_trafos', '.xlsx'):
        res = safe(leer_trafos, p)
        if res:
            for x in res[0]:
                tr[(x['fecha'], x['hora'], x['equipo'], x['medicion'])] = x
            tlim = res[1]
    w('trafos.json', sorted(tr.values(), key=lambda x: (x['fecha'], x['equipo'], x['medicion'], x['hora'])))
    w('limites.json', [{'nombre': k, 'valor': v} for k, v in {**lim, **{'Alarma Temp. Aceite trafo': tlim.get('alarma_aceite'),
                                                                     'Alarma Temp. Devanado trafo': tlim.get('alarma_devanado')}}.items()])

    hid = {}
    for p in files('hidrologia_coes', '.xlsx'):
        for x in safe(leer_hidrologia, p) or []:
            hid[x['fecha']] = {**hid.get(x['fecha'], {}), **{k: v for k, v in x.items() if v is not None}}
    w('caudales.json', sorted(hid.values(), key=lambda x: x['fecha']))

    yd = {}
    for p in files('descarga_yuracmayo', '.xlsx'):
        for x in safe(leer_descarga_yuracmayo, p) or []:
            yd[x['fecha']] = x
    # Control: en ENERO 2026 la fila VOLUMEN trae el caudal turbinado. Si un mes calza con el turbinado, su volumen no se usa.
    for mes in {f[:7] for f in yd}:
        dd = [f for f in yd if f.startswith(mes) and yd[f]['vol_mmc'] is not None and hid.get(f, {}).get('q_turbinado') is not None]
        if dd and sum(abs(yd[f]['vol_mmc'] - hid[f]['q_turbinado']) < 0.01 for f in dd) > len(dd) / 2:
            print(f'Yuracmayo {mes}: VOLUMEN igual al caudal turbinado, se descarta')
            for f in dd:
                yd[f]['vol_mmc'] = None
    w('yuracmayo_diario.json', sorted(yd.values(), key=lambda x: x['fecha']))

    resumen_seg, idx = [], []
    for p in files('potencia_minuto', '.json'):  # resúmenes guardados por scripts/resumir_segundo.py
        x = json.load(open(p, encoding='utf-8'))
        w(f"minuto/{x['resumen']['fecha']}.json", x['minutos'])
        resumen_seg.append(x['resumen'])
    for p in files('potencia_segundo', '.csv'):
        res = safe(leer_csv_segundo, p)
        if res:
            fecha, mins, info = res
            w(f'minuto/{fecha}.json', mins)
            resumen_seg = [x for x in resumen_seg if x['fecha'] != fecha] + [info]
    w('segundo_resumen.json', sorted(resumen_seg, key=lambda x: x['fecha']))

    rep = {}
    for p in files('costos_marginales', '.xlsx'):
        for x in safe(leer_cmg_manual, p) or []:
            rep[(x['fecha'], x['reprog'])] = x
    for p in files('costos_marginales', '.csv'):  # lo bajado de la web del COES manda
        for x in safe(leer_cmg_csv, p) or []:
            rep[(x['fecha'], x['reprog'])] = x
    w('cmg_reprog.json', sorted(rep.values(), key=lambda x: (x['fecha'], x['reprog'])))
    dias = {}
    for x in rep.values():
        dias.setdefault(x['fecha'], []).append(x['prom_usd_mwh'])
    w('cmg.json', [{'fecha': f, 'usd_mwh': r(sum(v) / len(v)), 'reprogramaciones': len(v)} for f, v in sorted(dias.items())])

    # RPF (PR-21): liquidación mensual del COES, bajada por scripts/coes_rpf.py
    leer = lambda n: list(csv.DictReader(open(DATOS / 'rpf' / n, encoding='utf-8'))) if (DATOS / 'rpf' / n).exists() else []
    fl = lambda v: float(v) if v not in (None, '') else None
    w('rpf.json', [{'fecha': x['fecha'], 'unidad': x['unidad'], 'periodo': int(x['periodo']), 'cumplimiento': fl(x['cumplimiento']),
                    'incentivo': fl(x['incentivo']), 'cargo': fl(x['cargo']), 'transferido': fl(x['transferido'])} for x in leer('rpf_huanchor.csv')])
    # evaluación semanal RPF (Post Operación > Reserva Rotante RPF); vacío = '---' en el Excel del COES
    num = ('semana', 'estatismo', 'banda_muerta', 'constante_tiempo', 'r2', 'rpns', 'incumplimiento', 'consistencia_mhz', 'inconsistencia', 'inconsist_31d')
    w('rpf_semanal.json', [{**x, **{c: (fl(x[c]) if x[c] != '' else None) for c in num}, 'semana': int(x['semana'])} for x in leer('rpf_semanal.csv')])
    w('rpf_empresas.json', [{'mes': x['mes'], 'empresa': x['empresa'], 'neto': fl(x['neto'])} for x in leer('rpf_empresas.csv')])

    w('meta.json', {'generado': dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds'), 'avisos': avisos,
                    'archivos': len([p for p in DATOS.rglob('*') if p.is_file() and p.name != '.gitkeep'])})
    print(f'listo: {len(sem)} semanas, {len(diario)} días, {len(par)} lecturas de parámetros, '
          f'{len(tr)} de trafos, {len(rep)} reprogramaciones, {len(resumen_seg)} días por segundo')
    for a in avisos:
        print('AVISO:', a)


if __name__ == '__main__':
    main()

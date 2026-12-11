"""Prueba sin internet de coes_rpf: portal simulado que entrega el Salidas.zip real de noviembre 2026."""
import csv, io, sys, tempfile, zipfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'scripts'))
import coes_rpf as c

SAL = Path(sys.argv[1] if len(sys.argv) > 1 else '/tmp/sal')
buf = io.BytesIO()
with zipfile.ZipFile(buf, 'w') as z:
    for p in SAL.glob('*.xlsx'):
        z.write(p, 'Salidas/' + p.name)
L = c.LSCIO.replace('ó', '&#243;')
tag = lambda p: f"<td onclick=\"openBlob('{p}', 'D', '')\"></td>"
def fake(url, data=None):
    if data is None:
        return buf.getvalue()
    car = __import__('urllib.parse').parse.unquote_plus(dict(x.split('=') for x in data.decode().split('&'))['url'])
    m = {c.LSCIO: tag(L + '2026/'), c.LSCIO + '2026/': tag(L + '2026/11 Noviembre/'),
         c.LSCIO + '2026/11 Noviembre/': tag(L + '2026/11 Noviembre/1. Servicios Complementarios/'),
         c.LSCIO + '2026/11 Noviembre/1. Servicios Complementarios/': tag(L + '2026/11 Noviembre/1. Servicios Complementarios/RPF/'),
         c.LSCIO + '2026/11 Noviembre/1. Servicios Complementarios/RPF/': tag(L + '2026/11 Noviembre/1. Servicios Complementarios/RPF/Salidas.zip')}
    return m.get(car, '').encode()
c.http = fake
c.DIR = Path(tempfile.mkdtemp())
c.main(); c.main()  # la segunda corrida reemplaza el mes, no duplica
f = list(csv.DictReader(open(c.DIR / 'rpf_huanchor.csv')))
assert len(f) == 2 * 3 * 30, len(f)  # 2 unidades x 3 periodos x 30 días
assert all(0 <= float(r['cumplimiento']) <= 1 for r in f if r['cumplimiento']), 'cumplimiento fuera de 0..1'
neto = sum(float(r['transferido']) for r in f)
inc_cargo = sum(float(r['incentivo']) - float(r['cargo']) for r in f)
emp = {r['empresa']: float(r['neto']) for r in csv.DictReader(open(c.DIR / 'rpf_empresas.csv'))}
assert abs(neto - inc_cargo) < 0.01 and abs(neto - emp['HIDROELECTRICA HUANCHOR S.A.C.']) < 0.01, (neto, inc_cargo)
print('ok test_rpf', round(neto, 2))

"""Prueba sin internet: simula el portal del COES con las rutas reales del 06/12/2026."""
import io, sys, datetime as dt, tempfile
from pathlib import Path
import openpyxl
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'scripts'))
import coes_cmg as c

R = c.RAIZ.replace('ó', '&#243;')
def tag(p): return f"<td onclick=\"openBlob('{p}', 'D', '')\"></td>"
def xlsx(vals):
    wb = openpyxl.Workbook(); ws = wb.active
    ws['DO6'] = c.COLUMNA
    for i, v in enumerate(vals): ws.cell(7 + i, 119, v)  # DO = col 119
    b = io.BytesIO(); wb.save(b); return b.getvalue()

files = {'A': [10, 20], 'B': [30]}
def fake(url, data=None):
    if data:
        carpeta = dict(x.split('=') for x in data.decode().split('&'))['url']
        carpeta = __import__('urllib.parse').parse.unquote_plus(carpeta)
        if carpeta.endswith('2026/'): return tag(R + '2026/12_DICIEMBRE/').encode()
        if carpeta.endswith('12_DICIEMBRE/'): return tag(R + '2026/12_DICIEMBRE/D&#237;a 06/').encode()
        if carpeta.endswith('Día 06/'): return ''.join(tag(R + f'2026/12_DICIEMBRE/D&#237;a 06/Reprog 0612{k}/') for k in files).encode()
        return b''
    k = url.split('Reprog_0612')[1][0]
    return xlsx(files[k])

c.http = fake
tmp = Path(tempfile.mkdtemp()); c.CSV = tmp / 'cmg.csv'
class D(dt.date):
    @classmethod
    def today(cls): return cls(2026, 12, 6)
c.dt.date = D
c.main(0)
rows = open(c.CSV).read().splitlines()
assert rows[0] == 'fecha,reprog,prom_usd_mwh,intervalos', rows
assert rows[1:] == ['2026-12-06,A,15.0000,2', '2026-12-06,B,30.0000,1'], rows
c.main(0)  # segunda corrida: no debe duplicar
assert len(open(c.CSV).read().splitlines()) == 3
print('ok test_coes')

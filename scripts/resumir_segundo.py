"""Convierte cada CSV por segundo (datos/potencia_segundo/*.csv, ~3 MB) en su resumen por minuto
(datos/potencia_minuto/AAAA-MM-DD.json, ~60 KB) y borra el CSV. Así un año entra en el repositorio.
El detalle por segundo queda solo en el CSV original (Drive)."""
import json, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import build

ent, sal = build.DATOS / 'potencia_segundo', build.DATOS / 'potencia_minuto'
sal.mkdir(exist_ok=True)
for p in sorted(ent.glob('*.csv')) if ent.exists() else []:
    try:
        fecha, mins, res = build.leer_csv_segundo(p)
    except Exception as e:  # se deja el CSV para revisarlo; build.py avisará
        print(f'AVISO {p.name}: {e}')
        continue
    json.dump({'resumen': res, 'minutos': mins}, open(sal / f'{fecha}.json', 'w', encoding='utf-8'), separators=(',', ':'))
    p.unlink()
    print(f'{p.name} -> potencia_minuto/{fecha}.json')

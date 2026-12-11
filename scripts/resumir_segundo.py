"""1) Convierte cada CSV por segundo (datos/potencia_segundo/*.csv, ~3 MB) en su resumen por minuto
(datos/potencia_minuto/AAAA-MM-DD.json, ~60 KB) y borra el CSV. Así un año entra en el repositorio.
El detalle por segundo queda solo en el CSV original (Drive).
2) Igual con TEMPERATURA TRAFO (~440 KB c/u): datos/temperatura_trafos/*.xlsx -> datos/trafos_dia/AAAA-MM-DD.json."""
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

ent, sal = build.DATOS / 'temperatura_trafos', build.DATOS / 'trafos_dia'
sal.mkdir(exist_ok=True)
for p in sorted(ent.glob('*.xlsx')) if ent.exists() else []:
    try:
        filas, lim = build.leer_trafos(p)
    except Exception as e:
        print(f'AVISO {p.name}: {e}')
        continue
    if not filas:  # formato vacío: se deja para revisarlo
        print(f'AVISO {p.name}: sin lecturas')
        continue
    fecha = filas[0]['fecha']
    json.dump({'filas': filas, 'limites': lim}, open(sal / f'{fecha}.json', 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    p.unlink()
    print(f'{p.name} -> trafos_dia/{fecha}.json')

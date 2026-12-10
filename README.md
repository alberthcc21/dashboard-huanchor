# Dashboard C.H. Huanchor

Página web con los gráficos de operación de la C.H. Huanchor. Se actualiza sola cada vez
que se sube un formato a la carpeta `datos/`, y una vez al día baja los costos marginales
del COES.

> **Importante:** en GitHub Pages con cuenta gratuita, la página y este repositorio son
> **públicos**: cualquiera con el link puede ver los datos y los Excel. El siguiente paso
> previsto es pasar a Cloudflare Pages + Cloudflare Access para tener login.

## Qué archivo va en cada carpeta

| Carpeta | Archivo | Frecuencia |
|---|---|---|
| `datos/registro_diario/` | REGISTRO DIARIO DE OPERACIONES (GEN-PRO-01-R2) — ponle la fecha en el nombre, ej. `... 06-12-2026.xlsx` | diario |
| `datos/registro_mensual/` | REGISTRO DIARIO DE OPERACION C.H HUANCHOR **MES AÑO**.xlsx (el mes y año deben ir en el nombre) | se reemplaza cada día |
| `datos/control_parametros/` | CONTROL DE PARAMETROS G1 y G2 **MES AÑO**.xlsx | se reemplaza cada día |
| `datos/temperatura_trafos/` | TEMPERATURA TRAFO T1 Y T2 … dd.mm.aaaa.xlsx | diario (uno por día) |
| `datos/potencia_segundo/` | CH.Huanchor dd.mm.aaaa.csv | diario |
| `datos/hidrologia_coes/` | EXTRANET SGO-COES HIDROLOGIA ANEXO3 … **MES AÑO**.xlsx | se reemplaza |
| `datos/reporte_semanal/` | REPORTE SEMANAL C. H. HUANCHOR AÑO.xlsx y Resumen semanal | semanal |
| `datos/costos_marginales/` | Automático (`cmg_coes.csv`). Solo sube el Excel manual si el COES falla. | — |

Si subes un archivo con el **mismo nombre**, reemplaza al anterior. El histórico es la suma
de todos los archivos que haya en `datos/`, así que **no borres los de meses pasados**.

## Puesta en marcha (una sola vez)

1. Crea una cuenta en https://github.com (gratis) si no tienes.
2. Arriba a la derecha: **+ → New repository**. Nombre: `dashboard-huanchor`. Elige
   **Public** (necesario para Pages gratis). No marques ninguna opción extra. **Create repository**.
3. En la página del repositorio vacío: **uploading an existing file**. Arrastra **todo el
   contenido** de la carpeta descomprimida (las carpetas `.github`, `datos`, `scripts`,
   `site`, `tests` y este `README.md`). Abajo: **Commit changes**.
   - Si la carpeta `.github` no se sube al arrastrar (Windows la oculta), créala a mano:
     **Add file → Create new file**, nombre `.github/workflows/actualizar.yml`, y pega el
     contenido del archivo.
4. **Settings → Pages → Build and deployment → Source: GitHub Actions**.
5. **Actions** → si pide habilitar los workflows, acepta. Abre **Actualizar dashboard →
   Run workflow**. En 1–2 minutos queda verde.
6. La dirección aparece en **Settings → Pages**, del tipo
   `https://TU-USUARIO.github.io/dashboard-huanchor/`.

## Uso diario

1. Entra al repositorio → carpeta de `datos/` que corresponda → **Add file → Upload files**.
2. Arrastra el formato → **Commit changes**.
3. En 1–2 minutos la página muestra los datos nuevos (recarga la página).

Si algo falla, ve a **Actions**: el paso en rojo dice qué archivo no se pudo leer. Al pie de
la página también aparecen los **Avisos** de archivos con problemas.

## Probar en tu PC (opcional)

```
pip install openpyxl
python scripts/coes_cmg.py 7     # baja costos marginales de los últimos 7 días
python scripts/build.py          # genera site/data/
python -m http.server -d site 8000   # abre http://localhost:8000
python tests/test_coes.py        # prueba de la descarga del COES (sin internet)
```

## Notas sobre los cálculos

- **Costo marginal diario:** promedio de la columna "Cmg Santa Rosa YUPANA(US$/MWh)" de cada
  reprogramación (`Reprog_DDMMX.xlsx` del COES) y luego promedio simple de las
  reprogramaciones del día. Coincide con el Excel manual de diciembre 2026.
- **Factor de planta diario:** energía G1+G2 / (18.36 MW × 24 h).
- **Caudal turbinado diario:** volumen turbinado / 86 400 s. No se usa la columna "Caudal
  Turbinado Promedio" de la hoja Caudales del registro mensual porque su fórmula devuelve el
  factor de planta × 10.
- **Potencia y frecuencia:** promedio por minuto de las lecturas por segundo del CSV.

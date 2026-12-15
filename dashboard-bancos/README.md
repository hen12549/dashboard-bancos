# Dashboard ROF de inversiones – Bancos del Perú

Compara, por banco y por trimestre, dos cuentas del **Estado de Resultados**
(sección *Resultado por Operaciones Financieras – ROF*) de los reportes de la SMV:

- Inversiones a valor razonable con cambios en resultados
- Inversiones disponibles para la venta

Cifras en miles de soles, información individual.

## Cómo agregar un trimestre nuevo

1. Descarga de la SMV el Excel de cada banco.
2. Renómbralo como `BANCO_AÑO_QN.xlsx` (ejemplo: `BBVA_2026_Q4.xlsx`) y ponlo en la carpeta del banco,
   dentro de `Proyecto 10_Beto dash/`.
3. En GitHub Desktop: escribe un resumen (ej. "Q4 2026"), dale **Commit to main** y luego **Push origin**.
4. En 1–2 minutos el dashboard se actualiza solo.

## Archivos

| Archivo | Qué hace |
|---|---|
| `procesar.py` | Lee todos los Excel y genera `datos.js`, `datos.json`, `datos.csv` y `datos.xlsx` (el Excel que se descarga desde el dashboard) |
| `index.html` | El dashboard |
| `.github/workflows/actualizar.yml` | Ejecuta `procesar.py` y publica el sitio en GitHub Pages en cada Push |

## Probarlo en tu computadora (opcional)

Con Python instalado:

```
pip install openpyxl
python procesar.py
```

Luego abre `index.html` con doble clic.

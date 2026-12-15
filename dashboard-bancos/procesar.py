"""
procesar.py
-----------
Lee todos los Excel de estados financieros descargados de la SMV
(nombre: BANCO_AÑO_QN.xlsx, por ejemplo BBVA_2026_Q1.xlsx), toma del
Estado de Resultados la sección "RESULTADO POR OPERACIONES FINANCIERAS (ROF)"
y extrae dos cuentas:

  - Inversiones a valor razonable con cambios en resultados
  - Inversiones disponibles para la venta

De cada una guarda las 4 columnas del reporte:
  específico del trimestre (año actual y año anterior) y
  acumulado del año (año actual y año anterior).

Genera:
  datos.js   -> lo usa index.html (funciona también abriendo el HTML con doble clic)
  datos.json -> los mismos datos en JSON
  datos.csv  -> los mismos datos en texto (separado por ;)
  datos.xlsx -> Excel con hoja "Datos" (tabla con filtros) y hoja "Resumen"

Uso:  python procesar.py
Requiere: pip install openpyxl
"""

import csv
import json
import re
import sys
import unicodedata
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent

# Patrón de nombre de archivo: BANCO_AÑO_QN.xlsx (mayúsculas o minúsculas)
PATRON_ARCHIVO = re.compile(r"^([A-Za-z0-9]+)_(\d{4})_Q([1-4])\.xlsx$", re.IGNORECASE)

# Cuentas a extraer dentro del bloque ROF
CUENTAS = {
    "inv_vr": "Inversiones a valor razonable con cambios en resultados",
    "inv_dpv": "Inversiones disponibles para la venta",
}

INICIO_ROF = "RESULTADO POR OPERACIONES FINANCIERAS"
FIN_ROF = "MARGEN OPERACIONAL"


def normalizar(texto):
    """Minúsculas, sin tildes y sin espacios repetidos, para comparar nombres."""
    if texto is None:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t).strip().lower()


def a_numero(valor):
    """Convierte 12345, '12,345', '(1,043)' o '-1,043' a número. Vacío -> None."""
    if valor is None or valor == "":
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    s = str(valor).strip().replace(" ", "")
    negativo = s.startswith("(") and s.endswith(")")
    s = s.strip("()").replace(",", "")
    if s.startswith("-"):
        negativo = not negativo
        s = s[1:]
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if negativo else n


def entero_si_puede(n):
    if n is None:
        return None
    return int(n) if float(n).is_integer() else n


def leer_archivo(ruta, banco, anio, trimestre):
    ws = openpyxl.load_workbook(ruta, data_only=True, read_only=True).worksheets[0]
    filas = [list(r) for r in ws.iter_rows(values_only=True)]

    # Datos de cabecera (Empresa, Año, Periodo, Tipo)
    cabecera = {}
    for fila in filas[:10]:
        celda = fila[0] if fila else None
        if isinstance(celda, str) and ":" in celda:
            k, v = celda.split(":", 1)
            cabecera[normalizar(k)] = v.strip()

    anio_excel = re.search(r"\d{4}", cabecera.get("ano", "") or cabecera.get("año", ""))
    if anio_excel and int(anio_excel.group()) != anio:
        print(f"  AVISO {ruta.name}: el nombre dice {anio} pero el Excel dice {anio_excel.group()}")

    # Ubicar el bloque ROF
    ini = next((i for i, f in enumerate(filas) if normalizar(f[0]).startswith(normalizar(INICIO_ROF))), None)
    if ini is None:
        raise ValueError("no se encontró la sección 'RESULTADO POR OPERACIONES FINANCIERAS (ROF)'")
    fin = next((i for i in range(ini + 1, len(filas)) if normalizar(filas[i][0]).startswith(normalizar(FIN_ROF))), len(filas))

    # Ubicar la fila de títulos de columnas del Estado de Resultados (la que dice "Específico" / "Acumulado")
    titulos = None
    for i in range(ini, -1, -1):
        textos = [normalizar(c) for c in filas[i]]
        if any(t.startswith("especifico") for t in textos) and any(t.startswith("acumulado") for t in textos):
            titulos = textos
            break
    if titulos is None:
        raise ValueError("no se encontraron las columnas 'Específico' / 'Acumulado'")
    col_esp = [j for j, t in enumerate(titulos) if t.startswith("especifico")]
    col_acu = [j for j, t in enumerate(titulos) if t.startswith("acumulado")]
    if len(col_esp) < 2 or len(col_acu) < 2:
        raise ValueError("se esperaban 2 columnas 'Específico' y 2 'Acumulado'")

    registros = []
    for clave, nombre in CUENTAS.items():
        # Dentro del ROF el nombre puede aparecer dos veces: un subtítulo en cero y la fila real.
        # Se toma la ÚLTIMA aparición dentro del bloque.
        candidatas = [i for i in range(ini + 1, fin) if normalizar(filas[i][0]) == normalizar(nombre)]
        if not candidatas:
            raise ValueError(f"no se encontró la cuenta '{nombre}' dentro del ROF")
        f = filas[candidatas[-1]]
        registros.append({
            "banco": banco,
            "empresa": cabecera.get("empresa", banco),
            "anio": anio,
            "trimestre": trimestre,
            "periodo": f"Q{trimestre} {anio}",
            "cuenta": clave,
            "cuenta_nombre": nombre,
            "especifico": entero_si_puede(a_numero(f[col_esp[0]])),
            "especifico_anio_anterior": entero_si_puede(a_numero(f[col_esp[1]])),
            "acumulado": entero_si_puede(a_numero(f[col_acu[0]])),
            "acumulado_anio_anterior": entero_si_puede(a_numero(f[col_acu[1]])),
            "fila_excel": candidatas[-1] + 1,
            "archivo": str(ruta.relative_to(RAIZ)).replace("\\", "/"),
        })
    return registros


NOMBRES_BANCO = {
    "BBVA": "BBVA", "BCP": "BCP", "IBK": "Interbank", "INTERBANK": "Interbank", "SBK": "Scotiabank",
    "SCOTIA": "Scotiabank", "CITI": "Citibank", "BIF": "BanBif", "BANBIF": "BanBif", "PICHINCHA": "Pichincha",
    "GNB": "GNB", "MIBANCO": "Mibanco", "FALABELLA": "Falabella", "RIPLEY": "Ripley", "SANTANDER": "Santander",
}
CUENTA_CORTA = {"inv_vr": "A valor razonable c/cambios en resultados", "inv_dpv": "Disponibles para la venta"}


def escribir_excel(registros, generado):
    """Genera datos.xlsx: hoja 'Datos' (tabla con filtros) y hoja 'Resumen' (bancos x trimestres)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo

    NUM = '#,##0;[Red]-#,##0'
    PCT = '0.0%;[Red]-0.0%'
    wb = Workbook()

    # ---- Hoja 1: Datos (una fila por banco, trimestre y cuenta) ----
    ws = wb.active
    ws.title = "Datos"
    cols = [
        ("Banco", 14, None), ("Empresa", 36, None), ("Año", 7, "0"), ("N° trimestre", 10, "0"), ("Periodo", 10, None),
        ("Cuenta", 40, None),
        ("Valor del trimestre", 14, NUM), ("Mismo trimestre año anterior", 16, NUM), ("Var. vs año anterior", 14, NUM), ("Var. %", 9, PCT),
        ("Acumulado del año", 14, NUM), ("Acumulado año anterior", 15, NUM),
        ("Fila en Excel", 9, "0"), ("Archivo", 42, None),
    ]
    ws.append([c[0] for c in cols])
    for r in registros:
        esp, ant = r["especifico"], r["especifico_anio_anterior"]
        var = esp - ant if esp is not None and ant is not None else None
        pct = var / abs(ant) if var is not None and ant else None
        ws.append([
            NOMBRES_BANCO.get(r["banco"], r["banco"]), r["empresa"], r["anio"], r["trimestre"], r["periodo"],
            CUENTA_CORTA.get(r["cuenta"], r["cuenta_nombre"]),
            esp, ant, var, pct, r["acumulado"], r["acumulado_anio_anterior"], r["fila_excel"], r["archivo"],
        ])
    for j, (_, ancho, fmt) in enumerate(cols, 1):
        letra = get_column_letter(j)
        ws.column_dimensions[letra].width = ancho
        if fmt:
            for celda in ws[letra][1:]:
                celda.number_format = fmt
    for celda in ws[1]:
        celda.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 32
    if registros:
        ref = f"A1:{get_column_letter(len(cols))}{len(registros) + 1}"
        tabla = Table(displayName="DatosROF", ref=ref)
        tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tabla)
    ws.freeze_panes = "B2"

    # ---- Hoja 2: Resumen (matriz bancos x trimestres, valor del trimestre) ----
    rs = wb.create_sheet("Resumen")
    periodos = sorted({(r["anio"], r["trimestre"]) for r in registros})
    bancos = sorted({r["banco"] for r in registros}, key=lambda b: NOMBRES_BANCO.get(b, b))
    idx = {(r["banco"], r["cuenta"], r["anio"], r["trimestre"]): r for r in registros}
    titulo = Font(bold=True, size=12)
    negrita = Font(bold=True)
    gris = PatternFill("solid", fgColor="DDE5F0")
    fila = 1
    rs.cell(fila, 1, "ROF de inversiones por banco – valor del trimestre (miles de S/)").font = Font(bold=True, size=14)
    fila += 1
    rs.cell(fila, 1, "Fuente: SMV, información financiera individual. Generado: " + datetime.fromisoformat(generado).astimezone(timezone(timedelta(hours=-5))).strftime("%d/%m/%Y %H:%M") + " (hora de Lima)").font = Font(italic=True, color="666666")
    fila += 2
    for clave, nombre in CUENTAS.items():
        rs.cell(fila, 1, nombre).font = titulo
        fila += 1
        encabezado = ["Banco"] + [f"Q{t} {a}" for a, t in periodos]
        for j, v in enumerate(encabezado, 1):
            c = rs.cell(fila, j, v)
            c.font = negrita
            c.fill = gris
        inicio = fila + 1
        for b in bancos:
            fila += 1
            rs.cell(fila, 1, NOMBRES_BANCO.get(b, b))
            for j, (a, t) in enumerate(periodos, 2):
                r = idx.get((b, clave, a, t))
                c = rs.cell(fila, j, r["especifico"] if r else None)
                c.number_format = NUM
        fila += 1
        rs.cell(fila, 1, "Total").font = negrita
        for j in range(2, len(periodos) + 2):
            letra = get_column_letter(j)
            c = rs.cell(fila, j, f"=SUM({letra}{inicio}:{letra}{fila - 1})")
            c.number_format = NUM
            c.font = negrita
        fila += 3
    rs.column_dimensions["A"].width = 16
    for j in range(2, len(periodos) + 2):
        rs.column_dimensions[get_column_letter(j)].width = 12

    wb.save(RAIZ / "datos.xlsx")


def main():
    archivos = []
    for ruta in sorted(RAIZ.rglob("*.xlsx")):
        if any(p.startswith(".") for p in ruta.relative_to(RAIZ).parts) or ruta.name.startswith("~$"):
            continue  # carpetas ocultas (.git) y archivos temporales de Excel abiertos
        m = PATRON_ARCHIVO.match(ruta.name)
        if not m:
            print(f"  Ignorado (el nombre no sigue BANCO_AÑO_QN.xlsx): {ruta.relative_to(RAIZ)}")
            continue
        archivos.append((ruta, m.group(1).upper(), int(m.group(2)), int(m.group(3))))

    if not archivos:
        print("No se encontraron Excel con nombre BANCO_AÑO_QN.xlsx")
        sys.exit(1)

    registros, errores = [], []
    vistos = {}
    for ruta, banco, anio, trimestre in archivos:
        clave = (banco, anio, trimestre)
        if clave in vistos:
            errores.append(f"{ruta.name}: duplicado de {vistos[clave]}")
            continue
        vistos[clave] = ruta.name
        try:
            registros.extend(leer_archivo(ruta, banco, anio, trimestre))
            print(f"  OK  {ruta.relative_to(RAIZ)}")
        except Exception as e:  # noqa: BLE001
            errores.append(f"{ruta.name}: {e}")
            print(f"  ERROR {ruta.relative_to(RAIZ)}: {e}")

    registros.sort(key=lambda r: (r["banco"], r["anio"], r["trimestre"], list(CUENTAS).index(r["cuenta"])))
    salida = {
        "generado": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "unidad": "Miles de soles",
        "fuente": "SMV - Información financiera individual, Estado de Resultados, sección ROF",
        "cuentas": CUENTAS,
        "registros": registros,
        "errores": errores,
    }

    (RAIZ / "datos.json").write_text(json.dumps(salida, ensure_ascii=False, indent=1), encoding="utf-8")
    (RAIZ / "datos.js").write_text(
        "// Archivo generado por procesar.py. No editar a mano.\nwindow.DATOS = "
        + json.dumps(salida, ensure_ascii=False).replace("<", "\\u003c")
        + ";\n",
        encoding="utf-8",
    )
    columnas = ["banco", "empresa", "anio", "trimestre", "periodo", "cuenta", "cuenta_nombre", "especifico",
                "especifico_anio_anterior", "acumulado", "acumulado_anio_anterior", "fila_excel", "archivo"]
    with open(RAIZ / "datos.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=columnas, delimiter=";")
        w.writeheader()
        w.writerows(registros)

    escribir_excel(registros, salida["generado"])

    print(f"\nListo: {len(archivos)} archivos, {len(registros)} datos, {len(errores)} errores.")
    if errores:
        print("Revisa:\n  " + "\n  ".join(errores))
        sys.exit(1)


if __name__ == "__main__":
    main()

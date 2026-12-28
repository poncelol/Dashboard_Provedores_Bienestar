"""
Prepara el Excel de pedidos cancelados que lee el Tablero de Proveedores.

Uso:
    python preparar_cancelados.py ruta/al/reporte_del_SIA.xls

De dónde sale el reporte: SIA > Reportes > Consultas Libres > 037-INFORME DE PEDIDOS (% SURT. ALM-ART), con
AÑO DEL PEDIDO = 2026 y CVE. SITUACION = 9 (cancelado), salida Excel. El SIA lo entrega como tabla HTML con
extensión .xls, muy pesada; aquí se dejan solo las columnas que usa el tablero en un .xlsx ligero.

Escribe "PEDIDOS CANCELADOS <año>.xlsx" junto a este archivo (no se sube a GitHub). Súbelo a OneDrive reemplazando el
anterior: el vínculo de [onedrive] link4 sigue siendo el mismo.
"""
import html
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font

# Encabezado del SIA -> encabezado del Excel que lee el tablero
COLUMNAS = {
    "SUCURSAL": "CVE REGION", "NOMBRE DE SUCURSAL": "REGION", "UNIDAD OPERATIVA": "CVE UO",
    "NOMBRE DE UNIDAD OP.": "UNIDAD OPERATIVA", "AÑO DEL PEDIDO": "AÑO", "NO. PCR.": "PEDIDO",
    "DESC. DEL TIPO": "TIPO", "DESC. SITUACION": "SITUACION", "CVE. DEL PROVEEDOR": "CVE", "RAZON SOCIAL": "PROVEEDOR",
    "CVE. DE INVENTARIO": "INVENTARIO", "CVE. DE LA H. NEGOCIACIÓN / PEDIDO CENTRALIZADO": "NEGOCIACION",
    "CLAVE DEL ARTICULO": "ART.", "DESCRIPCIÓN DEL ARTICULO": "ARTICULO", "NOMBRE DEL ALMACEN": "ALMACEN",
    "VOLUMEN REQUERIDO": "VOLUMEN", "IMPORTE": "IMPORTE", "FECHA DE ELABORACION": "FECHA",
}
NUMEROS = ["CVE REGION", "CVE UO", "AÑO", "PEDIDO", "CVE", "INVENTARIO", "ART.", "VOLUMEN", "IMPORTE"]


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    texto = Path(sys.argv[1]).read_text(encoding="utf-8")
    filas = [[html.unescape(c).strip() for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", f, re.S)]
             for f in re.findall(r"<tr>(.*?)</tr>", texto, re.S)]
    encabezado, filas = filas[0], filas[1:]
    faltan = [c for c in COLUMNAS if c not in encabezado]
    if faltan:
        sys.exit("Al reporte le faltan estas columnas: " + ", ".join(faltan))
    # Un pedido cancelado sin artículos sale como "TOTAL POR PEDIDO", en cero y con una celda menos: no se usa
    buenas = [f for f in filas if len(f) == len(encabezado)]
    d = pd.DataFrame(buenas, columns=encabezado)[list(COLUMNAS)].rename(columns=COLUMNAS)
    otros = set(d.SITUACION) - {"CANCELADO"}
    if otros:
        sys.exit(f"El reporte trae pedidos que no están cancelados ({', '.join(sorted(otros))}): revisa el filtro.")
    for c in NUMEROS:
        d[c] = pd.to_numeric(d[c].str.replace(",", ""), errors="raise")
    d["FECHA"] = pd.to_datetime(d["FECHA"], format="%d/%m/%Y")
    anios = sorted(d["AÑO"].unique())
    salida = Path(__file__).parent / f"PEDIDOS CANCELADOS {'-'.join(map(str, anios))}.xlsx"
    with pd.ExcelWriter(salida, engine="openpyxl", datetime_format="dd/mm/yyyy") as w:
        d.to_excel(w, index=False, sheet_name="CANCELADOS")
        h = w.sheets["CANCELADOS"]
        for celda, ancho in zip(h[1], [8, 26, 8, 26, 7, 10, 16, 12, 8, 44, 11, 14, 10, 44, 26, 11, 15, 12]):
            celda.font = Font(bold=True)
            h.column_dimensions[celda.column_letter].width = ancho
        for celda in h[h.cell(1, d.columns.get_loc("IMPORTE") + 1).column_letter][1:]:
            celda.number_format = '"$"#,##0.00'
        h.freeze_panes = "A2"
        h.auto_filter.ref = h.dimensions
    n = d.groupby(["CVE REGION", "CVE UO", "AÑO", "PEDIDO"]).ngroups
    print(f"{salida.name}: {len(d):,} renglones, {n:,} pedidos, ${d.IMPORTE.sum():,.2f} "
          f"({len(filas) - len(buenas)} pedidos sin artículos omitidos)")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""Arma las plantillas de importación de listas de precio DUX de Martin Fierro Mates
a partir de la hoja 'Precios' del archivo 'LISTAS DE PRECIO Y COSTOS AAAA MM.xlsx'.

Salidas (en --salida):
  plantilla_multiples_precios_<sufijo>.xlsx  -> CODIGO | GENERAL/LISTA (ID. 58012) | MAYORISTA (ID. 58052)
  plantilla_precios_transferencia_<sufijo>.xlsx -> CODIGO | PORC REFERENCIA (sobre GENERAL)
  plantilla_precios_efectivo_<sufijo>.xlsx      -> CODIGO | PORC REFERENCIA (sobre GENERAL)

Uso:
  python3 armar_plantillas.py --origen "LISTAS DE PRECIO Y COSTOS 2026 10.xlsx" --tipo Stanley --salida out/
  python3 armar_plantillas.py --origen ... --rubro TERMOS --salida out/
  python3 armar_plantillas.py --origen ... --codigos MM0049,TT0017 --salida out/
  python3 armar_plantillas.py --origen ... --todos --salida out/
"""
import argparse, os, sys
import openpyxl

AQUI = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(AQUI, "..", "assets")
FILA_ENCABEZADO = 4


def norm(s):
    return str(s or "").strip().upper()


def columnas(ws):
    enc = [norm(c.value) for c in ws[FILA_ENCABEZADO]]

    def ultima(nombre):  # GENERAL y EFECTIVO aparecen 2 veces: la última es la recomendación
        idx = [i for i, v in enumerate(enc) if v == nombre]
        if not idx:
            sys.exit(f"No encontré la columna '{nombre}' en la fila {FILA_ENCABEZADO} de 'Precios'")
        return idx[-1]

    return {
        "codigo": ultima("CÓDIGO") if "CÓDIGO" in enc else ultima("CODIGO"),
        "producto": ultima("PRODUCTO"),
        "rubro": ultima("RUBRO"),
        "tipo": ultima("TIPO"),
        "mayorista": ultima("MAYORISTA A APLICAR"),
        "transferencia": ultima("TRANSFERENCIA A APLICAR"),
        "general": ultima("GENERAL"),
        "efectivo": ultima("EFECTIVO"),
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--origen", required=True)
    ap.add_argument("--salida", required=True)
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--tipo", help="Filtra por columna Tipo (ej. Stanley)")
    g.add_argument("--rubro", help="Filtra por columna Rubro (ej. TERMOS)")
    g.add_argument("--codigos", help="Lista de códigos separados por coma")
    g.add_argument("--todos", action="store_true")
    ap.add_argument("--sufijo", help="Sufijo de los archivos (por defecto, el filtro)")
    ap.add_argument("--decimales", type=int, default=6)
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.origen, data_only=True)
    if "Precios" not in wb.sheetnames:
        sys.exit("El archivo no tiene hoja 'Precios'")
    ws = wb["Precios"]
    c = columnas(ws)

    codigos = {norm(x) for x in a.codigos.split(",")} if a.codigos else None
    filas, omitidos = [], []
    for r in ws.iter_rows(min_row=FILA_ENCABEZADO + 1, values_only=True):
        cod = r[c["codigo"]]
        if not cod:
            continue
        if a.tipo and norm(r[c["tipo"]]) != norm(a.tipo):
            continue
        if a.rubro and norm(r[c["rubro"]]) != norm(a.rubro):
            continue
        if codigos is not None and norm(cod) not in codigos:
            continue
        gen = r[c["general"]]
        if not isinstance(gen, (int, float)) or gen <= 0:
            omitidos.append((cod, r[c["producto"]], "GENERAL vacío o en 0"))
            continue
        filas.append(r)

    if codigos:
        faltan = codigos - {norm(r[c["codigo"]]) for r in filas} - {norm(o[0]) for o in omitidos}
        for f in sorted(faltan):
            omitidos.append((f, "", "código no encontrado en 'Precios'"))
    if not filas:
        sys.exit("No hay productos que cumplan el filtro")

    sufijo = a.sufijo or (a.tipo or a.rubro or ("codigos" if a.codigos else "todos"))
    sufijo = sufijo.strip().lower().replace(" ", "_")
    os.makedirs(a.salida, exist_ok=True)

    wb1 = openpyxl.load_workbook(os.path.join(ASSETS, "plantilla_multiples_precios.xlsx"))
    s = wb1.active
    for i, r in enumerate(filas, 2):
        s.cell(i, 1, r[c["codigo"]])
        s.cell(i, 2, r[c["general"]])
        s.cell(i, 3, r[c["mayorista"]])
    p1 = os.path.join(a.salida, f"plantilla_multiples_precios_{sufijo}.xlsx")
    wb1.save(p1)

    print("CODIGO | PRODUCTO | MAYORISTA | GENERAL | TRANSF (%) | EFECTIVO (%)")
    porc = {}
    for lista in ("transferencia", "efectivo"):
        wb2 = openpyxl.load_workbook(os.path.join(ASSETS, "plantilla_precios.xlsx"))
        s = wb2.active
        for i, r in enumerate(filas, 2):
            p = round((r[c[lista]] / r[c["general"]] - 1) * 100, a.decimales)
            porc[(r[c["codigo"]], lista)] = p
            s.cell(i, 1, r[c["codigo"]])
            s.cell(i, 2, p)
        wb2.save(os.path.join(a.salida, f"plantilla_precios_{lista}_{sufijo}.xlsx"))

    alertas = []
    for r in filas:
        cod = r[c["codigo"]]
        may, gen, tr, ef = r[c["mayorista"]], r[c["general"]], r[c["transferencia"]], r[c["efectivo"]]
        print(f"{cod} | {str(r[c['producto']])[:45]} | {may} | {gen} | {tr} ({porc[(cod,'transferencia')]:.4f}) | {ef} ({porc[(cod,'efectivo')]:.4f})")
        if not may:
            alertas.append(f"{cod}: MAYORISTA vacío")
        elif may >= gen * 0.97:
            alertas.append(f"{cod}: MAYORISTA ({may}) casi igual o mayor que GENERAL ({gen})")
        if tr > gen or ef > gen:
            alertas.append(f"{cod}: TRANSFERENCIA o EFECTIVO mayor que GENERAL")
    print(f"\n{len(filas)} productos. Archivos en {a.salida} con sufijo '{sufijo}'.")
    for o in omitidos:
        print(f"OMITIDO {o[0]} {o[1]}: {o[2]}")
    for al in alertas:
        print(f"ALERTA {al}")


if __name__ == "__main__":
    main()

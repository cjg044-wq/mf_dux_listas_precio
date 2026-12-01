---
name: mf_dux_lista_precio
description: Arma las plantillas de importación de listas de precio DUX de Martin Fierro Mates (GENERAL + MAYORISTA en precio fijo; TRANSFERENCIA y EFECTIVO en % sobre GENERAL) desde la hoja Precios de "LISTAS DE PRECIO Y COSTOS AAAA MM.xlsx" y las deja en Descargas. Usar con /mf_dux_lista_precio o cuando Cristian pida armar/completar las plantillas de precios para DUX (ej. "los Stanley").
---

# mf_dux_lista_precio

Toma productos de la hoja **Precios** del análisis mensual de precios de Martin Fierro Mates
y completa las plantillas de importación de listas de precio de DUX.

## Entrada

1. **Carpeta de análisis** del mes. Por defecto:
   `G:\Mi unidad\Martin Fierro\FINANZAS\AAAA\MM AAAA\ANALISIS PRECIOS\`
   (ej. `G:\Mi unidad\Martin Fierro\FINANZAS\2026\10 2026\ANALISIS PRECIOS\`).
   Si Cristian no dice el mes, usar la carpeta del mes más reciente que tenga el archivo.
2. **Archivo**: `LISTAS DE PRECIO Y COSTOS AAAA MM.xlsx`, hoja `Precios`
   (encabezado en la fila 4).
3. **Productos**: el filtro que pida Cristian:
   - por **Tipo** (ej. `Stanley`): solo filas con Tipo = Stanley. Ojo: "Pico cebador Stanley" (AC0008) y
     "Mate de acero vasito símil Stanley" (MM0069) son Tipo *Normal*: no entran salvo que los pida.
   - por **Rubro** (ej. `TERMOS`), por **lista de códigos**, o **todos**.

## Columnas que se toman (recomendación, no "precios actuales en DUX")

| Lista DUX | Columna de la hoja Precios |
|---|---|
| GENERAL/LISTA (ID. 58012) | `GENERAL` (la de la sección RECOMENDACIÓN, última aparición) |
| MAYORISTA (ID. 58052) | `MAYORISTA a Aplicar` |
| TRANSFERENCIA | `TRANSFERENCIA a aplicar` → convertida a % |
| EFECTIVO | `EFECTIVO` (recomendación, última aparición) → convertida a % |

TRANSFERENCIA y EFECTIVO son listas **relacionadas** a GENERAL en DUX: la plantilla lleva
`PORC REFERENCIA = (precio / GENERAL − 1) × 100`, negativo = descuento, redondeado a 6 decimales
(ej. GENERAL 80.000, TRANSFERENCIA 70.000 → −12,5).

## Salida

Tres archivos en **Descargas** (`C:\Users\crist\Downloads`), con sufijo del filtro:

- `plantilla_multiples_precios_<sufijo>.xlsx` → CODIGO | GENERAL/LISTA (ID. 58012) | MAYORISTA (ID. 58052)
- `plantilla_precios_transferencia_<sufijo>.xlsx` → CODIGO | PORC REFERENCIA
- `plantilla_precios_efectivo_<sufijo>.xlsx` → CODIGO | PORC REFERENCIA

Las plantillas base están en `assets/` (hoja `Plantilla`, encabezado en fila 1).

## Pasos

1. Pedir acceso (device_request_folder_access) a la carpeta ANALISIS PRECIOS del mes y a `~/Downloads`.
2. Listar la carpeta y **stagear** `LISTAS DE PRECIO Y COSTOS AAAA MM.xlsx` (device_stage_files).
   - Si aparece `~$LISTAS...` o `saveBackBlocked: open_in_another_app`, el archivo está abierto en Excel:
     se leen los valores de la **última versión guardada**. Avisarlo en la respuesta.
3. Ejecutar el script (necesita `openpyxl`):
   ```bash
   python3 scripts/armar_plantillas.py \
     --origen "/mnt/user-data/uploads/ANALISIS PRECIOS/LISTAS DE PRECIO Y COSTOS 2026 10.xlsx" \
     --tipo Stanley \
     --salida /mnt/user-data/outputs/
   ```
   Alternativas: `--rubro TERMOS`, `--codigos MM0049,TT0017`, `--todos`; `--sufijo` para cambiar el nombre.
4. Copiar los tres archivos a `C:\Users\crist\Downloads\` con device_commit_files.
   Si ya existe un archivo con ese nombre, **no pisarlo**: guardar con otro nombre
   (ej. agregar fecha `_AAAAMMDD`) y avisar.
5. Responder breve: cuántos productos, dónde quedaron, y las **ALERTAS/OMITIDOS** que imprime el script:
   - MAYORISTA vacío, o ≥ 97% del GENERAL (posible error de carga).
   - TRANSFERENCIA/EFECTIVO mayor que GENERAL.
   - Productos con GENERAL vacío o en 0 (se omiten) y códigos no encontrados.
   - Productos parecidos al filtro que quedaron afuera (ej. Tipo Normal con "Stanley" en el nombre).

## Reglas de negocio a recordar

- No inventar precios: se usan los valores ya definidos en la hoja (Cristian ajusta a mano MAYORISTA a aplicar
  y TRANSFERENCIA a aplicar).
- Stanley no respeta los % estándar (25% transferencia / 30% efectivo): por eso cada producto lleva su propio %.
- Para listas DUX en formato .xls ("DUX IMPORTAR - ...") ver modelo con hoja "Hoja Principal"; esta skill usa las
  plantillas .xlsx de `assets/`.

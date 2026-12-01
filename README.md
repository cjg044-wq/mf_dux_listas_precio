# mf_dux_listas_precio

Skill `mf_dux_lista_precio` para Martin Fierro Mates: arma las plantillas de importación de listas de precio
de DUX (GENERAL + MAYORISTA, TRANSFERENCIA %, EFECTIVO %) desde la hoja **Precios** de
`LISTAS DE PRECIO Y COSTOS AAAA MM.xlsx` y las deja en Descargas.

- `SKILL.md` — instrucciones de la skill.
- `scripts/armar_plantillas.py` — genera los tres Excel.
- `assets/` — plantillas base de DUX.

Uso rápido:

```bash
pip install openpyxl
python3 scripts/armar_plantillas.py --origen "LISTAS DE PRECIO Y COSTOS 2026 10.xlsx" --tipo Stanley --salida ~/Downloads
```

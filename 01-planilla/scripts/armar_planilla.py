from __future__ import annotations

from decimal import Decimal
import importlib.util
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# Paleta oficial BERITAN · Business Intelligence
# ==============================================================================
COLOR_VERDE = "0F3828"
COLOR_VERDE_MEDIO = "1D5A41"
COLOR_ORO = "C7AB6E"
COLOR_GRIS = "757566"
COLOR_ARENA = "E3D5BA"
COLOR_BRONCE = "8C7440"
COLOR_ROJO = "A63A2B"
COLOR_TINTA = "042315"
COLOR_CREMA = "FFFAF4"
COLOR_FILA_SUAVE = "F7F2E8"

FUENTE = "Roboto"

FMT_MONEDA = "$ #,##0;-$ #,##0;$ 0"
FMT_MONEDA_DEC = "$ #,##0.00;-$ #,##0.00;$ 0.00"
FMT_ENTERO = "#,##0"
FMT_PCT = "0.0%"
FMT_PCT_VAR = "+0.0%;-0.0%;0.0%"
FMT_FECHA = "yyyy-mm-dd"

BORDE_SUAVE = Border(
    left=Side(style="thin", color=COLOR_ARENA),
    right=Side(style="thin", color=COLOR_ARENA),
    top=Side(style="thin", color=COLOR_ARENA),
    bottom=Side(style="thin", color=COLOR_ARENA),
)

BORDE_TOTAL = Border(
    top=Side(style="medium", color=COLOR_VERDE),
    bottom=Side(style="double", color=COLOR_VERDE),
    left=Side(style="thin", color=COLOR_ARENA),
    right=Side(style="thin", color=COLOR_ARENA),
)

BORDE_ORO_INF = Border(bottom=Side(style="medium", color=COLOR_ORO))


def num(v: Decimal | float | int) -> float:
    if isinstance(v, Decimal):
        return float(v)
    return float(v)


def estilizar_encabezado_tabla(ws, fila: int, col_ini: int, col_fin: int) -> None:
    fill = PatternFill("solid", fgColor=COLOR_VERDE)
    font = Font(name=FUENTE, size=10, bold=True, color=COLOR_CREMA)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 28
    for c in range(col_ini, col_fin + 1):
        celda = ws.cell(row=fila, column=c)
        celda.fill = fill
        celda.font = font
        celda.alignment = align
        celda.border = BORDE_ORO_INF


def ajustar_anchos(ws, anchos: dict[int, float]) -> None:
    for col_idx, ancho in anchos.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho


def construir_hoja_productos(wb: openpyxl.Workbook, productos: list[dict]) -> None:
    ws = wb.create_sheet("Productos")
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "cod_producto",
        "producto",
        "categoria",
        "unidad",
        "es_top_quiebre",
        "precio_2025",
        "costo_2025",
        "margen_unitario",
        "margen_pct",
    ]
    ws.append(headers)
    estilizar_encabezado_tabla(ws, 1, 1, len(headers))

    font_txt = Font(name=FUENTE, size=10, color=COLOR_TINTA)
    fill_alt = PatternFill("solid", fgColor=COLOR_FILA_SUAVE)
    fill_crema = PatternFill("solid", fgColor=COLOR_CREMA)

    for idx, p in enumerate(productos, start=2):
        ws.append(
            [
                p["cod_producto"],
                p["producto"],
                p["categoria"],
                p["unidad"],
                p["es_top_quiebre"],
                num(p["precio_2025"]),
                num(p["costo_2025"]),
                num(p["margen_unitario"]),
                p["margen_pct"],
            ]
        )
        fill = fill_alt if idx % 2 == 0 else fill_crema
        for c in range(1, len(headers) + 1):
            cel = ws.cell(row=idx, column=c)
            cel.font = font_txt
            cel.fill = fill
            cel.border = BORDE_SUAVE
            if c in {1, 5}:
                cel.alignment = Alignment(horizontal="center", vertical="center")
            elif c in {6, 7, 8}:
                cel.number_format = FMT_MONEDA_DEC
                cel.alignment = Alignment(horizontal="right", vertical="center")
            elif c == 9:
                cel.number_format = FMT_PCT
                cel.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cel.alignment = Alignment(horizontal="left", vertical="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:I{len(productos) + 1}"
    ajustar_anchos(ws, {1: 14, 2: 32, 3: 22, 4: 16, 5: 16, 6: 14, 7: 14, 8: 16, 9: 13})


def construir_hoja_costos_reparto(wb: openpyxl.Workbook, costos_reparto: list[dict]) -> None:
    ws = wb.create_sheet("Costos_Reparto")
    ws.views.sheetView[0].showGridLines = True
    headers = ["zona", "flete_base", "recargo_rearmado", "costo_redespacho", "supuesto"]
    ws.append(headers)
    estilizar_encabezado_tabla(ws, 1, 1, len(headers))

    font_txt = Font(name=FUENTE, size=10, color=COLOR_TINTA)
    fill_crema = PatternFill("solid", fgColor=COLOR_CREMA)
    fill_alt = PatternFill("solid", fgColor=COLOR_FILA_SUAVE)

    for idx, t in enumerate(costos_reparto, start=2):
        ws.append(
            [
                t["zona"],
                num(t["flete_base"]),
                num(t["recargo_rearmado"]),
                f"=B{idx}+C{idx}",
                t["supuesto"],
            ]
        )
        fill = fill_alt if idx % 2 == 0 else fill_crema
        for c in range(1, len(headers) + 1):
            cel = ws.cell(row=idx, column=c)
            cel.font = font_txt
            cel.fill = fill
            cel.border = BORDE_SUAVE
            if c in {2, 3, 4}:
                cel.number_format = FMT_MONEDA
                cel.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cel.alignment = Alignment(horizontal="left", vertical="center")

    ws.freeze_panes = "A2"
    ajustar_anchos(ws, {1: 22, 2: 14, 3: 18, 4: 18, 5: 62})


def construir_hoja_pedidos(wb: openpyxl.Workbook, lineas: list[dict]) -> None:
    ws = wb.create_sheet("Pedidos")
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "nro_pedido",
        "nro_linea",
        "fecha_pedido",
        "mes",
        "hora_pedido",
        "post_15",
        "fecha_prometida",
        "deposito",
        "zona",
        "vendedor",
        "cod_cliente",
        "nombre_cliente",
        "cod_producto",
        "producto",
        "categoria",
        "cantidad",
        "precio_unitario",
        "costo_unitario",
        "venta",
        "costo",
        "margen_comercial",
    ]
    ws.append(headers)
    estilizar_encabezado_tabla(ws, 1, 1, len(headers))

    font_txt = Font(name=FUENTE, size=10, color=COLOR_TINTA)
    for idx, l in enumerate(lineas, start=2):
        ws.append(
            [
                l["nro_pedido"],
                l["nro_linea"],
                l["fecha_pedido"],
                l["mes"],
                l["hora_pedido"],
                "SI" if l["post_15"] else "NO",
                l["fecha_prometida"],
                l["deposito"],
                l["zona"],
                l["vendedor"],
                l["cod_cliente"],
                l["nombre_cliente"],
                l["cod_producto"],
                l["producto"],
                l["categoria"],
                l["cantidad"],
                num(l["precio_unitario"]),
                num(l["costo_unitario"]),
                num(l["venta"]),
                num(l["costo"]),
                num(l["margen_comercial"]),
            ]
        )
        ws.cell(row=idx, column=3).number_format = FMT_FECHA
        ws.cell(row=idx, column=7).number_format = FMT_FECHA
        ws.cell(row=idx, column=16).number_format = FMT_ENTERO
        for c_m in (17, 18, 19, 20, 21):
            ws.cell(row=idx, column=c_m).number_format = FMT_MONEDA_DEC
        # Fuente consistente ligera
        for c in range(1, len(headers) + 1):
            ws.cell(row=idx, column=c).font = font_txt

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:U{len(lineas) + 1}"
    ajustar_anchos(
        ws,
        {
            1: 16, 2: 10, 3: 13, 4: 10, 5: 12, 6: 9, 7: 15,
            8: 13, 9: 20, 10: 16, 11: 12, 12: 28, 13: 13,
            14: 28, 15: 20, 16: 10, 17: 15, 18: 15, 19: 15, 20: 15, 21: 17,
        },
    )


def construir_hoja_despachos(wb: openpyxl.Workbook, despachos: list[dict]) -> int:
    ws = wb.create_sheet("Despachos")
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "nro_pedido",
        "fecha_pedido",
        "mes",
        "etapa_lean",
        "hora_pedido",
        "post_15",
        "post_15_fuera_de_regla",
        "fecha_prometida",
        "fecha_entrega_final",
        "deposito",
        "zona",
        "vendedor",
        "cod_cliente",
        "nombre_cliente",
        "remitos",
        "es_parcial",
        "sin_faltante_definitivo",
        "motivo_parcial",
        "es_otif",
        "venta",
        "costo",
        "margen_comercial",
        "flete_base",
        "costo_redespacho",
        "queda",
        "flete_formula",
        "redespacho_formula",
        "queda_formula",
        "otif_formula",
    ]
    ws.append(headers)
    estilizar_encabezado_tabla(ws, 1, 1, len(headers))

    font_txt = Font(name=FUENTE, size=10, color=COLOR_TINTA)
    for r, d in enumerate(despachos, start=2):
        ws.append(
            [
                d["nro_pedido"],
                d["fecha_pedido"],
                d["mes"],
                d["etapa_lean"],
                d["hora_pedido"],
                "SI" if d["post_15"] else "NO",
                "SI" if d["post_15_fuera_de_regla"] else "NO",
                d["fecha_prometida"],
                d["fecha_entrega_final"],
                d["deposito"],
                d["zona"],
                d["vendedor"],
                d["cod_cliente"],
                d["nombre_cliente"],
                d["remitos"],
                "SI" if d["es_parcial"] else "NO",
                "SI" if d["sin_faltante_definitivo"] else "NO",
                d["motivo_parcial"],
                "SI" if d["es_otif"] else "NO",
                num(d["venta"]),
                num(d["costo"]),
                num(d["margen_comercial"]),
                num(d["flete_base"]),
                num(d["costo_redespacho"]),
                num(d["queda"]),
                f"=INDEX(Costos_Reparto!$B$2:$B$4,MATCH(K{r},Costos_Reparto!$A$2:$A$4,0))",
                f"=(O{r}-1)*(Z{r}+INDEX(Costos_Reparto!$C$2:$C$4,MATCH(K{r},Costos_Reparto!$A$2:$A$4,0)))",
                f"=V{r}-Z{r}-AA{r}",
                f'=IF(AND(O{r}=1,Q{r}="SI",I{r}<=H{r}),"SI","NO")',
            ]
        )
        for c_f in (2, 8, 9):
            ws.cell(row=r, column=c_f).number_format = FMT_FECHA
        ws.cell(row=r, column=15).number_format = FMT_ENTERO
        for c_m in (20, 21, 22, 23, 24, 25, 26, 27, 28):
            ws.cell(row=r, column=c_m).number_format = FMT_MONEDA
        for c in range(1, len(headers) + 1):
            ws.cell(row=r, column=c).font = font_txt

    last_row = len(despachos) + 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:AC{last_row}"
    ajustar_anchos(
        ws,
        {
            1: 16, 2: 13, 3: 10, 4: 19, 5: 12, 6: 9, 7: 22,
            8: 15, 9: 18, 10: 13, 11: 20, 12: 16, 13: 12, 14: 28,
            15: 9, 16: 11, 17: 22, 18: 33, 19: 9, 20: 14, 21: 14,
            22: 17, 23: 13, 24: 17, 25: 14, 26: 14, 27: 18, 28: 15, 29: 13,
        },
    )
    return last_row


def construir_portada_y_resumen(wb: openpyxl.Workbook, last_desp: int, ruta_logo: Path | None) -> None:
    ws = wb.active
    ws.title = "Portada_y_Resumen"
    ws.views.sheetView[0].showGridLines = False

    fill_crema = PatternFill("solid", fgColor=COLOR_CREMA)
    fill_verde = PatternFill("solid", fgColor=COLOR_VERDE)
    fill_verde_med = PatternFill("solid", fgColor=COLOR_VERDE_MEDIO)
    fill_arena = PatternFill("solid", fgColor=COLOR_ARENA)
    fill_suave = PatternFill("solid", fgColor=COLOR_FILA_SUAVE)

    # Fondo crema suave en área visible de portada
    for r in range(1, 50):
        for c in range(1, 14):
            ws.cell(row=r, column=c).fill = fill_crema

    # Banner superior BERITAN
    ws.merge_cells("B2:L2")
    ws.merge_cells("B3:L3")
    ws.merge_cells("B4:L4")
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 20

    for r in (2, 3, 4):
        for c in range(2, 13):
            ws.cell(row=r, column=c).fill = fill_verde
            if r == 4:
                ws.cell(row=r, column=c).border = BORDE_ORO_INF

    ws["B2"] = "Distribuidora «Horno Sur» — Planilla operativa Año 1 (2025)"
    ws["B2"].font = Font(name=FUENTE, size=16, bold=True, color=COLOR_CREMA)
    ws["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws["B3"] = "Distribuidora inventada · Insumos para panaderías y pizzerías (Uruguay) · Pesos uruguayos ($ UYU) con impuestos incluidos"
    ws["B3"].font = Font(name=FUENTE, size=10, bold=True, color=COLOR_ORO)
    ws["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws["B4"] = "Etapa 1 · Línea base operativa (Montevideo · 60 clientes · 2 vendedores · Mejora Lean desde 01/07/2025: corte 15:00 + checklist top 5)"
    ws["B4"].font = Font(name=FUENTE, size=9, color=COLOR_CREMA)
    ws["B4"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    if ruta_logo and ruta_logo.exists():
        img = XLImage(str(ruta_logo))
        img.height = 66
        img.width = 44
        ws.add_image(img, "L2")

    # Nota breve de estructura
    ws.merge_cells("B6:L6")
    ws.row_dimensions[6].height = 22
    ws["B6"] = (
        "Hojas del libro: Pedidos (detalle por producto) · Despachos (1 fila por pedido con OTIF y re-despacho) · "
        "Productos (16 SKUs 2025) · Costos_Reparto (tarifas parametrizables)."
    )
    ws["B6"].font = Font(name=FUENTE, size=9, italic=True, color=COLOR_GRIS)
    ws["B6"].alignment = Alignment(horizontal="left", vertical="center")

    # ==========================================================================
    # TABLA 1: Resumen Ejecutivo — Antes vs. Después (Mejora Lean 01/07/2025)
    # ==========================================================================
    ws.merge_cells("B8:F8")
    ws.row_dimensions[8].height = 24
    ws["B8"] = "1. Resumen ejecutivo — Antes vs. Después (corte 15:00 y checklist desde 01/07/2025)"
    ws["B8"].font = Font(name=FUENTE, size=11, bold=True, color=COLOR_CREMA)
    ws["B8"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 7):
        ws.cell(row=8, column=c).fill = fill_verde_med

    headers_t1 = ["Indicador", "Ene–Jun 2025 (Antes)", "Jul–Dic 2025 (Después)", "Total Año 2025", "Variación"]
    for offset, h in enumerate(headers_t1):
        ws.cell(row=9, column=2 + offset, value=h)
    estilizar_encabezado_tabla(ws, 9, 2, 6)

    rng_etapa = f"Despachos!$D$2:$D${last_desp}"
    rng_venta = f"Despachos!$T$2:$T${last_desp}"
    rng_costo = f"Despachos!$U$2:$U${last_desp}"
    rng_margen = f"Despachos!$V$2:$V${last_desp}"
    rng_flete = f"Despachos!$Z$2:$Z${last_desp}"
    rng_redesp = f"Despachos!$AA$2:$AA${last_desp}"
    rng_queda = f"Despachos!$AB$2:$AB${last_desp}"
    rng_parc = f"Despachos!$P$2:$P${last_desp}"
    rng_otif = f"Despachos!$AC$2:$AC${last_desp}"
    rng_fuera = f"Despachos!$G$2:$G${last_desp}"

    filas_t1 = [
        (
            "Pedidos",
            f'=COUNTIFS({rng_etapa},"Antes (Ene-Jun)")',
            f'=COUNTIFS({rng_etapa},"Después (Jul-Dic)")',
            "=SUM(C10:D10)",
            "=IF(C10>0,(D10-C10)/C10,0)",
            FMT_ENTERO,
            FMT_PCT_VAR,
            False,
        ),
        (
            "Venta ($ UYU)",
            f'=SUMIFS({rng_venta},{rng_etapa},"Antes (Ene-Jun)")',
            f'=SUMIFS({rng_venta},{rng_etapa},"Después (Jul-Dic)")',
            "=SUM(C11:D11)",
            "=IF(C11>0,(D11-C11)/C11,0)",
            FMT_MONEDA,
            FMT_PCT_VAR,
            False,
        ),
        (
            "Costo de mercadería ($ UYU)",
            f'=SUMIFS({rng_costo},{rng_etapa},"Antes (Ene-Jun)")',
            f'=SUMIFS({rng_costo},{rng_etapa},"Después (Jul-Dic)")',
            "=SUM(C12:D12)",
            "=IF(C12>0,(D12-C12)/C12,0)",
            FMT_MONEDA,
            FMT_PCT_VAR,
            False,
        ),
        (
            "Margen comercial ($ UYU)",
            f'=SUMIFS({rng_margen},{rng_etapa},"Antes (Ene-Jun)")',
            f'=SUMIFS({rng_margen},{rng_etapa},"Después (Jul-Dic)")',
            "=SUM(C13:D13)",
            "=IF(C13>0,(D13-C13)/C13,0)",
            FMT_MONEDA,
            FMT_PCT_VAR,
            False,
        ),
        (
            "Flete base ($ UYU)",
            f'=SUMIFS({rng_flete},{rng_etapa},"Antes (Ene-Jun)")',
            f'=SUMIFS({rng_flete},{rng_etapa},"Después (Jul-Dic)")',
            "=SUM(C14:D14)",
            "=IF(C14>0,(D14-C14)/C14,0)",
            FMT_MONEDA,
            FMT_PCT_VAR,
            False,
        ),
        (
            "Costo de re-despacho ($ UYU)",
            f'=SUMIFS({rng_redesp},{rng_etapa},"Antes (Ene-Jun)")',
            f'=SUMIFS({rng_redesp},{rng_etapa},"Después (Jul-Dic)")',
            "=SUM(C15:D15)",
            "=IF(C15>0,(D15-C15)/C15,0)",
            FMT_MONEDA,
            FMT_PCT_VAR,
            True,
        ),
        (
            "Queda después de expedición ($ UYU)",
            f'=SUMIFS({rng_queda},{rng_etapa},"Antes (Ene-Jun)")',
            f'=SUMIFS({rng_queda},{rng_etapa},"Después (Jul-Dic)")',
            "=SUM(C16:D16)",
            "=IF(C16>0,(D16-C16)/C16,0)",
            FMT_MONEDA,
            FMT_PCT_VAR,
            True,
        ),
        (
            "Entregas parciales",
            f'=COUNTIFS({rng_etapa},"Antes (Ene-Jun)",{rng_parc},"SI")',
            f'=COUNTIFS({rng_etapa},"Después (Jul-Dic)",{rng_parc},"SI")',
            "=SUM(C17:D17)",
            "=IF(C17>0,(D17-C17)/C17,0)",
            FMT_ENTERO,
            FMT_PCT_VAR,
            False,
        ),
        (
            "% Entregas parciales",
            "=IF(C10>0,C17/C10,0)",
            "=IF(D10>0,D17/D10,0)",
            "=IF(E10>0,E17/E10,0)",
            "=D18-C18",
            FMT_PCT,
            FMT_PCT_VAR,
            True,
        ),
        (
            "Pedidos OTIF (completo y a tiempo)",
            f'=COUNTIFS({rng_etapa},"Antes (Ene-Jun)",{rng_otif},"SI")',
            f'=COUNTIFS({rng_etapa},"Después (Jul-Dic)",{rng_otif},"SI")',
            "=SUM(C19:D19)",
            "=IF(C19>0,(D19-C19)/C19,0)",
            FMT_ENTERO,
            FMT_PCT_VAR,
            False,
        ),
        (
            "% OTIF (completo y a tiempo)",
            "=IF(C10>0,C19/C10,0)",
            "=IF(D10>0,D19/D10,0)",
            "=IF(E10>0,E19/E10,0)",
            "=D20-C20",
            FMT_PCT,
            FMT_PCT_VAR,
            True,
        ),
        (
            "Pedidos post-15:00 fuera de regla",
            f'=COUNTIFS({rng_etapa},"Antes (Ene-Jun)",{rng_fuera},"SI")',
            f'=COUNTIFS({rng_etapa},"Después (Jul-Dic)",{rng_fuera},"SI")',
            "=SUM(C21:D21)",
            "=IF(C21>0,(D21-C21)/C21,0)",
            FMT_ENTERO,
            FMT_PCT_VAR,
            False,
        ),
    ]

    for idx_off, (etiq, f_ant, f_desp, f_tot, f_var, fmt_val, fmt_v, destacar) in enumerate(filas_t1):
        r = 10 + idx_off
        ws.row_dimensions[r].height = 20
        ws.cell(row=r, column=2, value=etiq)
        ws.cell(row=r, column=3, value=f_ant)
        ws.cell(row=r, column=4, value=f_desp)
        ws.cell(row=r, column=5, value=f_tot)
        ws.cell(row=r, column=6, value=f_var)

        fill_r = fill_arena if destacar else (fill_suave if r % 2 == 0 else fill_crema)
        font_r = Font(name=FUENTE, size=10, bold=destacar, color=COLOR_TINTA)
        for c in range(2, 7):
            cel = ws.cell(row=r, column=c)
            cel.fill = fill_r
            cel.font = font_r
            cel.border = BORDE_SUAVE
            if c == 2:
                cel.alignment = Alignment(horizontal="left", vertical="center")
            elif c in {3, 4, 5}:
                cel.number_format = fmt_val
                cel.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cel.number_format = fmt_v
                cel.alignment = Alignment(horizontal="right", vertical="center")

    # ==========================================================================
    # Recuadro de lectura ejecutiva al costado de Tabla 1 (H8:L21)
    # ==========================================================================
    ws.merge_cells("H8:L8")
    ws["H8"] = "Reglas de cálculo y foco Lean (Año 1)"
    ws["H8"].font = Font(name=FUENTE, size=11, bold=True, color=COLOR_CREMA)
    ws["H8"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(8, 13):
        ws.cell(row=8, column=c).fill = fill_verde_med

    notas_lean = [
        "• Margen comercial = Venta − Costo de mercadería.",
        "• Queda = Margen comercial − Flete base − Costo de re-despacho.",
        "• Flete base: $ 420 (Montevideo / Área Met.) y $ 680 (Interior).",
        "• Re-despacho: (remitos − 1) × (flete zona + $ 150 re-armado).",
        "• OTIF: 1 solo remito, sin faltante y entrega <= fecha prometida.",
        "• Problema ene–jun 2025: pedidos post-15:00 prometidos a 24 h.",
        "• Acción 01/07/2025: corte 15:00 (pasa a 48 h) + checklist top 5.",
        "• Jul–dic: sube OTIF (+17,5 pp), caen re-despachos y Queda sube",
        "  de 17,5% a 18,5% de la venta (en $ baja por menos pedidos).",
    ]
    for i, texto in enumerate(notas_lean):
        r = 10 + i
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=12)
        cel = ws.cell(row=r, column=8, value=texto)
        cel.font = Font(name=FUENTE, size=9, color=COLOR_TINTA)
        cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for c in range(8, 13):
            ws.cell(row=r, column=c).fill = fill_suave
            ws.cell(row=r, column=c).border = BORDE_SUAVE

    # ==========================================================================
    # TABLA 2: Evolución Mensual 2025 (B24:L38)
    # ==========================================================================
    ws.merge_cells("B24:L24")
    ws.row_dimensions[24].height = 24
    ws["B24"] = "2. Evolución mensual 2025 (fórmulas dinámicas sobre hoja Despachos)"
    ws["B24"].font = Font(name=FUENTE, size=11, bold=True, color=COLOR_CREMA)
    ws["B24"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 13):
        ws.cell(row=24, column=c).fill = fill_verde_med

    headers_t2 = [
        "Mes",
        "Etapa Lean",
        "Pedidos",
        "Venta",
        "Margen comercial",
        "Flete base",
        "Costo re-despacho",
        "Queda",
        "Parciales",
        "% Parciales",
        "% OTIF",
    ]
    for off, h in enumerate(headers_t2):
        ws.cell(row=25, column=2 + off, value=h)
    estilizar_encabezado_tabla(ws, 25, 2, 12)

    rng_mes = f"Despachos!$C$2:$C${last_desp}"
    for m in range(1, 13):
        r = 25 + m
        mes_str = f"2025-{m:02d}"
        etapa = "Antes (Ene-Jun)" if m <= 6 else "Después (Jul-Dic)"
        ws.row_dimensions[r].height = 19
        ws.cell(row=r, column=2, value=mes_str)
        ws.cell(row=r, column=3, value=etapa)
        ws.cell(row=r, column=4, value=f'=COUNTIFS({rng_mes},B{r})')
        ws.cell(row=r, column=5, value=f'=SUMIFS({rng_venta},{rng_mes},B{r})')
        ws.cell(row=r, column=6, value=f'=SUMIFS({rng_margen},{rng_mes},B{r})')
        ws.cell(row=r, column=7, value=f'=SUMIFS({rng_flete},{rng_mes},B{r})')
        ws.cell(row=r, column=8, value=f'=SUMIFS({rng_redesp},{rng_mes},B{r})')
        ws.cell(row=r, column=9, value=f'=SUMIFS({rng_queda},{rng_mes},B{r})')
        ws.cell(row=r, column=10, value=f'=COUNTIFS({rng_mes},B{r},{rng_parc},"SI")')
        ws.cell(row=r, column=11, value=f"=IF(D{r}>0,J{r}/D{r},0)")
        ws.cell(row=r, column=12, value=f'=IF(D{r}>0,COUNTIFS({rng_mes},B{r},{rng_otif},"SI")/D{r},0)')

        fill_r = fill_suave if m % 2 == 0 else fill_crema
        font_r = Font(name=FUENTE, size=10, color=COLOR_TINTA)
        for c in range(2, 13):
            cel = ws.cell(row=r, column=c)
            cel.fill = fill_r
            cel.font = font_r
            cel.border = BORDE_SUAVE
            if c in {2, 3}:
                cel.alignment = Alignment(horizontal="center" if c == 2 else "left", vertical="center")
            elif c in {4, 10}:
                cel.number_format = FMT_ENTERO
                cel.alignment = Alignment(horizontal="right", vertical="center")
            elif c in {5, 6, 7, 8, 9}:
                cel.number_format = FMT_MONEDA
                cel.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cel.number_format = FMT_PCT
                cel.alignment = Alignment(horizontal="right", vertical="center")

    # Fila total tabla 2 (fila 38)
    r_tot = 38
    ws.row_dimensions[r_tot].height = 22
    ws.cell(row=r_tot, column=2, value="Total 2025")
    ws.cell(row=r_tot, column=3, value="Año completo")
    for c_sum in (4, 5, 6, 7, 8, 9, 10):
        col_l = get_column_letter(c_sum)
        ws.cell(row=r_tot, column=c_sum, value=f"=SUM({col_l}26:{col_l}37)")
    ws.cell(row=r_tot, column=11, value="=IF(D38>0,J38/D38,0)")
    ws.cell(row=r_tot, column=12, value=f'=IF(D38>0,COUNTIFS({rng_otif},"SI")/D38,0)')

    font_tot = Font(name=FUENTE, size=10, bold=True, color=COLOR_TINTA)
    for c in range(2, 13):
        cel = ws.cell(row=r_tot, column=c)
        cel.fill = fill_arena
        cel.font = font_tot
        cel.border = BORDE_TOTAL
        if c in {2, 3}:
            cel.alignment = Alignment(horizontal="center" if c == 2 else "left", vertical="center")
        elif c in {4, 10}:
            cel.number_format = FMT_ENTERO
            cel.alignment = Alignment(horizontal="right", vertical="center")
        elif c in {5, 6, 7, 8, 9}:
            cel.number_format = FMT_MONEDA
            cel.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cel.number_format = FMT_PCT
            cel.alignment = Alignment(horizontal="right", vertical="center")

    # ==========================================================================
    # TABLA 3: Resumen por Vendedor (B41:I45)
    # ==========================================================================
    ws.merge_cells("B41:I41")
    ws.row_dimensions[41].height = 24
    ws["B41"] = "3. Desempeño comercial por vendedor (Año 1)"
    ws["B41"].font = Font(name=FUENTE, size=11, bold=True, color=COLOR_CREMA)
    ws["B41"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 10):
        ws.cell(row=41, column=c).fill = fill_verde_med

    headers_t3 = [
        "Vendedor",
        "Pedidos",
        "Venta",
        "Margen comercial",
        "Costo re-despacho",
        "Queda",
        "Post-15:00 fuera de regla",
        "% OTIF",
    ]
    for off, h in enumerate(headers_t3):
        ws.cell(row=42, column=2 + off, value=h)
    estilizar_encabezado_tabla(ws, 42, 2, 9)

    rng_vend = f"Despachos!$L$2:$L${last_desp}"
    for idx_v, vend in enumerate(["Martín Sosa", "Lucía Ferreyra"]):
        r = 43 + idx_v
        ws.row_dimensions[r].height = 20
        ws.cell(row=r, column=2, value=vend)
        ws.cell(row=r, column=3, value=f"=COUNTIFS({rng_vend},B{r})")
        ws.cell(row=r, column=4, value=f"=SUMIFS({rng_venta},{rng_vend},B{r})")
        ws.cell(row=r, column=5, value=f"=SUMIFS({rng_margen},{rng_vend},B{r})")
        ws.cell(row=r, column=6, value=f"=SUMIFS({rng_redesp},{rng_vend},B{r})")
        ws.cell(row=r, column=7, value=f"=SUMIFS({rng_queda},{rng_vend},B{r})")
        ws.cell(row=r, column=8, value=f'=COUNTIFS({rng_vend},B{r},{rng_fuera},"SI")')
        ws.cell(row=r, column=9, value=f'=IF(C{r}>0,COUNTIFS({rng_vend},B{r},{rng_otif},"SI")/C{r},0)')

        fill_r = fill_suave if idx_v % 2 == 1 else fill_crema
        for c in range(2, 10):
            cel = ws.cell(row=r, column=c)
            cel.fill = fill_r
            cel.font = Font(name=FUENTE, size=10, color=COLOR_TINTA)
            cel.border = BORDE_SUAVE
            if c == 2:
                cel.alignment = Alignment(horizontal="left", vertical="center")
            elif c in {3, 8}:
                cel.number_format = FMT_ENTERO
                cel.alignment = Alignment(horizontal="right", vertical="center")
            elif c in {4, 5, 6, 7}:
                cel.number_format = FMT_MONEDA
                cel.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cel.number_format = FMT_PCT
                cel.alignment = Alignment(horizontal="right", vertical="center")

    r_tv = 45
    ws.row_dimensions[r_tv].height = 22
    ws.cell(row=r_tv, column=2, value="Total vendedores")
    for c_sum in (3, 4, 5, 6, 7, 8):
        col_l = get_column_letter(c_sum)
        ws.cell(row=r_tv, column=c_sum, value=f"=SUM({col_l}43:{col_l}44)")
    ws.cell(row=r_tv, column=9, value=f'=IF(C45>0,COUNTIFS({rng_otif},"SI")/C45,0)')
    for c in range(2, 10):
        cel = ws.cell(row=r_tv, column=c)
        cel.fill = fill_arena
        cel.font = font_tot
        cel.border = BORDE_TOTAL
        if c == 2:
            cel.alignment = Alignment(horizontal="left", vertical="center")
        elif c in {3, 8}:
            cel.number_format = FMT_ENTERO
            cel.alignment = Alignment(horizontal="right", vertical="center")
        elif c in {4, 5, 6, 7}:
            cel.number_format = FMT_MONEDA
            cel.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cel.number_format = FMT_PCT
            cel.alignment = Alignment(horizontal="right", vertical="center")

    ajustar_anchos(
        ws,
        {
            1: 3,
            2: 34,
            3: 20,
            4: 20,
            5: 18,
            6: 18,
            7: 15,
            8: 18,
            9: 15,
            10: 12,
            11: 13,
            12: 13,
        },
    )


def _calcular_valores_cacheados(datos_anio1: dict) -> dict[str, dict[str, object]]:
    """Calcula el valor exacto en caché para las 7.185 fórmulas del libro (P1-6)."""
    despachos = datos_anio1["despachos"]
    costos = datos_anio1["costos_reparto"]

    cache_costos: dict[str, object] = {}
    for idx, c in enumerate(costos, start=2):
        cache_costos[f"D{idx}"] = float(Decimal(c["flete_base"]) + Decimal(c["recargo_rearmado"]))

    cache_desp: dict[str, object] = {}
    for r, d in enumerate(despachos, start=2):
        cache_desp[f"Z{r}"] = float(d["flete_base"])
        cache_desp[f"AA{r}"] = float(d["costo_redespacho"])
        cache_desp[f"AB{r}"] = float(d["queda"])
        cache_desp[f"AC{r}"] = "SI" if d["es_otif"] else "NO"

    def _agg(sub: list[dict]) -> dict[str, float]:
        n = len(sub)
        v = float(sum((d["venta"] for d in sub), Decimal("0.00")))
        c = float(sum((d["costo"] for d in sub), Decimal("0.00")))
        m = float(sum((d["margen_comercial"] for d in sub), Decimal("0.00")))
        fl = float(sum((d["flete_base"] for d in sub), Decimal("0.00")))
        rd = float(sum((d["costo_redespacho"] for d in sub), Decimal("0.00")))
        q = float(sum((d["queda"] for d in sub), Decimal("0.00")))
        pa = sum(1 for d in sub if d["es_parcial"])
        ot = sum(1 for d in sub if d["es_otif"])
        fr = sum(1 for d in sub if d["post_15_fuera_de_regla"])
        return {
            "n": n, "v": v, "c": c, "m": m, "fl": fl, "rd": rd, "q": q,
            "pa": pa, "pa_pct": (pa / n) if n else 0.0,
            "ot": ot, "ot_pct": (ot / n) if n else 0.0,
            "fr": fr,
        }

    ant = _agg([d for d in despachos if d["etapa_lean"] == "Antes (Ene-Jun)"])
    desp = _agg([d for d in despachos if d["etapa_lean"] == "Después (Jul-Dic)"])
    tot = _agg(despachos)

    cache_portada: dict[str, object] = {}
    t1_rows = [
        (10, "n", False),
        (11, "v", False),
        (12, "c", False),
        (13, "m", False),
        (14, "fl", False),
        (15, "rd", False),
        (16, "q", False),
        (17, "pa", False),
        (18, "pa_pct", True),
        (19, "ot", False),
        (20, "ot_pct", True),
        (21, "fr", False),
    ]
    for r, key, es_diff in t1_rows:
        va, vd, vt = ant[key], desp[key], tot[key]
        cache_portada[f"C{r}"] = va
        cache_portada[f"D{r}"] = vd
        cache_portada[f"E{r}"] = vt
        cache_portada[f"F{r}"] = (vd - va) if es_diff else (((vd - va) / va) if va > 0 else 0.0)

    for m_idx in range(1, 13):
        r = 25 + m_idx
        mes_str = f"2025-{m_idx:02d}"
        am = _agg([d for d in despachos if d["mes"] == mes_str])
        cache_portada[f"D{r}"] = am["n"]
        cache_portada[f"E{r}"] = am["v"]
        cache_portada[f"F{r}"] = am["m"]
        cache_portada[f"G{r}"] = am["fl"]
        cache_portada[f"H{r}"] = am["rd"]
        cache_portada[f"I{r}"] = am["q"]
        cache_portada[f"J{r}"] = am["pa"]
        cache_portada[f"K{r}"] = am["pa_pct"]
        cache_portada[f"L{r}"] = am["ot_pct"]

    cache_portada["D38"] = tot["n"]
    cache_portada["E38"] = tot["v"]
    cache_portada["F38"] = tot["m"]
    cache_portada["G38"] = tot["fl"]
    cache_portada["H38"] = tot["rd"]
    cache_portada["I38"] = tot["q"]
    cache_portada["J38"] = tot["pa"]
    cache_portada["K38"] = tot["pa_pct"]
    cache_portada["L38"] = tot["ot_pct"]

    for idx_v, vend in enumerate(["Martín Sosa", "Lucía Ferreyra"]):
        r = 43 + idx_v
        av = _agg([d for d in despachos if d["vendedor"] == vend])
        cache_portada[f"C{r}"] = av["n"]
        cache_portada[f"D{r}"] = av["v"]
        cache_portada[f"E{r}"] = av["m"]
        cache_portada[f"F{r}"] = av["rd"]
        cache_portada[f"G{r}"] = av["q"]
        cache_portada[f"H{r}"] = av["fr"]
        cache_portada[f"I{r}"] = av["ot_pct"]

    cache_portada["C45"] = tot["n"]
    cache_portada["D45"] = tot["v"]
    cache_portada["E45"] = tot["m"]
    cache_portada["F45"] = tot["rd"]
    cache_portada["G45"] = tot["q"]
    cache_portada["H45"] = tot["fr"]
    cache_portada["I45"] = tot["ot_pct"]

    return {
        "Portada_y_Resumen": cache_portada,
        "Despachos": cache_desp,
        "Costos_Reparto": cache_costos,
    }


def _inyectar_valores_cacheados_xlsx(ruta_xlsx: Path, caches_por_hoja: dict[str, dict[str, object]]) -> None:
    """Escribe el elemento <v> en cada celda con fórmula del .xlsx para lectura sin recalcular (P1-6)."""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns_main)
    ET.register_namespace("r", ns_rel)

    with zipfile.ZipFile(ruta_xlsx, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}
        infos = {info.filename: info for info in zin.infolist()}

    wb_root = ET.fromstring(entries["xl/workbook.xml"])
    rels_root = ET.fromstring(entries["xl/_rels/workbook.xml.rels"])
    rid_to_target = {
        rel.attrib["Id"]: rel.attrib["Target"].lstrip("/")
        for rel in rels_root
    }
    sheet_to_path: dict[str, str] = {}
    for sh in wb_root.findall(f".//{{{ns_main}}}sheet"):
        name = sh.attrib["name"]
        rid = sh.attrib[f"{{{ns_rel}}}id"]
        target = rid_to_target[rid]
        if not target.startswith("xl/"):
            target = f"xl/{target}"
        sheet_to_path[name] = target

    for sheet_name, cell_values in caches_por_hoja.items():
        xml_path = sheet_to_path[sheet_name]
        root = ET.fromstring(entries[xml_path])
        updated = 0
        for c_elem in root.findall(f".//{{{ns_main}}}c"):
            ref = c_elem.attrib.get("r")
            if ref not in cell_values:
                continue
            f_elem = c_elem.find(f"{{{ns_main}}}f")
            if f_elem is None:
                continue
            val = cell_values[ref]
            v_elem = c_elem.find(f"{{{ns_main}}}v")
            if v_elem is None:
                v_elem = ET.SubElement(c_elem, f"{{{ns_main}}}v")
            if isinstance(val, str):
                c_elem.attrib["t"] = "str"
                v_elem.text = val
            else:
                c_elem.attrib.pop("t", None)
                if isinstance(val, int) and not isinstance(val, bool):
                    v_elem.text = str(val)
                else:
                    v_elem.text = repr(round(float(val), 12))
            updated += 1
        if updated != len(cell_values):
            raise RuntimeError(
                f"Caché de fórmulas incompleto en {sheet_name}: {updated}/{len(cell_values)}"
            )
        entries[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    tmp_path = ruta_xlsx.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(infos[name], data)
    tmp_path.replace(ruta_xlsx)


def construir_excel(datos_anio1: dict, ruta_salida: Path) -> Path:
    """Construye Distribuidora_HornoSur_2025.xlsx con las 5 hojas, estética BERITAN y caché de fórmulas."""
    wb = openpyxl.Workbook()
    # Hoja 1 (Portada_y_Resumen) se construye después de saber last_desp para rangos exactos
    construir_hoja_pedidos(wb, datos_anio1["pedidos_lineas"])
    last_desp = construir_hoja_despachos(wb, datos_anio1["despachos"])
    construir_hoja_productos(wb, datos_anio1["productos"])
    construir_hoja_costos_reparto(wb, datos_anio1["costos_reparto"])

    raiz = Path(__file__).resolve().parents[2]
    ruta_logo = raiz / "marca" / "logo.png"
    construir_portada_y_resumen(wb, last_desp, ruta_logo if ruta_logo.exists() else None)

    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta_salida)
    _inyectar_valores_cacheados_xlsx(ruta_salida, _calcular_valores_cacheados(datos_anio1))
    return ruta_salida


def cargar_generador(raiz: Path):
    ruta_gen = raiz / "03-salto-a-sql" / "scripts" / "generar_datos.py"
    spec = importlib.util.spec_from_file_location("generar_datos", ruta_gen)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"No se pudo cargar {ruta_gen}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


if __name__ == "__main__":
    raiz_repo = Path(__file__).resolve().parents[2]
    gen = cargar_generador(raiz_repo)
    datos_y1 = gen.generar_todo(raiz_repo, seed=202501, escribir_csv_crudo=False)
    salida = raiz_repo / "01-planilla" / "Distribuidora_HornoSur_2025.xlsx"
    construir_excel(datos_y1, salida)
    print(f"Planilla Año 1 generada en: {salida}")

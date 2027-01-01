from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
import json
import math
from pathlib import Path
import re
import sys
import unittest

from PIL import Image

RAIZ = Path(__file__).resolve().parents[1]
if str(RAIZ / "03-salto-a-sql" / "scripts") not in sys.path:
    sys.path.insert(0, str(RAIZ / "03-salto-a-sql" / "scripts"))

DIR_ETAPA2 = RAIZ / "02-tablero-excel"
DIR_PBI_V1 = DIR_ETAPA2 / "powerbi"
REPORT_V1 = DIR_PBI_V1 / "DistribuidoraExcel.Report"
SM_V1 = DIR_PBI_V1 / "DistribuidoraExcel.SemanticModel"

DIR_ETAPA4 = RAIZ / "04-tablero-sql"
DIR_PBI_V2 = DIR_ETAPA4 / "powerbi"
NOMBRE_PBI_V2 = "DistribuidoraSQL"
PBIP_V2 = DIR_PBI_V2 / f"{NOMBRE_PBI_V2}.pbip"
REPORT_V2 = DIR_PBI_V2 / f"{NOMBRE_PBI_V2}.Report"
SM_V2 = DIR_PBI_V2 / f"{NOMBRE_PBI_V2}.SemanticModel"
SPEC_V2 = DIR_PBI_V2 / "spec.json"

TERMINOS_PROHIBIDOS = [
    "espero que",
    "sin compromiso",
    "soluciones",
    "potenciar",
    "optimizar",
    "garantiz",
    "sin interés",
    "sin interes",
]

PALETA_BERITAN = [
    "#0F3828",
    "#C7AB6E",
    "#757566",
    "#E3D5BA",
    "#8C7440",
    "#1D5A41",
    "#A63A2B",
    "#042315",
]

TABLAS_BQ_REQUERIDAS = {
    "pedidos",
    "lineas_venta",
    "productos",
    "clientes",
    "retencion_clientes",
    "mejora_continua",
}


def _luminancia_relativa(hex_color: str) -> float:
    h = hex_color.lstrip("#")
    rgb = [int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4)]

    def lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = (lin(c) for c in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contraste(c1: str, c2: str) -> float:
    l1, l2 = _luminancia_relativa(c1), _luminancia_relativa(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _parsear_modelo(sm_dir: Path) -> tuple[set[tuple[str, str]], dict[str, dict], dict[str, str]]:
    """Extrae columnas, medidas (con descripción, formato, carpeta y DAX) y particiones M."""
    cols: set[tuple[str, str]] = set()
    medidas: dict[str, dict] = {}
    particiones_m: dict[str, str] = {}

    tables_dir = sm_dir / "definition" / "tables"
    for tmdl in sorted(tables_dir.glob("*.tmdl")):
        texto = tmdl.read_text(encoding="utf-8")
        m_tbl = re.match(r"^table\s+'?([^'\n]+)'?", texto)
        assert m_tbl, f"No se encontró nombre de tabla en {tmdl.name}"
        tname = m_tbl.group(1).strip()

        for cm in re.finditer(r"^\tcolumn\s+'?([^'\n]+)'?", texto, re.MULTILINE):
            cols.add((tname, cm.group(1).strip()))

        pm = re.search(
            r"^\tpartition\s+\S+\s*=\s*m\s*\n\t\tmode:\s*\w+\s*\n\t\tsource\s*=\s*\n(.*?)(?=\n\tannotation|\Z)",
            texto,
            re.MULTILINE | re.DOTALL,
        )
        if pm:
            particiones_m[tname] = pm.group(1)

        if tname == "Medidas":
            lines = texto.splitlines()
            i = 0
            pending_desc: list[str] = []
            while i < len(lines):
                line = lines[i]
                if line.startswith("\t///"):
                    pending_desc.append(line.split("///", 1)[1].strip())
                    i += 1
                    continue
                mm = re.match(r"^\tmeasure\s+'([^']+)'\s*=(.*)$", line)
                if mm:
                    mname = mm.group(1)
                    first_expr = mm.group(2).strip()
                    dax_lines = [first_expr] if first_expr else []
                    fmt = None
                    folder = None
                    desc = " ".join(pending_desc).strip()
                    pending_desc = []
                    i += 1
                    while i < len(lines):
                        l2 = lines[i]
                        if (
                            l2.startswith("\tmeasure ")
                            or l2.startswith("\tcolumn ")
                            or l2.startswith("\tpartition ")
                            or l2.startswith("\t///")
                        ):
                            break
                        if l2.startswith("\t\tformatString:"):
                            fmt = l2.split("formatString:", 1)[1].strip()
                        elif l2.startswith("\t\tdisplayFolder:"):
                            folder = l2.split("displayFolder:", 1)[1].strip()
                        elif l2.startswith("\t\tlineageTag:"):
                            pass
                        elif l2.startswith("\t\t\t"):
                            dax_lines.append(l2[3:])
                        i += 1
                    medidas[mname] = {
                        "fmt": fmt,
                        "folder": folder,
                        "dax": "\n".join(dax_lines).strip(),
                        "desc": desc,
                    }
                    continue
                pending_desc = []
                i += 1

    return cols, medidas, particiones_m


def _extraer_refs(obj: object, refs: list[tuple[str, str, str]]) -> None:
    if isinstance(obj, dict):
        if "Column" in obj and isinstance(obj["Column"], dict):
            col_obj = obj["Column"]
            src = col_obj.get("Expression", {}).get("SourceRef", {})
            if "Entity" in src and "Property" in col_obj:
                refs.append(("Column", src["Entity"], col_obj["Property"]))
        if "Measure" in obj and isinstance(obj["Measure"], dict):
            meas_obj = obj["Measure"]
            src = meas_obj.get("Expression", {}).get("SourceRef", {})
            if "Entity" in src and "Property" in meas_obj:
                refs.append(("Measure", src["Entity"], meas_obj["Property"]))
        for v in obj.values():
            _extraer_refs(v, refs)
    elif isinstance(obj, list):
        for item in obj:
            _extraer_refs(item, refs)


def _fmt_entero(val: Decimal | int) -> str:
    n = int(Decimal(val).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    return f"{n:,}".replace(",", ".")


def _fmt_peso(val: Decimal, decimales: int = 0) -> str:
    q = Decimal("1") if decimales == 0 else Decimal("0." + "0" * (decimales - 1) + "1")
    v = val.quantize(q, rounding=ROUND_HALF_UP)
    neg = v < 0
    av = abs(v)
    if decimales == 0:
        s = f"{int(av):,}".replace(",", ".")
    else:
        s = f"{av:,.{decimales}f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return f"-$ {s}" if neg else f"$ {s}"


def _fmt_pct1(val: Decimal) -> str:
    v = (val * Decimal("100")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return f"{v:.1f}%".replace(".", ",")


def _fmt_pp1(val: Decimal) -> str:
    v = val.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    sign = "+" if v > 0 else ("-" if v < 0 else "")
    return f"{sign}{abs(v):.1f}".replace(".", ",")


def _evaluar_tarjetas_v2(
    pedidos_slice: list[dict],
    retencion_slice: list[dict],
    mejora_slice: list[dict],
    simulador_pct: int = 50,
) -> dict[str, tuple[Decimal | str, str]]:
    """Replica fielmente en Python la lógica DAX de TODAS las medidas de tarjeta de v2.

    Devuelve {nombre_medida: (valor_crudo, texto_renderizado)}.
    """
    n_ped = len(pedidos_slice)
    meses_dist = len({p["mes"] for p in pedidos_slice})

    venta: Decimal | None = (
        sum((p["venta"] for p in pedidos_slice), Decimal("0.00")) if n_ped > 0 else None
    )
    costo: Decimal | None = (
        sum((p["costo"] for p in pedidos_slice), Decimal("0.00")) if n_ped > 0 else None
    )
    margen: Decimal | None = (venta - costo) if (venta is not None and costo is not None) else None
    flete: Decimal | None = (
        sum((p["flete_base"] for p in pedidos_slice), Decimal("0.00")) if n_ped > 0 else None
    )
    redesp: Decimal | None = (
        sum((p["costo_redespacho"] for p in pedidos_slice), Decimal("0.00")) if n_ped > 0 else None
    )
    flete_tot: Decimal | None = (flete + redesp) if (flete is not None and redesp is not None) else None
    queda: Decimal | None = (
        (margen - flete - redesp)
        if (margen is not None and flete is not None and redesp is not None)
        else None
    )

    margen_pct: Decimal | None = (
        (margen / venta) if (venta is not None and venta != 0 and margen is not None) else None
    )
    queda_pct: Decimal | None = (
        (queda / venta) if (venta is not None and venta != 0 and queda is not None) else None
    )

    ped_otif_cnt = sum(1 for p in pedidos_slice if p["es_otif"])
    ped_otif: int | None = ped_otif_cnt if ped_otif_cnt > 0 else None
    otif_pct: Decimal | None = (Decimal(ped_otif or 0) / Decimal(n_ped)) if n_ped > 0 else None

    parc_cnt = sum(1 for p in pedidos_slice if p["es_parcial"])
    parc: int | None = parc_cnt if parc_cnt > 0 else None
    parc_pct: Decimal | None = (Decimal(parc or 0) / Decimal(n_ped)) if n_ped > 0 else None

    p15_cnt = sum(1 for p in pedidos_slice if p["post_15"])
    p15: int | None = p15_cnt if p15_cnt > 0 else None
    p15_fr_cnt = sum(1 for p in pedidos_slice if p["post_15_fuera_regla"])
    p15_fr: int | None = p15_fr_cnt if p15_fr_cnt > 0 else None
    p15_fr_pct: Decimal | None = (Decimal(p15_fr or 0) / Decimal(p15)) if p15 else None

    costo_redesp_mes = (redesp / Decimal(meses_dist)) if (redesp is not None and meses_dist > 0) else Decimal("0.00")
    ahorro_mes = (Decimal(simulador_pct) / Decimal("100")) * costo_redesp_mes

    clientes_activos_cnt = len({p["cod_cliente"] for p in pedidos_slice})
    clientes_activos: int | None = clientes_activos_cnt if clientes_activos_cnt > 0 else None

    # Retención 45d
    evals_2p = [r for r in retencion_slice if r["evaluable_45d"] and r["tramo_parciales"] == "2 o más parciales"]
    aband_2p = sum(1 for r in evals_2p if r["dejo_de_pedir_45d"])
    pct_ab_2p: Decimal | None = (Decimal(aband_2p) / Decimal(len(evals_2p))) if evals_2p else None

    evals_0 = [r for r in retencion_slice if r["evaluable_45d"] and r["tramo_parciales"] == "0 parciales"]
    aband_0 = sum(1 for r in evals_0 if r["dejo_de_pedir_45d"])
    pct_ab_0: Decimal | None = (Decimal(aband_0) / Decimal(len(evals_0))) if evals_0 else None

    # Mejora continua (Página 4)
    mc_rows = [r for r in mejora_slice if r["deposito"] in ("Montevideo", "Canelones")]
    ped_ant_mc: int | None = sum(r["pedidos_antes"] for r in mc_rows) if mc_rows else None
    ped_des_mc: int | None = sum(r["pedidos_despues"] for r in mc_rows) if mc_rows else None
    otif_ant_mc: Decimal | None = (
        sum((r["otif_antes_pct"] / Decimal("100")) * Decimal(r["pedidos_antes"]) for r in mc_rows)
        / Decimal(ped_ant_mc)
        if ped_ant_mc
        else None
    )
    otif_des_mc: Decimal | None = (
        sum((r["otif_despues_pct"] / Decimal("100")) * Decimal(r["pedidos_despues"]) for r in mc_rows)
        / Decimal(ped_des_mc)
        if ped_des_mc
        else None
    )
    mejora_otif_pp: Decimal | None = (
        (otif_des_mc - otif_ant_mc) * Decimal("100")
        if (otif_ant_mc is not None and otif_des_mc is not None)
        else None
    )
    parc_ant_mc: Decimal | None = (
        Decimal(sum(r["parciales_antes"] for r in mc_rows)) / Decimal(ped_ant_mc)
        if ped_ant_mc
        else None
    )
    parc_des_mc: Decimal | None = (
        Decimal(sum(r["parciales_despues"] for r in mc_rows)) / Decimal(ped_des_mc)
        if ped_des_mc
        else None
    )
    red_ped_ant_mc: Decimal | None = (
        sum((r["costo_redespacho_antes"] for r in mc_rows), Decimal("0.00")) / Decimal(ped_ant_mc)
        if ped_ant_mc
        else None
    )
    red_ped_des_mc: Decimal | None = (
        sum((r["costo_redespacho_despues"] for r in mc_rows), Decimal("0.00")) / Decimal(ped_des_mc)
        if ped_des_mc
        else None
    )
    parc_evit_mc: Decimal | None = (
        sum((r["parciales_evitados_estimados"] for r in mc_rows), Decimal("0.00")) if mc_rows else None
    )
    ahorro_est_mc: Decimal | None = (
        sum((r["ahorro_estimado_redespacho"] for r in mc_rows), Decimal("0.00")) if mc_rows else None
    )

    # Tarjetas (o cero)
    venta_0 = venta if venta is not None else Decimal("0")
    margen_0 = margen if margen is not None else Decimal("0")
    flete_tot_0 = flete_tot if flete_tot is not None else Decimal("0")
    queda_0 = queda if queda is not None else Decimal("0")
    pedidos_0 = Decimal(n_ped)
    parc_0 = Decimal(parc or 0)
    redesp_0 = redesp if redesp is not None else Decimal("0")
    p15_fr_0 = Decimal(p15_fr or 0)
    ahorro_mes_0 = ahorro_mes
    clientes_0 = Decimal(clientes_activos or 0)
    ahorro_est_0 = ahorro_est_mc if ahorro_est_mc is not None else Decimal("0")

    # Tarjetas texto
    otif_tarj = "Sin pedidos" if n_ped == 0 else _fmt_pct1(otif_pct or Decimal("0"))
    margen_tarj = "Sin ventas" if (venta is None or venta == 0) else _fmt_pct1(margen_pct or Decimal("0"))
    aband_tarj = "Sin evaluables" if pct_ab_2p is None else _fmt_pct1(pct_ab_2p)
    mejora_otif_tarj = "Sin datos" if mejora_otif_pp is None else f"{_fmt_pp1(mejora_otif_pp)} pp"
    parc_des_tarj = "Sin datos" if not ped_des_mc else _fmt_pct1(parc_des_mc or Decimal("0"))
    red_ped_des_tarj = "Sin datos" if not ped_des_mc else _fmt_peso(red_ped_des_mc or Decimal("0"), 1)

    # Detalles de tarjeta
    txt_venta = "sin pedidos en el filtro" if n_ped == 0 else f"{_fmt_entero(n_ped)} pedidos en el período"
    txt_margen = "sin ventas" if (venta is None or venta == 0) else f"{_fmt_pct1(margen_pct or Decimal('0'))} sobre venta"
    txt_flete = (
        "sin re-despachos"
        if n_ped == 0
        else f"re-despacho: {_fmt_peso(redesp or Decimal('0'), 0)}"
    )
    txt_queda = "sin ventas" if (venta is None or venta == 0) else f"{_fmt_pct1(queda_pct or Decimal('0'))} de la venta"
    txt_otif = "sin pedidos" if n_ped == 0 else f"{_fmt_entero(ped_otif or 0)} completos a tiempo"
    txt_parc = "sin pedidos" if n_ped == 0 else f"{_fmt_pct1(parc_pct or Decimal('0'))} de los pedidos"
    txt_p15 = "sin pedidos post-15" if not p15 else f"{_fmt_pct1(p15_fr_pct or Decimal('0'))} de los post-15:00"
    txt_ahorro = (
        "sin re-despachos en el filtro"
        if n_ped == 0
        else f"en promedio el re-despacho cuesta {_fmt_peso(costo_redesp_mes, 0)} / mes"
    )
    txt_aband = (
        "sin base con 0 parciales"
        if pct_ab_0 is None
        else f"vs. {_fmt_pct1(pct_ab_0)} con 0 parciales"
    )
    txt_mejora_otif = (
        "sin datos en el filtro"
        if otif_ant_mc is None or otif_des_mc is None
        else f"{_fmt_pct1(otif_ant_mc)} antes → {_fmt_pct1(otif_des_mc)} después"
    )
    txt_parc_mejora = (
        "sin datos en el filtro"
        if parc_ant_mc is None or parc_des_mc is None
        else f"antes {_fmt_pct1(parc_ant_mc)} ({_fmt_pp1((parc_des_mc - parc_ant_mc) * Decimal('100'))} pp)"
    )
    txt_red_ped = (
        "sin datos en el filtro"
        if red_ped_ant_mc is None
        else f"antes {_fmt_peso(red_ped_ant_mc, 1)} / pedido"
    )
    txt_ahorro_est = (
        "sin entregas parciales evitadas"
        if parc_evit_mc is None
        else f"est.: {_fmt_entero(parc_evit_mc)} entregas parciales evitadas"
    )

    return {
        "Venta (o cero)": (venta_0, _fmt_peso(venta_0, 0)),
        "Margen comercial (o cero)": (margen_0, _fmt_peso(margen_0, 0)),
        "Flete + re-despacho (o cero)": (flete_tot_0, _fmt_peso(flete_tot_0, 0)),
        "Queda (o cero)": (queda_0, _fmt_peso(queda_0, 0)),
        "Pedidos (o cero)": (pedidos_0, _fmt_entero(pedidos_0)),
        "Entregas parciales (o cero)": (parc_0, _fmt_entero(parc_0)),
        "Costo de re-despacho (o cero)": (redesp_0, _fmt_peso(redesp_0, 0)),
        "Pedidos post-15 fuera de regla (o cero)": (p15_fr_0, _fmt_entero(p15_fr_0)),
        "Ahorro por mes (o cero)": (ahorro_mes_0, _fmt_peso(ahorro_mes_0, 0)),
        "Clientes activos (o cero)": (clientes_0, _fmt_entero(clientes_0)),
        "OTIF % (tarjeta)": (otif_tarj, otif_tarj),
        "Margen % (tarjeta)": (margen_tarj, margen_tarj),
        "% abandono 45d (2+ parciales) (tarjeta)": (aband_tarj, aband_tarj),
        "Mejora OTIF (pp) (tarjeta)": (mejora_otif_tarj, mejora_otif_tarj),
        "Parciales después % (Lean) (tarjeta)": (parc_des_tarj, parc_des_tarj),
        "Re-despacho / pedido después (Lean) (tarjeta)": (red_ped_des_tarj, red_ped_des_tarj),
        "Ahorro estimado en re-despachos (o cero)": (ahorro_est_0, _fmt_peso(ahorro_est_0, 0)),
        "Texto venta": (txt_venta, txt_venta),
        "Texto margen": (txt_margen, txt_margen),
        "Texto flete": (txt_flete, txt_flete),
        "Texto queda": (txt_queda, txt_queda),
        "Texto otif": (txt_otif, txt_otif),
        "Texto parciales": (txt_parc, txt_parc),
        "Texto post-15": (txt_p15, txt_p15),
        "Texto ahorro": (txt_ahorro, txt_ahorro),
        "Texto abandono 45d": (txt_aband, txt_aband),
        "Texto mejora OTIF": (txt_mejora_otif, txt_mejora_otif),
        "Texto parciales mejora": (txt_parc_mejora, txt_parc_mejora),
        "Texto re-despacho pedido": (txt_red_ped, txt_red_ped),
        "Texto ahorro estimado": (txt_ahorro_est, txt_ahorro_est),
    }


class TestPbipV2(unittest.TestCase):
    def test_pbip_v2_continuidad_con_v1_y_fuente_bigquery(self) -> None:
        self.assertTrue(PBIP_V2.exists(), f"Falta archivo .pbip v2 en {PBIP_V2}")
        self.assertTrue(REPORT_V2.is_dir(), f"Falta carpeta .Report v2 en {REPORT_V2}")
        self.assertTrue(SM_V2.is_dir(), f"Falta carpeta .SemanticModel v2 en {SM_V2}")
        self.assertTrue(SPEC_V2.exists(), f"Falta {SPEC_V2}")

        pbip = json.loads(PBIP_V2.read_text(encoding="utf-8"))
        self.assertEqual(pbip["artifacts"][0]["report"]["path"], f"{NOMBRE_PBI_V2}.Report")

        # 1. Continuidad de páginas: las primeras 3 tienen exactamente los mismos displayName que v1 + Mejora continua
        pages_v1 = json.loads((REPORT_V1 / "definition" / "pages" / "pages.json").read_text(encoding="utf-8"))
        names_v1 = [
            json.loads((REPORT_V1 / "definition" / "pages" / pid / "page.json").read_text(encoding="utf-8"))["displayName"]
            for pid in pages_v1["pageOrder"]
        ]
        pages_v2 = json.loads((REPORT_V2 / "definition" / "pages" / "pages.json").read_text(encoding="utf-8"))
        self.assertEqual(len(pages_v2["pageOrder"]), 4, "Tablero v2 debe tener exactamente 4 páginas")

        names_v2 = []
        fondos_ref = []
        for pid in pages_v2["pageOrder"]:
            pjson = json.loads((REPORT_V2 / "definition" / "pages" / pid / "page.json").read_text(encoding="utf-8"))
            names_v2.append(pjson["displayName"])
            self.assertEqual(pjson["width"], 1280)
            self.assertEqual(pjson["height"], 720)
            bg_img = pjson["objects"]["background"][0]["properties"]["image"]["image"]
            fondos_ref.append(bg_img["url"]["expr"]["ResourcePackageItem"]["ItemName"])

        self.assertEqual(names_v2[:3], names_v1, "Las primeras 3 páginas de v2 deben conservar exactamente los nombres de v1")
        self.assertEqual(names_v2, ["Resumen", "Expedición y OTIF", "Comercial y clientes", "Mejora continua"])

        res_dir = REPORT_V2 / "StaticResources" / "RegisteredResources"
        fondos_png = sorted(res_dir.glob("fondo-*.png"))
        self.assertEqual(len(fondos_png), 4, f"Se esperaban 4 fondo-*.png, hay {len(fondos_png)}")
        self.assertEqual(sorted(p.name for p in fondos_png), sorted(fondos_ref))
        for png in fondos_png:
            with Image.open(png) as im:
                self.assertEqual(im.size, (2560, 1440), f"{png.name} debe ser 2560x1440")

        # 2. Continuidad de medidas: todas las medidas base de v1 existen con idéntico nombre en v2
        _, medidas_v1, _ = _parsear_modelo(SM_V1)
        _, medidas_v2, particiones_v2 = _parsear_modelo(SM_V2)
        faltantes_v1 = sorted(set(medidas_v1) - set(medidas_v2))
        self.assertEqual(faltantes_v1, [], f"Medidas de v1 ausentes en v2: {faltantes_v1}")

        # 3. expressions.tmdl define parámetro Proyecto
        expr_path = SM_V2 / "definition" / "expressions.tmdl"
        self.assertTrue(expr_path.exists(), "Falta definition/expressions.tmdl en v2")
        expr_txt = expr_path.read_text(encoding="utf-8")
        self.assertRegex(
            expr_txt,
            r'expression\s+Proyecto\s*=\s*"[^"]+"',
            "expressions.tmdl de v2 debe definir el parámetro Proyecto",
        )
        self.assertIn("IsParameterQuery=true", expr_txt)
        self.assertIn('Type="Text"', expr_txt)
        self.assertIn("IsParameterQueryRequired=true", expr_txt)

        # 4. Todas las particiones M leen GoogleBigQuery.Database del esquema distribuidora
        self.assertGreaterEqual(len(particiones_v2), 6, "v2 debe tener al menos 6 particiones M leyendo BigQuery")
        tablas_bq_encontradas: set[str] = set()
        for tname, m_code in particiones_v2.items():
            self.assertIn(
                "GoogleBigQuery.Database([BillingProject = Proyecto])",
                m_code,
                f"Tabla {tname} debe leer GoogleBigQuery.Database([BillingProject = Proyecto])",
            )
            self.assertIn(
                '[Name = "distribuidora", Kind = "Schema"]',
                m_code,
                f"Tabla {tname} debe leer del esquema 'distribuidora'",
            )
            self.assertIn(
                "Table.TransformColumnTypes",
                m_code,
                f"Tabla {tname} debe tipar explícitamente sus columnas",
            )
            self.assertNotIn("Excel.Workbook", m_code, f"Tabla {tname} no debe depender de Excel")
            mt = re.search(r'\[Name = "([^"]+)", Kind = "Table"\]', m_code)
            if mt:
                tablas_bq_encontradas.add(mt.group(1))

        self.assertTrue(
            TABLAS_BQ_REQUERIDAS.issubset(tablas_bq_encontradas),
            f"Faltan tablas BigQuery en particiones M: {sorted(TABLAS_BQ_REQUERIDAS - tablas_bq_encontradas)}",
        )

        # 5. Calendario cubre 24 meses (2025-01-01 a 2026-12-31)
        cal_txt = (SM_V2 / "definition" / "tables" / "Calendario.tmdl").read_text(encoding="utf-8")
        self.assertIn("DATE ( 2025, 1, 1 )", cal_txt)
        self.assertIn("DATE ( 2026, 12, 31 )", cal_txt)

        # 6. Tema BERITAN, WCAG AA, negocio inventado y cero términos prohibidos
        tema = json.loads((res_dir / "TemaBeritan.json").read_text(encoding="utf-8"))
        self.assertEqual(tema["dataColors"], PALETA_BERITAN)
        self.assertIn("Roboto", tema["textClasses"]["callout"]["fontFace"])
        self.assertGreaterEqual(_contraste(tema["foreground"], tema["background"]), 4.5)
        self.assertGreaterEqual(_contraste(tema["foregroundNeutralSecondary"], tema["background"]), 4.5)
        self.assertGreaterEqual(_contraste(tema["good"], tema["background"]), 4.5)
        self.assertGreaterEqual(_contraste(tema["bad"], tema["background"]), 4.5)

        spec = json.loads(SPEC_V2.read_text(encoding="utf-8"))
        self.assertEqual(spec.get("negocio"), "Distribuidora inventada")
        self.assertEqual(len(spec.get("paginas", [])), 4)

        archivos_texto = (
            list(REPORT_V2.rglob("*.json"))
            + list(SM_V2.rglob("*.tmdl"))
            + list(SM_V2.rglob("*.json"))
            + [PBIP_V2, SPEC_V2]
        )
        script_v2 = DIR_ETAPA4 / "scripts" / "armar_powerbi.py"
        if script_v2.exists():
            archivos_texto.append(script_v2)
        for fpath in archivos_texto:
            contenido = fpath.read_text(encoding="utf-8").lower()
            for term in TERMINOS_PROHIBIDOS:
                self.assertNotIn(term, contenido, f"Término prohibido '{term}' en {fpath}")

    def test_pbip_v2_integridad_tmdl_pbir_y_sin_parciales(self) -> None:
        self.assertTrue(SM_V2.is_dir(), f"Falta {SM_V2}")
        self.assertTrue(REPORT_V2.is_dir(), f"Falta {REPORT_V2}")

        ver = json.loads((REPORT_V2 / "definition" / "version.json").read_text(encoding="utf-8"))
        self.assertEqual(ver.get("version"), "2.0.0")

        cols, medidas, _ = _parsear_modelo(SM_V2)
        medidas_texto = {
            mname
            for mname, info in medidas.items()
            if info["fmt"] is None or "FORMAT (" in info["dax"] or "FORMAT(" in info["dax"]
        }

        bad_refs: list[tuple[str, str, str, str]] = []
        used_direct: set[str] = set()
        text_measure_violations: list[str] = []
        partial_chart_interactions: list[str] = []
        bad_interaction_ids: list[str] = []

        simulador_encontrado = False
        slicers_dia_encontrados = 0
        slicers_deposito_por_pag: dict[str, int] = {}
        slicers_anio_por_pag: dict[str, int] = {}
        ahorro_rotulado_ok = False
        ahorro_nota_metodologica_ok = False

        pages_meta = json.loads((REPORT_V2 / "definition" / "pages" / "pages.json").read_text(encoding="utf-8"))
        for pid in pages_meta["pageOrder"]:
            pdir = REPORT_V2 / "definition" / "pages" / pid
            pjson = json.loads((pdir / "page.json").read_text(encoding="utf-8"))
            pname = pjson["displayName"]
            interacciones = pjson.get("visualInteractions", [])
            no_filter_pairs = {
                (it["source"], it["target"])
                for it in interacciones
                if it.get("type") == "NoFilter"
            }

            visuals: dict[str, dict] = {}
            cajas = []
            for vpath in sorted((pdir / "visuals").glob("*/visual.json")):
                vj = json.loads(vpath.read_text(encoding="utf-8"))
                vname = vj["name"]
                visuals[vname] = vj
                vtype = vj["visual"]["visualType"]

                refs: list[tuple[str, str, str]] = []
                _extraer_refs(vj, refs)
                for kind, ent, prop in refs:
                    if kind == "Measure":
                        if ent != "Medidas" or prop not in medidas:
                            bad_refs.append((f"{pname}:{vname}", kind, ent, prop))
                        else:
                            used_direct.add(prop)
                    else:
                        if (ent, prop) not in cols:
                            bad_refs.append((f"{pname}:{vname}", kind, ent, prop))

                q = vj["visual"].get("query", {})
                q_refs: list[tuple[str, str, str]] = []
                _extraer_refs(q.get("queryState", {}), q_refs)
                for kind, ent, prop in q_refs:
                    if kind == "Measure" and prop in medidas_texto and vtype not in ("card", "tableEx"):
                        text_measure_violations.append(f"{pname}:{vname} ({vtype}) usa medida texto '{prop}'")

                sort_refs: list[tuple[str, str, str]] = []
                _extraer_refs(q.get("sortDefinition", {}), sort_refs)
                for kind, ent, prop in sort_refs:
                    if kind == "Measure" and prop in medidas_texto:
                        text_measure_violations.append(f"{pname}:{vname} ({vtype}) ordena por medida texto '{prop}'")

                if vtype == "textbox":
                    raw_txt = json.dumps(vj, ensure_ascii=False)
                    self.assertNotIn("#8C7440", raw_txt, f"Textbox {pname}:{vname} no debe usar bronce #8C7440")
                    if pname == "Mejora continua":
                        low = raw_txt.lower()
                        if ("estimación directa" in low or "supone que sin estándar" in low) and (
                            "sin asignar montos monetarios" in low or "no monetiza retención" in low
                        ):
                            ahorro_nota_metodologica_ok = True

                # Verificar holgura de anchos de columna en tableEx para evitar scrollbar horizontal
                if vtype == "tableEx":
                    cw_list = vj["visual"].get("objects", {}).get("columnWidth", [])
                    if cw_list:
                        suma_w = sum(
                            float(item["properties"]["value"]["expr"]["Literal"]["Value"].rstrip("D"))
                            for item in cw_list
                        )
                        cont_w = float(vj["position"]["width"])
                        self.assertLessEqual(
                            suma_w,
                            cont_w - 10.0,
                            f"Tabla {pname}:{vname} suma {suma_w}px de columnas en contenedor {cont_w}px (<10px holgura)",
                        )

                # Verificar título del KPI Ahorro estimado en Page 4
                if pname == "Mejora continua" and vtype == "card":
                    title_prop = (
                        vj["visual"]
                        .get("visualContainerObjects", {})
                        .get("title", [{}])[0]
                        .get("properties", {})
                        .get("text", {})
                        .get("expr", {})
                        .get("Literal", {})
                        .get("Value", "")
                    ).lower()
                    if "ahorro estimado" in title_prop and "re-despacho" in title_prop:
                        ahorro_rotulado_ok = True

                if vtype == "slicer":
                    s_refs: list[tuple[str, str, str]] = []
                    _extraer_refs(q, s_refs)
                    cols_slicer = {(ent, prop) for kind, ent, prop in s_refs if kind == "Column"}

                    if any(prop == "deposito" for _, prop in cols_slicer):
                        slicers_deposito_por_pag[pname] = slicers_deposito_por_pag.get(pname, 0) + 1
                    if ("Calendario", "Año") in cols_slicer:
                        slicers_anio_por_pag[pname] = slicers_anio_por_pag.get(pname, 0) + 1

                    if any(ent == "Simulador" for ent, _ in cols_slicer):
                        simulador_encontrado = True
                        objs = vj["visual"].get("objects", {})
                        sel = objs.get("selection", [{}])[0].get("properties", {})
                        self.assertEqual(sel.get("singleSelect", {}).get("expr", {}).get("Literal", {}).get("Value"), "true")
                        self.assertEqual(sel.get("strictSingleSelect", {}).get("expr", {}).get("Literal", {}).get("Value"), "true")
                        gen = objs.get("general", [{}])[0].get("properties", {})
                        self.assertIn("filter", gen, "Slicer simulador debe definir objects.general.filter")
                        self.assertIn("'50 de cada 100'", json.dumps(gen["filter"], ensure_ascii=False))

                    if ("Calendario", "Día") in cols_slicer:
                        slicers_dia_encontrados += 1
                        fcfg = vj.get("filterConfig", {}).get("filters", [])
                        self.assertTrue(fcfg, f"Slicer Calendario[Día] en {pname} debe excluir domingo")
                        valores = [
                            val[0]["Literal"]["Value"].strip("'").lower()
                            for f in fcfg
                            for w in f.get("filter", {}).get("Where", [])
                            for val in w.get("Condition", {}).get("In", {}).get("Values", [])
                        ]
                        self.assertNotIn("domingo", valores)
                        self.assertEqual(set(valores), {"lunes", "martes", "miércoles", "jueves", "viernes", "sábado"})

                pos = vj["position"]
                vco = vj["visual"].get("visualContainerObjects", {})
                bg_show = (
                    vco.get("background", [{}])[0]
                    .get("properties", {})
                    .get("show", {})
                    .get("expr", {})
                    .get("Literal", {})
                    .get("Value", "true")
                )
                cajas.append((vname, vtype, bg_show != "false", pos["x"], pos["y"], pos["x"] + pos["width"], pos["y"] + pos["height"]))
                self.assertGreaterEqual(pos["x"], 0)
                self.assertGreaterEqual(pos["y"], 0)
                self.assertLessEqual(pos["x"] + pos["width"], 1280.5)
                self.assertLessEqual(pos["y"] + pos["height"], 720.5)

            # Verificar bad_interaction_ids y partial_chart_interactions
            for it in interacciones:
                if it["source"] not in visuals or it["target"] not in visuals:
                    bad_interaction_ids.append(f"{pname}:{it['source']}->{it['target']}")

            data_visuals = [vn for vn, vj in visuals.items() if vj["visual"].get("query")]
            for vn, vj in visuals.items():
                vtype = vj["visual"]["visualType"]
                if vn in data_visuals and vtype not in ("card", "slicer", "textbox", "actionButton"):
                    otros = [o for o in data_visuals if o != vn]
                    bloqueados = [o for o in otros if (vn, o) in no_filter_pairs]
                    if 0 < len(bloqueados) < len(otros):
                        partial_chart_interactions.append(f"{pname}:{vn} ({vtype}) bloquea {len(bloqueados)}/{len(otros)}")

            for idx_a, a in enumerate(cajas):
                for b in cajas[idx_a + 1 :]:
                    if not a[2] or not b[2]:
                        continue
                    ox = min(a[5], b[5]) - max(a[3], b[3])
                    oy = min(a[6], b[6]) - max(a[4], b[4])
                    self.assertFalse(ox > 1 and oy > 1, f"Solapamiento en {pname}: {a[0]} ({a[1]}) y {b[0]} ({b[1]})")

        self.assertEqual(bad_refs, [], f"Referencias rotas: {bad_refs}")
        self.assertEqual(text_measure_violations, [], f"Violaciones medidas de texto: {text_measure_violations}")
        self.assertEqual(partial_chart_interactions, [], f"Interacciones parciales: {partial_chart_interactions}")
        self.assertEqual(bad_interaction_ids, [], f"IDs inválidos en visualInteractions: {bad_interaction_ids}")
        self.assertTrue(simulador_encontrado, "Falta slicer Simulador")
        self.assertGreaterEqual(slicers_dia_encontrados, 3, "Las 3 páginas operativas deben filtrar Calendario[Día] sin domingo")
        for pname in ("Resumen", "Expedición y OTIF", "Comercial y clientes", "Mejora continua"):
            self.assertGreaterEqual(slicers_deposito_por_pag.get(pname, 0), 1, f"Falta slicer Depósito en {pname}")
        for pname in ("Resumen", "Expedición y OTIF", "Comercial y clientes"):
            self.assertGreaterEqual(slicers_anio_por_pag.get(pname, 0), 1, f"Falta slicer Año en {pname}")

        # Clausura transitiva de uso de medidas
        used = set(used_direct)
        cambio = True
        while cambio:
            cambio = False
            for mname in list(used):
                for ref_name in re.findall(r"\[([^\]]+)\]", medidas[mname]["dax"]):
                    if ref_name in medidas and ref_name not in used:
                        used.add(ref_name)
                        cambio = True
        unused_measures = sorted(set(medidas) - used)
        self.assertEqual(unused_measures, [], f"Medidas sin usar en v2: {unused_measures}")

        # Formatos monetarios negativos explícitos
        format_violations: list[str] = []
        for mname, info in medidas.items():
            fmt = info["fmt"] or ""
            if "$" in fmt and "-\\$ " not in fmt and "-$ " not in fmt:
                format_violations.append(f"formatString sin negativo explícito en '{mname}': {fmt}")
            for fmt_lit in re.findall(r'FORMAT\s*\([^,]+,\s*"([^"]+)"', info["dax"]):
                if "$" in fmt_lit and "-$ " not in fmt_lit:
                    format_violations.append(f"FORMAT sin sección negativa '-$ ' en '{mname}': {fmt_lit}")
        self.assertEqual(format_violations, [], f"Formatos monetarios incompletos: {format_violations}")

        # Ahorro estimado explícitamente rotulado como estimación directa de re-despachos (sin monetizar clientes)
        self.assertTrue(ahorro_rotulado_ok, "Falta tarjeta 'Ahorro estimado en re-despachos' en Página 4")
        self.assertTrue(ahorro_nota_metodologica_ok, "Falta nota metodológica explícita en Página 4 aclarando no monetizar clientes")
        self.assertIn("Ahorro estimado en re-despachos", medidas)
        desc_ahorro = medidas["Ahorro estimado en re-despachos"]["desc"].lower()
        self.assertIn("estimación", desc_ahorro)
        self.assertIn("re-despacho", desc_ahorro)
        self.assertIn("sin monetizar", desc_ahorro)

    def test_pbip_v2_combinaciones_vacias_canelones_2025(self) -> None:
        self.assertTrue(REPORT_V2.is_dir(), f"Falta {REPORT_V2}")
        self.assertTrue(SM_V2.is_dir(), f"Falta {SM_V2}")

        import comprobar

        modelo = comprobar.construir_modelo_limpio(RAIZ)
        pedidos = modelo["pedidos"]
        retencion = modelo["retencion_clientes"]
        mejora = [r for r in modelo["mejora_continua"] if r["deposito"] in ("Montevideo", "Canelones")]

        # 1. Recolectar TODAS las medidas usadas en visuales tipo 'card' del informe v2
        card_measures_report: dict[str, bool] = {}  # medida -> es_detalle_chico
        pages_meta = json.loads((REPORT_V2 / "definition" / "pages" / "pages.json").read_text(encoding="utf-8"))
        for pid in pages_meta["pageOrder"]:
            pdir = REPORT_V2 / "definition" / "pages" / pid
            for vpath in sorted((pdir / "visuals").glob("*/visual.json")):
                vj = json.loads(vpath.read_text(encoding="utf-8"))
                if vj["visual"]["visualType"] != "card":
                    continue
                refs: list[tuple[str, str, str]] = []
                _extraer_refs(vj["visual"].get("query", {}), refs)
                pos_h = float(vj["position"]["height"])
                es_detalle = pos_h <= 40.0
                for kind, ent, prop in refs:
                    if kind == "Measure" and ent == "Medidas":
                        card_measures_report[prop] = es_detalle

        self.assertGreaterEqual(len(card_measures_report), 25, "Se esperaban >=25 medidas de tarjeta en las 4 páginas")

        # 2. Construir el conjunto exhaustivo de combinaciones de filtros:
        #    - Total 24 meses
        #    - Todas las combinaciones (Año x Depósito), incluyendo (2025, Canelones) = 0 pedidos
        #    - Todas las combinaciones (Mes x Depósito x Zona) (24 x 2 x 3 = 144 combinaciones)
        #    - Los 7 pedidos de 2026 con venta_neta == 0.00 (como grupo y cada uno individualmente)
        #    - Página 4 por depósito (Total, Montevideo, Canelones, y vacío)
        meses = sorted({p["mes"] for p in pedidos})
        deps = ["Montevideo", "Canelones"]
        zonas = ["Montevideo", "Área Metropolitana", "Interior"]
        cero_venta_2026 = [p for p in pedidos if p["anio"] == 2026 and p["venta"] == Decimal("0.00")]
        self.assertEqual(len(cero_venta_2026), 7, "Deben existir exactamente 7 pedidos 2026 con venta_neta == 0.00")

        escenarios: list[tuple[str, list[dict], list[dict], list[dict]]] = [
            ("Total 24m", pedidos, retencion, mejora),
            ("Page4 Total", pedidos, retencion, mejora),
            ("Page4 Montevideo", [p for p in pedidos if p["deposito"] == "Montevideo"], [r for r in retencion if r["deposito_principal"] == "Montevideo"], [m for m in mejora if m["deposito"] == "Montevideo"]),
            ("Page4 Canelones", [p for p in pedidos if p["deposito"] == "Canelones"], [r for r in retencion if r["deposito_principal"] == "Canelones"], [m for m in mejora if m["deposito"] == "Canelones"]),
            ("Page4 Vacío", [], [], []),
        ]

        for anio in (2025, 2026):
            for dep in deps:
                sub_p = [p for p in pedidos if p["anio"] == anio and p["deposito"] == dep]
                sub_r = [r for r in retencion if r["anio"] == anio and r["deposito_principal"] == dep]
                sub_m = [m for m in mejora if m["deposito"] == dep]
                escenarios.append((f"Anio={anio}|Dep={dep}", sub_p, sub_r, sub_m))

        for mes in meses:
            anio_m = int(mes[:4])
            for dep in deps:
                for zona in zonas:
                    sub_p = [p for p in pedidos if p["mes"] == mes and p["deposito"] == dep and p["zona"] == zona]
                    sub_r = [r for r in retencion if r["anio"] == anio_m and r["deposito_principal"] == dep]
                    sub_m = [m for m in mejora if m["deposito"] == dep]
                    escenarios.append((f"Mes={mes}|Dep={dep}|Zona={zona}", sub_p, sub_r, sub_m))

        escenarios.append(("Solo 7 pedidos venta==0", cero_venta_2026, [], []))
        for p0 in cero_venta_2026:
            escenarios.append((f"Pedido venta==0 {p0['nro_pedido']}", [p0], [], []))

        # Confirmar que (2025, Canelones) realmente tiene 0 pedidos
        can_2025 = [p for p in pedidos if p["anio"] == 2025 and p["deposito"] == "Canelones"]
        self.assertEqual(len(can_2025), 0, "Canelones en 2025 debe tener 0 pedidos")

        # 3. Evaluar cada escenario y validar CADA medida de tarjeta del informe
        for nombre_esc, sub_p, sub_r, sub_m in escenarios:
            res = _evaluar_tarjetas_v2(sub_p, sub_r, sub_m)
            # Toda medida usada en 'card' del reporte debe existir en el evaluador
            faltantes = sorted(set(card_measures_report) - set(res))
            self.assertEqual(faltantes, [], f"Medidas de tarjeta no evaluadas en {nombre_esc}: {faltantes}")

            for mname, es_detalle in card_measures_report.items():
                raw, txt = res[mname]
                self.assertIsNotNone(raw, f"{nombre_esc} -> {mname} devolvió None")
                self.assertIsInstance(txt, str, f"{nombre_esc} -> {mname} no produjo texto")
                self.assertNotEqual(txt.strip(), "", f"{nombre_esc} -> {mname} devolvió vacío")
                low = txt.lower()
                for malo in ("(en blanco)", "blank", "nan", "inf", "none", "#div", "#err"):
                    self.assertNotIn(malo, low, f"{nombre_esc} -> {mname} devolvió '{txt}'")

                if isinstance(raw, Decimal):
                    self.assertFalse(math.isnan(float(raw)), f"{nombre_esc} -> {mname} es NaN")
                    self.assertFalse(math.isinf(float(raw)), f"{nombre_esc} -> {mname} es Inf")
                    if raw < 0 and "$" in txt:
                        self.assertTrue(
                            txt.startswith("-$ "),
                            f"{nombre_esc} -> {mname} valor negativo mal formateado: '{txt}'",
                        )

                # Longitud controlada para evitar texto cortado en tarjetas
                max_len = 52 if es_detalle else 22
                self.assertLessEqual(
                    len(txt),
                    max_len,
                    f"{nombre_esc} -> {mname} demasiado largo ({len(txt)} > {max_len}): '{txt}'",
                )

            # Aserciones específicas en el caso crítico Canelones x 2025
            if nombre_esc == "Anio=2025|Dep=Canelones":
                self.assertEqual(res["Venta (o cero)"][0], Decimal("0"))
                self.assertEqual(res["Queda (o cero)"][0], Decimal("0"))
                self.assertEqual(res["Pedidos (o cero)"][0], Decimal("0"))
                self.assertEqual(res["OTIF % (tarjeta)"][1], "Sin pedidos")
                self.assertEqual(res["Margen % (tarjeta)"][1], "Sin ventas")
                self.assertEqual(res["% abandono 45d (2+ parciales) (tarjeta)"][1], "Sin evaluables")
                self.assertEqual(res["Texto venta"][1], "sin pedidos en el filtro")
                self.assertEqual(res["Texto margen"][1], "sin ventas")
                self.assertEqual(res["Texto queda"][1], "sin ventas")
                self.assertEqual(res["Texto flete"][1], "sin re-despachos")
                self.assertEqual(res["Texto ahorro"][1], "sin re-despachos en el filtro")

            # Aserciones específicas en los 7 pedidos con venta_neta == 0.00 (Queda negativo!)
            if nombre_esc == "Solo 7 pedidos venta==0":
                self.assertEqual(res["Venta (o cero)"][0], Decimal("0.00"))
                self.assertLess(res["Queda (o cero)"][0], Decimal("0"))
                self.assertTrue(res["Queda (o cero)"][1].startswith("-$ "))
                self.assertEqual(res["Margen % (tarjeta)"][1], "Sin ventas")
                self.assertEqual(res["Texto margen"][1], "sin ventas")
                self.assertEqual(res["Texto queda"][1], "sin ventas")

            # Aserciones específicas en Page 4 Total (cifras conciliadas)
            if nombre_esc == "Page4 Total":
                self.assertEqual(res["Mejora OTIF (pp) (tarjeta)"][1], "+18,6 pp")
                self.assertEqual(res["Parciales después % (Lean) (tarjeta)"][1], "4,4%")
                self.assertEqual(res["Re-despacho / pedido después (Lean) (tarjeta)"][1], "$ 32,3")
                self.assertEqual(res["Ahorro estimado en re-despachos (o cero)"][1], "$ 1.091.683")

        # P2-1 y P1-5: todo FORMAT en Medidas.tmdl v2 fija idioma "es-ES" y Queda resta flete + re-despacho
        tmdl_med = (SM_V2 / "definition" / "tables" / "Medidas.tmdl").read_text(encoding="utf-8")
        idx = 0
        format_count = 0
        while True:
            pos = tmdl_med.find("FORMAT (", idx)
            if pos == -1:
                pos = tmdl_med.find("FORMAT(", idx)
            if pos == -1:
                break
            open_p = tmdl_med.index("(", pos)
            depth = 0
            end_p = open_p
            for j in range(open_p, len(tmdl_med)):
                if tmdl_med[j] == "(":
                    depth += 1
                elif tmdl_med[j] == ")":
                    depth -= 1
                    if depth == 0:
                        end_p = j
                        break
            call_body = tmdl_med[open_p + 1 : end_p]
            format_count += 1
            self.assertIn('"es-ES"', call_body, f"FORMAT sin idioma es-ES en v2: FORMAT({call_body})")
            idx = end_p + 1
        self.assertGreater(format_count, 0, "Debe haber llamadas FORMAT en Medidas.tmdl v2")
        self.assertIn(
            "measure 'Queda' = [Margen comercial] - [Flete base] - [Costo de re-despacho]",
            tmdl_med,
            "Medida Queda en v2 debe restar [Flete base] y [Costo de re-despacho]",
        )
        # N-6 #3: verificar que los textos literales simulados coinciden con Medidas.tmdl real
        self.assertIn('"en promedio el re-despacho cuesta "', tmdl_med)
        self.assertNotIn('"hoy el re-despacho cuesta "', tmdl_med)
        self.assertIn('"sin entregas parciales evitadas"', tmdl_med)
        self.assertIn('" entregas parciales evitadas"', tmdl_med)


if __name__ == "__main__":
    unittest.main()

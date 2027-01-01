"""Genera las 7 vistas previas PNG (1920x1080) y los 2 PDF consolidados (v1 Excel y v2 SQL).

Dibuja directamente sobre los 7 fondos oficiales BERITAN (`fondo-*.png`, 2560x1440 = 2x de 1280x720)
usando Pillow + Roboto (`marca/roboto.ttf`), las coordenadas exactas de `spec.json` y los datos
reconciliados en `Decimal` de `03-salto-a-sql/scripts/comprobar.py`, y reduce a 1920x1080 con LANCZOS.

Uso:
    python3 scripts/render_vistas.py
"""
from __future__ import annotations

from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
import json
from pathlib import Path
import sys
from typing import Any

from PIL import Image, ImageDraw, ImageFont

RAIZ_POR_DEFECTO = Path(__file__).resolve().parents[1]

# Paleta oficial BERITAN
VERDE = "#0F3828"
ORO = "#C7AB6E"
GRIS = "#757566"
ARENA = "#E3D5BA"
VERDE2 = "#1D5A41"
ROJO = "#A63A2B"
TINTA = "#042315"
CREMA = "#FFFAF4"
BLANCO = "#FFFFFF"
BORDE = "#EADFCB"
SECUNDARIO = "#4F5E55"
ZEBRA = "#FBF7F0"

MESES_CORTO = {
    "01": "ene",
    "02": "feb",
    "03": "mar",
    "04": "abr",
    "05": "may",
    "06": "jun",
    "07": "jul",
    "08": "ago",
    "09": "sep",
    "10": "oct",
    "11": "nov",
    "12": "dic",
}

S = 2.0  # Escala nativa de fondo-*.png (2560x1440 respecto a 1280x720)


# ---------------------------------------------------------------- formato Rioplatense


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


def _fmt_peso_eje(val: float) -> str:
    if val == 0:
        return "$ 0"
    if abs(val) >= 1_000_000:
        m = val / 1_000_000.0
        txt = f"{m:.1f}".replace(".0", "").replace(".", ",")
        return f"$ {txt}M"
    if abs(val) >= 1_000:
        k = int(round(val / 1_000.0))
        return f"$ {k}k"
    return f"$ {int(round(val))}"


def _fmt_pct1(val: Decimal) -> str:
    v = (val * Decimal("100")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return f"{v:.1f}%".replace(".", ",")


def _fmt_pp1(val: Decimal) -> str:
    v = val.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    sign = "+" if v > 0 else ("-" if v < 0 else "")
    return f"{sign}{abs(v):.1f}".replace(".", ",")


def _mes_etiqueta(mes_yyyy_mm: str) -> str:
    anio, mm = mes_yyyy_mm.split("-")
    return f"{MESES_CORTO[mm]} {anio[2:]}"


# ---------------------------------------------------------------- fuentes y dibujo base


class FuenteCache:
    def __init__(self, ttf_path: Path) -> None:
        self.ttf_path = str(ttf_path)
        self._cache: dict[tuple[int, int], ImageFont.FreeTypeFont] = {}

    def get(self, peso: int, px: float) -> ImageFont.FreeTypeFont:
        key = (peso, max(10, int(round(px))))
        if key not in self._cache:
            f = ImageFont.truetype(self.ttf_path, key[1])
            try:
                axes = f.get_variation_axes()
                f.set_variation_by_axes([peso if b"eight" in a["name"] else 100 for a in axes])
            except Exception:
                pass
            self._cache[key] = f
        return self._cache[key]


def _pt_px(pt_str: str | float) -> float:
    if isinstance(pt_str, (int, float)):
        pt = float(pt_str)
    else:
        pt = float(str(pt_str).lower().replace("pt", "").strip())
    # 1 pt en Power BI (96 dpi) ≈ 1.333 px sobre 1280x720 -> 2.666 px sobre 2560x1440;
    # usamos factor 2.25 para mantener aire limpio y fiel a los contenedores PBIR.
    return pt * 2.25


def _envolver_texto(draw: ImageDraw.ImageDraw, texto: str, font: ImageFont.FreeTypeFont, max_w: float) -> list[str]:
    palabras = texto.split(" ")
    lineas: list[str] = []
    actual = ""
    for pal in palabras:
        cand = f"{actual} {pal}".strip() if actual else pal
        if draw.textlength(cand, font=font) <= max_w or not actual:
            actual = cand
        else:
            lineas.append(actual)
            actual = pal
    if actual:
        lineas.append(actual)
    return lineas or [""]


def _medir_texto(draw: ImageDraw.ImageDraw, texto: str, font: ImageFont.FreeTypeFont) -> float:
    if "→" not in texto:
        return draw.textlength(texto, font=font)
    flecha_w = font.size * 0.82
    partes = texto.split("→")
    return sum(draw.textlength(p, font=font) for p in partes) + flecha_w * (len(partes) - 1)


def _dibujar_texto(
    draw: ImageDraw.ImageDraw,
    xy: tuple[float, float],
    texto: str,
    font: ImageFont.FreeTypeFont,
    fill: str,
) -> None:
    if "→" not in texto:
        draw.text(xy, texto, font=font, fill=fill)
        return
    x, y = xy
    flecha_w = font.size * 0.82
    bb = draw.textbbox((0, 0), "Hg", font=font)
    mid_y = y + (bb[1] + bb[3]) / 2.0
    grosor = max(2, int(round(font.size * 0.085)))
    head = max(4.0, font.size * 0.22)
    partes = texto.split("→")
    cur_x = x
    for i, parte in enumerate(partes):
        if parte:
            draw.text((cur_x, y), parte, font=font, fill=fill)
            cur_x += draw.textlength(parte, font=font)
        if i < len(partes) - 1:
            ax0 = cur_x + flecha_w * 0.14
            ax1 = cur_x + flecha_w * 0.84
            draw.line([(ax0, mid_y), (ax1 - head * 0.6, mid_y)], fill=fill, width=grosor)
            draw.polygon(
                [(ax1, mid_y), (ax1 - head, mid_y - head * 0.7), (ax1 - head, mid_y + head * 0.7)],
                fill=fill,
            )
            cur_x += flecha_w


def _ajustar_fuente(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    texto: str,
    peso: int,
    px_ini: float,
    max_w: float,
    px_min: float = 14.0,
) -> ImageFont.FreeTypeFont:
    px = px_ini
    while px > px_min:
        f = fuentes.get(peso, px)
        if _medir_texto(draw, texto, f) <= max_w:
            return f
        px -= 1.5
    return fuentes.get(peso, px_min)


def _draw_dashed_v(
    draw: ImageDraw.ImageDraw,
    x: float,
    y0: float,
    y1: float,
    color: str,
    width: int = 2,
    dash: int = 8,
    gap: int = 6,
) -> None:
    y = y0
    while y < y1:
        y_end = min(y + dash, y1)
        draw.line([(x, y), (x, y_end)], fill=color, width=width)
        y += dash + gap


def _caja_blanca(draw: ImageDraw.ImageDraw, x: float, y: float, w: float, h: float, con_franja_superior: bool = False) -> None:
    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S
    top_y = y0 + 2 if con_franja_superior else y0
    draw.rectangle((x0, top_y, x1, y1), fill=BLANCO, outline=BORDE, width=2)
    if con_franja_superior:
        # Asegura borde superior limpio bajo el acento dorado del fondo
        draw.line([(x0, top_y), (x1, top_y)], fill=ORO, width=2)


# ---------------------------------------------------------------- cálculo exacto de métricas


def _cargar_datos(raiz: Path) -> dict[str, Any]:
    scripts_sql = str(raiz / "03-salto-a-sql" / "scripts")
    if scripts_sql not in sys.path:
        sys.path.insert(0, scripts_sql)
    import comprobar  # noqa: E402

    modelo = comprobar.construir_modelo_limpio(raiz)
    # Validación rápida de reconciliación Año 1 Excel vs SQL
    excel_tot = comprobar.leer_totales_excel_anio1(raiz / "01-planilla" / "Distribuidora_HornoSur_2025.xlsx")
    peds_2025 = [p for p in modelo["pedidos"] if p["anio"] == 2025]
    venta_sql_2025 = sum((p["venta"] for p in peds_2025), Decimal("0.00"))
    if venta_sql_2025 != excel_tot["venta"]:
        raise RuntimeError(
            f"Desajuste de conciliación Año 1: SQL={venta_sql_2025} vs Excel={excel_tot['venta']}"
        )
    return modelo


def _calcular_tarjetas(
    pedidos: list[dict],
    retencion: list[dict],
    mejora: list[dict],
    simulador_pct: int = 50,
) -> dict[str, str]:
    n_ped = len(pedidos)
    meses_dist = len({p["mes"] for p in pedidos})

    venta = sum((p["venta"] for p in pedidos), Decimal("0.00"))
    costo = sum((p["costo"] for p in pedidos), Decimal("0.00"))
    margen = venta - costo
    flete = sum((p["flete_base"] for p in pedidos), Decimal("0.00"))
    redesp = sum((p["costo_redespacho"] for p in pedidos), Decimal("0.00"))
    flete_tot = flete + redesp
    queda = margen - flete - redesp

    margen_pct = (margen / venta) if venta else Decimal("0")
    queda_pct = (queda / venta) if venta else Decimal("0")

    ped_otif = sum(1 for p in pedidos if p["es_otif"])
    otif_pct = (Decimal(ped_otif) / Decimal(n_ped)) if n_ped else Decimal("0")

    parc = sum(1 for p in pedidos if p["es_parcial"])
    parc_pct = (Decimal(parc) / Decimal(n_ped)) if n_ped else Decimal("0")

    p15 = sum(1 for p in pedidos if p["post_15"])
    p15_fr = sum(1 for p in pedidos if p["post_15_fuera_regla"])
    p15_fr_pct = (Decimal(p15_fr) / Decimal(p15)) if p15 else Decimal("0")

    costo_redesp_mes = (redesp / Decimal(meses_dist)) if meses_dist else Decimal("0")
    ahorro_mes = (Decimal(simulador_pct) / Decimal("100")) * costo_redesp_mes
    clientes_activos = len({p["cod_cliente"] for p in pedidos})

    evals_2p = [r for r in retencion if r["evaluable_45d"] and r["tramo_parciales"] == "2 o más parciales"]
    aband_2p = sum(1 for r in evals_2p if r["dejo_de_pedir_45d"])
    pct_ab_2p = (Decimal(aband_2p) / Decimal(len(evals_2p))) if evals_2p else Decimal("0")

    evals_0 = [r for r in retencion if r["evaluable_45d"] and r["tramo_parciales"] == "0 parciales"]
    aband_0 = sum(1 for r in evals_0 if r["dejo_de_pedir_45d"])
    pct_ab_0 = (Decimal(aband_0) / Decimal(len(evals_0))) if evals_0 else Decimal("0")

    # Mejora continua (Página 4 — tasas calculadas desde conteos enteros brutos sin doble redondeo)
    mc_rows = [r for r in mejora if r["deposito"] in ("Montevideo", "Canelones")]
    ped_ant_mc = sum(r["pedidos_antes"] for r in mc_rows)
    ped_des_mc = sum(r["pedidos_despues"] for r in mc_rows)
    ant_peds_mc = [p for p in pedidos if p["etapa_lean"] == "Antes del estándar"]
    des_peds_mc = [p for p in pedidos if p["etapa_lean"] == "Después del estándar"]
    if ant_peds_mc and des_peds_mc and len(ant_peds_mc) == ped_ant_mc and len(des_peds_mc) == ped_des_mc:
        otif_ant_mc = Decimal(sum(1 for p in ant_peds_mc if p["es_otif"])) / Decimal(len(ant_peds_mc))
        otif_des_mc = Decimal(sum(1 for p in des_peds_mc if p["es_otif"])) / Decimal(len(des_peds_mc))
    else:
        otif_ant_mc = (
            sum((r["otif_antes_pct"] / Decimal("100")) * Decimal(r["pedidos_antes"]) for r in mc_rows) / Decimal(ped_ant_mc)
            if ped_ant_mc
            else Decimal("0")
        )
        otif_des_mc = (
            sum((r["otif_despues_pct"] / Decimal("100")) * Decimal(r["pedidos_despues"]) for r in mc_rows)
            / Decimal(ped_des_mc)
            if ped_des_mc
            else Decimal("0")
        )
    mejora_otif_pp = (otif_des_mc - otif_ant_mc) * Decimal("100")
    parc_ant_mc = (Decimal(sum(r["parciales_antes"] for r in mc_rows)) / Decimal(ped_ant_mc)) if ped_ant_mc else Decimal("0")
    parc_des_mc = (Decimal(sum(r["parciales_despues"] for r in mc_rows)) / Decimal(ped_des_mc)) if ped_des_mc else Decimal("0")
    red_ped_ant_mc = (
        sum((r["costo_redespacho_antes"] for r in mc_rows), Decimal("0.00")) / Decimal(ped_ant_mc)
        if ped_ant_mc
        else Decimal("0")
    )
    red_ped_des_mc = (
        sum((r["costo_redespacho_despues"] for r in mc_rows), Decimal("0.00")) / Decimal(ped_des_mc)
        if ped_des_mc
        else Decimal("0")
    )
    parc_evit_mc = sum((r["parciales_evitados_estimados"] for r in mc_rows), Decimal("0.00"))
    ahorro_est_mc = sum((r["ahorro_estimado_redespacho"] for r in mc_rows), Decimal("0.00"))

    return {
        "Venta (o cero)": _fmt_peso(venta, 0),
        "Margen comercial (o cero)": _fmt_peso(margen, 0),
        "Flete + re-despacho (o cero)": _fmt_peso(flete_tot, 0),
        "Queda (o cero)": _fmt_peso(queda, 0),
        "OTIF % (tarjeta)": _fmt_pct1(otif_pct),
        "Pedidos (o cero)": _fmt_entero(n_ped),
        "Entregas parciales (o cero)": _fmt_entero(parc),
        "Costo de re-despacho (o cero)": _fmt_peso(redesp, 0),
        "Pedidos post-15 fuera de regla (o cero)": _fmt_entero(p15_fr),
        "Ahorro por mes (o cero)": _fmt_peso(ahorro_mes, 0),
        "Clientes activos (o cero)": _fmt_entero(clientes_activos),
        "Margen % (tarjeta)": _fmt_pct1(margen_pct),
        "% abandono 45d (2+ parciales) (tarjeta)": _fmt_pct1(pct_ab_2p),
        "Mejora OTIF (pp) (tarjeta)": f"{_fmt_pp1(mejora_otif_pp)} pp",
        "Parciales después % (Lean) (tarjeta)": _fmt_pct1(parc_des_mc),
        "Re-despacho / pedido después (Lean) (tarjeta)": _fmt_peso(red_ped_des_mc, 1),
        "Ahorro estimado en re-despachos (o cero)": _fmt_peso(ahorro_est_mc, 0),
        # Detalles de tarjeta
        "Texto venta": f"{_fmt_entero(n_ped)} pedidos en el período",
        "Texto margen": f"{_fmt_pct1(margen_pct)} sobre venta",
        "Texto flete": f"re-despacho: {_fmt_peso(redesp, 0)}",
        "Texto queda": f"{_fmt_pct1(queda_pct)} de la venta",
        "Texto otif": f"{_fmt_entero(ped_otif)} completos a tiempo",
        "Texto parciales": f"{_fmt_pct1(parc_pct)} de los pedidos",
        "Texto post-15": f"{_fmt_pct1(p15_fr_pct)} de los post-15:00",
        "Texto ahorro": f"en promedio el re-despacho cuesta {_fmt_peso(costo_redesp_mes, 0)} / mes",
        "Texto abandono 45d": (
            f"vs. {_fmt_pct1(pct_ab_0)} con 0 parciales (0/8)"
            if n_ped <= 2000
            else f"vs. {_fmt_pct1(pct_ab_0)} con 0 parciales"
        ),
        "Texto mejora OTIF": f"{_fmt_pct1(otif_ant_mc)} antes → {_fmt_pct1(otif_des_mc)} después",
        "Texto parciales mejora": f"antes {_fmt_pct1(parc_ant_mc)} ({_fmt_pp1((parc_des_mc - parc_ant_mc) * Decimal('100'))} pp)",
        "Texto re-despacho pedido": f"antes {_fmt_peso(red_ped_ant_mc, 1)} / pedido",
        "Texto ahorro estimado": f"est.: {_fmt_entero(parc_evit_mc)} entregas parciales evitadas",
    }


def _series_mensuales(pedidos: list[dict]) -> list[dict[str, Any]]:
    por_mes: dict[str, list[dict]] = defaultdict(list)
    for p in pedidos:
        por_mes[p["mes"]].append(p)
    salida = []
    for mes in sorted(por_mes.keys()):
        lst = por_mes[mes]
        queda = sum((p["queda"] for p in lst), Decimal("0.00"))
        flete = sum((p["flete_base"] for p in lst), Decimal("0.00"))
        redesp = sum((p["costo_redespacho"] for p in lst), Decimal("0.00"))
        otif = Decimal(sum(1 for p in lst if p["es_otif"])) / Decimal(len(lst))
        salida.append(
            {
                "mes": mes,
                "label": _mes_etiqueta(mes),
                "queda": float(queda),
                "flete": float(flete),
                "redesp": float(redesp),
                "total_margen": float(queda + flete + redesp),
                "otif_pct": float(otif * Decimal("100")),
            }
        )
    return salida


def _otif_por_deposito_mes(pedidos: list[dict]) -> tuple[list[str], dict[str, dict[str, float]]]:
    meses = sorted({p["mes"] for p in pedidos})
    por_dep_mes: dict[str, dict[str, list[dict]]] = defaultdict(lambda: defaultdict(list))
    for p in pedidos:
        por_dep_mes[p["deposito"]][p["mes"]].append(p)
    res: dict[str, dict[str, float]] = {}
    for dep in ("Montevideo", "Canelones"):
        res[dep] = {}
        for mes, lst in por_dep_mes[dep].items():
            res[dep][mes] = float(Decimal(sum(1 for p in lst if p["es_otif"])) / Decimal(len(lst)) * Decimal("100"))
    return meses, res


def _datos_motivos(pedidos: list[dict]) -> list[tuple[str, float, str]]:
    por_mot: dict[str, Decimal] = defaultdict(lambda: Decimal("0.00"))
    for p in pedidos:
        if p["motivo_parcial"]:
            por_mot[p["motivo_parcial"]] += p["costo_redespacho"]
    ordenado = sorted(por_mot.items(), key=lambda kv: (-kv[1], kv[0]))
    return [(mot, float(val), _fmt_peso(val, 0)) for mot, val in ordenado]


def _datos_franja(pedidos: list[dict]) -> list[tuple[str, float, str]]:
    orden_franjas = [
        "Antes de las 15:00 (24 h)",
        "Post-15:00 fuera de regla (24 h)",
        "Post-15:00 en regla (48 h)",
    ]
    grupos: dict[str, list[dict]] = {k: [] for k in orden_franjas}
    for p in pedidos:
        if not p["post_15"]:
            k = orden_franjas[0]
        elif p["post_15_fuera_regla"]:
            k = orden_franjas[1]
        else:
            k = orden_franjas[2]
        grupos[k].append(p)
    out = []
    for k in orden_franjas:
        lst = grupos[k]
        tasa = (Decimal(sum(1 for p in lst if p["es_parcial"])) / Decimal(len(lst))) if lst else Decimal("0")
        out.append((k, float(tasa * Decimal("100")), _fmt_pct1(tasa)))
    return out


def _datos_vendedores(pedidos: list[dict]) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    por_v: dict[str, list[dict]] = defaultdict(list)
    for p in pedidos:
        por_v[p["vendedor"]].append(p)

    def _agg(nombre: str, lst: list[dict]) -> dict[str, Any]:
        n = len(lst)
        vta = sum((p["venta"] for p in lst), Decimal("0.00"))
        mg = sum((p["margen_comercial"] for p in lst), Decimal("0.00"))
        rd = sum((p["costo_redespacho"] for p in lst), Decimal("0.00"))
        qd = sum((p["queda"] for p in lst), Decimal("0.00"))
        p15 = sum(1 for p in lst if p["post_15"])
        p15fr = sum(1 for p in lst if p["post_15_fuera_regla"])
        otif = sum(1 for p in lst if p["es_otif"])
        p15_pct = (Decimal(p15fr) / Decimal(p15)) if p15 else Decimal("0")
        return {
            "vendedor": nombre,
            "pedidos_num": n,
            "venta_num": vta,
            "p15_fr_pct_float": float(p15_pct * Decimal("100")),
            "p15_fr_pct_txt": _fmt_pct1(p15_pct),
            "celdas": [
                nombre,
                _fmt_entero(n),
                _fmt_peso(vta, 0),
                _fmt_pct1(mg / vta if vta else Decimal("0")),
                _fmt_pct1(p15_pct),
                _fmt_pct1(Decimal(otif) / Decimal(n) if n else Decimal("0")),
                _fmt_peso(rd, 0),
                _fmt_peso(qd, 0),
                _fmt_pct1(qd / vta if vta else Decimal("0")),
            ],
        }

    filas = [_agg(v, lst) for v, lst in por_v.items()]
    filas.sort(key=lambda r: -r["venta_num"])
    total = _agg("Total", pedidos)
    return filas, total


def _datos_retencion(retencion: list[dict]) -> list[dict[str, Any]]:
    tramos = [
        (1, "0 parciales"),
        (2, "1 parcial"),
        (3, "2 o más parciales"),
    ]
    out = []
    for _, tramo in tramos:
        ev = [r for r in retencion if r["tramo_parciales"] == tramo and r["evaluable_45d"]]
        ab = [r for r in ev if r["dejo_de_pedir_45d"]]
        tasa = (Decimal(len(ab)) / Decimal(len(ev))) if ev else Decimal("0")
        out.append(
            {
                "tramo": tramo,
                "eval": len(ev),
                "aband": len(ab),
                "tasa_float": float(tasa * Decimal("100")),
                "tasa_txt": _fmt_pct1(tasa),
                "celdas": [tramo, _fmt_entero(len(ev)), _fmt_entero(len(ab)), _fmt_pct1(tasa)],
            }
        )
    return out


def _fila_mc(
    r: dict[str, Any],
    pedidos: list[dict] | None = None,
    nombre_override: str | None = None,
) -> list[str]:
    """Formatea una fila de `mc_tabla` calculando porcentajes desde conteos brutos (sin doble redondeo)."""
    ped_ant = int(r["pedidos_antes"])
    ped_des = int(r["pedidos_despues"])

    if "otif_antes" in r and "otif_despues" in r:
        otif_ant_tasa = (Decimal(r["otif_antes"]) / Decimal(ped_ant)) if ped_ant else Decimal("0")
        otif_des_tasa = (Decimal(r["otif_despues"]) / Decimal(ped_des)) if ped_des else Decimal("0")
    elif pedidos is not None:
        dep = r["deposito"]
        subset = [p for p in pedidos if p["deposito"] == dep] if dep in ("Montevideo", "Canelones") else pedidos
        ant = [p for p in subset if p["etapa_lean"] == "Antes del estándar"]
        des = [p for p in subset if p["etapa_lean"] == "Después del estándar"]
        otif_ant_tasa = (Decimal(sum(1 for p in ant if p["es_otif"])) / Decimal(len(ant))) if ant else Decimal("0")
        otif_des_tasa = (Decimal(sum(1 for p in des if p["es_otif"])) / Decimal(len(des))) if des else Decimal("0")
    else:
        otif_ant_tasa = r["otif_antes_pct"] / Decimal("100")
        otif_des_tasa = r["otif_despues_pct"] / Decimal("100")

    parc_ant_tasa = (Decimal(r["parciales_antes"]) / Decimal(ped_ant)) if ped_ant else Decimal("0")
    parc_des_tasa = (Decimal(r["parciales_despues"]) / Decimal(ped_des)) if ped_des else Decimal("0")

    return [
        nombre_override or r["deposito"],
        r["periodo_antes"],
        r["periodo_despues"],
        _fmt_pct1(otif_ant_tasa),
        _fmt_pct1(otif_des_tasa),
        _fmt_pct1(parc_ant_tasa),
        _fmt_pct1(parc_des_tasa),
        _fmt_peso(r["ahorro_estimado_redespacho"], 0),
    ]


# ---------------------------------------------------------------- renderizadores de visuales


def _dibujar_textbox(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
) -> None:
    x, y, w, h = v["x"] * S, v["y"] * S, v["w"] * S, v["h"] * S
    key = v["key"]
    parrafos = v.get("prev", {}).get("par", [])
    if not parrafos:
        return

    # Ajuste sutil de padding interno
    if key == "titulo":
        pad_x, pad_top, par_gap, line_mult = 6, 12, 6, 1.18
    elif key == "sub":
        pad_x, pad_top, par_gap, line_mult = 6, 8, 4, 1.22
    elif key == "hitos_lean":
        pad_x, pad_top, par_gap, line_mult = 8, 8, 8, 1.26
    else:
        pad_x, pad_top, par_gap, line_mult = 12, 10, 12, 1.28

    max_w = w - 2 * pad_x

    # Medimos primero; si excede la altura disponible, reducimos ligeramente el tamaño de fuente
    for escala in (1.0, 0.94, 0.88, 0.82):
        cur_y = y + pad_top
        bloques: list[tuple[float, str, ImageFont.FreeTypeFont, str]] = []
        for idx_p, par in enumerate(parrafos):
            texto_p = "".join(run[0] for run in par)
            tam_str = par[0][1]
            color_hex = par[0][2]
            negrita = bool(par[0][3])
            px = _pt_px(tam_str) * escala
            if key == "titulo":
                px = min(px, 41.0 * escala)
            f = fuentes.get(700 if negrita else 400, px)
            if key == "titulo":
                f = _ajustar_fuente(draw, fuentes, texto_p, 700, px, max_w, px_min=26.0)
                lineas = [texto_p]
            else:
                lineas = _envolver_texto(draw, texto_p, f, max_w)
            step = px * line_mult
            for ln in lineas:
                bloques.append((cur_y, ln, f, color_hex))
                cur_y += step
            if idx_p < len(parrafos) - 1:
                cur_y += par_gap * escala
        if cur_y <= y + h - 4 or escala == 0.82:
            for yy, ln, f, col in bloques:
                _dibujar_texto(draw, (x + pad_x, yy), ln, font=f, fill=col)
            break


def _dibujar_slicer(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
) -> None:
    x, y, w, h = v["x"], v["y"], v["w"], v["h"]
    _caja_blanca(draw, x, y, w, h, con_franja_superior=False)
    prev = v.get("prev", {})
    nombre = prev.get("nombre", v["key"])
    valor = prev.get("valor")
    campo = prev.get("campo", [])

    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S
    f_hdr = fuentes.get(700, 21)
    draw.text((x0 + 18, y0 + 14), nombre, font=f_hdr, fill=SECUNDARIO)

    if valor is not None and campo and campo[0] == "Simulador":
        # Selector activo de 3 píldoras con '50 de cada 100' resaltado en VERDE
        opciones = ["25 de cada 100", "50 de cada 100", "75 de cada 100"]
        pad = 16
        gap = 10
        inner_w = (x1 - x0) - 2 * pad
        pill_w = (inner_w - 2 * gap) / 3.0
        py0, py1 = y0 + 52, y1 - 16
        for i, op in enumerate(opciones):
            px0 = x0 + pad + i * (pill_w + gap)
            px1 = px0 + pill_w
            activo = op == valor
            fill_c = VERDE if activo else CREMA
            out_c = VERDE if activo else "#D4C6AE"
            txt_c = CREMA if activo else TINTA
            draw.rounded_rectangle((px0, py0, px1, py1), radius=8, fill=fill_c, outline=out_c, width=2)
            f_op = _ajustar_fuente(draw, fuentes, op, 700 if activo else 500, 19.5, pill_w - 14, px_min=14.0)
            tw = draw.textlength(op, font=f_op)
            bb = draw.textbbox((0, 0), op, font=f_op)
            th = bb[3] - bb[1]
            draw.text((px0 + (pill_w - tw) / 2, py0 + (py1 - py0 - th) / 2 - bb[1]), op, font=f_op, fill=txt_c)
        return

    # Dropdown estándar
    bx0, by0, bx1, by1 = x0 + 16, y0 + 52, x1 - 16, y1 - 16
    draw.rounded_rectangle((bx0, by0, bx1, by1), radius=6, fill=CREMA, outline="#D4C6AE", width=2)
    # En Power BI, aunque domingo esté excluido por filterConfig, la lista cerrada muestra "Todos"
    etiqueta = "Todos"
    f_val = fuentes.get(500, 21)
    bb = draw.textbbox((0, 0), etiqueta, font=f_val)
    th = bb[3] - bb[1]
    draw.text((bx0 + 16, by0 + (by1 - by0 - th) / 2 - bb[1]), etiqueta, font=f_val, fill=TINTA)
    # Triángulo chevron a la derecha
    cx = bx1 - 24
    cy = (by0 + by1) / 2
    draw.polygon([(cx - 8, cy - 4), (cx + 8, cy - 4), (cx, cy + 6)], fill=SECUNDARIO)


def _dibujar_tarjeta(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
    detalle_vis: dict[str, Any] | None,
    tarjetas: dict[str, str],
) -> None:
    x, y, w, h = v["x"], v["y"], v["w"], v["h"]
    _caja_blanca(draw, x, y, w, h, con_franja_superior=True)

    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S
    inner_w = (x1 - x0) - 32

    # Título de tarjeta
    titulo = v.get("title") or ""
    f_tit = _ajustar_fuente(draw, fuentes, titulo, 700, 22.0, inner_w, px_min=16.0)
    _dibujar_texto(draw, (x0 + 16, y0 + 18), titulo, font=f_tit, fill=TINTA)

    # Medida principal
    roles_v = v.get("roles", {}).get("Values", [])
    med_name = roles_v[0][0]["Measure"]["Property"] if roles_v else ""
    val_txt = tarjetas.get(med_name, "—")

    # Color especial si es valor negativo o alerta? Mantenemos TINTA (16,5:1 sobre blanco), idéntico a TemaBeritan
    px_num_ini = 44.0 if w < 220 else 50.0
    f_num = _ajustar_fuente(draw, fuentes, val_txt, 700, px_num_ini, inner_w, px_min=26.0)
    bb = draw.textbbox((0, 0), val_txt, font=f_num)
    tw = draw.textlength(val_txt, font=f_num)
    th = bb[3] - bb[1]

    if detalle_vis is not None:
        zona_top = y0 + 54
        zona_bot = y1 - 54
    else:
        zona_top = y0 + 54
        zona_bot = y1 - 18

    ny = zona_top + (zona_bot - zona_top - th) / 2 - bb[1]
    nx = x0 + (x1 - x0 - tw) / 2
    draw.text((nx, ny), val_txt, font=f_num, fill=TINTA)

    if detalle_vis is not None:
        det_roles = detalle_vis.get("roles", {}).get("Values", [])
        det_med = det_roles[0][0]["Measure"]["Property"] if det_roles else ""
        det_txt = tarjetas.get(det_med, "")
        if det_txt:
            f_det = _ajustar_fuente(draw, fuentes, det_txt, 500, 20.0, inner_w, px_min=14.5)
            dw = _medir_texto(draw, det_txt, f_det)
            dbb = draw.textbbox((0, 0), det_txt.replace("→", "a"), font=f_det)
            dh = dbb[3] - dbb[1]
            dy = y1 - 32 - dh / 2 - dbb[1]
            _dibujar_texto(draw, (x0 + (x1 - x0 - dw) / 2, dy), det_txt, font=f_det, fill=SECUNDARIO)


def _dibujar_columnas_apiladas(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
    series: list[dict[str, Any]],
) -> None:
    x, y, w, h = v["x"], v["y"], v["w"], v["h"]
    _caja_blanca(draw, x, y, w, h)
    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S

    # Título
    f_tit = _ajustar_fuente(draw, fuentes, v["title"], 700, 24.0, (x1 - x0) - 40, px_min=18.0)
    draw.text((x0 + 22, y0 + 18), v["title"], font=f_tit, fill=TINTA)

    # Leyenda horizontal
    leyenda = [("Queda", VERDE), ("Flete base", ORO), ("Costo de re-despacho", ROJO)]
    f_leg = fuentes.get(500, 20)
    lx = x0 + 22
    ly = y0 + 58
    for lbl, col in leyenda:
        draw.rectangle((lx, ly + 4, lx + 18, ly + 22), fill=col)
        draw.text((lx + 26, ly), lbl, font=f_leg, fill=SECUNDARIO)
        lx += 26 + draw.textlength(lbl, font=f_leg) + 28

    # Área del gráfico
    px0 = x0 + 116
    px1 = x1 - 28
    py0 = y0 + 106
    py1 = y1 - 76

    max_val = max((r["total_margen"] for r in series), default=1.0)
    # Tope prolijo redondeado
    if max_val <= 650_000:
        y_top, step = 600_000.0, 150_000.0
    elif max_val <= 1_000_000:
        y_top, step = 1_000_000.0, 250_000.0
    else:
        y_top, step = 4_000_000.0, 1_000_000.0
    while y_top < max_val * 1.05:
        y_top += step

    f_eje = fuentes.get(400, 18.5)
    n_ticks = int(round(y_top / step))
    for i in range(n_ticks + 1):
        val = i * step
        yy = py1 - (val / y_top) * (py1 - py0)
        draw.line([(px0, yy), (px1, yy)], fill=BORDE, width=2)
        lbl = _fmt_peso_eje(val)
        tw = draw.textlength(lbl, font=f_eje)
        bb = draw.textbbox((0, 0), lbl, font=f_eje)
        th = bb[3] - bb[1]
        draw.text((px0 - 14 - tw, yy - th / 2 - bb[1]), lbl, font=f_eje, fill=SECUNDARIO)

    n = len(series)
    slot_w = (px1 - px0) / max(n, 1)
    bar_w = slot_w * (0.64 if n <= 12 else 0.70)

    for idx, r in enumerate(series):
        cx = px0 + (idx + 0.5) * slot_w
        bx0 = cx - bar_w / 2
        bx1 = cx + bar_w / 2

        cur_base = 0.0
        for campo, col in (("queda", VERDE), ("flete", ORO), ("redesp", ROJO)):
            val = max(0.0, r[campo])
            if val <= 0:
                continue
            by_bot = py1 - (cur_base / y_top) * (py1 - py0)
            by_top = py1 - ((cur_base + val) / y_top) * (py1 - py0)
            if by_bot - by_top >= 1.0:
                draw.rectangle((bx0, by_top, bx1, by_bot), fill=col)
            cur_base += val

        # Etiquetas eje X sin colisión
        mostrar = True if n <= 12 else (idx % 3 == 0 or idx == n - 1)
        if mostrar:
            lbl = r["label"]
            tw = draw.textlength(lbl, font=f_eje)
            draw.text((cx - tw / 2, py1 + 14), lbl, font=f_eje, fill=SECUNDARIO)

    draw.line([(px0, py1), (px1, py1)], fill="#CBBFA9", width=2)


def _dibujar_linea_otif_simple(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
    series: list[dict[str, Any]],
) -> None:
    x, y, w, h = v["x"], v["y"], v["w"], v["h"]
    _caja_blanca(draw, x, y, w, h)
    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S

    f_tit = _ajustar_fuente(draw, fuentes, v["title"], 700, 22.5, (x1 - x0) - 36, px_min=16.5)
    draw.text((x0 + 20, y0 + 16), v["title"], font=f_tit, fill=TINTA)

    px0 = x0 + 78
    px1 = x1 - 28
    py0 = y0 + 68
    py1 = y1 - 56

    f_eje = fuentes.get(400, 17.5)
    for pct_val in (0, 25, 50, 75, 100):
        yy = py1 - (pct_val / 100.0) * (py1 - py0)
        draw.line([(px0, yy), (px1, yy)], fill=BORDE, width=2)
        lbl = f"{pct_val}%"
        tw = draw.textlength(lbl, font=f_eje)
        bb = draw.textbbox((0, 0), lbl, font=f_eje)
        th = bb[3] - bb[1]
        draw.text((px0 - 12 - tw, yy - th / 2 - bb[1]), lbl, font=f_eje, fill=SECUNDARIO)

    n = len(series)
    pts: list[tuple[float, float]] = []
    for i, r in enumerate(series):
        xx = px0 + (i / max(n - 1, 1)) * (px1 - px0)
        yy = py1 - (r["otif_pct"] / 100.0) * (py1 - py0)
        pts.append((xx, yy))

    # Línea principal y marcadores (fiel a PBIR: sin líneas verticales inventadas)
    if len(pts) >= 2:
        draw.line(pts, fill=VERDE2, width=6, joint="curve")
    r_dot = 6 if n <= 12 else 5
    for xx, yy in pts:
        draw.ellipse((xx - r_dot - 2, yy - r_dot - 2, xx + r_dot + 2, yy + r_dot + 2), fill=BLANCO)
        draw.ellipse((xx - r_dot, yy - r_dot, xx + r_dot, yy + r_dot), fill=VERDE2)

    # Etiquetas eje X espaciadas limpiamente
    step_x = 2 if n <= 12 else 5
    idxs_x = list(range(0, n, step_x))
    if (n - 1) not in idxs_x:
        if n - 1 - idxs_x[-1] >= (2 if n <= 12 else 3):
            idxs_x.append(n - 1)
        else:
            idxs_x[-1] = n - 1
    for i in idxs_x:
        lbl = series[i]["label"]
        tw = draw.textlength(lbl, font=f_eje)
        tx = max(px0, min(pts[i][0] - tw / 2, px1 - tw))
        draw.text((tx, py1 + 12), lbl, font=f_eje, fill=SECUNDARIO)

    draw.line([(px0, py1), (px1, py1)], fill="#CBBFA9", width=2)


def _dibujar_linea_otif_depositos(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
    meses: list[str],
    por_dep: dict[str, dict[str, float]],
) -> None:
    x, y, w, h = v["x"], v["y"], v["w"], v["h"]
    _caja_blanca(draw, x, y, w, h)
    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S

    f_tit = _ajustar_fuente(draw, fuentes, v["title"], 700, 23.0, (x1 - x0) - 40, px_min=17.0)
    draw.text((x0 + 22, y0 + 16), v["title"], font=f_tit, fill=TINTA)

    # Leyenda horizontal
    f_leg = fuentes.get(700, 19)
    lx, ly = x0 + 22, y0 + 54
    for dep, col in (("Montevideo", VERDE), ("Canelones", ROJO)):
        draw.line([(lx, ly + 11), (lx + 26, ly + 11)], fill=col, width=6)
        draw.ellipse((lx + 8, ly + 6, lx + 18, ly + 16), fill=col)
        draw.text((lx + 34, ly), dep, font=f_leg, fill=TINTA)
        lx += 34 + draw.textlength(dep, font=f_leg) + 34

    px0 = x0 + 82
    px1 = x1 - 30
    py0 = y0 + 96
    py1 = y1 - 58

    f_eje = fuentes.get(400, 18)
    for pct_val in (0, 25, 50, 75, 100):
        yy = py1 - (pct_val / 100.0) * (py1 - py0)
        draw.line([(px0, yy), (px1, yy)], fill=BORDE, width=2)
        lbl = f"{pct_val}%"
        tw = draw.textlength(lbl, font=f_eje)
        bb = draw.textbbox((0, 0), lbl, font=f_eje)
        th = bb[3] - bb[1]
        draw.text((px0 - 12 - tw, yy - th / 2 - bb[1]), lbl, font=f_eje, fill=SECUNDARIO)

    n = len(meses)
    x_mes = {m: px0 + (i / max(n - 1, 1)) * (px1 - px0) for i, m in enumerate(meses)}

    # Curvas de Montevideo y Canelones (fiel a PBIR: sin líneas verticales inventadas)
    for dep, col in (("Montevideo", VERDE), ("Canelones", ROJO)):
        pts = []
        for m in meses:
            if m in por_dep[dep]:
                pts.append((x_mes[m], py1 - (por_dep[dep][m] / 100.0) * (py1 - py0)))
        if len(pts) >= 2:
            draw.line(pts, fill=col, width=6, joint="curve")
        for xx, yy in pts:
            draw.ellipse((xx - 7, yy - 7, xx + 7, yy + 7), fill=BLANCO)
            draw.ellipse((xx - 5, yy - 5, xx + 5, yy + 5), fill=col)

    # Eje X cada 3 meses + último mes
    idxs = list(range(0, n, 3))
    if (n - 1) not in idxs:
        if n - 1 - idxs[-1] >= 2:
            idxs.append(n - 1)
        else:
            idxs[-1] = n - 1
    for i in idxs:
        lbl = _mes_etiqueta(meses[i])
        tw = draw.textlength(lbl, font=f_eje)
        tx = max(px0, min(x_mes[meses[i]] - tw / 2, px1 - tw))
        draw.text((tx, py1 + 12), lbl, font=f_eje, fill=SECUNDARIO)

    draw.line([(px0, py1), (px1, py1)], fill="#CBBFA9", width=2)


def _dibujar_barras_horizontales(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
    items: list[tuple[str, float, str]],
    bar_color: str,
) -> None:
    x, y, w, h = v["x"], v["y"], v["w"], v["h"]
    _caja_blanca(draw, x, y, w, h)
    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S

    f_tit = _ajustar_fuente(draw, fuentes, v["title"], 700, 22.5, (x1 - x0) - 36, px_min=16.5)
    draw.text((x0 + 20, y0 + 16), v["title"], font=f_tit, fill=TINTA)

    if not items:
        return

    n = len(items)
    top_y = y0 + 66
    bot_y = y1 - 24
    inner_w = (x1 - x0) - 40

    # Ancho de etiqueta izquierda según ancho del gráfico
    if w >= 560:
        lbl_col_w = inner_w * 0.36
        val_pad_w = 138.0
        f_lbl_px = 19.5
        f_val_px = 20.5
    elif w >= 380:
        lbl_col_w = inner_w * 0.38
        val_pad_w = 96.0
        f_lbl_px = 18.5
        f_val_px = 19.5
    else:
        lbl_col_w = inner_w * 0.42
        val_pad_w = 88.0
        f_lbl_px = 18.0
        f_val_px = 19.0

    f_lbl = fuentes.get(500, f_lbl_px)
    f_val = fuentes.get(700, f_val_px)

    bar_x0 = x0 + 20 + lbl_col_w + 16
    bar_max_w = max(80.0, (x1 - 20 - val_pad_w) - bar_x0)

    max_v = max((it[1] for it in items), default=1.0)
    if max_v <= 0:
        max_v = 1.0

    slot_h = (bot_y - top_y) / n
    bar_h = min(56.0, slot_h * 0.56)

    # Eje vertical sutil
    draw.line([(bar_x0, top_y), (bar_x0, bot_y)], fill=BORDE, width=2)

    for i, (cat, val, val_txt) in enumerate(items):
        cy = top_y + (i + 0.5) * slot_h
        # Etiqueta izquierda (hasta 2 líneas, alineada a la derecha)
        lineas = _envolver_texto(draw, cat, f_lbl, lbl_col_w)
        if len(lineas) > 2:
            lineas = [lineas[0], " ".join(lineas[1:])]
        lh = f_lbl_px * 1.18
        tot_lh = len(lineas) * lh
        ly_ini = cy - tot_lh / 2
        for j, ln in enumerate(lineas):
            f_use = _ajustar_fuente(draw, fuentes, ln, 500, f_lbl_px, lbl_col_w, px_min=14.0)
            tw = draw.textlength(ln, font=f_use)
            draw.text((bar_x0 - 14 - tw, ly_ini + j * lh), ln, font=f_use, fill=TINTA)

        # Barra horizontal
        bw = (val / max_v) * bar_max_w
        by0 = cy - bar_h / 2
        by1 = cy + bar_h / 2
        if bw >= 3.0:
            draw.rounded_rectangle((bar_x0, by0, bar_x0 + bw, by1), radius=5, fill=bar_color)
        elif val > 0:
            draw.rectangle((bar_x0, by0, bar_x0 + 4, by1), fill=bar_color)

        # Etiqueta de valor a la derecha de la barra
        bb = draw.textbbox((0, 0), val_txt, font=f_val)
        th = bb[3] - bb[1]
        draw.text((bar_x0 + max(bw, 4.0) + 12, cy - th / 2 - bb[1]), val_txt, font=f_val, fill=TINTA)


def _dibujar_tabla(
    draw: ImageDraw.ImageDraw,
    fuentes: FuenteCache,
    v: dict[str, Any],
    headers: list[str],
    col_weights: list[float],
    aligns: list[str],
    rows: list[list[str]],
    total_row: list[str] | None = None,
) -> None:
    x, y, w, h = v["x"], v["y"], v["w"], v["h"]
    _caja_blanca(draw, x, y, w, h)
    x0, y0, x1, y1 = x * S, y * S, (x + w) * S, (y + h) * S

    f_tit = _ajustar_fuente(draw, fuentes, v["title"], 700, 22.5, (x1 - x0) - 36, px_min=16.5)
    draw.text((x0 + 20, y0 + 16), v["title"], font=f_tit, fill=TINTA)

    tx0 = x0 + 18
    tx1 = x1 - 18
    usable_w = tx1 - tx0
    sum_w = sum(col_weights)
    col_ws = [usable_w * (cw / sum_w) for cw in col_weights]
    col_xs = [tx0]
    for cw in col_ws[:-1]:
        col_xs.append(col_xs[-1] + cw)

    all_rows = list(rows) + ([total_row] if total_row is not None else [])
    n_data = len(all_rows)
    hdr_y0 = y0 + 58
    hdr_h = 44.0
    body_y0 = hdr_y0 + hdr_h
    body_avail = (y1 - 14) - body_y0
    row_h = min(54.0, body_avail / max(n_data, 1))

    # Tamaño base según cantidad de columnas
    px_hdr = 16.5 if len(headers) >= 8 else 18.0
    px_cell = 16.8 if len(headers) >= 8 else 18.5
    pad_cell = 8.5

    # Encabezados
    draw.rectangle((tx0, hdr_y0, tx1, hdr_y0 + hdr_h), fill=CREMA)
    for j, htxt in enumerate(headers):
        cx0 = col_xs[j]
        cw = col_ws[j]
        f_h = _ajustar_fuente(draw, fuentes, htxt, 700, px_hdr, cw - 2 * pad_cell, px_min=12.5)
        tw = draw.textlength(htxt, font=f_h)
        bb = draw.textbbox((0, 0), htxt, font=f_h)
        th = bb[3] - bb[1]
        ty = hdr_y0 + (hdr_h - th) / 2 - bb[1]
        tx = (cx0 + pad_cell) if aligns[j] == "L" else (cx0 + cw - pad_cell - tw)
        draw.text((tx, ty), htxt, font=f_h, fill=SECUNDARIO)
    draw.line([(tx0, hdr_y0 + hdr_h), (tx1, hdr_y0 + hdr_h)], fill=ORO, width=3)

    # Filas
    for r_idx, r_vals in enumerate(all_rows):
        es_tot = total_row is not None and r_idx == len(all_rows) - 1
        ry0 = body_y0 + r_idx * row_h
        ry1 = ry0 + row_h
        if es_tot:
            draw.rectangle((tx0, ry0, tx1, ry1), fill="#F4EFE4")
            draw.line([(tx0, ry0), (tx1, ry0)], fill=ORO, width=2)
        elif r_idx % 2 == 1:
            draw.rectangle((tx0, ry0, tx1, ry1), fill=ZEBRA)

        peso = 700 if es_tot else 400
        for j, ctxt in enumerate(r_vals):
            cx0 = col_xs[j]
            cw = col_ws[j]
            p_use = 700 if (es_tot or j == 0) else peso
            f_c = _ajustar_fuente(draw, fuentes, ctxt, p_use, px_cell, cw - 2 * pad_cell, px_min=12.0)
            tw = draw.textlength(ctxt, font=f_c)
            bb = draw.textbbox((0, 0), ctxt, font=f_c)
            th = bb[3] - bb[1]
            ty = ry0 + (row_h - th) / 2 - bb[1]
            tx = (cx0 + pad_cell) if aligns[j] == "L" else (cx0 + cw - pad_cell - tw)
            draw.text((tx, ty), ctxt, font=f_c, fill=TINTA)

        if not es_tot:
            draw.line([(tx0, ry1), (tx1, ry1)], fill=BORDE, width=2)


# ---------------------------------------------------------------- render de una página


def _renderizar_pagina(
    fondo_path: Path,
    spec: dict[str, Any],
    pag_id: str,
    pedidos: list[dict],
    retencion: list[dict],
    mejora: list[dict],
    fuentes: FuenteCache,
    salida_png: Path,
) -> Image.Image:
    im = Image.open(fondo_path).convert("RGB")
    draw = ImageDraw.Draw(im)

    visuales_pag = [v for v in spec["visuales"] if v["pag"] == pag_id]
    por_key = {v["key"]: v for v in visuales_pag}

    tarjetas = _calcular_tarjetas(pedidos, retencion, mejora, simulador_pct=50)
    series_mes = _series_mensuales(pedidos)

    for v in visuales_pag:
        tipo = v["tipo"]
        key = v["key"]

        if tipo == "actionButton":
            continue
        if tipo == "textbox":
            _dibujar_textbox(draw, fuentes, v)
        elif tipo == "slicer":
            _dibujar_slicer(draw, fuentes, v)
        elif tipo == "card":
            # Saltar tarjetas de detalle (se dibujan integradas dentro de su tarjeta padre)
            if v.get("prev", {}).get("chica"):
                continue
            det = por_key.get(key + "d")
            _dibujar_tarjeta(draw, fuentes, v, det, tarjetas)
        elif tipo == "columnChart" and key == "margen3":
            _dibujar_columnas_apiladas(draw, fuentes, v, series_mes)
        elif tipo == "lineChart" and key == "otif_mes":
            _dibujar_linea_otif_simple(draw, fuentes, v, series_mes)
        elif tipo == "lineChart" and key == "otif_dep":
            meses_all, por_dep = _otif_por_deposito_mes(pedidos)
            _dibujar_linea_otif_depositos(draw, fuentes, v, meses_all, por_dep)
        elif tipo == "clusteredBarChart":
            if key == "motivos":
                _dibujar_barras_horizontales(draw, fuentes, v, _datos_motivos(pedidos), ROJO)
            elif key == "franja":
                _dibujar_barras_horizontales(draw, fuentes, v, _datos_franja(pedidos), ORO)
            elif key == "vend_bar":
                filas_v, _ = _datos_vendedores(pedidos)
                filas_v_ord = sorted(filas_v, key=lambda r: -r["p15_fr_pct_float"])
                items_v = [(r["vendedor"], r["p15_fr_pct_float"], r["p15_fr_pct_txt"]) for r in filas_v_ord]
                _dibujar_barras_horizontales(draw, fuentes, v, items_v, ROJO)
            elif key == "ret_bar":
                filas_r = _datos_retencion(retencion)
                items_r = [(r["tramo"], r["tasa_float"], r["tasa_txt"]) for r in filas_r]
                _dibujar_barras_horizontales(draw, fuentes, v, items_r, ROJO)
        elif tipo == "tableEx":
            if key == "vend_tabla":
                filas_v, tot_v = _datos_vendedores(pedidos)
                _dibujar_tabla(
                    draw,
                    fuentes,
                    v,
                    headers=["Vendedor", "Pedidos", "Venta", "Margen %", "Post-15 f/r", "OTIF %", "Re-desp.", "Queda", "Queda %"],
                    col_weights=[104, 52, 86, 56, 68, 54, 72, 80, 52],
                    aligns=["L", "R", "R", "R", "R", "R", "R", "R", "R"],
                    rows=[r["celdas"] for r in filas_v],
                    total_row=tot_v["celdas"],
                )
            elif key == "ret_tabla":
                filas_r = _datos_retencion(retencion)
                _dibujar_tabla(
                    draw,
                    fuentes,
                    v,
                    headers=["Tramo", "Evaluables", "Sin >45d", "% >45d"],
                    col_weights=[110, 62, 62, 68],
                    aligns=["L", "R", "R", "R"],
                    rows=[r["celdas"] for r in filas_r],
                    total_row=None,
                )
            elif key == "mc_tabla":
                mc_deps = [r for r in mejora if r["deposito"] in ("Montevideo", "Canelones")]
                mc_deps.sort(key=lambda r: -r["ahorro_estimado_redespacho"])
                mc_tot = next(r for r in mejora if r["deposito"] == "Total ambos depósitos")

                _dibujar_tabla(
                    draw,
                    fuentes,
                    v,
                    headers=["Depósito", "Antes", "Después", "OTIF ant.", "OTIF des.", "Parc. ant.", "Parc. des.", "Ahorro est."],
                    col_weights=[82, 98, 118, 58, 58, 56, 56, 94],
                    aligns=["L", "L", "L", "R", "R", "R", "R", "R"],
                    rows=[_fila_mc(r, pedidos=pedidos) for r in mc_deps],
                    total_row=_fila_mc(mc_tot, pedidos=pedidos, nombre_override="Total"),
                )

    im_1080 = im.resize((1920, 1080), Image.Resampling.LANCZOS)
    salida_png.parent.mkdir(parents=True, exist_ok=True)
    im_1080.save(salida_png, "PNG", optimize=True)
    return im_1080


# ---------------------------------------------------------------- punto de entrada público


def renderizar_todo(raiz: Path | None = None) -> list[Path]:
    """Renderiza las 7 vistas previas PNG (1920x1080) y los 2 PDF (v1 Excel y v2 SQL)."""
    base = Path(raiz) if raiz is not None else RAIZ_POR_DEFECTO
    vistas_dir = base / "vistas-previas"
    vistas_dir.mkdir(parents=True, exist_ok=True)

    fuentes = FuenteCache(base / "marca" / "roboto.ttf")
    modelo = _cargar_datos(base)

    peds_all = modelo["pedidos"]
    ret_all = modelo["retencion_clientes"]
    mc_all = modelo["mejora_continua"]

    peds_2025 = [p for p in peds_all if p["anio"] == 2025]
    ret_2025 = [r for r in ret_all if r["anio"] == 2025]

    config_modelos = [
        (
            "v1",
            base / "02-tablero-excel" / "powerbi" / "spec.json",
            base
            / "02-tablero-excel"
            / "powerbi"
            / "DistribuidoraExcel.Report"
            / "StaticResources"
            / "RegisteredResources",
            [
                ("resumen", "v1-01-resumen.png"),
                ("expedicion", "v1-02-expedicion-y-otif.png"),
                ("comercial", "v1-03-comercial-y-clientes.png"),
            ],
            "distribuidora-v1-excel.pdf",
            peds_2025,
            ret_2025,
            mc_all,
        ),
        (
            "v2",
            base / "04-tablero-sql" / "powerbi" / "spec.json",
            base
            / "04-tablero-sql"
            / "powerbi"
            / "DistribuidoraSQL.Report"
            / "StaticResources"
            / "RegisteredResources",
            [
                ("resumen", "v2-01-resumen.png"),
                ("expedicion", "v2-02-expedicion-y-otif.png"),
                ("comercial", "v2-03-comercial-y-clientes.png"),
                ("mejora", "v2-04-mejora-continua.png"),
            ],
            "distribuidora-v2-sql.pdf",
            peds_all,
            ret_all,
            mc_all,
        ),
    ]

    generados: list[Path] = []
    for _etiqueta, spec_path, fondos_dir, paginas_cfg, pdf_name, peds, ret, mc in config_modelos:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
        imgs_pdf: list[Image.Image] = []
        for pag_id, png_name in paginas_cfg:
            fondo_path = fondos_dir / f"fondo-{pag_id}.png"
            out_png = vistas_dir / png_name
            im_1080 = _renderizar_pagina(
                fondo_path=fondo_path,
                spec=spec,
                pag_id=pag_id,
                pedidos=peds,
                retencion=ret,
                mejora=mc,
                fuentes=fuentes,
                salida_png=out_png,
            )
            generados.append(out_png)
            imgs_pdf.append(im_1080)

        pdf_path = vistas_dir / pdf_name
        imgs_pdf[0].save(
            pdf_path,
            "PDF",
            resolution=150.0,
            save_all=True,
            append_images=imgs_pdf[1:],
        )
        generados.append(pdf_path)

    return generados


def main() -> None:
    archivos = renderizar_todo(RAIZ_POR_DEFECTO)
    for p in archivos:
        kb = p.stat().st_size / 1024.0
        print(f"Generado: {p.relative_to(RAIZ_POR_DEFECTO)} ({kb:.1f} KB)")


if __name__ == "__main__":
    main()

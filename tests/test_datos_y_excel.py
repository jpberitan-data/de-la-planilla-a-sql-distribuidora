from __future__ import annotations

import csv
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import re
import unicodedata
import unittest

import openpyxl

RAIZ = Path(__file__).resolve().parents[1]
DIR_CRUDO = RAIZ / "03-salto-a-sql" / "datos" / "crudo"
RUTA_EXCEL = RAIZ / "01-planilla" / "Distribuidora_HornoSur_2025.xlsx"

SIETE_CRUDOS = [
    "crudo_productos.csv",
    "crudo_precios_mensuales.csv",
    "crudo_clientes.csv",
    "crudo_costos_despacho.csv",
    "crudo_pedidos.csv",
    "crudo_remitos.csv",
    "crudo_notas_credito.csv",
]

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

FUNCIONES_NO_ESTANDAR = [
    "XLOOKUP",
    "XMATCH",
    "LET(",
    "LAMBDA(",
    "FILTER(",
    "UNIQUE(",
    "SORT(",
    "_xlfn.",
]

ERRORES_EXCEL = ["#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NUM!"]

ZONAS_CANON = {
    "montevideo": "Montevideo",
    "area metropolitana": "Área Metropolitana",
    "interior": "Interior",
}

DEPOSITOS_CANON = {
    "montevideo": "Montevideo",
    "canelones": "Canelones",
}

VENDEDORES_CANON = {
    "martin sosa": "Martín Sosa",
    "lucia ferreyra": "Lucía Ferreyra",
    "diego acosta": "Diego Acosta",
    "sofia mendez": "Sofía Méndez",
    "nicolas peralta": "Nicolás Peralta",
}


def quitar_tildes(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", texto.strip())
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower()


def parsear_fecha(valor: str) -> date:
    s = valor.strip()
    if "/" in s:
        return datetime.strptime(s, "%d/%m/%Y").date()
    return datetime.strptime(s, "%Y-%m-%d").date()


def parsear_decimal(valor: str) -> Decimal:
    s = valor.strip().replace(",", ".")
    return Decimal(s)


def r2(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def leer_csv(nombre: str) -> list[dict[str, str]]:
    ruta = DIR_CRUDO / nombre
    with ruta.open("r", encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def limpiar_datos_crudos() -> dict:
    """Reconstruye las tablas limpias desde los 7 CSV crudos usando reglas SQL deterministas."""
    # 1. Productos
    productos = {}
    for row in leer_csv("crudo_productos.csv"):
        cod = row["cod_producto"].strip().upper()
        if "PRUEBA" in cod:
            continue
        if cod not in productos:
            productos[cod] = {
                "cod_producto": cod,
                "producto": " ".join(row["producto"].split()),
                "categoria": " ".join(row["categoria"].split()),
                "unidad": " ".join(row["unidad"].split()),
                "es_top_quiebre": row["es_top_quiebre"].strip().upper() == "SI",
            }

    # 2. Precios mensuales
    precios_dedup = {}
    for row in leer_csv("crudo_precios_mensuales.csv"):
        cod = row["cod_producto"].strip().upper()
        if "PRUEBA" in cod:
            continue
        vig = parsear_fecha(row["vigencia_desde"])
        key = (cod, vig)
        if key not in precios_dedup:
            precios_dedup[key] = {
                "cod_producto": cod,
                "vigencia_desde": vig,
                "precio_unitario": r2(parsear_decimal(row["precio_unitario"])),
                "costo_unitario": r2(parsear_decimal(row["costo_unitario"])),
            }

    precios_por_prod: dict[str, list[dict]] = defaultdict(list)
    for item in precios_dedup.values():
        precios_por_prod[item["cod_producto"]].append(item)
    for cod in precios_por_prod:
        precios_por_prod[cod].sort(key=lambda x: x["vigencia_desde"])

    def precio_vigente(cod: str, fecha: date) -> dict:
        lista = precios_por_prod[cod]
        elegido = lista[0]
        for p in lista:
            if p["vigencia_desde"] <= fecha:
                elegido = p
            else:
                break
        return elegido

    # 3. Clientes
    clientes = {}
    for row in leer_csv("crudo_clientes.csv"):
        cod = row["cod_cliente"].strip().upper()
        if "PRUEBA" in cod:
            continue
        if cod not in clientes:
            clientes[cod] = {
                "cod_cliente": cod,
                "nombre_cliente": " ".join(row["nombre_cliente"].split()),
                "rubro": " ".join(row["rubro"].split()),
                "zona": ZONAS_CANON[quitar_tildes(row["zona"])],
                "fecha_alta": parsear_fecha(row["fecha_alta"]),
            }

    # 4. Costos despacho
    costos_despacho = {}
    for row in leer_csv("crudo_costos_despacho.csv"):
        zona_key = quitar_tildes(row["zona"])
        if "prueba" in zona_key:
            continue
        zona = ZONAS_CANON[zona_key]
        if zona not in costos_despacho:
            costos_despacho[zona] = {
                "zona": zona,
                "flete_base": r2(parsear_decimal(row["flete_base"])),
                "recargo_rearmado": r2(parsear_decimal(row["recargo_rearmado"])),
                "costo_redespacho": r2(parsear_decimal(row["costo_redespacho"])),
            }

    # 5. Pedidos (líneas)
    lineas_dedup = {}
    for row in leer_csv("crudo_pedidos.csv"):
        nro = row["nro_pedido"].strip().upper()
        cod_cli = row["cod_cliente"].strip().upper()
        if "PRUEBA" in nro or "PRUEBA" in cod_cli:
            continue
        nro_linea = int(parsear_decimal(row["nro_linea"]))
        key = (nro, nro_linea)
        if key not in lineas_dedup:
            fecha_ped = parsear_fecha(row["fecha_pedido"])
            fecha_prom = parsear_fecha(row["fecha_prometida"])
            cod_prod = row["cod_producto"].strip().upper()
            cant = int(parsear_decimal(row["cantidad"]))
            p = precio_vigente(cod_prod, fecha_ped)
            venta = r2(p["precio_unitario"] * Decimal(cant))
            costo = r2(p["costo_unitario"] * Decimal(cant))
            lineas_dedup[key] = {
                "nro_pedido": nro,
                "nro_linea": nro_linea,
                "fecha_pedido": fecha_ped,
                "hora_pedido": row["hora_pedido"].strip(),
                "fecha_prometida": fecha_prom,
                "deposito": DEPOSITOS_CANON[quitar_tildes(row["deposito"])],
                "zona": ZONAS_CANON[quitar_tildes(row["zona"])],
                "vendedor": VENDEDORES_CANON[quitar_tildes(row["vendedor"])],
                "cod_cliente": cod_cli,
                "cod_producto": cod_prod,
                "cantidad": cant,
                "precio_unitario": p["precio_unitario"],
                "costo_unitario": p["costo_unitario"],
                "venta": venta,
                "costo": costo,
                "margen_comercial": r2(venta - costo),
            }

    # 6. Remitos
    remitos_dedup = {}
    for row in leer_csv("crudo_remitos.csv"):
        id_rem = row["id_remito"].strip().upper()
        nro = row["nro_pedido"].strip().upper()
        if "PRUEBA" in id_rem or "PRUEBA" in nro:
            continue
        if id_rem not in remitos_dedup:
            remitos_dedup[id_rem] = {
                "id_remito": id_rem,
                "nro_pedido": nro,
                "nro_viaje": int(parsear_decimal(row["nro_viaje"])),
                "fecha_despacho": parsear_fecha(row["fecha_despacho"]),
                "fecha_entrega": parsear_fecha(row["fecha_entrega"]),
                "deposito": DEPOSITOS_CANON[quitar_tildes(row["deposito"])],
                "zona": ZONAS_CANON[quitar_tildes(row["zona"])],
                "motivo_parcial": " ".join(row["motivo_parcial"].split()),
                "sin_faltante_definitivo": row["sin_faltante_definitivo"].strip().upper() == "SI",
            }

    # 7. Notas de crédito
    nc_dedup = {}
    for row in leer_csv("crudo_notas_credito.csv"):
        nro_nc = row["nro_nc"].strip().upper()
        nro_ped = row["nro_pedido"].strip().upper()
        if "PRUEBA" in nro_nc or "PRUEBA" in nro_ped:
            continue
        cod_prod = row["cod_producto"].strip().upper()
        key = (nro_ped, cod_prod)
        if key not in nc_dedup:
            nc_dedup[key] = {
                "nro_nc": nro_nc,
                "fecha_nc": parsear_fecha(row["fecha_nc"]),
                "nro_pedido": nro_ped,
                "cod_producto": cod_prod,
                "cantidad_nc": int(abs(parsear_decimal(row["cantidad_nc"]))),
                "importe_venta_nc": r2(abs(parsear_decimal(row["importe_venta_nc"]))),
                "importe_costo_nc": r2(abs(parsear_decimal(row["importe_costo_nc"]))),
            }

    # Armar pedidos a nivel encabezado
    remitos_por_ped: dict[str, list[dict]] = defaultdict(list)
    for r in remitos_dedup.values():
        remitos_por_ped[r["nro_pedido"]].append(r)

    nc_por_ped: dict[str, list[dict]] = defaultdict(list)
    for nc in nc_dedup.values():
        nc_por_ped[nc["nro_pedido"]].append(nc)

    lineas_por_ped: dict[str, list[dict]] = defaultdict(list)
    for l in lineas_dedup.values():
        lineas_por_ped[l["nro_pedido"]].append(l)

    pedidos = {}
    for nro, lins in lineas_por_ped.items():
        prim = lins[0]
        rems = sorted(remitos_por_ped[nro], key=lambda x: x["nro_viaje"])
        ncs = nc_por_ped.get(nro, [])
        venta_bruta = sum((x["venta"] for x in lins), Decimal("0.00"))
        costo_bruto = sum((x["costo"] for x in lins), Decimal("0.00"))
        venta_nc = sum((x["importe_venta_nc"] for x in ncs), Decimal("0.00"))
        costo_nc = sum((x["importe_costo_nc"] for x in ncs), Decimal("0.00"))
        venta_neta = r2(venta_bruta - venta_nc)
        costo_neto = r2(costo_bruto - costo_nc)
        margen = r2(venta_neta - costo_neto)
        cant_remitos = len(rems)
        fecha_entrega_final = max(r["fecha_entrega"] for r in rems)
        sin_faltante = all(r["sin_faltante_definitivo"] for r in rems) and len(ncs) == 0
        tarifa = costos_despacho[prim["zona"]]
        flete_base = tarifa["flete_base"]
        costo_redespacho = r2(Decimal(cant_remitos - 1) * tarifa["costo_redespacho"])
        queda = r2(margen - flete_base - costo_redespacho)
        es_otif = (cant_remitos == 1) and sin_faltante and (fecha_entrega_final <= prim["fecha_prometida"])
        pedidos[nro] = {
            "nro_pedido": nro,
            "fecha_pedido": prim["fecha_pedido"],
            "hora_pedido": prim["hora_pedido"],
            "post_15": prim["hora_pedido"] >= "15:00",
            "fecha_prometida": prim["fecha_prometida"],
            "fecha_entrega_final": fecha_entrega_final,
            "deposito": prim["deposito"],
            "zona": prim["zona"],
            "vendedor": prim["vendedor"],
            "cod_cliente": prim["cod_cliente"],
            "remitos": cant_remitos,
            "es_parcial": cant_remitos > 1,
            "sin_faltante_definitivo": sin_faltante,
            "es_otif": es_otif,
            "venta": venta_neta,
            "costo": costo_neto,
            "margen_comercial": margen,
            "flete_base": flete_base,
            "costo_redespacho": costo_redespacho,
            "queda": queda,
        }

    return {
        "productos": productos,
        "precios": list(precios_dedup.values()),
        "clientes": clientes,
        "costos_despacho": costos_despacho,
        "lineas": list(lineas_dedup.values()),
        "remitos": list(remitos_dedup.values()),
        "notas_credito": list(nc_dedup.values()),
        "pedidos": pedidos,
    }


def tasa_abandono_45d(pedidos_lista: list[dict], fecha_fin_periodo: date) -> tuple[float, float]:
    """Calcula tasa de abandono a 45 días para clientes con 0 parciales vs >=2 parciales."""
    por_cli: dict[str, list[dict]] = defaultdict(list)
    for p in pedidos_lista:
        por_cli[p["cod_cliente"]].append(p)

    fecha_corte_ventana = fecha_fin_periodo - timedelta(days=45)
    grupo_0: list[bool] = []
    grupo_2plus: list[bool] = []

    for cli, peds in por_cli.items():
        peds.sort(key=lambda x: (x["fecha_pedido"], x["nro_pedido"]))
        parciales = [p for p in peds if p["es_parcial"]]
        if len(parciales) >= 2:
            ref = parciales[1]["fecha_pedido"]
            if ref <= fecha_corte_ventana:
                reordeno = any(
                    ref < p["fecha_pedido"] <= ref + timedelta(days=45)
                    for p in peds
                )
                grupo_2plus.append(not reordeno)
        elif len(parciales) == 0 and len(peds) >= 2:
            ref = peds[1]["fecha_pedido"]
            if ref <= fecha_corte_ventana:
                reordeno = any(
                    ref < p["fecha_pedido"] <= ref + timedelta(days=45)
                    for p in peds
                )
                grupo_0.append(not reordeno)

    tasa_0 = sum(grupo_0) / len(grupo_0) if grupo_0 else 0.0
    tasa_2 = sum(grupo_2plus) / len(grupo_2plus) if grupo_2plus else 0.0
    return tasa_0, tasa_2


class TestDatosYExcel(unittest.TestCase):
    def test_siete_crudos_y_escala_crecimiento(self) -> None:
        for nombre in SIETE_CRUDOS:
            ruta = DIR_CRUDO / nombre
            self.assertTrue(ruta.exists(), f"Falta archivo crudo: {ruta}")

        datos = limpiar_datos_crudos()
        self.assertEqual(len(datos["productos"]), 16)
        self.assertEqual(len(datos["clientes"]), 220)

        lineas_2025 = [l for l in datos["lineas"] if l["fecha_pedido"].year == 2025]
        lineas_2026 = [l for l in datos["lineas"] if l["fecha_pedido"].year == 2026]
        self.assertGreaterEqual(len(lineas_2025), 4000)
        self.assertLessEqual(len(lineas_2025), 5500)
        self.assertGreaterEqual(len(datos["lineas"]), 30000)
        self.assertGreater(len(lineas_2026), 24000)

        peds_2025 = [p for p in datos["pedidos"].values() if p["fecha_pedido"].year == 2025]
        peds_2026 = [p for p in datos["pedidos"].values() if p["fecha_pedido"].year == 2026]

        clientes_2025 = {p["cod_cliente"] for p in peds_2025}
        clientes_2026 = {p["cod_cliente"] for p in peds_2026}
        depositos_2025 = {p["deposito"] for p in peds_2025}
        depositos_2026 = {p["deposito"] for p in peds_2026}
        vendedores_2025 = {p["vendedor"] for p in peds_2025}
        vendedores_2026 = {p["vendedor"] for p in peds_2026}

        self.assertEqual(len(clientes_2025), 60)
        self.assertEqual(len(clientes_2026), 220)
        self.assertEqual(depositos_2025, {"Montevideo"})
        self.assertEqual(depositos_2026, {"Montevideo", "Canelones"})
        self.assertEqual(len(vendedores_2025), 2)
        self.assertEqual(len(vendedores_2026), 5)

        fechas_canelones = [
            p["fecha_pedido"] for p in peds_2026 if p["deposito"] == "Canelones"
        ]
        self.assertTrue(fechas_canelones)
        self.assertGreaterEqual(min(fechas_canelones), date(2026, 4, 1))

        # Precios planos en 2025 y subas mensuales desde 2026-01-01
        vigs_2025 = {p["vigencia_desde"] for p in datos["precios"] if p["vigencia_desde"].year == 2025}
        vigs_2026 = {p["vigencia_desde"] for p in datos["precios"] if p["vigencia_desde"].year == 2026}
        self.assertEqual(vigs_2025, {date(2025, 1, 1)})
        self.assertEqual(len(vigs_2026), 12)
        self.assertEqual(min(vigs_2026), date(2026, 1, 1))
        self.assertEqual(max(vigs_2026), date(2026, 12, 1))

        prom_2025 = sum(p["precio_unitario"] for p in datos["precios"] if p["vigencia_desde"] == date(2025, 1, 1)) / 16
        prom_2026_12 = sum(p["precio_unitario"] for p in datos["precios"] if p["vigencia_desde"] == date(2026, 12, 1)) / 16
        self.assertGreater(prom_2026_12, prom_2025)

        # Notas de crédito estrictamente 2026
        self.assertGreater(len(datos["notas_credito"]), 50)
        for row in leer_csv("crudo_notas_credito.csv"):
            self.assertEqual(parsear_fecha(row["fecha_nc"]).year, 2026)

    def test_senales_lean_y_sin_domingos(self) -> None:
        datos = limpiar_datos_crudos()

        # 0 domingos en pedidos, remitos y notas de crédito
        for l in datos["lineas"]:
            self.assertNotEqual(l["fecha_pedido"].weekday(), 6)
            self.assertNotEqual(l["fecha_prometida"].weekday(), 6)
        for r in datos["remitos"]:
            self.assertNotEqual(r["fecha_despacho"].weekday(), 6)
            self.assertNotEqual(r["fecha_entrega"].weekday(), 6)
        for nc in datos["notas_credito"]:
            self.assertNotEqual(nc["fecha_nc"].weekday(), 6)

        peds = list(datos["pedidos"].values())

        # Montevideo: ene-jun 2025 vs jul-dic 2025
        mvd_h1 = [
            p for p in peds
            if p["deposito"] == "Montevideo" and date(2025, 1, 1) <= p["fecha_pedido"] <= date(2025, 6, 30)
        ]
        mvd_h2 = [
            p for p in peds
            if p["deposito"] == "Montevideo" and date(2025, 7, 1) <= p["fecha_pedido"] <= date(2025, 12, 31)
        ]
        otif_mvd_h1 = sum(1 for p in mvd_h1 if p["es_otif"]) / len(mvd_h1)
        otif_mvd_h2 = sum(1 for p in mvd_h2 if p["es_otif"]) / len(mvd_h2)
        self.assertTrue(0.68 <= otif_mvd_h1 <= 0.77, f"OTIF MVD H1 fuera de rango: {otif_mvd_h1:.4f}")
        self.assertTrue(0.86 <= otif_mvd_h2 <= 0.95, f"OTIF MVD H2 fuera de rango: {otif_mvd_h2:.4f}")
        self.assertGreaterEqual(otif_mvd_h2 - otif_mvd_h1, 0.14)

        # Mayoría de parciales en H1 2025 vienen de post-15:00
        parciales_h1 = [p for p in mvd_h1 if p["es_parcial"]]
        share_post15 = sum(1 for p in parciales_h1 if p["post_15"]) / len(parciales_h1)
        self.assertGreaterEqual(share_post15, 0.65)

        # Canelones: abr-jul 2026 vs ago-dic 2026
        can_pre = [
            p for p in peds
            if p["deposito"] == "Canelones" and date(2026, 4, 1) <= p["fecha_pedido"] <= date(2026, 7, 31)
        ]
        can_post = [
            p for p in peds
            if p["deposito"] == "Canelones" and date(2026, 8, 1) <= p["fecha_pedido"] <= date(2026, 12, 31)
        ]
        otif_can_pre = sum(1 for p in can_pre if p["es_otif"]) / len(can_pre)
        otif_can_post = sum(1 for p in can_post if p["es_otif"]) / len(can_post)
        self.assertTrue(0.66 <= otif_can_pre <= 0.76, f"OTIF Canelones pre fuera de rango: {otif_can_pre:.4f}")
        self.assertTrue(0.86 <= otif_can_post <= 0.94, f"OTIF Canelones post fuera de rango: {otif_can_post:.4f}")
        self.assertGreaterEqual(otif_can_post - otif_can_pre, 0.14)

        # Retención a 45 días: >= 2 parciales abandona >= 2x más que 0 parciales
        peds_2025 = [p for p in peds if p["fecha_pedido"].year == 2025]
        t0_25, t2_25 = tasa_abandono_45d(peds_2025, date(2025, 12, 31))
        self.assertGreater(t2_25, 0.25)
        self.assertGreaterEqual(t2_25, max(t0_25 * 2.0, 0.25))

        t0_all, t2_all = tasa_abandono_45d(peds, date(2026, 12, 31))
        self.assertGreater(t2_all, 0.25)
        self.assertGreaterEqual(t2_all, max(t0_all * 2.0, 0.25))

    def test_errores_sucios_inyectados_en_ambos_anios(self) -> None:
        patron_fecha_2025 = re.compile(r"^\d{2}/\d{2}/2025$")
        patron_fecha_2026 = re.compile(r"^\d{2}/\d{2}/2026$")

        pedidos_raw = leer_csv("crudo_pedidos.csv")
        precios_raw = leer_csv("crudo_precios_mensuales.csv")
        nc_raw = leer_csv("crudo_notas_credito.csv")

        def anio_fila_pedido(row: dict[str, str]) -> int:
            return parsear_fecha(row["fecha_pedido"]).year

        for anio, patron in [(2025, patron_fecha_2025), (2026, patron_fecha_2026)]:
            filas_ped = [r for r in pedidos_raw if anio_fila_pedido(r) == anio]
            # 1. Duplicados exactos
            claves = [(r["nro_pedido"].strip(), r["nro_linea"].strip()) for r in filas_ped]
            dups = sum(c - 1 for c in Counter(claves).values() if c > 1)
            self.assertGreater(dups, 0, f"Faltan filas duplicadas en pedidos {anio}")

            # 2. Filas PRUEBA
            pruebas = [
                r for r in filas_ped
                if "PRUEBA" in r["nro_pedido"].upper() or "PRUEBA" in r["cod_cliente"].upper()
            ]
            self.assertGreater(len(pruebas), 0, f"Faltan filas PRUEBA en pedidos {anio}")

            # 3. Fechas DD/MM/YYYY
            fechas_dmy = [r for r in filas_ped if patron.match(r["fecha_pedido"].strip())]
            self.assertGreater(len(fechas_dmy), 0, f"Faltan fechas DD/MM/YYYY en pedidos {anio}")

            # 4. Decimales con coma (en pedidos o precios del mismo año)
            comas_ped = [r for r in filas_ped if "," in r["cantidad"]]
            filas_prec = [r for r in precios_raw if parsear_fecha(r["vigencia_desde"]).year == anio]
            comas_prec = [
                r for r in filas_prec
                if "," in r["precio_unitario"] or "," in r["costo_unitario"]
            ]
            self.assertGreater(len(comas_ped) + len(comas_prec), 0, f"Faltan decimales con coma en {anio}")

            # 5. Variantes de nombre / tilde / mayúsculas / espacios
            variantes = []
            for r in filas_ped:
                if "PRUEBA" in r["nro_pedido"].upper():
                    continue
                z_canon = ZONAS_CANON[quitar_tildes(r["zona"])]
                d_canon = DEPOSITOS_CANON[quitar_tildes(r["deposito"])]
                v_canon = VENDEDORES_CANON[quitar_tildes(r["vendedor"])]
                if r["zona"] != z_canon or r["deposito"] != d_canon or r["vendedor"] != v_canon:
                    variantes.append(r)
            self.assertGreater(len(variantes), 0, f"Faltan variantes de nombre/tilde en {anio}")

        # Signos invertidos en notas de crédito 2026
        signo_inv = [
            r for r in nc_raw
            if r["cantidad_nc"].strip().startswith("-") or r["importe_venta_nc"].strip().startswith("-")
        ]
        self.assertGreater(len(signo_inv), 0, "Faltan notas de crédito con signo invertido en 2026")

    def test_excel_cinco_hojas_formulas_estandar_y_sin_errores(self) -> None:
        self.assertTrue(RUTA_EXCEL.exists(), f"Falta Excel: {RUTA_EXCEL}")
        wb = openpyxl.load_workbook(RUTA_EXCEL, data_only=False)
        self.assertEqual(
            wb.sheetnames,
            ["Portada_y_Resumen", "Pedidos", "Despachos", "Productos", "Costos_Reparto"],
        )

        # Aviso obligatorio en portada
        ws_portada = wb["Portada_y_Resumen"]
        textos_portada = []
        formulas_portada = 0
        for row in ws_portada.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    textos_portada.append(val)
                    if val.startswith("="):
                        formulas_portada += 1
        self.assertTrue(
            any("distribuidora inventada" in t.lower() for t in textos_portada),
            "Falta aviso 'Distribuidora inventada' en Portada_y_Resumen",
        )
        self.assertGreaterEqual(formulas_portada, 25, "Portada_y_Resumen debe tener fórmulas KPI dinámicas")

        # Verificar ausencia de funciones no estándar, errores y términos prohibidos en todo el libro
        formulas_despachos = 0
        for nombre_hoja in wb.sheetnames:
            ws = wb[nombre_hoja]
            for row in ws.iter_rows(values_only=True):
                for val in row:
                    if isinstance(val, str):
                        low = val.lower()
                        for prohibido in TERMINOS_PROHIBIDOS:
                            self.assertNotIn(prohibido, low, f"Término prohibido '{prohibido}' en {nombre_hoja}")
                        for err in ERRORES_EXCEL:
                            self.assertNotIn(err, val, f"Error Excel '{err}' en {nombre_hoja}")
                        if val.startswith("="):
                            up = val.upper()
                            for fn in FUNCIONES_NO_ESTANDAR:
                                self.assertNotIn(fn, up, f"Función no estándar '{fn}' en {nombre_hoja}: {val}")
                            if nombre_hoja == "Despachos":
                                formulas_despachos += 1
        self.assertGreater(formulas_despachos, 1000, "Despachos debe contener fórmulas estándar por fila")

        # Conciliación exacta Año 1 (Excel == datos limpios desde CSV crudos)
        datos = limpiar_datos_crudos()
        lineas_2025 = [l for l in datos["lineas"] if l["fecha_pedido"].year == 2025]
        peds_2025 = [p for p in datos["pedidos"].values() if p["fecha_pedido"].year == 2025]

        ws_ped = wb["Pedidos"]
        headers_ped = [c.value for c in ws_ped[1]]
        idx_v_ped = headers_ped.index("venta")
        idx_c_ped = headers_ped.index("costo")
        idx_m_ped = headers_ped.index("margen_comercial")
        filas_ped_xl = list(ws_ped.iter_rows(min_row=2, values_only=True))
        self.assertEqual(len(filas_ped_xl), len(lineas_2025))

        venta_xl_ped = sum((r2(Decimal(str(r[idx_v_ped]))) for r in filas_ped_xl), Decimal("0.00"))
        costo_xl_ped = sum((r2(Decimal(str(r[idx_c_ped]))) for r in filas_ped_xl), Decimal("0.00"))
        margen_xl_ped = sum((r2(Decimal(str(r[idx_m_ped]))) for r in filas_ped_xl), Decimal("0.00"))

        venta_csv = sum((l["venta"] for l in lineas_2025), Decimal("0.00"))
        costo_csv = sum((l["costo"] for l in lineas_2025), Decimal("0.00"))
        margen_csv = sum((l["margen_comercial"] for l in lineas_2025), Decimal("0.00"))

        self.assertEqual(venta_xl_ped, venta_csv)
        self.assertEqual(costo_xl_ped, costo_csv)
        self.assertEqual(margen_xl_ped, margen_csv)

        ws_desp = wb["Despachos"]
        headers_desp = [c.value for c in ws_desp[1]]
        filas_desp_xl = list(ws_desp.iter_rows(min_row=2, values_only=True))
        self.assertEqual(len(filas_desp_xl), len(peds_2025))

        def suma_col(col: str) -> Decimal:
            idx = headers_desp.index(col)
            return sum((r2(Decimal(str(r[idx]))) for r in filas_desp_xl), Decimal("0.00"))

        self.assertEqual(suma_col("venta"), sum((p["venta"] for p in peds_2025), Decimal("0.00")))
        self.assertEqual(suma_col("costo"), sum((p["costo"] for p in peds_2025), Decimal("0.00")))
        self.assertEqual(suma_col("margen_comercial"), sum((p["margen_comercial"] for p in peds_2025), Decimal("0.00")))
        self.assertEqual(suma_col("flete_base"), sum((p["flete_base"] for p in peds_2025), Decimal("0.00")))
        self.assertEqual(suma_col("costo_redespacho"), sum((p["costo_redespacho"] for p in peds_2025), Decimal("0.00")))
        self.assertEqual(suma_col("queda"), sum((p["queda"] for p in peds_2025), Decimal("0.00")))

        idx_otif = headers_desp.index("es_otif")
        idx_parc = headers_desp.index("es_parcial")
        self.assertEqual(
            sum(1 for r in filas_desp_xl if r[idx_otif] == "SI"),
            sum(1 for p in peds_2025 if p["es_otif"]),
        )
        self.assertEqual(
            sum(1 for r in filas_desp_xl if r[idx_parc] == "SI"),
            sum(1 for p in peds_2025 if p["es_parcial"]),
        )

        # Hojas maestras y propagación parametrizable de Costos_Reparto -> Despachos -> Portada_y_Resumen
        self.assertEqual(wb["Productos"].max_row - 1, 16)
        ws_costos = wb["Costos_Reparto"]
        self.assertEqual(ws_costos.max_row - 1, 3)
        for r in range(2, 5):
            self.assertEqual(ws_costos[f"D{r}"].value, f"=B{r}+C{r}")

        # Despachos!AA debe calcularse dinámicamente desde Z (flete_formula) + recargo_rearmado ($C$2:$C$4)
        self.assertEqual(
            ws_desp["AA2"].value,
            "=(O2-1)*(Z2+INDEX(Costos_Reparto!$C$2:$C$4,MATCH(K2,Costos_Reparto!$A$2:$A$4,0)))",
        )

        # Portada_y_Resumen debe sumar/contar las columnas de fórmulas ($Z, $AA, $AB, $AC), no las estáticas ($W, $X, $Y, $S)
        formulas_portada_lista = [t for t in textos_portada if t.startswith("=")]
        for col_dyn in ("Despachos!$Z$2:", "Despachos!$AA$2:", "Despachos!$AB$2:", "Despachos!$AC$2:"):
            self.assertTrue(
                any(col_dyn in f for f in formulas_portada_lista),
                f"Portada_y_Resumen debe referenciar {col_dyn}",
            )
        for col_est in ("Despachos!$W$2:", "Despachos!$X$2:", "Despachos!$Y$2:", "Despachos!$S$2:"):
            self.assertFalse(
                any(col_est in f for f in formulas_portada_lista),
                f"Portada_y_Resumen no debe referenciar columna estática {col_est}",
            )

        # P1-6: todas las fórmulas del libro deben guardar valor cacheado legible con data_only=True
        wb_val = openpyxl.load_workbook(RUTA_EXCEL, data_only=True)
        total_formulas = 0
        sin_cache: list[str] = []
        for nombre_h in wb.sheetnames:
            ws_f = wb[nombre_h]
            ws_v = wb_val[nombre_h]
            for fila in ws_f.iter_rows():
                for cel in fila:
                    if isinstance(cel.value, str) and cel.value.startswith("="):
                        total_formulas += 1
                        if ws_v[cel.coordinate].value is None:
                            sin_cache.append(f"{nombre_h}!{cel.coordinate}")
        self.assertEqual(total_formulas, 7185, f"Cantidad inesperada de fórmulas: {total_formulas}")
        self.assertEqual(sin_cache, [], f"Fórmulas sin valor cacheado: {sin_cache[:10]}")
        ws_pv = wb_val["Portada_y_Resumen"]
        self.assertAlmostEqual(float(ws_pv["E11"].value), float(sum((p["venta"] for p in peds_2025), Decimal("0.00"))), places=2)
        self.assertAlmostEqual(float(ws_pv["E16"].value), float(sum((p["queda"] for p in peds_2025), Decimal("0.00"))), places=2)
        self.assertEqual(int(ws_pv["E10"].value), len(peds_2025))
        self.assertEqual(wb_val["Despachos"]["AC2"].value, ws_desp["S2"].value)
        self.assertAlmostEqual(float(wb_val["Costos_Reparto"]["D2"].value), 570.0, places=2)


if __name__ == "__main__":
    unittest.main()

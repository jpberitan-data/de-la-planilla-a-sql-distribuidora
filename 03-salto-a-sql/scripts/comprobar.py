from __future__ import annotations

import argparse
from collections import Counter, defaultdict
import csv
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import sys
import unicodedata

import openpyxl

RAIZ_POR_DEFECTO = Path(__file__).resolve().parents[2]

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

MOTIVOS_CANON = {
    "": "",
    "pedido post-15:00 sin stock armado": "Pedido post-15:00 sin stock armado",
    "error de armado en deposito": "Error de armado en depósito",
    "faltante de proveedor": "Faltante de proveedor",
}


def r2(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def safe_div(num: Decimal | int, den: Decimal | int) -> Decimal:
    den_d = Decimal(den)
    if den_d == 0:
        return Decimal("0")
    return Decimal(num) / den_d


def pct(num: Decimal | int, den: Decimal | int) -> Decimal:
    return r2(safe_div(num, den) * Decimal("100"))


def quitar_tildes(texto: str) -> str:
    limpio = " ".join(texto.strip().split())
    nfkd = unicodedata.normalize("NFKD", limpio)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower()


def parsear_fecha(valor: str) -> date | None:
    s = valor.strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def parsear_decimal(valor: str) -> Decimal | None:
    s = valor.strip().replace(",", ".")
    if not s:
        return None
    try:
        return Decimal(s)
    except Exception:
        return None


def parsear_entero(valor: str) -> int | None:
    d = parsear_decimal(valor)
    if d is None:
        return None
    return int(d.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def siguiente_dia_habil(fecha: date) -> date:
    """Día hábil siguiente operando de lunes a sábado (domingo cerrado)."""
    return fecha + timedelta(days=2 if fecha.weekday() == 5 else 1)


def leer_csv(ruta: Path) -> list[dict[str, str]]:
    with ruta.open("r", encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def fmt_celda(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "SI" if val else "NO"
    if isinstance(val, int):
        return str(val)
    if isinstance(val, Decimal):
        return f"{r2(val):.2f}"
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    return str(val)


def escribir_csv_limpio(ruta: Path, columnas: list[str], filas: list[dict[str, object]]) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    with ruta.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=columnas)
        writer.writeheader()
        for fila in filas:
            writer.writerow({col: fmt_celda(fila.get(col, "")) for col in columnas})


def construir_modelo_limpio(raiz: Path | None = None) -> dict:
    """Ejecuta en Python (Decimal exacto) las mismas reglas de 01_limpiar.sql."""
    base = raiz or RAIZ_POR_DEFECTO
    dir_crudo = base / "03-salto-a-sql" / "datos" / "crudo"

    descartes: list[dict] = []
    conteo_crudos: dict[str, int] = {}

    # 1. crudo_productos
    raw_prod = leer_csv(dir_crudo / "crudo_productos.csv")
    conteo_crudos["crudo_productos"] = len(raw_prod)
    productos: dict[str, dict] = {}
    for row in raw_prod:
        cod = row["cod_producto"].strip().upper()
        if "PRUEBA" in cod:
            descartes.append(
                {"tabla_origen": "crudo_productos", "anio_registro": None, "clave_registro": cod, "motivo_descarte": "registro_prueba"}
            )
            continue
        if not cod:
            descartes.append(
                {"tabla_origen": "crudo_productos", "anio_registro": None, "clave_registro": "", "motivo_descarte": "dato_invalido"}
            )
            continue
        if cod in productos:
            descartes.append(
                {"tabla_origen": "crudo_productos", "anio_registro": None, "clave_registro": cod, "motivo_descarte": "duplicado_exacto"}
            )
            continue
        productos[cod] = {
            "cod_producto": cod,
            "producto": " ".join(row["producto"].split()),
            "categoria": " ".join(row["categoria"].split()),
            "unidad": " ".join(row["unidad"].split()),
            "es_top_quiebre": row["es_top_quiebre"].strip().upper() == "SI",
        }

    # 2. crudo_costos_despacho
    raw_costos = leer_csv(dir_crudo / "crudo_costos_despacho.csv")
    conteo_crudos["crudo_costos_despacho"] = len(raw_costos)
    costos_despacho: dict[str, dict] = {}
    for row in raw_costos:
        zona_norm = quitar_tildes(row["zona"])
        if "prueba" in zona_norm:
            descartes.append(
                {"tabla_origen": "crudo_costos_despacho", "anio_registro": None, "clave_registro": row["zona"].strip(), "motivo_descarte": "registro_prueba"}
            )
            continue
        zona = ZONAS_CANON.get(zona_norm)
        fb = parsear_decimal(row["flete_base"])
        rr = parsear_decimal(row["recargo_rearmado"])
        cr = parsear_decimal(row["costo_redespacho"])
        if zona is None or fb is None or rr is None or cr is None:
            descartes.append(
                {"tabla_origen": "crudo_costos_despacho", "anio_registro": None, "clave_registro": row["zona"].strip(), "motivo_descarte": "dato_invalido"}
            )
            continue
        if zona in costos_despacho:
            descartes.append(
                {"tabla_origen": "crudo_costos_despacho", "anio_registro": None, "clave_registro": zona, "motivo_descarte": "duplicado_exacto"}
            )
            continue
        costos_despacho[zona] = {
            "zona": zona,
            "flete_base": r2(fb),
            "recargo_rearmado": r2(rr),
            "costo_redespacho": r2(cr),
        }

    # 3. crudo_precios_mensuales (vigencias calculadas tipo LEAD)
    raw_precios = leer_csv(dir_crudo / "crudo_precios_mensuales.csv")
    conteo_crudos["crudo_precios_mensuales"] = len(raw_precios)
    precios_dedup: dict[tuple[str, date], dict] = {}
    for row in raw_precios:
        cod = row["cod_producto"].strip().upper()
        vig = parsear_fecha(row["vigencia_desde"])
        anio_reg = vig.year if vig else None
        clave = f"{cod}|{vig.isoformat() if vig else row['vigencia_desde'].strip()}"
        if "PRUEBA" in cod:
            descartes.append(
                {"tabla_origen": "crudo_precios_mensuales", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "registro_prueba"}
            )
            continue
        pu = parsear_decimal(row["precio_unitario"])
        cu = parsear_decimal(row["costo_unitario"])
        if not cod or vig is None or pu is None or cu is None:
            descartes.append(
                {"tabla_origen": "crudo_precios_mensuales", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "dato_invalido"}
            )
            continue
        key = (cod, vig)
        if key in precios_dedup:
            descartes.append(
                {"tabla_origen": "crudo_precios_mensuales", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "duplicado_exacto"}
            )
            continue
        precios_dedup[key] = {
            "cod_producto": cod,
            "vigencia_desde": vig,
            "precio_unitario": r2(pu),
            "costo_unitario": r2(cu),
        }

    precios_por_prod: dict[str, list[dict]] = defaultdict(list)
    for item in precios_dedup.values():
        precios_por_prod[item["cod_producto"]].append(item)

    precios_vigentes: list[dict] = []
    for cod, lista in sorted(precios_por_prod.items()):
        lista.sort(key=lambda x: x["vigencia_desde"])
        for i, p in enumerate(lista):
            vig_hasta = (lista[i + 1]["vigencia_desde"] - timedelta(days=1)) if i + 1 < len(lista) else None
            p["vigencia_hasta"] = vig_hasta
            precios_vigentes.append(p)

    def buscar_precio_vigente(cod_prod: str, fecha_ped: date) -> dict:
        for pr in precios_por_prod[cod_prod]:
            if pr["vigencia_desde"] <= fecha_ped and (pr["vigencia_hasta"] is None or fecha_ped <= pr["vigencia_hasta"]):
                return pr
        raise ValueError(f"Sin precio vigente para {cod_prod} en {fecha_ped}")

    # 4. crudo_clientes
    raw_clientes = leer_csv(dir_crudo / "crudo_clientes.csv")
    conteo_crudos["crudo_clientes"] = len(raw_clientes)
    clientes: dict[str, dict] = {}
    for row in raw_clientes:
        cod = row["cod_cliente"].strip().upper()
        f_alta = parsear_fecha(row["fecha_alta"])
        anio_reg = f_alta.year if f_alta else None
        if "PRUEBA" in cod:
            descartes.append(
                {"tabla_origen": "crudo_clientes", "anio_registro": anio_reg, "clave_registro": cod, "motivo_descarte": "registro_prueba"}
            )
            continue
        zona = ZONAS_CANON.get(quitar_tildes(row["zona"]))
        if not cod or zona is None or f_alta is None:
            descartes.append(
                {"tabla_origen": "crudo_clientes", "anio_registro": anio_reg, "clave_registro": cod, "motivo_descarte": "dato_invalido"}
            )
            continue
        if cod in clientes:
            descartes.append(
                {"tabla_origen": "crudo_clientes", "anio_registro": anio_reg, "clave_registro": cod, "motivo_descarte": "duplicado_exacto"}
            )
            continue
        clientes[cod] = {
            "cod_cliente": cod,
            "nombre_cliente": " ".join(row["nombre_cliente"].split()),
            "rubro": " ".join(row["rubro"].split()),
            "zona": zona,
            "fecha_alta": f_alta,
            "anio_alta": f_alta.year,
        }

    # 5. crudo_remitos
    raw_remitos = leer_csv(dir_crudo / "crudo_remitos.csv")
    conteo_crudos["crudo_remitos"] = len(raw_remitos)
    remitos_dedup: dict[str, dict] = {}
    for row in raw_remitos:
        id_rem = row["id_remito"].strip().upper()
        nro_ped = row["nro_pedido"].strip().upper()
        f_desp = parsear_fecha(row["fecha_despacho"])
        anio_reg = f_desp.year if f_desp else None
        if "PRUEBA" in id_rem or "PRUEBA" in nro_ped:
            descartes.append(
                {"tabla_origen": "crudo_remitos", "anio_registro": anio_reg, "clave_registro": id_rem, "motivo_descarte": "registro_prueba"}
            )
            continue
        nro_viaje = parsear_entero(row["nro_viaje"])
        f_ent = parsear_fecha(row["fecha_entrega"])
        dep = DEPOSITOS_CANON.get(quitar_tildes(row["deposito"]))
        zona = ZONAS_CANON.get(quitar_tildes(row["zona"]))
        mot_key = quitar_tildes(row["motivo_parcial"])
        motivo = MOTIVOS_CANON.get(mot_key, " ".join(row["motivo_parcial"].split()))
        if not id_rem or not nro_ped or nro_viaje is None or f_desp is None or f_ent is None or dep is None or zona is None:
            descartes.append(
                {"tabla_origen": "crudo_remitos", "anio_registro": anio_reg, "clave_registro": id_rem, "motivo_descarte": "dato_invalido"}
            )
            continue
        if id_rem in remitos_dedup:
            descartes.append(
                {"tabla_origen": "crudo_remitos", "anio_registro": anio_reg, "clave_registro": id_rem, "motivo_descarte": "duplicado_exacto"}
            )
            continue
        remitos_dedup[id_rem] = {
            "id_remito": id_rem,
            "nro_pedido": nro_ped,
            "nro_viaje": nro_viaje,
            "fecha_despacho": f_desp,
            "fecha_entrega": f_ent,
            "deposito": dep,
            "zona": zona,
            "motivo_parcial": motivo,
            "sin_faltante_definitivo": row["sin_faltante_definitivo"].strip().upper() == "SI",
        }

    # 6. crudo_notas_credito
    raw_nc = leer_csv(dir_crudo / "crudo_notas_credito.csv")
    conteo_crudos["crudo_notas_credito"] = len(raw_nc)
    nc_dedup: dict[tuple[str, str], dict] = {}
    for row in raw_nc:
        nro_nc = row["nro_nc"].strip().upper()
        nro_ped = row["nro_pedido"].strip().upper()
        cod_prod = row["cod_producto"].strip().upper()
        f_nc = parsear_fecha(row["fecha_nc"])
        anio_reg = f_nc.year if f_nc else None
        clave = f"{nro_nc}|{nro_ped}|{cod_prod}"
        if "PRUEBA" in nro_nc or "PRUEBA" in nro_ped:
            descartes.append(
                {"tabla_origen": "crudo_notas_credito", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "registro_prueba"}
            )
            continue
        cant_nc = parsear_entero(row["cantidad_nc"])
        imp_v = parsear_decimal(row["importe_venta_nc"])
        imp_c = parsear_decimal(row["importe_costo_nc"])
        if not nro_nc or f_nc is None or not nro_ped or not cod_prod or cant_nc is None or imp_v is None or imp_c is None:
            descartes.append(
                {"tabla_origen": "crudo_notas_credito", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "dato_invalido"}
            )
            continue
        key = (nro_ped, cod_prod)
        if key in nc_dedup:
            descartes.append(
                {"tabla_origen": "crudo_notas_credito", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "duplicado_exacto"}
            )
            continue
        nc_dedup[key] = {
            "nro_nc": nro_nc,
            "fecha_nc": f_nc,
            "nro_pedido": nro_ped,
            "cod_producto": cod_prod,
            "cantidad_nc": abs(cant_nc),
            "importe_venta_nc": r2(abs(imp_v)),
            "importe_costo_nc": r2(abs(imp_c)),
            "motivo_nc": " ".join(row["motivo_nc"].split()),
        }

    # 7. crudo_pedidos -> lineas_venta (reversión NC sobre fecha_pedido)
    raw_pedidos = leer_csv(dir_crudo / "crudo_pedidos.csv")
    conteo_crudos["crudo_pedidos"] = len(raw_pedidos)
    lineas_dedup: dict[tuple[str, int], dict] = {}
    for row in raw_pedidos:
        nro_ped = row["nro_pedido"].strip().upper()
        nro_lin = parsear_entero(row["nro_linea"])
        cod_cli = row["cod_cliente"].strip().upper()
        f_ped = parsear_fecha(row["fecha_pedido"])
        anio_reg = f_ped.year if f_ped else None
        clave = f"{nro_ped}#{nro_lin if nro_lin is not None else row['nro_linea'].strip()}"
        if "PRUEBA" in nro_ped or "PRUEBA" in cod_cli:
            descartes.append(
                {"tabla_origen": "crudo_pedidos", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "registro_prueba"}
            )
            continue
        f_prom = parsear_fecha(row["fecha_prometida"])
        dep = DEPOSITOS_CANON.get(quitar_tildes(row["deposito"]))
        zona = ZONAS_CANON.get(quitar_tildes(row["zona"]))
        vend = VENDEDORES_CANON.get(quitar_tildes(row["vendedor"]))
        cod_prod = row["cod_producto"].strip().upper()
        cant_bruta = parsear_entero(row["cantidad"])
        if (
            not nro_ped
            or nro_lin is None
            or f_ped is None
            or f_prom is None
            or dep is None
            or zona is None
            or vend is None
            or not cod_cli
            or not cod_prod
            or cant_bruta is None
            or cant_bruta <= 0
        ):
            descartes.append(
                {"tabla_origen": "crudo_pedidos", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "dato_invalido"}
            )
            continue
        key = (nro_ped, nro_lin)
        if key in lineas_dedup:
            descartes.append(
                {"tabla_origen": "crudo_pedidos", "anio_registro": anio_reg, "clave_registro": clave, "motivo_descarte": "duplicado_exacto"}
            )
            continue

        pr = buscar_precio_vigente(cod_prod, f_ped)
        venta_bruta = r2(pr["precio_unitario"] * Decimal(cant_bruta))
        costo_bruto = r2(pr["costo_unitario"] * Decimal(cant_bruta))

        nc = nc_dedup.get((nro_ped, cod_prod))
        cant_nc = nc["cantidad_nc"] if nc else 0
        venta_nc = nc["importe_venta_nc"] if nc else Decimal("0.00")
        costo_nc = nc["importe_costo_nc"] if nc else Decimal("0.00")

        venta_neta = r2(venta_bruta - venta_nc)
        costo_neto = r2(costo_bruto - costo_nc)
        margen = r2(venta_neta - costo_neto)
        hora = row["hora_pedido"].strip()

        lineas_dedup[key] = {
            "nro_pedido": nro_ped,
            "nro_linea": nro_lin,
            "fecha_pedido": f_ped,
            "anio": f_ped.year,
            "mes": f_ped.strftime("%Y-%m"),
            "hora_pedido": hora,
            "post_15": hora >= "15:00",
            "fecha_prometida": f_prom,
            "deposito": dep,
            "zona": zona,
            "vendedor": vend,
            "cod_cliente": cod_cli,
            "cod_producto": cod_prod,
            "cantidad_bruta": cant_bruta,
            "cantidad_nc": cant_nc,
            "cantidad": cant_bruta - cant_nc,
            "precio_unitario": pr["precio_unitario"],
            "costo_unitario": pr["costo_unitario"],
            "venta_bruta": venta_bruta,
            "venta_nc": venta_nc,
            "venta": venta_neta,
            "costo_bruto": costo_bruto,
            "costo_nc": costo_nc,
            "costo": costo_neto,
            "margen_comercial": margen,
        }

    # 8. pedidos (encabezado 1 fila/pedido)
    lineas_por_ped: dict[str, list[dict]] = defaultdict(list)
    for l in lineas_dedup.values():
        lineas_por_ped[l["nro_pedido"]].append(l)

    remitos_por_ped: dict[str, list[dict]] = defaultdict(list)
    for r in remitos_dedup.values():
        remitos_por_ped[r["nro_pedido"]].append(r)

    pedidos: list[dict] = []
    for nro_ped in sorted(lineas_por_ped.keys()):
        lins = sorted(lineas_por_ped[nro_ped], key=lambda x: x["nro_linea"])
        rems = sorted(remitos_por_ped.get(nro_ped, []), key=lambda x: x["nro_viaje"])
        if not rems:
            raise ValueError(f"Pedido sin remitos: {nro_ped}")
        prim = lins[0]
        f_ped = prim["fecha_pedido"]
        f_prom = prim["fecha_prometida"]
        dep = prim["deposito"]
        zona = prim["zona"]
        post_15 = any(l["post_15"] for l in lins)
        fuera_regla = post_15 and (f_prom <= siguiente_dia_habil(f_ped))
        etapa_lean = (
            "Antes del estándar"
            if (dep == "Montevideo" and f_ped < date(2025, 7, 1))
            or (dep == "Canelones" and f_ped < date(2026, 8, 1))
            else "Después del estándar"
        )
        venta_bruta = r2(sum((l["venta_bruta"] for l in lins), Decimal("0.00")))
        venta_nc = r2(sum((l["venta_nc"] for l in lins), Decimal("0.00")))
        venta = r2(sum((l["venta"] for l in lins), Decimal("0.00")))
        costo_bruto = r2(sum((l["costo_bruto"] for l in lins), Decimal("0.00")))
        costo_nc = r2(sum((l["costo_nc"] for l in lins), Decimal("0.00")))
        costo = r2(sum((l["costo"] for l in lins), Decimal("0.00")))
        margen = r2(sum((l["margen_comercial"] for l in lins), Decimal("0.00")))

        cant_rem = len(rems)
        f_ent_final = max(r["fecha_entrega"] for r in rems)
        sin_faltante = all(r["sin_faltante_definitivo"] for r in rems) and (venta_nc == Decimal("0.00"))
        motivos_no_vacios = [r["motivo_parcial"] for r in rems if r["motivo_parcial"]]
        motivo_parcial = max(motivos_no_vacios) if motivos_no_vacios else ""

        tarifa = costos_despacho[zona]
        flete_base = tarifa["flete_base"]
        costo_redespacho = r2(Decimal(cant_rem - 1) * (tarifa["flete_base"] + tarifa["recargo_rearmado"]))
        queda = r2(margen - flete_base - costo_redespacho)
        es_otif = (cant_rem == 1) and sin_faltante and (f_ent_final <= f_prom)

        pedidos.append(
            {
                "nro_pedido": nro_ped,
                "fecha_pedido": f_ped,
                "anio": f_ped.year,
                "mes": prim["mes"],
                "etapa_lean": etapa_lean,
                "hora_pedido": prim["hora_pedido"],
                "post_15": post_15,
                "post_15_fuera_regla": fuera_regla,
                "fecha_prometida": f_prom,
                "fecha_entrega_final": f_ent_final,
                "deposito": dep,
                "zona": zona,
                "vendedor": prim["vendedor"],
                "cod_cliente": prim["cod_cliente"],
                "remitos": cant_rem,
                "es_parcial": cant_rem > 1,
                "sin_faltante_definitivo": sin_faltante,
                "motivo_parcial": motivo_parcial,
                "es_otif": es_otif,
                "venta_bruta": venta_bruta,
                "venta_nc": venta_nc,
                "venta": venta,
                "costo_bruto": costo_bruto,
                "costo_nc": costo_nc,
                "costo": costo,
                "margen_comercial": margen,
                "flete_base": flete_base,
                "costo_redespacho": costo_redespacho,
                "queda": queda,
            }
        )

    retencion_clientes = calcular_retencion_45d(pedidos, clientes)
    mejora_continua = calcular_mejora_continua(pedidos, retencion_clientes)

    return {
        "conteo_crudos": conteo_crudos,
        "descartes": descartes,
        "productos": productos,
        "costos_despacho": costos_despacho,
        "precios_vigentes": precios_vigentes,
        "clientes": clientes,
        "remitos": list(remitos_dedup.values()),
        "notas_credito": list(nc_dedup.values()),
        "lineas_venta": list(lineas_dedup.values()),
        "pedidos": pedidos,
        "retencion_clientes": retencion_clientes,
        "mejora_continua": mejora_continua,
    }


def calcular_retencion_45d(pedidos: list[dict], clientes: dict[str, dict]) -> list[dict]:
    """Calcula retencion_clientes (grano anio + cod_cliente, ventana fija de 45 días).

    Solo evalúa eventos con fecha_evento <= DATE(anio, 12, 31) - 45 días (16/11),
    por lo que fecha_evento + 45 días siempre cae dentro del mismo año calendario.
    Así, 2025 devuelve resultados 100 % idénticos en Tablero v1 (solo 2025) y v2 (2025+2026).
    """
    por_anio_cli: dict[tuple[int, str], list[dict]] = defaultdict(list)
    todos_por_cli: dict[str, list[dict]] = defaultdict(list)
    for p in pedidos:
        por_anio_cli[(p["anio"], p["cod_cliente"])].append(p)
        todos_por_cli[p["cod_cliente"]].append(p)

    filas: list[dict] = []
    for (anio, cod_cli), lista in sorted(por_anio_cli.items()):
        lista.sort(key=lambda x: (x["fecha_pedido"], x["nro_pedido"]))
        parciales = [p for p in lista if p["es_parcial"]]
        n_ped = len(lista)
        n_parc = len(parciales)

        # Depósito principal del cliente en ese año (desempate alfabético)
        cont_dep = Counter(p["deposito"] for p in lista)
        dep_principal = sorted(cont_dep.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]

        if n_parc >= 2:
            tramo = "2 o más parciales"
            orden_tramo = 3
            fecha_evento = parciales[1]["fecha_pedido"]
        elif n_parc == 1:
            tramo = "1 parcial"
            orden_tramo = 2
            fecha_evento = parciales[0]["fecha_pedido"]
        else:
            tramo = "0 parciales"
            orden_tramo = 1
            fecha_evento = lista[1]["fecha_pedido"] if n_ped >= 2 else lista[0]["fecha_pedido"]

        fecha_corte = date(anio, 12, 31) - timedelta(days=45)
        evaluable = (fecha_evento <= fecha_corte) and (n_parc > 0 or n_ped >= 2)

        if evaluable:
            reordeno = any(
                fecha_evento < q["fecha_pedido"] <= fecha_evento + timedelta(days=45)
                for q in todos_por_cli[cod_cli]
            )
            dejo_de_pedir: bool | None = not reordeno
            reordeno_out: bool | None = reordeno
        else:
            reordeno_out = None
            dejo_de_pedir = None

        cli_info = clientes[cod_cli]
        filas.append(
            {
                "anio": anio,
                "cod_cliente": cod_cli,
                "nombre_cliente": cli_info["nombre_cliente"],
                "zona": cli_info["zona"],
                "deposito_principal": dep_principal,
                "pedidos_anio": n_ped,
                "parciales_anio": n_parc,
                "tramo_parciales": tramo,
                "orden_tramo": orden_tramo,
                "fecha_evento": fecha_evento,
                "evaluable_45d": evaluable,
                "reordeno_45d": reordeno_out,
                "dejo_de_pedir_45d": dejo_de_pedir,
            }
        )
    return filas


def resumir_retencion_45d(retencion: list[dict]) -> list[dict]:
    grupos: dict[tuple[int, int, str], list[dict]] = defaultdict(list)
    for r in retencion:
        grupos[(r["anio"], r["orden_tramo"], r["tramo_parciales"])].append(r)

    salida: list[dict] = []
    for (anio, orden_tramo, tramo), lista in sorted(grupos.items()):
        evals = [r for r in lista if r["evaluable_45d"]]
        aband = [r for r in evals if r["dejo_de_pedir_45d"]]
        salida.append(
            {
                "anio": anio,
                "orden_tramo": orden_tramo,
                "tramo_parciales": tramo,
                "pedidos": sum(r["pedidos_anio"] for r in lista),
                "entregas_parciales": sum(r["parciales_anio"] for r in lista),
                "clientes_totales": len(lista),
                "clientes_evaluables": len(evals),
                "clientes_abandonan": len(aband),
                "tasa_abandono_45d_pct": pct(len(aband), len(evals)),
            }
        )
    return salida


def calcular_mejora_continua(pedidos: list[dict], retencion: list[dict]) -> list[dict]:
    """Construye la comparativa Antes vs. Después por depósito + Total combinado."""
    nota = "Estimación solo sobre costo directo de re-despachos evitados (sin monetizar retención)"
    meta_dep = {
        "Montevideo": ("2025-07-01", "Ene–Jun 2025", "Jul 2025–Dic 2026"),
        "Canelones": ("2026-08-01", "Abr–Jul 2026", "Ago–Dic 2026"),
    }

    filas_dep: list[dict] = []
    for dep in ("Montevideo", "Canelones"):
        fecha_est, per_ant, per_des = meta_dep[dep]
        ant = [p for p in pedidos if p["deposito"] == dep and p["etapa_lean"] == "Antes del estándar"]
        des = [p for p in pedidos if p["deposito"] == dep and p["etapa_lean"] == "Después del estándar"]

        n_ant, n_des = len(ant), len(des)
        otif_ant = sum(1 for p in ant if p["es_otif"])
        otif_des = sum(1 for p in des if p["es_otif"])
        parc_ant = sum(1 for p in ant if p["es_parcial"])
        parc_des = sum(1 for p in des if p["es_parcial"])
        p15_ant = sum(1 for p in ant if p["post_15"])
        p15_des = sum(1 for p in des if p["post_15"])
        fr_ant = sum(1 for p in ant if p["post_15_fuera_regla"])
        fr_des = sum(1 for p in des if p["post_15_fuera_regla"])
        c_ant = r2(sum((p["costo_redespacho"] for p in ant), Decimal("0.00")))
        c_des = r2(sum((p["costo_redespacho"] for p in des), Decimal("0.00")))

        t_otif_ant = safe_div(otif_ant, n_ant)
        t_otif_des = safe_div(otif_des, n_des)
        t_parc_ant = safe_div(parc_ant, n_ant)
        t_parc_des = safe_div(parc_des, n_des)
        cm_parc_ant = safe_div(c_ant, parc_ant)
        parciales_evitados = (t_parc_ant - t_parc_des) * Decimal(n_des)
        ahorro_est = parciales_evitados * cm_parc_ant

        ret_dep = [r for r in retencion if r["deposito_principal"] == dep and r["evaluable_45d"]]
        r0 = [r for r in ret_dep if r["tramo_parciales"] == "0 parciales"]
        r2p = [r for r in ret_dep if r["tramo_parciales"] == "2 o más parciales"]
        ab0 = sum(1 for r in r0 if r["dejo_de_pedir_45d"])
        ab2 = sum(1 for r in r2p if r["dejo_de_pedir_45d"])

        filas_dep.append(
            {
                "deposito": dep,
                "fecha_estandar": fecha_est,
                "periodo_antes": per_ant,
                "periodo_despues": per_des,
                "pedidos_antes": n_ant,
                "pedidos_despues": n_des,
                "otif_antes_pct": r2(t_otif_ant * Decimal("100")),
                "otif_despues_pct": r2(t_otif_des * Decimal("100")),
                "mejora_otif_pp": r2((t_otif_des - t_otif_ant) * Decimal("100")),
                "parciales_antes": parc_ant,
                "parciales_despues": parc_des,
                "parciales_antes_pct": r2(t_parc_ant * Decimal("100")),
                "parciales_despues_pct": r2(t_parc_des * Decimal("100")),
                "reduccion_parciales_pp": r2((t_parc_ant - t_parc_des) * Decimal("100")),
                "post_15_fuera_regla_antes_pct": pct(fr_ant, p15_ant),
                "post_15_fuera_regla_despues_pct": pct(fr_des, p15_des),
                "costo_redespacho_antes": c_ant,
                "costo_redespacho_despues": c_des,
                "costo_redespacho_por_pedido_antes": r2(safe_div(c_ant, n_ant)),
                "costo_redespacho_por_pedido_despues": r2(safe_div(c_des, n_des)),
                "costo_medio_redespacho_parcial_antes": r2(cm_parc_ant),
                "parciales_evitados_estimados": r2(parciales_evitados),
                "ahorro_estimado_redespacho": r2(ahorro_est),
                "clientes_eval_0_parciales": len(r0),
                "abandono_45d_0_parciales_pct": pct(ab0, len(r0)),
                "clientes_eval_2plus_parciales": len(r2p),
                "abandono_45d_2plus_parciales_pct": pct(ab2, len(r2p)),
                "nota_estimacion": nota,
            }
        )

    # Total combinado (suma ahorros estimados por depósito sin distorsionar mix)
    ant_tot = [p for p in pedidos if p["etapa_lean"] == "Antes del estándar"]
    des_tot = [p for p in pedidos if p["etapa_lean"] == "Después del estándar"]
    n_ant_t, n_des_t = len(ant_tot), len(des_tot)
    t_otif_ant_t = safe_div(sum(1 for p in ant_tot if p["es_otif"]), n_ant_t)
    t_otif_des_t = safe_div(sum(1 for p in des_tot if p["es_otif"]), n_des_t)
    parc_ant_t = sum(1 for p in ant_tot if p["es_parcial"])
    parc_des_t = sum(1 for p in des_tot if p["es_parcial"])
    t_parc_ant_t = safe_div(parc_ant_t, n_ant_t)
    t_parc_des_t = safe_div(parc_des_t, n_des_t)
    c_ant_t = r2(sum((f["costo_redespacho_antes"] for f in filas_dep), Decimal("0.00")))
    c_des_t = r2(sum((f["costo_redespacho_despues"] for f in filas_dep), Decimal("0.00")))

    ret_eval = [r for r in retencion if r["evaluable_45d"]]
    r0_t = [r for r in ret_eval if r["tramo_parciales"] == "0 parciales"]
    r2_t = [r for r in ret_eval if r["tramo_parciales"] == "2 o más parciales"]
    ab0_t = sum(1 for r in r0_t if r["dejo_de_pedir_45d"])
    ab2_t = sum(1 for r in r2_t if r["dejo_de_pedir_45d"])

    filas_dep.append(
        {
            "deposito": "Total ambos depósitos",
            "fecha_estandar": "2025-07-01 / 2026-08-01",
            "periodo_antes": "Antes del estándar",
            "periodo_despues": "Después del estándar",
            "pedidos_antes": n_ant_t,
            "pedidos_despues": n_des_t,
            "otif_antes_pct": r2(t_otif_ant_t * Decimal("100")),
            "otif_despues_pct": r2(t_otif_des_t * Decimal("100")),
            "mejora_otif_pp": r2((t_otif_des_t - t_otif_ant_t) * Decimal("100")),
            "parciales_antes": parc_ant_t,
            "parciales_despues": parc_des_t,
            "parciales_antes_pct": r2(t_parc_ant_t * Decimal("100")),
            "parciales_despues_pct": r2(t_parc_des_t * Decimal("100")),
            "reduccion_parciales_pp": r2((t_parc_ant_t - t_parc_des_t) * Decimal("100")),
            "post_15_fuera_regla_antes_pct": pct(
                sum(1 for p in ant_tot if p["post_15_fuera_regla"]),
                sum(1 for p in ant_tot if p["post_15"]),
            ),
            "post_15_fuera_regla_despues_pct": pct(
                sum(1 for p in des_tot if p["post_15_fuera_regla"]),
                sum(1 for p in des_tot if p["post_15"]),
            ),
            "costo_redespacho_antes": c_ant_t,
            "costo_redespacho_despues": c_des_t,
            "costo_redespacho_por_pedido_antes": r2(safe_div(c_ant_t, n_ant_t)),
            "costo_redespacho_por_pedido_despues": r2(safe_div(c_des_t, n_des_t)),
            "costo_medio_redespacho_parcial_antes": r2(safe_div(c_ant_t, parc_ant_t)),
            "parciales_evitados_estimados": r2(sum((f["parciales_evitados_estimados"] for f in filas_dep), Decimal("0.00"))),
            "ahorro_estimado_redespacho": r2(sum((f["ahorro_estimado_redespacho"] for f in filas_dep), Decimal("0.00"))),
            "clientes_eval_0_parciales": len(r0_t),
            "abandono_45d_0_parciales_pct": pct(ab0_t, len(r0_t)),
            "clientes_eval_2plus_parciales": len(r2_t),
            "abandono_45d_2plus_parciales_pct": pct(ab2_t, len(r2_t)),
            "nota_estimacion": nota,
        }
    )
    return filas_dep


def leer_totales_excel_anio1(ruta_excel: Path) -> dict:
    """Lee directamente Distribuidora_HornoSur_2025.xlsx (hojas Pedidos y Despachos)."""
    wb = openpyxl.load_workbook(ruta_excel, data_only=False)

    ws_ped = wb["Pedidos"]
    h_ped = [c.value for c in ws_ped[1]]
    filas_ped = list(ws_ped.iter_rows(min_row=2, values_only=True))

    ws_desp = wb["Despachos"]
    h_desp = [c.value for c in ws_desp[1]]
    filas_desp = list(ws_desp.iter_rows(min_row=2, values_only=True))

    def suma_desp(col: str) -> Decimal:
        idx = h_desp.index(col)
        return r2(sum((r2(Decimal(str(r[idx]))) for r in filas_desp), Decimal("0.00")))

    idx_mes = h_desp.index("mes")
    idx_venta = h_desp.index("venta")
    idx_queda = h_desp.index("queda")
    idx_otif = h_desp.index("es_otif")
    idx_parc = h_desp.index("es_parcial")
    idx_fuera = h_desp.index("post_15_fuera_de_regla")

    por_mes: dict[str, dict] = defaultdict(
        lambda: {"pedidos": 0, "venta": Decimal("0.00"), "queda": Decimal("0.00")}
    )
    for r in filas_desp:
        m = str(r[idx_mes])
        por_mes[m]["pedidos"] += 1
        por_mes[m]["venta"] = r2(por_mes[m]["venta"] + r2(Decimal(str(r[idx_venta]))))
        por_mes[m]["queda"] = r2(por_mes[m]["queda"] + r2(Decimal(str(r[idx_queda]))))

    idx_v_ped = h_ped.index("venta")
    idx_c_ped = h_ped.index("costo")
    venta_hoja_ped = r2(sum((r2(Decimal(str(r[idx_v_ped]))) for r in filas_ped), Decimal("0.00")))
    costo_hoja_ped = r2(sum((r2(Decimal(str(r[idx_c_ped]))) for r in filas_ped), Decimal("0.00")))

    return {
        "lineas": len(filas_ped),
        "venta_hoja_pedidos": venta_hoja_ped,
        "costo_hoja_pedidos": costo_hoja_ped,
        "pedidos": len(filas_desp),
        "venta": suma_desp("venta"),
        "costo": suma_desp("costo"),
        "margen_comercial": suma_desp("margen_comercial"),
        "flete_base": suma_desp("flete_base"),
        "costo_redespacho": suma_desp("costo_redespacho"),
        "queda": suma_desp("queda"),
        "otif": sum(1 for r in filas_desp if r[idx_otif] == "SI"),
        "entregas_parciales": sum(1 for r in filas_desp if r[idx_parc] == "SI"),
        "post_15_fuera_regla": sum(1 for r in filas_desp if r[idx_fuera] == "SI"),
        "por_mes": dict(por_mes),
    }


def generar_tablas_resultados(datos: dict, conciliacion: dict, errores_integridad: list[str]) -> dict[str, tuple[list[str], list[dict]]]:
    """Construye los 6 conjuntos tabulares limpios correspondientes a 02..07_*.sql."""
    pedidos = datos["pedidos"]
    lineas = datos["lineas_venta"]
    notas_credito = datos["notas_credito"]
    precios = datos["precios_vigentes"]
    descartes = datos["descartes"]

    # 02_controlar.csv
    cols_02 = ["seccion", "control", "valor_sql", "valor_referencia", "diferencia", "estado"]
    filas_02: list[dict] = []
    etiquetas_conc = [
        ("venta", "Venta 2025 ($ UYU)"),
        ("costo", "Costo 2025 ($ UYU)"),
        ("margen_comercial", "Margen comercial 2025 ($ UYU)"),
        ("flete_base", "Flete base 2025 ($ UYU)"),
        ("costo_redespacho", "Costo de re-despacho 2025 ($ UYU)"),
        ("queda", "Queda 2025 ($ UYU)"),
        ("pedidos", "Pedidos 2025"),
        ("lineas", "Líneas de detalle 2025"),
        ("otif", "Pedidos OTIF 2025"),
        ("entregas_parciales", "Entregas parciales 2025"),
        ("post_15_fuera_regla", "Pedidos post-15:00 fuera de regla 2025"),
    ]
    for clave, etiq in etiquetas_conc:
        it = conciliacion[clave]
        es_ent = isinstance(it["sql"], int)
        filas_02.append(
            {
                "seccion": "Conciliación Año 1 (Excel vs SQL)",
                "control": etiq,
                "valor_sql": it["sql"],
                "valor_referencia": it["excel"],
                "diferencia": int(it["diferencia"]) if es_ent else it["diferencia"],
                "estado": "OK" if it["diferencia"] == Decimal("0.00") else "FALLA",
            }
        )
    filas_02.append(
        {
            "seccion": "Integridad global (24 meses)",
            "control": "Errores de integridad y conservación",
            "valor_sql": len(errores_integridad),
            "valor_referencia": 0,
            "diferencia": len(errores_integridad),
            "estado": "OK" if not errores_integridad else "FALLA",
        }
    )

    # 03_resumen_y_crecimiento.csv
    cols_03 = [
        "periodo",
        "depositos",
        "vendedores",
        "clientes_activos",
        "pedidos",
        "lineas_venta",
        "remitos",
        "notas_credito",
        "venta",
        "costo",
        "margen_comercial",
        "margen_comercial_pct",
        "flete_base",
        "costo_redespacho",
        "queda",
        "queda_pct",
        "entregas_parciales",
        "parciales_pct",
        "pedidos_otif",
        "otif_pct",
        "post_15_fuera_regla",
        "pedidos_con_queda_negativa",
    ]
    filas_03: list[dict] = []
    for etiqueta, filtro_anio in [("2025", 2025), ("2026", 2026), ("Total 24 meses (2025-2026)", None)]:
        sub_p = [p for p in pedidos if filtro_anio is None or p["anio"] == filtro_anio]
        sub_l = [l for l in lineas if filtro_anio is None or l["anio"] == filtro_anio]
        sub_nc = [nc for nc in notas_credito if filtro_anio is None or nc["fecha_nc"].year == filtro_anio]
        n_p = len(sub_p)
        v_tot = r2(sum((p["venta"] for p in sub_p), Decimal("0.00")))
        c_tot = r2(sum((p["costo"] for p in sub_p), Decimal("0.00")))
        m_tot = r2(sum((p["margen_comercial"] for p in sub_p), Decimal("0.00")))
        fb_tot = r2(sum((p["flete_base"] for p in sub_p), Decimal("0.00")))
        cr_tot = r2(sum((p["costo_redespacho"] for p in sub_p), Decimal("0.00")))
        q_tot = r2(sum((p["queda"] for p in sub_p), Decimal("0.00")))
        n_parc = sum(1 for p in sub_p if p["es_parcial"])
        n_otif = sum(1 for p in sub_p if p["es_otif"])
        filas_03.append(
            {
                "periodo": etiqueta,
                "depositos": len({p["deposito"] for p in sub_p}),
                "vendedores": len({p["vendedor"] for p in sub_p}),
                "clientes_activos": len({p["cod_cliente"] for p in sub_p}),
                "pedidos": n_p,
                "lineas_venta": len(sub_l),
                "remitos": sum(p["remitos"] for p in sub_p),
                "notas_credito": len(sub_nc),
                "venta": v_tot,
                "costo": c_tot,
                "margen_comercial": m_tot,
                "margen_comercial_pct": pct(m_tot, v_tot),
                "flete_base": fb_tot,
                "costo_redespacho": cr_tot,
                "queda": q_tot,
                "queda_pct": pct(q_tot, v_tot),
                "entregas_parciales": n_parc,
                "parciales_pct": pct(n_parc, n_p),
                "pedidos_otif": n_otif,
                "otif_pct": pct(n_otif, n_p),
                "post_15_fuera_regla": sum(1 for p in sub_p if p["post_15_fuera_regla"]),
                "pedidos_con_queda_negativa": sum(1 for p in sub_p if p["queda"] < Decimal("0.00")),
            }
        )

    # 04_expedicion_y_otif.csv
    cols_04 = [
        "vista",
        "deposito",
        "etapa_lean",
        "categoria",
        "pedidos",
        "entregas_parciales",
        "parciales_pct",
        "pedidos_otif",
        "otif_pct",
        "costo_redespacho",
        "costo_redespacho_por_pedido",
        "queda",
    ]
    filas_04: list[dict] = []

    def cat_franja(p: dict) -> tuple[int, str]:
        if not p["post_15"]:
            return 1, "Antes de las 15:00 (24 h)"
        if p["post_15_fuera_regla"]:
            return 2, "Post-15:00 fuera de regla (24 h)"
        return 3, "Post-15:00 en regla (48 h)"

    grupos_franja: dict[tuple[str, str, int, str], list[dict]] = defaultdict(list)
    for p in pedidos:
        ord_c, cat = cat_franja(p)
        grupos_franja[(p["deposito"], p["etapa_lean"], ord_c, cat)].append(p)

    for (dep, etapa, _ord, cat), lista in sorted(
        grupos_franja.items(), key=lambda kv: (kv[0][0] != "Montevideo", kv[0][1], kv[0][2])
    ):
        n = len(lista)
        n_parc = sum(1 for p in lista if p["es_parcial"])
        n_otif = sum(1 for p in lista if p["es_otif"])
        c_red = r2(sum((p["costo_redespacho"] for p in lista), Decimal("0.00")))
        q_tot = r2(sum((p["queda"] for p in lista), Decimal("0.00")))
        filas_04.append(
            {
                "vista": "Franja 15:00 y regla",
                "deposito": dep,
                "etapa_lean": etapa,
                "categoria": cat,
                "pedidos": n,
                "entregas_parciales": n_parc,
                "parciales_pct": pct(n_parc, n),
                "pedidos_otif": n_otif,
                "otif_pct": pct(n_otif, n),
                "costo_redespacho": c_red,
                "costo_redespacho_por_pedido": r2(safe_div(c_red, n)),
                "queda": q_tot,
            }
        )

    orden_motivo = {
        "Pedido post-15:00 sin stock armado": 1,
        "Error de armado en depósito": 2,
        "Faltante de proveedor": 3,
    }
    tot_parc_dep_etapa = Counter((p["deposito"], p["etapa_lean"]) for p in pedidos if p["es_parcial"])
    grupos_mot: dict[tuple[str, str, int, str], list[dict]] = defaultdict(list)
    for p in pedidos:
        if p["es_parcial"]:
            mot = p["motivo_parcial"]
            grupos_mot[(p["deposito"], p["etapa_lean"], orden_motivo.get(mot, 9), mot)].append(p)

    for (dep, etapa, _ord, mot), lista in sorted(
        grupos_mot.items(), key=lambda kv: (kv[0][0] != "Montevideo", kv[0][1], kv[0][2])
    ):
        n = len(lista)
        c_red = r2(sum((p["costo_redespacho"] for p in lista), Decimal("0.00")))
        q_tot = r2(sum((p["queda"] for p in lista), Decimal("0.00")))
        filas_04.append(
            {
                "vista": "Motivo de entrega parcial",
                "deposito": dep,
                "etapa_lean": etapa,
                "categoria": mot,
                "pedidos": n,
                "entregas_parciales": n,
                "parciales_pct": pct(n, tot_parc_dep_etapa[(dep, etapa)]),
                "pedidos_otif": 0,
                "otif_pct": Decimal("0.00"),
                "costo_redespacho": c_red,
                "costo_redespacho_por_pedido": r2(safe_div(c_red, n)),
                "queda": q_tot,
            }
        )

    # 05_comercial_y_retencion.csv
    cols_05 = [
        "vista",
        "anio",
        "deposito",
        "segmento",
        "pedidos",
        "clientes_evaluables",
        "clientes_abandonan",
        "venta",
        "margen_comercial",
        "margen_comercial_pct",
        "costo_redespacho",
        "queda",
        "queda_pct",
        "pedidos_post_15",
        "post_15_fuera_regla",
        "post_15_fuera_regla_pct",
        "entregas_parciales",
        "otif_pct",
        "tasa_abandono_45d_pct",
    ]
    filas_05: list[dict] = []
    grupos_vend: dict[tuple[int, str, str], list[dict]] = defaultdict(list)
    for p in pedidos:
        grupos_vend[(p["anio"], p["deposito"], p["vendedor"])].append(p)

    vend_rows = []
    for (anio, dep, vend), lista in grupos_vend.items():
        n = len(lista)
        v_tot = r2(sum((p["venta"] for p in lista), Decimal("0.00")))
        m_tot = r2(sum((p["margen_comercial"] for p in lista), Decimal("0.00")))
        c_red = r2(sum((p["costo_redespacho"] for p in lista), Decimal("0.00")))
        q_tot = r2(sum((p["queda"] for p in lista), Decimal("0.00")))
        p15 = sum(1 for p in lista if p["post_15"])
        fr = sum(1 for p in lista if p["post_15_fuera_regla"])
        n_parc = sum(1 for p in lista if p["es_parcial"])
        n_otif = sum(1 for p in lista if p["es_otif"])
        vend_rows.append(
            {
                "vista": "Desempeño vendedor",
                "anio": anio,
                "deposito": dep,
                "segmento": vend,
                "pedidos": n,
                "clientes_evaluables": len({p["cod_cliente"] for p in lista}),
                "clientes_abandonan": 0,
                "venta": v_tot,
                "margen_comercial": m_tot,
                "margen_comercial_pct": pct(m_tot, v_tot),
                "costo_redespacho": c_red,
                "queda": q_tot,
                "queda_pct": pct(q_tot, v_tot),
                "pedidos_post_15": p15,
                "post_15_fuera_regla": fr,
                "post_15_fuera_regla_pct": pct(fr, p15),
                "entregas_parciales": n_parc,
                "otif_pct": pct(n_otif, n),
                "tasa_abandono_45d_pct": Decimal("0.00"),
            }
        )
    vend_rows.sort(key=lambda r: (r["anio"], r["deposito"] != "Montevideo", -r["venta"], r["segmento"]))
    filas_05.extend(vend_rows)

    for r in resumir_retencion_45d(datos["retencion_clientes"]):
        filas_05.append(
            {
                "vista": "Retención clientes 45d",
                "anio": r["anio"],
                "deposito": "Todos",
                "segmento": r["tramo_parciales"],
                "pedidos": r["pedidos"],
                "clientes_evaluables": r["clientes_evaluables"],
                "clientes_abandonan": r["clientes_abandonan"],
                "venta": Decimal("0.00"),
                "margen_comercial": Decimal("0.00"),
                "margen_comercial_pct": Decimal("0.00"),
                "costo_redespacho": Decimal("0.00"),
                "queda": Decimal("0.00"),
                "queda_pct": Decimal("0.00"),
                "pedidos_post_15": 0,
                "post_15_fuera_regla": 0,
                "post_15_fuera_regla_pct": Decimal("0.00"),
                "entregas_parciales": r["entregas_parciales"],
                "otif_pct": Decimal("0.00"),
                "tasa_abandono_45d_pct": r["tasa_abandono_45d_pct"],
            }
        )

    # 06_por_que_se_rompio_el_excel.csv
    cols_06 = [
        "bloque",
        "detalle",
        "filas_crudas",
        "filas_limpias",
        "filas_descartadas",
        "descartes_prueba",
        "descartes_duplicado",
        "tasa_descarte_pct",
        "depositos",
        "clientes_activos",
        "lineas_venta",
        "lineas_promedio_mes",
        "remitos",
        "notas_credito",
        "listas_precios",
    ]
    filas_06: list[dict] = []
    for anio in (2025, 2026):
        sub_p = [p for p in pedidos if p["anio"] == anio]
        sub_l = [l for l in lineas if l["anio"] == anio]
        sub_nc = [nc for nc in notas_credito if nc["fecha_nc"].year == anio]
        vigs = {pr["vigencia_desde"] for pr in precios if pr["vigencia_desde"].year == anio}
        filas_06.append(
            {
                "bloque": "Escala operativa",
                "detalle": str(anio),
                "filas_crudas": len(sub_p),
                "filas_limpias": len(sub_p),
                "filas_descartadas": 0,
                "descartes_prueba": 0,
                "descartes_duplicado": 0,
                "tasa_descarte_pct": Decimal("0.00"),
                "depositos": len({p["deposito"] for p in sub_p}),
                "clientes_activos": len({p["cod_cliente"] for p in sub_p}),
                "lineas_venta": len(sub_l),
                "lineas_promedio_mes": r2(safe_div(len(sub_l), 12)),
                "remitos": sum(p["remitos"] for p in sub_p),
                "notas_credito": len(sub_nc),
                "listas_precios": len(vigs),
            }
        )

    tablas_audit = [
        ("crudo_productos", len(datos["productos"])),
        ("crudo_precios_mensuales", len(datos["precios_vigentes"])),
        ("crudo_clientes", len(datos["clientes"])),
        ("crudo_costos_despacho", len(datos["costos_despacho"])),
        ("crudo_pedidos", len(datos["lineas_venta"])),
        ("crudo_remitos", len(datos["remitos"])),
        ("crudo_notas_credito", len(datos["notas_credito"])),
    ]
    for nombre_tab, limpias_n in tablas_audit:
        crudas_n = datos["conteo_crudos"][nombre_tab]
        desc_tab = [d for d in descartes if d["tabla_origen"] == nombre_tab]
        desc_prueba = sum(1 for d in desc_tab if d["motivo_descarte"] == "registro_prueba")
        desc_dup = sum(1 for d in desc_tab if d["motivo_descarte"] == "duplicado_exacto")
        filas_06.append(
            {
                "bloque": "Auditoría crudos y descartes",
                "detalle": nombre_tab,
                "filas_crudas": crudas_n,
                "filas_limpias": limpias_n,
                "filas_descartadas": len(desc_tab),
                "descartes_prueba": desc_prueba,
                "descartes_duplicado": desc_dup,
                "tasa_descarte_pct": pct(len(desc_tab), crudas_n),
                "depositos": 0,
                "clientes_activos": 0,
                "lineas_venta": 0,
                "lineas_promedio_mes": Decimal("0.00"),
                "remitos": 0,
                "notas_credito": 0,
                "listas_precios": 0,
            }
        )

    # 07_mejora_continua_antes_y_despues.csv
    cols_07 = [
        "deposito",
        "fecha_estandar",
        "periodo_antes",
        "periodo_despues",
        "pedidos_antes",
        "pedidos_despues",
        "otif_antes_pct",
        "otif_despues_pct",
        "mejora_otif_pp",
        "parciales_antes",
        "parciales_despues",
        "parciales_antes_pct",
        "parciales_despues_pct",
        "reduccion_parciales_pp",
        "post_15_fuera_regla_antes_pct",
        "post_15_fuera_regla_despues_pct",
        "costo_redespacho_antes",
        "costo_redespacho_despues",
        "costo_redespacho_por_pedido_antes",
        "costo_redespacho_por_pedido_despues",
        "costo_medio_redespacho_parcial_antes",
        "parciales_evitados_estimados",
        "ahorro_estimado_redespacho",
        "clientes_eval_0_parciales",
        "abandono_45d_0_parciales_pct",
        "clientes_eval_2plus_parciales",
        "abandono_45d_2plus_parciales_pct",
        "nota_estimacion",
    ]
    filas_07 = datos["mejora_continua"]

    return {
        "02_controlar.csv": (cols_02, filas_02),
        "03_resumen_y_crecimiento.csv": (cols_03, filas_03),
        "04_expedicion_y_otif.csv": (cols_04, filas_04),
        "05_comercial_y_retencion.csv": (cols_05, filas_05),
        "06_por_que_se_rompio_el_excel.csv": (cols_06, filas_06),
        "07_mejora_continua_antes_y_despues.csv": (cols_07, filas_07),
    }


def ejecutar_controles(escribir_resultados: bool = False, raiz: Path | None = None) -> dict:
    """Recalcula el modelo SQL con Decimal, concilia Excel Año 1 == SQL Año 1 y exporta resultados."""
    base = raiz or RAIZ_POR_DEFECTO
    ruta_excel = base / "01-planilla" / "Distribuidora_HornoSur_2025.xlsx"
    dir_resultados = base / "03-salto-a-sql" / "resultados"

    datos = construir_modelo_limpio(base)
    excel_y1 = leer_totales_excel_anio1(ruta_excel)

    errores: list[str] = []

    # 1. Conservación exacta de filas en los 7 crudos
    esperado_limpias = {
        "crudo_productos": len(datos["productos"]),
        "crudo_precios_mensuales": len(datos["precios_vigentes"]),
        "crudo_clientes": len(datos["clientes"]),
        "crudo_costos_despacho": len(datos["costos_despacho"]),
        "crudo_pedidos": len(datos["lineas_venta"]),
        "crudo_remitos": len(datos["remitos"]),
        "crudo_notas_credito": len(datos["notas_credito"]),
    }
    for tab, n_limp in esperado_limpias.items():
        n_desc = sum(1 for d in datos["descartes"] if d["tabla_origen"] == tab)
        n_raw = datos["conteo_crudos"][tab]
        if n_limp + n_desc != n_raw:
            errores.append(f"Conservación rota en {tab}: {n_limp} + {n_desc} != {n_raw}")

    # 2. Integridad de fechas (0 domingos), referencias y cuentas
    ped_ids = {p["nro_pedido"] for p in datos["pedidos"]}
    lin_keys = {(l["nro_pedido"], l["cod_producto"]) for l in datos["lineas_venta"]}

    for p in datos["pedidos"]:
        if p["fecha_pedido"].weekday() == 6 or p["fecha_prometida"].weekday() == 6 or p["fecha_entrega_final"].weekday() == 6:
            errores.append(f"Fecha en domingo en pedido {p['nro_pedido']}")
        if r2(p["venta"] - p["costo"]) != p["margen_comercial"]:
            errores.append(f"Identidad margen rota en {p['nro_pedido']}")
        if r2(p["margen_comercial"] - p["flete_base"] - p["costo_redespacho"]) != p["queda"]:
            errores.append(f"Identidad Queda rota en {p['nro_pedido']}")

    for r in datos["remitos"]:
        if r["nro_pedido"] not in ped_ids:
            errores.append(f"Remito huérfano: {r['id_remito']}")
        if r["fecha_despacho"].weekday() == 6 or r["fecha_entrega"].weekday() == 6:
            errores.append(f"Fecha en domingo en remito {r['id_remito']}")

    for nc in datos["notas_credito"]:
        if nc["fecha_nc"].year != 2026:
            errores.append(f"Nota de crédito fuera de 2026: {nc['nro_nc']}")
        if nc["fecha_nc"].weekday() == 6:
            errores.append(f"Nota de crédito en domingo: {nc['nro_nc']}")
        if (nc["nro_pedido"], nc["cod_producto"]) not in lin_keys:
            errores.append(f"Nota de crédito sin línea: {nc['nro_nc']}")

    # 3. Inmutabilidad de retención 45d Año 1 (solo 2025 vs 2025+2026)
    peds_2025 = [p for p in datos["pedidos"] if p["anio"] == 2025]
    ret_25_solo = calcular_retencion_45d(peds_2025, datos["clientes"])
    ret_25_desde_24m = [r for r in datos["retencion_clientes"] if r["anio"] == 2025]
    if ret_25_solo != ret_25_desde_24m:
        errores.append("Retención 45d de 2025 cambió al incorporar 2026")

    # 4. Conciliación exacta Año 1 (Excel vs SQL)
    lineas_2025 = [l for l in datos["lineas_venta"] if l["anio"] == 2025]
    sql_y1 = {
        "lineas": len(lineas_2025),
        "pedidos": len(peds_2025),
        "venta": r2(sum((p["venta"] for p in peds_2025), Decimal("0.00"))),
        "costo": r2(sum((p["costo"] for p in peds_2025), Decimal("0.00"))),
        "margen_comercial": r2(sum((p["margen_comercial"] for p in peds_2025), Decimal("0.00"))),
        "flete_base": r2(sum((p["flete_base"] for p in peds_2025), Decimal("0.00"))),
        "costo_redespacho": r2(sum((p["costo_redespacho"] for p in peds_2025), Decimal("0.00"))),
        "queda": r2(sum((p["queda"] for p in peds_2025), Decimal("0.00"))),
        "otif": sum(1 for p in peds_2025 if p["es_otif"]),
        "entregas_parciales": sum(1 for p in peds_2025 if p["es_parcial"]),
        "post_15_fuera_regla": sum(1 for p in peds_2025 if p["post_15_fuera_regla"]),
    }

    conciliacion: dict[str, dict] = {}
    for metrica, val_sql in sql_y1.items():
        val_xl = excel_y1[metrica]
        dif = r2(Decimal(val_sql) - Decimal(val_xl))
        conciliacion[metrica] = {
            "excel": val_xl,
            "sql": val_sql,
            "diferencia": dif,
        }
        if dif != Decimal("0.00"):
            errores.append(f"Desajuste Año 1 en {metrica}: Excel={val_xl} vs SQL={val_sql} (dif={dif})")

    # Conciliación adicional hoja Pedidos del Excel vs SQL
    if excel_y1["venta_hoja_pedidos"] != sql_y1["venta"] or excel_y1["costo_hoja_pedidos"] != sql_y1["costo"]:
        errores.append("Desajuste entre hoja Pedidos del Excel y totales SQL 2025")

    # Conciliación mensual 2025
    sql_por_mes: dict[str, dict] = defaultdict(
        lambda: {"pedidos": 0, "venta": Decimal("0.00"), "queda": Decimal("0.00")}
    )
    for p in peds_2025:
        m = p["mes"]
        sql_por_mes[m]["pedidos"] += 1
        sql_por_mes[m]["venta"] = r2(sql_por_mes[m]["venta"] + p["venta"])
        sql_por_mes[m]["queda"] = r2(sql_por_mes[m]["queda"] + p["queda"])

    conciliacion_mensual: list[dict] = []
    for mes_i in range(1, 13):
        m = f"2025-{mes_i:02d}"
        xl_m = excel_y1["por_mes"].get(m, {"pedidos": 0, "venta": Decimal("0.00"), "queda": Decimal("0.00")})
        sq_m = sql_por_mes.get(m, {"pedidos": 0, "venta": Decimal("0.00"), "queda": Decimal("0.00")})
        dif_p = sq_m["pedidos"] - xl_m["pedidos"]
        dif_v = r2(sq_m["venta"] - xl_m["venta"])
        dif_q = r2(sq_m["queda"] - xl_m["queda"])
        conciliacion_mensual.append(
            {
                "mes": m,
                "pedidos_excel": xl_m["pedidos"],
                "pedidos_sql": sq_m["pedidos"],
                "diferencia_pedidos": dif_p,
                "venta_excel": xl_m["venta"],
                "venta_sql": sq_m["venta"],
                "diferencia_venta": dif_v,
                "queda_excel": xl_m["queda"],
                "queda_sql": sq_m["queda"],
                "diferencia_queda": dif_q,
            }
        )
        if dif_p != 0 or dif_v != Decimal("0.00") or dif_q != Decimal("0.00"):
            errores.append(f"Desajuste mensual en {m}: dif_pedidos={dif_p}, dif_venta={dif_v}, dif_queda={dif_q}")

    tablas_resultados = generar_tablas_resultados(datos, conciliacion, errores)
    archivos_escritos: list[str] = []
    if escribir_resultados:
        for nombre_csv, (cols, filas) in tablas_resultados.items():
            ruta_out = dir_resultados / nombre_csv
            escribir_csv_limpio(ruta_out, cols, filas)
            archivos_escritos.append(str(ruta_out))

    return {
        "ok": len(errores) == 0,
        "errores": errores,
        "conciliacion_anio1": conciliacion,
        "conciliacion_mensual_2025": conciliacion_mensual,
        "descartes_total": len(datos["descartes"]),
        "archivos_escritos": archivos_escritos,
        "resumen_mejora_continua": datos["mejora_continua"],
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Verifica la conciliación exacta Excel Año 1 == SQL Año 1 y genera resultados/02..07_*.csv"
    )
    parser.add_argument(
        "--escribir",
        action="store_true",
        help="Exporta los 6 archivos CSV limpios en 03-salto-a-sql/resultados/",
    )
    args = parser.parse_args(argv)

    res = ejecutar_controles(escribir_resultados=args.escribir)
    c = res["conciliacion_anio1"]
    print(
        f"Año 1 (2025) Excel vs SQL -> "
        f"Pedidos={c['pedidos']['sql']} | "
        f"Venta=$ {c['venta']['sql']:.2f} | "
        f"Margen=$ {c['margen_comercial']['sql']:.2f} | "
        f"Flete=$ {c['flete_base']['sql']:.2f} | "
        f"Re-despacho=$ {c['costo_redespacho']['sql']:.2f} | "
        f"Queda=$ {c['queda']['sql']:.2f} | "
        f"OTIF={c['otif']['sql']} | "
        f"Parciales={c['entregas_parciales']['sql']}"
    )
    if args.escribir:
        print(f"Archivos CSV escritos: {len(res['archivos_escritos'])}")

    if not res["ok"]:
        for err in res["errores"]:
            print(f"ERROR: {err}", file=sys.stderr)
        return 1

    print("Todo coincide")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

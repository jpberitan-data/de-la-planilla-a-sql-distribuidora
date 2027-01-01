from __future__ import annotations

import csv
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import random

# ==============================================================================
# Catálogo maestro (16 productos B2B panadería y pizzería, UYU c/impuestos)
# Margen bruto entre 19% y 27% (rango de diseño: 18%–28%)
# ==============================================================================

CATALOGO_PRODUCTOS = [
    ("P01", "Harina 000 bolsa 25 kg", "Harinas", "Bolsa 25 kg", True, Decimal("1150.00"), Decimal("920.00"), 14),
    ("P02", "Harina 0000 bolsa 25 kg", "Harinas", "Bolsa 25 kg", True, Decimal("1280.00"), Decimal("1011.20"), 11),
    ("P03", "Aceite de girasol bidón 5 L", "Grasas y aceites", "Bidón 5 L", False, Decimal("980.00"), Decimal("784.00"), 8),
    ("P04", "Grasa bovina caja 10 kg", "Grasas y aceites", "Caja 10 kg", False, Decimal("1450.00"), Decimal("1145.50"), 7),
    ("P05", "Margarina hojaldre 10 kg", "Grasas y aceites", "Caja 10 kg", True, Decimal("1920.00"), Decimal("1478.40"), 9),
    ("P06", "Levadura fresca caja 5 kg", "Fermentos y aditivos", "Caja 5 kg", True, Decimal("1360.00"), Decimal("1033.60"), 10),
    ("P07", "Sal fina bolsa 25 kg", "Básicos", "Bolsa 25 kg", False, Decimal("620.00"), Decimal("496.00"), 6),
    ("P08", "Azúcar bolsa 25 kg", "Básicos", "Bolsa 25 kg", False, Decimal("1540.00"), Decimal("1247.40"), 7),
    ("P09", "Salsa de tomate lata 5 kg", "Pizzería", "Lata 5 kg", False, Decimal("890.00"), Decimal("685.30"), 8),
    ("P10", "Mozzarella barra 4 kg", "Lácteos y rellenos", "Barra 4 kg", True, Decimal("2240.00"), Decimal("1724.80"), 11),
    ("P11", "Mejorador panario 1 kg", "Fermentos y aditivos", "Paquete 1 kg", False, Decimal("480.00"), Decimal("350.40"), 5),
    ("P12", "Dulce de leche repostero 10 kg", "Lácteos y rellenos", "Balde 10 kg", False, Decimal("2150.00"), Decimal("1612.50"), 6),
    ("P13", "Cajas de pizza x100", "Envases", "Paquete x100", False, Decimal("1680.00"), Decimal("1226.40"), 6),
    ("P14", "Bolsas papel kraft x500", "Envases", "Paquete x500", False, Decimal("1120.00"), Decimal("828.80"), 6),
    ("P15", "Bandejas cartón x100", "Envases", "Paquete x100", False, Decimal("940.00"), Decimal("686.20"), 5),
    ("P16", "Film industrial rollo", "Envases", "Rollo", False, Decimal("1320.00"), Decimal("976.80"), 5),
]

TARIFAS_DESPACHO = [
    (
        "Montevideo",
        Decimal("420.00"),
        Decimal("150.00"),
        Decimal("570.00"),
        "1.º viaje $ 420; cada viaje extra suma $ 420 + $ 150 de re-armado",
    ),
    (
        "Área Metropolitana",
        Decimal("420.00"),
        Decimal("150.00"),
        Decimal("570.00"),
        "1.º viaje $ 420; cada viaje extra suma $ 420 + $ 150 de re-armado",
    ),
    (
        "Interior",
        Decimal("680.00"),
        Decimal("150.00"),
        Decimal("830.00"),
        "1.º viaje $ 680; cada viaje extra suma $ 680 + $ 150 de re-armado",
    ),
]

VENDEDORES_ANIO1 = ["Martín Sosa", "Lucía Ferreyra"]
VENDEDORES_ANIO2_MVD = ["Martín Sosa", "Lucía Ferreyra", "Diego Acosta"]
VENDEDORES_ANIO2_CAN = ["Sofía Méndez", "Nicolás Peralta"]

PREFIJOS_CLIENTE = [
    ("Panadería", "Panadería"),
    ("Confitería", "Panadería y Confitería"),
    ("Pizzería", "Pizzería"),
    ("Horno", "Panadería"),
    ("Panificadora", "Panadería"),
    ("Pizzería y Fainá", "Pizzería"),
    ("Bollería", "Panadería y Confitería"),
    ("La Espiga", "Panadería"),
    ("Masa Madre", "Panadería"),
    ("Trigo y Leña", "Pizzería"),
]

NOMBRES_BARRIOS = {
    "Montevideo": [
        "Pocitos", "Cordón", "Centro", "Buceo", "Malvín", "Prado", "Aguada",
        "La Blanqueada", "Tres Cruces", "Parque Batlle", "Punta Carretas",
        "Unión", "Sayago", "Paso Molino", "Carrasco Norte", "Palermo",
        "Parque Rodó", "Reducto", "Brazo Oriental", "Jacinto Vera",
        "Colón", "Cerro", "La Teja", "Belvedere", "Capurro", "Bella Vista",
        "Goes", "Villa Muñoz", "Atahualpa", "Aires Puros", "Maroñas",
        "Flor de Maroñas", "Punta Gorda", "Malvín Norte", "Peñarol",
        "Manga", "Piedras Blancas", "Cerrito", "Villa Española", "Ituzaingó",
        "La Comercial", "Larrañaga", "Mercado Modelo", "Bolívar", "Lezica",
        "Nuevo París", "Paso de la Arena", "Conciliación", "Casavalle",
        "Punta Rieles", "Barrio Sur", "Ciudad Vieja",
    ],
    "Área Metropolitana": [
        "Las Piedras", "La Paz", "Pando", "Ciudad de la Costa", "Solymar",
        "Lagomar", "Shangrilá", "El Pinar", "Atlántida", "Parque del Plata",
        "Progreso", "Barros Blancos", "Toledo", "Sauce", "Suárez",
        "Ciudad del Plata", "Delta del Tigre", "Playa Pascual", "Libertad",
        "Empalme Olmos", "Salinas", "Neptunia", "Pinamar", "Marindia",
        "Santa Lucía", "Canelones Centro", "San Ramón", "Tala", "Migues",
        "Montes", "San Bautista", "Cerrillos", "Aguas Corrientes", "Soca",
        "La Floresta", "Costa Azul",
    ],
    "Interior": [
        "Maldonado", "San Carlos", "Punta del Este", "Pan de Azúcar", "Piriápolis",
        "Minas", "San José de Mayo", "Ecilda Paullier", "Colonia del Sacramento",
        "Carmelo", "Nueva Helvecia", "Rosario", "Juan Lacaze", "Mercedes",
        "Dolores", "Fray Bentos", "Young", "Paysandú", "Salto", "Artigas",
        "Rivera", "Tacuarembó", "Paso de los Toros", "Melo", "Río Branco",
        "Treinta y Tres", "Rocha", "Chuy", "Castillos", "Lascano", "Florida",
        "Sarandí Grande", "Durazno", "Sarandí del Yí", "Trinidad",
    ],
}

COMPLEMENTOS = ["Del Sur", "Central", "Norte", "Estación", "Plaza", "Avenida", "Esquina", "Tradición"]

VARIANTES_ZONA = {
    "Montevideo": ["montevideo", "MONTEVIDEO", "Montevideo "],
    "Área Metropolitana": ["Area Metropolitana", "área metropolitana", "AREA METROPOLITANA "],
    "Interior": ["interior", "INTERIOR", "Interior "],
}

VARIANTES_DEPOSITO = {
    "Montevideo": ["montevideo", "MONTEVIDEO ", " Montevideo"],
    "Canelones": ["canelones", "CANELONES", "Canelones "],
}

VARIANTES_VENDEDOR = {
    "Martín Sosa": ["Martin Sosa", "martín sosa", "MARTÍN SOSA "],
    "Lucía Ferreyra": ["Lucia Ferreyra", "lucía ferreyra ", "LUCIA FERREYRA"],
    "Diego Acosta": ["diego acosta", "DIEGO ACOSTA", "Diego Acosta "],
    "Sofía Méndez": ["Sofia Mendez", "sofía méndez ", "SOFIA MENDEZ"],
    "Nicolás Peralta": ["Nicolas Peralta", "nicolás peralta", "NICOLAS PERALTA "],
}

VARIANTES_MOTIVO = {
    "Pedido post-15:00 sin stock armado": ["pedido post-15:00 sin stock armado", "Pedido post-15:00 sin stock armado "],
    "Error de armado en depósito": ["Error de armado en deposito", "error de armado en depósito"],
    "Faltante de proveedor": ["faltante de proveedor", "Faltante de proveedor "],
}


def r2(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def sumar_dias_habiles(fecha: date, n: int) -> date:
    """Suma n días hábiles (lunes a sábado; domingo cerrado)."""
    actual = fecha
    restantes = n
    while restantes > 0:
        actual += timedelta(days=1)
        if actual.weekday() != 6:
            restantes -= 1
    return actual


def ajustar_no_domingo(fecha: date) -> date:
    if fecha.weekday() == 6:
        return fecha + timedelta(days=1)
    return fecha


def fmt_fecha(d: date, estilo_dmy: bool = False) -> str:
    if estilo_dmy:
        return d.strftime("%d/%m/%Y")
    return d.strftime("%Y-%m-%d")


def fmt_decimal(val: Decimal, con_coma: bool = False) -> str:
    s = f"{r2(val):.2f}"
    return s.replace(".", ",") if con_coma else s


def generar_clientes(rng: random.Random) -> list[dict]:
    """Genera 220 clientes inventados: CLI-001..CLI-060 (Año 1) y CLI-061..CLI-220 (Año 2)."""
    clientes: list[dict] = []
    usados: set[str] = set()

    # Distribución de zonas:
    # Año 1 (60): 42 Montevideo, 14 Área Metropolitana, 4 Interior
    # Año 2 nuevos (160): 53 Montevideo, 56 Área Metropolitana, 51 Interior
    zonas_y1 = ["Montevideo"] * 42 + ["Área Metropolitana"] * 14 + ["Interior"] * 4
    zonas_y2 = ["Montevideo"] * 53 + ["Área Metropolitana"] * 56 + ["Interior"] * 51
    rng.shuffle(zonas_y1)
    rng.shuffle(zonas_y2)

    todas_zonas = zonas_y1 + zonas_y2
    for idx, zona in enumerate(todas_zonas, start=1):
        cod = f"CLI-{idx:03d}"
        barrios = NOMBRES_BARRIOS[zona]
        for intento in range(100):
            pref, rubro = rng.choice(PREFIJOS_CLIENTE)
            barrio = barrios[(idx * 7 + intento * 3) % len(barrios)]
            if intento == 0:
                nombre = f"{pref} {barrio}"
            else:
                comp = COMPLEMENTOS[(idx + intento) % len(COMPLEMENTOS)]
                nombre = f"{pref} {barrio} {comp}"
            if nombre not in usados:
                usados.add(nombre)
                break

        if idx <= 60:
            # Alta previa o inicio 2025
            dias_antes = rng.randint(1, 180)
            fecha_alta = ajustar_no_domingo(date(2025, 1, 10) - timedelta(days=dias_antes))
            cohorte = 2025
            # ~30% perfil matutino (genera grupo sólido de 0 parciales), ~70% perfil mixto/tarde
            perfil_manana = idx <= 18
        else:
            cohorte = 2026
            # Oleada fuerte en abr 2026 al abrir Canelones; todos con alta <= 2026-07-15
            if idx <= 110:
                offset = rng.randint(0, 80)  # ene-mar 2026
                fecha_alta = ajustar_no_domingo(date(2026, 1, 2) + timedelta(days=offset))
            elif idx <= 185:
                offset = rng.randint(0, 75)  # abr-jun 2026
                fecha_alta = ajustar_no_domingo(date(2026, 4, 1) + timedelta(days=offset))
            else:
                offset = rng.randint(0, 40)  # jun-jul 2026
                fecha_alta = ajustar_no_domingo(date(2026, 6, 1) + timedelta(days=offset))
            perfil_manana = (idx % 4 == 0)

        # Asignación preferente de depósito desde abr 2026
        if zona == "Montevideo":
            dep_2026 = "Montevideo" if rng.random() < 0.85 else "Canelones"
        elif zona == "Área Metropolitana":
            dep_2026 = "Canelones" if rng.random() < 0.72 else "Montevideo"
        else:
            dep_2026 = "Canelones" if rng.random() < 0.65 else "Montevideo"

        clientes.append(
            {
                "cod_cliente": cod,
                "nombre_cliente": nombre,
                "rubro": rubro,
                "zona": zona,
                "fecha_alta": fecha_alta,
                "cohorte": cohorte,
                "perfil_manana": perfil_manana,
                "dep_2026": dep_2026,
            }
        )
    return clientes


def generar_precios_mensuales(rng: random.Random) -> tuple[list[dict], dict[tuple[str, int, int], tuple[Decimal, Decimal]]]:
    """2025 plano (vigencia 2025-01-01) y subas mensuales reales en UYU en 2026-01..2026-12."""
    registros: list[dict] = []
    mapa_mes: dict[tuple[str, int, int], tuple[Decimal, Decimal]] = {}

    for cod, _, cat, _, _, p_base, c_base, _ in CATALOGO_PRODUCTOS:
        registros.append(
            {
                "cod_producto": cod,
                "vigencia_desde": date(2025, 1, 1),
                "precio_unitario": p_base,
                "costo_unitario": c_base,
            }
        )
        for m in range(1, 13):
            mapa_mes[(cod, 2025, m)] = (p_base, c_base)

        p_act = p_base
        c_act = c_base
        for m in range(1, 13):
            # Inflación mensual realista en UYU (~0.6% - 1.2% mensual; algo más en harinas/lácteos)
            extra = 0.002 if cat in {"Harinas", "Lácteos y rellenos", "Grasas y aceites"} else 0.0
            tasa_p = Decimal(str(round(rng.uniform(0.0055, 0.0105) + extra, 4)))
            tasa_c = Decimal(str(round(float(tasa_p) + rng.uniform(-0.001, 0.0012), 4)))
            p_act = r2(p_act * (Decimal("1.0000") + tasa_p))
            c_act = r2(c_act * (Decimal("1.0000") + tasa_c))
            registros.append(
                {
                    "cod_producto": cod,
                    "vigencia_desde": date(2026, m, 1),
                    "precio_unitario": p_act,
                    "costo_unitario": c_act,
                }
            )
            mapa_mes[(cod, 2026, m)] = (p_act, c_act)

    return registros, mapa_mes


def elegir_hora_pedido(rng: random.Random, perfil_manana: bool, tasa_post15_mixto: float) -> str:
    if perfil_manana:
        es_post = rng.random() < 0.03
    else:
        es_post = rng.random() < tasa_post15_mixto

    if es_post:
        hora = rng.choices([15, 16, 17, 18], weights=[35, 35, 22, 8])[0]
        minuto = rng.randint(0, 59 if hora < 18 else 30)
    else:
        hora = rng.choices([8, 9, 10, 11, 12, 13, 14], weights=[10, 18, 20, 18, 12, 10, 12])[0]
        minuto = rng.randint(0, 59)
    return f"{hora:02d}:{minuto:02d}"


def generar_pedidos_y_remitos(
    rng: random.Random,
    clientes: list[dict],
    mapa_precios: dict[tuple[str, int, int], tuple[Decimal, Decimal]],
) -> tuple[list[dict], list[dict], list[dict], list[dict]]:
    """Genera pedidos limpios (líneas), despachos (encabezados), remitos y notas de crédito."""
    tarifas_map = {t[0]: (t[1], t[2], t[3]) for t in TARIFAS_DESPACHO}
    pesos_prod = [p[7] for p in CATALOGO_PRODUCTOS]
    cods_prod = [p[0] for p in CATALOGO_PRODUCTOS]
    prods_info = {p[0]: p for p in CATALOGO_PRODUCTOS}

    lineas_limpias: list[dict] = []
    despachos_limpios: list[dict] = []
    remitos_limpios: list[dict] = []
    nc_limpias: list[dict] = []

    eventos_pedidos: list[dict] = []

    # --------------------------------------------------------------------------
    # AÑO 1 (2025): 60 clientes, 1 depósito (Montevideo), 2 vendedores
    # --------------------------------------------------------------------------
    clientes_y1 = [c for c in clientes if c["cohorte"] == 2025]
    pausados_2025: set[str] = set()

    for cli in clientes_y1:
        # Cadencia base para generar ~1.800 pedidos / ~4.750 líneas en 2025
        fecha_act = ajustar_no_domingo(date(2025, 1, 2) + timedelta(days=rng.randint(0, 7)))
        cadencia_base = rng.randint(5, 8)
        parciales_cli = 0
        pedidos_cli = 0
        abandono_0_disparado = False

        while fecha_act <= date(2025, 12, 24):
            en_lean = fecha_act >= date(2025, 7, 1)
            vendedor = "Martín Sosa" if (int(cli["cod_cliente"][-3:]) % 2 == 1) else "Lucía Ferreyra"
            if rng.random() < 0.12:
                vendedor = rng.choice(VENDEDORES_ANIO1)

            # Lucía toma algo más de pedidos tarde antes del corte
            tasa_post = 0.60 if vendedor == "Lucía Ferreyra" else 0.52
            hora = elegir_hora_pedido(rng, cli["perfil_manana"], tasa_post)
            post_15 = hora >= "15:00"

            if not post_15:
                dias_prom = 1
                fuera_regla = False
            elif not en_lean:
                # Sin estándar Lean: mayoría prometida para mañana
                prob_fuera = 0.87 if vendedor == "Lucía Ferreyra" else 0.81
                fuera_regla = rng.random() < prob_fuera
                dias_prom = 1 if fuera_regla else 2
            else:
                # Con estándar Lean (desde 01/07/2025): corte 15:00 -> 48 h
                prob_fuera = 0.08 if vendedor == "Lucía Ferreyra" else 0.05
                fuera_regla = rng.random() < prob_fuera
                dias_prom = 1 if fuera_regla else 2

            # Probabilidades de entrega parcial y demora
            if cli["perfil_manana"] and not post_15:
                # Clientes matutinos casi nunca tienen parcial (asegura grupo 0 parciales limpio)
                p_parcial = 0.005 if not en_lean else 0.004
                p_tardio = 0.045 if not en_lean else 0.034
            elif not en_lean:
                if post_15 and fuera_regla:
                    p_parcial = 0.64
                    p_tardio = 0.05
                elif post_15:
                    p_parcial = 0.10
                    p_tardio = 0.03
                else:
                    p_parcial = 0.14
                    p_tardio = 0.05
            else:
                if post_15 and fuera_regla:
                    p_parcial = 0.44
                    p_tardio = 0.05
                elif post_15:
                    p_parcial = 0.105
                    p_tardio = 0.038
                else:
                    p_parcial = 0.082
                    p_tardio = 0.038

            es_parcial = rng.random() < p_parcial
            es_tardio = (not es_parcial) and (rng.random() < p_tardio)

            if es_parcial:
                parciales_cli += 1
                if post_15 and fuera_regla:
                    motivo = rng.choices(
                        [
                            "Pedido post-15:00 sin stock armado",
                            "Error de armado en depósito",
                            "Faltante de proveedor",
                        ],
                        weights=[78, 12, 10],
                    )[0]
                elif not en_lean:
                    motivo = rng.choices(
                        [
                            "Error de armado en depósito",
                            "Faltante de proveedor",
                            "Pedido post-15:00 sin stock armado",
                        ],
                        weights=[52, 33, 15],
                    )[0]
                else:
                    motivo = rng.choices(
                        [
                            "Faltante de proveedor",
                            "Error de armado en depósito",
                            "Pedido post-15:00 sin stock armado",
                        ],
                        weights=[58, 24, 18],
                    )[0]
            else:
                motivo = ""

            eventos_pedidos.append(
                {
                    "anio": 2025,
                    "fecha_pedido": fecha_act,
                    "hora_pedido": hora,
                    "post_15": post_15,
                    "post_15_fuera_de_regla": fuera_regla,
                    "dias_prom": dias_prom,
                    "deposito": "Montevideo",
                    "zona": cli["zona"],
                    "vendedor": vendedor,
                    "cliente": cli,
                    "es_parcial": es_parcial,
                    "es_tardio": es_tardio,
                    "motivo_parcial": motivo,
                    "tiene_nc": False,
                }
            )
            pedidos_cli += 1

            # Señal comercial de retención a 45 días en 2025:
            # Al sufrir el 2.º parcial antes del 10/11/2025, 50% corta pedidos por el resto de 2025
            if es_parcial and parciales_cli == 2 and fecha_act <= date(2025, 11, 10):
                if rng.random() < 0.50:
                    pausados_2025.add(cli["cod_cliente"])
                    break

            # Pequeña tasa natural (~5%) de pausa > 45 días en clientes con 0 parciales
            if (
                parciales_cli == 0
                and pedidos_cli == 2
                and not abandono_0_disparado
                and fecha_act <= date(2025, 10, 20)
                and rng.random() < 0.05
            ):
                abandono_0_disparado = True
                fecha_act = ajustar_no_domingo(fecha_act + timedelta(days=rng.randint(52, 65)))
                continue

            salto = max(3, cadencia_base + rng.randint(-2, 3))
            fecha_act = ajustar_no_domingo(fecha_act + timedelta(days=salto))

    # --------------------------------------------------------------------------
    # AÑO 2 (2026): 220 clientes, 2 depósitos (Canelones desde 2026-04-01), 5 vendedores
    # --------------------------------------------------------------------------
    for cli in clientes:
        if cli["cohorte"] == 2025:
            if cli["cod_cliente"] in pausados_2025:
                # Reactivados en 2026 tras la mejora de servicio (asegura >= 60 días de pausa y 220 activos en 2026)
                inicio = ajustar_no_domingo(date(2026, 3, 2) + timedelta(days=rng.randint(0, 45)))
            else:
                inicio = ajustar_no_domingo(date(2026, 1, 2) + timedelta(days=rng.randint(0, 6)))
        else:
            inicio = ajustar_no_domingo(cli["fecha_alta"] + timedelta(days=rng.randint(0, 4)))

        fecha_act = inicio
        # Cadencia ágil para alcanzar ~10.200 pedidos / ~34.000 líneas en 2026 (~38.500 acumuladas)
        cadencia_base = rng.randint(3, 5)
        parciales_2026 = 0
        pedidos_2026 = 0
        abandono_0_disparado = False

        while fecha_act <= date(2026, 12, 24):
            if fecha_act < date(2026, 4, 1):
                deposito = "Montevideo"
            else:
                deposito = cli["dep_2026"]

            if deposito == "Montevideo":
                en_lean = True
                vendedor = VENDEDORES_ANIO2_MVD[int(cli["cod_cliente"][-3:]) % len(VENDEDORES_ANIO2_MVD)]
                if rng.random() < 0.15:
                    vendedor = rng.choice(VENDEDORES_ANIO2_MVD)
            else:
                # Canelones arranca 2026-04-01 SIN estándar hasta 2026-07-31; replica estándar el 2026-08-01
                en_lean = fecha_act >= date(2026, 8, 1)
                vendedor = VENDEDORES_ANIO2_CAN[int(cli["cod_cliente"][-3:]) % len(VENDEDORES_ANIO2_CAN)]
                if rng.random() < 0.15:
                    vendedor = rng.choice(VENDEDORES_ANIO2_CAN)

            tasa_post = 0.54 if vendedor == "Nicolás Peralta" else 0.46
            hora = elegir_hora_pedido(rng, cli["perfil_manana"], tasa_post)
            post_15 = hora >= "15:00"

            if not post_15:
                dias_prom = 1
                fuera_regla = False
            elif not en_lean:
                prob_fuera = 0.85 if vendedor == "Nicolás Peralta" else 0.78
                fuera_regla = rng.random() < prob_fuera
                dias_prom = 1 if fuera_regla else 2
            else:
                prob_fuera = 0.08 if vendedor in {"Lucía Ferreyra", "Nicolás Peralta"} else 0.05
                fuera_regla = rng.random() < prob_fuera
                dias_prom = 1 if fuera_regla else 2

            if cli["perfil_manana"] and not post_15:
                p_parcial = 0.006 if not en_lean else 0.004
                p_tardio = 0.038 if not en_lean else 0.016
            elif not en_lean:
                if post_15 and fuera_regla:
                    p_parcial = 0.52
                    p_tardio = 0.04
                elif post_15:
                    p_parcial = 0.09
                    p_tardio = 0.025
                else:
                    p_parcial = 0.105
                    p_tardio = 0.04
            else:
                if post_15 and fuera_regla:
                    p_parcial = 0.40
                    p_tardio = 0.04
                elif post_15:
                    p_parcial = 0.072
                    p_tardio = 0.022
                else:
                    p_parcial = 0.052
                    p_tardio = 0.022

            es_parcial = rng.random() < p_parcial
            es_tardio = (not es_parcial) and (rng.random() < p_tardio)
            # Notas de crédito por faltante definitivo solo en 2026 (~2.2% en Canelones pre-Lean, ~1.4% resto)
            prob_nc = 0.024 if (deposito == "Canelones" and not en_lean) else 0.014
            tiene_nc = rng.random() < prob_nc

            if es_parcial:
                parciales_2026 += 1
                if post_15 and fuera_regla:
                    motivo = rng.choices(
                        [
                            "Pedido post-15:00 sin stock armado",
                            "Error de armado en depósito",
                            "Faltante de proveedor",
                        ],
                        weights=[78, 12, 10],
                    )[0]
                elif not en_lean:
                    motivo = rng.choices(
                        [
                            "Error de armado en depósito",
                            "Faltante de proveedor",
                            "Pedido post-15:00 sin stock armado",
                        ],
                        weights=[52, 33, 15],
                    )[0]
                else:
                    motivo = rng.choices(
                        [
                            "Faltante de proveedor",
                            "Error de armado en depósito",
                            "Pedido post-15:00 sin stock armado",
                        ],
                        weights=[58, 24, 18],
                    )[0]
            else:
                motivo = ""

            eventos_pedidos.append(
                {
                    "anio": 2026,
                    "fecha_pedido": fecha_act,
                    "hora_pedido": hora,
                    "post_15": post_15,
                    "post_15_fuera_de_regla": fuera_regla,
                    "dias_prom": dias_prom,
                    "deposito": deposito,
                    "zona": cli["zona"],
                    "vendedor": vendedor,
                    "cliente": cli,
                    "es_parcial": es_parcial,
                    "es_tardio": es_tardio,
                    "motivo_parcial": motivo,
                    "tiene_nc": tiene_nc,
                }
            )
            pedidos_2026 += 1

            # Abandono a 45 días tras 2.º parcial en 2026 (especialmente visible en Canelones)
            if es_parcial and parciales_2026 == 2 and fecha_act <= date(2026, 11, 10):
                if rng.random() < 0.50:
                    break

            if (
                parciales_2026 == 0
                and pedidos_2026 == 2
                and not abandono_0_disparado
                and fecha_act <= date(2026, 10, 15)
                and rng.random() < 0.05
            ):
                abandono_0_disparado = True
                fecha_act = ajustar_no_domingo(fecha_act + timedelta(days=rng.randint(52, 65)))
                continue

            salto = max(2, cadencia_base + rng.randint(-1, 2))
            fecha_act = ajustar_no_domingo(fecha_act + timedelta(days=salto))

    # Ordenar cronológicamente para numerar pedidos de forma limpia
    eventos_pedidos.sort(key=lambda e: (e["fecha_pedido"], e["hora_pedido"], e["cliente"]["cod_cliente"]))

    cont_ped = {2025: 0, 2026: 0}
    cont_nc = 0

    for ev in eventos_pedidos:
        anio = ev["anio"]
        cont_ped[anio] += 1
        nro_pedido = f"PED-{anio}-{cont_ped[anio]:05d}"
        fecha_ped = ev["fecha_pedido"]
        fecha_prom = sumar_dias_habiles(fecha_ped, ev["dias_prom"])
        cli = ev["cliente"]

        # Líneas de detalle del pedido
        if anio == 2025:
            cant_lineas = rng.choices([1, 2, 3, 4, 5], weights=[14, 34, 32, 15, 5])[0]
        else:
            cant_lineas = rng.choices([1, 2, 3, 4, 5, 6], weights=[8, 22, 30, 22, 12, 6])[0]

        elegidos: list[str] = []
        while len(elegidos) < cant_lineas:
            prod = rng.choices(cods_prod, weights=pesos_prod, k=1)[0]
            if prod not in elegidos:
                elegidos.append(prod)

        venta_bruta_ped = Decimal("0.00")
        costo_bruto_ped = Decimal("0.00")
        lineas_de_este_ped: list[dict] = []

        for nro_lin, cod_prod in enumerate(elegidos, start=1):
            p_unit, c_unit = mapa_precios[(cod_prod, fecha_ped.year, fecha_ped.month)]
            # Pedidos chicos (1-2 líneas) con cantidades chicas hacen visible el margen negativo ante re-despacho
            if cant_lineas == 1:
                cantidad = rng.choices([1, 2, 3, 4], weights=[25, 35, 25, 15])[0]
            else:
                cantidad = rng.choices([1, 2, 3, 4, 5, 6, 8], weights=[15, 26, 24, 16, 10, 6, 3])[0]
            venta = r2(p_unit * Decimal(cantidad))
            costo = r2(c_unit * Decimal(cantidad))
            margen = r2(venta - costo)
            venta_bruta_ped += venta
            costo_bruto_ped += costo

            prod_row = prods_info[cod_prod]
            linea_dict = {
                "nro_pedido": nro_pedido,
                "nro_linea": nro_lin,
                "fecha_pedido": fecha_ped,
                "mes": fecha_ped.strftime("%Y-%m"),
                "hora_pedido": ev["hora_pedido"],
                "post_15": ev["post_15"],
                "fecha_prometida": fecha_prom,
                "deposito": ev["deposito"],
                "zona": ev["zona"],
                "vendedor": ev["vendedor"],
                "cod_cliente": cli["cod_cliente"],
                "nombre_cliente": cli["nombre_cliente"],
                "cod_producto": cod_prod,
                "producto": prod_row[1],
                "categoria": prod_row[2],
                "cantidad": cantidad,
                "precio_unitario": p_unit,
                "costo_unitario": c_unit,
                "venta": venta,
                "costo": costo,
                "margen_comercial": margen,
            }
            lineas_limpias.append(linea_dict)
            lineas_de_este_ped.append(linea_dict)

        # Nota de crédito por faltante definitivo (solo 2026)
        venta_nc_ped = Decimal("0.00")
        costo_nc_ped = Decimal("0.00")
        sin_faltante = True
        if anio == 2026 and ev["tiene_nc"]:
            sin_faltante = False
            lin_nc = rng.choice(lineas_de_este_ped)
            cant_nc = rng.randint(1, lin_nc["cantidad"])
            imp_v_nc = r2(lin_nc["precio_unitario"] * Decimal(cant_nc))
            imp_c_nc = r2(lin_nc["costo_unitario"] * Decimal(cant_nc))
            venta_nc_ped = imp_v_nc
            costo_nc_ped = imp_c_nc
            cont_nc += 1
            fecha_nc = min(sumar_dias_habiles(fecha_prom, rng.randint(1, 2)), date(2026, 12, 31))
            if fecha_nc.weekday() == 6:
                fecha_nc = date(2026, 12, 30)
            nc_limpias.append(
                {
                    "nro_nc": f"NC-2026-{cont_nc:04d}",
                    "fecha_nc": fecha_nc,
                    "nro_pedido": nro_pedido,
                    "cod_producto": lin_nc["cod_producto"],
                    "cantidad_nc": cant_nc,
                    "importe_venta_nc": imp_v_nc,
                    "importe_costo_nc": imp_c_nc,
                    "motivo_nc": "Faltante facturado no entregado",
                }
            )

        # Remitos / viajes
        if ev["es_parcial"]:
            cant_remitos = 2 if rng.random() < 0.85 else 3
        else:
            cant_remitos = 1

        fechas_entrega_rem: list[date] = []
        for viaje in range(1, cant_remitos + 1):
            if viaje == 1:
                f_desp = fecha_prom
                f_ent = sumar_dias_habiles(f_desp, 1) if ev["es_tardio"] else f_desp
            else:
                f_desp = sumar_dias_habiles(fechas_entrega_rem[-1], 1)
                f_ent = f_desp

            # Salvaguarda de fin de año sin domingos
            limite_anio = date(anio, 12, 31)
            if f_desp > limite_anio:
                f_desp = limite_anio
            if f_ent > limite_anio:
                f_ent = limite_anio

            fechas_entrega_rem.append(f_ent)
            remitos_limpios.append(
                {
                    "id_remito": f"REM-{anio}-{cont_ped[anio]:05d}-{viaje}",
                    "nro_pedido": nro_pedido,
                    "nro_viaje": viaje,
                    "fecha_despacho": f_desp,
                    "fecha_entrega": f_ent,
                    "deposito": ev["deposito"],
                    "zona": ev["zona"],
                    "motivo_parcial": ev["motivo_parcial"] if cant_remitos > 1 else "",
                    "sin_faltante_definitivo": sin_faltante,
                }
            )

        fecha_entrega_final = max(fechas_entrega_rem)
        venta_neta = r2(venta_bruta_ped - venta_nc_ped)
        costo_neto = r2(costo_bruto_ped - costo_nc_ped)
        margen_neto = r2(venta_neta - costo_neto)
        flete_base, _, costo_extra_viaje = tarifas_map[ev["zona"]]
        costo_redespacho = r2(Decimal(cant_remitos - 1) * costo_extra_viaje)
        queda = r2(margen_neto - flete_base - costo_redespacho)
        es_otif = (cant_remitos == 1) and sin_faltante and (fecha_entrega_final <= fecha_prom)

        despachos_limpios.append(
            {
                "nro_pedido": nro_pedido,
                "fecha_pedido": fecha_ped,
                "mes": fecha_ped.strftime("%Y-%m"),
                "etapa_lean": "Antes (Ene-Jun)" if fecha_ped < date(2025, 7, 1) else "Después (Jul-Dic)",
                "hora_pedido": ev["hora_pedido"],
                "post_15": ev["post_15"],
                "post_15_fuera_de_regla": ev["post_15_fuera_de_regla"],
                "fecha_prometida": fecha_prom,
                "fecha_entrega_final": fecha_entrega_final,
                "deposito": ev["deposito"],
                "zona": ev["zona"],
                "vendedor": ev["vendedor"],
                "cod_cliente": cli["cod_cliente"],
                "nombre_cliente": cli["nombre_cliente"],
                "remitos": cant_remitos,
                "es_parcial": cant_remitos > 1,
                "sin_faltante_definitivo": sin_faltante,
                "motivo_parcial": ev["motivo_parcial"],
                "es_otif": es_otif,
                "venta": venta_neta,
                "costo": costo_neto,
                "margen_comercial": margen_neto,
                "flete_base": flete_base,
                "costo_redespacho": costo_redespacho,
                "queda": queda,
            }
        )

    return lineas_limpias, despachos_limpios, remitos_limpios, nc_limpias


def escribir_csv(ruta: Path, columnas: list[str], filas: list[dict[str, str]]) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    with ruta.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=columnas)
        writer.writeheader()
        writer.writerows(filas)


def exportar_siete_crudos(
    dir_crudo: Path,
    rng: random.Random,
    clientes: list[dict],
    precios: list[dict],
    lineas: list[dict],
    remitos: list[dict],
    notas_credito: list[dict],
) -> None:
    """Escribe los 7 CSV crudos con errores realistas y trazables en 2025 y 2026."""
    # 1. crudo_productos.csv
    filas_prod = []
    for idx, p in enumerate(CATALOGO_PRODUCTOS):
        nombre = f" {p[1]} " if idx in {2, 9} else p[1]
        cat = f"{p[2]} " if idx == 4 else p[2]
        filas_prod.append(
            {
                "cod_producto": p[0],
                "producto": nombre,
                "categoria": cat,
                "unidad": p[3],
                "es_top_quiebre": "SI" if p[4] else "NO",
            }
        )
    # 1 duplicado + 1 PRUEBA
    filas_prod.append(dict(filas_prod[0]))
    filas_prod.append(
        {
            "cod_producto": "PRUEBA-01",
            "producto": "Producto de prueba carga",
            "categoria": "Pruebas",
            "unidad": "Unidad",
            "es_top_quiebre": "NO",
        }
    )
    escribir_csv(
        dir_crudo / "crudo_productos.csv",
        ["cod_producto", "producto", "categoria", "unidad", "es_top_quiebre"],
        filas_prod,
    )

    # 2. crudo_precios_mensuales.csv (errores en 2025 y 2026)
    filas_prec = []
    dups_2025 = []
    dups_2026 = []
    for idx, pr in enumerate(precios):
        anio = pr["vigencia_desde"].year
        usar_dmy = (anio == 2025 and idx in {1, 5, 10}) or (anio == 2026 and rng.random() < 0.14)
        usar_coma = (anio == 2025 and idx in {0, 4, 8, 12}) or (anio == 2026 and rng.random() < 0.16)
        fila = {
            "cod_producto": pr["cod_producto"],
            "vigencia_desde": fmt_fecha(pr["vigencia_desde"], estilo_dmy=usar_dmy),
            "precio_unitario": fmt_decimal(pr["precio_unitario"], con_coma=usar_coma),
            "costo_unitario": fmt_decimal(pr["costo_unitario"], con_coma=usar_coma),
        }
        filas_prec.append(fila)
        if anio == 2025 and len(dups_2025) < 2 and idx in {2, 7}:
            dups_2025.append(dict(fila))
        elif anio == 2026 and len(dups_2026) < 8 and idx % 23 == 0:
            dups_2026.append(dict(fila))

    filas_prec.extend(dups_2025)
    filas_prec.extend(dups_2026)
    filas_prec.append(
        {
            "cod_producto": "PRUEBA-01",
            "vigencia_desde": "2025-01-01",
            "precio_unitario": "999,00",
            "costo_unitario": "500,00",
        }
    )
    filas_prec.append(
        {
            "cod_producto": "PRUEBA-01",
            "vigencia_desde": "01/04/2026",
            "precio_unitario": "1099,00",
            "costo_unitario": "550,00",
        }
    )
    escribir_csv(
        dir_crudo / "crudo_precios_mensuales.csv",
        ["cod_producto", "vigencia_desde", "precio_unitario", "costo_unitario"],
        filas_prec,
    )

    # 3. crudo_clientes.csv
    filas_cli = []
    for idx, c in enumerate(clientes):
        usar_dmy = rng.random() < (0.08 if c["cohorte"] == 2025 else 0.14)
        zona_txt = rng.choice(VARIANTES_ZONA[c["zona"]]) if rng.random() < 0.12 else c["zona"]
        fila = {
            "cod_cliente": c["cod_cliente"],
            "nombre_cliente": f" {c['nombre_cliente']}" if idx % 29 == 0 else c["nombre_cliente"],
            "rubro": c["rubro"],
            "zona": zona_txt,
            "fecha_alta": fmt_fecha(c["fecha_alta"], estilo_dmy=usar_dmy),
        }
        filas_cli.append(fila)
        if idx in {3, 18, 44, 72, 105, 138, 175, 204}:
            filas_cli.append(dict(fila))

    filas_cli.append(
        {
            "cod_cliente": "CLI-PRUEBA-25",
            "nombre_cliente": "Cliente Prueba Sistema",
            "rubro": "Panadería",
            "zona": "Montevideo",
            "fecha_alta": "15/02/2025",
        }
    )
    filas_cli.append(
        {
            "cod_cliente": "CLI-PRUEBA-26",
            "nombre_cliente": "Cliente Prueba Canelones",
            "rubro": "Pizzería",
            "zona": "Area Metropolitana",
            "fecha_alta": "05/04/2026",
        }
    )
    escribir_csv(
        dir_crudo / "crudo_clientes.csv",
        ["cod_cliente", "nombre_cliente", "rubro", "zona", "fecha_alta"],
        filas_cli,
    )

    # 4. crudo_costos_despacho.csv
    filas_costos = []
    for idx, t in enumerate(TARIFAS_DESPACHO):
        usar_coma = idx == 1
        filas_costos.append(
            {
                "zona": "Area Metropolitana" if idx == 1 else t[0],
                "flete_base": fmt_decimal(t[1], con_coma=usar_coma),
                "recargo_rearmado": fmt_decimal(t[2], con_coma=usar_coma),
                "costo_redespacho": fmt_decimal(t[3], con_coma=usar_coma),
            }
        )
    filas_costos.append(dict(filas_costos[0]))
    escribir_csv(
        dir_crudo / "crudo_costos_despacho.csv",
        ["zona", "flete_base", "recargo_rearmado", "costo_redespacho"],
        filas_costos,
    )

    # 5. crudo_pedidos.csv (suciedad trazable en 2025 y en mayor volumen en 2026)
    filas_ped = []
    dups_ped_2025 = []
    dups_ped_2026 = []
    for idx, l in enumerate(lineas):
        anio = l["fecha_pedido"].year
        p_dmy = 0.04 if anio == 2025 else 0.11
        p_coma = 0.03 if anio == 2025 else 0.08
        p_var = 0.05 if anio == 2025 else 0.13

        usar_dmy = rng.random() < p_dmy
        usar_coma = rng.random() < p_coma
        dep_txt = rng.choice(VARIANTES_DEPOSITO[l["deposito"]]) if rng.random() < p_var else l["deposito"]
        zona_txt = rng.choice(VARIANTES_ZONA[l["zona"]]) if rng.random() < p_var else l["zona"]
        vend_txt = rng.choice(VARIANTES_VENDEDOR[l["vendedor"]]) if rng.random() < p_var else l["vendedor"]
        cant_txt = f"{l['cantidad']},00" if usar_coma else str(l["cantidad"])

        fila = {
            "nro_pedido": l["nro_pedido"],
            "nro_linea": str(l["nro_linea"]),
            "fecha_pedido": fmt_fecha(l["fecha_pedido"], estilo_dmy=usar_dmy),
            "hora_pedido": l["hora_pedido"],
            "fecha_prometida": fmt_fecha(l["fecha_prometida"], estilo_dmy=usar_dmy),
            "deposito": dep_txt,
            "zona": zona_txt,
            "vendedor": vend_txt,
            "cod_cliente": l["cod_cliente"],
            "cod_producto": l["cod_producto"],
            "cantidad": cant_txt,
        }
        filas_ped.append(fila)

        if anio == 2025 and len(dups_ped_2025) < 28 and idx % 150 == 17:
            dups_ped_2025.append(dict(fila))
        elif anio == 2026 and len(dups_ped_2026) < 210 and idx % 140 == 29:
            dups_ped_2026.append(dict(fila))

    filas_ped.extend(dups_ped_2025)
    filas_ped.extend(dups_ped_2026)

    # Filas PRUEBA en 2025 y 2026 (nunca en domingo)
    pruebas_ped = [
        ("PED-PRUEBA-2025-01", "2025-02-14", "10:15", "2025-02-15", "Montevideo", "Montevideo", "Martín Sosa", "CLI-PRUEBA-25", "P01", "2"),
        ("PED-PRUEBA-2025-02", "18/05/2025", "16:20", "19/05/2025", "montevideo", "Montevideo", "Lucia Ferreyra", "PRUEBA", "P05", "1,00"),
        ("PED-PRUEBA-2025-03", "2025-08-22", "11:05", "2025-08-23", "Montevideo", "Área Metropolitana", "Martín Sosa", "CLI-PRUEBA-25", "P10", "3"),
        ("PED-PRUEBA-2025-04", "12/11/2025", "15:40", "14/11/2025", "Montevideo", "Montevideo", "Lucía Ferreyra", "PRUEBA", "P06", "2"),
        ("PED-PRUEBA-2026-01", "2026-01-16", "09:30", "2026-01-17", "Montevideo", "Montevideo", "Diego Acosta", "CLI-PRUEBA-26", "P01", "4"),
        ("PED-PRUEBA-2026-02", "07/04/2026", "16:10", "08/04/2026", "canelones", "Area Metropolitana", "Nicolas Peralta", "PRUEBA", "P02", "5,00"),
        ("PED-PRUEBA-2026-03", "2026-06-19", "14:00", "2026-06-20", "Canelones", "Interior", "Sofía Méndez", "CLI-PRUEBA-26", "P10", "2"),
        ("PED-PRUEBA-2026-04", "24/08/2026", "17:05", "26/08/2026", "Canelones ", "Interior", "Nicolás Peralta", "PRUEBA", "P05", "3,00"),
        ("PED-PRUEBA-2026-05", "2026-10-09", "11:45", "2026-10-10", "Montevideo", "Montevideo", "Martín Sosa", "CLI-PRUEBA-26", "P09", "2"),
        ("PED-PRUEBA-2026-06", "19/11/2026", "15:15", "21/11/2026", "Canelones", "Área Metropolitana", "Sofia Mendez", "PRUEBA", "P12", "1"),
    ]
    for tup in pruebas_ped:
        # Ajustar 18/05/2025 -> 19/05/2025 si cae domingo (2025-05-18 fue domingo -> usar 19/05/2025 lunes)
        f_p = tup[1]
        f_pr = tup[3]
        if f_p == "18/05/2025":
            f_p, f_pr = "19/05/2025", "20/05/2025"
        filas_ped.append(
            {
                "nro_pedido": tup[0],
                "nro_linea": "1",
                "fecha_pedido": f_p,
                "hora_pedido": tup[2],
                "fecha_prometida": f_pr,
                "deposito": tup[4],
                "zona": tup[5],
                "vendedor": tup[6],
                "cod_cliente": tup[7],
                "cod_producto": tup[8],
                "cantidad": tup[9],
            }
        )

    escribir_csv(
        dir_crudo / "crudo_pedidos.csv",
        [
            "nro_pedido",
            "nro_linea",
            "fecha_pedido",
            "hora_pedido",
            "fecha_prometida",
            "deposito",
            "zona",
            "vendedor",
            "cod_cliente",
            "cod_producto",
            "cantidad",
        ],
        filas_ped,
    )

    # 6. crudo_remitos.csv
    filas_rem = []
    dups_rem_2025 = []
    dups_rem_2026 = []
    for idx, r in enumerate(remitos):
        anio = r["fecha_despacho"].year
        p_dmy = 0.04 if anio == 2025 else 0.11
        p_var = 0.05 if anio == 2025 else 0.13
        usar_dmy = rng.random() < p_dmy
        dep_txt = rng.choice(VARIANTES_DEPOSITO[r["deposito"]]) if rng.random() < p_var else r["deposito"]
        zona_txt = rng.choice(VARIANTES_ZONA[r["zona"]]) if rng.random() < p_var else r["zona"]
        mot_txt = r["motivo_parcial"]
        if mot_txt and rng.random() < p_var:
            mot_txt = rng.choice(VARIANTES_MOTIVO[mot_txt])

        fila = {
            "id_remito": r["id_remito"],
            "nro_pedido": r["nro_pedido"],
            "nro_viaje": str(r["nro_viaje"]),
            "fecha_despacho": fmt_fecha(r["fecha_despacho"], estilo_dmy=usar_dmy),
            "fecha_entrega": fmt_fecha(r["fecha_entrega"], estilo_dmy=usar_dmy),
            "deposito": dep_txt,
            "zona": zona_txt,
            "motivo_parcial": mot_txt,
            "sin_faltante_definitivo": "SI" if r["sin_faltante_definitivo"] else "NO",
        }
        filas_rem.append(fila)

        if anio == 2025 and len(dups_rem_2025) < 16 and idx % 110 == 11:
            dups_rem_2025.append(dict(fila))
        elif anio == 2026 and len(dups_rem_2026) < 110 and idx % 95 == 19:
            dups_rem_2026.append(dict(fila))

    filas_rem.extend(dups_rem_2025)
    filas_rem.extend(dups_rem_2026)
    filas_rem.append(
        {
            "id_remito": "REM-PRUEBA-2025-01-1",
            "nro_pedido": "PED-PRUEBA-2025-01",
            "nro_viaje": "1",
            "fecha_despacho": "15/02/2025",
            "fecha_entrega": "15/02/2025",
            "deposito": "Montevideo",
            "zona": "Montevideo",
            "motivo_parcial": "",
            "sin_faltante_definitivo": "SI",
        }
    )
    filas_rem.append(
        {
            "id_remito": "REM-PRUEBA-2026-01-1",
            "nro_pedido": "PED-PRUEBA-2026-02",
            "nro_viaje": "1",
            "fecha_despacho": "08/04/2026",
            "fecha_entrega": "08/04/2026",
            "deposito": "canelones",
            "zona": "Area Metropolitana",
            "motivo_parcial": "",
            "sin_faltante_definitivo": "SI",
        }
    )
    escribir_csv(
        dir_crudo / "crudo_remitos.csv",
        [
            "id_remito",
            "nro_pedido",
            "nro_viaje",
            "fecha_despacho",
            "fecha_entrega",
            "deposito",
            "zona",
            "motivo_parcial",
            "sin_faltante_definitivo",
        ],
        filas_rem,
    )

    # 7. crudo_notas_credito.csv (estrictamente 2026, con signos invertidos, comas, DD/MM/YYYY, dups y PRUEBA)
    filas_nc = []
    dups_nc = []
    for idx, nc in enumerate(notas_credito):
        usar_dmy = rng.random() < 0.16
        usar_coma = rng.random() < 0.18
        invertir_signo = rng.random() < 0.25
        signo = "-" if invertir_signo else ""
        fila = {
            "nro_nc": nc["nro_nc"],
            "fecha_nc": fmt_fecha(nc["fecha_nc"], estilo_dmy=usar_dmy),
            "nro_pedido": nc["nro_pedido"],
            "cod_producto": nc["cod_producto"],
            "cantidad_nc": f"{signo}{nc['cantidad_nc']}",
            "importe_venta_nc": f"{signo}{fmt_decimal(nc['importe_venta_nc'], con_coma=usar_coma)}",
            "importe_costo_nc": f"{signo}{fmt_decimal(nc['importe_costo_nc'], con_coma=usar_coma)}",
            "motivo_nc": nc["motivo_nc"],
        }
        filas_nc.append(fila)
        if len(dups_nc) < 12 and idx % 13 == 3:
            dups_nc.append(dict(fila))

    filas_nc.extend(dups_nc)
    filas_nc.append(
        {
            "nro_nc": "NC-PRUEBA-2026-01",
            "fecha_nc": "15/05/2026",
            "nro_pedido": "PED-PRUEBA-2026-02",
            "cod_producto": "P02",
            "cantidad_nc": "-1",
            "importe_venta_nc": "-1320,00",
            "importe_costo_nc": "-1042,80",
            "motivo_nc": "Faltante facturado no entregado",
        }
    )
    filas_nc.append(
        {
            "nro_nc": "NC-PRUEBA-2026-02",
            "fecha_nc": "2026-09-12",
            "nro_pedido": "PED-PRUEBA-2026-04",
            "cod_producto": "P05",
            "cantidad_nc": "1",
            "importe_venta_nc": "2050.00",
            "importe_costo_nc": "1578.50",
            "motivo_nc": "Faltante facturado no entregado",
        }
    )
    escribir_csv(
        dir_crudo / "crudo_notas_credito.csv",
        [
            "nro_nc",
            "fecha_nc",
            "nro_pedido",
            "cod_producto",
            "cantidad_nc",
            "importe_venta_nc",
            "importe_costo_nc",
            "motivo_nc",
        ],
        filas_nc,
    )


def generar_todo(raiz: Path, seed: int = 202501, escribir_csv_crudo: bool = True) -> dict:
    """Genera los 7 CSV crudos de 24 meses y retorna las estructuras limpias del Año 1."""
    rng = random.Random(seed)
    clientes = generar_clientes(rng)
    precios, mapa_precios = generar_precios_mensuales(rng)
    lineas, despachos, remitos, notas_credito = generar_pedidos_y_remitos(rng, clientes, mapa_precios)

    if escribir_csv_crudo:
        dir_crudo = raiz / "03-salto-a-sql" / "datos" / "crudo"
        exportar_siete_crudos(dir_crudo, rng, clientes, precios, lineas, remitos, notas_credito)

    productos_anio1 = []
    for p in CATALOGO_PRODUCTOS:
        margen_u = r2(p[5] - p[6])
        margen_pct = float((margen_u / p[5]).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
        productos_anio1.append(
            {
                "cod_producto": p[0],
                "producto": p[1],
                "categoria": p[2],
                "unidad": p[3],
                "es_top_quiebre": "SI" if p[4] else "NO",
                "precio_2025": p[5],
                "costo_2025": p[6],
                "margen_unitario": margen_u,
                "margen_pct": margen_pct,
            }
        )

    costos_reparto = [
        {
            "zona": t[0],
            "flete_base": t[1],
            "recargo_rearmado": t[2],
            "costo_redespacho": t[3],
            "supuesto": t[4],
        }
        for t in TARIFAS_DESPACHO
    ]

    lineas_y1 = [l for l in lineas if l["fecha_pedido"].year == 2025]
    despachos_y1 = [d for d in despachos if d["fecha_pedido"].year == 2025]
    lineas_y2 = [l for l in lineas if l["fecha_pedido"].year == 2026]
    despachos_y2 = [d for d in despachos if d["fecha_pedido"].year == 2026]

    return {
        "productos": productos_anio1,
        "costos_reparto": costos_reparto,
        "clientes": {c["cod_cliente"]: c for c in clientes},
        "pedidos_lineas": lineas_y1,
        "despachos": despachos_y1,
        "resumen": {
            "lineas_2025": len(lineas_y1),
            "pedidos_2025": len(despachos_y1),
            "lineas_2026": len(lineas_y2),
            "pedidos_2026": len(despachos_y2),
            "lineas_totales": len(lineas),
            "pedidos_totales": len(despachos),
            "remitos_totales": len(remitos),
            "notas_credito_2026": len(notas_credito),
        },
    }


if __name__ == "__main__":
    raiz_repo = Path(__file__).resolve().parents[2]
    res = generar_todo(raiz_repo)
    r = res["resumen"]
    print(
        f"Generados 7 CSV crudos: "
        f"2025={r['pedidos_2025']} pedidos / {r['lineas_2025']} líneas | "
        f"2026={r['pedidos_2026']} pedidos / {r['lineas_2026']} líneas | "
        f"Total={r['lineas_totales']} líneas, {r['remitos_totales']} remitos, {r['notas_credito_2026']} NC."
    )

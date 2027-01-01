from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import re
import sys
import unittest

RAIZ = Path(__file__).resolve().parents[1]
SCRIPTS_SQL = RAIZ / "03-salto-a-sql" / "scripts"
if str(SCRIPTS_SQL) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_SQL))

import comprobar  # noqa: E402

DOCS_OBLIGATORIOS = [
    RAIZ / "README.md",
    RAIZ / "GUIA.md",
    RAIZ / "01-planilla" / "README.md",
    RAIZ / "02-tablero-excel" / "README.md",
    RAIZ / "03-salto-a-sql" / "README.md",
    RAIZ / "04-tablero-sql" / "README.md",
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

CARPETAS_EXCLUIDAS = {".git", ".superpowers", "__pycache__"}


def _fmt_ent(val: Decimal | int) -> str:
    n = int(Decimal(val).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    return f"{n:,}".replace(",", ".")


def _fmt_peso(val: Decimal, dec: int = 0) -> str:
    q = Decimal("1") if dec == 0 else Decimal("0." + "0" * (dec - 1) + "1")
    v = val.quantize(q, rounding=ROUND_HALF_UP)
    neg = v < 0
    av = abs(v)
    if dec == 0:
        s = f"{int(av):,}".replace(",", ".")
    else:
        s = f"{av:,.{dec}f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return f"-$ {s}" if neg else f"$ {s}"


def _fmt_pct1(num: Decimal | int, den: Decimal | int) -> str:
    ratio = Decimal(num) / Decimal(den)
    v = (ratio * Decimal("100")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return f"{v:.1f}%".replace(".", ",")


def _fmt_pp1(val: Decimal) -> str:
    v = val.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    sign = "+" if v > 0 else ("-" if v < 0 else "")
    return f"{sign}{abs(v):.1f} pp".replace(".", ",")


class TestTextosYLimites(unittest.TestCase):
    def test_aviso_inventada_en_todos_los_readmes(self) -> None:
        """Los 5 README.md y GUIA.md declaran que la distribuidora es inventada y sus enlaces locales existen."""
        patron_enlace = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")
        for ruta in DOCS_OBLIGATORIOS:
            rel = ruta.relative_to(RAIZ)
            self.assertTrue(ruta.is_file(), f"Falta archivo obligatorio: {rel}")
            texto = ruta.read_text(encoding="utf-8")
            self.assertGreater(len(texto.strip()), 200, f"Archivo demasiado corto o vacío: {rel}")
            bajo = texto.lower()
            self.assertIn(
                "distribuidora inventada",
                bajo,
                f"Falta el aviso explícito 'distribuidora inventada' en {rel}",
            )
            self.assertIn(
                "horno sur",
                bajo,
                f"Falta nombrar a la distribuidora inventada 'Horno Sur' en {rel}",
            )

            # Verificar que todos los enlaces e imágenes locales resuelven a archivos o carpetas reales
            for destino in patron_enlace.findall(texto):
                dest = destino.strip().split("#")[0]
                if not dest or dest.startswith(("http://", "https://", "mailto:")):
                    continue
                objetivo = (ruta.parent / dest).resolve()
                self.assertTrue(
                    objetivo.exists(),
                    f"Enlace local roto en {rel}: {destino} -> {objetivo}",
                )

    def test_cero_terminos_prohibidos_limites(self) -> None:
        """Ningún .md, .tmdl, .sql ni visual.json del repositorio contiene términos prohibidos."""
        conteo = {".md": 0, ".tmdl": 0, ".sql": 0, "visual.json": 0}
        hallazgos: list[tuple[str, str]] = []

        for archivo in sorted(RAIZ.rglob("*")):
            if not archivo.is_file():
                continue
            if any(parte in CARPETAS_EXCLUIDAS for parte in archivo.parts):
                continue
            ext = archivo.suffix.lower()
            es_visual = archivo.name == "visual.json"
            if ext not in (".md", ".tmdl", ".sql") and not es_visual:
                continue

            if es_visual:
                conteo["visual.json"] += 1
            else:
                conteo[ext] += 1

            contenido = archivo.read_text(encoding="utf-8", errors="ignore").lower()
            for termino in TERMINOS_PROHIBIDOS:
                if termino in contenido:
                    hallazgos.append((str(archivo.relative_to(RAIZ)), termino))

        self.assertGreaterEqual(conteo[".md"], len(DOCS_OBLIGATORIOS), f"Faltan archivos .md: {conteo}")
        self.assertEqual(conteo[".sql"], 7, f"Deben existir 7 consultas .sql: {conteo}")
        self.assertGreater(conteo[".tmdl"], 0, "No se encontraron archivos .tmdl")
        self.assertGreater(conteo["visual.json"], 0, "No se encontraron archivos visual.json")
        self.assertEqual(hallazgos, [], f"Se encontraron términos prohibidos: {hallazgos}")

    def test_cifras_clave_readme_y_guia_coinciden_con_comprobar(self) -> None:
        """Las cifras clave de README.md y las tablas 'Sin filtros tiene que dar' de GUIA.md coinciden con comprobar.py."""
        ruta_readme = RAIZ / "README.md"
        ruta_guia = RAIZ / "GUIA.md"
        self.assertTrue(ruta_readme.is_file(), "Falta README.md en la raíz")
        self.assertTrue(ruta_guia.is_file(), "Falta GUIA.md en la raíz")

        txt_readme = ruta_readme.read_text(encoding="utf-8")
        txt_guia = ruta_guia.read_text(encoding="utf-8")

        res = comprobar.ejecutar_controles(escribir_resultados=False, raiz=RAIZ)
        self.assertTrue(res["ok"], f"comprobar.py falló: {res['errores']}")

        datos = comprobar.construir_modelo_limpio(RAIZ)
        peds_25 = [p for p in datos["pedidos"] if p["anio"] == 2025]
        peds_24m = datos["pedidos"]

        def resumir(peds: list[dict], meses_esperados: int) -> dict[str, str]:
            n = len(peds)
            venta = sum((p["venta"] for p in peds), Decimal("0"))
            margen = sum((p["margen_comercial"] for p in peds), Decimal("0"))
            flete = sum((p["flete_base"] for p in peds), Decimal("0"))
            redesp = sum((p["costo_redespacho"] for p in peds), Decimal("0"))
            queda = sum((p["queda"] for p in peds), Decimal("0"))
            otif = sum(1 for p in peds if p["es_otif"])
            parc = sum(1 for p in peds if p["es_parcial"])
            p15_fr = sum(1 for p in peds if p["post_15_fuera_regla"])
            ahorro_50 = (redesp / Decimal(meses_esperados)) * Decimal("0.5")
            return {
                "pedidos": _fmt_ent(n),
                "clientes": _fmt_ent(len({p["cod_cliente"] for p in peds})),
                "venta": _fmt_peso(venta),
                "margen": _fmt_peso(margen),
                "margen_pct": _fmt_pct1(margen, venta),
                "flete": _fmt_peso(flete),
                "redesp": _fmt_peso(redesp),
                "flete_mas_redesp": _fmt_peso(flete + redesp),
                "queda": _fmt_peso(queda),
                "queda_pct": _fmt_pct1(queda, venta),
                "otif_n": _fmt_ent(otif),
                "otif_pct": _fmt_pct1(otif, n),
                "parc_n": _fmt_ent(parc),
                "parc_pct": _fmt_pct1(parc, n),
                "p15_fr": _fmt_ent(p15_fr),
                "sim_50": _fmt_peso(ahorro_50),
            }

        v1 = resumir(peds_25, 12)
        v2 = resumir(peds_24m, 24)

        # Retención 45d (Año 1 y 24 meses)
        def ret_pct(anio: int | None, tramo: str) -> str:
            sub = [
                r
                for r in datos["retencion_clientes"]
                if r["evaluable_45d"]
                and r["tramo_parciales"] == tramo
                and (anio is None or r["anio"] == anio)
            ]
            ab = sum(1 for r in sub if r["dejo_de_pedir_45d"])
            return _fmt_pct1(ab, len(sub))

        ret25_2p = ret_pct(2025, "2 o más parciales")
        ret25_0 = ret_pct(2025, "0 parciales")
        ret24_2p = ret_pct(None, "2 o más parciales")
        ret24_0 = ret_pct(None, "0 parciales")

        # Mejora continua calculada desde conteos brutos (sin doble redondeo)
        mc_calc: dict[str, dict[str, str]] = {}
        for fila in res["resumen_mejora_continua"]:
            dep = fila["deposito"]
            if dep == "Total ambos depósitos":
                ant = [p for p in peds_24m if p["etapa_lean"] == "Antes del estándar"]
                des = [p for p in peds_24m if p["etapa_lean"] == "Después del estándar"]
            else:
                ant = [p for p in peds_24m if p["deposito"] == dep and p["etapa_lean"] == "Antes del estándar"]
                des = [p for p in peds_24m if p["deposito"] == dep and p["etapa_lean"] == "Después del estándar"]

            otif_ant_r = Decimal(sum(1 for p in ant if p["es_otif"])) / Decimal(len(ant))
            otif_des_r = Decimal(sum(1 for p in des if p["es_otif"])) / Decimal(len(des))
            mc_calc[dep] = {
                "otif_ant": _fmt_pct1(sum(1 for p in ant if p["es_otif"]), len(ant)),
                "otif_des": _fmt_pct1(sum(1 for p in des if p["es_otif"]), len(des)),
                "mejora_otif_pp": _fmt_pp1((otif_des_r - otif_ant_r) * Decimal("100")),
                "parc_ant": _fmt_pct1(sum(1 for p in ant if p["es_parcial"]), len(ant)),
                "parc_des": _fmt_pct1(sum(1 for p in des if p["es_parcial"]), len(des)),
                "redesp_ped_ant": _fmt_peso(fila["costo_redespacho_por_pedido_antes"], 1),
                "redesp_ped_des": _fmt_peso(fila["costo_redespacho_por_pedido_despues"], 1),
                "parc_evit": _fmt_ent(fila["parciales_evitados_estimados"]),
                "ahorro": _fmt_peso(fila["ahorro_estimado_redespacho"]),
            }

        tot_mc = mc_calc["Total ambos depósitos"]
        mvd_mc = mc_calc["Montevideo"]
        can_mc = mc_calc["Canelones"]

        # Cifras exigidas en README.md
        esperadas_readme = [
            # Año 1 (Excel == SQL)
            v1["pedidos"],
            _fmt_ent(res["conciliacion_anio1"]["lineas"]["sql"]),
            v1["venta"],
            v1["margen"],
            v1["flete"],
            v1["redesp"],
            v1["queda"],
            v1["otif_pct"],
            v1["parc_n"],
            v1["parc_pct"],
            # 24 meses (SQL / Tablero v2)
            v2["pedidos"],
            _fmt_ent(len(datos["lineas_venta"])),
            _fmt_ent(len(datos["remitos"])),
            _fmt_ent(len(datos["notas_credito"])),
            _fmt_ent(res["descartes_total"]),
            v2["venta"],
            v2["margen"],
            v2["queda"],
            v2["otif_pct"],
            v2["parc_n"],
            v2["parc_pct"],
            # Mejora continua (raw counts)
            mvd_mc["otif_ant"],
            mvd_mc["otif_des"],
            mvd_mc["parc_ant"],
            mvd_mc["parc_des"],
            mvd_mc["ahorro"],
            can_mc["otif_ant"],
            can_mc["otif_des"],
            can_mc["parc_ant"],
            can_mc["parc_des"],
            can_mc["ahorro"],
            tot_mc["otif_ant"],
            tot_mc["otif_des"],
            tot_mc["mejora_otif_pp"],
            tot_mc["parc_ant"],
            tot_mc["parc_des"],
            tot_mc["parc_evit"],
            tot_mc["ahorro"],
            # Retención 45d
            ret25_2p,
            ret24_2p,
            ret24_0,
        ]
        for cifra in esperadas_readme:
            self.assertIn(cifra, txt_readme, f"Falta cifra exacta '{cifra}' en README.md")

        # Cifras exigidas en GUIA.md (tablas 'Sin filtros tiene que dar' v1 y v2 + decisiones técnicas)
        esperadas_guia = [
            "Sin filtros tiene que dar",
            "solo_filtros",
            "$ 420",
            "$ 680",
            "$ 150",
            # Tablero v1 (Año 1)
            v1["pedidos"],
            v1["clientes"],
            v1["venta"],
            v1["margen"],
            v1["margen_pct"],
            v1["flete"],
            v1["redesp"],
            v1["flete_mas_redesp"],
            v1["queda"],
            v1["queda_pct"],
            v1["otif_n"],
            v1["otif_pct"],
            v1["parc_n"],
            v1["parc_pct"],
            v1["p15_fr"],
            v1["sim_50"],
            ret25_2p,
            ret25_0,
            # Tablero v2 (24 meses)
            v2["pedidos"],
            v2["clientes"],
            v2["venta"],
            v2["margen"],
            v2["margen_pct"],
            v2["flete"],
            v2["redesp"],
            v2["flete_mas_redesp"],
            v2["queda"],
            v2["queda_pct"],
            v2["otif_n"],
            v2["otif_pct"],
            v2["parc_n"],
            v2["parc_pct"],
            v2["p15_fr"],
            v2["sim_50"],
            ret24_2p,
            ret24_0,
            # Mejora continua (Página 4 v2)
            mvd_mc["otif_ant"],
            mvd_mc["otif_des"],
            mvd_mc["parc_ant"],
            mvd_mc["parc_des"],
            mvd_mc["redesp_ped_ant"],
            mvd_mc["redesp_ped_des"],
            mvd_mc["ahorro"],
            can_mc["otif_ant"],
            can_mc["otif_des"],
            can_mc["parc_ant"],
            can_mc["parc_des"],
            can_mc["redesp_ped_ant"],
            can_mc["redesp_ped_des"],
            can_mc["ahorro"],
            tot_mc["otif_ant"],
            tot_mc["otif_des"],
            tot_mc["mejora_otif_pp"],
            tot_mc["parc_ant"],
            tot_mc["parc_des"],
            tot_mc["redesp_ped_ant"],
            tot_mc["redesp_ped_des"],
            tot_mc["parc_evit"],
            tot_mc["ahorro"],
        ]
        for cifra in esperadas_guia:
            self.assertIn(cifra, txt_guia, f"Falta cifra/dato exacto '{cifra}' en GUIA.md")


if __name__ == "__main__":
    unittest.main()

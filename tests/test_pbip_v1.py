from __future__ import annotations

import json
from pathlib import Path
import re
import unittest

from PIL import Image

RAIZ = Path(__file__).resolve().parents[1]
DIR_ETAPA2 = RAIZ / "02-tablero-excel"
DIR_PBI = DIR_ETAPA2 / "powerbi"
NOMBRE_PBI = "DistribuidoraExcel"
PBIP_FILE = DIR_PBI / f"{NOMBRE_PBI}.pbip"
REPORT_DIR = DIR_PBI / f"{NOMBRE_PBI}.Report"
SM_DIR = DIR_PBI / f"{NOMBRE_PBI}.SemanticModel"
SPEC_FILE = DIR_PBI / "spec.json"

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
    """Extrae columnas, medidas y particiones M de todos los archivos .tmdl."""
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
            # Parse each measure block cleanly
            lines = texto.splitlines()
            i = 0
            while i < len(lines):
                line = lines[i]
                mm = re.match(r"^\tmeasure\s+'([^']+)'\s*=(.*)$", line)
                if mm:
                    mname = mm.group(1)
                    first_expr = mm.group(2).strip()
                    dax_lines = [first_expr] if first_expr else []
                    fmt = None
                    folder = None
                    i += 1
                    while i < len(lines):
                        l2 = lines[i]
                        if l2.startswith("\tmeasure ") or l2.startswith("\tcolumn ") or l2.startswith("\tpartition "):
                            break
                        if l2.startswith("\t///"):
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
                    }
                    continue
                i += 1

    return cols, medidas, particiones_m


def _extraer_refs(obj: object, refs: list[tuple[str, str, str]]) -> None:
    """Recorre un dict/list PBIR buscando todas las referencias Column y Measure."""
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


class TestPbipV1(unittest.TestCase):
    def test_pbip_v1_estructura_pbir2_y_fuente_excel(self) -> None:
        self.assertTrue(PBIP_FILE.exists(), f"Falta archivo .pbip en {PBIP_FILE}")
        self.assertTrue(REPORT_DIR.is_dir(), f"Falta carpeta .Report en {REPORT_DIR}")
        self.assertTrue(SM_DIR.is_dir(), f"Falta carpeta .SemanticModel en {SM_DIR}")
        self.assertTrue(SPEC_FILE.exists(), f"Falta {SPEC_FILE}")

        pbip = json.loads(PBIP_FILE.read_text(encoding="utf-8"))
        self.assertEqual(pbip["artifacts"][0]["report"]["path"], f"{NOMBRE_PBI}.Report")

        # 1. version.json == "2.0.0"
        ver_path = REPORT_DIR / "definition" / "version.json"
        self.assertTrue(ver_path.exists(), "Falta definition/version.json")
        ver = json.loads(ver_path.read_text(encoding="utf-8"))
        self.assertEqual(ver.get("version"), "2.0.0")

        # 2. expressions.tmdl define parámetro RutaPlanilla
        expr_path = SM_DIR / "definition" / "expressions.tmdl"
        self.assertTrue(expr_path.exists(), "Falta definition/expressions.tmdl")
        expr_txt = expr_path.read_text(encoding="utf-8")
        self.assertRegex(
            expr_txt,
            r'expression\s+RutaPlanilla\s*=\s*"[^"]+"',
            "expressions.tmdl debe definir el parámetro RutaPlanilla",
        )
        self.assertIn("IsParameterQuery=true", expr_txt)
        self.assertIn('Type="Text"', expr_txt)
        self.assertIn("IsParameterQueryRequired=true", expr_txt)

        # 3. Particiones M usan Excel.Workbook(File.Contents(RutaPlanilla), null, true) con tipos explícitos
        _, _, particiones_m = _parsear_modelo(SM_DIR)
        self.assertGreaterEqual(len(particiones_m), 2, "Debe haber particiones M leyendo el Excel")
        for tname, m_code in particiones_m.items():
            self.assertIn(
                "Excel.Workbook(File.Contents(RutaPlanilla), null, true)",
                m_code,
                f"Tabla {tname} no usa Excel.Workbook(File.Contents(RutaPlanilla), null, true)",
            )
            self.assertIn(
                "Table.TransformColumnTypes",
                m_code,
                f"Tabla {tname} debe declarar tipos explícitos con Table.TransformColumnTypes",
            )
            if tname == "Pedidos":
                for col_formula in ("flete_formula", "redespacho_formula", "queda_formula", "otif_formula"):
                    self.assertIn(
                        col_formula,
                        m_code,
                        f"Tabla Pedidos debe leer la columna de fórmula cacheada '{col_formula}' (P2-9)",
                    )

        # 4. Exactamente 3 páginas con nombres exactos y 3 fondo-*.png válidos
        pages_meta = json.loads((REPORT_DIR / "definition" / "pages" / "pages.json").read_text(encoding="utf-8"))
        page_order = pages_meta["pageOrder"]
        self.assertEqual(len(page_order), 3, f"Se esperaban exactamente 3 páginas, hay {len(page_order)}")

        display_names = []
        fondos_ref = []
        for pid in page_order:
            pjson = json.loads((REPORT_DIR / "definition" / "pages" / pid / "page.json").read_text(encoding="utf-8"))
            display_names.append(pjson["displayName"])
            self.assertEqual(pjson["width"], 1280)
            self.assertEqual(pjson["height"], 720)
            bg_img = pjson["objects"]["background"][0]["properties"]["image"]["image"]
            item_name = bg_img["url"]["expr"]["ResourcePackageItem"]["ItemName"]
            fondos_ref.append(item_name)

        self.assertEqual(
            display_names,
            ["Resumen", "Expedición y OTIF", "Comercial y clientes"],
        )

        res_dir = REPORT_DIR / "StaticResources" / "RegisteredResources"
        fondos_png = sorted(res_dir.glob("fondo-*.png"))
        self.assertEqual(len(fondos_png), 3, f"Se esperaban exactamente 3 fondo-*.png, hay {len(fondos_png)}")
        self.assertEqual(sorted(p.name for p in fondos_png), sorted(fondos_ref))
        for png in fondos_png:
            with Image.open(png) as im:
                self.assertEqual(im.size, (2560, 1440), f"{png.name} debe ser 2560x1440")

        # 5. TemaBeritan.json, paleta BERITAN, contraste WCAG AA y cero términos prohibidos
        tema = json.loads((res_dir / "TemaBeritan.json").read_text(encoding="utf-8"))
        self.assertEqual(tema["dataColors"], PALETA_BERITAN)
        self.assertIn("Roboto", tema["textClasses"]["callout"]["fontFace"])
        self.assertGreaterEqual(_contraste(tema["foreground"], tema["background"]), 4.5)
        self.assertGreaterEqual(_contraste(tema["foregroundNeutralSecondary"], tema["background"]), 4.5)
        self.assertGreaterEqual(_contraste(tema["good"], tema["background"]), 4.5)
        self.assertGreaterEqual(_contraste(tema["bad"], tema["background"]), 4.5)

        spec = json.loads(SPEC_FILE.read_text(encoding="utf-8"))
        self.assertEqual(spec.get("negocio"), "Distribuidora inventada")
        self.assertEqual(len(spec.get("paginas", [])), 3)

        # Cero términos prohibidos en archivos de texto generados y scripts
        archivos_texto = (
            list(REPORT_DIR.rglob("*.json"))
            + list(SM_DIR.rglob("*.tmdl"))
            + list(SM_DIR.rglob("*.json"))
            + [PBIP_FILE, SPEC_FILE]
        )
        for script_path in (RAIZ / "scripts" / "tablero_pbi.py", DIR_ETAPA2 / "scripts" / "armar_powerbi.py"):
            if script_path.exists():
                archivos_texto.append(script_path)
        for fpath in archivos_texto:
            contenido = fpath.read_text(encoding="utf-8").lower()
            for term in TERMINOS_PROHIBIDOS:
                self.assertNotIn(term, contenido, f"Término prohibido '{term}' en {fpath}")

    def test_pbip_v1_cero_refs_rotas_cero_medidas_sin_usar_y_formatos(self) -> None:
        self.assertTrue(SM_DIR.is_dir(), f"Falta {SM_DIR}")
        cols, medidas, _ = _parsear_modelo(SM_DIR)
        self.assertGreater(len(medidas), 10, "Debe haber medidas definidas en Medidas.tmdl")

        bad_refs: list[tuple[str, str, str, str]] = []
        used_direct: set[str] = set()
        text_measure_violations: list[str] = []

        # Identificar medidas de texto (sin formatString numérico o devolviendo string vía FORMAT / comillas)
        medidas_texto: set[str] = set()
        for mname, info in medidas.items():
            dax = info["dax"]
            fmt = info["fmt"]
            if fmt is None or "FORMAT (" in dax or "FORMAT(" in dax:
                medidas_texto.add(mname)

        pages_dir = REPORT_DIR / "definition" / "pages"
        for page_dir in sorted(p for p in pages_dir.iterdir() if p.is_dir()):
            visuals_dir = page_dir / "visuals"
            if not visuals_dir.is_dir():
                continue
            visuals_page = []
            for vpath in sorted(visuals_dir.glob("*/visual.json")):
                vj = json.loads(vpath.read_text(encoding="utf-8"))
                visuals_page.append((vpath, vj))
                vtype = vj["visual"]["visualType"]

                refs: list[tuple[str, str, str]] = []
                _extraer_refs(vj, refs)
                for kind, ent, prop in refs:
                    if kind == "Measure":
                        if ent != "Medidas" or prop not in medidas:
                            bad_refs.append((vpath.parent.name, kind, ent, prop))
                        else:
                            used_direct.add(prop)
                    else:
                        if (ent, prop) not in cols:
                            bad_refs.append((vpath.parent.name, kind, ent, prop))

                # Ninguna medida de texto fuera de card/tableEx en queryState ni en sortDefinition
                q = vj["visual"].get("query", {})
                q_refs: list[tuple[str, str, str]] = []
                _extraer_refs(q.get("queryState", {}), q_refs)
                for kind, ent, prop in q_refs:
                    if kind == "Measure" and prop in medidas_texto and vtype not in ("card", "tableEx"):
                        text_measure_violations.append(
                            f"{vpath.parent.name} ({vtype}) usa medida texto '{prop}' en queryState"
                        )

                sort_refs: list[tuple[str, str, str]] = []
                _extraer_refs(q.get("sortDefinition", {}), sort_refs)
                for kind, ent, prop in sort_refs:
                    if kind == "Measure" and prop in medidas_texto:
                        text_measure_violations.append(
                            f"{vpath.parent.name} ({vtype}) ordena por medida texto '{prop}'"
                        )

                # Verificar que el texto de paneles/textboxes no use bronce con texto claro
                if vtype == "textbox":
                    raw_txt = json.dumps(vj)
                    self.assertNotIn("#8C7440", raw_txt, f"Textbox {vpath.parent.name} no debe usar bronce #8C7440")

            # Verificar sin solapamientos accidentales entre visuales en canvas 1280x720
            # (Se permite superposición intencional de tarjeta detalle `caja=False` dentro de su tarjeta padre)
            cajas = []
            for vpath, vj in visuals_page:
                pos = vj["position"]
                vtype = vj["visual"]["visualType"]
                vco = vj["visual"].get("visualContainerObjects", {})
                bg_show = vco.get("background", [{}])[0].get("properties", {}).get("show", {}).get("expr", {}).get("Literal", {}).get("Value", "true")
                cajas.append((vpath.parent.name, vtype, bg_show != "false", pos["x"], pos["y"], pos["x"] + pos["width"], pos["y"] + pos["height"]))
                self.assertGreaterEqual(pos["x"], 0)
                self.assertGreaterEqual(pos["y"], 0)
                self.assertLessEqual(pos["x"] + pos["width"], 1280.5)
                self.assertLessEqual(pos["y"] + pos["height"], 720.5)

            for idx_a, a in enumerate(cajas):
                for b in cajas[idx_a + 1 :]:
                    # Ignorar detalle transparente dentro de tarjeta padre o textbox dentro de panel oscuro
                    if not a[2] or not b[2]:
                        continue
                    ox = min(a[5], b[5]) - max(a[3], b[3])
                    oy = min(a[6], b[6]) - max(a[4], b[4])
                    self.assertFalse(
                        ox > 1 and oy > 1,
                        f"Solapamiento en {page_dir.name}: {a[0]} ({a[1]}) y {b[0]} ({b[1]})",
                    )

        self.assertEqual(bad_refs, [], f"Referencias rotas detectadas: {bad_refs}")
        self.assertEqual(text_measure_violations, [], f"Violaciones de medidas de texto: {text_measure_violations}")

        # Clausura transitiva de uso de medidas: usadas en visuales + referenciadas por otras medidas usadas
        used = set(used_direct)
        cambio = True
        while cambio:
            cambio = False
            for mname in list(used):
                dax = medidas[mname]["dax"]
                for ref_name in re.findall(r"\[([^\]]+)\]", dax):
                    if ref_name in medidas and ref_name not in used:
                        used.add(ref_name)
                        cambio = True

        unused_measures = sorted(set(medidas) - used)
        self.assertEqual(unused_measures, [], f"Medidas sin usar: {unused_measures}")

        # Todas las medidas FORMAT con $ incluyen sección negativa "-$ "
        format_violations: list[str] = []
        for mname, info in medidas.items():
            fmt = info["fmt"] or ""
            if "$" in fmt and "-\\$ " not in fmt and "-$ " not in fmt:
                format_violations.append(f"formatString sin negativo explícito en '{mname}': {fmt}")
            for fmt_lit in re.findall(r'FORMAT\s*\([^,]+,\s*"([^"]+)"', info["dax"]):
                if "$" in fmt_lit and "-$ " not in fmt_lit:
                    format_violations.append(f"FORMAT sin sección negativa '-$ ' en '{mname}': {fmt_lit}")
        self.assertEqual(format_violations, [], f"Formatos monetarios incompletos: {format_violations}")

    def test_pbip_v1_interacciones_slicers_y_sin_domingos(self) -> None:
        self.assertTrue(REPORT_DIR.is_dir(), f"Falta {REPORT_DIR}")
        pages_meta = json.loads((REPORT_DIR / "definition" / "pages" / "pages.json").read_text(encoding="utf-8"))

        partial_chart_interactions: list[str] = []
        simulador_encontrado = False
        slicers_dia_encontrados = 0

        for pid in pages_meta["pageOrder"]:
            pdir = REPORT_DIR / "definition" / "pages" / pid
            pjson = json.loads((pdir / "page.json").read_text(encoding="utf-8"))
            interacciones = pjson.get("visualInteractions", [])
            no_filter_pairs = {
                (it["source"], it["target"])
                for it in interacciones
                if it.get("type") == "NoFilter"
            }

            visuals = {}
            for vpath in sorted((pdir / "visuals").glob("*/visual.json")):
                vj = json.loads(vpath.read_text(encoding="utf-8"))
                visuals[vj["name"]] = vj

            data_visuals = [
                vname
                for vname, vj in visuals.items()
                if vj["visual"].get("query")
            ]
            for vname, vj in visuals.items():
                vtype = vj["visual"]["visualType"]
                if vname in data_visuals and vtype not in ("card", "slicer", "textbox", "actionButton"):
                    otros = [o for o in data_visuals if o != vname]
                    bloqueados = [o for o in otros if (vname, o) in no_filter_pairs]
                    if 0 < len(bloqueados) < len(otros):
                        partial_chart_interactions.append(
                            f"{pjson['displayName']}:{vname} ({vtype}) bloquea {len(bloqueados)}/{len(otros)}"
                        )

                if vtype == "slicer":
                    refs: list[tuple[str, str, str]] = []
                    _extraer_refs(vj["visual"].get("query", {}), refs)
                    cols_slicer = {(ent, prop) for kind, ent, prop in refs if kind == "Column"}

                    # Slicer simulador: strictSingleSelect = true y objects.general.filter = '50 de cada 100'
                    if any(ent == "Simulador" for ent, _ in cols_slicer):
                        simulador_encontrado = True
                        objs = vj["visual"].get("objects", {})
                        sel = objs.get("selection", [{}])[0].get("properties", {})
                        self.assertEqual(
                            sel.get("singleSelect", {}).get("expr", {}).get("Literal", {}).get("Value"),
                            "true",
                            "Slicer simulador debe tener singleSelect = true",
                        )
                        self.assertEqual(
                            sel.get("strictSingleSelect", {}).get("expr", {}).get("Literal", {}).get("Value"),
                            "true",
                            "Slicer simulador debe tener strictSingleSelect = true",
                        )
                        gen = objs.get("general", [{}])[0].get("properties", {})
                        self.assertIn("filter", gen, "Slicer simulador debe definir objects.general.filter")
                        gen_txt = json.dumps(gen["filter"], ensure_ascii=False)
                        self.assertIn("'50 de cada 100'", gen_txt)

                    # Cualquier slicer de Calendario[Día] excluye domingo
                    if ("Calendario", "Día") in cols_slicer:
                        slicers_dia_encontrados += 1
                        fcfg = vj.get("filterConfig", {}).get("filters", [])
                        self.assertTrue(
                            fcfg,
                            f"Slicer Calendario[Día] en {pjson['displayName']} debe tener filterConfig excluyendo domingo",
                        )
                        valores = [
                            val[0]["Literal"]["Value"].strip("'").lower()
                            for f in fcfg
                            for w in f.get("filter", {}).get("Where", [])
                            for val in w.get("Condition", {}).get("In", {}).get("Values", [])
                        ]
                        self.assertNotIn("domingo", valores, "Slicer Calendario[Día] no puede incluir domingo")
                        self.assertEqual(
                            set(valores),
                            {"lunes", "martes", "miércoles", "jueves", "viernes", "sábado"},
                        )

        self.assertEqual(
            partial_chart_interactions,
            [],
            f"Interacciones parciales de gráficos detectadas: {partial_chart_interactions}",
        )
        self.assertTrue(simulador_encontrado, "No se encontró slicer del simulador (tabla Simulador)")
        self.assertGreaterEqual(slicers_dia_encontrados, 1, "Debe existir al menos un slicer Calendario[Día] sin domingo")

        # P2-1 y P1-5: todo FORMAT en Medidas.tmdl fija idioma "es-ES" y Queda resta flete + re-despacho
        tmdl_med = (SM_DIR / "definition" / "tables" / "Medidas.tmdl").read_text(encoding="utf-8")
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
            self.assertIn('"es-ES"', call_body, f"FORMAT sin idioma es-ES en v1: FORMAT({call_body})")
            idx = end_p + 1
        self.assertGreater(format_count, 0, "Debe haber llamadas FORMAT en Medidas.tmdl v1")
        self.assertIn(
            "measure 'Queda' = [Margen comercial] - [Flete base] - [Costo de re-despacho]",
            tmdl_med,
            "Medida Queda en v1 debe restar [Flete base] y [Costo de re-despacho]",
        )
        # P2-9: partición M de Pedidos lee columnas de fórmula cacheadas del Excel
        tmdl_ped = (SM_DIR / "definition" / "tables" / "Pedidos.tmdl").read_text(encoding="utf-8")
        for col_f in ("flete_formula", "redespacho_formula", "queda_formula", "otif_formula"):
            self.assertIn(col_f, tmdl_ped, f"Pedidos.tmdl v1 debe leer columna con fórmula {col_f}")


if __name__ == "__main__":
    unittest.main()

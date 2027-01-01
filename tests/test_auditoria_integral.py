from __future__ import annotations

import json
from pathlib import Path
import re
import sys
import unittest

import openpyxl
from PIL import Image, ImageChops, ImageStat

RAIZ = Path(__file__).resolve().parents[1]
VISTAS_DIR = RAIZ / "vistas-previas"
SCRIPT_RENDER = RAIZ / "scripts" / "render_vistas.py"
EXCEL_ANIO1 = RAIZ / "01-planilla" / "Distribuidora_HornoSur_2025.xlsx"

MODELOS = [
    (
        "v1",
        RAIZ / "02-tablero-excel" / "scripts" / "armar_powerbi.py",
        RAIZ / "02-tablero-excel" / "powerbi" / "spec.json",
        RAIZ / "02-tablero-excel" / "powerbi" / "DistribuidoraExcel.Report",
        RAIZ / "02-tablero-excel" / "powerbi" / "DistribuidoraExcel.SemanticModel",
        ["resumen", "expedicion", "comercial"],
    ),
    (
        "v2",
        RAIZ / "04-tablero-sql" / "scripts" / "armar_powerbi.py",
        RAIZ / "04-tablero-sql" / "powerbi" / "spec.json",
        RAIZ / "04-tablero-sql" / "powerbi" / "DistribuidoraSQL.Report",
        RAIZ / "04-tablero-sql" / "powerbi" / "DistribuidoraSQL.SemanticModel",
        ["resumen", "expedicion", "comercial", "mejora"],
    ),
]

VISTAS_ESPERADAS = [
    (
        "v1-01-resumen.png",
        RAIZ
        / "02-tablero-excel"
        / "powerbi"
        / "DistribuidoraExcel.Report"
        / "StaticResources"
        / "RegisteredResources"
        / "fondo-resumen.png",
    ),
    (
        "v1-02-expedicion-y-otif.png",
        RAIZ
        / "02-tablero-excel"
        / "powerbi"
        / "DistribuidoraExcel.Report"
        / "StaticResources"
        / "RegisteredResources"
        / "fondo-expedicion.png",
    ),
    (
        "v1-03-comercial-y-clientes.png",
        RAIZ
        / "02-tablero-excel"
        / "powerbi"
        / "DistribuidoraExcel.Report"
        / "StaticResources"
        / "RegisteredResources"
        / "fondo-comercial.png",
    ),
    (
        "v2-01-resumen.png",
        RAIZ
        / "04-tablero-sql"
        / "powerbi"
        / "DistribuidoraSQL.Report"
        / "StaticResources"
        / "RegisteredResources"
        / "fondo-resumen.png",
    ),
    (
        "v2-02-expedicion-y-otif.png",
        RAIZ
        / "04-tablero-sql"
        / "powerbi"
        / "DistribuidoraSQL.Report"
        / "StaticResources"
        / "RegisteredResources"
        / "fondo-expedicion.png",
    ),
    (
        "v2-03-comercial-y-clientes.png",
        RAIZ
        / "04-tablero-sql"
        / "powerbi"
        / "DistribuidoraSQL.Report"
        / "StaticResources"
        / "RegisteredResources"
        / "fondo-comercial.png",
    ),
    (
        "v2-04-mejora-continua.png",
        RAIZ
        / "04-tablero-sql"
        / "powerbi"
        / "DistribuidoraSQL.Report"
        / "StaticResources"
        / "RegisteredResources"
        / "fondo-mejora.png",
    ),
]

PDFS_ESPERADOS = [
    ("distribuidora-v1-excel.pdf", 3),
    ("distribuidora-v2-sql.pdf", 4),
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


def _luminancia_relativa(hex_color: str) -> float:
    h = hex_color.strip().lstrip("#")
    rgb = [int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4)]

    def lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = (lin(c) for c in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contraste_wcag(c1: str, c2: str) -> float:
    l1, l2 = _luminancia_relativa(c1), _luminancia_relativa(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _contar_paginas_pdf(data: bytes) -> int:
    return len(re.findall(rb"/Type\s*/Page\b(?!s)", data))


def _punto_en_rect(px: float, py: float, rect: list[float]) -> bool:
    rx, ry, rw, rh = rect
    return rx - 2 <= px <= rx + rw + 2 and ry - 2 <= py <= ry + rh + 2


def _parsear_pt(tam: str) -> float:
    m = re.match(r"^\s*([0-9]+(?:\.[0-9]+)?)", str(tam))
    return float(m.group(1)) if m else 10.0


class TestAuditoriaIntegral(unittest.TestCase):
    def test_siete_vistas_previas_y_dos_pdf_generados(self) -> None:
        self.assertTrue(SCRIPT_RENDER.exists(), f"Falta {SCRIPT_RENDER}")
        render_src = SCRIPT_RENDER.read_text(encoding="utf-8")
        self.assertIn(
            "def renderizar_todo(",
            render_src,
            "scripts/render_vistas.py debe exponer renderizar_todo(raiz: Path) -> list[Path]",
        )
        low_src = render_src.lower()
        for term in TERMINOS_PROHIBIDOS:
            self.assertNotIn(term, low_src, f"Término prohibido '{term}' en {SCRIPT_RENDER}")

        self.assertTrue(VISTAS_DIR.is_dir(), f"Falta carpeta {VISTAS_DIR}")

        for png_name, fondo_path in VISTAS_ESPERADAS:
            png_path = VISTAS_DIR / png_name
            self.assertTrue(png_path.exists(), f"Falta vista previa PNG: {png_path}")
            self.assertGreater(png_path.stat().st_size, 10_000, f"{png_name} está vacío o corrupto")

            with Image.open(png_path) as im_vista:
                self.assertEqual(
                    im_vista.size,
                    (1920, 1080),
                    f"{png_name} debe medir 1920x1080 (actual: {im_vista.size})",
                )
                self.assertEqual(im_vista.mode, "RGB", f"{png_name} debe ser RGB")
                vista_rgb = im_vista.copy()

            # Debe ser visualmente distinto del fondo vacío (datos y gráficos realmente dibujados)
            with Image.open(fondo_path) as im_fondo:
                fondo_1080 = im_fondo.convert("RGB").resize((1920, 1080), Image.Resampling.LANCZOS)
                diff = ImageChops.difference(vista_rgb, fondo_1080)
                media_diff = sum(ImageStat.Stat(diff).mean) / 3.0
                self.assertGreater(
                    media_diff,
                    2.5,
                    f"{png_name} es casi idéntico al fondo vacío (diff={media_diff:.2f}); no se renderizaron los visuales",
                )

        for pdf_name, paginas_esperadas in PDFS_ESPERADOS:
            pdf_path = VISTAS_DIR / pdf_name
            self.assertTrue(pdf_path.exists(), f"Falta PDF consolidado: {pdf_path}")
            data = pdf_path.read_bytes()
            self.assertTrue(data.startswith(b"%PDF-"), f"{pdf_name} no tiene cabecera %PDF- válida")
            self.assertGreater(len(data), 20_000, f"{pdf_name} parece demasiado pequeño ({len(data)} bytes)")
            n_pags = _contar_paginas_pdf(data)
            self.assertEqual(
                n_pags,
                paginas_esperadas,
                f"{pdf_name} debe contener {paginas_esperadas} páginas (detectadas: {n_pags})",
            )

        # Verificar que mc_tabla formatea tasas desde conteos enteros brutos sin doble redondeo
        # (coincidiendo 1:1 con DAX Medidas.tmdl y el panel Lección Lean: 4,0% MVD y 22,1% CAN)
        scripts_dir = str(RAIZ / "scripts")
        if scripts_dir not in sys.path:
            sys.path.insert(0, scripts_dir)
        import render_vistas  # noqa: E402

        modelo = render_vistas._cargar_datos(RAIZ)
        mc_por_dep = {r["deposito"]: r for r in modelo["mejora_continua"]}
        fila_mvd = render_vistas._fila_mc(mc_por_dep["Montevideo"], pedidos=modelo["pedidos"])
        fila_can = render_vistas._fila_mc(mc_por_dep["Canelones"], pedidos=modelo["pedidos"])
        fila_tot = render_vistas._fila_mc(
            mc_por_dep["Total ambos depósitos"], pedidos=modelo["pedidos"], nombre_override="Total"
        )
        self.assertEqual(fila_mvd[3:7], ["74,6%", "92,7%", "21,0%", "4,0%"])
        self.assertEqual(fila_can[3:7], ["73,2%", "91,1%", "22,1%", "5,6%"])
        self.assertEqual(fila_tot[3:7], ["73,7%", "92,3%", "21,7%", "4,4%"])

    def test_contraste_wcag_aa_en_ambos_modelos(self) -> None:
        # Contraste del tono verde intermedio oficial BERITAN (#1D5A41 sobre crema y blanco)
        self.assertGreaterEqual(_contraste_wcag("#1D5A41", "#FFFAF4"), 7.5)
        self.assertGreaterEqual(_contraste_wcag("#1D5A41", "#FFFFFF"), 8.0)

        # Contraste de los elementos de marca en los fondos (menú lateral y sello superior)
        pares_marca = [
            ("CREMA sobre VERDE", "#FFFAF4", "#0F3828"),
            ("ARENA sobre VERDE", "#E3D5BA", "#0F3828"),
            ("ORO sobre VERDE", "#C7AB6E", "#0F3828"),
            ("TINTA sobre ORO", "#042315", "#C7AB6E"),
            ("TINTA sobre ARENA", "#042315", "#E3D5BA"),
            ("TINTA sobre CREMA", "#042315", "#FFFAF4"),
            ("TINTA sobre BLANCO", "#042315", "#FFFFFF"),
        ]
        for desc, fg, bg in pares_marca:
            ratio = _contraste_wcag(fg, bg)
            self.assertGreaterEqual(ratio, 4.5, f"Contraste WCAG AA insuficiente en {desc}: {ratio:.2f}:1")

        # Contraste bronce #8C7440 con texto claro falla WCAG AA (< 4.5:1): nunca debe usarse en medidas ni visuales
        self.assertLess(_contraste_wcag("#8C7440", "#FFFAF4"), 4.5)

        for etiqueta, _script_p, spec_path, report_dir, sm_dir, _pags in MODELOS:
            tema_path = report_dir / "StaticResources" / "RegisteredResources" / "TemaBeritan.json"
            self.assertTrue(tema_path.exists(), f"Falta TemaBeritan.json en {etiqueta}")
            tema = json.loads(tema_path.read_text(encoding="utf-8"))

            bg_main = tema["background"]
            bg_light = tema["backgroundLight"]
            self.assertIn("#1D5A41", tema["dataColors"], f"{etiqueta}: falta #1D5A41 en dataColors")

            for campo in ("foreground", "foregroundNeutralSecondary", "good", "bad"):
                ratio = _contraste_wcag(tema[campo], bg_main)
                self.assertGreaterEqual(
                    ratio,
                    4.5,
                    f"{etiqueta} TemaBeritan.{campo} ({tema[campo]}) sobre {bg_main}: {ratio:.2f}:1 < 4.5:1",
                )

            for cls_name, cls_def in tema.get("textClasses", {}).items():
                fg = cls_def["color"]
                fsize = float(cls_def.get("fontSize", 10))
                umbral = 3.0 if fsize >= 18.0 else 4.5
                for bg_label, bg_hex in (("background", bg_main), ("backgroundLight", bg_light)):
                    ratio = _contraste_wcag(fg, bg_hex)
                    self.assertGreaterEqual(
                        ratio,
                        umbral,
                        f"{etiqueta} textClasses.{cls_name} ({fg}) sobre {bg_label} ({bg_hex}): {ratio:.2f}:1 < {umbral}:1",
                    )

            # Estilos de tabla y ejes del tema
            t_styles = tema.get("visualStyles", {}).get("tableEx", {}).get("*", {})
            hdr_fg = t_styles["columnHeaders"][0]["fontColor"]["solid"]["color"]
            hdr_bg = t_styles["columnHeaders"][0]["backColor"]["solid"]["color"]
            self.assertGreaterEqual(_contraste_wcag(hdr_fg, hdr_bg), 4.5)
            val_fg = t_styles["values"][0]["fontColorPrimary"]["solid"]["color"]
            val_bg = t_styles["values"][0]["backColorPrimary"]["solid"]["color"]
            self.assertGreaterEqual(_contraste_wcag(val_fg, val_bg), 4.5)
            tot_fg = t_styles["total"][0]["fontColor"]["solid"]["color"]
            tot_bg = t_styles["total"][0]["backColor"]["solid"]["color"]
            self.assertGreaterEqual(_contraste_wcag(tot_fg, tot_bg), 4.5)

            star = tema.get("visualStyles", {}).get("*", {}).get("*", {})
            for comp in ("title", "categoryAxis", "valueAxis", "legend"):
                prop_key = "fontColor" if comp == "title" else "labelColor"
                fg_c = star[comp][0][prop_key]["solid"]["color"]
                self.assertGreaterEqual(
                    _contraste_wcag(fg_c, bg_main),
                    4.5,
                    f"{etiqueta} visualStyles.*.{comp} ({fg_c}) sobre {bg_main} < 4.5:1",
                )

            # Medidas.tmdl: jamás bronce #8C7440 emparejado con texto claro
            medidas_path = sm_dir / "definition" / "tables" / "Medidas.tmdl"
            self.assertTrue(medidas_path.exists(), f"Falta Medidas.tmdl en {etiqueta}")
            medidas_txt = medidas_path.read_text(encoding="utf-8")
            self.assertNotIn(
                "#8C7440",
                medidas_txt.upper(),
                f"{etiqueta} Medidas.tmdl no debe usar bronce #8C7440 (usar #1D5A41)",
            )

            # Auditar TODOS los visual.json de cada página contra su fondo real
            spec = json.loads(spec_path.read_text(encoding="utf-8"))
            osc_by_page = spec.get("osc", {})
            pages_meta = json.loads((report_dir / "definition" / "pages" / "pages.json").read_text(encoding="utf-8"))
            pag_id_por_hash = {
                p["nombre"]: p["id"] for p in spec.get("paginas", [])
            }

            for pid_hash in pages_meta["pageOrder"]:
                pdir = report_dir / "definition" / "pages" / pid_hash
                pjson = json.loads((pdir / "page.json").read_text(encoding="utf-8"))
                pid = pag_id_por_hash.get(pjson["displayName"], "")
                oscs = osc_by_page.get(pid, [])

                for vpath in sorted((pdir / "visuals").glob("*/visual.json")):
                    raw = vpath.read_text(encoding="utf-8")
                    self.assertNotIn(
                        "#8C7440",
                        raw.upper(),
                        f"{etiqueta} {pjson['displayName']}:{vpath.parent.name} no debe usar bronce #8C7440",
                    )
                    vj = json.loads(raw)
                    vtype = vj["visual"]["visualType"]
                    pos = vj["position"]
                    cx = float(pos["x"]) + float(pos["width"]) / 2.0
                    cy = float(pos["y"]) + float(pos["height"]) / 2.0
                    en_osc = any(_punto_en_rect(cx, cy, r) for r in oscs)

                    if vtype == "textbox":
                        bg_eff = "#0F3828" if en_osc else bg_light
                        paras = (
                            vj["visual"]
                            .get("objects", {})
                            .get("general", [{}])[0]
                            .get("properties", {})
                            .get("paragraphs", [])
                        )
                        for para in paras:
                            for run in para.get("textRuns", []):
                                style = run.get("textStyle", {})
                                fg_c = style.get("color", "#042315")
                                pt = _parsear_pt(style.get("fontSize", "10pt"))
                                bold = style.get("fontWeight") == "bold"
                                umbral = 3.0 if (pt >= 18.0 or (pt >= 14.0 and bold)) else 4.5
                                ratio = _contraste_wcag(fg_c, bg_eff)
                                self.assertGreaterEqual(
                                    ratio,
                                    umbral,
                                    f"{etiqueta} {pid} textbox ({fg_c} sobre {bg_eff}, {pt}pt): {ratio:.2f}:1 < {umbral}:1",
                                )
                    elif vtype == "card":
                        lbls = vj["visual"].get("objects", {}).get("labels", [{}])[0].get("properties", {})
                        color_lit = (
                            lbls.get("color", {})
                            .get("solid", {})
                            .get("color", {})
                            .get("expr", {})
                            .get("Literal", {})
                            .get("Value", "")
                            .strip("'")
                        )
                        if color_lit.startswith("#"):
                            fsize_raw = (
                                lbls.get("fontSize", {})
                                .get("expr", {})
                                .get("Literal", {})
                                .get("Value", "10D")
                                .rstrip("D")
                            )
                            fsize = float(fsize_raw)
                            umbral = 3.0 if fsize >= 18.0 else 4.5
                            ratio = _contraste_wcag(color_lit, bg_main)
                            self.assertGreaterEqual(
                                ratio,
                                umbral,
                                f"{etiqueta} {pid} card ({color_lit} sobre {bg_main}, {fsize}pt): {ratio:.2f}:1 < {umbral}:1",
                            )

    def test_aviso_distribuidora_inventada_en_siete_fondos_y_excel(self) -> None:
        fondos_verificados = 0
        for etiqueta, script_path, spec_path, report_dir, _sm_dir, paginas in MODELOS:
            self.assertTrue(script_path.exists(), f"Falta {script_path}")
            script_txt = script_path.read_text(encoding="utf-8")
            self.assertIn(
                "Distribuidora inventada",
                script_txt,
                f"{script_path} debe declarar 'Distribuidora inventada'",
            )

            spec = json.loads(spec_path.read_text(encoding="utf-8"))
            self.assertEqual(
                spec.get("negocio"),
                "Distribuidora inventada",
                f"{spec_path} debe declarar negocio == 'Distribuidora inventada'",
            )

            res_dir = report_dir / "StaticResources" / "RegisteredResources"
            for pid in paginas:
                fondo_path = res_dir / f"fondo-{pid}.png"
                self.assertTrue(fondo_path.exists(), f"Falta fondo obligatorio: {fondo_path}")
                self.assertGreater(fondo_path.stat().st_size, 5_000)
                with Image.open(fondo_path) as im:
                    self.assertEqual(
                        im.size,
                        (2560, 1440),
                        f"{fondo_path.name} ({etiqueta}) debe medir 2560x1440",
                    )
                    # Verificar que el sello superior derecho y el pie lateral tienen contenido dibujado
                    badge_crop = im.crop((2160, 28, 2514, 82))
                    pie_crop = im.crop((32, 1320, 350, 1428))
                    self.assertGreater(
                        max(ImageStat.Stat(badge_crop).stddev),
                        10.0,
                        f"Sello superior derecho vacío en {fondo_path}",
                    )
                    self.assertGreater(
                        max(ImageStat.Stat(pie_crop).stddev),
                        10.0,
                        f"Pie lateral vacío en {fondo_path}",
                    )
                fondos_verificados += 1

        self.assertEqual(fondos_verificados, 7, "Deben verificarse exactamente los 7 fondo-*.png (3 v1 + 4 v2)")

        # Verificar aviso en Portada_y_Resumen del Excel Año 1
        self.assertTrue(EXCEL_ANIO1.exists(), f"Falta {EXCEL_ANIO1}")
        wb = openpyxl.load_workbook(EXCEL_ANIO1, data_only=False)
        try:
            self.assertIn("Portada_y_Resumen", wb.sheetnames)
            ws = wb["Portada_y_Resumen"]
            textos = [
                str(cell.value)
                for row in ws.iter_rows(min_row=1, max_row=40)
                for cell in row
                if cell.value is not None
            ]
            self.assertTrue(
                any("distribuidora inventada" in t.lower() for t in textos),
                "Portada_y_Resumen en Distribuidora_HornoSur_2025.xlsx debe incluir el aviso 'Distribuidora inventada'",
            )
        finally:
            wb.close()


if __name__ == "__main__":
    unittest.main()

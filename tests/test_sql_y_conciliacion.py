from __future__ import annotations

import csv
from datetime import date, datetime, timedelta
from decimal import Decimal
import importlib.util
from pathlib import Path
import re
import sqlite3
import subprocess
import sys
import unicodedata
import unittest

RAIZ = Path(__file__).resolve().parents[1]
DIR_SQL = RAIZ / "03-salto-a-sql" / "sql"
DIR_RESULTADOS = RAIZ / "03-salto-a-sql" / "resultados"
RUTA_COMPROBAR = RAIZ / "03-salto-a-sql" / "scripts" / "comprobar.py"

SIETE_SQL = [
    "01_limpiar.sql",
    "02_controlar.sql",
    "03_resumen_y_crecimiento.sql",
    "04_expedicion_y_otif.sql",
    "05_comercial_y_retencion.sql",
    "06_por_que_se_rompio_el_excel.sql",
    "07_mejora_continua_antes_y_despues.sql",
]

SEIS_RESULTADOS = [
    "02_controlar.csv",
    "03_resumen_y_crecimiento.csv",
    "04_expedicion_y_otif.csv",
    "05_comercial_y_retencion.csv",
    "06_por_que_se_rompio_el_excel.csv",
    "07_mejora_continua_antes_y_despues.csv",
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

PATRON_FLOAT_LARGO = re.compile(r"^-?\d+\.\d{3,}$")
PATRON_PUNTO_CERO = re.compile(r"^-?\d+\.0$")
PATRON_ENTERO = re.compile(r"^-?\d+$")


def cargar_modulo_comprobar():
    if not RUTA_COMPROBAR.exists():
        raise FileNotFoundError(f"No existe {RUTA_COMPROBAR}")
    spec = importlib.util.spec_from_file_location("comprobar_horno_sur", RUTA_COMPROBAR)
    assert spec is not None and spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def es_columna_entera(nombre: str) -> bool:
    low = nombre.lower()
    if any(suf in low for suf in ("_pct", "_pp", "tasa", "promedio", "medio", "estimad", "ratio", "var_", "ahorro", "costo", "venta", "margen", "flete", "queda", "importe", "diferencia")):
        return False
    return low in {
        "anio",
        "pedidos",
        "pedidos_antes",
        "pedidos_despues",
        "lineas",
        "lineas_venta",
        "clientes",
        "clientes_activos",
        "clientes_evaluables",
        "clientes_abandonan",
        "clientes_retenidos",
        "remitos",
        "viajes_extra",
        "entregas_parciales",
        "parciales",
        "parciales_antes",
        "parciales_despues",
        "pedidos_otif",
        "otif",
        "post_15",
        "pedidos_post_15",
        "post_15_fuera_regla",
        "notas_credito",
        "depositos",
        "vendedores",
        "filas_crudas",
        "filas_limpias",
        "filas_descartadas",
        "descartes_prueba",
        "descartes_duplicado",
        "pedidos_con_queda_negativa",
        "orden_tramo",
        "meses_activos",
    }


class TestSqlYConciliacion(unittest.TestCase):
    def test_siete_sql_presentes_con_assert_y_lead(self) -> None:
        contenidos: dict[str, str] = {}
        for nombre in SIETE_SQL:
            ruta = DIR_SQL / nombre
            self.assertTrue(ruta.exists(), f"Falta consulta SQL: {ruta}")
            texto = ruta.read_text(encoding="utf-8")
            self.assertGreater(len(texto.strip()), 200, f"Consulta SQL vacía o incompleta: {nombre}")
            low = texto.lower()
            for prohibido in TERMINOS_PROHIBIDOS:
                self.assertNotIn(prohibido, low, f"Término prohibido '{prohibido}' en {nombre}")
            contenidos[nombre] = texto

        sql_01 = contenidos["01_limpiar.sql"]
        sql_01_up = sql_01.upper()
        self.assertIn("CREATE SCHEMA IF NOT EXISTS DISTRIBUIDORA", sql_01_up)
        self.assertIn("LEAD(", sql_01_up, "01_limpiar.sql debe calcular vigencias de precio con LEAD")
        self.assertIn("SAFE_CAST(", sql_01_up, "01_limpiar.sql debe usar SAFE_CAST")
        self.assertIn("ROW_NUMBER()", sql_01_up, "01_limpiar.sql debe deduplicar con ROW_NUMBER()")
        self.assertIn("motivo_descarte", sql_01.lower(), "01_limpiar.sql debe registrar motivo_descarte")
        self.assertIn("crudo_notas_credito", sql_01.lower(), "01_limpiar.sql debe procesar crudo_notas_credito")
        self.assertIn("importe_venta_nc", sql_01.lower(), "01_limpiar.sql debe revertir Venta desde notas de crédito")
        self.assertIn("importe_costo_nc", sql_01.lower(), "01_limpiar.sql debe revertir Costo desde notas de crédito")
        self.assertIn("fecha_pedido", sql_01.lower(), "01_limpiar.sql debe imputar NC sobre fecha_pedido")
        self.assertNotIn(
            "THEN EXISTS",
            sql_01_up,
            "01_limpiar.sql debe evitar subconsultas correlacionadas THEN EXISTS en retencion_clientes (usar LEFT JOIN descorrelacionado)",
        )
        self.assertIn(
            "LEFT JOIN DISTRIBUIDORA.PEDIDOS AS P2",
            sql_01_up,
            "01_limpiar.sql debe calcular reordeno_45d mediante LEFT JOIN descorrelacionado sobre distribuidora.pedidos",
        )

        # Tablas lógicas requeridas para Task 4 (Tablero v2 BigQuery)
        for tabla in (
            "distribuidora.descartes",
            "distribuidora.productos",
            "distribuidora.clientes",
            "distribuidora.pedidos",
            "distribuidora.lineas_venta",
            "distribuidora.remitos",
            "distribuidora.retencion_clientes",
            "distribuidora.mejora_continua",
        ):
            self.assertIn(
                tabla,
                sql_01.lower(),
                f"01_limpiar.sql debe crear la tabla lógica {tabla}",
            )

        # 02_controlar.sql: ASSERT de integridad y conciliación Año 1
        sql_02 = contenidos["02_controlar.sql"]
        assert_count = len(re.findall(r"\bASSERT\s*\(", sql_02, flags=re.IGNORECASE))
        self.assertGreaterEqual(assert_count, 10, "02_controlar.sql debe incluir múltiples ASSERT de integridad y conciliación")
        for cifra_anio1 in ("1749", "18898960.00", "14574904.90", "4324055.10", "766040.00", "168760.00", "3389255.10", "1441", "241"):
            self.assertIn(cifra_anio1, sql_02, f"02_controlar.sql debe conciliar cifra de control Año 1: {cifra_anio1}")

        # SAFE_DIVIDE presente en consultas analíticas (protege pedidos 2026 con venta_neta == 0)
        for nombre in SIETE_SQL[2:]:
            self.assertIn("SAFE_DIVIDE(", contenidos[nombre].upper(), f"{nombre} debe usar SAFE_DIVIDE para evitar división por cero")

        # 07: ahorro estimado solo sobre re-despachos evitados (sin monetizar retención)
        sql_07_low = contenidos["07_mejora_continua_antes_y_despues.sql"].lower()
        self.assertIn("ahorro_estimado_redespacho", sql_07_low)
        self.assertIn("estimaci", sql_07_low)

    def test_comprobar_concilia_excel_vs_sql_al_peso(self) -> None:
        self.assertTrue(RUTA_COMPROBAR.exists(), f"Falta script {RUTA_COMPROBAR}")

        proc = subprocess.run(
            [sys.executable, str(RUTA_COMPROBAR)],
            cwd=str(RAIZ),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(
            proc.returncode,
            0,
            f"comprobar.py falló (rc={proc.returncode}):\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}",
        )
        self.assertIn("Todo coincide", proc.stdout)

        mod = cargar_modulo_comprobar()
        resultado = mod.ejecutar_controles(escribir_resultados=False)
        self.assertIsInstance(resultado, dict)
        self.assertTrue(resultado.get("ok"), f"Controles fallaron: {resultado}")

        conc = resultado["conciliacion_anio1"]
        metricas_obligatorias = [
            "venta",
            "costo",
            "margen_comercial",
            "flete_base",
            "costo_redespacho",
            "queda",
            "pedidos",
            "otif",
            "entregas_parciales",
        ]
        for metrica in metricas_obligatorias:
            self.assertIn(metrica, conc, f"Falta métrica '{metrica}' en conciliacion_anio1")
            item = conc[metrica]
            self.assertEqual(
                item["excel"],
                item["sql"],
                f"Desajuste Excel vs SQL en {metrica}: excel={item['excel']} vs sql={item['sql']}",
            )
            self.assertEqual(
                item["diferencia"],
                Decimal("0.00"),
                f"Diferencia no nula en {metrica}: {item['diferencia']}",
            )

        # Conciliación mensual de 2025 (12 meses exactos)
        conc_mensual = resultado.get("conciliacion_mensual_2025", [])
        self.assertEqual(len(conc_mensual), 12)
        for fila_mes in conc_mensual:
            self.assertEqual(fila_mes["diferencia_venta"], Decimal("0.00"))
            self.assertEqual(fila_mes["diferencia_queda"], Decimal("0.00"))
            self.assertEqual(fila_mes["diferencia_pedidos"], 0)

    def test_retencion_45d_anio1_inmutable(self) -> None:
        mod = cargar_modulo_comprobar()
        datos = mod.construir_modelo_limpio(RAIZ)
        pedidos_todos = datos["pedidos"]
        pedidos_2025 = [p for p in pedidos_todos if p["anio"] == 2025]

        ret_solo_2025 = mod.calcular_retencion_45d(pedidos_2025, datos["clientes"])
        ret_24m = mod.calcular_retencion_45d(pedidos_todos, datos["clientes"])
        ret_2025_desde_24m = [r for r in ret_24m if r["anio"] == 2025]

        self.assertEqual(len(ret_solo_2025), 60)
        self.assertEqual(
            ret_solo_2025,
            ret_2025_desde_24m,
            "La tabla retencion_clientes del Año 1 (2025) cambió al agregar 2026",
        )

        res_solo_2025 = mod.resumir_retencion_45d(ret_solo_2025)
        res_2025_desde_24m = mod.resumir_retencion_45d(ret_2025_desde_24m)
        self.assertEqual(
            res_solo_2025,
            res_2025_desde_24m,
            "Los porcentajes y conteos de retención 45d de 2025 deben ser idénticos en v1 y v2",
        )

        # Señal comercial robusta en ambos años: >= 2 parciales >= 2x abandono que 0 parciales
        res_por_anio = mod.resumir_retencion_45d(ret_24m)
        for anio in (2025, 2026):
            mapa = {r["tramo_parciales"]: r for r in res_por_anio if r["anio"] == anio}
            self.assertIn("0 parciales", mapa)
            self.assertIn("2 o más parciales", mapa)
            t0 = mapa["0 parciales"]["tasa_abandono_45d_pct"]
            t2 = mapa["2 o más parciales"]["tasa_abandono_45d_pct"]
            self.assertGreater(t2, Decimal("25.00"), f"Abandono >=2 parciales muy bajo en {anio}: {t2}%")
            self.assertGreaterEqual(
                t2,
                max(t0 * Decimal("2"), Decimal("25.00")),
                f"Abandono >=2 parciales debe ser >= 2x vs 0 parciales en {anio}: t0={t0}%, t2={t2}%",
            )

    def test_resultados_csv_sin_ruido_float_ni_punto_cero(self) -> None:
        for nombre in SEIS_RESULTADOS:
            ruta = DIR_RESULTADOS / nombre
            self.assertTrue(ruta.exists(), f"Falta archivo de resultados CSV: {ruta}")
            with ruta.open("r", encoding="utf-8", newline="") as f:
                reader = csv.DictReader(f)
                self.assertIsNotNone(reader.fieldnames, f"Sin encabezados en {nombre}")
                filas = list(reader)
            self.assertGreater(len(filas), 0, f"CSV vacío: {nombre}")

            for idx_fila, fila in enumerate(filas, start=2):
                for col, val in fila.items():
                    self.assertIsNotNone(val, f"Celda None en {nombre} fila {idx_fila} col {col}")
                    s = val.strip()
                    low = s.lower()
                    for prohibido in TERMINOS_PROHIBIDOS:
                        self.assertNotIn(prohibido, low, f"Término prohibido '{prohibido}' en {nombre}")
                    self.assertNotIn(low, {"nan", "none", "inf", "-inf"}, f"Valor inválido '{s}' en {nombre} fila {idx_fila} col {col}")
                    self.assertIsNone(
                        PATRON_FLOAT_LARGO.match(s),
                        f"Float con >2 decimales '{s}' en {nombre} fila {idx_fila} col {col}",
                    )
                    self.assertIsNone(
                        PATRON_PUNTO_CERO.match(s),
                        f"Entero exportado como .0 ('{s}') en {nombre} fila {idx_fila} col {col}",
                    )
                    if s != "" and es_columna_entera(col):
                        self.assertIsNotNone(
                            PATRON_ENTERO.match(s),
                            f"Columna entera '{col}' tiene valor no entero '{s}' en {nombre} fila {idx_fila}",
                        )

    def test_sql_ejecutado_en_sqlite_pasa_asserts_y_cierra_resultados(self) -> None:
        """Ejecuta las 7 consultas adaptadas a SQLite (01 a 07) sobre los 7 crudos y compara valores contra resultados/*.csv."""
        sql01 = (DIR_SQL / "01_limpiar.sql").read_text(encoding="utf-8")
        sql02 = (DIR_SQL / "02_controlar.sql").read_text(encoding="utf-8")
        sql06 = (DIR_SQL / "06_por_que_se_rompio_el_excel.sql").read_text(encoding="utf-8")

        # Reglas estructurales de auditoría (P1-5, P3-6, P3-7, P3-8)
        self.assertIn("SAFE.PARSE_TIME('%H:%M'", sql01)
        self.assertIn("rn_exacto", sql01)
        self.assertIn("rn_clave", sql01)
        self.assertIn("PARTITION BY es_prueba, nro_nc", sql01)
        self.assertIn("distribuidora.retencion_clientes", sql02)

        def _sin_tilde(s):
            if s is None:
                return None
            norm = unicodedata.normalize("NFD", re.sub(r"\s+", " ", str(s).strip()))
            return "".join(ch for ch in norm if unicodedata.category(ch) != "Mn")

        def _parse_fecha(fmt, s):
            if s is None:
                return None
            s = str(s).strip()
            try:
                return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
            except ValueError:
                return None

        def _parse_hora(s):
            if s is None:
                return None
            s = str(s).strip()
            m = re.match(r"^(\d{1,2}):(\d{2})$", s)
            if not m:
                return None
            hh, mm = int(m.group(1)), int(m.group(2))
            if not (0 <= hh <= 23 and 0 <= mm <= 59):
                return None
            return f"{hh:02d}:{mm:02d}"

        def _to_num(s):
            if s is None:
                return None
            t = str(s).strip().replace(",", ".")
            if not t:
                return None
            try:
                return float(t)
            except ValueError:
                return None

        def _to_int(v):
            if v is None:
                return None
            try:
                return int(round(float(v)))
            except (ValueError, TypeError):
                return None

        def _date_shift(d, days):
            if d is None:
                return None
            return (date.fromisoformat(str(d)) + timedelta(days=int(days))).isoformat()

        def _extract_year(d):
            return int(str(d)[:4]) if d else None

        def _extract_dow(d):
            if not d:
                return None
            # BigQuery DAYOFWEEK: Sunday=1 .. Saturday=7
            wd = date.fromisoformat(str(d)).weekday()  # Mon=0..Sun=6
            return 1 if wd == 6 else wd + 2

        def _date_ymd(y, m, d):
            return date(int(y), int(m), int(d)).isoformat()

        def _bq_a_sqlite(sql_txt: str) -> str:
            s = re.sub(r"--[^\n]*", "", sql_txt)
            s = re.sub(r"CREATE SCHEMA IF NOT EXISTS\s+\w+\s*;", "", s, flags=re.IGNORECASE)
            s = s.replace("distribuidora.", "")
            s = re.sub(r"CREATE\s+OR\s+REPLACE\s+TABLE\s+(\w+)\s+AS", r"DROP TABLE IF EXISTS \1; CREATE TABLE \1 AS", s, flags=re.IGNORECASE)
            s = re.sub(r"CREATE\s+TEMP\s+TABLE\s+(\w+)\s+AS", r"DROP TABLE IF EXISTS \1; CREATE TEMP TABLE \1 AS", s, flags=re.IGNORECASE)
            s = re.sub(r"NUMERIC\s+'([^']+)'", r"\1", s)
            s = re.sub(r"DATE\s+'([^']+)'", r"'\1'", s)
            s = re.sub(r"TIME\s+'(\d{2}:\d{2}):\d{2}'", r"'\1'", s)
            s = re.sub(r"\bTRUE\b", "1", s)
            s = re.sub(r"\bFALSE\b", "0", s)
            s = re.sub(r"REGEXP_REPLACE\s*\(\s*NORMALIZE\s*\(\s*REGEXP_REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*r'\\s\+'\s*,\s*' '\s*\)\s*,\s*NFD\s*\)\s*,\s*r'\\pM'\s*,\s*''\s*\)", r"BQ_SINTILDE(\1)", s)
            s = re.sub(r"REGEXP_REPLACE\s*\(\s*NORMALIZE\s*\(\s*REGEXP_REPLACE\s*\(\s*TRIM\s*\(\s*COALESCE\s*\(([^,]+),\s*''\s*\)\s*\)\s*,\s*r'\\s\+'\s*,\s*' '\s*\)\s*,\s*NFD\s*\)\s*,\s*r'\\pM'\s*,\s*''\s*\)", r"BQ_SINTILDE(COALESCE(\1, ''))", s)
            s = re.sub(r"REGEXP_REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*r'\\s\+'\s*,\s*' '\s*\)", r"BQ_ESP(\1)", s)
            s = re.sub(r"SAFE\.PARSE_DATE\s*\(\s*'([^']+)'\s*,\s*TRIM\s*\(([^)]+)\)\s*\)", r"BQ_PARSE_DATE('\1', \2)", s)
            s = re.sub(r"FORMAT_TIME\s*\(\s*'%H:%M'\s*,\s*SAFE\.PARSE_TIME\s*\(\s*'%H:%M'\s*,\s*TRIM\s*\(([^)]+)\)\s*\)\s*\)", r"BQ_PARSE_TIME(\1)", s)
            s = re.sub(r"SAFE\.PARSE_TIME\s*\(\s*'%H:%M'\s*,\s*TRIM\s*\(([^)]+)\)\s*\)", r"BQ_PARSE_TIME(\1)", s)
            s = re.sub(r"FORMAT_DATE\s*\(\s*'%Y-%m'\s*,\s*([^)]+)\)", r"substr(\1, 1, 7)", s)
            s = re.sub(r"EXTRACT\s*\(\s*YEAR\s+FROM\s+([^)]+)\)", r"BQ_YEAR(\1)", s)
            s = re.sub(r"EXTRACT\s*\(\s*DAYOFWEEK\s+FROM\s+([^)]+)\)", r"BQ_DOW(\1)", s)
            s = re.sub(r"DATE\s*\(\s*([^,]+),\s*(\d+),\s*(\d+)\s*\)", r"BQ_DATE_YMD(\1, \2, \3)", s)
            s = re.sub(
                r"DATE_ADD\s*\(\s*([^,]+),\s*INTERVAL\s+IF\s*\(\s*BQ_DOW\s*\(([^)]+)\)\s*=\s*7\s*,\s*2\s*,\s*1\s*\)\s+DAY\s*\)",
                r"BQ_DATE_SHIFT(\1, IIF(BQ_DOW(\2) = 7, 2, 1))",
                s,
            )
            s = re.sub(r"DATE_ADD\s*\(\s*(BQ_DATE_YMD\([^)]+\)|[^,]+),\s*INTERVAL\s+(\d+)\s+DAY\s*\)", r"BQ_DATE_SHIFT(\1, \2)", s)
            s = re.sub(r"DATE_SUB\s*\(\s*(BQ_DATE_YMD\([^)]+\)|[^,]+),\s*INTERVAL\s+(\d+)\s+DAY\s*\)", r"BQ_DATE_SHIFT(\1, -\2)", s)
            s = re.sub(r"SAFE_CAST\s*\(\s*ROUND\s*\(\s*SAFE_CAST\s*\(\s*REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*','\s*,\s*'\.'\s*\)\s*AS\s+NUMERIC\s*\)\s*,\s*0\s*\)\s*AS\s+INT64\s*\)", r"BQ_INT(BQ_NUM(\1))", s)
            s = re.sub(r"SAFE_CAST\s*\(\s*REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*','\s*,\s*'\.'\s*\)\s*AS\s+NUMERIC\s*\)", r"BQ_NUM(\1)", s)
            s = re.sub(r"CAST\s*\(\s*([^()]+?)\s+AS\s+NUMERIC\s*\)", r"CAST(\1 AS REAL)", s)
            s = re.sub(r"CAST\s*\(\s*([^()]+?)\s+AS\s+INT64\s*\)", r"CAST(\1 AS INTEGER)", s)
            s = re.sub(r"CAST\s*\(\s*([^()]+?)\s+AS\s+STRING\s*\)", r"CAST(\1 AS TEXT)", s)
            s = re.sub(r"CONTAINS_SUBSTR\s*\(\s*UPPER\s*\(\s*COALESCE\s*\(([^,]+),\s*''\s*\)\s*\)\s*,\s*'([^']+)'\s*\)", r"(instr(UPPER(COALESCE(\1, '')), '\2') > 0)", s)
            s = re.sub(r"COUNTIF\s*\(([^)]+)\)", r"COALESCE(SUM(CASE WHEN \1 THEN 1 ELSE 0 END), 0)", s)
            s = re.sub(r"LOGICAL_AND\s*\(([^)]+)\)", r"MIN(CASE WHEN \1 THEN 1 ELSE 0 END)", s)
            s = re.sub(r"LOGICAL_OR\s*\(([^)]+)\)", r"MAX(CASE WHEN \1 THEN 1 ELSE 0 END)", s)
            s = re.sub(r"ANY_VALUE\s*\(([^)]+)\)", r"MAX(\1)", s)
            s = re.sub(r"ARRAY_AGG\s*\(\s*([^)]+?)\s+ORDER\s+BY[^)]+\)\s*\[OFFSET\(0\)\]", r"MIN(\1)", s)
            s = re.sub(r"SAFE_DIVIDE\s*\(", "BQ_SAFE_DIV(", s)
            s = re.sub(r"CONCAT\s*\(", "BQ_CONCAT(", s)
            s = re.sub(r"\bIF\s*\(", "IIF(", s)
            return s

        con = sqlite3.connect(":memory:")
        con.create_function("BQ_SINTILDE", 1, _sin_tilde)
        con.create_function("BQ_ESP", 1, lambda x: re.sub(r"\s+", " ", str(x).strip()) if x is not None else None)
        con.create_function("BQ_PARSE_DATE", 2, _parse_fecha)
        con.create_function("BQ_PARSE_TIME", 1, _parse_hora)
        con.create_function("BQ_NUM", 1, _to_num)
        con.create_function("BQ_INT", 1, _to_int)
        con.create_function("BQ_YEAR", 1, _extract_year)
        con.create_function("BQ_DOW", 1, _extract_dow)
        con.create_function("BQ_DATE_SHIFT", 2, _date_shift)
        con.create_function("BQ_DATE_YMD", 3, _date_ymd)
        con.create_function("BQ_SAFE_DIV", 2, lambda a, b: (float(a) / float(b)) if (a is not None and b not in (None, 0, 0.0)) else None)
        con.create_function("BQ_CONCAT", -1, lambda *args: "".join("" if a is None else str(a) for a in args))

        # Cargar los 7 CSV crudos exactamente como strings
        dir_crudo = RAIZ / "03-salto-a-sql" / "datos" / "crudo"
        for csv_path in sorted(dir_crudo.glob("crudo_*.csv")):
            tname = csv_path.stem
            with csv_path.open("r", encoding="utf-8", newline="") as f:
                rd = csv.reader(f)
                hdr = next(rd)
                cols_sql = ", ".join(f'"{c}" TEXT' for c in hdr)
                con.execute(f'CREATE TABLE "{tname}" ({cols_sql})')
                ph = ", ".join(["?"] * len(hdr))
                con.executemany(f'INSERT INTO "{tname}" VALUES ({ph})', rd)

        # Ejecutar 01_limpiar.sql completo en SQLite
        con.executescript(_bq_a_sqlite(sql01))

        # Ejecutar cada ASSERT real de 02_controlar.sql y verificar que todos pasan (19 ASSERT)
        asserts = re.findall(r"ASSERT\s*\((.*?)\)\s*AS\s*'([^']+)'\s*;", sql02, flags=re.DOTALL | re.IGNORECASE)
        self.assertGreaterEqual(len(asserts), 19, f"Se esperaban >= 19 ASSERT en 02_controlar.sql, hay {len(asserts)}")
        for idx_a, (expr_sql, msg_a) in enumerate(asserts, start=1):
            q = _bq_a_sqlite(expr_sql.strip()).strip()
            if not q.upper().startswith("SELECT"):
                q = f"SELECT ({q})"
            val = con.execute(q).fetchone()[0]
            self.assertEqual(val, 1, f"ASSERT #{idx_a} falló al ejecutar SQL real: {msg_a}")

        # Verificar las 6 consultas analíticas y de control (02 a 07) adaptadas a SQLite:
        # compara cantidad de filas, columnas y CADA VALOR contra resultados/02..07_*.csv (N-2)
        def _comparar_tabla_contra_csv(nombre_csv: str, cols_sql: list[str], rows_sql: list[tuple]) -> None:
            with (DIR_RESULTADOS / nombre_csv).open("r", encoding="utf-8", newline="") as f:
                rd = csv.DictReader(f)
                cols_csv = list(rd.fieldnames or [])
                rows_csv = list(rd)
            self.assertEqual(cols_sql, cols_csv, f"Columnas distintas en {nombre_csv}: {cols_sql} vs {cols_csv}")
            self.assertEqual(
                len(rows_sql),
                len(rows_csv),
                f"Filas distintas en {nombre_csv}: SQL={len(rows_sql)} vs CSV={len(rows_csv)}",
            )
            for idx_r, (r_sql, r_csv) in enumerate(zip(rows_sql, rows_csv), start=1):
                for idx_c, col in enumerate(cols_csv):
                    v_sql = r_sql[idx_c]
                    v_csv = r_csv[col]
                    if re.match(r"^-?\d+(\.\d+)?$", v_csv):
                        self.assertIsNotNone(v_sql, f"{nombre_csv} fila {idx_r} col {col}: SQL devolvió NULL vs {v_csv}")
                        diff = abs(float(v_sql) - float(v_csv))
                        self.assertLessEqual(
                            diff,
                            0.011,
                            f"{nombre_csv} fila {idx_r} col {col}: SQL={v_sql} vs CSV={v_csv} (diff={diff})",
                        )
                    else:
                        self.assertEqual(
                            "" if v_sql is None else str(v_sql),
                            v_csv,
                            f"{nombre_csv} fila {idx_r} col {col}: SQL={v_sql!r} vs CSV={v_csv!r}",
                        )

        consultas_a_comparar = [
            ("02_controlar.csv", sql02[sql02.rfind("WITH anio1 AS") :]),
            ("03_resumen_y_crecimiento.csv", (DIR_SQL / "03_resumen_y_crecimiento.sql").read_text(encoding="utf-8")),
            ("04_expedicion_y_otif.sql", (DIR_SQL / "04_expedicion_y_otif.sql").read_text(encoding="utf-8")),
            ("05_comercial_y_retencion.csv", (DIR_SQL / "05_comercial_y_retencion.sql").read_text(encoding="utf-8")),
            ("06_por_que_se_rompio_el_excel.csv", sql06),
            ("07_mejora_continua_antes_y_despues.csv", (DIR_SQL / "07_mejora_continua_antes_y_despues.sql").read_text(encoding="utf-8")),
        ]
        for nombre_csv, sql_q in consultas_a_comparar:
            csv_real = nombre_csv.replace(".sql", ".csv")
            cur = con.execute(_bq_a_sqlite(sql_q))
            cols_sql = [d[0] for d in cur.description]
            rows_sql = cur.fetchall()
            _comparar_tabla_contra_csv(csv_real, cols_sql, rows_sql)
        con.close()

    def test_n1_duplicados_exactos_sobreviven_si_empates_se_ordenan_al_reves(self) -> None:
        """Verifica N-1 en stg_pedidos y stg_notas_credito: nunca se pierden ambas copias aunque los empates se ordenen al revés."""
        sql01 = (DIR_SQL / "01_limpiar.sql").read_text(encoding="utf-8")

        def _extraer_bloque(nombre_tabla: str) -> str:
            m = re.search(
                rf"CREATE TEMP TABLE {nombre_tabla} AS\s+(.*?);",
                sql01,
                flags=re.DOTALL,
            )
            self.assertIsNotNone(m, f"No se encontró CREATE TEMP TABLE {nombre_tabla} en 01_limpiar.sql")
            return m.group(1)

        def _probar_orden_invertido(nombre_tabla: str, tabla_cruda: str, cols: list[str], filas: list[tuple]) -> dict[str, int]:
            bloque = _extraer_bloque(nombre_tabla)
            # Confirmar estructuralmente que rn_clave está en un segundo CTE (por_clave) particionando por rn_exacto
            self.assertIn("por_clave AS", bloque, f"{nombre_tabla} debe separar por_clave en una segunda CTE")
            self.assertIn("rn_exacto", bloque[bloque.index("por_clave AS") :], f"{nombre_tabla}: por_clave debe incluir rn_exacto en PARTITION BY")

            # Adaptar el bloque real a SQLite e inyectar orden opuesto en los empates: _seq ASC en rn_exacto, _seq DESC en rn_clave
            s = re.sub(r"--[^\n]*", "", bloque).replace("distribuidora.", "")
            s = re.sub(r"REGEXP_REPLACE\s*\(\s*NORMALIZE\s*\(\s*REGEXP_REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*r'\\s\+'\s*,\s*' '\s*\)\s*,\s*NFD\s*\)\s*,\s*r'\\pM'\s*,\s*''\s*\)", r"BQ_SINTILDE(\1)", s)
            s = re.sub(r"REGEXP_REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*r'\\s\+'\s*,\s*' '\s*\)", r"TRIM(\1)", s)
            s = re.sub(r"SAFE\.PARSE_DATE\s*\(\s*'([^']+)'\s*,\s*TRIM\s*\(([^)]+)\)\s*\)", r"BQ_PARSE_DATE('\1', \2)", s)
            s = re.sub(r"FORMAT_TIME\s*\(\s*'%H:%M'\s*,\s*SAFE\.PARSE_TIME\s*\(\s*'%H:%M'\s*,\s*TRIM\s*\(([^)]+)\)\s*\)\s*\)", r"BQ_PARSE_TIME(\1)", s)
            s = re.sub(r"SAFE\.PARSE_TIME\s*\(\s*'%H:%M'\s*,\s*TRIM\s*\(([^)]+)\)\s*\)", r"BQ_PARSE_TIME(\1)", s)
            s = re.sub(r"SAFE_CAST\s*\(\s*ROUND\s*\(\s*SAFE_CAST\s*\(\s*REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*','\s*,\s*'\.'\s*\)\s*AS\s+NUMERIC\s*\)\s*,\s*0\s*\)\s*AS\s+INT64\s*\)", r"CAST(ROUND(CAST(REPLACE(TRIM(\1), ',', '.') AS REAL), 0) AS INTEGER)", s)
            s = re.sub(r"SAFE_CAST\s*\(\s*REPLACE\s*\(\s*TRIM\s*\(([^)]+)\)\s*,\s*','\s*,\s*'\.'\s*\)\s*AS\s+NUMERIC\s*\)", r"CAST(REPLACE(TRIM(\1), ',', '.') AS REAL)", s)
            s = re.sub(r"CONTAINS_SUBSTR\s*\(\s*UPPER\s*\(\s*COALESCE\s*\(([^,]+),\s*''\s*\)\s*\)\s*,\s*'([^']+)'\s*\)", r"(instr(UPPER(COALESCE(\1, '')), '\2') > 0)", s)
            # Propagar _seq desde base y forzar empates en orden opuesto en rn_exacto vs rn_clave
            s = s.replace("WITH base AS (\n  SELECT", "WITH base AS (\n  SELECT\n    _seq,", 1)
            s = re.sub(r"(ORDER BY[^\n]+)\n(\s*\)\s+AS\s+rn_exacto)", r"\1, _seq ASC\n\2", s)
            s = re.sub(r"(ORDER BY[^\n]+)\n(\s*\)\s+AS\s+rn_clave)", r"\1, _seq DESC\n\2", s)

            con = sqlite3.connect(":memory:")
            con.create_function(
                "BQ_SINTILDE",
                1,
                lambda x: None if x is None else "".join(ch for ch in unicodedata.normalize("NFD", re.sub(r"\s+", " ", str(x).strip())) if unicodedata.category(ch) != "Mn"),
            )
            con.create_function(
                "BQ_PARSE_DATE",
                2,
                lambda fmt, x: (
                    None
                    if x is None
                    else (
                        lambda txt: (
                            datetime.strptime(txt, fmt).strftime("%Y-%m-%d")
                            if (fmt == "%Y-%m-%d" and re.match(r"^\d{4}-\d{2}-\d{2}$", txt))
                            or (fmt == "%d/%m/%Y" and re.match(r"^\d{2}/\d{2}/\d{4}$", txt))
                            else None
                        )
                    )(str(x).strip())
                ),
            )
            con.create_function(
                "BQ_PARSE_TIME",
                1,
                lambda x: str(x).strip() if x and re.match(r"^\d{2}:\d{2}$", str(x).strip()) else None,
            )
            cols_def = ", ".join(['"_seq" INTEGER'] + [f'"{c}" TEXT' for c in cols])
            con.execute(f'CREATE TABLE "{tabla_cruda}" ({cols_def})')
            ph = ", ".join(["?"] * (len(cols) + 1))
            con.executemany(
                f'INSERT INTO "{tabla_cruda}" VALUES ({ph})',
                [(i + 1, *fila) for i, fila in enumerate(filas)],
            )
            rows = con.execute(s).fetchall()
            con.close()
            conteos: dict[str, int] = {}
            for r in rows:
                motivo = r[-1] or "LIMPIA"
                conteos[motivo] = conteos.get(motivo, 0) + 1
            return conteos

        # Caso 1: stg_pedidos — 2 copias idénticas + 1 clave duplicada con cantidad distinta
        cols_ped = [
            "nro_pedido", "nro_linea", "fecha_pedido", "hora_pedido", "fecha_prometida",
            "deposito", "zona", "vendedor", "cod_cliente", "cod_producto", "cantidad",
        ]
        fila_ped = ("PED-2025-99999", "1", "2025-05-10", "11:30", "2025-05-12", "Montevideo", "Montevideo", "Martín Sosa", "CLI-001", "PROD-01", "10")
        fila_ped_diff = ("PED-2025-99998", "1", "2025-05-10", "11:30", "2025-05-12", "Montevideo", "Montevideo", "Martín Sosa", "CLI-001", "PROD-01", "10")
        fila_ped_diff2 = ("PED-2025-99998", "1", "2025-05-10", "11:30", "2025-05-12", "Montevideo", "Montevideo", "Martín Sosa", "CLI-001", "PROD-01", "12")
        res_ped = _probar_orden_invertido("stg_pedidos", "crudo_pedidos", cols_ped, [fila_ped, fila_ped, fila_ped_diff, fila_ped_diff2])
        self.assertEqual(res_ped.get("LIMPIA", 0), 2, f"stg_pedidos perdió copias con empates invertidos: {res_ped}")
        self.assertEqual(res_ped.get("duplicado_exacto", 0), 1, f"stg_pedidos debe marcar 1 duplicado_exacto: {res_ped}")
        self.assertEqual(res_ped.get("clave_duplicada_con_diferencia", 0), 1, f"stg_pedidos debe marcar 1 clave_duplicada_con_diferencia: {res_ped}")

        # Caso 2: stg_notas_credito — 2 copias idénticas + 1 clave nro_nc duplicada con importe distinto
        cols_nc = [
            "nro_nc", "fecha_nc", "nro_pedido", "cod_producto", "cantidad_nc",
            "importe_venta_nc", "importe_costo_nc", "motivo_nc",
        ]
        fila_nc = ("NC-2026-9999", "2026-06-15", "PED-2026-00010", "PROD-01", "2", "2400.00", "1800.00", "Faltante")
        fila_nc_diff = ("NC-2026-9998", "2026-06-15", "PED-2026-00011", "PROD-01", "2", "2400.00", "1800.00", "Faltante")
        fila_nc_diff2 = ("NC-2026-9998", "2026-06-15", "PED-2026-00011", "PROD-01", "3", "3600.00", "2700.00", "Faltante")
        res_nc = _probar_orden_invertido("stg_notas_credito", "crudo_notas_credito", cols_nc, [fila_nc, fila_nc, fila_nc_diff, fila_nc_diff2])
        self.assertEqual(res_nc.get("LIMPIA", 0), 2, f"stg_notas_credito perdió copias con empates invertidos: {res_nc}")
        self.assertEqual(res_nc.get("duplicado_exacto", 0), 1, f"stg_notas_credito debe marcar 1 duplicado_exacto: {res_nc}")
        self.assertEqual(res_nc.get("clave_duplicada_con_diferencia", 0), 1, f"stg_notas_credito debe marcar 1 clave_duplicada_con_diferencia: {res_nc}")


if __name__ == "__main__":
    unittest.main()

# Capítulo 3 — El crecimiento y el salto a BigQuery SQL (`03-salto-a-sql/`)

> **Aviso de caso de estudio:** **Distribuidora «Horno Sur»** es una **distribuidora inventada** de insumos para panaderías y pizzerías en Uruguay. Los 7 CSV crudos y los resultados son sintéticos y auditados con `comprobar.py`.

En `2026` el negocio escala fuerte en clientes, pedidos y depósitos (tras haber estabilizado la operación en el segundo semestre de `2025`), y la planilla que antes resolvía todo empieza a trabarse y a mostrar números distintos según quién la abra. En este capítulo pasamos la limpieza, las reglas de negocio y el histórico completo de **24 meses (`2025–2026`)** a **BigQuery SQL**, dejando el Año 1 igual al peso (`0,00`) respecto del Excel original.

> **Estado de ejecución:** las 7 consultas adaptadas a SQLite se ejecutan en local dentro de `tests/test_sql_y_conciliacion.py` (pasando los `19` controles `ASSERT` y comparando todos sus valores contra `resultados/02..07_*.csv`), además del recálculo independiente en Python (`comprobar.py`). El `1/1/2027` corrieron también en vivo en **Google BigQuery**: `01` y `02` dos veces seguidas, con los `19` `ASSERT` aprobados, y las salidas de `02` a `07` iguales valor por valor a las que están en `resultados/`.

---

## Por qué se rompió el Excel en el Año 2 (`06_por_que_se_rompio_el_excel.csv`)

El quiebre no viene solo por «más filas»: viene por la combinación de volumen, reglas cruzadas y exportaciones sucias desde dos depósitos distintos.

| Dimensión | Año 1 (`2025`) · En Excel | Año 2 (`2026`) · Por qué se rompe |
|---|---:|---:|
| Depósitos / Vendedores | `1` (`Montevideo`) / `2` | `2` (`Montevideo` + `Canelones` desde abr 2026) / `5` |
| Clientes activos | `60` | `220` (`3,7×`) |
| Pedidos / Líneas de venta | `1.749` / `4.541` (`378` líneas/mes) | `9.933` / `32.183` (`2.682` líneas/mes, `7,1×`) |
| Remitos (viajes separados) | `2.025` | `10.776` (grano 1 fila por viaje, relación `1:N` con pedidos) |
| Notas de crédito por faltante | `0` | `163` (revierten venta y costo sobre la `fecha_pedido` original) |
| Listas de precios vigentes | `1` fija todo el año | `12` actualizaciones mensuales en `$ UYU` (cruce por vigencia) |
| Filas crudas / Descartes trazables | Datos limpios en el `.xlsx` | `50.548` filas crudas en 7 tablas → **`413` filas descartadas** con motivo (`19` registros `PRUEBA` + `394` duplicados exactos), además de fechas mezcladas (`YYYY-MM-DD` y `DD/MM/YYYY`), comas decimales, nombres de vendedores/depósitos sin unificar y notas de crédito con signo invertido |

Detalle completo de auditoría por tabla cruda: [`resultados/06_por_que_se_rompio_el_excel.csv`](resultados/06_por_que_se_rompio_el_excel.csv).

---

## Las 7 consultas BigQuery SQL (en orden de ejecución)

Todas las consultas operan sobre el dataset `distribuidora`, ingresando los 7 CSV de [`datos/crudo/`](datos/crudo/) como `STRING` para no perder ni fallar en la carga.

| # | Archivo SQL | Qué hace | Resultado auditable |
|---|---|---|---|
| 1 | [`sql/01_limpiar.sql`](sql/01_limpiar.sql) | Limpia y normaliza textos, fechas (`YYYY-MM-DD` y `DD/MM/YYYY`) y decimales con coma; registra cada descarte en `distribuidora.descartes` (`motivo_descarte`, nunca borra en silencio); deduplica con `ROW_NUMBER()`; arma vigencias de precios con **`LEAD(...)`**; revierte notas de crédito sobre `fecha_pedido`; y construye las 11 tablas limpias (`pedidos`, `lineas_venta`, `remitos`, `notas_credito`, `productos`, `precios_vigentes`, `clientes`, `costos_despacho`, `retencion_clientes`, `mejora_continua`, `descartes`). | 11 tablas limpias en `distribuidora.*` |
| 2 | [`sql/02_controlar.sql`](sql/02_controlar.sql) | Ejecuta **19 controles `ASSERT`**: conservación exacta de filas en los 7 crudos (`limpias + descartadas = crudas`), `0` duplicados, `0` nulos clave, integridad referencial, `0` domingos, identidades contables (`Venta - Costo = Margen` y `Margen - Flete - Re-despacho = Queda`), control de retención 45d (`29/44` en 2025 y `101/192` en 24m) y **conciliación exacta del Año 1 contra el Excel**. | [`resultados/02_controlar.csv`](resultados/02_controlar.csv) |
| 3 | [`sql/03_resumen_y_crecimiento.sql`](sql/03_resumen_y_crecimiento.sql) | Compara `2025`, `2026` y `Total 24 meses (2025-2026)` en volumen, venta, margen, flete, re-despacho, `Queda`, OTIF y entregas parciales usando `SAFE_DIVIDE`. | [`resultados/03_resumen_y_crecimiento.csv`](resultados/03_resumen_y_crecimiento.csv) |
| 4 | [`sql/04_expedicion_y_otif.sql`](sql/04_expedicion_y_otif.sql) | Desglosa OTIF, entregas parciales y costo de re-despacho por franja horaria/regla 15:00 y por motivo de entrega parcial, separado por depósito y etapa Lean. | [`resultados/04_expedicion_y_otif.csv`](resultados/04_expedicion_y_otif.csv) |
| 5 | [`sql/05_comercial_y_retencion.sql`](sql/05_comercial_y_retencion.sql) | Evalúa a los 5 vendedores (venta, margen comercial, `% post-15:00 fuera de regla`, OTIF, re-despacho y `Queda %`) y la tasa de abandono a 45 días según entregas parciales sufridas. | [`resultados/05_comercial_y_retencion.csv`](resultados/05_comercial_y_retencion.csv) |
| 6 | [`sql/06_por_que_se_rompio_el_excel.sql`](sql/06_por_que_se_rompio_el_excel.sql) | Cuantifica el salto de escala `2025` → `2026` y el desglose de filas crudas, limpias y descartadas por tabla de origen. | [`resultados/06_por_que_se_rompio_el_excel.csv`](resultados/06_por_que_se_rompio_el_excel.csv) |
| 7 | [`sql/07_mejora_continua_antes_y_despues.sql`](sql/07_mejora_continua_antes_y_despues.sql) | Arma la tabla ejecutiva **Antes vs. Después** para `Montevideo`, `Canelones` y `Total ambos depósitos`, separando el ahorro estimado directo en re-despachos evitados (`$ 1.091.682,63`) de los indicadores de retención comercial. | [`resultados/07_mejora_continua_antes_y_despues.csv`](resultados/07_mejora_continua_antes_y_despues.csv) |

---

## Prueba de conciliación local: `Excel Año 1 == SQL Año 1` (diferencia `0,00`)

Tanto el verificador [`scripts/comprobar.py`](scripts/comprobar.py) (`Decimal` exacto) como la prueba de las 7 consultas adaptadas a SQLite (`tests/test_sql_y_conciliacion.py`) toman los CSV crudos sucios, aplican las reglas de limpieza y los comparan contra [`../01-planilla/Distribuidora_HornoSur_2025.xlsx`](../01-planilla/Distribuidora_HornoSur_2025.xlsx). Como el Excel y los CSV nacen del mismo generador, la diferencia `0,00` comprueba que la limpieza SQL de los crudos sucios no perdió ni alteró ningún dato del Año 1 (la ejecución en vivo en Google BigQuery queda marcada como pendiente):

| Control Año 1 (`2025`) | Excel (`01-planilla`) | SQL (`03-salto-a-sql`) | Diferencia | Estado |
|---|---:|---:|---:|:---:|
| Pedidos / Líneas de detalle | `1.749` / `4.541` | `1.749` / `4.541` | `0` / `0` | `OK` |
| Venta (`$ UYU`) | `$ 18.898.960,00` | `$ 18.898.960,00` | `0,00` | `OK` |
| Costo de mercadería (`$ UYU`) | `$ 14.574.904,90` | `$ 14.574.904,90` | `0,00` | `OK` |
| Margen comercial (`$ UYU`) | `$ 4.324.055,10` | `$ 4.324.055,10` | `0,00` | `OK` |
| Flete base (`$ UYU`) | `$ 766.040,00` | `$ 766.040,00` | `0,00` | `OK` |
| Costo de re-despacho (`$ UYU`) | `$ 168.760,00` | `$ 168.760,00` | `0,00` | `OK` |
| **Queda después de expedición (`$ UYU`)** | **`$ 3.389.255,10`** | **`$ 3.389.255,10`** | **`0,00`** | **`OK`** |
| Pedidos OTIF / Parciales / Post-15 fuera de regla | `1.441` / `241` / `279` | `1.441` / `241` / `279` | `0` / `0` / `0` | `OK` |

---

## Cómo ejecutar el control en local

```bash
python3 03-salto-a-sql/scripts/comprobar.py
# Para reescribir los 6 CSV de resultados/:
python3 03-salto-a-sql/scripts/comprobar.py --escribir
```

Siguiente paso: reconectar el mismo tablero a estas tablas BigQuery en el [Capítulo 4 — Tablero Power BI v2 (`04-tablero-sql/`)](../04-tablero-sql/README.md).

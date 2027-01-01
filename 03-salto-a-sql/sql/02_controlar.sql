-- ==============================================================================
-- 02_controlar.sql — Controles ASSERT de integridad y conciliación Año 1 (2025)
-- Negocio inventado: Distribuidora «Horno Sur» (Uruguay)
--
-- Verifica:
--   1. Conservación exacta de filas: crudo == limpio + descartes en los 7 orígenes.
--   2. Cero duplicados, cero nulos clave, cero domingos y consistencia contable.
--   3. Integridad referencial entre pedidos, líneas, remitos y notas de crédito.
--   4. Conciliación exacta al peso (diferencia 0.00) entre el Año 1 en SQL y
--      01-planilla/Distribuidora_HornoSur_2025.xlsx.
-- ==============================================================================

-- ------------------------------------------------------------------------------
-- 1. Conservación de filas (crudo == limpio + descartes)
-- ------------------------------------------------------------------------------

ASSERT (
  (SELECT COUNT(*) FROM distribuidora.crudo_productos)
  = (SELECT COUNT(*) FROM distribuidora.productos)
    + (SELECT COUNT(*) FROM distribuidora.descartes WHERE tabla_origen = 'crudo_productos')
) AS 'Conservación: crudo_productos != productos + descartes';

ASSERT (
  (SELECT COUNT(*) FROM distribuidora.crudo_precios_mensuales)
  = (SELECT COUNT(*) FROM distribuidora.precios_vigentes)
    + (SELECT COUNT(*) FROM distribuidora.descartes WHERE tabla_origen = 'crudo_precios_mensuales')
) AS 'Conservación: crudo_precios_mensuales != precios_vigentes + descartes';

ASSERT (
  (SELECT COUNT(*) FROM distribuidora.crudo_clientes)
  = (SELECT COUNT(*) FROM distribuidora.clientes)
    + (SELECT COUNT(*) FROM distribuidora.descartes WHERE tabla_origen = 'crudo_clientes')
) AS 'Conservación: crudo_clientes != clientes + descartes';

ASSERT (
  (SELECT COUNT(*) FROM distribuidora.crudo_costos_despacho)
  = (SELECT COUNT(*) FROM distribuidora.costos_despacho)
    + (SELECT COUNT(*) FROM distribuidora.descartes WHERE tabla_origen = 'crudo_costos_despacho')
) AS 'Conservación: crudo_costos_despacho != costos_despacho + descartes';

ASSERT (
  (SELECT COUNT(*) FROM distribuidora.crudo_pedidos)
  = (SELECT COUNT(*) FROM distribuidora.lineas_venta)
    + (SELECT COUNT(*) FROM distribuidora.descartes WHERE tabla_origen = 'crudo_pedidos')
) AS 'Conservación: crudo_pedidos != lineas_venta + descartes';

ASSERT (
  (SELECT COUNT(*) FROM distribuidora.crudo_remitos)
  = (SELECT COUNT(*) FROM distribuidora.remitos)
    + (SELECT COUNT(*) FROM distribuidora.descartes WHERE tabla_origen = 'crudo_remitos')
) AS 'Conservación: crudo_remitos != remitos + descartes';

ASSERT (
  (SELECT COUNT(*) FROM distribuidora.crudo_notas_credito)
  = (SELECT COUNT(*) FROM distribuidora.notas_credito)
    + (SELECT COUNT(*) FROM distribuidora.descartes WHERE tabla_origen = 'crudo_notas_credito')
) AS 'Conservación: crudo_notas_credito != notas_credito + descartes';

-- ------------------------------------------------------------------------------
-- 2. Integridad estructural, duplicados, nulos, domingos y cuentas
-- ------------------------------------------------------------------------------

ASSERT (
  SELECT COUNT(*) = 0
  FROM (
    SELECT nro_pedido
    FROM distribuidora.pedidos
    GROUP BY nro_pedido
    HAVING COUNT(*) > 1
  )
) AS 'Integridad: existen nro_pedido duplicados en distribuidora.pedidos';

ASSERT (
  SELECT COUNT(*) = 0
  FROM (
    SELECT nro_pedido, nro_linea
    FROM distribuidora.lineas_venta
    GROUP BY nro_pedido, nro_linea
    HAVING COUNT(*) > 1
  )
) AS 'Integridad: existen (nro_pedido, nro_linea) duplicados en lineas_venta';

ASSERT (
  SELECT COUNT(*) = 0
  FROM distribuidora.pedidos
  WHERE nro_pedido IS NULL
     OR fecha_pedido IS NULL
     OR deposito IS NULL
     OR zona IS NULL
     OR vendedor IS NULL
     OR cod_cliente IS NULL
     OR venta IS NULL
     OR costo IS NULL
     OR margen_comercial IS NULL
     OR flete_base IS NULL
     OR costo_redespacho IS NULL
     OR queda IS NULL
) AS 'Integridad: existen nulos en columnas obligatorias de pedidos';

ASSERT (
  SELECT COUNT(*) = 0
  FROM distribuidora.remitos AS r
  LEFT JOIN distribuidora.pedidos AS p
    ON r.nro_pedido = p.nro_pedido
  WHERE p.nro_pedido IS NULL
) AS 'Integridad: existen remitos huérfanos sin pedido';

ASSERT (
  SELECT COUNT(*) = 0
  FROM distribuidora.notas_credito AS nc
  LEFT JOIN distribuidora.lineas_venta AS lv
    ON nc.nro_pedido = lv.nro_pedido
   AND nc.cod_producto = lv.cod_producto
  WHERE lv.nro_pedido IS NULL
) AS 'Integridad: existen notas de crédito sin línea de venta asociada';

ASSERT (
  SELECT COUNT(*) = 0
  FROM distribuidora.notas_credito
  WHERE EXTRACT(YEAR FROM fecha_nc) <> 2026
) AS 'Regla de negocio: las notas de crédito deben existir estrictamente en 2026';

ASSERT (
  SELECT COUNT(*) = 0
  FROM distribuidora.pedidos
  WHERE EXTRACT(DAYOFWEEK FROM fecha_pedido) = 1
     OR EXTRACT(DAYOFWEEK FROM fecha_prometida) = 1
     OR EXTRACT(DAYOFWEEK FROM fecha_entrega_final) = 1
) AS 'Calendario: Horno Sur cierra los domingos (0 pedidos/entregas en domingo)';

ASSERT (
  SELECT COUNT(*) = 0
  FROM distribuidora.pedidos
  WHERE ROUND(venta - costo, 2) <> margen_comercial
     OR ROUND(margen_comercial - flete_base - costo_redespacho, 2) <> queda
) AS 'Contabilidad: no cierra la identidad Venta - Costo = Margen y Margen - Flete - Re-despacho = Queda';

ASSERT (
  SELECT COUNT(*) = 0
  FROM distribuidora.retencion_clientes
  WHERE evaluable_45d
    AND fecha_evento > DATE_SUB(DATE(anio, 12, 31), INTERVAL 45 DAY)
) AS 'Retención 45d: toda ventana evaluable debe cerrar dentro del mismo año calendario';

-- ------------------------------------------------------------------------------
-- 3. Conciliación exacta Año 1 (2025): SQL == 01-planilla/Distribuidora_HornoSur_2025.xlsx
-- ------------------------------------------------------------------------------

ASSERT (
  SELECT
    COUNT(*) = 1749
    AND ROUND(SUM(venta), 2) = NUMERIC '18898960.00'
    AND ROUND(SUM(costo), 2) = NUMERIC '14574904.90'
    AND ROUND(SUM(margen_comercial), 2) = NUMERIC '4324055.10'
    AND ROUND(SUM(flete_base), 2) = NUMERIC '766040.00'
    AND ROUND(SUM(costo_redespacho), 2) = NUMERIC '168760.00'
    AND ROUND(SUM(queda), 2) = NUMERIC '3389255.10'
    AND COUNTIF(es_otif) = 1441
    AND COUNTIF(es_parcial) = 241
    AND COUNTIF(post_15_fuera_regla) = 279
  FROM distribuidora.pedidos
  WHERE anio = 2025
) AS 'Conciliación Año 1 fallida: SQL 2025 difiere de 01-planilla/Distribuidora_HornoSur_2025.xlsx';

ASSERT (
  SELECT COUNT(*) = 4541
  FROM distribuidora.lineas_venta
  WHERE anio = 2025
) AS 'Conciliación Año 1 fallida: cantidad de líneas 2025 difiere del Excel (4541)';

-- Control de retención a ventana fija de 45 días (detecta cambios en la ventana de evaluación)
ASSERT (
  SELECT
    COUNTIF(evaluable_45d AND anio = 2025 AND tramo_parciales = '2 o más parciales') = 44
    AND COUNTIF(evaluable_45d AND anio = 2025 AND tramo_parciales = '2 o más parciales' AND NOT reordeno_45d) = 29
    AND COUNTIF(evaluable_45d AND anio = 2025 AND tramo_parciales = '0 parciales') = 8
    AND COUNTIF(evaluable_45d AND anio = 2025 AND tramo_parciales = '0 parciales' AND NOT reordeno_45d) = 0
    AND COUNTIF(evaluable_45d AND tramo_parciales = '2 o más parciales') = 192
    AND COUNTIF(evaluable_45d AND tramo_parciales = '2 o más parciales' AND NOT reordeno_45d) = 101
    AND COUNTIF(evaluable_45d AND tramo_parciales = '0 parciales') = 48
    AND COUNTIF(evaluable_45d AND tramo_parciales = '0 parciales' AND NOT reordeno_45d) = 2
    AND COUNTIF(evaluable_45d) = 271
  FROM distribuidora.retencion_clientes
) AS 'Falla de control de retención 45 días (esperado: 29/44 en 2025 y 101/192 en 24 meses)';

-- ------------------------------------------------------------------------------
-- 4. Salida tabular de auditoría (idéntica en filas y orden a resultados/02_controlar.csv)
-- ------------------------------------------------------------------------------

WITH anio1 AS (
  SELECT
    COUNT(*) AS pedidos,
    ROUND(SUM(venta), 2) AS venta,
    ROUND(SUM(costo), 2) AS costo,
    ROUND(SUM(margen_comercial), 2) AS margen_comercial,
    ROUND(SUM(flete_base), 2) AS flete_base,
    ROUND(SUM(costo_redespacho), 2) AS costo_redespacho,
    ROUND(SUM(queda), 2) AS queda,
    COUNTIF(es_otif) AS otif,
    COUNTIF(es_parcial) AS entregas_parciales,
    COUNTIF(post_15_fuera_regla) AS post_15_fuera_regla
  FROM distribuidora.pedidos
  WHERE anio = 2025
),
lineas1 AS (
  SELECT COUNT(*) AS lineas
  FROM distribuidora.lineas_venta
  WHERE anio = 2025
),
filas AS (
  SELECT 1 AS orden, 'Conciliación Año 1 (Excel vs SQL)' AS seccion, 'Venta 2025 ($ UYU)' AS control, venta AS valor_sql, NUMERIC '18898960.00' AS valor_referencia FROM anio1
  UNION ALL SELECT 2, 'Conciliación Año 1 (Excel vs SQL)', 'Costo 2025 ($ UYU)', costo, NUMERIC '14574904.90' FROM anio1
  UNION ALL SELECT 3, 'Conciliación Año 1 (Excel vs SQL)', 'Margen comercial 2025 ($ UYU)', margen_comercial, NUMERIC '4324055.10' FROM anio1
  UNION ALL SELECT 4, 'Conciliación Año 1 (Excel vs SQL)', 'Flete base 2025 ($ UYU)', flete_base, NUMERIC '766040.00' FROM anio1
  UNION ALL SELECT 5, 'Conciliación Año 1 (Excel vs SQL)', 'Costo de re-despacho 2025 ($ UYU)', costo_redespacho, NUMERIC '168760.00' FROM anio1
  UNION ALL SELECT 6, 'Conciliación Año 1 (Excel vs SQL)', 'Queda 2025 ($ UYU)', queda, NUMERIC '3389255.10' FROM anio1
  UNION ALL SELECT 7, 'Conciliación Año 1 (Excel vs SQL)', 'Pedidos 2025', CAST(pedidos AS NUMERIC), NUMERIC '1749.00' FROM anio1
  UNION ALL SELECT 8, 'Conciliación Año 1 (Excel vs SQL)', 'Líneas de detalle 2025', CAST(lineas AS NUMERIC), NUMERIC '4541.00' FROM lineas1
  UNION ALL SELECT 9, 'Conciliación Año 1 (Excel vs SQL)', 'Pedidos OTIF 2025', CAST(otif AS NUMERIC), NUMERIC '1441.00' FROM anio1
  UNION ALL SELECT 10, 'Conciliación Año 1 (Excel vs SQL)', 'Entregas parciales 2025', CAST(entregas_parciales AS NUMERIC), NUMERIC '241.00' FROM anio1
  UNION ALL SELECT 11, 'Conciliación Año 1 (Excel vs SQL)', 'Pedidos post-15:00 fuera de regla 2025', CAST(post_15_fuera_regla AS NUMERIC), NUMERIC '279.00' FROM anio1
  UNION ALL SELECT 12, 'Integridad global (24 meses)', 'Errores de integridad y conservación', NUMERIC '0.00', NUMERIC '0.00'
)
SELECT
  seccion,
  control,
  valor_sql,
  valor_referencia,
  ROUND(valor_sql - valor_referencia, 2) AS diferencia,
  IF(ROUND(valor_sql - valor_referencia, 2) = NUMERIC '0.00', 'OK', 'FALLA') AS estado
FROM filas
ORDER BY orden;

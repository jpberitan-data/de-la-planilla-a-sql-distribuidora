-- ==============================================================================
-- 03_resumen_y_crecimiento.sql — Evolución Año 1 (2025) vs. Año 2 (2026)
-- Negocio inventado: Distribuidora «Horno Sur» (Uruguay)
--
-- Muestra el salto de escala (60 -> 220 clientes, 1 -> 2 depósitos,
-- 2 -> 5 vendedores, 1.749 -> 9.933 pedidos) y cómo evoluciona el margen
-- comercial, el flete base, el costo de re-despacho, Queda y el OTIF.
-- ==============================================================================

WITH lineas_por_anio AS (
  SELECT
    anio,
    COUNT(*) AS lineas_venta
  FROM distribuidora.lineas_venta
  GROUP BY anio
),
nc_por_anio AS (
  SELECT
    EXTRACT(YEAR FROM fecha_nc) AS anio,
    COUNT(*) AS notas_credito
  FROM distribuidora.notas_credito
  GROUP BY anio
),
por_anio AS (
  SELECT
    CAST(p.anio AS STRING) AS periodo,
    p.anio AS orden,
    COUNT(DISTINCT p.deposito) AS depositos,
    COUNT(DISTINCT p.vendedor) AS vendedores,
    COUNT(DISTINCT p.cod_cliente) AS clientes_activos,
    COUNT(*) AS pedidos,
    ANY_VALUE(l.lineas_venta) AS lineas_venta,
    SUM(p.remitos) AS remitos,
    COALESCE(ANY_VALUE(nc.notas_credito), 0) AS notas_credito,
    ROUND(SUM(p.venta), 2) AS venta,
    ROUND(SUM(p.costo), 2) AS costo,
    ROUND(SUM(p.margen_comercial), 2) AS margen_comercial,
    ROUND(SAFE_DIVIDE(SUM(p.margen_comercial), SUM(p.venta)) * 100, 2) AS margen_comercial_pct,
    ROUND(SUM(p.flete_base), 2) AS flete_base,
    ROUND(SUM(p.costo_redespacho), 2) AS costo_redespacho,
    ROUND(SUM(p.queda), 2) AS queda,
    ROUND(SAFE_DIVIDE(SUM(p.queda), SUM(p.venta)) * 100, 2) AS queda_pct,
    COUNTIF(p.es_parcial) AS entregas_parciales,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(p.es_parcial) AS NUMERIC), CAST(COUNT(*) AS NUMERIC)) * 100, 2) AS parciales_pct,
    COUNTIF(p.es_otif) AS pedidos_otif,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(p.es_otif) AS NUMERIC), CAST(COUNT(*) AS NUMERIC)) * 100, 2) AS otif_pct,
    COUNTIF(p.post_15_fuera_regla) AS post_15_fuera_regla,
    COUNTIF(p.queda < NUMERIC '0.00') AS pedidos_con_queda_negativa
  FROM distribuidora.pedidos AS p
  INNER JOIN lineas_por_anio AS l
    ON p.anio = l.anio
  LEFT JOIN nc_por_anio AS nc
    ON p.anio = nc.anio
  GROUP BY p.anio
),
total_24m AS (
  SELECT
    'Total 24 meses (2025-2026)' AS periodo,
    9999 AS orden,
    COUNT(DISTINCT deposito) AS depositos,
    COUNT(DISTINCT vendedor) AS vendedores,
    COUNT(DISTINCT cod_cliente) AS clientes_activos,
    COUNT(*) AS pedidos,
    (SELECT COUNT(*) FROM distribuidora.lineas_venta) AS lineas_venta,
    SUM(remitos) AS remitos,
    (SELECT COUNT(*) FROM distribuidora.notas_credito) AS notas_credito,
    ROUND(SUM(venta), 2) AS venta,
    ROUND(SUM(costo), 2) AS costo,
    ROUND(SUM(margen_comercial), 2) AS margen_comercial,
    ROUND(SAFE_DIVIDE(SUM(margen_comercial), SUM(venta)) * 100, 2) AS margen_comercial_pct,
    ROUND(SUM(flete_base), 2) AS flete_base,
    ROUND(SUM(costo_redespacho), 2) AS costo_redespacho,
    ROUND(SUM(queda), 2) AS queda,
    ROUND(SAFE_DIVIDE(SUM(queda), SUM(venta)) * 100, 2) AS queda_pct,
    COUNTIF(es_parcial) AS entregas_parciales,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(es_parcial) AS NUMERIC), CAST(COUNT(*) AS NUMERIC)) * 100, 2) AS parciales_pct,
    COUNTIF(es_otif) AS pedidos_otif,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(es_otif) AS NUMERIC), CAST(COUNT(*) AS NUMERIC)) * 100, 2) AS otif_pct,
    COUNTIF(post_15_fuera_regla) AS post_15_fuera_regla,
    COUNTIF(queda < NUMERIC '0.00') AS pedidos_con_queda_negativa
  FROM distribuidora.pedidos
)
SELECT
  periodo,
  depositos,
  vendedores,
  clientes_activos,
  pedidos,
  lineas_venta,
  remitos,
  notas_credito,
  venta,
  costo,
  margen_comercial,
  margen_comercial_pct,
  flete_base,
  costo_redespacho,
  queda,
  queda_pct,
  entregas_parciales,
  parciales_pct,
  pedidos_otif,
  otif_pct,
  post_15_fuera_regla,
  pedidos_con_queda_negativa
FROM (
  SELECT * FROM por_anio
  UNION ALL
  SELECT * FROM total_24m
)
ORDER BY orden;

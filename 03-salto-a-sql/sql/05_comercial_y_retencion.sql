-- ==============================================================================
-- 05_comercial_y_retencion.sql — Desempeño de vendedores y retención a 45 días
-- Negocio inventado: Distribuidora «Horno Sur» (Uruguay)
--
-- Parte A (Desempeño vendedor):
--   Contrasta venta y margen comercial contra el costo real de re-despacho,
--   Queda, pedidos post-15:00 fuera de regla y OTIF por vendedor y año.
-- Parte B (Retención comercial 45d):
--   Lee distribuidora.retencion_clientes (grano anio + cod_cliente, ventana fija
--   de 45 días que cierra dentro del mismo año), comparando abandono de clientes
--   con 0 parciales vs. 1 parcial vs. 2 o más parciales.
-- ==============================================================================

WITH desempeno_vendedor AS (
  SELECT
    'Desempeño vendedor' AS vista,
    anio,
    deposito,
    vendedor AS segmento,
    1 AS orden_bloque,
    0 AS orden_tramo,
    COUNT(*) AS pedidos,
    COUNT(DISTINCT cod_cliente) AS clientes_evaluables,
    0 AS clientes_abandonan,
    ROUND(SUM(venta), 2) AS venta,
    ROUND(SUM(margen_comercial), 2) AS margen_comercial,
    ROUND(SAFE_DIVIDE(SUM(margen_comercial), SUM(venta)) * 100, 2) AS margen_comercial_pct,
    ROUND(SUM(costo_redespacho), 2) AS costo_redespacho,
    ROUND(SUM(queda), 2) AS queda,
    ROUND(SAFE_DIVIDE(SUM(queda), SUM(venta)) * 100, 2) AS queda_pct,
    COUNTIF(post_15) AS pedidos_post_15,
    COUNTIF(post_15_fuera_regla) AS post_15_fuera_regla,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(post_15_fuera_regla) AS NUMERIC), CAST(COUNTIF(post_15) AS NUMERIC)) * 100, 2) AS post_15_fuera_regla_pct,
    COUNTIF(es_parcial) AS entregas_parciales,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(es_otif) AS NUMERIC), CAST(COUNT(*) AS NUMERIC)) * 100, 2) AS otif_pct,
    NUMERIC '0.00' AS tasa_abandono_45d_pct
  FROM distribuidora.pedidos
  GROUP BY anio, deposito, vendedor
),
retencion_45d AS (
  SELECT
    'Retención clientes 45d' AS vista,
    anio,
    'Todos' AS deposito,
    tramo_parciales AS segmento,
    2 AS orden_bloque,
    orden_tramo,
    SUM(pedidos_anio) AS pedidos,
    COUNTIF(evaluable_45d) AS clientes_evaluables,
    COUNTIF(evaluable_45d AND dejo_de_pedir_45d) AS clientes_abandonan,
    NUMERIC '0.00' AS venta,
    NUMERIC '0.00' AS margen_comercial,
    NUMERIC '0.00' AS margen_comercial_pct,
    NUMERIC '0.00' AS costo_redespacho,
    NUMERIC '0.00' AS queda,
    NUMERIC '0.00' AS queda_pct,
    0 AS pedidos_post_15,
    0 AS post_15_fuera_regla,
    NUMERIC '0.00' AS post_15_fuera_regla_pct,
    SUM(parciales_anio) AS entregas_parciales,
    NUMERIC '0.00' AS otif_pct,
    ROUND(
      SAFE_DIVIDE(
        CAST(COUNTIF(evaluable_45d AND dejo_de_pedir_45d) AS NUMERIC),
        CAST(COUNTIF(evaluable_45d) AS NUMERIC)
      ) * 100,
      2
    ) AS tasa_abandono_45d_pct
  FROM distribuidora.retencion_clientes
  GROUP BY anio, tramo_parciales, orden_tramo
)
SELECT
  vista,
  anio,
  deposito,
  segmento,
  pedidos,
  clientes_evaluables,
  clientes_abandonan,
  venta,
  margen_comercial,
  margen_comercial_pct,
  costo_redespacho,
  queda,
  queda_pct,
  pedidos_post_15,
  post_15_fuera_regla,
  post_15_fuera_regla_pct,
  entregas_parciales,
  otif_pct,
  tasa_abandono_45d_pct
FROM (
  SELECT * FROM desempeno_vendedor
  UNION ALL
  SELECT * FROM retencion_45d
)
ORDER BY orden_bloque, anio, deposito DESC, orden_tramo, venta DESC, segmento;

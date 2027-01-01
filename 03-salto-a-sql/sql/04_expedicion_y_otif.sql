-- ==============================================================================
-- 04_expedicion_y_otif.sql — OTIF, entregas parciales por franja 15:00 y motivo
-- Negocio inventado: Distribuidora «Horno Sur» (Uruguay)
--
-- Desglosa:
--   1. Franja horaria y regla de corte 15:00 (Antes 15:00 vs. Post-15:00
--      cumpliendo 48 h vs. Post-15:00 fuera de regla a 24 h), por depósito y etapa.
--   2. Causas raíz de las entregas parciales (motivo_parcial) y su costo directo
--      de re-despacho por depósito y etapa Lean.
-- ==============================================================================

WITH por_franja AS (
  SELECT
    'Franja 15:00 y regla' AS vista,
    deposito,
    etapa_lean,
    CASE
      WHEN NOT post_15 THEN 'Antes de las 15:00 (24 h)'
      WHEN post_15_fuera_regla THEN 'Post-15:00 fuera de regla (24 h)'
      ELSE 'Post-15:00 en regla (48 h)'
    END AS categoria,
    CASE
      WHEN NOT post_15 THEN 1
      WHEN post_15_fuera_regla THEN 2
      ELSE 3
    END AS orden_cat,
    COUNT(*) AS pedidos,
    COUNTIF(es_parcial) AS entregas_parciales,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(es_parcial) AS NUMERIC), CAST(COUNT(*) AS NUMERIC)) * 100, 2) AS parciales_pct,
    COUNTIF(es_otif) AS pedidos_otif,
    ROUND(SAFE_DIVIDE(CAST(COUNTIF(es_otif) AS NUMERIC), CAST(COUNT(*) AS NUMERIC)) * 100, 2) AS otif_pct,
    ROUND(SUM(costo_redespacho), 2) AS costo_redespacho,
    ROUND(SAFE_DIVIDE(SUM(costo_redespacho), CAST(COUNT(*) AS NUMERIC)), 2) AS costo_redespacho_por_pedido,
    ROUND(SUM(queda), 2) AS queda
  FROM distribuidora.pedidos
  GROUP BY deposito, etapa_lean, categoria, orden_cat
),
por_motivo AS (
  SELECT
    'Motivo de entrega parcial' AS vista,
    deposito,
    etapa_lean,
    motivo_parcial AS categoria,
    CASE motivo_parcial
      WHEN 'Pedido post-15:00 sin stock armado' THEN 1
      WHEN 'Error de armado en depósito' THEN 2
      ELSE 3
    END AS orden_cat,
    COUNT(*) AS pedidos,
    COUNT(*) AS entregas_parciales,
    ROUND(
      SAFE_DIVIDE(
        CAST(COUNT(*) AS NUMERIC),
        CAST(SUM(COUNT(*)) OVER (PARTITION BY deposito, etapa_lean) AS NUMERIC)
      ) * 100,
      2
    ) AS parciales_pct,
    0 AS pedidos_otif,
    NUMERIC '0.00' AS otif_pct,
    ROUND(SUM(costo_redespacho), 2) AS costo_redespacho,
    ROUND(SAFE_DIVIDE(SUM(costo_redespacho), CAST(COUNT(*) AS NUMERIC)), 2) AS costo_redespacho_por_pedido,
    ROUND(SUM(queda), 2) AS queda
  FROM distribuidora.pedidos
  WHERE es_parcial
  GROUP BY deposito, etapa_lean, motivo_parcial
)
SELECT
  vista,
  deposito,
  etapa_lean,
  categoria,
  pedidos,
  entregas_parciales,
  parciales_pct,
  pedidos_otif,
  otif_pct,
  costo_redespacho,
  costo_redespacho_por_pedido,
  queda
FROM (
  SELECT * FROM por_franja
  UNION ALL
  SELECT * FROM por_motivo
)
ORDER BY vista, deposito DESC, etapa_lean, orden_cat;

-- ==============================================================================
-- 07_mejora_continua_antes_y_despues.sql — Antes vs. Después (Mejora Lean)
-- Negocio inventado: Distribuidora «Horno Sur» (Uruguay)
--
-- Evalúa las dos olas de mejora operativa (corte comercial 15:00 + checklist
-- de los 5 ítems de mayor quiebre):
--   - Montevideo: Antes (ene–jun 2025) vs. Después (jul 2025–dic 2026)
--   - Canelones:  Antes (abr–jul 2026 sin estándar) vs. Después (ago–dic 2026)
--
-- Regla metodológica estricta:
--   ahorro_estimado_redespacho cuantifica ÚNICAMENTE el costo directo estimado
--   en re-despachos evitados = (tasa_parciales_antes - tasa_parciales_despues)
--   * pedidos_despues * costo_medio_redespacho_parcial_antes.
--   La retención de clientes a 45 días se muestra aparte en % y conteo, sin
--   inventar montos monetarios por cliente retenido.
-- ==============================================================================

WITH retencion_por_deposito AS (
  SELECT
    deposito_principal AS deposito,
    COUNTIF(evaluable_45d AND tramo_parciales = '0 parciales') AS cli_eval_0_parc,
    COUNTIF(evaluable_45d AND tramo_parciales = '0 parciales' AND dejo_de_pedir_45d) AS cli_aband_0_parc,
    COUNTIF(evaluable_45d AND tramo_parciales = '2 o más parciales') AS cli_eval_2plus_parc,
    COUNTIF(evaluable_45d AND tramo_parciales = '2 o más parciales' AND dejo_de_pedir_45d) AS cli_aband_2plus_parc
  FROM distribuidora.retencion_clientes
  GROUP BY deposito_principal
),
por_deposito AS (
  SELECT
    m.deposito,
    IF(m.deposito = 'Montevideo', 1, 2) AS orden,
    CAST(m.fecha_estandar AS STRING) AS fecha_estandar,
    m.periodo_antes,
    m.periodo_despues,
    m.pedidos_antes,
    m.pedidos_despues,
    m.otif_antes_pct,
    m.otif_despues_pct,
    m.mejora_otif_pp,
    m.parciales_antes,
    m.parciales_despues,
    m.parciales_antes_pct,
    m.parciales_despues_pct,
    m.reduccion_parciales_pp,
    m.post_15_fuera_regla_antes_pct,
    m.post_15_fuera_regla_despues_pct,
    m.costo_redespacho_antes,
    m.costo_redespacho_despues,
    m.costo_redespacho_por_pedido_antes,
    m.costo_redespacho_por_pedido_despues,
    m.costo_medio_redespacho_parcial_antes,
    m.parciales_evitados_estimados,
    m.ahorro_estimado_redespacho,
    COALESCE(r.cli_eval_0_parc, 0) AS clientes_eval_0_parciales,
    ROUND(
      SAFE_DIVIDE(CAST(COALESCE(r.cli_aband_0_parc, 0) AS NUMERIC), CAST(NULLIF(r.cli_eval_0_parc, 0) AS NUMERIC)) * 100,
      2
    ) AS abandono_45d_0_parciales_pct,
    COALESCE(r.cli_eval_2plus_parc, 0) AS clientes_eval_2plus_parciales,
    ROUND(
      SAFE_DIVIDE(CAST(COALESCE(r.cli_aband_2plus_parc, 0) AS NUMERIC), CAST(NULLIF(r.cli_eval_2plus_parc, 0) AS NUMERIC)) * 100,
      2
    ) AS abandono_45d_2plus_parciales_pct,
    m.nota_estimacion
  FROM distribuidora.mejora_continua AS m
  LEFT JOIN retencion_por_deposito AS r
    ON m.deposito = r.deposito
),
total_red AS (
  SELECT
    'Total ambos depósitos' AS deposito,
    3 AS orden,
    '2025-07-01 / 2026-08-01' AS fecha_estandar,
    'Antes del estándar' AS periodo_antes,
    'Después del estándar' AS periodo_despues,
    SUM(pedidos_antes) AS pedidos_antes,
    SUM(pedidos_despues) AS pedidos_despues,
    ROUND(
      SAFE_DIVIDE(
        CAST((SELECT COUNTIF(etapa_lean = 'Antes del estándar' AND es_otif) FROM distribuidora.pedidos) AS NUMERIC),
        CAST(SUM(pedidos_antes) AS NUMERIC)
      ) * 100,
      2
    ) AS otif_antes_pct,
    ROUND(
      SAFE_DIVIDE(
        CAST((SELECT COUNTIF(etapa_lean = 'Después del estándar' AND es_otif) FROM distribuidora.pedidos) AS NUMERIC),
        CAST(SUM(pedidos_despues) AS NUMERIC)
      ) * 100,
      2
    ) AS otif_despues_pct,
    ROUND(
      (
        SAFE_DIVIDE(
          CAST((SELECT COUNTIF(etapa_lean = 'Después del estándar' AND es_otif) FROM distribuidora.pedidos) AS NUMERIC),
          CAST(SUM(pedidos_despues) AS NUMERIC)
        )
        - SAFE_DIVIDE(
          CAST((SELECT COUNTIF(etapa_lean = 'Antes del estándar' AND es_otif) FROM distribuidora.pedidos) AS NUMERIC),
          CAST(SUM(pedidos_antes) AS NUMERIC)
        )
      ) * 100,
      2
    ) AS mejora_otif_pp,
    SUM(parciales_antes) AS parciales_antes,
    SUM(parciales_despues) AS parciales_despues,
    ROUND(SAFE_DIVIDE(CAST(SUM(parciales_antes) AS NUMERIC), CAST(SUM(pedidos_antes) AS NUMERIC)) * 100, 2) AS parciales_antes_pct,
    ROUND(SAFE_DIVIDE(CAST(SUM(parciales_despues) AS NUMERIC), CAST(SUM(pedidos_despues) AS NUMERIC)) * 100, 2) AS parciales_despues_pct,
    ROUND(
      (
        SAFE_DIVIDE(CAST(SUM(parciales_antes) AS NUMERIC), CAST(SUM(pedidos_antes) AS NUMERIC))
        - SAFE_DIVIDE(CAST(SUM(parciales_despues) AS NUMERIC), CAST(SUM(pedidos_despues) AS NUMERIC))
      ) * 100,
      2
    ) AS reduccion_parciales_pp,
    ROUND(
      SAFE_DIVIDE(
        CAST((SELECT COUNTIF(etapa_lean = 'Antes del estándar' AND post_15_fuera_regla) FROM distribuidora.pedidos) AS NUMERIC),
        CAST((SELECT COUNTIF(etapa_lean = 'Antes del estándar' AND post_15) FROM distribuidora.pedidos) AS NUMERIC)
      ) * 100,
      2
    ) AS post_15_fuera_regla_antes_pct,
    ROUND(
      SAFE_DIVIDE(
        CAST((SELECT COUNTIF(etapa_lean = 'Después del estándar' AND post_15_fuera_regla) FROM distribuidora.pedidos) AS NUMERIC),
        CAST((SELECT COUNTIF(etapa_lean = 'Después del estándar' AND post_15) FROM distribuidora.pedidos) AS NUMERIC)
      ) * 100,
      2
    ) AS post_15_fuera_regla_despues_pct,
    ROUND(SUM(costo_redespacho_antes), 2) AS costo_redespacho_antes,
    ROUND(SUM(costo_redespacho_despues), 2) AS costo_redespacho_despues,
    ROUND(SAFE_DIVIDE(SUM(costo_redespacho_antes), CAST(SUM(pedidos_antes) AS NUMERIC)), 2) AS costo_redespacho_por_pedido_antes,
    ROUND(SAFE_DIVIDE(SUM(costo_redespacho_despues), CAST(SUM(pedidos_despues) AS NUMERIC)), 2) AS costo_redespacho_por_pedido_despues,
    ROUND(SAFE_DIVIDE(SUM(costo_redespacho_antes), CAST(SUM(parciales_antes) AS NUMERIC)), 2) AS costo_medio_redespacho_parcial_antes,
    ROUND(SUM(parciales_evitados_estimados), 2) AS parciales_evitados_estimados,
    ROUND(SUM(ahorro_estimado_redespacho), 2) AS ahorro_estimado_redespacho,
    (SELECT COUNTIF(evaluable_45d AND tramo_parciales = '0 parciales') FROM distribuidora.retencion_clientes) AS clientes_eval_0_parciales,
    ROUND(
      SAFE_DIVIDE(
        CAST((SELECT COUNTIF(evaluable_45d AND tramo_parciales = '0 parciales' AND dejo_de_pedir_45d) FROM distribuidora.retencion_clientes) AS NUMERIC),
        CAST((SELECT NULLIF(COUNTIF(evaluable_45d AND tramo_parciales = '0 parciales'), 0) FROM distribuidora.retencion_clientes) AS NUMERIC)
      ) * 100,
      2
    ) AS abandono_45d_0_parciales_pct,
    (SELECT COUNTIF(evaluable_45d AND tramo_parciales = '2 o más parciales') FROM distribuidora.retencion_clientes) AS clientes_eval_2plus_parciales,
    ROUND(
      SAFE_DIVIDE(
        CAST((SELECT COUNTIF(evaluable_45d AND tramo_parciales = '2 o más parciales' AND dejo_de_pedir_45d) FROM distribuidora.retencion_clientes) AS NUMERIC),
        CAST((SELECT NULLIF(COUNTIF(evaluable_45d AND tramo_parciales = '2 o más parciales'), 0) FROM distribuidora.retencion_clientes) AS NUMERIC)
      ) * 100,
      2
    ) AS abandono_45d_2plus_parciales_pct,
    'Estimación solo sobre costo directo de re-despachos evitados (sin monetizar retención)' AS nota_estimacion
  FROM distribuidora.mejora_continua
)
SELECT
  deposito,
  fecha_estandar,
  periodo_antes,
  periodo_despues,
  pedidos_antes,
  pedidos_despues,
  otif_antes_pct,
  otif_despues_pct,
  mejora_otif_pp,
  parciales_antes,
  parciales_despues,
  parciales_antes_pct,
  parciales_despues_pct,
  reduccion_parciales_pp,
  post_15_fuera_regla_antes_pct,
  post_15_fuera_regla_despues_pct,
  costo_redespacho_antes,
  costo_redespacho_despues,
  costo_redespacho_por_pedido_antes,
  costo_redespacho_por_pedido_despues,
  costo_medio_redespacho_parcial_antes,
  parciales_evitados_estimados,
  ahorro_estimado_redespacho,
  clientes_eval_0_parciales,
  abandono_45d_0_parciales_pct,
  clientes_eval_2plus_parciales,
  abandono_45d_2plus_parciales_pct,
  nota_estimacion
FROM (
  SELECT * FROM por_deposito
  UNION ALL
  SELECT * FROM total_red
)
ORDER BY orden;

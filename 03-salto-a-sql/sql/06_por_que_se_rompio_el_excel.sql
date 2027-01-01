-- ==============================================================================
-- 06_por_que_se_rompio_el_excel.sql — Diagnóstico cuantitativo del salto a SQL
-- Negocio inventado: Distribuidora «Horno Sur» (Uruguay)
--
-- Cuantifica por qué la planilla del Año 1 deja de ser gobernable en el Año 2:
--   1. Multiplicación de volumen (líneas por mes, pedidos, remitos separados,
--      notas de crédito, 2 depósitos y 12 listas de precios mensuales).
--   2. Suciedad real por tabla de origen (filas de prueba y duplicados
--      trazados en distribuidora.descartes, sin borrar en silencio).
-- ==============================================================================

WITH lineas_anio AS (
  SELECT
    anio,
    COUNT(*) AS lineas_venta
  FROM distribuidora.lineas_venta
  GROUP BY anio
),
nc_anio AS (
  SELECT
    EXTRACT(YEAR FROM fecha_nc) AS anio,
    COUNT(*) AS notas_credito
  FROM distribuidora.notas_credito
  GROUP BY anio
),
precios_anio AS (
  SELECT
    EXTRACT(YEAR FROM vigencia_desde) AS anio,
    COUNT(DISTINCT vigencia_desde) AS listas_precios
  FROM distribuidora.precios_vigentes
  GROUP BY anio
),
escala_anual AS (
  SELECT
    'Escala operativa' AS bloque,
    CAST(p.anio AS STRING) AS detalle,
    p.anio - 2024 AS orden,
    COUNT(*) AS filas_crudas,
    COUNT(*) AS filas_limpias,
    0 AS filas_descartadas,
    0 AS descartes_prueba,
    0 AS descartes_duplicado,
    COUNT(DISTINCT p.deposito) AS depositos,
    COUNT(DISTINCT p.cod_cliente) AS clientes_activos,
    ANY_VALUE(l.lineas_venta) AS lineas_venta,
    ROUND(SAFE_DIVIDE(CAST(ANY_VALUE(l.lineas_venta) AS NUMERIC), NUMERIC '12.00'), 2) AS lineas_promedio_mes,
    SUM(p.remitos) AS remitos,
    COALESCE(ANY_VALUE(nc.notas_credito), 0) AS notas_credito,
    COALESCE(ANY_VALUE(pr.listas_precios), 0) AS listas_precios,
    NUMERIC '0.00' AS tasa_descarte_pct
  FROM distribuidora.pedidos AS p
  INNER JOIN lineas_anio AS l
    ON p.anio = l.anio
  LEFT JOIN nc_anio AS nc
    ON p.anio = nc.anio
  LEFT JOIN precios_anio AS pr
    ON p.anio = pr.anio
  GROUP BY p.anio
),
auditoria_tablas AS (
  SELECT
    'Auditoría crudos y descartes' AS bloque,
    t.tabla_origen AS detalle,
    t.orden,
    t.filas_crudas,
    t.filas_limpias,
    COALESCE(d.filas_descartadas, 0) AS filas_descartadas,
    COALESCE(d.descartes_prueba, 0) AS descartes_prueba,
    COALESCE(d.descartes_duplicado, 0) AS descartes_duplicado,
    0 AS depositos,
    0 AS clientes_activos,
    0 AS lineas_venta,
    NUMERIC '0.00' AS lineas_promedio_mes,
    0 AS remitos,
    0 AS notas_credito,
    0 AS listas_precios,
    ROUND(
      SAFE_DIVIDE(CAST(COALESCE(d.filas_descartadas, 0) AS NUMERIC), CAST(t.filas_crudas AS NUMERIC)) * 100,
      2
    ) AS tasa_descarte_pct
  FROM (
    SELECT 'crudo_productos' AS tabla_origen, 10 AS orden, (SELECT COUNT(*) FROM distribuidora.crudo_productos) AS filas_crudas, (SELECT COUNT(*) FROM distribuidora.productos) AS filas_limpias
    UNION ALL SELECT 'crudo_precios_mensuales', 11, (SELECT COUNT(*) FROM distribuidora.crudo_precios_mensuales), (SELECT COUNT(*) FROM distribuidora.precios_vigentes)
    UNION ALL SELECT 'crudo_clientes', 12, (SELECT COUNT(*) FROM distribuidora.crudo_clientes), (SELECT COUNT(*) FROM distribuidora.clientes)
    UNION ALL SELECT 'crudo_costos_despacho', 13, (SELECT COUNT(*) FROM distribuidora.crudo_costos_despacho), (SELECT COUNT(*) FROM distribuidora.costos_despacho)
    UNION ALL SELECT 'crudo_pedidos', 14, (SELECT COUNT(*) FROM distribuidora.crudo_pedidos), (SELECT COUNT(*) FROM distribuidora.lineas_venta)
    UNION ALL SELECT 'crudo_remitos', 15, (SELECT COUNT(*) FROM distribuidora.crudo_remitos), (SELECT COUNT(*) FROM distribuidora.remitos)
    UNION ALL SELECT 'crudo_notas_credito', 16, (SELECT COUNT(*) FROM distribuidora.crudo_notas_credito), (SELECT COUNT(*) FROM distribuidora.notas_credito)
  ) AS t
  LEFT JOIN (
    SELECT
      tabla_origen,
      COUNT(*) AS filas_descartadas,
      COUNTIF(motivo_descarte = 'registro_prueba') AS descartes_prueba,
      COUNTIF(motivo_descarte = 'duplicado_exacto') AS descartes_duplicado
    FROM distribuidora.descartes
    GROUP BY tabla_origen
  ) AS d
    ON t.tabla_origen = d.tabla_origen
)
SELECT
  bloque,
  detalle,
  filas_crudas,
  filas_limpias,
  filas_descartadas,
  descartes_prueba,
  descartes_duplicado,
  tasa_descarte_pct,
  depositos,
  clientes_activos,
  lineas_venta,
  lineas_promedio_mes,
  remitos,
  notas_credito,
  listas_precios
FROM (
  SELECT * FROM escala_anual
  UNION ALL
  SELECT * FROM auditoria_tablas
)
ORDER BY orden;

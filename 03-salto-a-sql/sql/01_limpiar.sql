-- ==============================================================================
-- 01_limpiar.sql — Limpieza, normalización y armado del modelo analítico
-- Negocio inventado: Distribuidora «Horno Sur» (panaderías y pizzerías, Uruguay)
-- Moneda: Pesos uruguayos ($ UYU) con impuestos incluidos
-- Horizonte: 24 meses (enero 2025 – diciembre 2026; lunes a sábado)
--
-- Reglas clave implementadas:
--   1. Ningún descarte en silencio: cada fila rechazada se guarda en
--      distribuidora.descartes con tabla_origen y motivo_descarte.
--   2. Deduplicación determinista con ROW_NUMBER() sobre la clave natural.
--   3. Parseo tolerante de fechas (YYYY-MM-DD y DD/MM/YYYY) y decimales con coma
--      mediante SAFE_CAST y SAFE.PARSE_DATE.
--   4. Vigencias de precios calculadas con LEAD(vigencia_desde) OVER (...).
--   5. Notas de crédito (solo 2026, grano nro_pedido + cod_producto) normalizadas
--      en signo y revertidas sobre Venta y Costo imputadas a fecha_pedido.
--   6. Retención a 45 días en grano (anio, cod_cliente) con fecha de corte fija
--      (16/11 de cada año), de modo que el Año 1 (2025) es 100 % inmutable al
--      sumar los datos del Año 2 (2026).
-- ==============================================================================

CREATE SCHEMA IF NOT EXISTS distribuidora;

-- ------------------------------------------------------------------------------
-- 1. Staging de las 7 tablas crudas con diagnóstico trazable (motivo_descarte)
-- ------------------------------------------------------------------------------

CREATE TEMP TABLE stg_productos AS
WITH base AS (
  SELECT
    UPPER(TRIM(cod_producto)) AS cod_producto,
    REGEXP_REPLACE(TRIM(producto), r'\s+', ' ') AS producto,
    REGEXP_REPLACE(TRIM(categoria), r'\s+', ' ') AS categoria,
    REGEXP_REPLACE(TRIM(unidad), r'\s+', ' ') AS unidad,
    UPPER(TRIM(es_top_quiebre)) = 'SI' AS es_top_quiebre,
    CONTAINS_SUBSTR(UPPER(COALESCE(cod_producto, '')), 'PRUEBA') AS es_prueba
  FROM distribuidora.crudo_productos
),
numerada AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY es_prueba, cod_producto
      ORDER BY producto, categoria
    ) AS rn
  FROM base
)
SELECT
  *,
  CASE
    WHEN es_prueba THEN 'registro_prueba'
    WHEN cod_producto IS NULL OR cod_producto = '' THEN 'dato_invalido'
    WHEN rn > 1 THEN 'duplicado_exacto'
    ELSE NULL
  END AS motivo_descarte
FROM numerada;

CREATE TEMP TABLE stg_costos_despacho AS
WITH base AS (
  SELECT
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(zona), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN 'montevideo' THEN 'Montevideo'
      WHEN 'area metropolitana' THEN 'Área Metropolitana'
      WHEN 'interior' THEN 'Interior'
      ELSE NULL
    END AS zona,
    ROUND(SAFE_CAST(REPLACE(TRIM(flete_base), ',', '.') AS NUMERIC), 2) AS flete_base,
    ROUND(SAFE_CAST(REPLACE(TRIM(recargo_rearmado), ',', '.') AS NUMERIC), 2) AS recargo_rearmado,
    ROUND(SAFE_CAST(REPLACE(TRIM(costo_redespacho), ',', '.') AS NUMERIC), 2) AS costo_redespacho,
    CONTAINS_SUBSTR(UPPER(COALESCE(zona, '')), 'PRUEBA') AS es_prueba,
    TRIM(zona) AS clave_cruda
  FROM distribuidora.crudo_costos_despacho
),
numerada AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY es_prueba, zona
      ORDER BY flete_base, recargo_rearmado
    ) AS rn
  FROM base
)
SELECT
  *,
  CASE
    WHEN es_prueba THEN 'registro_prueba'
    WHEN zona IS NULL OR flete_base IS NULL OR recargo_rearmado IS NULL OR costo_redespacho IS NULL THEN 'dato_invalido'
    WHEN rn > 1 THEN 'duplicado_exacto'
    ELSE NULL
  END AS motivo_descarte
FROM numerada;

CREATE TEMP TABLE stg_precios_mensuales AS
WITH base AS (
  SELECT
    UPPER(TRIM(cod_producto)) AS cod_producto,
    COALESCE(
      SAFE.PARSE_DATE('%Y-%m-%d', TRIM(vigencia_desde)),
      SAFE.PARSE_DATE('%d/%m/%Y', TRIM(vigencia_desde))
    ) AS vigencia_desde,
    ROUND(SAFE_CAST(REPLACE(TRIM(precio_unitario), ',', '.') AS NUMERIC), 2) AS precio_unitario,
    ROUND(SAFE_CAST(REPLACE(TRIM(costo_unitario), ',', '.') AS NUMERIC), 2) AS costo_unitario,
    CONTAINS_SUBSTR(UPPER(COALESCE(cod_producto, '')), 'PRUEBA') AS es_prueba
  FROM distribuidora.crudo_precios_mensuales
),
numerada AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY es_prueba, cod_producto, vigencia_desde
      ORDER BY precio_unitario, costo_unitario
    ) AS rn
  FROM base
)
SELECT
  *,
  CASE
    WHEN es_prueba THEN 'registro_prueba'
    WHEN cod_producto IS NULL OR vigencia_desde IS NULL OR precio_unitario IS NULL OR costo_unitario IS NULL THEN 'dato_invalido'
    WHEN rn > 1 THEN 'duplicado_exacto'
    ELSE NULL
  END AS motivo_descarte
FROM numerada;

CREATE TEMP TABLE stg_clientes AS
WITH base AS (
  SELECT
    UPPER(TRIM(cod_cliente)) AS cod_cliente,
    REGEXP_REPLACE(TRIM(nombre_cliente), r'\s+', ' ') AS nombre_cliente,
    REGEXP_REPLACE(TRIM(rubro), r'\s+', ' ') AS rubro,
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(zona), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN 'montevideo' THEN 'Montevideo'
      WHEN 'area metropolitana' THEN 'Área Metropolitana'
      WHEN 'interior' THEN 'Interior'
      ELSE NULL
    END AS zona,
    COALESCE(
      SAFE.PARSE_DATE('%Y-%m-%d', TRIM(fecha_alta)),
      SAFE.PARSE_DATE('%d/%m/%Y', TRIM(fecha_alta))
    ) AS fecha_alta,
    CONTAINS_SUBSTR(UPPER(COALESCE(cod_cliente, '')), 'PRUEBA') AS es_prueba
  FROM distribuidora.crudo_clientes
),
numerada AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY es_prueba, cod_cliente
      ORDER BY fecha_alta, nombre_cliente
    ) AS rn
  FROM base
)
SELECT
  *,
  CASE
    WHEN es_prueba THEN 'registro_prueba'
    WHEN cod_cliente IS NULL OR zona IS NULL OR fecha_alta IS NULL THEN 'dato_invalido'
    WHEN rn > 1 THEN 'duplicado_exacto'
    ELSE NULL
  END AS motivo_descarte
FROM numerada;

CREATE TEMP TABLE stg_pedidos AS
WITH base AS (
  SELECT
    UPPER(TRIM(nro_pedido)) AS nro_pedido,
    SAFE_CAST(ROUND(SAFE_CAST(REPLACE(TRIM(nro_linea), ',', '.') AS NUMERIC), 0) AS INT64) AS nro_linea,
    COALESCE(
      SAFE.PARSE_DATE('%Y-%m-%d', TRIM(fecha_pedido)),
      SAFE.PARSE_DATE('%d/%m/%Y', TRIM(fecha_pedido))
    ) AS fecha_pedido,
    SAFE.PARSE_TIME('%H:%M', TRIM(hora_pedido)) AS hora_pedido_t,
    FORMAT_TIME('%H:%M', SAFE.PARSE_TIME('%H:%M', TRIM(hora_pedido))) AS hora_pedido,
    COALESCE(
      SAFE.PARSE_DATE('%Y-%m-%d', TRIM(fecha_prometida)),
      SAFE.PARSE_DATE('%d/%m/%Y', TRIM(fecha_prometida))
    ) AS fecha_prometida,
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(deposito), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN 'montevideo' THEN 'Montevideo'
      WHEN 'canelones' THEN 'Canelones'
      ELSE NULL
    END AS deposito,
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(zona), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN 'montevideo' THEN 'Montevideo'
      WHEN 'area metropolitana' THEN 'Área Metropolitana'
      WHEN 'interior' THEN 'Interior'
      ELSE NULL
    END AS zona,
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(vendedor), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN 'martin sosa' THEN 'Martín Sosa'
      WHEN 'lucia ferreyra' THEN 'Lucía Ferreyra'
      WHEN 'diego acosta' THEN 'Diego Acosta'
      WHEN 'sofia mendez' THEN 'Sofía Méndez'
      WHEN 'nicolas peralta' THEN 'Nicolás Peralta'
      ELSE NULL
    END AS vendedor,
    UPPER(TRIM(cod_cliente)) AS cod_cliente,
    UPPER(TRIM(cod_producto)) AS cod_producto,
    SAFE_CAST(ROUND(SAFE_CAST(REPLACE(TRIM(cantidad), ',', '.') AS NUMERIC), 0) AS INT64) AS cantidad,
    (
      CONTAINS_SUBSTR(UPPER(COALESCE(nro_pedido, '')), 'PRUEBA')
      OR CONTAINS_SUBSTR(UPPER(COALESCE(cod_cliente, '')), 'PRUEBA')
    ) AS es_prueba
  FROM distribuidora.crudo_pedidos
),
numerada AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY
        es_prueba, nro_pedido, nro_linea, fecha_pedido, hora_pedido,
        fecha_prometida, deposito, zona, vendedor, cod_cliente, cod_producto, cantidad
      ORDER BY fecha_pedido
    ) AS rn_exacto
  FROM base
),
por_clave AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY es_prueba, nro_pedido, nro_linea, rn_exacto
      ORDER BY fecha_pedido, cod_producto, cantidad
    ) AS rn_clave
  FROM numerada
)
SELECT
  *,
  CASE
    WHEN es_prueba THEN 'registro_prueba'
    WHEN nro_pedido IS NULL
      OR nro_linea IS NULL
      OR fecha_pedido IS NULL
      OR hora_pedido_t IS NULL
      OR fecha_prometida IS NULL
      OR deposito IS NULL
      OR zona IS NULL
      OR vendedor IS NULL
      OR cod_cliente IS NULL
      OR cod_producto IS NULL
      OR cantidad IS NULL
      OR cantidad <= 0 THEN 'dato_invalido'
    WHEN rn_exacto > 1 THEN 'duplicado_exacto'
    WHEN rn_clave > 1 THEN 'clave_duplicada_con_diferencia'
    ELSE NULL
  END AS motivo_descarte
FROM por_clave;

CREATE TEMP TABLE stg_remitos AS
WITH base AS (
  SELECT
    UPPER(TRIM(id_remito)) AS id_remito,
    UPPER(TRIM(nro_pedido)) AS nro_pedido,
    SAFE_CAST(ROUND(SAFE_CAST(REPLACE(TRIM(nro_viaje), ',', '.') AS NUMERIC), 0) AS INT64) AS nro_viaje,
    COALESCE(
      SAFE.PARSE_DATE('%Y-%m-%d', TRIM(fecha_despacho)),
      SAFE.PARSE_DATE('%d/%m/%Y', TRIM(fecha_despacho))
    ) AS fecha_despacho,
    COALESCE(
      SAFE.PARSE_DATE('%Y-%m-%d', TRIM(fecha_entrega)),
      SAFE.PARSE_DATE('%d/%m/%Y', TRIM(fecha_entrega))
    ) AS fecha_entrega,
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(deposito), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN 'montevideo' THEN 'Montevideo'
      WHEN 'canelones' THEN 'Canelones'
      ELSE NULL
    END AS deposito,
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(zona), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN 'montevideo' THEN 'Montevideo'
      WHEN 'area metropolitana' THEN 'Área Metropolitana'
      WHEN 'interior' THEN 'Interior'
      ELSE NULL
    END AS zona,
    CASE LOWER(REGEXP_REPLACE(NORMALIZE(REGEXP_REPLACE(TRIM(COALESCE(motivo_parcial, '')), r'\s+', ' '), NFD), r'\pM', ''))
      WHEN '' THEN ''
      WHEN 'pedido post-15:00 sin stock armado' THEN 'Pedido post-15:00 sin stock armado'
      WHEN 'error de armado en deposito' THEN 'Error de armado en depósito'
      WHEN 'faltante de proveedor' THEN 'Faltante de proveedor'
      ELSE REGEXP_REPLACE(TRIM(motivo_parcial), r'\s+', ' ')
    END AS motivo_parcial,
    UPPER(TRIM(sin_faltante_definitivo)) = 'SI' AS sin_faltante_definitivo,
    (
      CONTAINS_SUBSTR(UPPER(COALESCE(id_remito, '')), 'PRUEBA')
      OR CONTAINS_SUBSTR(UPPER(COALESCE(nro_pedido, '')), 'PRUEBA')
    ) AS es_prueba
  FROM distribuidora.crudo_remitos
),
numerada AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY es_prueba, id_remito
      ORDER BY fecha_despacho, fecha_entrega
    ) AS rn
  FROM base
)
SELECT
  *,
  CASE
    WHEN es_prueba THEN 'registro_prueba'
    WHEN id_remito IS NULL
      OR nro_pedido IS NULL
      OR nro_viaje IS NULL
      OR fecha_despacho IS NULL
      OR fecha_entrega IS NULL
      OR deposito IS NULL
      OR zona IS NULL THEN 'dato_invalido'
    WHEN rn > 1 THEN 'duplicado_exacto'
    ELSE NULL
  END AS motivo_descarte
FROM numerada;

CREATE TEMP TABLE stg_notas_credito AS
WITH base AS (
  SELECT
    UPPER(TRIM(nro_nc)) AS nro_nc,
    COALESCE(
      SAFE.PARSE_DATE('%Y-%m-%d', TRIM(fecha_nc)),
      SAFE.PARSE_DATE('%d/%m/%Y', TRIM(fecha_nc))
    ) AS fecha_nc,
    UPPER(TRIM(nro_pedido)) AS nro_pedido,
    UPPER(TRIM(cod_producto)) AS cod_producto,
    ABS(SAFE_CAST(ROUND(SAFE_CAST(REPLACE(TRIM(cantidad_nc), ',', '.') AS NUMERIC), 0) AS INT64)) AS cantidad_nc,
    ROUND(ABS(SAFE_CAST(REPLACE(TRIM(importe_venta_nc), ',', '.') AS NUMERIC)), 2) AS importe_venta_nc,
    ROUND(ABS(SAFE_CAST(REPLACE(TRIM(importe_costo_nc), ',', '.') AS NUMERIC)), 2) AS importe_costo_nc,
    REGEXP_REPLACE(TRIM(motivo_nc), r'\s+', ' ') AS motivo_nc,
    (
      CONTAINS_SUBSTR(UPPER(COALESCE(nro_nc, '')), 'PRUEBA')
      OR CONTAINS_SUBSTR(UPPER(COALESCE(nro_pedido, '')), 'PRUEBA')
    ) AS es_prueba
  FROM distribuidora.crudo_notas_credito
),
numerada AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY
        es_prueba, nro_nc, fecha_nc, nro_pedido, cod_producto,
        cantidad_nc, importe_venta_nc, importe_costo_nc
      ORDER BY fecha_nc, nro_nc
    ) AS rn_exacto
  FROM base
),
por_clave AS (
  SELECT
    *,
    ROW_NUMBER() OVER (
      PARTITION BY es_prueba, nro_nc, rn_exacto
      ORDER BY fecha_nc, nro_pedido, cod_producto
    ) AS rn_clave
  FROM numerada
)
SELECT
  *,
  CASE
    WHEN es_prueba THEN 'registro_prueba'
    WHEN nro_nc IS NULL
      OR fecha_nc IS NULL
      OR nro_pedido IS NULL
      OR cod_producto IS NULL
      OR cantidad_nc IS NULL
      OR importe_venta_nc IS NULL
      OR importe_costo_nc IS NULL THEN 'dato_invalido'
    WHEN rn_exacto > 1 THEN 'duplicado_exacto'
    WHEN rn_clave > 1 THEN 'clave_duplicada_con_diferencia'
    ELSE NULL
  END AS motivo_descarte
FROM por_clave;

-- ------------------------------------------------------------------------------
-- 2. Tabla de auditoría de descartes (trazabilidad completa, 0 borrados en silencio)
-- ------------------------------------------------------------------------------

CREATE OR REPLACE TABLE distribuidora.descartes AS
SELECT
  'crudo_productos' AS tabla_origen,
  CAST(NULL AS INT64) AS anio_registro,
  cod_producto AS clave_registro,
  motivo_descarte
FROM stg_productos
WHERE motivo_descarte IS NOT NULL

UNION ALL

SELECT
  'crudo_costos_despacho' AS tabla_origen,
  CAST(NULL AS INT64) AS anio_registro,
  COALESCE(zona, clave_cruda) AS clave_registro,
  motivo_descarte
FROM stg_costos_despacho
WHERE motivo_descarte IS NOT NULL

UNION ALL

SELECT
  'crudo_precios_mensuales' AS tabla_origen,
  EXTRACT(YEAR FROM vigencia_desde) AS anio_registro,
  CONCAT(COALESCE(cod_producto, ''), '|', COALESCE(CAST(vigencia_desde AS STRING), '')) AS clave_registro,
  motivo_descarte
FROM stg_precios_mensuales
WHERE motivo_descarte IS NOT NULL

UNION ALL

SELECT
  'crudo_clientes' AS tabla_origen,
  EXTRACT(YEAR FROM fecha_alta) AS anio_registro,
  cod_cliente AS clave_registro,
  motivo_descarte
FROM stg_clientes
WHERE motivo_descarte IS NOT NULL

UNION ALL

SELECT
  'crudo_pedidos' AS tabla_origen,
  EXTRACT(YEAR FROM fecha_pedido) AS anio_registro,
  CONCAT(COALESCE(nro_pedido, ''), '#', COALESCE(CAST(nro_linea AS STRING), '')) AS clave_registro,
  motivo_descarte
FROM stg_pedidos
WHERE motivo_descarte IS NOT NULL

UNION ALL

SELECT
  'crudo_remitos' AS tabla_origen,
  EXTRACT(YEAR FROM fecha_despacho) AS anio_registro,
  id_remito AS clave_registro,
  motivo_descarte
FROM stg_remitos
WHERE motivo_descarte IS NOT NULL

UNION ALL

SELECT
  'crudo_notas_credito' AS tabla_origen,
  EXTRACT(YEAR FROM fecha_nc) AS anio_registro,
  CONCAT(COALESCE(nro_nc, ''), '|', COALESCE(nro_pedido, ''), '|', COALESCE(cod_producto, '')) AS clave_registro,
  motivo_descarte
FROM stg_notas_credito
WHERE motivo_descarte IS NOT NULL;

-- ------------------------------------------------------------------------------
-- 3. Tablas maestras y operativas limpias
-- ------------------------------------------------------------------------------

CREATE OR REPLACE TABLE distribuidora.productos AS
SELECT
  cod_producto,
  producto,
  categoria,
  unidad,
  es_top_quiebre
FROM stg_productos
WHERE motivo_descarte IS NULL;

CREATE OR REPLACE TABLE distribuidora.costos_despacho AS
SELECT
  zona,
  flete_base,
  recargo_rearmado,
  costo_redespacho
FROM stg_costos_despacho
WHERE motivo_descarte IS NULL;

-- Vigencias mensuales de precios con LEAD (2025 plano; subas mensuales desde 2026-01-01)
CREATE OR REPLACE TABLE distribuidora.precios_vigentes AS
SELECT
  cod_producto,
  vigencia_desde,
  DATE_SUB(
    LEAD(vigencia_desde) OVER (PARTITION BY cod_producto ORDER BY vigencia_desde),
    INTERVAL 1 DAY
  ) AS vigencia_hasta,
  precio_unitario,
  costo_unitario
FROM stg_precios_mensuales
WHERE motivo_descarte IS NULL;

CREATE OR REPLACE TABLE distribuidora.clientes AS
SELECT
  cod_cliente,
  nombre_cliente,
  rubro,
  zona,
  fecha_alta,
  EXTRACT(YEAR FROM fecha_alta) AS anio_alta
FROM stg_clientes
WHERE motivo_descarte IS NULL;

CREATE OR REPLACE TABLE distribuidora.remitos AS
SELECT
  id_remito,
  nro_pedido,
  nro_viaje,
  fecha_despacho,
  fecha_entrega,
  deposito,
  zona,
  motivo_parcial,
  sin_faltante_definitivo
FROM stg_remitos
WHERE motivo_descarte IS NULL;

CREATE OR REPLACE TABLE distribuidora.notas_credito AS
SELECT
  nro_nc,
  fecha_nc,
  nro_pedido,
  cod_producto,
  cantidad_nc,
  importe_venta_nc,
  importe_costo_nc,
  motivo_nc
FROM stg_notas_credito
WHERE motivo_descarte IS NULL;

-- ------------------------------------------------------------------------------
-- 4. Líneas de venta (precio vigente por LEAD + reversión de NC sobre fecha_pedido)
-- ------------------------------------------------------------------------------

CREATE OR REPLACE TABLE distribuidora.lineas_venta AS
WITH nc_por_linea AS (
  SELECT
    nro_pedido,
    cod_producto,
    SUM(cantidad_nc) AS cantidad_nc,
    ROUND(SUM(importe_venta_nc), 2) AS importe_venta_nc,
    ROUND(SUM(importe_costo_nc), 2) AS importe_costo_nc
  FROM distribuidora.notas_credito
  GROUP BY nro_pedido, cod_producto
),
valorizadas AS (
  SELECT
    p.nro_pedido,
    p.nro_linea,
    p.fecha_pedido,
    EXTRACT(YEAR FROM p.fecha_pedido) AS anio,
    FORMAT_DATE('%Y-%m', p.fecha_pedido) AS mes,
    p.hora_pedido,
    p.hora_pedido_t >= TIME '15:00:00' AS post_15,
    p.fecha_prometida,
    p.deposito,
    p.zona,
    p.vendedor,
    p.cod_cliente,
    p.cod_producto,
    p.cantidad AS cantidad_bruta,
    COALESCE(nc.cantidad_nc, 0) AS cantidad_nc,
    p.cantidad - COALESCE(nc.cantidad_nc, 0) AS cantidad,
    pr.precio_unitario,
    pr.costo_unitario,
    ROUND(pr.precio_unitario * CAST(p.cantidad AS NUMERIC), 2) AS venta_bruta,
    COALESCE(nc.importe_venta_nc, NUMERIC '0.00') AS venta_nc,
    ROUND(pr.costo_unitario * CAST(p.cantidad AS NUMERIC), 2) AS costo_bruto,
    COALESCE(nc.importe_costo_nc, NUMERIC '0.00') AS costo_nc
  FROM stg_pedidos AS p
  INNER JOIN distribuidora.precios_vigentes AS pr
    ON p.cod_producto = pr.cod_producto
   AND p.fecha_pedido >= pr.vigencia_desde
   AND (pr.vigencia_hasta IS NULL OR p.fecha_pedido <= pr.vigencia_hasta)
  LEFT JOIN nc_por_linea AS nc
    ON p.nro_pedido = nc.nro_pedido
   AND p.cod_producto = nc.cod_producto
  WHERE p.motivo_descarte IS NULL
)
SELECT
  nro_pedido,
  nro_linea,
  fecha_pedido,
  anio,
  mes,
  hora_pedido,
  post_15,
  fecha_prometida,
  deposito,
  zona,
  vendedor,
  cod_cliente,
  cod_producto,
  cantidad_bruta,
  cantidad_nc,
  cantidad,
  precio_unitario,
  costo_unitario,
  venta_bruta,
  venta_nc,
  ROUND(venta_bruta - venta_nc, 2) AS venta,
  costo_bruto,
  costo_nc,
  ROUND(costo_bruto - costo_nc, 2) AS costo,
  ROUND((venta_bruta - venta_nc) - (costo_bruto - costo_nc), 2) AS margen_comercial
FROM valorizadas;

-- ------------------------------------------------------------------------------
-- 5. Pedidos a nivel encabezado (1 fila por pedido con OTIF, re-despacho y Queda)
-- ------------------------------------------------------------------------------

CREATE OR REPLACE TABLE distribuidora.pedidos AS
WITH ventas_por_pedido AS (
  SELECT
    nro_pedido,
    MIN(fecha_pedido) AS fecha_pedido,
    MIN(anio) AS anio,
    MIN(mes) AS mes,
    MIN(hora_pedido) AS hora_pedido,
    LOGICAL_OR(post_15) AS post_15,
    MIN(fecha_prometida) AS fecha_prometida,
    MIN(deposito) AS deposito,
    MIN(zona) AS zona,
    MIN(vendedor) AS vendedor,
    MIN(cod_cliente) AS cod_cliente,
    ROUND(SUM(venta_bruta), 2) AS venta_bruta,
    ROUND(SUM(venta_nc), 2) AS venta_nc,
    ROUND(SUM(venta), 2) AS venta,
    ROUND(SUM(costo_bruto), 2) AS costo_bruto,
    ROUND(SUM(costo_nc), 2) AS costo_nc,
    ROUND(SUM(costo), 2) AS costo,
    ROUND(SUM(margen_comercial), 2) AS margen_comercial
  FROM distribuidora.lineas_venta
  GROUP BY nro_pedido
),
remitos_por_pedido AS (
  SELECT
    nro_pedido,
    COUNT(*) AS remitos,
    MAX(fecha_entrega) AS fecha_entrega_final,
    LOGICAL_AND(sin_faltante_definitivo) AS sin_faltante_remitos,
    COALESCE(MAX(NULLIF(motivo_parcial, '')), '') AS motivo_parcial
  FROM distribuidora.remitos
  GROUP BY nro_pedido
),
integrado AS (
  SELECT
    v.nro_pedido,
    v.fecha_pedido,
    v.anio,
    v.mes,
    CASE
      WHEN (v.deposito = 'Montevideo' AND v.fecha_pedido < DATE '2025-07-01')
        OR (v.deposito = 'Canelones' AND v.fecha_pedido < DATE '2026-08-01')
      THEN 'Antes del estándar'
      ELSE 'Después del estándar'
    END AS etapa_lean,
    v.hora_pedido,
    v.post_15,
    -- Corte comercial 15:00: prometido para el día hábil siguiente (lunes a sábado)
    (
      v.post_15
      AND v.fecha_prometida <= DATE_ADD(
        v.fecha_pedido,
        INTERVAL IF(EXTRACT(DAYOFWEEK FROM v.fecha_pedido) = 7, 2, 1) DAY
      )
    ) AS post_15_fuera_regla,
    v.fecha_prometida,
    r.fecha_entrega_final,
    v.deposito,
    v.zona,
    v.vendedor,
    v.cod_cliente,
    r.remitos,
    r.remitos > 1 AS es_parcial,
    (r.sin_faltante_remitos AND v.venta_nc = NUMERIC '0.00') AS sin_faltante_definitivo,
    r.motivo_parcial,
    v.venta_bruta,
    v.venta_nc,
    v.venta,
    v.costo_bruto,
    v.costo_nc,
    v.costo,
    v.margen_comercial,
    cd.flete_base,
    ROUND(CAST(r.remitos - 1 AS NUMERIC) * (cd.flete_base + cd.recargo_rearmado), 2) AS costo_redespacho
  FROM ventas_por_pedido AS v
  INNER JOIN remitos_por_pedido AS r
    ON v.nro_pedido = r.nro_pedido
  INNER JOIN distribuidora.costos_despacho AS cd
    ON v.zona = cd.zona
)
SELECT
  nro_pedido,
  fecha_pedido,
  anio,
  mes,
  etapa_lean,
  hora_pedido,
  post_15,
  post_15_fuera_regla,
  fecha_prometida,
  fecha_entrega_final,
  deposito,
  zona,
  vendedor,
  cod_cliente,
  remitos,
  es_parcial,
  sin_faltante_definitivo,
  motivo_parcial,
  (remitos = 1 AND sin_faltante_definitivo AND fecha_entrega_final <= fecha_prometida) AS es_otif,
  venta_bruta,
  venta_nc,
  venta,
  costo_bruto,
  costo_nc,
  costo,
  margen_comercial,
  flete_base,
  costo_redespacho,
  ROUND(margen_comercial - flete_base - costo_redespacho, 2) AS queda
FROM integrado;

-- ------------------------------------------------------------------------------
-- 6. Retención comercial a 45 días (grano anio + cod_cliente, inmutable v1 vs v2)
--    La ventana se evalúa solo cuando fecha_evento <= 16/11 del mismo año,
--    de modo que fecha_evento + 45 días <= 31/12 y el Año 1 (2025) no cambia
--    al incorporar los datos de 2026.
-- ------------------------------------------------------------------------------

CREATE OR REPLACE TABLE distribuidora.retencion_clientes AS
WITH pedidos_numerados AS (
  SELECT
    anio,
    cod_cliente,
    fecha_pedido,
    nro_pedido,
    deposito,
    es_parcial,
    ROW_NUMBER() OVER (
      PARTITION BY anio, cod_cliente
      ORDER BY fecha_pedido, nro_pedido
    ) AS rn_pedido,
    CASE
      WHEN es_parcial THEN ROW_NUMBER() OVER (
        PARTITION BY anio, cod_cliente, es_parcial
        ORDER BY fecha_pedido, nro_pedido
      )
      ELSE NULL
    END AS rn_parcial
  FROM distribuidora.pedidos
),
deposito_pref AS (
  SELECT
    anio,
    cod_cliente,
    deposito AS deposito_principal
  FROM (
    SELECT
      anio,
      cod_cliente,
      deposito,
      COUNT(*) AS cant_ped,
      ROW_NUMBER() OVER (
        PARTITION BY anio, cod_cliente
        ORDER BY COUNT(*) DESC, deposito ASC
      ) AS rn_dep
    FROM distribuidora.pedidos
    GROUP BY anio, cod_cliente, deposito
  )
  WHERE rn_dep = 1
),
resumen_cliente AS (
  SELECT
    anio,
    cod_cliente,
    COUNT(*) AS pedidos_anio,
    COUNTIF(es_parcial) AS parciales_anio,
    MIN(IF(rn_parcial = 2, fecha_pedido, NULL)) AS fecha_segundo_parcial,
    MIN(IF(rn_parcial = 1, fecha_pedido, NULL)) AS fecha_primer_parcial,
    MIN(IF(rn_pedido = 2, fecha_pedido, NULL)) AS fecha_segundo_pedido,
    MIN(IF(rn_pedido = 1, fecha_pedido, NULL)) AS fecha_primer_pedido
  FROM pedidos_numerados
  GROUP BY anio, cod_cliente
),
eventos AS (
  SELECT
    rc.anio,
    rc.cod_cliente,
    c.nombre_cliente,
    c.zona,
    dp.deposito_principal,
    rc.pedidos_anio,
    rc.parciales_anio,
    CASE
      WHEN rc.parciales_anio = 0 THEN '0 parciales'
      WHEN rc.parciales_anio = 1 THEN '1 parcial'
      ELSE '2 o más parciales'
    END AS tramo_parciales,
    CASE
      WHEN rc.parciales_anio = 0 THEN 1
      WHEN rc.parciales_anio = 1 THEN 2
      ELSE 3
    END AS orden_tramo,
    CASE
      WHEN rc.parciales_anio >= 2 THEN rc.fecha_segundo_parcial
      WHEN rc.parciales_anio = 1 THEN rc.fecha_primer_parcial
      WHEN rc.pedidos_anio >= 2 THEN rc.fecha_segundo_pedido
      ELSE rc.fecha_primer_pedido
    END AS fecha_evento,
    DATE_SUB(DATE(rc.anio, 12, 31), INTERVAL 45 DAY) AS fecha_corte_ventana
  FROM resumen_cliente AS rc
  INNER JOIN distribuidora.clientes AS c
    ON rc.cod_cliente = c.cod_cliente
  INNER JOIN deposito_pref AS dp
    ON rc.anio = dp.anio
   AND rc.cod_cliente = dp.cod_cliente
),
evaluados AS (
  SELECT
    e.anio,
    e.cod_cliente,
    e.nombre_cliente,
    e.zona,
    e.deposito_principal,
    e.pedidos_anio,
    e.parciales_anio,
    e.tramo_parciales,
    e.orden_tramo,
    e.fecha_evento,
    (
      e.fecha_evento <= e.fecha_corte_ventana
      AND (e.parciales_anio > 0 OR e.pedidos_anio >= 2)
    ) AS evaluable_45d,
    CASE
      WHEN e.fecha_evento <= e.fecha_corte_ventana
       AND (e.parciales_anio > 0 OR e.pedidos_anio >= 2)
      THEN COUNT(p2.nro_pedido) > 0
      ELSE NULL
    END AS reordeno_45d
  FROM eventos AS e
  LEFT JOIN distribuidora.pedidos AS p2
    ON p2.cod_cliente = e.cod_cliente
   AND p2.fecha_pedido > e.fecha_evento
   AND p2.fecha_pedido <= DATE_ADD(e.fecha_evento, INTERVAL 45 DAY)
  GROUP BY
    e.anio,
    e.cod_cliente,
    e.nombre_cliente,
    e.zona,
    e.deposito_principal,
    e.pedidos_anio,
    e.parciales_anio,
    e.tramo_parciales,
    e.orden_tramo,
    e.fecha_evento,
    e.fecha_corte_ventana
)
SELECT
  anio,
  cod_cliente,
  nombre_cliente,
  zona,
  deposito_principal,
  pedidos_anio,
  parciales_anio,
  tramo_parciales,
  orden_tramo,
  fecha_evento,
  evaluable_45d,
  reordeno_45d,
  IF(evaluable_45d, NOT reordeno_45d, NULL) AS dejo_de_pedir_45d
FROM evaluados;

-- ------------------------------------------------------------------------------
-- 7. Tabla ejecutiva de Mejora Continua (Antes vs. Después por depósito)
--    El ahorro estimado cuantifica solo el costo directo de re-despachos
--    evitados; nunca monetiza clientes retenidos.
-- ------------------------------------------------------------------------------

CREATE OR REPLACE TABLE distribuidora.mejora_continua AS
WITH por_deposito AS (
  SELECT
    deposito,
    IF(deposito = 'Montevideo', DATE '2025-07-01', DATE '2026-08-01') AS fecha_estandar,
    IF(deposito = 'Montevideo', 'Ene–Jun 2025', 'Abr–Jul 2026') AS periodo_antes,
    IF(deposito = 'Montevideo', 'Jul 2025–Dic 2026', 'Ago–Dic 2026') AS periodo_despues,
    COUNTIF(etapa_lean = 'Antes del estándar') AS pedidos_antes,
    COUNTIF(etapa_lean = 'Después del estándar') AS pedidos_despues,
    COUNTIF(etapa_lean = 'Antes del estándar' AND es_otif) AS otif_antes,
    COUNTIF(etapa_lean = 'Después del estándar' AND es_otif) AS otif_despues,
    COUNTIF(etapa_lean = 'Antes del estándar' AND es_parcial) AS parciales_antes,
    COUNTIF(etapa_lean = 'Después del estándar' AND es_parcial) AS parciales_despues,
    COUNTIF(etapa_lean = 'Antes del estándar' AND post_15) AS post_15_antes,
    COUNTIF(etapa_lean = 'Después del estándar' AND post_15) AS post_15_despues,
    COUNTIF(etapa_lean = 'Antes del estándar' AND post_15_fuera_regla) AS fuera_regla_antes,
    COUNTIF(etapa_lean = 'Después del estándar' AND post_15_fuera_regla) AS fuera_regla_despues,
    ROUND(SUM(IF(etapa_lean = 'Antes del estándar', costo_redespacho, NUMERIC '0.00')), 2) AS costo_redespacho_antes,
    ROUND(SUM(IF(etapa_lean = 'Después del estándar', costo_redespacho, NUMERIC '0.00')), 2) AS costo_redespacho_despues
  FROM distribuidora.pedidos
  GROUP BY deposito
),
tasas AS (
  SELECT
    *,
    SAFE_DIVIDE(CAST(otif_antes AS NUMERIC), CAST(pedidos_antes AS NUMERIC)) AS tasa_otif_antes,
    SAFE_DIVIDE(CAST(otif_despues AS NUMERIC), CAST(pedidos_despues AS NUMERIC)) AS tasa_otif_despues,
    SAFE_DIVIDE(CAST(parciales_antes AS NUMERIC), CAST(pedidos_antes AS NUMERIC)) AS tasa_parciales_antes,
    SAFE_DIVIDE(CAST(parciales_despues AS NUMERIC), CAST(pedidos_despues AS NUMERIC)) AS tasa_parciales_despues,
    SAFE_DIVIDE(CAST(fuera_regla_antes AS NUMERIC), CAST(post_15_antes AS NUMERIC)) AS tasa_fuera_antes,
    SAFE_DIVIDE(CAST(fuera_regla_despues AS NUMERIC), CAST(post_15_despues AS NUMERIC)) AS tasa_fuera_despues,
    SAFE_DIVIDE(costo_redespacho_antes, CAST(parciales_antes AS NUMERIC)) AS costo_medio_redespacho_parcial_antes
  FROM por_deposito
)
SELECT
  deposito,
  fecha_estandar,
  periodo_antes,
  periodo_despues,
  pedidos_antes,
  pedidos_despues,
  ROUND(tasa_otif_antes * 100, 2) AS otif_antes_pct,
  ROUND(tasa_otif_despues * 100, 2) AS otif_despues_pct,
  ROUND((tasa_otif_despues - tasa_otif_antes) * 100, 2) AS mejora_otif_pp,
  parciales_antes,
  parciales_despues,
  ROUND(tasa_parciales_antes * 100, 2) AS parciales_antes_pct,
  ROUND(tasa_parciales_despues * 100, 2) AS parciales_despues_pct,
  ROUND((tasa_parciales_antes - tasa_parciales_despues) * 100, 2) AS reduccion_parciales_pp,
  ROUND(tasa_fuera_antes * 100, 2) AS post_15_fuera_regla_antes_pct,
  ROUND(tasa_fuera_despues * 100, 2) AS post_15_fuera_regla_despues_pct,
  costo_redespacho_antes,
  costo_redespacho_despues,
  ROUND(SAFE_DIVIDE(costo_redespacho_antes, CAST(pedidos_antes AS NUMERIC)), 2) AS costo_redespacho_por_pedido_antes,
  ROUND(SAFE_DIVIDE(costo_redespacho_despues, CAST(pedidos_despues AS NUMERIC)), 2) AS costo_redespacho_por_pedido_despues,
  ROUND(costo_medio_redespacho_parcial_antes, 2) AS costo_medio_redespacho_parcial_antes,
  ROUND((tasa_parciales_antes - tasa_parciales_despues) * CAST(pedidos_despues AS NUMERIC), 2) AS parciales_evitados_estimados,
  ROUND(
    (tasa_parciales_antes - tasa_parciales_despues)
    * CAST(pedidos_despues AS NUMERIC)
    * costo_medio_redespacho_parcial_antes,
    2
  ) AS ahorro_estimado_redespacho,
  'Estimación solo sobre costo directo de re-despachos evitados (sin monetizar retención)' AS nota_estimacion
FROM tasas;

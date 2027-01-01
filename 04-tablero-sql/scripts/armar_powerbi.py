"""Arma el Tablero Power BI v2 (04-tablero-sql/powerbi/DistribuidoraSQL.pbip) reconectado a BigQuery SQL.

Conserva exactamente las 3 páginas base y todas las medidas de v1 (02-tablero-excel),
cambia la fuente Power Query a GoogleBigQuery.Database (esquema `distribuidora`, parámetro `Proyecto`),
extiende el calendario a 24 meses (2025-2026) con filtros `Año` y `Depósito`,
y suma la Página 4: `Mejora continua` (Antes vs. Después por depósito).

Uso:
    python3 04-tablero-sql/scripts/armar_powerbi.py
"""
from __future__ import annotations

import os
import sys

RAIZ = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
if os.path.join(RAIZ, 'scripts') not in sys.path:
    sys.path.insert(0, os.path.join(RAIZ, 'scripts'))

from tablero_pbi import (  # noqa: E402
    AN,
    BARRAS,
    C,
    DATE,
    FC,
    FM,
    INT,
    L,
    LOG,
    MEDIO,
    N0,
    NO,
    NUM,
    ORO,
    P,
    PCT1,
    PESO,
    PESO1,
    PROYECTO,
    ROJO,
    SI,
    TXT,
    VERDE,
    VERDE2,
    X,
    anchos,
    bq,
    calendario,
    cerrar_informe,
    cerrar_modelo,
    cero,
    color,
    color_de,
    encabezados,
    filtro,
    filtros,
    fondos,
    guardar_spec,
    iniciar,
    lista,
    m,
    no_filtra,
    o_texto,
    panel,
    solo_filtros,
    tarjeta,
    texto,
    vis,
)
import tablero_pbi as t_  # noqa: E402

DIAS_OPERATIVOS = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']
MOTIVOS_PARCIALES = [
    'Pedido post-15:00 sin stock armado',
    'Error de armado en depósito',
    'Faltante de proveedor',
]
PP1 = '+0.0;-0.0;0.0'


def construir_tablero_sql(out_dir: str | None = None) -> str:
    destino = out_dir or os.path.join(RAIZ, '04-tablero-sql', 'powerbi')
    iniciar(
        'DistribuidoraSQL',
        'distribuidora',
        'Distribuidora inventada',
        [
            ('resumen', 'Resumen', 'Sin filtros: de 1.749 a 9.933 pedidos/año (OTIF 92,3% post-estándar)'),
            ('expedicion', 'Expedición y OTIF', 'Sin filtros: post-15:00 a 24 h salió en partes 52,5%; a 48 h, 7,1%'),
            ('comercial', 'Comercial y clientes', 'Sin filtros: 52,6% (101/192) con ≥2 parciales dejó de pedir >45 d'),
            ('mejora', 'Mejora continua', 'Sin filtros: el estándar subió el OTIF ~18 pp en cada depósito'),
        ],
        out_dir=destino,
        marca_dir=os.path.join(RAIZ, 'marca'),
    )

    # ---------------------------------------------------------------- modelo (BigQuery)
    # 1. Pedidos (grano: 1 fila por pedido; lee distribuidora.pedidos)
    bq(
        'Pedidos',
        'pedidos',
        [
            ('nro_pedido', TXT),
            ('fecha_pedido', DATE),
            ('mes', TXT),
            ('etapa_lean', TXT),
            ('hora_pedido', TXT),
            ('post_15', LOG),
            ('post_15_fuera_regla', LOG),
            ('franja_15', TXT),
            ('orden_franja', INT),
            ('fecha_prometida', DATE),
            ('fecha_entrega_final', DATE),
            ('deposito', TXT),
            ('zona', TXT),
            ('vendedor', TXT),
            ('cod_cliente', TXT),
            ('remitos', INT),
            ('es_parcial', LOG),
            ('sin_faltante_definitivo', LOG),
            ('motivo_parcial', TXT),
            ('es_otif', LOG),
            ('venta', NUM),
            ('costo', NUM),
            ('margen_comercial', NUM),
            ('flete_base', NUM),
            ('costo_redespacho', NUM),
            ('queda', NUM),
        ],
        hidden=(
            'nro_pedido',
            'fecha_pedido',
            'mes',
            'hora_pedido',
            'post_15',
            'post_15_fuera_regla',
            'orden_franja',
            'fecha_prometida',
            'fecha_entrega_final',
            'cod_cliente',
            'remitos',
            'es_parcial',
            'sin_faltante_definitivo',
            'es_otif',
            'venta',
            'costo',
            'margen_comercial',
            'flete_base',
            'costo_redespacho',
            'queda',
        ),
        orden={'franja_15': 'orden_franja'},
        select_cols=[
            'nro_pedido',
            'fecha_pedido',
            'mes',
            'etapa_lean',
            'hora_pedido',
            'post_15',
            'post_15_fuera_regla',
            'fecha_prometida',
            'fecha_entrega_final',
            'deposito',
            'zona',
            'vendedor',
            'cod_cliente',
            'remitos',
            'es_parcial',
            'sin_faltante_definitivo',
            'motivo_parcial',
            'es_otif',
            'venta',
            'costo',
            'margen_comercial',
            'flete_base',
            'costo_redespacho',
            'queda',
        ],
        pasos=[
            (
                'Normalizadas',
                'Table.TransformColumns(Columnas, {{"motivo_parcial", each if _ = null then "" else Text.From(_), type text}})',
            ),
            (
                'ConFranja',
                'Table.AddColumn(Normalizadas, "franja_15", each '
                'if not [post_15] then "Antes de las 15:00 (24 h)" '
                'else if [post_15_fuera_regla] then "Post-15:00 fuera de regla (24 h)" '
                'else "Post-15:00 en regla (48 h)", type text)',
            ),
            (
                'ConOrdenFranja',
                'Table.AddColumn(ConFranja, "orden_franja", each '
                'if not [post_15] then 1 else if [post_15_fuera_regla] then 2 else 3, Int64.Type)',
            ),
        ],
    )

    # 2. LineasVenta (grano: línea de pedido; lee distribuidora.lineas_venta)
    bq(
        'LineasVenta',
        'lineas_venta',
        [
            ('nro_pedido', TXT),
            ('nro_linea', INT),
            ('fecha_pedido', DATE),
            ('deposito', TXT),
            ('zona', TXT),
            ('vendedor', TXT),
            ('cod_cliente', TXT),
            ('cod_producto', TXT),
            ('cantidad', INT),
            ('precio_unitario', NUM),
            ('costo_unitario', NUM),
            ('venta', NUM),
            ('costo', NUM),
            ('margen_comercial', NUM),
        ],
        hidden=(
            'nro_pedido',
            'nro_linea',
            'fecha_pedido',
            'cod_cliente',
            'cod_producto',
            'cantidad',
            'precio_unitario',
            'costo_unitario',
            'venta',
            'costo',
            'margen_comercial',
        ),
    )

    # 3. Productos (maestro de 16 SKUs; lee distribuidora.productos)
    bq(
        'Productos',
        'productos',
        [
            ('cod_producto', TXT),
            ('producto', TXT),
            ('categoria', TXT),
            ('unidad', TXT),
            ('es_top_quiebre', LOG),
        ],
        hidden=('cod_producto',),
    )

    # 4. Clientes (maestro de 220 clientes; lee distribuidora.clientes)
    bq(
        'Clientes',
        'clientes',
        [
            ('cod_cliente', TXT),
            ('nombre_cliente', TXT),
            ('rubro', TXT),
            ('zona', TXT),
            ('fecha_alta', DATE),
            ('anio_alta', INT),
        ],
        hidden=('cod_cliente',),
    )

    # 5. CostosReparto (tarifas parametrizables por zona; lee distribuidora.costos_despacho)
    bq(
        'CostosReparto',
        'costos_despacho',
        [
            ('zona', TXT),
            ('flete_base', NUM),
            ('recargo_rearmado', NUM),
            ('costo_redespacho', NUM),
        ],
    )

    # 6. RetencionClientes (cohorte fija 45d; lee distribuidora.retencion_clientes)
    bq(
        'RetencionClientes',
        'retencion_clientes',
        [
            ('anio', INT),
            ('cod_cliente', TXT),
            ('nombre_cliente', TXT),
            ('zona', TXT),
            ('deposito_principal', TXT),
            ('pedidos_anio', INT),
            ('parciales_anio', INT),
            ('tramo_parciales', TXT),
            ('orden_tramo', INT),
            ('fecha_evento', DATE),
            ('evaluable_45d', LOG),
            ('reordeno_45d', LOG),
            ('dejo_de_pedir_45d', LOG),
        ],
        hidden=('cod_cliente', 'orden_tramo', 'fecha_evento', 'evaluable_45d', 'reordeno_45d', 'dejo_de_pedir_45d'),
        orden={'tramo_parciales': 'orden_tramo'},
    )

    # 7. MejoraContinua (Antes vs. Después por depósito; lee distribuidora.mejora_continua)
    bq(
        'MejoraContinua',
        'mejora_continua',
        [
            ('deposito', TXT),
            ('fecha_estandar', DATE),
            ('periodo_antes', TXT),
            ('periodo_despues', TXT),
            ('pedidos_antes', INT),
            ('pedidos_despues', INT),
            ('otif_antes_pct', NUM),
            ('otif_despues_pct', NUM),
            ('mejora_otif_pp', NUM),
            ('parciales_antes', INT),
            ('parciales_despues', INT),
            ('parciales_antes_pct', NUM),
            ('parciales_despues_pct', NUM),
            ('reduccion_parciales_pp', NUM),
            ('post_15_fuera_regla_antes_pct', NUM),
            ('post_15_fuera_regla_despues_pct', NUM),
            ('costo_redespacho_antes', NUM),
            ('costo_redespacho_despues', NUM),
            ('costo_redespacho_por_pedido_antes', NUM),
            ('costo_redespacho_por_pedido_despues', NUM),
            ('costo_medio_redespacho_parcial_antes', NUM),
            ('parciales_evitados_estimados', NUM),
            ('ahorro_estimado_redespacho', NUM),
            ('nota_estimacion', TXT),
        ],
        hidden=(
            'pedidos_antes',
            'pedidos_despues',
            'otif_antes_pct',
            'otif_despues_pct',
            'mejora_otif_pp',
            'parciales_antes',
            'parciales_despues',
            'parciales_antes_pct',
            'parciales_despues_pct',
            'reduccion_parciales_pp',
            'post_15_fuera_regla_antes_pct',
            'post_15_fuera_regla_despues_pct',
            'costo_redespacho_antes',
            'costo_redespacho_despues',
            'costo_redespacho_por_pedido_antes',
            'costo_redespacho_por_pedido_despues',
            'costo_medio_redespacho_parcial_antes',
            'parciales_evitados_estimados',
            'ahorro_estimado_redespacho',
        ),
    )

    # Dimensiones calculadas: Calendario 24 meses, Depositos (puente limpio 1:N), Simulador
    calendario('2025, 1, 1', '2026, 12, 31', inicio_mes=True)
    lista('Depositos', 'deposito', [('Montevideo', 1), ('Canelones', 2)])
    lista(
        'Simulador',
        'Reducción parciales',
        [('25 de cada 100', 25), ('50 de cada 100', 50), ('75 de cada 100', 75)],
    )

    # ---------------------------------------------------------------- medidas
    # Base comercial y logística (47 medidas con nombres 100 % idénticos a v1)
    m('Venta', 'Base', PESO, 'SUM ( Pedidos[venta] )', 'Venta neta en pesos uruguayos, impuestos incluidos.')
    m('Costo de mercadería', 'Base', PESO, 'SUM ( Pedidos[costo] )', 'Costo neto de mercadería vendida.')
    m('Margen comercial', 'Base', PESO, '[Venta] - [Costo de mercadería]', 'Venta neta menos costo de mercadería.')
    m('Flete base', 'Base', PESO, 'SUM ( Pedidos[flete_base] )', 'Costo del primer viaje según zona.')
    m('Costo de re-despacho', 'Base', PESO, 'SUM ( Pedidos[costo_redespacho] )', 'Viajes adicionales más recargo de re-armado por entregas parciales.')
    m('Flete + re-despacho', 'Base', PESO, '[Flete base] + [Costo de re-despacho]', 'Costo total de expedición.')
    m('Queda', 'Base', PESO, '[Margen comercial] - [Flete base] - [Costo de re-despacho]', 'Margen neto después de expedición (Queda + Flete base + Costo de re-despacho = Margen comercial).')
    m('Margen %', 'Base', PCT1, 'IF ( COALESCE ( [Venta], 0 ) <> 0, DIVIDE ( [Margen comercial], [Venta], 0 ) )', 'Margen comercial sobre venta.')
    m('Queda %', 'Base', PCT1, 'IF ( COALESCE ( [Venta], 0 ) <> 0, DIVIDE ( [Queda], [Venta], 0 ) )', 'Margen neto post-expedición sobre venta.')

    # Expedición y OTIF
    m('Pedidos', 'Expedición', N0, 'DISTINCTCOUNT ( Pedidos[nro_pedido] )', 'Cantidad de pedidos despachados.')
    m('Pedidos OTIF', 'Expedición', N0, 'CALCULATE ( [Pedidos], KEEPFILTERS ( Pedidos[es_otif] = TRUE () ) )', 'Pedidos entregados completos y en fecha prometida.')
    m('OTIF %', 'Expedición', PCT1, 'IF ( NOT ISBLANK ( [Pedidos] ), DIVIDE ( COALESCE ( [Pedidos OTIF], 0 ), [Pedidos], 0 ) )', 'Porcentaje de pedidos completos y a tiempo.')
    m('Entregas parciales', 'Expedición', N0, 'CALCULATE ( [Pedidos], KEEPFILTERS ( Pedidos[es_parcial] = TRUE () ) )', 'Pedidos que requirieron más de un remito.')
    m('% entregas parciales', 'Expedición', PCT1, 'IF ( NOT ISBLANK ( [Pedidos] ), DIVIDE ( COALESCE ( [Entregas parciales], 0 ), [Pedidos], 0 ) )', 'Porcentaje de pedidos con entrega parcial.')
    m('Pedidos post-15', 'Expedición', N0, 'CALCULATE ( [Pedidos], KEEPFILTERS ( Pedidos[post_15] = TRUE () ) )', 'Pedidos tomados desde las 15:00.')
    m('Pedidos post-15 fuera de regla', 'Expedición', N0, 'CALCULATE ( [Pedidos], KEEPFILTERS ( Pedidos[post_15_fuera_regla] = TRUE () ) )', 'Pedidos tomados desde las 15:00 prometidos para el día hábil siguiente.')
    m('% post-15 fuera de regla', 'Expedición', PCT1, 'IF ( NOT ISBLANK ( [Pedidos post-15] ), DIVIDE ( COALESCE ( [Pedidos post-15 fuera de regla], 0 ), [Pedidos post-15], 0 ) )', 'Porcentaje de pedidos post-15:00 prometidos a 24 h fuera de regla.')

    # Simulador
    m('Costo re-despacho por mes', 'Simulador', PESO, 'DIVIDE ( [Costo de re-despacho], DISTINCTCOUNT ( Pedidos[mes] ), 0 )', 'Promedio mensual del costo de re-despacho en el período filtrado.')
    m(
        'Ahorro por mes',
        'Simulador',
        PESO,
        '''VAR Parte = SELECTEDVALUE ( Simulador[Valor], 50 ) / 100
RETURN
    Parte * [Costo re-despacho por mes]''',
        'Ahorro mensual directo estimado si se reduce ese porcentaje de re-despachos.',
    )

    # Comercial y retención 45d (filtra limpiamente por Año vía TREATAS y por Depósito vía relación 1:N)
    m('Clientes activos', 'Comercial', N0, 'DISTINCTCOUNT ( Pedidos[cod_cliente] )', 'Clientes distintos con al menos un pedido en el período.')
    m(
        'Clientes evaluables 45d',
        'Retención',
        N0,
        '''CALCULATE (
    COUNTROWS ( RetencionClientes ),
    KEEPFILTERS ( RetencionClientes[evaluable_45d] = TRUE () ),
    TREATAS ( VALUES ( Calendario[Año] ), RetencionClientes[anio] )
)''',
        'Clientes con fecha de evento hasta el 16/11 del año seleccionado (ventana completa de 45 días).',
    )
    m(
        'Clientes que abandonan 45d',
        'Retención',
        N0,
        '''CALCULATE (
    COUNTROWS ( RetencionClientes ),
    KEEPFILTERS ( RetencionClientes[evaluable_45d] = TRUE () ),
    KEEPFILTERS ( RetencionClientes[dejo_de_pedir_45d] = TRUE () ),
    TREATAS ( VALUES ( Calendario[Año] ), RetencionClientes[anio] )
)''',
        'Clientes evaluables que no volvieron a pedir en los 45 días posteriores al evento.',
    )
    m('% abandono 45d', 'Retención', PCT1, 'IF ( NOT ISBLANK ( [Clientes evaluables 45d] ), DIVIDE ( COALESCE ( [Clientes que abandonan 45d], 0 ), [Clientes evaluables 45d], 0 ) )', 'Porcentaje de clientes que dejan de pedir en los 45 días siguientes.')
    m('% abandono 45d (2+ parciales)', 'Retención', PCT1, 'CALCULATE ( [% abandono 45d], KEEPFILTERS ( RetencionClientes[tramo_parciales] = "2 o más parciales" ) )', 'Tasa de abandono a 45 días entre clientes con 2 o más entregas parciales.')
    m('% abandono 45d (0 parciales)', 'Retención', PCT1, 'CALCULATE ( [% abandono 45d], KEEPFILTERS ( RetencionClientes[tramo_parciales] = "0 parciales" ) )', 'Tasa de abandono a 45 días entre clientes sin entregas parciales.')

    # Mejora continua (Página 4 — agregaciones exactas desde distribuidora.mejora_continua)
    m('Pedidos antes (Lean)', 'Mejora continua', N0, 'SUM ( MejoraContinua[pedidos_antes] )', 'Pedidos acumulados antes de instalar el estándar Lean.')
    m('Pedidos después (Lean)', 'Mejora continua', N0, 'SUM ( MejoraContinua[pedidos_despues] )', 'Pedidos acumulados después de instalar el estándar Lean.')
    m(
        'OTIF antes % (Lean)',
        'Mejora continua',
        PCT1,
        'IF ( NOT ISBLANK ( [Pedidos antes (Lean)] ), DIVIDE ( SUMX ( MejoraContinua, ( MejoraContinua[otif_antes_pct] / 100 ) * MejoraContinua[pedidos_antes] ), [Pedidos antes (Lean)], 0 ) )',
        'OTIF ponderado previo al estándar Lean en los depósitos filtrados.',
    )
    m(
        'OTIF después % (Lean)',
        'Mejora continua',
        PCT1,
        'IF ( NOT ISBLANK ( [Pedidos después (Lean)] ), DIVIDE ( SUMX ( MejoraContinua, ( MejoraContinua[otif_despues_pct] / 100 ) * MejoraContinua[pedidos_despues] ), [Pedidos después (Lean)], 0 ) )',
        'OTIF ponderado posterior al estándar Lean en los depósitos filtrados.',
    )
    m(
        'Mejora OTIF (pp)',
        'Mejora continua',
        PP1,
        'IF ( NOT ISBLANK ( [OTIF antes % (Lean)] ) && NOT ISBLANK ( [OTIF después % (Lean)] ), ( [OTIF después % (Lean)] - [OTIF antes % (Lean)] ) * 100 )',
        'Diferencia en puntos porcentuales del OTIF (Después menos Antes).',
    )
    m(
        'Parciales antes % (Lean)',
        'Mejora continua',
        PCT1,
        'IF ( NOT ISBLANK ( [Pedidos antes (Lean)] ), DIVIDE ( SUM ( MejoraContinua[parciales_antes] ), [Pedidos antes (Lean)], 0 ) )',
        'Porcentaje de entregas parciales antes del estándar.',
    )
    m(
        'Parciales después % (Lean)',
        'Mejora continua',
        PCT1,
        'IF ( NOT ISBLANK ( [Pedidos después (Lean)] ), DIVIDE ( SUM ( MejoraContinua[parciales_despues] ), [Pedidos después (Lean)], 0 ) )',
        'Porcentaje de entregas parciales después del estándar.',
    )
    m(
        'Re-despacho / pedido antes (Lean)',
        'Mejora continua',
        PESO1,
        'IF ( NOT ISBLANK ( [Pedidos antes (Lean)] ), DIVIDE ( SUM ( MejoraContinua[costo_redespacho_antes] ), [Pedidos antes (Lean)], 0 ) )',
        'Costo medio de re-despacho por pedido antes del estándar.',
    )
    m(
        'Re-despacho / pedido después (Lean)',
        'Mejora continua',
        PESO1,
        'IF ( NOT ISBLANK ( [Pedidos después (Lean)] ), DIVIDE ( SUM ( MejoraContinua[costo_redespacho_despues] ), [Pedidos después (Lean)], 0 ) )',
        'Costo medio de re-despacho por pedido después del estándar.',
    )
    m(
        'Parciales evitados estimados',
        'Mejora continua',
        N0,
        'SUM ( MejoraContinua[parciales_evitados_estimados] )',
        'Estimación de entregas parciales evitadas aplicando la reducción de tasa sobre los pedidos posteriores.',
    )
    m(
        'Ahorro estimado en re-despachos',
        'Mejora continua',
        PESO,
        'SUM ( MejoraContinua[ahorro_estimado_redespacho] )',
        'Estimación directa sobre costo de re-despachos evitados (sin monetizar retención de clientes).',
    )

    # Variantes para tarjetas (sin «(En blanco)» ante filtros vacíos o pedidos con venta neta = 0)
    cero(
        'Venta',
        'Margen comercial',
        'Flete + re-despacho',
        'Queda',
        'Pedidos',
        'Entregas parciales',
        'Costo de re-despacho',
        'Pedidos post-15 fuera de regla',
        'Ahorro por mes',
        'Clientes activos',
        'Ahorro estimado en re-despachos',
    )
    o_texto('OTIF %', 'Sin pedidos', antes='Pedidos')
    m(
        'Margen % (tarjeta)',
        'Tarjetas',
        None,
        'IF ( COALESCE ( [Venta], 0 ) = 0, "Sin ventas", FORMAT ( COALESCE ( [Margen %], 0 ), "0.0%", "es-ES" ) )',
    )
    o_texto('% abandono 45d (2+ parciales)', 'Sin evaluables')
    m(
        'Mejora OTIF (pp) (tarjeta)',
        'Tarjetas',
        None,
        'IF ( ISBLANK ( [Mejora OTIF (pp)] ), "Sin datos", FORMAT ( [Mejora OTIF (pp)], "+0.0;-0.0;0.0", "es-ES" ) & " pp" )',
    )
    o_texto('Parciales después % (Lean)', 'Sin datos', antes='Pedidos después (Lean)')
    o_texto('Re-despacho / pedido después (Lean)', 'Sin datos', antes='Pedidos después (Lean)')

    # Textos de detalle en tarjetas (solo en visual tipo card, con formato negativo explícito "-$ " y locale "es-ES")
    m('Texto venta', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin pedidos en el filtro", FORMAT ( [Pedidos], "#,0", "es-ES" ) & " pedidos en el período" )')
    m('Texto margen', 'Formato', None, 'IF ( COALESCE ( [Venta], 0 ) = 0, "sin ventas", FORMAT ( [Margen %], "0.0%", "es-ES" ) & " sobre venta" )')
    m('Texto flete', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin re-despachos", "re-despacho: " & FORMAT ( COALESCE ( [Costo de re-despacho], 0 ), "$ #,0;-$ #,0;$ 0", "es-ES" ) )')
    m('Texto queda', 'Formato', None, 'IF ( COALESCE ( [Venta], 0 ) = 0, "sin ventas", FORMAT ( [Queda %], "0.0%", "es-ES" ) & " de la venta" )')
    m('Texto otif', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin pedidos", FORMAT ( COALESCE ( [Pedidos OTIF], 0 ), "#,0", "es-ES" ) & " completos a tiempo" )')
    m('Texto parciales', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin pedidos", FORMAT ( [% entregas parciales], "0.0%", "es-ES" ) & " de los pedidos" )')
    m('Texto post-15', 'Formato', None, 'IF ( ISBLANK ( [Pedidos post-15] ), "sin pedidos post-15", FORMAT ( [% post-15 fuera de regla], "0.0%", "es-ES" ) & " de los post-15:00" )')
    m('Texto ahorro', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin re-despachos en el filtro", "en promedio el re-despacho cuesta " & FORMAT ( [Costo re-despacho por mes], "$ #,0;-$ #,0;$ 0", "es-ES" ) & " / mes" )')
    m('Texto abandono 45d', 'Formato', None, 'IF ( ISBLANK ( [% abandono 45d (0 parciales)] ), "sin base con 0 parciales", "vs. " & FORMAT ( [% abandono 45d (0 parciales)], "0.0%", "es-ES" ) & " con 0 parciales" )')
    m(
        'Texto mejora OTIF',
        'Formato',
        None,
        'IF ( ISBLANK ( [OTIF antes % (Lean)] ) || ISBLANK ( [OTIF después % (Lean)] ), "sin datos en el filtro", FORMAT ( [OTIF antes % (Lean)], "0.0%", "es-ES" ) & " antes → " & FORMAT ( [OTIF después % (Lean)], "0.0%", "es-ES" ) & " después" )',
    )
    m(
        'Texto parciales mejora',
        'Formato',
        None,
        'IF ( ISBLANK ( [Parciales antes % (Lean)] ) || ISBLANK ( [Parciales después % (Lean)] ), "sin datos en el filtro", "antes " & FORMAT ( [Parciales antes % (Lean)], "0.0%", "es-ES" ) & " (" & FORMAT ( ( [Parciales después % (Lean)] - [Parciales antes % (Lean)] ) * 100, "+0.0;-0.0;0.0", "es-ES" ) & " pp)" )',
    )
    m(
        'Texto re-despacho pedido',
        'Formato',
        None,
        'IF ( ISBLANK ( [Re-despacho / pedido antes (Lean)] ), "sin datos en el filtro", "antes " & FORMAT ( [Re-despacho / pedido antes (Lean)], "$ #,0.0;-$ #,0.0;$ 0.0", "es-ES" ) & " / pedido" )',
    )
    m(
        'Texto ahorro estimado',
        'Formato',
        None,
        'IF ( ISBLANK ( [Parciales evitados estimados] ), "sin entregas parciales evitadas", "est.: " & FORMAT ( [Parciales evitados estimados], "#,0", "es-ES" ) & " entregas parciales evitadas" )',
    )

    cerrar_modelo(
        [
            ('Pedidos', 'fecha_pedido', 'Calendario', 'Date'),
            ('Pedidos', 'cod_cliente', 'Clientes', 'cod_cliente'),
            ('Pedidos', 'deposito', 'Depositos', 'deposito'),
            ('LineasVenta', 'fecha_pedido', 'Calendario', 'Date'),
            ('LineasVenta', 'cod_producto', 'Productos', 'cod_producto'),
            ('RetencionClientes', 'deposito_principal', 'Depositos', 'deposito'),
            ('MejoraContinua', 'deposito', 'Depositos', 'deposito'),
        ],
        parametro=('Proyecto', PROYECTO),
    )

    # ---------------------------------------------------------------- páginas
    encabezados(
        {
            'resumen': '24 meses (ene 2025 – dic 2026) · BigQuery SQL de Distribuidora «Horno Sur». «Queda» = margen comercial menos flete base y re-despacho',
            'expedicion': 'Motivos de entrega parcial, comparación antes vs. después de las 15:00 y simulador mensual de ahorro en re-despachos (2025–2026)',
            'comercial': 'Desempeño de los 5 vendedores (margen neto post-expedición y corte 15:00) y pausas >45 días según parciales sufridas',
            'mejora': 'Antes vs. Después por depósito (jul 2025 Montevideo · abr 2026 apertura Canelones · ago 2026 réplica). Ahorro: estimación directa de re-despachos',
        }
    )

    ANIO = ('Calendario', 'Año', 'Año')
    DEP = ('Depositos', 'deposito', 'Depósito')
    ZONA = ('Pedidos', 'zona', 'Zona')
    VEND = ('Pedidos', 'vendedor', 'Vendedor')
    ETAPA = ('Pedidos', 'etapa_lean', 'Etapa Lean')
    DIA = ('Calendario', 'Día', 'Día de la semana', DIAS_OPERATIVOS)
    mes_ord = (FC('Calendario', 'Mes'), 'Ascending')
    # Líneas de 24 meses: eje de fechas continuo, así entran los 24 puntos sin barra de desplazamiento
    ini_mes = FC('Calendario', 'Inicio de mes')
    ini_ord = (ini_mes, 'Ascending')
    EJE_FECHA = P(showAxisTitle=NO, axisType=t_.T('Scalar'))
    # Barras con nombres largos: más lugar para la etiqueta, así no se corta con «…»
    # Tablas angostas: letra de 9 para que cada cifra entre en una sola línea
    LETRA_TABLA = {'values': P(fontSize=L('9D')), 'total': P(fontSize=L('9D')), 'columnHeaders': P(autoSizeColumnWidth=NO, fontSize=L('9D'))}
    BARRAS_LARGAS = dict(BARRAS, categoryAxis=P(showAxisTitle=NO, maxMarginFactor=L('45L')))
    W5 = (AN - 4 * 12) / 5  # 200.8 px para 5 tarjetas con 12 px de separación

    # -------------------- Página 1: Resumen --------------------
    p = 'resumen'
    filtros(p, [ANIO, DEP, ZONA, VEND, DIA], x=X, y=82, an=200)
    for i, (tit, med, sub) in enumerate(
        [
            ('Venta', 'Venta (o cero)', 'Texto venta'),
            ('Margen comercial', 'Margen comercial (o cero)', 'Texto margen'),
            ('Flete + re-despacho', 'Flete + re-despacho (o cero)', 'Texto flete'),
            ('Queda', 'Queda (o cero)', 'Texto queda'),
            ('OTIF %', 'OTIF % (tarjeta)', 'Texto otif'),
        ]
    ):
        tarjeta(p, f'k{i}', X + i * (W5 + 12), 156, W5, tit, med, sub, al=100)

    vis(
        p,
        'margen3',
        'columnChart',
        X,
        268,
        640,
        438,
        roles={
            'Category': [FC('Calendario', 'Mes')],
            'Y': [FM('Queda'), FM('Flete base'), FM('Costo de re-despacho')],
        },
        title='Las 3 partes del margen comercial, mes a mes (24 meses)',
        sort=mes_ord,
        obj={
            'dataPoint': [color('Queda', VERDE), color('Flete base', ORO), color('Costo de re-despacho', ROJO)],
            'categoryAxis': P(showAxisTitle=NO),
        },
    )
    vis(
        p,
        'otif_mes',
        'lineChart',
        X + 652,
        268,
        400,
        212,
        roles={'Category': [(ini_mes, 'Mes')], 'Y': [FM('OTIF %')]},
        title='OTIF mensual (24 meses): estándar sostenido',
        sort=ini_ord,
        obj={
            'dataPoint': [color('OTIF %', VERDE2)],
            'lineStyles': P(strokeWidth=L('3D'), showMarker=SI),
            'legend': P(show=NO),
            'categoryAxis': EJE_FECHA,
            'valueAxis': P(start=L('0D')),
        },
    )
    panel(
        p,
        X + 652,
        492,
        400,
        214,
        'Qué dicen los números (24 meses)',
        [
            'Año 1 (2025) conciliado al peso con Excel: 1.749 pedidos, $ 18.898.960 de venta y $ 3.389.255 de Queda.',
            'Año 2 (2026): 2 depósitos, 220 clientes y 9.933 pedidos ($ 143.812.413 de venta; OTIF 89,2%).',
            'Total 24 meses: $ 162.711.373 de venta, $ 30.803.006 de Queda y 88,2% de OTIF.',
        ],
    )
    solo_filtros(p)

    # -------------------- Página 2: Expedición y OTIF --------------------
    p = 'expedicion'
    filtros(p, [ANIO, DEP, ZONA, ETAPA, DIA], x=X, y=82, an=200)
    for i, (tit, med, sub) in enumerate(
        [
            ('Pedidos', 'Pedidos (o cero)', None),
            ('OTIF %', 'OTIF % (tarjeta)', None),
            ('Entregas parciales', 'Entregas parciales (o cero)', 'Texto parciales'),
            ('Costo de re-despacho', 'Costo de re-despacho (o cero)', None),
            ('Post-15 fuera de regla', 'Pedidos post-15 fuera de regla (o cero)', 'Texto post-15'),
        ]
    ):
        tarjeta(p, f'k{i}', X + i * (W5 + 12), 156, W5, tit, med, sub, al=100)

    vis(
        p,
        'motivos',
        'clusteredBarChart',
        X,
        268,
        640,
        212,
        roles={
            'Category': [(FC('Pedidos', 'motivo_parcial'), 'Motivo de entrega parcial')],
            'Y': [FM('Costo de re-despacho')],
            'Tooltips': [FM('Entregas parciales')],
        },
        title='Costo de re-despacho por motivo de entrega parcial',
        sort=(FM('Costo de re-despacho'), 'Descending'),
        solo=('Pedidos', 'motivo_parcial', MOTIVOS_PARCIALES),
        obj=dict(BARRAS_LARGAS, dataPoint=P(fill=C(ROJO))),
    )
    vis(
        p,
        'franja',
        'clusteredBarChart',
        X,
        492,
        640,
        214,
        roles={
            'Category': [(FC('Pedidos', 'franja_15'), 'Franja horaria y regla 15:00')],
            'Y': [FM('% entregas parciales')],
            'Tooltips': [FM('Pedidos'), FM('OTIF %'), FM('Costo de re-despacho')],
        },
        title='% de entregas parciales: antes vs. después de las 15:00',
        sort=(FC('Pedidos', 'franja_15'), 'Ascending'),
        obj=dict(BARRAS_LARGAS, dataPoint=P(fill=C(ORO))),
    )

    t_.OSC.setdefault(p, []).append((X + 652, 268, 400, 438))
    texto(
        p,
        'sim_titulo',
        X + 664,
        276,
        376,
        88,
        [
            [('¿Cuánto queda de más si bajamos parciales?', '12pt', ORO, True)],
            [('Elegí qué parte de los re-despachos evitás con el corte de las 15:00 y el checklist.', '10pt', '#FFFAF4', False)],
        ],
    )
    filtro(
        p,
        X + 672,
        372,
        360,
        'Simulador',
        'Reducción parciales',
        'Re-despachos evitados (de cada 100)',
        valor='50 de cada 100',
        al=66,
    )
    tarjeta(
        p,
        'sim_kpi',
        X + 672,
        452,
        360,
        'Ahorro mensual en re-despachos',
        'Ahorro por mes (o cero)',
        'Texto ahorro',
        al=112,
    )
    texto(
        p,
        'sim_nota',
        X + 664,
        578,
        376,
        118,
        [
            [('Lectura de 24 meses (sin filtros)', '11pt', ORO, True)],
            [('En 24 meses, post-15:00 a 24 h tuvo 52,5% de parciales (OTIF 44,6%); a 48 h, 7,1% (OTIF 89,3%). En pedidos post-15:00, el estándar bajó parciales de 48,1% antes a 9,0% después (total: 21,7% a 4,4%).', '10pt', '#FFFAF4', False)],
        ],
    )
    solo_filtros(p)

    # -------------------- Página 3: Comercial y clientes --------------------
    p = 'comercial'
    filtros(p, [ANIO, DEP, ZONA, ETAPA, DIA], x=X, y=82, an=200)
    for i, (tit, med, sub) in enumerate(
        [
            ('Clientes activos', 'Clientes activos (o cero)', None),
            ('Venta', 'Venta (o cero)', None),
            ('Margen comercial %', 'Margen % (tarjeta)', None),
            ('Sin pedir >45d (≥2 parciales)', '% abandono 45d (2+ parciales) (tarjeta)', 'Texto abandono 45d'),
        ]
    ):
        tarjeta(p, f'k{i}', X + i * (MEDIO + 12), 156, MEDIO, tit, med, sub, al=100)

    vis(
        p,
        'vend_tabla',
        'tableEx',
        X,
        268,
        640,
        208,
        roles={
            'Values': [
                (FC('Pedidos', 'vendedor'), 'Vendedor'),
                FM('Pedidos'),
                FM('Venta'),
                FM('Margen %'),
                (FM('% post-15 fuera de regla'), 'Post-15 fuera regla'),
                FM('OTIF %'),
                (FM('Costo de re-despacho'), 'Re-despacho'),
                FM('Queda'),
                FM('Queda %'),
            ]
        },
        title='Desempeño comercial y operativo por vendedor',
        sort=(FM('Venta'), 'Descending'),
        obj=dict(
            anchos(
                [
                    ('Pedidos.vendedor', 92),
                    ('Medidas.Pedidos', 56),
                    ('Medidas.Venta', 96),
                    ('Medidas.Margen %', 54),
                    ('Medidas.% post-15 fuera de regla', 66),
                    ('Medidas.OTIF %', 50),
                    ('Medidas.Costo de re-despacho', 74),
                    ('Medidas.Queda', 88),
                    ('Medidas.Queda %', 50),
                ]
            ),
            **LETRA_TABLA,
            grid=P(rowPadding=L('1D')),
        ),
    )
    vis(
        p,
        'vend_bar',
        'clusteredBarChart',
        X + 652,
        268,
        400,
        208,
        roles={
            'Category': [(FC('Pedidos', 'vendedor'), 'Vendedor')],
            'Y': [FM('% post-15 fuera de regla')],
            'Tooltips': [FM('OTIF %'), FM('Queda')],
        },
        title='% post-15:00 fuera de regla por vendedor',
        sort=(FM('% post-15 fuera de regla'), 'Descending'),
        obj=dict(BARRAS, dataPoint=P(fill=C(ROJO))),
    )
    vis(
        p,
        'ret_bar',
        'clusteredBarChart',
        X,
        488,
        320,
        218,
        roles={
            'Category': [(FC('RetencionClientes', 'tramo_parciales'), 'Parciales en el año')],
            'Y': [FM('% abandono 45d')],
        },
        title='% que dejó de pedir >45 días',
        sort=(FC('RetencionClientes', 'tramo_parciales'), 'Ascending'),
        obj=dict(BARRAS_LARGAS, dataPoint=P(fill=C(ROJO))),
    )
    vis(
        p,
        'ret_tabla',
        'tableEx',
        X + 332,
        488,
        308,
        218,
        roles={
            'Values': [
                (FC('RetencionClientes', 'tramo_parciales'), 'Tramo'),
                (FM('Clientes evaluables 45d'), 'Evaluables'),
                (FM('Clientes que abandonan 45d'), 'Sin pedir >45d'),
                (FM('% abandono 45d'), '% >45d'),
            ]
        },
        title='Pausa >45 días (corte 16/11)',
        sort=(FC('RetencionClientes', 'tramo_parciales'), 'Ascending'),
        obj=dict(
            anchos(
                [
                    ('RetencionClientes.tramo_parciales', 106),
                    ('Medidas.Clientes evaluables 45d', 72),
                    ('Medidas.Clientes que abandonan 45d', 60),
                    ('Medidas.% abandono 45d', 54),
                ]
            ),
            **dict(LETRA_TABLA, total=P(totals=NO)),
            grid=P(rowPadding=L('4D')),
        ),
    )
    panel(
        p,
        X + 652,
        488,
        400,
        218,
        'Impacto comercial de las parciales',
        [
            'En 2025–2026 (271 evaluaciones cliente-año, relación creada en los datos): 0 parciales tuvo 4,2% sin pedir >45 d (2 de 48); 1 parcial, 0,0% (0 de 31).',
            'Con 2 o más entregas parciales, 101 de 192 evaluaciones dejaron de pedir >45 días (52,6%). En 2026 los 60 clientes de 2025 vuelven a comprar.',
            'Al filtrar Año = 2025 coincide exacto con Tablero v1: 29 de 44 (65,9%) vs. 0 de 8 (0,0%).',
        ],
    )
    solo_filtros(p)
    for sf in ('fzona', 'fetapa_lean', 'fDía'):
        no_filtra(p, sf, 'k3', 'k3d', 'ret_bar', 'ret_tabla')

    # -------------------- Página 4: Mejora continua --------------------
    p = 'mejora'
    filtro(p, X, 82, 216, 'Depositos', 'deposito', 'Depósito', al=62)
    texto(
        p,
        'hitos_lean',
        X + 228,
        84,
        824,
        58,
        [
            [('Hitos Lean en la curva de 24 meses', '10pt', VERDE, True)],
            [('jul 2025: estándar en Montevideo (corte 15:00 + checklist)   ·   abr 2026: apertura Canelones sin estándar   ·   ago 2026: réplica en Canelones', '9.5pt', '#4F5E55', False)],
        ],
    )
    for i, (tit, med, sub) in enumerate(
        [
            ('Mejora de OTIF (Antes → Después)', 'Mejora OTIF (pp) (tarjeta)', 'Texto mejora OTIF'),
            ('Entregas parciales (Después)', 'Parciales después % (Lean) (tarjeta)', 'Texto parciales mejora'),
            ('Re-despacho / pedido (Después)', 'Re-despacho / pedido después (Lean) (tarjeta)', 'Texto re-despacho pedido'),
            ('Ahorro estimado en re-despachos', 'Ahorro estimado en re-despachos (o cero)', 'Texto ahorro estimado'),
        ]
    ):
        tarjeta(p, f'k{i}', X + i * (MEDIO + 12), 156, MEDIO, tit, med, sub, al=100)

    vis(
        p,
        'otif_dep',
        'lineChart',
        X,
        268,
        640,
        230,
        roles={
            'Category': [(ini_mes, 'Mes')],
            'Series': [FC('Depositos', 'deposito')],
            'Y': [FM('OTIF %')],
        },
        title='OTIF mensual por depósito · Hitos: jul 25 MVD | abr 26 CAN | ago 26 réplica',
        sort=ini_ord,
        obj={
            'dataPoint': [
                color_de('Depositos', 'deposito', 'Montevideo', VERDE),
                color_de('Depositos', 'deposito', 'Canelones', ROJO),
            ],
            'lineStyles': P(strokeWidth=L('3D'), showMarker=SI),
            'legend': P(showTitle=NO),
            'categoryAxis': EJE_FECHA,
            'valueAxis': P(start=L('0D')),
        },
    )
    vis(
        p,
        'mc_tabla',
        'tableEx',
        X,
        510,
        640,
        196,
        roles={
            'Values': [
                (FC('MejoraContinua', 'deposito'), 'Depósito'),
                (FC('MejoraContinua', 'periodo_antes'), 'Antes'),
                (FC('MejoraContinua', 'periodo_despues'), 'Después'),
                (FM('OTIF antes % (Lean)'), 'OTIF ant.'),
                (FM('OTIF después % (Lean)'), 'OTIF des.'),
                (FM('Parciales antes % (Lean)'), 'Parc. ant.'),
                (FM('Parciales después % (Lean)'), 'Parc. des.'),
                (FM('Ahorro estimado en re-despachos'), 'Ahorro est.'),
            ]
        },
        title='Antes vs. Después por depósito (ahorro = estimación directa de re-despachos)',
        sort=(FM('Ahorro estimado en re-despachos'), 'Descending'),
        obj=dict(
            anchos(
                [
                    ('MejoraContinua.deposito', 82),
                    ('MejoraContinua.periodo_antes', 86),
                    ('MejoraContinua.periodo_despues', 104),
                    ('Medidas.OTIF antes % (Lean)', 64),
                    ('Medidas.OTIF después % (Lean)', 64),
                    ('Medidas.Parciales antes % (Lean)', 62),
                    ('Medidas.Parciales después % (Lean)', 62),
                    ('Medidas.Ahorro estimado en re-despachos', 98),
                ]
            ),
            grid=P(rowPadding=L('4D')),
        ),
    )
    panel(
        p,
        X + 652,
        268,
        400,
        438,
        'Lección Lean: estandarizar al escalar',
        [
            'Jul 2025 · Montevideo (18 meses post-estándar): el corte 15:00 + checklist subió el OTIF de 74,6% a 92,7% (+18,1 pp) y bajó parciales de 21,0% a 4,0%.',
            'Abr 2026 · Apertura Canelones: el 2.º depósito arrancó sin estándar en 73,2% de OTIF y 22,1% de parciales (abr–jul 2026).',
            'Ago 2026 · Réplica en Canelones (5 meses): al instalar las reglas, el OTIF subió a 91,1% (+17,9 pp) y el re-despacho bajó de $ 168,9 a $ 42,1/pedido. Total combinado: +18,6 pp.',
            'Nota metodológica: el ahorro de $ 1.091.683 (1.528 entregas parciales evitadas en 18 meses MVD + 5 CAN) supone que sin estándar la tasa previa habría seguido igual y no monetiza retención de clientes (>45 d: 2/48 vs. 101/192).',
        ],
    )
    solo_filtros(p)

    fondos()
    cerrar_informe()
    guardar_spec()
    return os.path.join(destino, 'DistribuidoraSQL.pbip')


if __name__ == '__main__':
    construir_tablero_sql()

"""Arma el Tablero Power BI v1 (02-tablero-excel/powerbi/DistribuidoraExcel.pbip) conectado a la planilla Excel Año 1.

Uso:
    python3 02-tablero-excel/scripts/armar_powerbi.py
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
    ROJO,
    SI,
    TXT,
    VERDE,
    VERDE2,
    X,
    DATE,
    anchos,
    calendario,
    cerrar_informe,
    cerrar_modelo,
    cero,
    color,
    encabezados,
    excel,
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
    tabla_m,
    tarjeta,
    texto,
    vis,
)
import tablero_pbi as t_  # noqa: E402

RUTA_PLANILLA_DEFECTO = r'C:\Datos\Distribuidora_HornoSur_2025.xlsx'
DIAS_OPERATIVOS = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']
MOTIVOS_PARCIALES = [
    'Pedido post-15:00 sin stock armado',
    'Error de armado en depósito',
    'Faltante de proveedor',
]


def construir_tablero_excel(out_dir: str | None = None) -> str:
    destino = out_dir or os.path.join(RAIZ, '02-tablero-excel', 'powerbi')
    iniciar(
        'DistribuidoraExcel',
        'distribuidora',
        'Distribuidora inventada',
        [
            ('resumen', 'Resumen', 'Sin filtros: el corte de las 15:00 llevó el OTIF de 74,6% a 92,1%'),
            ('expedicion', 'Expedición y OTIF', 'Sin filtros: 82,2% de las parciales nació post-15:00'),
            ('comercial', 'Comercial y clientes', 'Sin filtros: 65,9% (29/44) con ≥2 parciales dejó de pedir >45 d'),
        ],
        out_dir=destino,
        marca_dir=os.path.join(RAIZ, 'marca'),
    )

    # ---------------------------------------------------------------- modelo
    # 1. Pedidos (grano: 1 fila por pedido; lee la hoja Despachos de Distribuidora_HornoSur_2025.xlsx
    #    usando las columnas con fórmula cacheadas en el .xlsx para propagar cambios de Costos_Reparto)
    excel(
        'Pedidos',
        'Despachos',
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
            'post_15_fuera_de_regla',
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
            'otif_formula',
            'venta',
            'costo',
            'margen_comercial',
            'flete_formula',
            'redespacho_formula',
            'queda_formula',
        ],
        pasos=[
            (
                'Renombradas',
                'Table.RenameColumns(Columnas, {'
                '{"post_15_fuera_de_regla", "post_15_fuera_regla"}, '
                '{"otif_formula", "es_otif"}, '
                '{"flete_formula", "flete_base"}, '
                '{"redespacho_formula", "costo_redespacho"}, '
                '{"queda_formula", "queda"}})',
            ),
            (
                'Normalizadas',
                'Table.TransformColumns(Renombradas, {'
                '{"etapa_lean", each if _ = "Antes (Ene-Jun)" then "Antes del estándar" else "Después del estándar", type text}, '
                '{"post_15", each _ = "SI", type logical}, '
                '{"post_15_fuera_regla", each _ = "SI", type logical}, '
                '{"es_parcial", each _ = "SI", type logical}, '
                '{"sin_faltante_definitivo", each _ = "SI", type logical}, '
                '{"es_otif", each _ = "SI", type logical}, '
                '{"motivo_parcial", each if _ = null then "" else Text.From(_), type text}})',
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

    # 2. LineasVenta (grano: línea de pedido; lee hoja Pedidos)
    excel(
        'LineasVenta',
        'Pedidos',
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

    # 3. Productos (maestro de 16 SKUs; lee hoja Productos)
    excel(
        'Productos',
        'Productos',
        [
            ('cod_producto', TXT),
            ('producto', TXT),
            ('categoria', TXT),
            ('unidad', TXT),
            ('es_top_quiebre', LOG),
        ],
        hidden=('cod_producto',),
        pasos=[
            ('Normalizadas', 'Table.TransformColumns(Columnas, {{"es_top_quiebre", each _ = "SI", type logical}})'),
        ],
    )

    # 4. CostosReparto (tarifas parametrizables por zona; calcula costo_redespacho en M sin leer celda fórmula)
    excel(
        'CostosReparto',
        'Costos_Reparto',
        [
            ('zona', TXT),
            ('flete_base', NUM),
            ('recargo_rearmado', NUM),
            ('costo_redespacho', NUM),
        ],
        select_cols=['zona', 'flete_base', 'recargo_rearmado'],
        pasos=[
            ('Numericas', 'Table.TransformColumnTypes(Columnas, {{"flete_base", type number}, {"recargo_rearmado", type number}})'),
            ('ConRedespacho', 'Table.AddColumn(Numericas, "costo_redespacho", each [flete_base] + [recargo_rearmado], type number)'),
        ],
    )

    # 5. RetencionClientes (cohorte fija a 45 días con corte 16/11/2025, idéntica a distribuidora.retencion_clientes)
    tabla_m(
        'RetencionClientes',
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
        lines=[
            'let',
            '    Origen = Excel.Workbook(File.Contents(RutaPlanilla), null, true),',
            '    Hoja = Origen{[Item = "Despachos", Kind = "Sheet"]}[Data],',
            '    Encabezados = Table.PromoteHeaders(Hoja, [PromoteAllScalars = true]),',
            '    Base = Table.TransformColumnTypes(Table.SelectColumns(Encabezados, {"nro_pedido", "fecha_pedido", "deposito", "zona", "cod_cliente", "nombre_cliente", "es_parcial"}), {{"nro_pedido", type text}, {"fecha_pedido", type date}, {"deposito", type text}, {"zona", type text}, {"cod_cliente", type text}, {"nombre_cliente", type text}, {"es_parcial", type text}}),',
            '    Agrupado = Table.Group(Base, {"cod_cliente", "nombre_cliente", "zona"}, {{"deposito_principal", each List.First([deposito]), type text}, {"pedidos_anio", each Table.RowCount(_), Int64.Type}, {"parciales_anio", each Table.RowCount(Table.SelectRows(_, (r) => r[es_parcial] = "SI")), Int64.Type}, {"Datos", each Table.Sort(_, {{"fecha_pedido", Order.Ascending}, {"nro_pedido", Order.Ascending}}), type table}}),',
            '    ConAnio = Table.AddColumn(Agrupado, "anio", each 2025, Int64.Type),',
            '    ConTramo = Table.AddColumn(ConAnio, "tramo_parciales", each if [parciales_anio] >= 2 then "2 o más parciales" else if [parciales_anio] = 1 then "1 parcial" else "0 parciales", type text),',
            '    ConOrden = Table.AddColumn(ConTramo, "orden_tramo", each if [parciales_anio] >= 2 then 3 else if [parciales_anio] = 1 then 2 else 1, Int64.Type),',
            '    ConEvento = Table.AddColumn(ConOrden, "fecha_evento", each let Parcs = Table.SelectRows([Datos], (r) => r[es_parcial] = "SI"), FechasP = Parcs[fecha_pedido], FechasT = [Datos][fecha_pedido] in if [parciales_anio] >= 2 then FechasP{1} else if [parciales_anio] = 1 then FechasP{0} else if [pedidos_anio] >= 2 then FechasT{1} else FechasT{0}, type date),',
            '    ConEvaluable = Table.AddColumn(ConEvento, "evaluable_45d", each [fecha_evento] <= #date(2025, 11, 16) and ([parciales_anio] > 0 or [pedidos_anio] >= 2), type logical),',
            '    ConReordeno = Table.AddColumn(ConEvaluable, "reordeno_45d", each if not [evaluable_45d] then null else let Ev = [fecha_evento], Lim = Date.AddDays(Ev, 45), Post = Table.SelectRows([Datos], (r) => r[fecha_pedido] > Ev and r[fecha_pedido] <= Lim) in Table.RowCount(Post) > 0, type logical),',
            '    ConDejo = Table.AddColumn(ConReordeno, "dejo_de_pedir_45d", each if not [evaluable_45d] then null else not [reordeno_45d], type logical),',
            '    SinDatos = Table.RemoveColumns(ConDejo, {"Datos"}),',
            '    Tipos = Table.TransformColumnTypes(SinDatos, {{"anio", Int64.Type}, {"cod_cliente", type text}, {"nombre_cliente", type text}, {"zona", type text}, {"deposito_principal", type text}, {"pedidos_anio", Int64.Type}, {"parciales_anio", Int64.Type}, {"tramo_parciales", type text}, {"orden_tramo", Int64.Type}, {"fecha_evento", type date}, {"evaluable_45d", type logical}, {"reordeno_45d", type logical}, {"dejo_de_pedir_45d", type logical}})',
            'in',
            '    Tipos',
        ],
        hidden=('cod_cliente', 'orden_tramo', 'fecha_evento', 'evaluable_45d', 'reordeno_45d', 'dejo_de_pedir_45d'),
        orden={'tramo_parciales': 'orden_tramo'},
    )

    calendario('2025, 1, 1', '2025, 12, 31')
    lista(
        'Simulador',
        'Reducción parciales',
        [('25 de cada 100', 25), ('50 de cada 100', 50), ('75 de cada 100', 75)],
    )

    # ---------------------------------------------------------------- medidas
    # Base comercial y logística (nombres idénticos en Tablero v1 y v2)
    m('Venta', 'Base', PESO, 'SUM ( Pedidos[venta] )', 'Venta neta en pesos uruguayos, impuestos incluidos.')
    m('Costo de mercadería', 'Base', PESO, 'SUM ( Pedidos[costo] )', 'Costo neto de mercadería vendida.')
    m('Margen comercial', 'Base', PESO, '[Venta] - [Costo de mercadería]', 'Venta neta menos costo de mercadería.')
    m('Flete base', 'Base', PESO, 'SUM ( Pedidos[flete_base] )', 'Costo del primer viaje según zona.')
    m('Costo de re-despacho', 'Base', PESO, 'SUM ( Pedidos[costo_redespacho] )', 'Viajes adicionales más recargo de re-armado por entregas parciales.')
    m('Flete + re-despacho', 'Base', PESO, '[Flete base] + [Costo de re-despacho]', 'Costo total de expedición.')
    m('Queda', 'Base', PESO, '[Margen comercial] - [Flete base] - [Costo de re-despacho]', 'Margen neto después de expedición (Queda + Flete base + Costo de re-despacho = Margen comercial).')
    m('Margen %', 'Base', PCT1, 'IF ( NOT ISBLANK ( [Venta] ), DIVIDE ( [Margen comercial], [Venta], 0 ) )', 'Margen comercial sobre venta.')
    m('Queda %', 'Base', PCT1, 'IF ( NOT ISBLANK ( [Venta] ), DIVIDE ( [Queda], [Venta], 0 ) )', 'Margen neto post-expedición sobre venta.')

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

    # Comercial y retención 45d
    m('Clientes activos', 'Comercial', N0, 'DISTINCTCOUNT ( Pedidos[cod_cliente] )', 'Clientes distintos con al menos un pedido en el período.')
    m('Clientes evaluables 45d', 'Retención', N0, 'CALCULATE ( COUNTROWS ( RetencionClientes ), KEEPFILTERS ( RetencionClientes[evaluable_45d] = TRUE () ) )', 'Clientes con fecha de evento hasta el 16/11 (ventana completa de 45 días).')
    m('Clientes que abandonan 45d', 'Retención', N0, 'CALCULATE ( COUNTROWS ( RetencionClientes ), KEEPFILTERS ( RetencionClientes[evaluable_45d] = TRUE () ), KEEPFILTERS ( RetencionClientes[dejo_de_pedir_45d] = TRUE () ) )', 'Clientes evaluables que no volvieron a pedir en los 45 días posteriores al evento.')
    m('% abandono 45d', 'Retención', PCT1, 'IF ( NOT ISBLANK ( [Clientes evaluables 45d] ), DIVIDE ( COALESCE ( [Clientes que abandonan 45d], 0 ), [Clientes evaluables 45d], 0 ) )', 'Porcentaje de clientes que dejan de pedir en los 45 días siguientes.')
    m('% abandono 45d (2+ parciales)', 'Retención', PCT1, 'CALCULATE ( [% abandono 45d], KEEPFILTERS ( RetencionClientes[tramo_parciales] = "2 o más parciales" ) )', 'Tasa de abandono a 45 días entre clientes con 2 o más entregas parciales.')
    m('% abandono 45d (0 parciales)', 'Retención', PCT1, 'CALCULATE ( [% abandono 45d], KEEPFILTERS ( RetencionClientes[tramo_parciales] = "0 parciales" ) )', 'Tasa de abandono a 45 días entre clientes sin entregas parciales.')

    # Variantes para tarjetas (sin «(En blanco)» ante filtros vacíos)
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
    )
    o_texto('OTIF %', 'Sin pedidos', antes='Pedidos')
    o_texto('Margen %', 'Sin ventas', antes='Venta')
    o_texto('% abandono 45d (2+ parciales)', 'Sin evaluables')

    # Textos de detalle en tarjetas (solo en visual tipo card, con formato monetario negativo explícito "-$ " y locale "es-ES")
    m('Texto venta', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin pedidos en el filtro", FORMAT ( [Pedidos], "#,0", "es-ES" ) & " pedidos en el período" )')
    m('Texto margen', 'Formato', None, 'IF ( ISBLANK ( [Venta] ), "sin ventas", FORMAT ( [Margen %], "0.0%", "es-ES" ) & " sobre venta" )')
    m('Texto flete', 'Formato', None, 'IF ( ISBLANK ( [Costo de re-despacho] ), "sin re-despachos", "re-despacho: " & FORMAT ( COALESCE ( [Costo de re-despacho], 0 ), "$ #,0;-$ #,0;$ 0", "es-ES" ) )')
    m('Texto queda', 'Formato', None, 'IF ( ISBLANK ( [Venta] ), "sin ventas", FORMAT ( [Queda %], "0.0%", "es-ES" ) & " de la venta" )')
    m('Texto otif', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin pedidos", FORMAT ( COALESCE ( [Pedidos OTIF], 0 ), "#,0", "es-ES" ) & " completos a tiempo" )')
    m('Texto parciales', 'Formato', None, 'IF ( ISBLANK ( [Pedidos] ), "sin pedidos", FORMAT ( [% entregas parciales], "0.0%", "es-ES" ) & " de los pedidos" )')
    m('Texto post-15', 'Formato', None, 'IF ( ISBLANK ( [Pedidos post-15] ), "sin pedidos post-15", FORMAT ( [% post-15 fuera de regla], "0.0%", "es-ES" ) & " de los post-15:00" )')
    m('Texto ahorro', 'Formato', None, '"en promedio el re-despacho cuesta " & FORMAT ( [Costo re-despacho por mes], "$ #,0;-$ #,0;$ 0", "es-ES" ) & " / mes"')
    m('Texto abandono 45d', 'Formato', None, 'IF ( ISBLANK ( [% abandono 45d (0 parciales)] ), "sin base con 0 parciales", "vs. " & FORMAT ( [% abandono 45d (0 parciales)], "0.0%", "es-ES" ) & " con 0 parciales (0/8)" )')

    cerrar_modelo(
        [
            ('Pedidos', 'fecha_pedido', 'Calendario', 'Date'),
            ('LineasVenta', 'fecha_pedido', 'Calendario', 'Date'),
            ('LineasVenta', 'cod_producto', 'Productos', 'cod_producto'),
        ],
        parametro=('RutaPlanilla', RUTA_PLANILLA_DEFECTO),
    )

    # ---------------------------------------------------------------- páginas
    encabezados(
        {
            'resumen': 'Año 1 (ene–dic 2025) · Planilla Excel de Distribuidora «Horno Sur». «Queda» = margen comercial menos flete base y re-despacho',
            'expedicion': 'Motivos de entrega parcial, comparación antes vs. después de las 15:00 y simulador mensual de ahorro en re-despachos',
            'comercial': 'Desempeño por vendedor (margen neto post-expedición y corte 15:00) y pausas >45 días según parciales sufridas',
        }
    )

    ZONA = ('Pedidos', 'zona', 'Zona')
    VEND = ('Pedidos', 'vendedor', 'Vendedor')
    ETAPA = ('Pedidos', 'etapa_lean', 'Etapa Lean')
    MES_F = ('Calendario', 'Mes', 'Mes')
    DIA = ('Calendario', 'Día', 'Día de la semana', DIAS_OPERATIVOS)
    mes_ord = (FC('Calendario', 'Mes'), 'Ascending')
    W5 = (AN - 4 * 12) / 5  # 200.8 px para 5 tarjetas con 12 px de separación

    # -------------------- Página 1: Resumen --------------------
    p = 'resumen'
    filtros(p, [ZONA, VEND, ETAPA, DIA], x=X, y=82, an=200)
    for i, (tit, med, sub) in enumerate(
        [
            ('Venta', 'Venta (o cero)', 'Texto venta'),
            ('Margen comercial', 'Margen comercial (o cero)', 'Texto margen'),
            ('Flete + re-despacho', 'Flete + re-despacho (o cero)', 'Texto flete'),
            ('Queda', 'Queda (o cero)', 'Texto queda'),
            ('OTIF — completo y a tiempo', 'OTIF % (tarjeta)', 'Texto otif'),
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
        title='Las 3 partes del margen comercial, mes a mes',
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
        roles={'Category': [FC('Calendario', 'Mes')], 'Y': [FM('OTIF %')]},
        title='OTIF mensual: quiebre Lean desde julio 2025',
        sort=mes_ord,
        obj={
            'dataPoint': [color('OTIF %', VERDE2)],
            'lineStyles': P(strokeWidth=L('3D'), showMarker=SI),
            'legend': P(show=NO),
            'categoryAxis': P(showAxisTitle=NO),
            'valueAxis': P(start=L('0D')),
        },
    )
    panel(
        p,
        X + 652,
        492,
        400,
        214,
        'Qué dicen los números (Año 1)',
        [
            'En ene–jun 2025 el OTIF fue 74,6% con 203 entregas parciales ($ 141.910 en re-despachos).',
            'Desde el 1/7 (corte 15:00 + checklist de armado), el OTIF subió a 92,1% (+17,5 pp) y el re-despacho cayó a $ 26.850 en jul–dic.',
            'Total 2025: $ 18.898.960 de venta, $ 4.324.055 de margen comercial y $ 3.389.255 de Queda.',
        ],
    )
    solo_filtros(p)

    # -------------------- Página 2: Expedición y OTIF --------------------
    p = 'expedicion'
    filtros(p, [MES_F, ZONA, ETAPA, DIA], x=X, y=82, an=200)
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
        obj=dict(BARRAS, dataPoint=P(fill=C(ROJO))),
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
        obj=dict(BARRAS, dataPoint=P(fill=C(ORO))),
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
            [('Lectura de 2025 (sin filtros)', '11pt', ORO, True)],
            [('Prometidos a 24 h después de las 15:00 tuvieron 62,0% de parciales (OTIF 34,4%); a 48 h, 9,8% (OTIF 87,5%). En pedidos post-15:00, el estándar bajó parciales de 55,6% antes a 11,2% después.', '10pt', '#FFFAF4', False)],
        ],
    )
    solo_filtros(p)

    # -------------------- Página 3: Comercial y clientes --------------------
    p = 'comercial'
    filtros(p, [MES_F, ZONA, ETAPA, DIA], x=X, y=82, an=200)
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
                    ('Pedidos.vendedor', 98),
                    ('Medidas.Pedidos', 52),
                    ('Medidas.Venta', 82),
                    ('Medidas.Margen %', 58),
                    ('Medidas.% post-15 fuera de regla', 74),
                    ('Medidas.OTIF %', 54),
                    ('Medidas.Costo de re-despacho', 74),
                    ('Medidas.Queda', 78),
                    ('Medidas.Queda %', 52),
                ]
            ),
            grid=P(rowPadding=L('4D')),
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
            'Category': [(FC('RetencionClientes', 'tramo_parciales'), 'Parciales en 2025')],
            'Y': [FM('% abandono 45d')],
        },
        title='% que dejó de pedir >45 días',
        sort=(FC('RetencionClientes', 'tramo_parciales'), 'Ascending'),
        obj=dict(BARRAS, dataPoint=P(fill=C(ROJO))),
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
                    ('RetencionClientes.tramo_parciales', 108),
                    ('Medidas.Clientes evaluables 45d', 62),
                    ('Medidas.Clientes que abandonan 45d', 62),
                    ('Medidas.% abandono 45d', 60),
                ]
            ),
            total=P(totals=NO),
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
            'En 2025 (relación creada en los datos): con 0 parciales, 0 de 8 clientes dejó de pedir >45 días; con 1 parcial, 0 de 8.',
            'Con 2 o más entregas parciales, 29 de 44 clientes dejaron de pedir >45 días (65,9%).',
            'Cumplir el corte de las 15:00 protege la continuidad de recompra, no solo el costo del viaje.',
        ],
    )
    solo_filtros(p)
    for sf in ('fMes', 'fzona', 'fetapa_lean', 'fDía'):
        no_filtra(p, sf, 'k3', 'k3d', 'ret_bar', 'ret_tabla')

    fondos()
    cerrar_informe()
    guardar_spec()
    return os.path.join(destino, 'DistribuidoraExcel.pbip')


if __name__ == '__main__':
    construir_tablero_excel()

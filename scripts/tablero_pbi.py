"""Motor compartido para armar proyectos de Power BI (.pbip, PBIR 2.0.0) con la marca BERITAN.

Soporta tablas conectadas a Excel (Excel.Workbook con parámetro RutaPlanilla) y a BigQuery
(GoogleBigQuery.Database con parámetro Proyecto). Requiere Pillow.
"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import uuid
from PIL import Image, ImageDraw, ImageFont

B = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
PROYECTO = os.environ.get('PROYECTO_BIGQUERY', 'tu-proyecto')
X, AN, MENU = 204, 1052, 184
MEDIO = (AN - 3 * 12) / 4
ESQ = 'https://developer.microsoft.com/json-schemas/fabric'
S = f'{ESQ}/item/report'

TXT, NUM, INT, DATE, LOG = 'type text', 'type number', 'Int64.Type', 'type date', 'type logical'
SQL = {TXT: 'string', NUM: 'double', INT: 'int64', DATE: 'dateTime', LOG: 'boolean'}

PESO = '\\$ #,0;-\\$ #,0;\\$ 0'
PESO1 = '\\$ #,0.0;-\\$ #,0.0;\\$ 0.0'
PESO2 = '\\$ #,0.00;-\\$ #,0.00;\\$ 0.00'
N0, N1 = '#,0', '#,0.0'
PCT1, PCT, PCT0 = '0.0%', '+0.0%;-0.0%;0.0%', '0%'

VERDE = '#0F3828'
ORO = '#C7AB6E'
GRIS = '#757566'
ARENA = '#E3D5BA'
BRONCE = '#8C7440'
VERDE2 = '#1D5A41'
ROJO = '#A63A2B'
TINTA = '#042315'
CREMA = '#FFFAF4'

COLS: set[tuple[str, str]] = set()
M: list[tuple[str, str, str | None, str, str]] = []
MSQL: dict[str, object] = {}
TABLAS: list[str] = []
RELS: list[tuple[str, str, str, str]] = []
SPEC: list[dict] = []
Z: dict[str, int] = {}
SIN_FILTRO: dict[str, list[tuple[str, str]]] = {}
STRIPES: dict[str, list[tuple[float, float, float]]] = {}
OSC: dict[str, list[tuple[float, float, float, float]]] = {}
SUBTITULOS: dict[str, str] = {}
FONDOS_HECHOS = False

NAME = ''
DATASET = ''
NEGOCIO = ''
PAG: list[tuple[str, str, str]] = []
OUT = ''
SM = ''
RP = ''
MARCA = ''


def iniciar(nombre, dataset, negocio, paginas, out_dir=None, marca_dir=None):
    global NAME, DATASET, NEGOCIO, PAG, OUT, SM, RP, MARCA, FONDOS_HECHOS
    COLS.clear()
    M.clear()
    MSQL.clear()
    TABLAS.clear()
    RELS.clear()
    SPEC.clear()
    Z.clear()
    SIN_FILTRO.clear()
    STRIPES.clear()
    OSC.clear()
    SUBTITULOS.clear()
    FONDOS_HECHOS = False

    NAME, DATASET, NEGOCIO, PAG = nombre, dataset, negocio, list(paginas)
    OUT = os.path.abspath(out_dir) if out_dir else os.path.join(B, 'powerbi')
    MARCA = os.path.abspath(marca_dir) if marca_dir else os.path.join(B, 'marca')
    SM = os.path.join(OUT, f'{NAME}.SemanticModel')
    RP = os.path.join(OUT, f'{NAME}.Report')
    for d in (SM, RP):
        shutil.rmtree(d, ignore_errors=True)


def g(*k):
    return str(uuid.uuid5(uuid.NAMESPACE_URL, NAME + '/' + '/'.join(k)))


def hx(s):
    return hashlib.md5(s.encode('utf-8')).hexdigest()[:20]


def w(path, txt):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write(txt)


def wj(path, obj):
    w(path, json.dumps(obj, ensure_ascii=False, indent=2) + '\n')


# ---------------------------------------------------------------- modelo


def col(t, name, dtype, src=None, fmt=None, hidden=False, sortby=None, calc=False, key=False):
    COLS.add((t, name))
    s = f"\tcolumn '{name}'\n\t\tdataType: {dtype}\n"
    if key:
        s += '\t\tisKey\n'
    if hidden:
        s += '\t\tisHidden\n'
    if fmt:
        s += f'\t\tformatString: {fmt}\n'
    s += f'\t\tlineageTag: {g(t, name)}\n\t\tsummarizeBy: none\n'
    if calc:
        s += '\t\tisNameInferred\n'
    s += f'\t\tsourceColumn: {src or name}\n'
    if sortby:
        s += f"\t\tsortByColumn: '{sortby}'\n"
    return s + '\n\t\tannotation SummarizationSetBy = Automatic\n\n'


def tabla(name, body, extra=''):
    TABLAS.append(name)
    w(f'{SM}/definition/tables/{name}.tmdl', f"table {name}\n{extra}\tlineageTag: {g(name)}\n\n" + body)


def tabla_m(name, cols, lines, hidden=(), orden=None):
    """Tabla del modelo con partición Power Query M personalizada y tipos explícitos."""
    orden = orden or {}
    body = ''.join(
        col(name, c, SQL[t], fmt='Short Date' if t == DATE else None, hidden=c in hidden, sortby=orden.get(c))
        for c, t in cols
    )
    part = f"\tpartition {name} = m\n\t\tmode: import\n\t\tsource =\n" + ''.join(
        f'\t\t\t\t{l}\n' for l in lines
    ) + '\n\tannotation PBI_ResultType = Table\n\n'
    tabla(name, body + part)


def excel(name, hoja, cols, hidden=(), orden=None, select_cols=None, pasos=None):
    """Tabla del modelo que lee una hoja de Excel vía parámetro RutaPlanilla con tipos explícitos."""
    sel = select_cols if select_cols is not None else [c for c, _ in cols]
    cl = ', '.join(f'"{c}"' for c in sel)
    tl = ', '.join('{"%s", %s}' % c for c in cols)
    lines = [
        'let',
        '    Origen = Excel.Workbook(File.Contents(RutaPlanilla), null, true),',
        f'    Hoja = Origen{{[Item = "{hoja}", Kind = "Sheet"]}}[Data],',
        '    Encabezados = Table.PromoteHeaders(Hoja, [PromoteAllScalars = true]),',
        f'    Columnas = Table.SelectColumns(Encabezados, {{{cl}}}),',
    ]
    prev = 'Columnas'
    for step_name, step_expr in (pasos or []):
        lines.append(f'    {step_name} = {step_expr},')
        prev = step_name
    lines.append(f'    Tipos = Table.TransformColumnTypes({prev}, {{{tl}}})')
    lines.extend(['in', '    Tipos'])
    tabla_m(name, cols, lines, hidden=hidden, orden=orden)


def bq(name, origen, cols, hidden=(), orden=None, select_cols=None, pasos=None):
    """Tabla del modelo que lee una tabla de BigQuery vía parámetro Proyecto con tipos explícitos."""
    sel = select_cols if select_cols is not None else [c for c, _ in cols]
    cl = ', '.join(f'"{c}"' for c in sel)
    tl = ', '.join('{"%s", %s}' % c for c in cols)
    lines = [
        'let',
        '    Origen = GoogleBigQuery.Database([BillingProject = Proyecto]),',
        '    Base = Origen{[Name = Proyecto]}[Data],',
        f'    Esquema = Base{{[Name = "{DATASET}", Kind = "Schema"]}}[Data],',
        f'    Tabla = Esquema{{[Name = "{origen}", Kind = "Table"]}}[Data],',
        f'    Columnas = Table.SelectColumns(Tabla, {{{cl}}}),',
    ]
    prev = 'Columnas'
    for step_name, step_expr in (pasos or []):
        lines.append(f'    {step_name} = {step_expr},')
        prev = step_name
    lines.append(f'    Tipos = Table.TransformColumnTypes({prev}, {{{tl}}})')
    lines.extend(['in', '    Tipos'])
    tabla_m(name, cols, lines, hidden=hidden, orden=orden)


def calendario(ini, fin, inicio_mes=False):
    cal = f'''ADDCOLUMNS (
    CALENDAR ( DATE ( {ini} ), DATE ( {fin} ) ),
    "Año", YEAR ( [Date] ),
    "AñoMesNum", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
    "Mes", SWITCH ( MONTH ( [Date] ), 1, "ene", 2, "feb", 3, "mar", 4, "abr", 5, "may", 6, "jun", 7, "jul", 8, "ago", 9, "sep", 10, "oct", 11, "nov", 12, "dic" ) & " " & RIGHT ( YEAR ( [Date] ), 2 ),
    "DiaNum", WEEKDAY ( [Date], 2 ),
    "Día", SWITCH ( WEEKDAY ( [Date], 2 ), 1, "lunes", 2, "martes", 3, "miércoles", 4, "jueves", 5, "viernes", 6, "sábado", 7, "domingo" )
)'''
    if inicio_mes:
        # Fecha del día 1 de cada mes: deja usar un eje de fechas continuo en las líneas de 24 meses
        cal = cal.replace('"DiaNum", WEEKDAY', '"Inicio de mes", DATE ( YEAR ( [Date] ), MONTH ( [Date] ), 1 ),\n    "DiaNum", WEEKDAY')
    c = lambda n, t, **k: col('Calendario', n, t, f'[{n}]', calc=True, **k)
    body = (
        c('Date', 'dateTime', fmt='Short Date', key=True)
        + c('Año', 'int64')
        + c('AñoMesNum', 'int64', hidden=True)
        + c('Mes', 'string', sortby='AñoMesNum')
        + (c('Inicio de mes', 'dateTime', fmt='mmm yy') if inicio_mes else '')
        + c('DiaNum', 'int64', hidden=True)
        + c('Día', 'string', sortby='DiaNum')
        + '\tpartition Calendario = calculated\n\t\tmode: import\n\t\tsource =\n'
        + ''.join(f'\t\t\t\t{l}\n' for l in cal.split('\n'))
        + '\n'
    )
    tabla('Calendario', body, '\tdataCategory: Time\n')


def lista(name, campo, filas):
    """Tabla chica escrita a mano: opciones de un simulador o pasos ordenados. filas: (texto, número)."""
    d = ', '.join('{ "%s", %s }' % f for f in filas)
    body = (
        col(name, campo, 'string', f'[{campo}]', calc=True, sortby='Valor')
        + col(name, 'Valor', 'int64', '[Valor]', calc=True, hidden=True)
        + f'\tpartition {name} = calculated\n\t\tmode: import\n\t\tsource = DATATABLE ( "{campo}", STRING, "Valor", INTEGER, {{ {d} }} )\n\n'
    )
    tabla(name, body)


def m(name, folder, fmt, dax, desc='', sql=None):
    M.append((name, folder, fmt, dax.strip('\n'), desc))
    MSQL[name] = sql


def cero(*nombres):
    """Para tarjetas de sumas y conteos: ante un filtro sin filas muestra 0 en lugar de «(En blanco)»."""
    for n in nombres:
        fmt = next(x[2] for x in M if x[0] == n)
        m(f'{n} (o cero)', 'Tarjetas', fmt, f'COALESCE ( [{n}], 0 )', '', MSQL[n])


def o_texto(n, vacio, antes=None):
    """Para tarjetas de porcentajes y promedios: sin casos muestra el texto aclaratorio."""
    fmt = next(x[2] for x in M if x[0] == n).replace('\\', '')
    if '$' in fmt and ';' not in fmt:
        fmt = f'{fmt};-{fmt};{fmt}'
    valor = f'COALESCE ( [{n}], 0 )' if antes else f'[{n}]'
    m(f'{n} (tarjeta)', 'Tarjetas', None, f'IF ( ISBLANK ( [{antes or n}] ), "{vacio}", FORMAT ( {valor}, "{fmt}", "es-ES" ) )', '', ('como', n))


def cerrar_modelo(relaciones, parametro=None):
    nm = {x[0] for x in M}
    assert len(nm) == len(M), 'Hay medidas con nombre duplicado'
    mb = ''
    for n, folder, fmt, dax, desc in M:
        ls = dax.split('\n')
        if desc:
            mb += f'\t/// {desc}\n'
        if len(ls) == 1:
            mb += f"\tmeasure '{n}' = {ls[0]}\n"
        else:
            mb += f"\tmeasure '{n}' =\n" + ''.join(f'\t\t\t{l}\n' for l in ls)
        if fmt:
            mb += f'\t\tformatString: {fmt}\n'
        mb += f'\t\tdisplayFolder: {folder}\n\t\tlineageTag: {g("medida", n)}\n\n'

    tabla(
        'Medidas',
        mb
        + col('Medidas', 'Columna', 'int64', '[x]', calc=True, hidden=True)
        + '\tpartition Medidas = calculated\n\t\tmode: import\n\t\tsource = ROW ( "x", 0 )\n\n',
    )
    w(
        f'{SM}/definition/relationships.tmdl',
        ''.join(
            f"relationship {g('rel', a, b)}\n\tfromColumn: {a}.{b}\n\ttoColumn: {c}.{d}\n\n"
            for a, b, c, d in relaciones
        ),
    )
    RELS.extend(relaciones)

    param_name, param_val = parametro if parametro else ('Proyecto', PROYECTO)
    param_lit = param_val.replace('"', '""')

    plat = lambda t: {
        '$schema': f'{ESQ}/gitIntegration/platformProperties/2.0.0/schema.json',
        'metadata': {'type': t, 'displayName': NAME},
        'config': {'version': '2.0', 'logicalId': g(t)},
    }
    wj(f'{SM}/definition.pbism', {'$schema': f'{ESQ}/item/semanticModel/definitionProperties/1.0.0/schema.json', 'version': '4.0', 'settings': {}})
    wj(f'{SM}/.platform', plat('SemanticModel'))
    w(f'{SM}/definition/database.tmdl', 'database\n\tcompatibilityLevel: 1567\n\n')
    w(
        f'{SM}/definition/model.tmdl',
        'model Model\n\tculture: es-ES\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tsourceQueryCulture: es-UY\n\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n\n'
        + ''.join(f'ref table {t}\n' for t in TABLAS)
        + '\n',
    )
    w(
        f'{SM}/definition/expressions.tmdl',
        f'expression {param_name} = "{param_lit}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
        f'\tlineageTag: {g("param", param_name)}\n\n'
        '\tannotation PBI_NavigationStepName = Navegación\n\n'
        '\tannotation PBI_ResultType = Text\n\n',
    )
    wj(f'{RP}/definition.pbir', {'$schema': f'{S}/definitionProperties/1.0.0/schema.json', 'version': '4.0', 'datasetReference': {'byPath': {'path': f'../{NAME}.SemanticModel'}}})
    wj(f'{RP}/.platform', plat('Report'))
    wj(f'{RP}/definition/version.json', {'$schema': f'{S}/definition/versionMetadata/1.0.0/schema.json', 'version': '2.0.0'})
    wj(f'{RP}/StaticResources/RegisteredResources/TemaBeritan.json', TEMA)
    wj(f'{RP}/StaticResources/SharedResources/BaseThemes/CY24SU06.json', TEMA)


# ---------------------------------------------------------------- informe

ROBOTO = "Roboto, 'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif"
sol = lambda c: {'solid': {'color': c}}
eje = {'labelColor': sol('#4F5E55'), 'fontFamily': ROBOTO, 'fontSize': 10}
tab = {
    'columnHeaders': [{'fontColor': sol('#4F5E55'), 'backColor': sol('#FFFFFF'), 'fontFamily': ROBOTO, 'fontSize': 10}],
    'values': [{'fontFamily': ROBOTO, 'fontSize': 10, 'fontColorPrimary': sol(TINTA), 'backColorPrimary': sol('#FFFFFF'), 'backColorSecondary': sol('#FFFFFF')}],
    'grid': [{'gridHorizontalColor': sol('#EADFCB'), 'gridVertical': False, 'rowPadding': 4}],
    'total': [{'fontFamily': ROBOTO, 'bold': True, 'fontColor': sol(TINTA), 'backColor': sol('#FFFFFF')}],
}
TEMA = {
    'name': 'TemaBeritan',
    'dataColors': [VERDE, ORO, GRIS, ARENA, BRONCE, VERDE2, ROJO, TINTA],
    'foreground': TINTA,
    'foregroundNeutralSecondary': '#4F5E55',
    'background': '#FFFFFF',
    'backgroundLight': CREMA,
    'backgroundNeutral': '#EADFCB',
    'tableAccent': ORO,
    'good': '#1B6B45',
    'neutral': ORO,
    'bad': ROJO,
    'textClasses': {
        'callout': {'fontFace': ROBOTO, 'fontSize': 24, 'color': TINTA},
        'title': {'fontFace': ROBOTO, 'fontSize': 11, 'color': TINTA},
        'header': {'fontFace': ROBOTO, 'fontSize': 11, 'color': TINTA},
        'label': {'fontFace': ROBOTO, 'fontSize': 10, 'color': '#4F5E55'},
    },
    'visualStyles': {
        '*': {
            '*': {
                'background': [{'show': True, 'color': sol('#FFFFFF'), 'transparency': 0}],
                'border': [{'show': True, 'color': sol('#EADFCB'), 'radius': 0, 'width': 1}],
                'dropShadow': [{'show': False}],
                'title': [{'show': True, 'fontFamily': ROBOTO, 'fontSize': 11, 'bold': True, 'fontColor': sol(TINTA)}],
                'categoryAxis': [dict(eje, gridlineShow=False)],
                'valueAxis': [dict(eje, showAxisTitle=False, gridlineColor=sol('#EADFCB'))],
                'legend': [{'labelColor': sol('#4F5E55'), 'fontFamily': ROBOTO, 'position': 'Top'}],
            }
        },
        'tableEx': {'*': tab},
        'pivotTable': {'*': dict(tab, rowHeaders=[{'fontFamily': ROBOTO, 'fontColor': sol(TINTA)}])},
    },
}

L = lambda v: {'expr': {'Literal': {'Value': v}}}
T = lambda s: L("'" + s.replace("'", "''") + "'")
C = lambda c: {'solid': {'color': T(c)}}
SI, NO = L('true'), L('false')
P = lambda **k: [{'properties': k}]


def FM(p):
    assert p in {x[0] for x in M}, f'Medida inexistente: {p}'
    return {'Measure': {'Expression': {'SourceRef': {'Entity': 'Medidas'}}, 'Property': p}}


def FC(t, p):
    assert (t, p) in COLS, f'Columna inexistente: {(t, p)}'
    return {'Column': {'Expression': {'SourceRef': {'Entity': t}}, 'Property': p}}


def proj(f, nombre=None):
    k = next(iter(f))
    r = {'field': f, 'queryRef': f"{f[k]['Expression']['SourceRef']['Entity']}.{f[k]['Property']}", 'nativeQueryRef': f[k]['Property']}
    return dict(r, displayName=nombre) if nombre else r


def condicion(t, c, valores):
    return {
        'Version': 2,
        'From': [{'Name': 't', 'Entity': t, 'Type': 0}],
        'Where': [
            {
                'Condition': {
                    'In': {
                        'Expressions': [{'Column': {'Expression': {'SourceRef': {'Source': 't'}}, 'Property': c}}],
                        'Values': [[{'Literal': {'Value': f"'{v}'"}}] for v in valores],
                    }
                }
            }
        ],
    }


def fijo(n, t, c, valores):
    return {'name': hx(n + c), 'field': FC(t, c), 'type': 'Categorical', 'filter': condicion(t, c, valores), 'howCreated': 'User'}


def positivo(n, t, c):
    return {
        'name': hx(n + c),
        'field': FC(t, c),
        'type': 'Advanced',
        'howCreated': 'User',
        'filter': {
            'Version': 2,
            'From': [{'Name': 't', 'Entity': t, 'Type': 0}],
            'Where': [
                {
                    'Condition': {
                        'Comparison': {
                            'ComparisonKind': 1,
                            'Left': {'Column': {'Expression': {'SourceRef': {'Source': 't'}}, 'Property': c}},
                            'Right': {'Literal': {'Value': '0L'}},
                        }
                    }
                }
            ],
        },
    }


def vis(pag, key, tipo, x, y, an, al, roles=None, title=None, sort=None, obj=None, alt=None, caja=True, cont=None, prev=None, solo=None, avanzado=None):
    Z[pag] = Z.get(pag, 0) + 1
    v = {'visualType': tipo}
    if roles:
        roles = {r: [f if isinstance(f, tuple) else (f,) for f in fs] for r, fs in roles.items()}
        nq = [f[0][next(iter(f[0]))]['Property'] for fs in roles.values() for f in fs]
        assert len({n.lower() for n in nq}) == len(nq), (pag, key, nq)
        v['query'] = {'queryState': {r: {'projections': [proj(*f) for f in fs]} for r, fs in roles.items()}}
        if sort:
            assert sort[0] in [f[0] for fs in roles.values() for f in fs], (pag, key, 'ordena por un campo que no está en el gráfico')
            v['query']['sortDefinition'] = {'sort': [{'field': sort[0], 'direction': sort[1]}], 'isDefaultSort': True}
    if obj:
        v['objects'] = obj
    co = {'general': P(altText=T(alt or title or key))}
    co['title'] = P(show=SI, text=T(title)) if title else P(show=NO)
    if not caja:
        co.update({k: P(show=NO) for k in ('background', 'border', 'dropShadow')})
    v['visualContainerObjects'] = dict(co, **(cont or {}))
    if tipo not in ('textbox', 'actionButton'):
        v['drillFilterOtherVisuals'] = True
    n = hx(pag + key)
    payload = {
        '$schema': f'{S}/definition/visualContainer/2.0.0/schema.json',
        'name': n,
        'position': {'x': x, 'y': y, 'z': Z[pag], 'width': an, 'height': al, 'tabOrder': Z[pag]},
        'visual': v,
    }
    if solo or avanzado:
        payload['filterConfig'] = {'filters': [fijo(n, *solo)] if solo else [positivo(n, *avanzado)]}
    wj(f'{RP}/definition/pages/{hx(pag)}/visuals/{n}/visual.json', payload)
    if solo:
        prev = dict(prev or {}, donde=f'"{solo[1]}" IN (' + ', '.join(f"'{x}'" for x in solo[2]) + ')')
    SPEC.append(dict(pag=pag, key=key, tipo=tipo, x=x, y=y, w=an, h=al, roles=roles or {}, title=title, sort=sort, obj=obj or {}, caja=caja, prev=prev or {}))


def texto(pag, key, x, y, an, al, parrafos, cont=None):
    parrafos = [[(r[0].replace('$ ', '$\u00a0'), *r[1:]) for r in p] for p in parrafos]
    est = lambda t, tam, c, neg: {'value': t, 'textStyle': {'fontFamily': ROBOTO, 'fontSize': tam, 'color': c, **({'fontWeight': 'bold'} if neg else {})}}
    vis(
        pag,
        key,
        'textbox',
        x,
        y,
        an,
        al,
        obj={'general': [{'properties': {'paragraphs': [{'textRuns': [est(*r) for r in p]} for p in parrafos]}}]},
        alt=' '.join(r[0] for p in parrafos for r in p),
        caja=False,
        cont=cont,
        prev=dict(par=parrafos),
    )


def tarjeta(pag, key, x, y, an, titulo, medida, base=None, al=100):
    STRIPES.setdefault(pag, []).append((x, y, an))
    tam_num = '19D' if an < 220 else '22D'
    vis(
        pag,
        key,
        'card',
        x,
        y,
        an,
        al,
        roles={'Values': [FM(medida)]},
        title=titulo,
        obj={'labels': P(fontSize=L(tam_num), color=C(TINTA), labelDisplayUnits=L('1D')), 'categoryLabels': P(show=NO)},
        cont={'padding': P(bottom=L('26D'))} if base else None,
    )
    if base:
        c = base.replace('Texto', 'Color', 1)
        hay = c in {x[0] for x in M}
        vis(
            pag,
            key + 'd',
            'card',
            x + 6,
            y + al - 32,
            an - 12,
            28,
            roles={'Values': [FM(base)]},
            alt=f'Detalle de {titulo}',
            caja=False,
            prev=dict(color=c if hay else None, chica=True),
            obj={'labels': P(fontSize=L('10D'), color={'solid': {'color': {'expr': FM(c)}}} if hay else C('#4F5E55')), 'categoryLabels': P(show=NO)},
        )


def elegido(t, c, valor):
    return [{'properties': {'filter': {'filter': condicion(t, c, [valor])}}}]


def filtro(pag, x, y, an, t, c, n, valor=None, al=62, mayor=None, solo=None):
    obj = {
        'data': P(mode=T('Dropdown')),
        'header': P(show=SI, text=T(n), textSize=L('10D')),
        'selection': P(singleSelect=NO) if valor is None else P(singleSelect=SI, strictSingleSelect=SI),
    }
    if valor is not None:
        obj['general'] = elegido(t, c, valor)
    vis(
        pag,
        'f' + c,
        'slicer',
        x,
        y,
        an,
        al,
        roles={'Values': [FC(t, c)]},
        alt=f'Filtro por {n.lower()}',
        obj=obj,
        prev=dict(nombre=n, valor=valor, campo=(t, c)),
        avanzado=mayor,
        solo=solo and (t, c, solo),
    )


def filtros(pag, cs, x=X, y=82, an=188):
    for i, (t, c, n, *v) in enumerate(cs):
        filtro(pag, x + i * (an + 12), y, an, t, c, n, solo=v[0] if v else None)


def no_filtra(pag, desde, *hacia):
    lst = SIN_FILTRO.setdefault(pag, [])
    lst.extend((desde, h) for h in hacia if (desde, h) not in lst)


def solo_filtros(pag, *desde):
    con_datos = [s for s in SPEC if s['pag'] == pag and s['roles']]
    for a in con_datos:
        if a['tipo'] not in ('card', 'slicer') and (not desde or a['key'] in desde):
            no_filtra(pag, a['key'], *[b['key'] for b in con_datos if b is not a])


def encabezados(subtitulos):
    SUBTITULOS.update(subtitulos)
    for pid, nom, tit in PAG:
        texto(pid, 'titulo', X - 6, 2, 850, 44, [[(tit, '18pt', TINTA, True)]], cont={'padding': P(top=L('0D'), bottom=L('0D'))})
        texto(pid, 'sub', X - 6, 46, 1058, 30, [[(subtitulos[pid], '10pt', '#4F5E55', False)]])
        for i, (q, n2, _) in enumerate(PAG):
            vis(
                pid,
                'ir' + q,
                'actionButton',
                12,
                92 + i * 46,
                160,
                40,
                alt=f'Ir a la página {n2}',
                caja=False,
                obj={'icon': [{'properties': {'shapeType': T('blank')}, 'selector': {'id': 'default'}}], 'outline': P(show=NO), 'fill': P(show=NO), 'text': P(show=NO)},
                cont={'visualLink': P(show=SI, type=T('PageNavigation'), navigationSection=T(hx(q)))},
            )


color = lambda k, c: {'properties': {'fill': C(c)}, 'selector': {'metadata': 'Medidas.' + k}}


def color_de(t, c, valor, tono):
    return {
        'properties': {'fill': C(tono)},
        'selector': {'data': [{'scopeId': {'Comparison': {'ComparisonKind': 0, 'Left': FC(t, c), 'Right': {'Literal': {'Value': f"'{valor}'"}}}}}]},
    }


def anchos(pares):
    return {'columnHeaders': P(autoSizeColumnWidth=NO), 'columnWidth': [{'properties': {'value': L(f'{a}D')}, 'selector': {'metadata': q}} for q, a in pares]}


ROTULOS = P(show=SI, labelDisplayUnits=L('1D'))
BARRAS = {'labels': ROTULOS, 'valueAxis': P(show=NO), 'categoryAxis': P(showAxisTitle=NO)}


def celdas(medida, fondo, letra_m):
    return [
        {
            'properties': {
                'backColor': {'solid': {'color': {'expr': FM(fondo)}}},
                'fontColor': {'solid': {'color': {'expr': FM(letra_m)}}},
            },
            'selector': {'data': [{'dataViewWildcard': {'matchingOption': 1}}], 'metadata': f'Medidas.{medida}'},
        }
    ]


def panel(pag, x, y, an, al, titulo, parrafos):
    OSC.setdefault(pag, []).append((x, y, an, al))
    texto(
        pag,
        f'panel{int(x)}{int(y)}',
        x + 12,
        y + 8,
        an - 22,
        al - 14,
        [[(titulo, '12pt', ORO, True)]] + [[(p, '10pt', CREMA, False)] for p in parrafos],
    )


def letra(peso, tam):
    f = ImageFont.truetype(os.path.join(MARCA, 'roboto.ttf'), int(tam * 2))
    try:
        axes = f.get_variation_axes()
        f.set_variation_by_axes([peso if b'eight' in a['name'] else 100 for a in axes])
    except Exception:
        pass
    return f


def fondos():
    """Genera los fondos PNG 2560x1440 (marca BERITAN + menú lateral + sello de negocio inventado)."""
    global FONDOS_HECHOS
    res_dir = os.path.join(RP, 'StaticResources', 'RegisteredResources')
    os.makedirs(res_dir, exist_ok=True)
    logo_path = os.path.join(MARCA, 'logo.png')
    lg_base = Image.open(logo_path).convert('RGBA')
    lg = lg_base.resize((round(lg_base.width * 72 / lg_base.height), 72), Image.LANCZOS)

    for pid, nom, _ in PAG:
        im = Image.new('RGB', (2560, 1440), CREMA)
        d = ImageDraw.Draw(im)
        ini, med, fin = (29, 53, 39), (12, 42, 27), (4, 35, 21)
        for y in range(1440):
            t = y / 1439
            a_, b_, u = (ini, med, t / 0.45) if t < 0.45 else (med, fin, (t - 0.45) / 0.55)
            d.line((0, y, MENU * 2, y), fill=tuple(int(a_[k] + (b_[k] - a_[k]) * u) for k in range(3)))
        d.rectangle((0, 0, 2560, 7), fill=ORO)
        im.paste(lg, (36, 40), lg)
        d.text((92, 40), 'Juan Pablo Beritán', font=letra(700, 11.5), fill=CREMA)
        d.text((92, 72), 'Datos para negocios', font=letra(400, 10), fill=ARENA)
        for i, (q, n2, _) in enumerate(PAG):
            x0, y0, x1, y1 = 24, 184 + i * 92, 344, 264 + i * 92
            if q == pid:
                d.polygon([(x0, y0), (x1 - 18, y0), (x1, y0 + 18), (x1, y1), (x0, y1)], fill=ORO)
            d.text((x0 + 24, y0 + 22), n2, font=letra(700 if q == pid else 500, 12.5), fill=TINTA if q == pid else ARENA)
        for i, txt_pie in enumerate((NEGOCIO + ':', 'los datos se crearon', 'para este caso.')):
            d.text((36, 1330 + i * 30), txt_pie, font=letra(400, 10), fill=ARENA)
        f_badge = letra(500, 10.5)
        an_badge = d.textlength(NEGOCIO, font=f_badge) + 44
        x1 = (X + AN) * 2
        d.polygon([(x1 - an_badge, 30), (x1 - 16, 30), (x1, 46), (x1, 80), (x1 - an_badge, 80)], fill=ARENA)
        d.text((x1 - an_badge + 20, 42), NEGOCIO, font=f_badge, fill=TINTA)
        for x, y, a_, h in OSC.get(pid, []):
            d.rectangle((x * 2, y * 2, (x + a_) * 2, (y + h) * 2), fill=VERDE)
            d.rectangle((x * 2, y * 2, x * 2 + 8, (y + h) * 2), fill=ORO)
        for x, y, a_ in STRIPES.get(pid, []):
            d.rectangle((x * 2, y * 2 - 7, (x + a_) * 2, y * 2 + 2), fill=ORO)
        im.save(os.path.join(res_dir, f'fondo-{pid}.png'), optimize=True)
    FONDOS_HECHOS = True


def cerrar_informe():
    if not FONDOS_HECHOS:
        fondos()
    for pid, nom, _ in PAG:
        img = {
            'name': T(f'fondo-{pid}.png'),
            'url': {'expr': {'ResourcePackageItem': {'PackageName': 'RegisteredResources', 'PackageType': 1, 'ItemName': f'fondo-{pid}.png'}}},
            'scaling': T('Fit'),
        }
        pg = {
            '$schema': f'{S}/definition/page/2.0.0/schema.json',
            'name': hx(pid),
            'displayName': nom,
            'displayOption': 'FitToPage',
            'height': 720,
            'width': 1280,
            'objects': {'background': P(image={'image': img}, transparency=L('0D'))},
        }
        if pid in SIN_FILTRO:
            pg['visualInteractions'] = [{'source': hx(pid + a), 'target': hx(pid + b), 'type': 'NoFilter'} for a, b in SIN_FILTRO[pid]]
        wj(f'{RP}/definition/pages/{hx(pid)}/page.json', pg)

    wj(
        f'{RP}/definition/pages/pages.json',
        {'$schema': f'{S}/definition/pagesMetadata/1.0.0/schema.json', 'pageOrder': [hx(p[0]) for p in PAG], 'activePageName': hx(PAG[0][0])},
    )
    wj(
        f'{RP}/definition/report.json',
        {
            '$schema': f'{S}/definition/report/2.0.0/schema.json',
            'themeCollection': {
                'baseTheme': {'name': 'CY24SU06', 'reportVersionAtImport': '5.55', 'type': 'SharedResources'},
                'customTheme': {'name': 'TemaBeritan.json', 'reportVersionAtImport': '5.55', 'type': 'RegisteredResources'},
            },
            'resourcePackages': [
                {'name': 'SharedResources', 'type': 'SharedResources', 'items': [{'name': 'CY24SU06', 'path': 'BaseThemes/CY24SU06.json', 'type': 'BaseTheme'}]},
                {
                    'name': 'RegisteredResources',
                    'type': 'RegisteredResources',
                    'items': [{'name': 'TemaBeritan.json', 'path': 'TemaBeritan.json', 'type': 'CustomTheme'}]
                    + [{'name': f'fondo-{p[0]}.png', 'path': f'fondo-{p[0]}.png', 'type': 'Image'} for p in PAG],
                },
            ],
            'settings': {
                'useStylableVisualContainerHeader': True,
                'defaultDrillFilterOtherVisuals': True,
                'allowChangeFilterTypes': True,
                'useEnhancedTooltips': True,
                'useDefaultAggregateDisplayName': True,
            },
        },
    )
    wj(
        f'{OUT}/{NAME}.pbip',
        {'$schema': f'{ESQ}/pbip/pbipProperties/1.0.0/schema.json', 'version': '1.0', 'artifacts': [{'report': {'path': f'{NAME}.Report'}}], 'settings': {'enableAutoRecovery': True}},
    )
    print(f'{os.path.relpath(OUT, B)}/{NAME}.pbip: {len(M)} medidas, {len(PAG)} páginas, {sum(Z.values())} objetos')


def guardar_spec(path=None):
    """Guarda spec.json con coordenadas, títulos, páginas y medidas para render_vistas.py."""
    destino = path or os.path.join(OUT, 'spec.json')
    payload = {
        'name': NAME,
        'dataset': DATASET,
        'negocio': NEGOCIO,
        'canvas': {'width': 1280, 'height': 720, 'x': X, 'an': AN, 'menu': MENU},
        'paleta': {
            'VERDE': VERDE,
            'ORO': ORO,
            'GRIS': GRIS,
            'ARENA': ARENA,
            'BRONCE': BRONCE,
            'VERDE2': VERDE2,
            'ROJO': ROJO,
            'TINTA': TINTA,
            'CREMA': CREMA,
        },
        'paginas': [{'id': pid, 'nombre': nom, 'titulo': tit, 'subtitulo': SUBTITULOS.get(pid, '')} for pid, nom, tit in PAG],
        'stripes': STRIPES,
        'osc': OSC,
        'relaciones': RELS,
        'sin_filtro': SIN_FILTRO,
        'medidas': [{'name': n, 'folder': fld, 'fmt': fmt, 'dax': dax, 'desc': desc, 'sql': MSQL.get(n)} for n, fld, fmt, dax, desc in M],
        'visuales': SPEC,
    }
    wj(destino, payload)
    return destino

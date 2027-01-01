# Guía de reproducción y verificación — Distribuidora «Horno Sur»

> **Aviso de caso de estudio:** **Distribuidora «Horno Sur»** es una **distribuidora inventada** de insumos para panaderías y pizzerías en Uruguay. Los datos, tarifas y resultados son sintéticos y reproducibles de forma determinista con los scripts de este repositorio; cualquier parecido de nombres de clientes o barrios con comercios reales es casual.

Esta guía te deja reconstruir todo desde cero en tu máquina, abrir ambos proyectos Power BI (`.pbip`), verificar cada cifra contra el recálculo independiente en Python (`comprobar.py`) y entender las decisiones técnicas detrás del modelo.

---

## 1. Reproducir todo desde cero en local

Requisitos: Python `3.9+` con `openpyxl` y `Pillow` (solo para regenerar el Excel, los fondos y las vistas previas). Si ya clonaste el repositorio, todos los artefactos ya vienen construidos; si querés regenerarlos desde cero y comprobar la conciliación exacta, corré en orden desde la raíz:

```bash
# 1. Generar los 7 CSV crudos (2025-2026 con errores realistas trazables)
python3 03-salto-a-sql/scripts/generar_datos.py

# 2. Construir la planilla Excel del Año 1 (5 hojas, fórmulas estándar)
python3 01-planilla/scripts/armar_planilla.py

# 3. Verificar conciliación Excel Año 1 == SQL Año 1 (dif. 0,00) y escribir resultados/*.csv
python3 03-salto-a-sql/scripts/comprobar.py --escribir

# 4. Regenerar Tablero Power BI v1 (Excel) y Tablero Power BI v2 (BigQuery SQL)
python3 02-tablero-excel/scripts/armar_powerbi.py
python3 04-tablero-sql/scripts/armar_powerbi.py

# 5. Regenerar las 7 vistas previas PNG (1920x1080) y los 2 PDF consolidados
python3 scripts/render_vistas.py

# 6. Correr toda la suite automática (22 pruebas, 0 advertencias; incluye las 7 consultas adaptadas a SQLite y caché Excel) + control independiente
python3 -W error -m unittest discover -s tests -v && python3 03-salto-a-sql/scripts/comprobar.py
```

Al final del paso 6 vas a ver `OK` en las `22` pruebas y `Todo coincide` en la salida de `comprobar.py`.

> **Ya probado fuera de este entorno local (1/1/2027):** las 7 consultas en **Google BigQuery** (`19` de `19` `ASSERT`) y el Tablero v2 en **Power BI Web**, en privado, con [capturas reales](04-tablero-sql/capturas/). **Pendiente:** carga del Tablero v1 en Power BI (requiere cambiar la lectura de disco local a una URL web o OneDrive) y apertura/recálculo interactivo en **Microsoft Excel** y **Google Sheets**.

---

## 2. Cómo abrir ambos tableros en Power BI Desktop

### Tablero v1 — Conectado a la planilla Excel (`02-tablero-excel`)
1. Abrí [`02-tablero-excel/powerbi/DistribuidoraExcel.pbip`](02-tablero-excel/powerbi/DistribuidoraExcel.pbip) en Power BI Desktop (con formato de proyecto PBIR habilitado).
2. Entrá a **Transformar datos → Editar parámetros** y cambiá `RutaPlanilla` por la ruta local de [`01-planilla/Distribuidora_HornoSur_2025.xlsx`](01-planilla/Distribuidora_HornoSur_2025.xlsx) (valor por defecto: `C:\Datos\Distribuidora_HornoSur_2025.xlsx`).
3. Presioná **Aplicar cambios** y validá los totales contra la tabla *«Sin filtros tiene que dar»* de v1 más abajo.
4. *(Para subir v1 a Power BI Web — pendiente):* Power BI Web no accede a una ruta de disco local sin puerta de enlace; hay que alojar el `.xlsx` en una dirección web pública o OneDrive y cambiar `File.Contents(RutaPlanilla)` por `Web.Contents(UrlPlanilla)` en Power Query antes de publicar.

### Tablero v2 — Conectado a BigQuery SQL (`04-tablero-sql`)
1. Cargá los 7 CSV de [`03-salto-a-sql/datos/crudo/`](03-salto-a-sql/datos/crudo/) en el dataset `distribuidora` de tu proyecto de BigQuery como columnas `STRING`, **salteando la primera fila de encabezados (`skipLeadingRows = 1`)**.
2. Ejecutá [`03-salto-a-sql/sql/01_limpiar.sql`](03-salto-a-sql/sql/01_limpiar.sql) y después [`03-salto-a-sql/sql/02_controlar.sql`](03-salto-a-sql/sql/02_controlar.sql) (los `19` `ASSERT` deben pasar sin error).
3. Abrí [`04-tablero-sql/powerbi/DistribuidoraSQL.pbip`](04-tablero-sql/powerbi/DistribuidoraSQL.pbip), editá el parámetro `Proyecto` con tu `BillingProject` de BigQuery y actualizá.
4. Validá sin filtros contra la tabla *«Sin filtros tiene que dar»* de v2 y filtrá `Año = 2025` para comprobar que coincide peso por peso con v1.

---

## 3. Sin filtros tiene que dar — Tablero v1 (`DistribuidoraExcel.pbip`, Año 1 · 2025)

Cifras exactas que deben aparecer al abrir v1 sin tocar filtros (y también en v2 al filtrar `Año = 2025`).

| Página | Tarjeta / Indicador | Valor esperado sin filtros | Detalle / Nota |
|---|---|---:|---|
| **1. Resumen** | Venta | **`$ 18.898.960`** | Exacto `$ 18.898.960,00` (`1.749` pedidos, `4.541` líneas) |
| **1. Resumen** | Margen comercial | **`$ 4.324.055`** | `22,9%` sobre venta (`$ 4.324.055,10` exacto) |
| **1. Resumen** | Flete + re-despacho | **`$ 934.800`** | Flete base `$ 766.040` + re-despacho `$ 168.760` |
| **1. Resumen** | Queda después de expedición | **`$ 3.389.255`** | `17,9%` sobre venta (`$ 3.389.255,10` exacto) |
| **1. Resumen** | OTIF (completo y a tiempo) | **`82,4%`** | `1.441` pedidos OTIF de `1.749` |
| **2. Expedición y OTIF** | Pedidos | **`1.749`** | Lunes a sábado (`0` domingos) |
| **2. Expedición y OTIF** | Entregas parciales | **`241`** | `13,8%` de los pedidos |
| **2. Expedición y OTIF** | Costo de re-despacho | **`$ 168.760`** | Viajes adicionales + recargo de re-armado |
| **2. Expedición y OTIF** | Post-15:00 fuera de regla | **`279`** | `52,1%` de los pedidos post-15:00 (prometidos a 24 h) |
| **2. Expedición y OTIF** | Simulador (`50 de cada 100`) | **`$ 7.032`** | Ahorro mensual directo si se bajan parciales a la mitad |
| **3. Comercial y clientes** | Clientes activos | **`60`** | Todos en depósito `Montevideo` |
| **3. Comercial y clientes** | Margen comercial `%` | **`22,9%`** | Costo de mercadería `$ 14.574.905` (`$ 14.574.904,90`) |
| **3. Comercial y clientes** | Sin pedir >45d (`≥ 2 parciales`) | **`65,9%`** | `29` de `44` evaluables vs. `0,0%` (`0` de `8`) con `0 parciales` |

---

## 4. Sin filtros tiene que dar — Tablero v2 (`DistribuidoraSQL.pbip`, 24 meses · 2025–2026)

### Páginas 1 a 3 (total acumulado 24 meses sin filtros)

| Página | Tarjeta / Indicador | Valor esperado sin filtros | Detalle / Nota |
|---|---|---:|---|
| **1. Resumen** | Venta | **`$ 162.711.373`** | Exacto `$ 162.711.373,14` (neta de `163` notas de crédito) |
| **1. Resumen** | Margen comercial | **`$ 37.075.536`** | `22,8%` sobre venta (`$ 37.075.536,00` exacto) |
| **1. Resumen** | Flete + re-despacho | **`$ 6.272.530`** | Flete base `$ 5.560.600` + re-despacho `$ 711.930` |
| **1. Resumen** | Queda después de expedición | **`$ 30.803.006`** | `18,9%` sobre venta (`$ 30.803.006,00` exacto) |
| **1. Resumen** | OTIF (completo y a tiempo) | **`88,2%`** | `10.298` pedidos OTIF de `11.682` |
| **2. Expedición y OTIF** | Pedidos | **`11.682`** | `36.724` líneas, `12.801` remitos, `0` domingos |
| **2. Expedición y OTIF** | Entregas parciales | **`969`** | `8,3%` de los pedidos |
| **2. Expedición y OTIF** | Costo de re-despacho | **`$ 711.930`** | Acumulado en los 24 meses |
| **2. Expedición y OTIF** | Post-15:00 fuera de regla | **`996`** | `26,9%` de los pedidos ingresados desde las 15:00 |
| **2. Expedición y OTIF** | Simulador (`50 de cada 100`) | **`$ 14.832`** | Ahorro mensual directo sobre el promedio de 24 meses |
| **3. Comercial y clientes** | Clientes activos | **`220`** | `5` vendedores en `2` depósitos |
| **3. Comercial y clientes** | Margen comercial `%` | **`22,8%`** | Costo de mercadería `$ 125.635.837` (`$ 125.635.837,14`) |
| **3. Comercial y clientes** | Sin pedir >45d (`≥ 2 parciales`) | **`52,6%`** | `101` de `192` evaluaciones vs. `4,2%` (`2` de `48`) con `0 parciales` |

### Página 4 · `Mejora continua` (sin filtros y por depósito)

Todas las tasas de esta tabla se calculan directamente desde los conteos enteros brutos (sin doble redondeo), igual que las medidas DAX de `Medidas.tmdl` y las vistas previas.

| Filtro `Depósito` | OTIF Antes → Después | Mejora OTIF | Parciales Antes → Después | Re-despacho / pedido Antes → Después | Parciales evitados (est.) | Ahorro estimado directo |
|---|---:|---:|---:|---:|---:|---:|
| **Sin filtros (ambos depósitos)** | **`73,7%` → `92,3%`** | **`+18,6 pp`** | **`21,7%` → `4,4%`** | **`$ 160,7` → `$ 32,3`** | **`1.528`** | **`$ 1.091.683`** |
| **Montevideo** (`01/07/2025`) | `74,6%` → `92,7%` | `+18,1 pp` | `21,0%` → `4,0%` | `$ 146,8` → `$ 29,1` | `1.159` | `$ 810.149` |
| **Canelones** (`01/08/2026`) | `73,2%` → `91,1%` | `+17,9 pp` | `22,1%` → `5,6%` | `$ 168,9` → `$ 42,1` | `369` | `$ 281.534` |

**Comprobación de combinaciones vacías en v2:** si filtrás `Año = 2025` y `Depósito = Canelones` (Canelones abrió recién en abril 2026), ninguna tarjeta debe mostrar `(En blanco)`, `NaN` ni errores: las tarjetas de monto/conteo muestran `$ 0` o `0` y las tarjetas de porcentaje muestran `Sin pedidos` / `Sin ventas` / `Sin evaluables` / `Sin datos`.

---

## 5. Supuestos explícitos y decisiones técnicas

### Tarifas de reparto y re-despacho (supuestos parametrizables)
Definidas en la hoja `Costos_Reparto` del Excel y en `03-salto-a-sql/datos/crudo/crudo_costos_despacho.csv`, en pesos uruguayos (`$ UYU`):

| Zona | Flete base (`1.º viaje`) | Recargo de re-armado en depósito | Costo por cada viaje extra (`remitos - 1`) |
|---|---:|---:|---:|
| Montevideo | `$ 420` | `+$ 150` | `$ 570` (`$ 420 + $ 150`) |
| Área Metropolitana | `$ 420` | `+$ 150` | `$ 570` (`$ 420 + $ 150`) |
| Interior | `$ 680` | `+$ 150` | `$ 830` (`$ 680 + $ 150`) |

Con estas tarifas se cumple la identidad contable exacta en cada pedido, mes y depósito:

```text
Margen comercial = Venta neta - Costo de mercadería neto
Queda            = Margen comercial - Flete base - Costo de re-despacho
```

Por eso el gráfico apilado de la Página 1 suma exactamente `Margen comercial` en tres partes (`Queda` + `Flete base` + `Costo de re-despacho`).

### Interacciones en Power BI (`solo_filtros`)
En todas las páginas de ambos tableros (PBIR `2.0.0`) las interacciones entre gráficos están configuradas con **`solo_filtros`**: los segmentadores superiores filtran las tarjetas y los gráficos de la página, mientras que hacer clic en una barra o punto de un gráfico **no** aplica resaltado cruzado parcial ni desarma las demás visualizaciones (`0` interacciones parciales). Además:
- En la **Página 3 (`Comercial y clientes`)**, los filtros que no aplican a la cohorte anual de retención 45 días (`Zona`, `Etapa Lean`, `Día de la semana`, y `Mes` en v1) tienen bloqueo explícito (`no_filtra`) sobre las visualizaciones de retención para evitar cortes inconsistentes. En v2, la retención sí responde limpiamente a `Año` (vía `TREATAS`) y `Depósito`.
- El filtro `Día de la semana` excluye `domingo` a nivel de filtro visual porque la distribuidora opera de lunes a sábado.
- El slicer `Simulador` (`25`, `50`, `75 de cada 100`) usa `strictSingleSelect = true` con valor por defecto `'50 de cada 100'`.

### Alcance metodológico del ahorro en Página 4 (*Mejora continua*)
El ahorro estimado de **`$ 1.091.683`** (`$ 810.148,71` en **18 meses de Montevideo** + `$ 281.533,92` en **5 meses de Canelones**, sobre `1.528` entregas parciales evitadas) se calcula **exclusivamente sobre el costo directo de re-despachos evitados** en los pedidos posteriores al estándar, suponiendo que sin el estándar la tasa previa habría seguido igual:

```text
parciales_evitados_estimados = (tasa_parciales_antes - tasa_parciales_despues) × pedidos_despues
ahorro_estimado_redespacho   = parciales_evitados_estimados × costo_medio_redespacho_parcial_antes
```

En cada depósito el OTIF subió unos **18 pp** (`+18,1 pp` en Montevideo y `+17,9 pp` en Canelones); el `+18,6 pp` corresponde al total combinado (cambia el peso relativo de cada depósito entre antes y después). El total de ahorro suma ambos depósitos para no distorsionar la mezcla de tarifas. Las pausas >45 días se informan aparte en `%` y evaluaciones cliente-año, sin monetizar clientes.

### Regla fija de retención a 45 días (inmutable entre v1 y v2)
Para cada cliente y año calendario se fija `fecha_evento` (fecha de la segunda entrega parcial, primera parcial o primer pedido según tramo) y solo se evalúa si `fecha_evento <= 16 de noviembre` del mismo año (de modo que la ventana de `+45 días` cierra dentro del 31/12). Así el resultado de `2025` (`65,9%` = `29/44` con ≥ 2 parciales frente a `0,0%` = `0/8` con 0 parciales) es **exactamente idéntico** en Tablero v1 (solo 2025) y en Tablero v2 (24 meses filtrando `Año = 2025`). Esta relación fue creada a propósito en el simulador sintético; en `2026` los `60` clientes de `2025` vuelven a registrar compras.

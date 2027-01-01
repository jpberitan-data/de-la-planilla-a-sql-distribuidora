# De la planilla a SQL — Distribuidora «Horno Sur»

> **Aviso de caso de estudio:** **Distribuidora «Horno Sur»** es una **distribuidora inventada** de materias primas e insumos para panaderías y pizzerías en Uruguay (pesos uruguayos `$ UYU`, impuestos incluidos). Todos los clientes, vendedores, pedidos, remitos y montos se crearon de forma sintética para este repositorio; los nombres de comercios combinan rubros genéricos con barrios reales, por lo que cualquier parecido con un negocio existente es pura casualidad.

No hace falta comprar un sistema caro el primer día para saber dónde se escapa la plata. Arrancás con una planilla prolija, la conectás a un tablero claro para ver el problema y actuar, y recién cuando el negocio crece y el Excel deja de dar abasto pasás la lógica a **BigQuery SQL** **sin tirar el tablero ni cambiarle al dueño cómo lee sus números**.

Este repositorio muestra esa evolución completa de punta a punta sobre el mismo negocio inventado, siguiendo el método **Pregunto → Limpio → Controlo → Muestro qué hacer** (Comercial + Expedición + Mejora Continua / Lean). La conciliación `0,00` entre la planilla del Año 1 y las tablas limpias en SQL comprueba en BigQuery y también en local (las 7 consultas adaptadas a SQLite + recálculo independiente en Python) que la limpieza de los crudos sucios no perdió ni alteró ningún dato del Año 1 respecto de la planilla generada desde el mismo simulador.

> **Estado de ejecución (1/1/2027):** las 7 consultas corrieron en vivo en **Google BigQuery** (`19` de `19` controles `ASSERT`, dos corridas seguidas, salidas iguales valor por valor a [`resultados/`](03-salto-a-sql/resultados/)) y el **Tablero v2** está cargado desde ahí en **Power BI Web**, en privado, con [capturas reales](04-tablero-sql/capturas/). Quedan **pendientes** la carga del Tablero v1 en Power BI y el recálculo interactivo en **Microsoft Excel / Google Sheets**.

---

## El recorrido en 4 capítulos

| Capítulo | Carpeta | Período y escala | Qué resuelve y qué descubre |
|---|---|---|---|
| **1. La planilla** | [`01-planilla/`](01-planilla/README.md) | Año 1 (`2025`) · 1 depósito (`Montevideo`), 2 vendedores, `60` clientes en el año, `1.749` pedidos (`4.541` líneas) | Ordena pedidos, despachos, productos y tarifas de reparto en un único `.xlsx` con fórmulas estándar y valores cacheados (compatible con Excel y Google Sheets). Deja medible cuánto cuesta cada segundo viaje. |
| **2. El tablero v1 (Excel)** | [`02-tablero-excel/`](02-tablero-excel/README.md) | Año 1 (`2025`) · 3 páginas PBIR `2.0.0` | Expone el desvío entre Comercial y Expedición: en `ene–jun 2025` el OTIF estaba en `74,6%` y el `63,3%` (`167` de `264`) de los pedidos post-15:00 prometidos a 24 h salió parcial (`62,0%` en todo 2025: `173` de `279`). En los datos sintéticos creados con esta relación, `29` de `44` clientes (`65,9%`) con ≥ 2 parciales dejaron de pedir por más de 45 días frente a `0` de `8` (`0,0%`) con `0 parciales`. Con el estándar desde `01/07/2025`, el OTIF en `jul–dic 2025` sube a `92,1%` y `Queda` pasa de `17,5%` a `18,5%` de la venta (aunque en pesos baja porque hubo menos pedidos tras las bajas del 1.º semestre). |
| **3. El salto a SQL (BigQuery)** | [`03-salto-a-sql/`](03-salto-a-sql/README.md) | 24 meses (`2025–2026`) · 2 depósitos (`Montevideo` + `Canelones`), 5 vendedores, `220` clientes (`3,7×`), `11.682` pedidos (`5,7×` anual: `1.749 → 9.933`), `36.724` líneas, `12.801` remitos, `163` notas de crédito | Cuando el volumen crece en 2026 y se suman listas mensuales de precios, remitos parciales separados y exportaciones sucias (`413` filas descartadas con trazabilidad de `50.548` crudas), el Excel se traba. Siete consultas BigQuery SQL (`01..07`) limpian, aplican vigencias con `LEAD` y verifican en local (`19` controles `ASSERT` sobre las 7 consultas adaptadas a SQLite + `comprobar.py`) que la limpieza **cierra el Año 1 igual al peso (`0,00`) contra el Excel original**. *(Corrida en vivo en BigQuery: hecha, con los mismos resultados).* |
| **4. El mismo tablero en SQL + Mejora continua** | [`04-tablero-sql/`](04-tablero-sql/README.md) | 24 meses (`2025–2026`) · 4 páginas PBIR `2.0.0` | Reconecta las mismas 3 páginas y las 47 medidas base de v1 a BigQuery (sumando filtros `Año` y `Depósito`) y agrega la **Página 4 · Mejora continua**. Muestra que al abrir `Canelones` en abril 2026 sin el estándar operativo arrancó en `73,2%` de OTIF, y al replicar el estándar en agosto 2026 subió a `91,1%`. |

---

## Cifras principales: Año 1 vs. 24 meses

Todas las cifras salen del recálculo exacto en `Decimal` de [`03-salto-a-sql/scripts/comprobar.py`](03-salto-a-sql/scripts/comprobar.py) y coinciden con las vistas previas y con ambos tableros sin filtros.

| Indicador | Año 1 (`2025`) · Excel = SQL (`dif. 0,00`) | Año 2 (`2026`) · Escala crecida | Total 24 meses (`2025–2026`) |
|---|---:|---:|---:|
| Depósitos / Vendedores / Clientes activos | `1` / `2` / `60` | `2` / `5` / `220` | `2` / `5` / `220` |
| Pedidos / Líneas de venta | `1.749` / `4.541` | `9.933` / `32.183` | `11.682` / `36.724` |
| Remitos / Notas de crédito | `2.025` / `0` | `10.776` / `163` | `12.801` / `163` |
| **Venta neta (`$ UYU`)** | **`$ 18.898.960`** | **`$ 143.812.413`** | **`$ 162.711.373`** |
| **Margen comercial** | `$ 4.324.055` (`22,9%`) | `$ 32.751.481` (`22,8%`) | `$ 37.075.536` (`22,8%`) |
| Flete base (`1.º viaje`) | `$ 766.040` | `$ 4.794.560` | `$ 5.560.600` |
| Costo de re-despacho (`viajes extra`) | `$ 168.760` | `$ 543.170` | `$ 711.930` |
| **Queda después de expedición** | **`$ 3.389.255`** (`17,9%`) | **`$ 27.413.751`** (`19,1%`) | **`$ 30.803.006`** (`18,9%`) |
| **OTIF (completo y a tiempo)** | `1.441` (**`82,4%`**) | `8.857` (**`89,2%`**) | `10.298` (**`88,2%`**) |
| **Entregas parciales** | `241` (`13,8%`) | `728` (`7,3%`) | `969` (`8,3%`) |
| Sin pedir >45 días (`≥ 2 parciales` vs. `0 parciales`) | `65,9%` (`29/44`) vs. `0,0%` (`0/8`) | `48,6%` (`72/148`) vs. `5,0%` (`2/40`) | `52,6%` (`101/192`) vs. `4,2%` (`2/48`) |

---

## Mejora continua (Lean): Antes vs. Después por depósito

Un proceso mejorado que no se estandariza vuelve a romperse cuando el negocio escala. En julio 2025 el corte de las 15:00 y el checklist de los 5 ítems de mayor quiebre ordenaron `Montevideo`. Al abrir `Canelones` en abril 2026 sin ese estándar, la operación repitió el mismo desvío durante 4 meses hasta replicar la regla en agosto 2026.

| Depósito | Vigencia estándar | OTIF Antes → Después | Parciales Antes → Después | Re-despacho / pedido Antes → Después | Parciales evitados (est.) | Ahorro estimado directo (`$ UYU`) |
|---|---|---:|---:|---:|---:|---:|
| **Montevideo** | `01/07/2025` (`Ene–Jun 2025` → `Jul 2025–Dic 2026`) | `74,6%` → `92,7%` (`+18,1 pp`) | `21,0%` → `4,0%` | `$ 146,8` → `$ 29,1` | `1.159` | **`$ 810.149`** |
| **Canelones** | `01/08/2026` (`Abr–Jul 2026` → `Ago–Dic 2026`) | `73,2%` → `91,1%` (`+17,9 pp`) | `22,1%` → `5,6%` | `$ 168,9` → `$ 42,1` | `369` | **`$ 281.534`** |
| **Total combinado (ambos depósitos)** | **Antes → Después** | **`73,7%` → `92,3%` (`+18,6 pp` comb.)** | **`21,7%` → `4,4%`** | **`$ 160,7` → `$ 32,3`** | **`1.528` entregas parciales** | **`$ 1.091.683`** |

*Aclaración metodológica:* el ahorro estimado de **`$ 1.091.683`** (`$ 1.091.682,63` exacto, sobre `1.528` entregas parciales evitadas acumuladas en **18 meses de Montevideo y 5 meses de Canelones**) cuantifica **únicamente el costo directo de re-despachos evitados** bajo las tarifas de `Costos_Reparto`, suponiendo que sin el estándar la tasa previa de parciales habría seguido igual. En cada depósito el OTIF subió unos **18 pp** (`+18,1 pp` en Montevideo y `+17,9 pp` en Canelones; `+18,6 pp` es el total combinado por cambio de peso entre depósitos). Las pausas de compra mayores a 45 días (`52,6%` = `101/192` evaluaciones cliente-año con ≥ 2 parciales frente a `4,2%` = `2/48` con 0 parciales en 24 meses; relación programada en los datos sintéticos, donde los 60 clientes de 2025 vuelven a comprar en 2026) se informan aparte sin monetizar clientes.

---

## Imágenes de ambos tableros

> **Nota visual:** las del Tablero v1 son **vistas previas dibujadas con los mismos datos del modelo** (`scripts/render_vistas.py`), **no capturas de Power BI**. Las del Tablero v2 son **capturas reales de Power BI Web**, cargado desde BigQuery. El tablero pide la letra Roboto; Power BI Web no la trae y muestra Segoe UI si no está instalada en la computadora.

### Tablero v1 — Sobre la planilla Excel (`Año 1 · 2025`, 3 páginas)

PDF consolidado: [`vistas-previas/distribuidora-v1-excel.pdf`](vistas-previas/distribuidora-v1-excel.pdf)

![Tablero v1 - Página 1 Resumen](vistas-previas/v1-01-resumen.png)
![Tablero v1 - Página 2 Expedición y OTIF](vistas-previas/v1-02-expedicion-y-otif.png)
![Tablero v1 - Página 3 Comercial y clientes](vistas-previas/v1-03-comercial-y-clientes.png)

### Tablero v2 — Reconectado a BigQuery SQL (`24 meses · 2025–2026`, 4 páginas)

PDF con las 4 capturas: [`04-tablero-sql/capturas/tablero-v2-capturas.pdf`](04-tablero-sql/capturas/tablero-v2-capturas.pdf) · Vista previa dibujada: [`vistas-previas/distribuidora-v2-sql.pdf`](vistas-previas/distribuidora-v2-sql.pdf)

![Tablero v2 - Página 1 Resumen](04-tablero-sql/capturas/tablero-resumen.png)
![Tablero v2 - Página 2 Expedición y OTIF](04-tablero-sql/capturas/tablero-expedicion-y-otif.png)
![Tablero v2 - Página 3 Comercial y clientes](04-tablero-sql/capturas/tablero-comercial-y-clientes.png)
![Tablero v2 - Página 4 Mejora continua](04-tablero-sql/capturas/tablero-mejora-continua.png)

---

## Cómo navegar y reproducir el proyecto

- **Guía completa de reproducción, controles y cifras *«Sin filtros tiene que dar»*:** [`GUIA.md`](GUIA.md)
- **Capítulo 1 — Planilla Año 1:** [`01-planilla/README.md`](01-planilla/README.md) · [`01-planilla/Distribuidora_HornoSur_2025.xlsx`](01-planilla/Distribuidora_HornoSur_2025.xlsx)
- **Capítulo 2 — Tablero Power BI v1 (Excel):** [`02-tablero-excel/README.md`](02-tablero-excel/README.md) · [`02-tablero-excel/powerbi/DistribuidoraExcel.pbip`](02-tablero-excel/powerbi/DistribuidoraExcel.pbip)
- **Capítulo 3 — Salto a BigQuery SQL y conciliación:** [`03-salto-a-sql/README.md`](03-salto-a-sql/README.md) · [`03-salto-a-sql/scripts/comprobar.py`](03-salto-a-sql/scripts/comprobar.py)
- **Capítulo 4 — Tablero Power BI v2 (BigQuery + Mejora continua):** [`04-tablero-sql/README.md`](04-tablero-sql/README.md) · [`04-tablero-sql/powerbi/DistribuidoraSQL.pbip`](04-tablero-sql/powerbi/DistribuidoraSQL.pbip)

### Verificación rápida en local

```bash
python3 03-salto-a-sql/scripts/comprobar.py
python3 -W error -m unittest discover -s tests -v
```

---

**BERITAN · Business Intelligence** — Juan Pablo Beritán (`beritandatos.com` · `jpberitan-data`, Montevideo, Uruguay).

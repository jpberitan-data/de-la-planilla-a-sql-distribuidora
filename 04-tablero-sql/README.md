# Capítulo 4 — El mismo tablero reconectado a BigQuery SQL + Mejora continua (`04-tablero-sql/`)

> **Aviso de caso de estudio:** **Distribuidora «Horno Sur»** es una **distribuidora inventada** de insumos para panaderías y pizzerías en Uruguay. El sello *«Distribuidora inventada»* figura en las 4 páginas del tablero.

Cuando cambiás el motor de datos de Excel a BigQuery SQL, el objetivo no es obligar al dueño a aprender un tablero nuevo: es **conservar exactamente las mismas 3 páginas y las mismas métricas que ya sabe leer**, ahora alimentadas desde las tablas limpias en SQL sobre **24 meses (`2025–2026`)**, sumar el corte por **`Depósito`** y agregar la **Página 4 · Mejora continua** para medir si el estándar operativo se sostuvo al crecer.

Proyecto Power BI (PBIR `2.0.0`): [`powerbi/DistribuidoraSQL.pbip`](powerbi/DistribuidoraSQL.pbip)  
Script generador determinista: [`scripts/armar_powerbi.py`](scripts/armar_powerbi.py)  
Capturas de Power BI: [`capturas/`](capturas/) · Vistas previas dibujadas: [`../vistas-previas/distribuidora-v2-sql.pdf`](../vistas-previas/distribuidora-v2-sql.pdf)

---

## Continuidad real con Tablero v1 (qué se conserva y qué se suma)

| Aspecto | Tablero v1 (`02-tablero-excel`) | Tablero v2 (`04-tablero-sql`) |
|---|---|---|
| Origen Power Query | `Excel.Workbook(File.Contents(RutaPlanilla))` | `GoogleBigQuery.Database([BillingProject = Proyecto])` (dataset `distribuidora`) |
| Horizonte temporal | `12` meses (`2025`) | `24` meses (`2025–2026`) |
| Páginas base | `Resumen`, `Expedición y OTIF`, `Comercial y clientes` | **Las mismas 3 páginas**, con el mismo layout y paleta BERITAN + **Página 4 · `Mejora continua`** |
| Medidas DAX | `47` medidas | **Las mismas `47` medidas con nombre idéntico** (con `"es-ES"` en cada `FORMAT` y protección para venta `0`) + `19` medidas nuevas para Página 4 (`66` en total) |
| Filtros clave | `Zona`, `Vendedor`/`Mes`, `Etapa Lean`, `Día de la semana` (sin domingo) | Suma **`Año`** y **`Depósito`** (`Montevideo` / `Canelones`), con protección total ante combinaciones vacías (por ejemplo `Canelones × 2025` nunca muestra `(En blanco)`) |
| Interacciones | `solo_filtros` (`0` parciales) | `solo_filtros` (`0` parciales) |

Si filtrás **`Año = 2025`** en v2, las Páginas 1 a 3 reproducen **exactamente al peso** los totales del Tablero v1 (`Venta` `$ 18.898.960`, `Queda` `$ 3.389.255`, `OTIF` `82,4%`, pausas `>45d` con `≥ 2 parciales`: `65,9%` = `29/44`).

> **Estado (1/1/2027):** cargado desde BigQuery en Power BI Web, en privado. Se probó sin filtros, con `Año = 2025`, con `Canelones × 2025`, por depósito, con el simulador y tocando barras, y las cifras coinciden con [`../GUIA.md`](../GUIA.md). Las imágenes de abajo son **capturas reales de Power BI Web**. No hay enlace público al tablero. El diseño pide la letra Roboto; Power BI Web no la trae y muestra Segoe UI si no está instalada en la computadora.

---

## Qué muestra la evolución en 24 meses

- **Páginas 1 a 3 (24 meses sin filtros):** `Venta` `$ 162.711.373`, `Margen comercial` `$ 37.075.536` (`22,8%`), `Flete + re-despacho` `$ 6.272.530`, `Queda` `$ 30.803.006` (`18,9%`), `OTIF` `88,2%` (`10.298` de `11.682` pedidos), `969` entregas parciales (`8,3%`), `220` clientes activos y pausas `>45 días` de `52,6%` (`101/192` evaluaciones cliente-año) con `≥ 2 parciales` frente a `4,2%` (`2/48`) con `0 parciales`. En pedidos post-15:00, el antes vs. después real del estándar fue de `48,1%` a `9,0%` parciales (mientras que por grupo de promesa en 24m fue `52,5%` a 24 h vs. `7,1%` a 48 h).

### Página 4 · `Mejora continua` (réplica del estándar Lean en Canelones)
Al cruzar los dos depósitos aparece la segunda lección Lean del caso:
1. **`Montevideo` (`01/07/2025`, `18` meses post-estándar):** tras el corte de las 15:00 y el checklist de armado, el OTIF pasó de `74,6%` (`ene–jun 2025`) a `92,7%` (`jul 2025–dic 2026`, **`+18,1 pp`**), las parciales bajaron de `21,0%` a `4,0%` y el re-despacho cayó de `$ 146,8` a `$ 29,1` por pedido (`$ 810.149` de ahorro estimado directo).
2. **`Canelones` (`01/08/2026`, `5` meses post-estándar):** abrió en abril 2026 sin el estándar y **arrancó en `73,2%` de OTIF** (`22,1%` parciales, `$ 168,9` de re-despacho por pedido). Al estandarizar en agosto 2026, el OTIF subió a `91,1%` (**`+17,9 pp`**), las parciales bajaron a `5,6%` y el re-despacho bajó a `$ 42,1` por pedido (`$ 281.534` de ahorro estimado directo).
3. **Total combinado:** unos **18 pp de mejora de OTIF en cada depósito** (`+18,6 pp` combinado: `73,7%` → `92,3%`), entregas parciales de `21,7%` a `4,4%`, re-despacho por pedido de `$ 160,7` a `$ 32,3` y **`$ 1.091.683`** de ahorro estimado directo sobre **`1.528` entregas parciales evitadas** (18 meses MVD + 5 meses CAN, suponiendo que sin el estándar la tasa previa habría seguido igual y sin monetizar clientes retenidos).

![Tablero v2 - Página 1 Resumen](capturas/tablero-resumen.png)
![Tablero v2 - Página 2 Expedición y OTIF](capturas/tablero-expedicion-y-otif.png)
![Tablero v2 - Página 3 Comercial y clientes](capturas/tablero-comercial-y-clientes.png)
![Tablero v2 - Página 4 Mejora continua](capturas/tablero-mejora-continua.png)

---

## Cómo abrirlo o regenerarlo

```bash
python3 04-tablero-sql/scripts/armar_powerbi.py
```

Para ver la configuración paso a paso del parámetro `Proyecto` en BigQuery y la tabla completa de control *«Sin filtros tiene que dar»*, consultá [`../GUIA.md`](../GUIA.md).

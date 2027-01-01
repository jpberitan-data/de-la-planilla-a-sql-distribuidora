# Capítulo 2 — Tablero Power BI v1 sobre Excel (`02-tablero-excel/`)

> **Aviso de caso de estudio:** **Distribuidora «Horno Sur»** es una **distribuidora inventada** de insumos para panaderías y pizzerías en Uruguay. El sello *«Distribuidora inventada»* figura en las 3 páginas del tablero.

Una vez que la planilla del Año 1 está ordenada, el segundo paso es conectarla directo a **Power BI** para que el dueño, Comercial y Expedición miren el mismo tablero y puedan cruzar horario de toma, motivos de entrega parcial y retención de clientes en segundos.

Proyecto Power BI (PBIR `2.0.0`): [`powerbi/DistribuidoraExcel.pbip`](powerbi/DistribuidoraExcel.pbip)  
Script generador determinista: [`scripts/armar_powerbi.py`](scripts/armar_powerbi.py)  
Vistas previas: [`../vistas-previas/distribuidora-v1-excel.pdf`](../vistas-previas/distribuidora-v1-excel.pdf)

---

## Cómo se conecta a la planilla

El modelo semántico lee [`../01-planilla/Distribuidora_HornoSur_2025.xlsx`](../01-planilla/Distribuidora_HornoSur_2025.xlsx) a través del parámetro de Power Query **`RutaPlanilla`** (`Excel.Workbook(File.Contents(RutaPlanilla), null, true)`), leyendo las columnas con fórmula cacheadas (`flete_formula`, `redespacho_formula`, `queda_formula`, `otif_formula`) para que los cambios en `Costos_Reparto` (una vez guardados en Excel/Sheets) se propaguen al tablero. Las **47 medidas DAX** fijan idioma `"es-ES"` en cada `FORMAT` y mantienen el mismo nombre exacto en el Capítulo 4. *(Nota: para subir v1 a Power BI Web —pendiente— hay que pasar `File.Contents` a una URL web o OneDrive).*

- **8 tablas del modelo:** `Pedidos` (hoja `Despachos`), `LineasVenta` (hoja `Pedidos`), `Productos`, `CostosReparto`, `RetencionClientes` (cohorte fija a 45 días calculada en M), `Calendario` (`2025-01-01` a `2025-12-31`), `Simulador` y `Medidas` (las 47 medidas DAX).
- **Interacciones:** `solo_filtros` en las 3 páginas (`0` resaltados cruzados parciales). El slicer `Día de la semana` excluye `domingo` (domingo cerrado).

---

## Qué muestra cada página (vistas previas con datos del modelo, no capturas de Power BI)

### Página 1 · `Resumen`
Muestra los 5 KPIs del Año 1 (`Venta` `$ 18.898.960`, `Margen comercial` `$ 4.324.055`, `Flete + re-despacho` `$ 934.800`, `Queda` `$ 3.389.255`, `OTIF` `82,4%`), las columnas apiladas por mes donde **`Queda` + `Flete base` + `Costo de re-despacho` = `Margen comercial`** y la curva mensual del OTIF (`74,6%` en `ene–jun` → `92,1%` en `jul–dic`).

![Tablero v1 - Resumen](../vistas-previas/v1-01-resumen.png)

### Página 2 · `Expedición y OTIF`
Responde dónde se originan los `$ 168.760` de re-despacho (`241` entregas parciales):
- **Por franja horaria (todo 2025):** los pedidos tomados **después de las 15:00 prometidos para 24 h** tuvieron **`62,0%`** de entregas parciales (`173` de `279`, `$ 121.540` de re-despacho; `63,3%` en `ene–jun`), frente a **`9,8%`** en los prometidos a 48 h y **`3,5%`** antes de las 15:00. En pedidos post-15:00, el antes vs. después real del estándar fue de **`55,6%` a `11,2%`**.
- **Por motivo:** *Pedido post-15:00 sin stock armado* explica `$ 108.530`, seguido por *Error de armado en depósito* (`$ 33.120`) y *Faltante de proveedor* (`$ 27.110`).
- **Simulador interactivo:** eligiendo `'50 de cada 100'` (valor por defecto), bajar las parciales a la mitad deja **`$ 7.032` / mes** de ahorro directo sobre el promedio mensual de re-despacho (`$ 14.063 / mes`).

![Tablero v1 - Expedición y OTIF](../vistas-previas/v1-02-expedicion-y-otif.png)

### Página 3 · `Comercial y clientes`
Cruza la promesa comercial con el margen real y la recompra:
- **Vendedores (`Martín Sosa` y `Lucía Ferreyra`):** compara venta y margen comercial contra `% post-15:00 fuera de regla`, OTIF, costo de re-despacho y `Queda %`.
- **Pausas >45 días (ventana fija de 45 días, relación creada en los datos sintéticos):** entre los clientes con **`2 o más entregas parciales`**, **`29` de `44`** (`65,9%`) dejaron de pedir por más de 45 días, frente a **`0` de `8`** (`0,0%`) con `0 parciales` y **`0` de `8`** (`0,0%`) con `1 parcial`.

![Tablero v1 - Comercial y clientes](../vistas-previas/v1-03-comercial-y-clientes.png)

---

## Cómo abrirlo o regenerarlo

```bash
python3 02-tablero-excel/scripts/armar_powerbi.py
```

Para ver las instrucciones de cambio de `RutaPlanilla` y la tabla completa de control *«Sin filtros tiene que dar»*, consultá [`../GUIA.md`](../GUIA.md).

Siguiente paso: cuando el negocio crece y el Excel se rompe, pasamos al [Capítulo 3 — El salto a BigQuery SQL (`03-salto-a-sql/`)](../03-salto-a-sql/README.md).

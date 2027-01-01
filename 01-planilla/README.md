# Capítulo 1 — La planilla del Año 1 (`01-planilla/`)

> **Aviso de caso de estudio:** **Distribuidora «Horno Sur»** es una **distribuidora inventada** de insumos para panaderías y pizzerías en Uruguay. Los datos del Año 1 (`2025`) son sintéticos y coinciden al peso con los del Capítulo 3.

Cuando una distribuidora chica tiene 60 clientes, 2 vendedores y un solo depósito, el primer paso no es salir a comprar un software caro: es armar una **planilla ordenada** donde Ventas y Expedición registren los mismos números con reglas claras.

Archivo principal: [`Distribuidora_HornoSur_2025.xlsx`](Distribuidora_HornoSur_2025.xlsx)  
Script generador determinista: [`scripts/armar_planilla.py`](scripts/armar_planilla.py)

---

## Qué trae la planilla (5 hojas, compatible con Excel y Google Sheets)

Toda la planilla usa **solo fórmulas estándar** (`SUM`, `SUMIFS`, `COUNTIFS`, `IF`, `INDEX/MATCH`), sin macros VBA ni funciones exclusivas de Excel 365, y guarda el **valor cacheado (`<v>`) de las `7.185` fórmulas** para que pueda leerse sin celdas vacías incluso en visores que no recalculan (como vista previa de celular o correo). En `Despachos` conviven las columnas de referencia fija (`flete_base`, `costo_redespacho`, `queda`, `es_otif`) con las columnas dinámicas (`flete_formula`, `redespacho_formula`, `queda_formula`, `otif_formula`) vinculadas a `Costos_Reparto`; tanto `Portada_y_Resumen` como el Tablero v1 leen esas columnas con fórmula. *(Apertura y recálculo interactivo en Excel/Google Sheets reales: pendiente).*

| Hoja | Grano / Filas | Qué contiene |
|---|---:|---|
| **`Portada_y_Resumen`** | Tablero ejecutivo | Aviso de distribuidora inventada, resumen del Año 1 y tabla dinámica con fórmulas comparando **`Ene–Jun 2025` (antes del estándar)** vs. **`Jul–Dic 2025` (después del corte 15:00)**. |
| **`Pedidos`** | `4.541` filas (1 por línea de pedido) | Fecha, hora de toma, vendedor, cliente, producto, cantidad, precio, costo, venta y margen comercial del Año 1 (`2025`). |
| **`Despachos`** | `1.749` filas (1 por pedido) | Fecha prometida, fecha de entrega final, cantidad de remitos/viajes, motivo de entrega parcial, flete base, costo de re-despacho, `Queda` y bandera `OTIF`. |
| **`Productos`** | `16` filas | Catálogo B2B de insumos de panadería y pizzería (`Harina 000`, `Harina 0000`, `Mozzarella`, `Levadura fresca`, `Margarina hojaldre`, etc.), marcando los 5 ítems de mayor quiebre y sus precios/costos 2025. |
| **`Costos_Reparto`** | `3` filas | Tabla chica parametrizable con los supuestos de flete base (`$ 420` Montevideo / Área Metropolitana, `$ 680` Interior) y recargo de re-armado (`+$ 150` por cada viaje extra: `$ 570` / `$ 830`). |

---

## Qué resuelve en Año 1

En `2025` la planilla permite ver por primera vez la cuenta completa después de repartir:

- **Venta:** `$ 18.898.960` (`1.749` pedidos, `4.541` líneas, `60` clientes activos en el año).
- **Margen comercial:** `$ 4.324.055` (`22,9%`).
- **Flete base + re-despacho:** `$ 766.040` + `$ 168.760` = `$ 934.800`.
- **Queda después de expedición:** `$ 3.389.255` (`17,9%`).
- **Antes vs. después de la mejora del `01/07/2025`:** en `ene–jun 2025` el OTIF era `74,6%` (`203` parciales, `$ 141.910` de re-despacho, `Queda` `17,5%` de la venta); en `jul–dic 2025` el OTIF subió a `92,1%` (`38` parciales, `$ 26.850` de re-despacho) y `Queda` pasó a `18,5%` de la venta, aunque en pesos bajó (`$ 1.824.597 → $ 1.564.658`) porque hubo menos pedidos (`967 → 782`) tras perder `29` clientes en el primer semestre. El crecimiento de volumen recién aparece en `2026`.

## Por qué al crecer deja de alcanzar

La planilla cumple perfecto con `1` depósito, `60` clientes y `1` lista fija de precios al año. Cuando en `2026` el negocio casi cuadruplica clientes (`220`), abre un segundo depósito (`Canelones`), actualiza precios todos los meses, suma notas de crédito por faltante y empieza a recibir exportaciones repetidas o con formatos mezclados, mantener fórmulas entre hojas deja de ser confiable. Ahí entra el [Capítulo 3 (`03-salto-a-sql/`)](../03-salto-a-sql/README.md).

---

## Cómo regenerar el archivo

```bash
python3 01-planilla/scripts/armar_planilla.py
```

Siguiente paso: conectar esta misma planilla al [Capítulo 2 — Tablero Power BI v1 (`02-tablero-excel/`)](../02-tablero-excel/README.md).

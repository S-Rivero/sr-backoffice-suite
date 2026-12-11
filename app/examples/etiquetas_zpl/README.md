# Ejemplo Sintético — `etiquetas_zpl` (Conversor de Etiquetas ZPL 2 → 3 Columnas)

- **Qué entra (`input/`):** `ml_full_zpl_2col_demo_2026_01_15.txt` — archivo ZPL sintético de 5 etiquetas ficticias (`DEMO00001`..`DEMO00005`) en formato Mercado Libre Full de **2 columnas**. Incluye el caso borde de cantidad no múltiplo de 3 (5 etiquetas → 1 fila completa de 3 + 1 fila parcial de 2).
- **Qué transforma:** parsea código de barras (`^BC`), título (`^FB`) con ajuste de líneas sin cortar palabras (`\&`) y código universal (`EAN`), rearmando el layout térmico para rollos de **3 columnas** (`29mm × 20mm @ 203 DPI`).
- **Qué sale (`expected/`):** `termica_zpl_3col_demo_2026_01_15.txt` — salida ZPL esperada lista para impresión térmica (usada también como *golden fixture* en pruebas automáticas).

## Ejecución rápida de verificación

```bash
python app/Skills/etiquetas_zpl/formateador_zpl.py app/examples/etiquetas_zpl/input/ml_full_zpl_2col_demo_2026_01_15.txt -o /tmp/out_zpl
python app/Skills/core/golden_master.py app/examples/etiquetas_zpl/expected/termica_zpl_3col_demo_2026_01_15.txt "/tmp/out_zpl/2026_01_15 - Etiquetas ML Formateadas.txt"
```

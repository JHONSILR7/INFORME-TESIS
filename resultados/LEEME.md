# Tablas y figuras del pretest

Para revisar la tarea del profesor, abre **Diseno-tablas-figuras.pdf**: identifica las 13 tablas previstas y las 12 figuras, vincula los 22 indicadores de la variable dependiente con sus objetivos específicos y señala unidades, columnas del Excel y dirección favorable. Incluye los gráficos con los datos disponibles.

**Borrador-resultados.pdf** contiene el capítulo con las 12 tablas descriptivas, las 12 figuras, sus notas e interpretación y el diseño de la tabla inferencial 5.13. La numeración del capítulo V es provisional: la tesis principal conserva Metodología en esa ubicación. Estos archivos todavía no se han incorporado al documento principal.

**Graficos-pretest.xlsx** contiene la guía, la matriz de indicadores y las hojas F01–F12 con los valores y gráficos editables. Las figuras 5 y 11 tienen dos paneles, por lo que sus hojas tienen dos gráficos. Es una copia de resultados calculados, sin vínculo automático al Excel original. Los archivos individuales de las figuras están en `figuras/`, en PDF vectorial y PNG.

Todos los gráficos corresponden al pretest de la sede Central del 27/10/2026. Los tiempos usan minutos; los insumos, kilogramos; las discrepancias de caja, soles; los porcentajes conservan sus numeradores y denominadores. El postest está pendiente y no se representa como cero. Las limitaciones documentales y de tamaño de muestra se conservan en el borrador Markdown.

## Regeneración

Requisitos: Python con openpyxl, LaTeX con PGFPlots y `standalone`, y `pdftoppm`. Los gráficos se trazan con PGFPlots a partir de los datos, sin imágenes generativas. El script verifica los cálculos de la entrega actual y está deliberadamente limitado a ese pretest; debe adaptarse y revisarse al incorporar otros datos.

Desde la raíz del repositorio:

```bash
python TESIS/resultados/analizar_pretest.py /home/villano/Descargas/Villano_Castro_Silvera_Rojas.xlsx
```

Desde esta carpeta, compila los dos documentos:

```bash
pdflatex -interaction=nonstopmode -halt-on-error Borrador-resultados.tex
pdflatex -interaction=nonstopmode -halt-on-error Diseno-tablas-figuras.tex
```

El proceso actualiza los resultados derivados; no escribe en el Excel original. Su SHA-256 queda en `revision-datos.json` junto con los conteos y las series de tiempos verificadas.

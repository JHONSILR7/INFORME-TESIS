# Informe de tesis en LaTeX

El archivo principal es `Informe-de-tesis.tex`.

Para compilar:

```bash
latexmk -pdf -interaction=nonstopmode -halt-on-error Informe-de-tesis.tex
```

Los capítulos del informe están separados en archivos `.tex`. El marco teórico, la metodología, los resultados preliminares, la bibliografía y los anexos reutilizan la fuente LaTeX del proyecto de tesis para evitar dos versiones diferentes del mismo contenido.

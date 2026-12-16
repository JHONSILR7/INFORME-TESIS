#!/bin/bash
# BORRADOR TESIS - Auto-compilado en vivo
# Ejecutar UNA VEZ y olvidarse. Editar .tex y el PDF se actualiza solo.
cd "$(dirname "$0")/Tesis v1" && latexmk -pvc -pdf BorradorTesis.tex

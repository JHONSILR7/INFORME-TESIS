#!/bin/bash
# TESIS - Auto-compilado en vivo
# Ejecutar UNA VEZ y olvidarse. Editar .tex y el PDF se actualiza solo.
cd "$(dirname "$0")/TESIS" && latexmk -pvc -pdf Tesis.tex

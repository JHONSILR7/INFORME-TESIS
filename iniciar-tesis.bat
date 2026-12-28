@echo off
setlocal

pushd "%~dp0TESIS" || (
  echo No se encontro la carpeta TESIS.
  exit /b 1
)

echo Compilando Tesis.tex...
pdflatex -interaction=nonstopmode -halt-on-error Tesis.tex || goto :error
biber Tesis || goto :error
pdflatex -interaction=nonstopmode -halt-on-error Tesis.tex || goto :error
pdflatex -interaction=nonstopmode -halt-on-error Tesis.tex || goto :error

echo.
echo Compilacion completa: TESIS\Tesis.pdf
start "" "Tesis.pdf"
popd
exit /b 0

:error
echo.
echo La compilacion fallo. Revise TESIS\Tesis.log.
popd
pause
exit /b 1

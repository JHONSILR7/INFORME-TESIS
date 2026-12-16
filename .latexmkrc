# Configuración de latexmk para auto-compilado
$pdf_mode = 1;              # Usar pdflatex
$pdflatex = 'pdflatex -interaction=nonstopmode -synctex=1 -shell-escape %O %S';
$bibtex_use = 2;            # Compilar bibtex cuando sea necesario
$clean_ext = 'synctex.gz run.xml';
$preview_mode = 1;          # Modo preview
$compiling_cmd = "echo 'Compilando... %D'";
$done_cmd = "echo 'Compilación completa: %D'";

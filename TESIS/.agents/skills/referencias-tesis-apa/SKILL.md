---
name: referencias-tesis-apa
description: Gestiona referencias bibliográficas publicadas desde 2023 para la tesis sobre el sistema web integrado SILOG y la gestión logística. Úsala al buscar, verificar, depurar, citar o convertir fuentes a APA 7 y BibLaTeX, y al mantener la bibliografía del proyecto LaTeX.
---

# Referencias bibliográficas de la tesis

Mantén una bibliografía académica verificable, sin duplicados y coherente entre las citas del texto, el archivo bibliográfico y la lista final de referencias. Acepta únicamente obras publicadas desde 2023.

## Catálogo base

Lee [references/catalogo-base.md](references/catalogo-base.md) cuando la tarea use las fuentes proporcionadas por el tesista. El catálogo activo contiene 10 fuentes de 2023 en adelante y señala datos incompletos o dudosos. Trátalo como inventario inicial, no como prueba de que todos los metadatos sean correctos.

## Flujo de trabajo

1. Identifica si la petición requiere buscar fuentes, auditar metadatos, generar citas, crear entradas BibLaTeX o modificar la tesis.
2. Revisa el catálogo base y los archivos bibliográficos existentes antes de proponer una clave o agregar una fuente.
3. Descarta cualquier obra cuyo año de publicación sea anterior a 2023. Si el año no se puede confirmar, déjala pendiente y no la incorpores a la bibliografía final.
4. Para verificar datos, consulta primero el DOI, la página oficial de la revista o el repositorio institucional. Usa fuentes secundarias solo si el registro primario no está disponible.
5. Contrasta autores, año, título, revista o institución, volumen, número, páginas o número de artículo, tipo de tesis y URL/DOI.
6. Detecta duplicados por DOI, identificador Handle y título normalizado. No confundas publicaciones distintas que compartan autor o título.
7. Informa qué se agregó, corrigió, descartó por antigüedad, fusionó o dejó pendiente de verificación.

## Reglas de integridad

- No inventes autores, páginas, DOI, volumen, número, editorial, institución ni tipo de documento.
- Conserva un dato incompleto como pendiente y explica qué falta.
- Aplica el límite temporal al año de publicación de la obra, no al año en que fue consultada, depositada o digitalizada.
- No uses referencias de 2022 o anteriores, aunque aparezcan en borradores previos de la tesis, salvo que el usuario cambie expresamente este criterio.
- Usa el DOI canónico con la forma `https://doi.org/...`; no agregues punto final al URL o DOI.
- Registra una sola vez cada obra.
- No cites una fuente solo porque aparece en el catálogo: comprueba que respalde la afirmación concreta.
- Prioriza literatura académica y repositorios institucionales; advierte si una página no permite identificar autoría o datos editoriales suficientes.

## Formato APA 7

- Ordena la lista final alfabéticamente por autor; para el mismo autor, ordena cronológicamente.
- Usa estilo oración en títulos de artículos y tesis. Conserva mayúsculas propias de nombres y siglas como ERP, MIPYMES y SAC.
- En artículos, presenta revista y volumen en cursiva; deja el número entre paréntesis sin cursiva y añade páginas o número de artículo cuando exista.
- En tesis y trabajos académicos, incluye el tipo de trabajo y la institución entre corchetes antes del URL del repositorio.
- Genera citas narrativas o parentéticas con autor y año. Para tres autores o más usa el primer autor seguido de “et al.” desde la primera cita.
- No incluyas en referencias finales obras que no estén citadas, salvo que el usuario pida expresamente una bibliografía consultada.

## LaTeX y BibLaTeX

- Localiza primero `Tesis.tex` y cualquier `.bib` dentro del proyecto de tesis; respeta la configuración existente.
- Cuando se solicite automatizar la bibliografía, prefiere `biblatex` con `style=apa`, `backend=biber` y comandos `\textcite`/`\parencite`, siempre que sea compatible con el proyecto.
- Usa claves legibles y estables, por ejemplo `jo-park2023`, `ultreras-rodriguez2024` o `davila-valladares2024`.
- Protege siglas y nombres propios sensibles a cambios de mayúsculas con llaves en BibLaTeX, por ejemplo `{ERP}` y `{MIPYMES}`.
- Prefiere `@article` para artículos y `@thesis` para tesis o trabajos académicos. Usa el tipo más específico que admitan el estilo y los metadatos verificados.
- Después de modificar la bibliografía, compila con la secuencia apropiada para Biber y confirma que no haya citas o referencias sin resolver.

## Alcance de las modificaciones

Una revisión o consulta no autoriza cambios en la tesis. Modifica archivos bibliográficos, citas o el documento principal solo cuando el usuario lo solicite. Conserva cambios ajenos y evita reemplazar una referencia ya corregida con los datos provisionales del catálogo.

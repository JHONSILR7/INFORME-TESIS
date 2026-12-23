"""Genera el libro de captura de las ocho fichas y sus dieciséis indicadores."""
from pathlib import Path

import xlsxwriter


OUT = Path(__file__).with_name("Instrumentos-recoleccion.xlsx")
ROWS = 1000
SNNE = ["S", "N", "NE"]
VD_CONTEXT = ["Etapa", "Sede"]
VI_CONTEXT = ["Versión"]


def minutes(start, end):
    return f'=IF(AND(ISNUMBER({start}{{r}}),ISNUMBER({end}{{r}}),{end}{{r}}>={start}{{r}}),({end}{{r}}-{start}{{r}})*1440,"")'


SHEETS = [
    ("VI-1A Requisitos", "VI-1 Adecuación funcional",
     "Una fila por función requerida de la versión evaluada.",
     ["Porcentaje de funciones requeridas implementadas"],
     VI_CONTEXT + ["Requisito ID", "Función requerida", "Implementada", "Evidencia"], {},
     {"Implementada": SNNE}),
    ("VI-1B Pruebas", "VI-1 Adecuación funcional",
     "Una fila por caso e intento. Fije el resultado esperado antes de ejecutar.",
     ["Porcentaje de pruebas funcionales aprobadas"],
     VI_CONTEXT + ["Caso ID", "Requisito ID", "Resultado esperado", "Resultado observado",
                   "Aprobada", "Evidencia"], {}, {"Aprobada": SNNE}),
    ("VI-2 Desempeño", "VI-2 Eficiencia de desempeño",
     "Una fila por solicitud de una operación principal. Registre el tiempo de respuesta en milisegundos.",
     ["Percentil 95 del tiempo de respuesta",
      "Porcentaje de solicitudes atendidas en dos segundos o menos"],
     VI_CONTEXT + ["Solicitud ID", "Operación principal", "Tiempo de respuesta (ms)",
                   "Atendida en dos segundos o menos", "Evidencia"],
     {"Atendida en dos segundos o menos": '=IF(ISNUMBER(D{r}),IF(D{r}<=2000,"S","N"),"")'}, {}),
    ("VI-3A Solicitudes", "VI-3 Fiabilidad",
     "Una fila por solicitud de prueba. Contraste el resultado esperado con el observado.",
     ["Porcentaje de solicitudes sin error"],
     VI_CONTEXT + ["Solicitud ID", "Operación", "Resultado esperado", "Resultado observado",
                   "Sin error", "Evidencia"], {}, {"Sin error": SNNE}),
    ("VI-3B Comprobantes", "VI-3 Fiabilidad",
     "Una fila por comprobante de ensayo; registre el estado final comunicado por SUNAT beta.",
     ["Porcentaje de comprobantes electrónicos aceptados por SUNAT beta"],
     VI_CONTEXT + ["Comprobante ID", "F/H emisión", "Estado SUNAT beta", "Evidencia", "Aceptado"],
     {"Aceptado": '=IF(D{r}="","",IF(D{r}="Aceptado","S",IF(OR(D{r}="Rechazado",D{r}="Pendiente"),"N","")))'},
     {"Estado SUNAT beta": ["Aceptado", "Rechazado", "Pendiente"]}),
    ("VI-4 Seguridad", "VI-4 Seguridad",
     "Una fila por prueba de permiso. Incluya acciones permitidas y accesos que deban bloquearse.",
     ["Porcentaje de permisos por rol aplicados correctamente",
      "Porcentaje de accesos no autorizados bloqueados"],
     VI_CONTEXT + ["Caso ID", "Rol", "Acción o recurso", "Permiso esperado", "Resultado observado",
                   "Evidencia", "Permiso correcto", "Acceso no autorizado bloqueado"],
     {"Permiso correcto": '=IF(OR(E{r}="",F{r}="",F{r}="NE"),"",IF(E{r}=F{r},"S","N"))',
      "Acceso no autorizado bloqueado": '=IF(E{r}="Denegar",IF(OR(F{r}="",F{r}="NE"),"",IF(F{r}="Denegar","S","N")),"")'},
     {"Permiso esperado": ["Permitir", "Denegar"], "Resultado observado": ["Permitir", "Denegar", "NE"]}),
    ("VD-1 Pedidos", "VD-1 Pedidos",
     "Una fila por pedido. Inicio = comienzo del registro; fin = envío al área de preparación.",
     ["Tiempo promedio de registro y envío", "Porcentaje de pedidos entregados correctamente"],
     VD_CONTEXT + ["Pedido ID", "F/H inicio del registro", "F/H envío", "Entregado correctamente",
                   "Evidencia", "Minutos registro y envío"],
     {"Minutos registro y envío": minutes("D", "E")},
     {"Etapa": ["Antes", "Después"], "Entregado correctamente": SNNE}),
    ("VD-2 Stock y consultas", "VD-2 Inventarios",
     "Una fila por producto contado o consulta de existencias; use la misma unidad y corte para el stock.",
     ["Porcentaje de productos con stock correcto", "Tiempo promedio de consulta de existencias"],
     VD_CONTEXT + ["Producto ID", "Unidad", "Stock sistema", "Stock físico",
                   "F/H inicio consulta", "F/H resultado", "Evidencia", "Stock correcto",
                   "Minutos consulta"],
     {"Stock correcto": '=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),IF(E{r}=F{r},"S","N"),"")',
      "Minutos consulta": minutes("G", "H")},
     {"Etapa": ["Antes", "Después"]}),
    ("VD-3 Consolidación", "VD-3 Producción",
     "Una fila por consolidación de requerimientos; contraste productos y cantidades con los documentos de origen.",
     ["Tiempo promedio de consolidación", "Porcentaje de requerimientos consolidados correctamente"],
     VD_CONTEXT + ["Consolidación ID", "F/H inicio", "F/H fin", "Documentos de origen",
                   "Correcta", "Evidencia", "Minutos consolidación"],
     {"Minutos consolidación": minutes("D", "E")},
     {"Etapa": ["Antes", "Después"], "Correcta": SNNE}),
    ("VD-4 Cierres", "VD-4 Cajas",
     "Una fila por cierre de caja. Registre inicio y fin de elaboración y montos en soles (S/).",
     ["Tiempo promedio de elaboración del cierre", "Diferencia promedio absoluta de caja"],
     VD_CONTEXT + ["Cierre ID", "F/H inicio", "F/H fin", "Monto esperado (S/)",
                   "Monto declarado (S/)", "Evidencia", "Minutos elaboración",
                   "Diferencia absoluta (S/)"],
     {"Minutos elaboración": minutes("D", "E"),
      "Diferencia absoluta (S/)": '=IF(AND(ISNUMBER(F{r}),ISNUMBER(G{r})),ABS(G{r}-F{r}),"")'},
     {"Etapa": ["Antes", "Después"]}),
]


def build(path=OUT):
    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"title": "Instrumentos de recolección de datos", "comments": "Plantilla sin datos reales."})
    title = wb.add_format({"bold": True, "font_size": 15, "font_color": "#17365D"})
    note = wb.add_format({"text_wrap": True, "valign": "vcenter", "font_color": "#404040"})
    indicator = wb.add_format({"text_wrap": True, "font_color": "#7F6000"})
    header = wb.add_format({"bold": True, "bg_color": "#D9EAF7", "border": 1, "text_wrap": True, "valign": "vcenter"})
    text = wb.add_format({"border": 1, "valign": "top"})
    date = wb.add_format({"border": 1, "num_format": "dd/mm/yyyy hh:mm:ss"})
    formula_fmt = wb.add_format({"border": 1, "bg_color": "#E2F0D9", "num_format": "0.00"})

    guide = wb.add_worksheet("Guía")
    guide.merge_range("A1:E1", "Guía de llenado", title)
    rules = [
        "El libro contiene ocho fichas, diez bloques de registro y dieciséis indicadores. Una fila representa un caso; no invente datos.",
        "S = sí; N = no; NE = no evaluable por falta de evidencia. NE y vacío se excluyen del denominador y se informan aparte.",
        "F/H = fecha y hora completas (dd/mm/aaaa hh:mm:ss). Evidencia = código del documento, captura o fotografía de respaldo.",
        "Las columnas verdes se calculan automáticamente y no se llenan en papel. Los porcentajes usan solo casos evaluables.",
        "VI se aplica durante desarrollo o aceptación sobre una versión identificada; no usa Antes/Después.",
        "VD usa Etapa y Sede. Antes/Después se analiza por separado y nunca se mezcla en un porcentaje o promedio.",
        "Promedio = suma de resultados válidos / número de casos válidos. No asigne cero a casos pendientes o no evaluables.",
        "VI-1A registra funciones requeridas; VI-1B, pruebas funcionales con resultado esperado fijado antes de ejecutar.",
        "VI-2 registra tiempos de respuesta en milisegundos. Calcule el percentil 95 de los tiempos válidos por operación; no promedie percentiles.",
        "VI-3A registra solicitudes; VI-3B, comprobantes de ensayo con el estado final de SUNAT beta. VI-4 contrasta permisos por rol.",
        "VD-1: inicio = comienzo del registro; fin = envío al área de preparación. VD-2: misma unidad y corte para stock; F/H para la consulta.",
        "VD-3: contraste productos y cantidades con los documentos de origen. VD-4: registre montos en soles (S/); la diferencia es absoluta.",
    ]
    for row, rule in enumerate(rules, 1):
        guide.merge_range(row, 0, row, 4, rule, note)
        guide.set_row(row, max(30, 15 * (len(rule) // 150 + 1)))
    guide_header_row = len(rules) + 1
    guide_headers = ["Hoja", "Ficha", "Qué se registra", "Indicadores", "Filas disponibles"]
    for col, value in enumerate(guide_headers):
        guide.write(guide_header_row, col, value, header)
    for row, (name, ficha, rule, inds, *_rest) in enumerate(SHEETS, guide_header_row + 1):
        values = [name, ficha, rule, "\n".join(inds), ROWS]
        for col, value in enumerate(values):
            guide.write(row, col, value, text)
        guide.set_row(row, max(42, 17 * len(inds)))
    guide.set_column("A:A", 24)
    guide.set_column("B:B", 28)
    guide.set_column("C:D", 62)
    guide.set_column("E:E", 16)
    guide.freeze_panes(guide_header_row + 1, 0)
    guide.autofilter(guide_header_row, 0, guide_header_row + len(SHEETS), 4)

    for name, ficha, rule, inds, headers, formulas, choices in SHEETS:
        sh = wb.add_worksheet(name)
        last_col = len(headers) - 1
        sh.merge_range(0, 0, 0, last_col, f"{name} | {ficha}", title)
        sh.merge_range(1, 0, 1, last_col, rule + " Una fila = un caso.", note)
        sh.merge_range(2, 0, 2, last_col, "Indicadores: " + " | ".join(inds), indicator)
        header_row = 3
        data_first = header_row + 1
        data_last = data_first + ROWS - 1
        sh.set_row(1, 34)
        sh.set_row(header_row, 42)
        sh.set_column(0, last_col, 19, text)
        for col, field in enumerate(headers):
            sh.write(header_row, col, field, header)
            if "Evidencia" in field or "Secuencia" in field or "Resultado" in field:
                sh.set_column(col, col, 28)
            elif ("F/H" in field or field.startswith("Fecha")) and field not in choices:
                sh.set_column(col, col, 22, date)
                for row in range(data_first, data_last + 1):
                    sh.write_blank(row, col, None, date)
            elif "ID" in field:
                sh.set_column(col, col, 21)
            if field in choices:
                sh.data_validation(data_first, col, data_last, col, {
                    "validate": "list", "source": choices[field], "input_title": "Seleccione",
                    "input_message": "Use una opción de la lista."})
            if field in formulas:
                formula = formulas[field]
                for row in range(data_first, data_last + 1):
                    sh.write_formula(row, col, '=IFERROR(' + formula[1:].format(r=row + 1) + ',"")', formula_fmt, "")
        sh.freeze_panes(data_first, min(3, last_col))
        sh.autofilter(header_row, 0, data_last, last_col)
        sh.set_landscape()
        sh.fit_to_pages(1, 0)
        sh.repeat_rows(header_row)
    wb.close()


if __name__ == "__main__":
    build()
    print(OUT)

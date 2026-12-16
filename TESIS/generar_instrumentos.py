"""Genera el libro de captura de las ocho fichas y sus veinte indicadores."""
from pathlib import Path

import xlsxwriter


OUT = Path(__file__).with_name("Instrumentos-recoleccion.xlsx")
ROWS = 1000
SNNE = ["S", "N", "NE"]
VD_CONTEXT = ["Etapa", "Sede"]
VI_CONTEXT = ["Versión"]


def minutes(start, end):
    return f'=IF(AND(ISNUMBER({start}{{r}}),ISNUMBER({end}{{r}}),{end}{{r}}>={start}{{r}}),({end}{{r}}-{start}{{r}})*1440,"")'


def seconds(start, end):
    return f'=IF(AND(ISNUMBER({start}{{r}}),ISNUMBER({end}{{r}}),{end}{{r}}>={start}{{r}}),({end}{{r}}-{start}{{r}})*86400,"")'


# nombre, ficha, regla breve, indicadores, columnas, fórmulas, listas
SHEETS = [
    ("VI-1A Requisitos", "VI-1 Adecuación funcional",
     "Una fila por función requerida de la versión evaluada.",
     ["Porcentaje de funciones requeridas que fueron implementadas"],
     VI_CONTEXT + ["Requisito ID", "Función requerida", "Implementada", "Evidencia"], {},
     {"Implementada": SNNE}),
    ("VI-1B Pruebas", "VI-1 Adecuación funcional",
     "Una fila por caso e intento. Fije el resultado esperado antes de ejecutar.",
      ["Porcentaje de pruebas funcionales aprobadas"],
      VI_CONTEXT + ["Caso ID", "Requisito ID", "Resultado esperado", "Resultado observado",
                    "Aprobada", "Evidencia"], {}, {"Aprobada": SNNE}),
    ("VI-2 Desempeño", "VI-2 Eficiencia de desempeño",
     "Una fila por solicitud de una operación principal. Fije el tiempo esperado antes de probar.",
     ["Tiempo de respuesta de las operaciones principales",
      "Porcentaje de solicitudes respondidas dentro del tiempo esperado"],
      VI_CONTEXT + ["Solicitud ID", "Operación principal", "F/H inicio", "F/H respuesta",
                    "Tiempo esperado (s)", "Evidencia", "Tiempo respuesta (s)", "Dentro del tiempo"],
      {"Tiempo respuesta (s)": seconds("D", "E"),
       "Dentro del tiempo": '=IF(AND(ISNUMBER(F{r}),ISNUMBER(H{r})),IF(H{r}<=F{r},"S","N"),"")'}, {}),
    ("VI-3A Transacciones", "VI-3 Fiabilidad", "Una fila por transacción de prueba.",
     ["Porcentaje de transacciones realizadas sin errores"],
     VI_CONTEXT + ["Transacción ID", "Operación", "Resultado esperado", "Resultado observado",
                   "Sin errores", "Evidencia"], {}, {"Sin errores": SNNE}),
    ("VI-3B Comprobantes", "VI-3 Fiabilidad",
     "Una fila por comprobante de ensayo; use la respuesta final de SUNAT al corte.",
      ["Porcentaje de comprobantes electrónicos aceptados por SUNAT"],
      VI_CONTEXT + ["Comprobante ID", "F/H emisión", "Estado SUNAT", "Evidencia", "Aceptado"],
      {"Aceptado": '=IF(D{r}="","",IF(D{r}="Aceptado","S",IF(OR(D{r}="Rechazado",D{r}="Pendiente"),"N","")))'},
      {"Estado SUNAT": ["Aceptado", "Rechazado", "Pendiente"]}),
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
     "Inicio = recepción de la solicitud; fin = entrega completa. El tiempo exige observación directa.",
     ["Tiempo promedio de atención de pedidos", "Porcentaje de pedidos entregados correctamente",
      "Porcentaje de pedidos con problemas"],
      VD_CONTEXT + ["Pedido ID", "F/H inicio", "F/H entrega", "Estado", "Productos correctos",
                    "Cantidades correctas", "Problema", "Evidencia",
                    "Minutos atención", "Entregado correctamente", "Pedido con problema"],
      {"Minutos atención": minutes("D", "E"),
       "Entregado correctamente": '=IF(OR(F{r}="",G{r}="",H{r}="",I{r}=""),"",IF(OR(G{r}="NE",H{r}="NE",I{r}="NE"),"",IF(AND(F{r}="Entregado completo",G{r}="S",H{r}="S",I{r}="N"),"S","N")))',
       "Pedido con problema": '=IF(OR(I{r}="",I{r}="NE"),"",I{r})'},
     {"Etapa": ["Antes", "Después"], "Estado": ["Entregado completo", "Pendiente", "Cancelado"],
      "Productos correctos": SNNE, "Cantidades correctas": SNNE, "Problema": SNNE}),
    ("VD-2A Stock", "VD-2 Inventarios", "Una fila por producto contado, en la misma unidad y corte.",
      ["Porcentaje de productos con stock correcto"],
      VD_CONTEXT + ["Producto ID", "Unidad", "Stock sistema", "Stock físico", "Evidencia", "Stock correcto"],
      {"Stock correcto": '=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),IF(E{r}=F{r},"S","N"),"")'},
     {"Etapa": ["Antes", "Después"]}),
    ("VD-2B Solicitudes", "VD-2 Inventarios",
     "Una fila por producto solicitado; compare en la misma unidad y en el momento de la solicitud.",
     ["Porcentaje de solicitudes con falta de stock"],
      VD_CONTEXT + ["Solicitud ID", "Producto ID", "Unidad", "Cantidad solicitada",
                    "Cantidad disponible al momento", "Evidencia", "Falta de stock"],
      {"Falta de stock": '=IF(AND(ISNUMBER(F{r}),ISNUMBER(G{r})),IF(G{r}<F{r},"S","N"),"")'},
     {"Etapa": ["Antes", "Después"]}),
    ("VD-2C Movimientos", "VD-2 Inventarios",
     "Una fila por movimiento; no exija otros datos si el sistema no los almacena.",
     ["Porcentaje de movimientos con registro completo"],
      VD_CONTEXT + ["Movimiento ID", "Cantidad registrada", "Fecha registrada",
                    "Motivo/documento", "Evidencia", "Registro completo"],
      {"Registro completo": '=IF(OR(D{r}="",E{r}="",F{r}=""),"",IF(OR(D{r}="NE",E{r}="NE",F{r}="NE"),"",IF(AND(D{r}="S",E{r}="S",F{r}="S"),"S","N")))'},
      {"Etapa": ["Antes", "Después"],
       "Cantidad registrada": SNNE, "Fecha registrada": SNNE, "Motivo/documento": SNNE}),
    ("VD-3A Órdenes", "VD-3 Producción",
     "Completada es estado cerrado. En proceso y Pendiente son abiertos; se consideran vencidos si la fecha de corte supera la requerida.",
     ["Porcentaje de órdenes de producción completadas", "Porcentaje de órdenes vencidas y pendientes"],
      VD_CONTEXT + ["Orden ID", "Fecha de corte", "Fecha requerida", "Estado", "Evidencia",
                    "Completada", "Vencida y pendiente"],
      {"Completada": '=IF(OR(F{r}="",F{r}="Cancelada"),"",IF(F{r}="Completada","S",IF(OR(F{r}="En proceso",F{r}="Pendiente"),"N","")))',
       "Vencida y pendiente": '=IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r})),F{r}="",F{r}="Cancelada"),"",IF(AND(D{r}>E{r},OR(F{r}="En proceso",F{r}="Pendiente")),"S","N"))'},
     {"Etapa": ["Antes", "Después"], "Estado": ["Completada", "En proceso", "Pendiente", "Cancelada"]}),
    ("VD-3B Etapas", "VD-3 Producción", "Una fila por etapa cuya posición pueda comprobarse.",
      ["Porcentaje de etapas completadas en el orden correcto"],
      VD_CONTEXT + ["Orden ID", "Etapa de producción", "Posición esperada", "Posición registrada",
                    "Orden correcto", "Evidencia"],
      {"Orden correcto": '=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),IF(E{r}=F{r},"S","N"),"")'},
      {"Etapa": ["Antes", "Después"]}),
    ("VD-4 Cierres", "VD-4 Cajas", "Una fila por cierre. Registre todos los montos en soles (S/).",
     ["Diferencia promedio de caja", "Porcentaje de cierres sin diferencias",
      "Tiempo promedio de entrega del cierre a tesorería"],
      VD_CONTEXT + ["Cierre ID", "Monto esperado (S/)", "Monto declarado (S/)", "F/H cierre",
                    "F/H recepción tesorería", "Evidencia", "Diferencia absoluta",
                    "Cierre sin diferencia", "Minutos a tesorería"],
      {"Diferencia absoluta": '=IF(AND(ISNUMBER(D{r}),ISNUMBER(E{r})),ABS(E{r}-D{r}),"")',
       "Cierre sin diferencia": '=IF(AND(ISNUMBER(D{r}),ISNUMBER(E{r})),IF(D{r}=E{r},"S","N"),"")',
       "Minutos a tesorería": minutes("F", "G")},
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
        "El libro contiene ocho fichas y veinte indicadores. Una fila representa un caso; no invente datos.",
        "S = sí; N = no; NE = no evaluable por falta de evidencia. NE y vacío se excluyen del denominador y se informan aparte.",
        "F/H = fecha y hora completas (dd/mm/aaaa hh:mm:ss). Evidencia = código del documento, captura o fotografía de respaldo.",
        "Las columnas verdes se calculan automáticamente. No las edite. Los porcentajes usan solo casos evaluables.",
        "VI se aplica durante desarrollo o aceptación sobre una versión identificada; no usa Antes/Después.",
        "VD usa Etapa y Sede. Antes/Después se analiza por separado y nunca se mezcla en un porcentaje o promedio.",
        "Promedio = suma de resultados válidos / número de casos válidos. No asigne cero a casos pendientes o no evaluables.",
        "Pedidos: inicio es la recepción de la solicitud y fin la entrega completa; el tiempo requiere observación directa.",
        "Órdenes: Completada es cerrada; En proceso y Pendiente son abiertas. Cancelada se informa aparte.",
        "Desempeño: calcule el percentil 95 (p95) de los tiempos válidos por operación; no promedie percentiles.",
    ]
    for row, rule in enumerate(rules, 1):
        guide.merge_range(row, 0, row, 4, rule, note)
        guide.set_row(row, 30)
    guide_headers = ["Hoja", "Ficha", "Qué se registra", "Indicadores", "Filas disponibles"]
    for col, value in enumerate(guide_headers):
        guide.write(11, col, value, header)
    for row, (name, ficha, rule, inds, *_rest) in enumerate(SHEETS, 12):
        values = [name, ficha, rule, "\n".join(inds), ROWS]
        for col, value in enumerate(values):
            guide.write(row, col, value, text)
        guide.set_row(row, max(42, 17 * len(inds)))
    guide.set_column("A:A", 24)
    guide.set_column("B:B", 28)
    guide.set_column("C:D", 62)
    guide.set_column("E:E", 16)
    guide.freeze_panes(12, 0)
    guide.autofilter(11, 0, 11 + len(SHEETS), 4)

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

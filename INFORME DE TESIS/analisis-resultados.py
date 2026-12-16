"""Genera la base Excel, los graficos y el analisis pretest-postest de ERP VS."""

from pathlib import Path
import math
import re

import numpy as np
from PIL import Image, ImageDraw, ImageFont
from scipy import stats
import xlsxwriter


BASE = Path(__file__).resolve().parent
ARCHIVO_EXCEL = BASE / "Base-datos-pretest-postest.xlsx"
CARPETA_FIGURAS = BASE / "figuras-resultados"


def segundos(hora):
    h, m, s = map(float, hora.split(":"))
    return h * 3600 + m * 60 + s


def numero(valor):
    return float(valor.replace(",", ".").replace("\\hline", "").strip())


def limpiar_linea(linea):
    return [x.strip() for x in linea.replace("\\\\", "").split("&")]


def leer_ficha(etapa):
    texto = (BASE / f"Ficha-observacion-VD-{etapa}.tex").read_text(encoding="utf-8")
    lineas = texto.splitlines()

    pedidos = []
    for linea in lineas:
        if " & PED-" in linea:
            p = limpiar_linea(linea)
            pedidos.append(
                {
                    "etapa": etapa,
                    "numero": int(p[0]),
                    "id": p[1],
                    "fecha": p[2],
                    "turno": p[3],
                    "items": int(p[4]),
                    "inicio": p[5],
                    "fin": p[6],
                    "duracion_s": segundos(p[6]) - segundos(p[5]),
                    "resultado": p[7].replace("\\hline", "").strip(),
                }
            )

    i_stock = next(i for i, x in enumerate(lineas) if x.startswith("\\bloque{VD-2A. Stock}"))
    i_consultas = next(i for i, x in enumerate(lineas) if x.startswith("\\bloque{VD-2B. Consultas}"))
    i_consolidados = next(i for i, x in enumerate(lineas) if x.startswith("\\bloque{VD-3A. Tiempos"))
    i_produccion = next(i for i, x in enumerate(lineas) if x.startswith("\\bloque{VD-3B. Verificación"))
    i_cajas = next(i for i, x in enumerate(lineas) if x.startswith("\\bloque{VD-4. Cierres}"))

    stock = []
    for linea in lineas[i_stock:i_consultas]:
        if re.match(r"^\d+ & ", linea):
            p = limpiar_linea(linea)
            registrado, fisico = numero(p[3]), numero(p[4])
            stock.append(
                {
                    "etapa": etapa,
                    "numero": int(p[0]),
                    "producto": p[1],
                    "unidad": p[2],
                    "registrado": registrado,
                    "fisico": fisico,
                    "correcto": registrado == fisico,
                }
            )

    consultas = []
    for linea in lineas[i_consultas:i_consolidados]:
        if " & CNS-" in linea:
            p = limpiar_linea(linea)
            formato_duracion = len(p) == 6
            consultas.append(
                {
                    "etapa": etapa,
                    "numero": int(p[0]),
                    "id": p[1],
                    "fecha": p[2],
                    "producto": p[3],
                    "inicio": "" if formato_duracion else p[4],
                    "fin": "" if formato_duracion else p[5],
                    "duracion_ms": int(p[4]) if formato_duracion else round((segundos(p[5]) - segundos(p[4])) * 1000),
                    "estado": p[5 if formato_duracion else 6].replace("\\hline", "").strip(),
                }
            )

    consolidados = []
    for linea in lineas[i_consolidados:i_produccion]:
        if " & CON-" in linea:
            p = limpiar_linea(linea)
            consolidados.append(
                {
                    "etapa": etapa,
                    "numero": int(p[0]),
                    "id": p[1],
                    "fecha": p[2],
                    "solicitudes": int(p[3]),
                    "inicio": p[4],
                    "fin": p[5].replace("\\hline", "").strip(),
                    "duracion_s": segundos(p[5].replace("\\hline", "").strip()) - segundos(p[4]),
                }
            )

    cabecera = re.search(r"Consolidado ID: (CON-\d+)", "\n".join(lineas[i_produccion:i_cajas]))
    produccion = []
    for linea in lineas[i_produccion:i_cajas]:
        if re.match(r"^\d+ & ", linea):
            p = limpiar_linea(linea)
            solicitado = p[3]
            consolidado = p[4].replace("\\hline", "").strip()
            produccion.append(
                {
                    "etapa": etapa,
                    "consolidado_id": cabecera.group(1),
                    "numero": int(p[0]),
                    "producto": p[1],
                    "unidad": p[2],
                    "solicitado": solicitado,
                    "consolidado": consolidado,
                    "correcto": solicitado == consolidado,
                }
            )

    cierres = []
    for linea in lineas[i_cajas:]:
        if " & CIE-" in linea:
            p = limpiar_linea(linea)
            esperado, contado = numero(p[6]), numero(p[7])
            cierres.append(
                {
                    "etapa": etapa,
                    "numero": int(p[0]),
                    "id": p[1],
                    "fecha": p[2],
                    "turno": p[3],
                    "inicio": p[4],
                    "fin": p[5],
                    "duracion_s": segundos(p[5]) - segundos(p[4]),
                    "esperado": esperado,
                    "contado": contado,
                    "diferencia_abs": abs(esperado - contado),
                }
            )

    return {
        "pedidos": pedidos,
        "stock": stock,
        "consultas": consultas,
        "consolidados": consolidados,
        "produccion": produccion,
        "cierres": cierres,
    }


def descriptivos(valores):
    x = np.asarray(valores, dtype=float)
    return {
        "n": len(x),
        "media": float(np.mean(x)),
        "de": float(np.std(x, ddof=1)) if len(x) > 1 else None,
        "mediana": float(np.median(x)),
        "minimo": float(np.min(x)),
        "maximo": float(np.max(x)),
    }


def welch(pre, post):
    pre, post = np.asarray(pre, float), np.asarray(post, float)
    prueba = stats.ttest_ind(post, pre, equal_var=False)
    v_pre, v_post = np.var(pre, ddof=1), np.var(post, ddof=1)
    n_pre, n_post = len(pre), len(post)
    se2 = v_pre / n_pre + v_post / n_post
    gl = se2**2 / ((v_pre / n_pre) ** 2 / (n_pre - 1) + (v_post / n_post) ** 2 / (n_post - 1))
    diferencia = np.mean(post) - np.mean(pre)
    limite = stats.t.ppf(0.975, gl) * math.sqrt(se2)
    sp = math.sqrt(((n_pre - 1) * v_pre + (n_post - 1) * v_post) / (n_pre + n_post - 2))
    g = diferencia / sp * (1 - 3 / (4 * (n_pre + n_post) - 9))
    return {
        "estadistico": float(prueba.statistic),
        "gl": float(gl),
        "p": float(prueba.pvalue),
        "diferencia": float(diferencia),
        "ic_inferior": float(diferencia - limite),
        "ic_superior": float(diferencia + limite),
        "efecto": float(g),
    }


def wilson(k, n, z=1.959963984540054):
    p = k / n
    den = 1 + z * z / n
    centro = (p + z * z / (2 * n)) / den
    mitad = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / den
    return p, centro - mitad, centro + mitad


def newcombe(k_pre, n_pre, k_post, n_post):
    p_pre, l_pre, u_pre = wilson(k_pre, n_pre)
    p_post, l_post, u_post = wilson(k_post, n_post)
    diferencia = p_post - p_pre
    inferior = diferencia - math.sqrt((p_post - l_post) ** 2 + (u_pre - p_pre) ** 2)
    superior = diferencia + math.sqrt((u_post - p_post) ** 2 + (p_pre - l_pre) ** 2)
    return diferencia, inferior, superior


def calcular(pre, post):
    ped_pre = [x["duracion_s"] for x in pre["pedidos"]]
    ped_post = [x["duracion_s"] for x in post["pedidos"]]
    con_pre = [x["duracion_ms"] for x in pre["consultas"]]
    con_post = [x["duracion_ms"] for x in post["consultas"]]
    prod_tiempo_pre = [x["duracion_s"] for x in pre["consolidados"]]
    prod_tiempo_post = [x["duracion_s"] for x in post["consolidados"]]
    cierre_pre = [x["duracion_s"] for x in pre["cierres"]]
    cierre_post = [x["duracion_s"] for x in post["cierres"]]
    caja_pre = [x["diferencia_abs"] for x in pre["cierres"]]
    caja_post = [x["diferencia_abs"] for x in post["cierres"]]

    ped_ok_pre = sum(x["resultado"] == "Correcta" for x in pre["pedidos"])
    ped_ok_post = sum(x["resultado"] == "Correcta" for x in post["pedidos"])
    stock_ok_pre = sum(x["correcto"] for x in pre["stock"])
    stock_ok_post = sum(x["correcto"] for x in post["stock"])
    prod_ok_pre = sum(x["correcto"] for x in pre["produccion"])
    prod_ok_post = sum(x["correcto"] for x in post["produccion"])

    resumen = [
        ("Pedidos", "Tiempo de registro y envío", "s", np.mean(ped_pre), np.mean(ped_post)),
        ("Pedidos", "Pedidos entregados correctamente", "%", ped_ok_pre / 25 * 100, ped_ok_post / 25 * 100),
        ("Inventarios", "Productos con stock correcto", "%", stock_ok_pre / 20 * 100, stock_ok_post / 20 * 100),
        ("Inventarios", "Tiempo de consulta", "ms", np.mean(con_pre), np.mean(con_post)),
        ("Producción", "Tiempo de consolidación", "s", np.mean(prod_tiempo_pre), np.mean(prod_tiempo_post)),
        ("Producción", "Requerimientos correctos", "%", prod_ok_pre / 15 * 100, prod_ok_post / 15 * 100),
        ("Cajas", "Tiempo de cierre", "s", np.mean(cierre_pre), np.mean(cierre_post)),
        ("Cajas", "Diferencia absoluta", "S/", np.mean(caja_pre), np.mean(caja_post)),
    ]

    supuestos = []
    for indicador, etapa, valores in [
        ("Tiempo de pedidos", "Pretest", ped_pre),
        ("Tiempo de pedidos", "Postest", ped_post),
        ("Tiempo de consulta", "Pretest", con_pre),
        ("Tiempo de consulta", "Postest", con_post),
        ("Tiempo de consolidación", "Pretest", prod_tiempo_pre),
        ("Tiempo de consolidación", "Postest", prod_tiempo_post),
        ("Tiempo de cierre", "Pretest", cierre_pre),
        ("Tiempo de cierre", "Postest", cierre_post),
        ("Diferencia de caja", "Pretest", caja_pre),
        ("Diferencia de caja", "Postest", caja_post),
    ]:
        prueba = stats.shapiro(valores)
        supuestos.append((indicador, etapa, len(valores), float(prueba.statistic), float(prueba.pvalue), "No se rechaza normalidad" if prueba.pvalue > 0.05 else "Se rechaza normalidad"))
    resultado_welch = welch(ped_pre, ped_post)
    consulta_welch = welch(con_pre, con_post)
    produccion_welch = welch(prod_tiempo_pre, prod_tiempo_post)
    cierre_welch = welch(cierre_pre, cierre_post)
    fisher = stats.fisher_exact([[ped_ok_post, 25 - ped_ok_post], [ped_ok_pre, 25 - ped_ok_pre]])
    dif_prop = newcombe(ped_ok_pre, 25, ped_ok_post, 25)
    mejoran_stock = sum((not a["correcto"]) and b["correcto"] for a, b in zip(pre["stock"], post["stock"]))
    empeoran_stock = sum(a["correcto"] and (not b["correcto"]) for a, b in zip(pre["stock"], post["stock"]))
    mcnemar_stock = stats.binomtest(mejoran_stock, mejoran_stock + empeoran_stock, 0.5)
    if [x["producto"] for x in pre["produccion"]] != [x["producto"] for x in post["produccion"]]:
        raise ValueError("Las líneas de producción no están emparejadas por producto")
    mejoran_produccion = sum((not a["correcto"]) and b["correcto"] for a, b in zip(pre["produccion"], post["produccion"]))
    empeoran_produccion = sum(a["correcto"] and (not b["correcto"]) for a, b in zip(pre["produccion"], post["produccion"]))
    mcnemar_produccion = stats.binomtest(
        mejoran_produccion,
        mejoran_produccion + empeoran_produccion,
        0.5,
    )
    caja_welch = welch(caja_pre, caja_post)
    pruebas = [
        ("Tiempo de pedidos", "t de Welch", resultado_welch["estadistico"], resultado_welch["gl"], resultado_welch["p"], resultado_welch["diferencia"], resultado_welch["ic_inferior"], resultado_welch["ic_superior"], resultado_welch["efecto"]),
        ("Pedidos correctos", "Fisher exacta", float(fisher.statistic), None, float(fisher.pvalue), dif_prop[0] * 100, dif_prop[1] * 100, dif_prop[2] * 100, None),
        ("Stock correcto", "McNemar exacta", mejoran_stock - empeoran_stock, None, float(mcnemar_stock.pvalue), (stock_ok_post - stock_ok_pre) / 20 * 100, None, None, None),
        ("Tiempo de consulta", "t de Welch", consulta_welch["estadistico"], consulta_welch["gl"], consulta_welch["p"], consulta_welch["diferencia"], consulta_welch["ic_inferior"], consulta_welch["ic_superior"], consulta_welch["efecto"]),
        ("Tiempo de consolidación", "t de Welch", produccion_welch["estadistico"], produccion_welch["gl"], produccion_welch["p"], produccion_welch["diferencia"], produccion_welch["ic_inferior"], produccion_welch["ic_superior"], produccion_welch["efecto"]),
        ("Líneas de producción correctas", "McNemar exacta", mejoran_produccion - empeoran_produccion, None, float(mcnemar_produccion.pvalue), (prod_ok_post - prod_ok_pre) / 15 * 100, None, None, None),
        ("Tiempo de cierre", "t de Welch", cierre_welch["estadistico"], cierre_welch["gl"], cierre_welch["p"], cierre_welch["diferencia"], cierre_welch["ic_inferior"], cierre_welch["ic_superior"], cierre_welch["efecto"]),
        ("Diferencia absoluta de caja", "t de Welch", caja_welch["estadistico"], caja_welch["gl"], caja_welch["p"], caja_welch["diferencia"], caja_welch["ic_inferior"], caja_welch["ic_superior"], caja_welch["efecto"]),
    ]
    levene = stats.levene(ped_pre, ped_post, center="median")
    levene_consultas = stats.levene(con_pre, con_post, center="median")
    levene_produccion = stats.levene(prod_tiempo_pre, prod_tiempo_post, center="median")
    levene_cierres = stats.levene(cierre_pre, cierre_post, center="median")
    levene_caja = stats.levene(caja_pre, caja_post, center="median")
    return {
        "resumen": resumen,
        "supuestos": supuestos,
        "pruebas": pruebas,
        "levene": (float(levene.statistic), float(levene.pvalue)),
        "levene_consultas": (float(levene_consultas.statistic), float(levene_consultas.pvalue)),
        "levene_produccion": (float(levene_produccion.statistic), float(levene_produccion.pvalue)),
        "levene_cierres": (float(levene_cierres.statistic), float(levene_cierres.pvalue)),
        "levene_caja": (float(levene_caja.statistic), float(levene_caja.pvalue)),
        "series": {
            "pedidos": (ped_pre, ped_post),
            "consultas": (con_pre, con_post),
            "produccion": (prod_tiempo_pre, prod_tiempo_post),
            "cierres": (cierre_pre, cierre_post),
            "caja": (caja_pre, caja_post),
        },
    }


def escribir_tabla(hoja, filas, encabezados, formatos):
    hoja.freeze_panes(1, 0)
    hoja.autofilter(0, 0, len(filas), len(encabezados) - 1)
    for col, encabezado in enumerate(encabezados):
        hoja.write(0, col, encabezado, formatos["cabecera"])
    for fila, datos in enumerate(filas, 1):
        for col, valor in enumerate(datos):
            hoja.write(fila, col, valor, formatos["decimal"] if isinstance(valor, float) else formatos["celda"])
    for col, encabezado in enumerate(encabezados):
        ancho = max(len(str(encabezado)), *(len(str(f[col])) for f in filas)) if filas else len(str(encabezado))
        hoja.set_column(col, col, min(max(ancho + 2, 12), 38))


def generar_excel(pre, post, analisis):
    libro = xlsxwriter.Workbook(ARCHIVO_EXCEL)
    formatos = {
        "cabecera": libro.add_format({"bold": True, "font_color": "white", "bg_color": "#235347", "border": 1, "align": "center", "valign": "vcenter"}),
        "celda": libro.add_format({"border": 1, "valign": "top"}),
        "decimal": libro.add_format({"border": 1, "num_format": "0.000", "valign": "top"}),
        "titulo": libro.add_format({"bold": True, "font_size": 14, "font_color": "#173A34"}),
    }

    diccionario = [
        ("Etapa", "Momento de medición: PRETEST o POSTEST", "Texto"),
        ("duracion_s", "Diferencia entre hora final y hora inicial", "Segundos"),
        ("duracion_ms", "Duración de una consulta", "Milisegundos"),
        ("correcto", "Coincidencia entre el valor esperado y el observado", "1 = Sí; 0 = No"),
        ("diferencia_abs", "Valor absoluto de esperado menos contado", "Soles"),
        ("resultado", "Condición final del pedido", "Correcta/Incorrecta"),
    ]
    escribir_tabla(libro.add_worksheet("Diccionario"), diccionario, ["Campo", "Definición", "Formato"], formatos)

    todos = {clave: pre[clave] + post[clave] for clave in pre}
    columnas = {
        "pedidos": ["etapa", "numero", "id", "fecha", "turno", "items", "inicio", "fin", "duracion_s", "resultado"],
        "stock": ["etapa", "numero", "producto", "unidad", "registrado", "fisico", "correcto"],
        "consultas": ["etapa", "numero", "id", "fecha", "producto", "inicio", "fin", "duracion_ms", "estado"],
        "consolidados": ["etapa", "numero", "id", "fecha", "solicitudes", "inicio", "fin", "duracion_s"],
        "produccion": ["etapa", "consolidado_id", "numero", "producto", "unidad", "solicitado", "consolidado", "correcto"],
        "cierres": ["etapa", "numero", "id", "fecha", "turno", "inicio", "fin", "duracion_s", "esperado", "contado", "diferencia_abs"],
    }
    nombres = {"pedidos": "Pedidos", "stock": "Stock", "consultas": "Consultas", "consolidados": "Consolidados", "produccion": "Produccion", "cierres": "Cajas"}
    for clave, registros in todos.items():
        filas = [tuple(int(r[c]) if isinstance(r[c], bool) else r[c] for c in columnas[clave]) for r in registros]
        escribir_tabla(libro.add_worksheet(nombres[clave]), filas, columnas[clave], formatos)

    hoja = libro.add_worksheet("Resumen")
    filas_resumen = [(d, i, u, float(a), float(b), float(b - a), float((b - a) / a * 100) if a else None) for d, i, u, a, b in analisis["resumen"]]
    escribir_tabla(hoja, filas_resumen, ["Dimensión", "Indicador", "Unidad", "Pretest", "Postest", "Cambio", "Cambio %"], formatos)
    for indice, dimension in enumerate(["Pedidos", "Inventarios", "Producción", "Cajas"]):
        fila_inicio = 1 + indice * 2
        grafico = libro.add_chart({"type": "column"})
        grafico.add_series({"name": "Pretest", "categories": ["Resumen", fila_inicio, 1, fila_inicio + 1, 1], "values": ["Resumen", fila_inicio, 3, fila_inicio + 1, 3], "fill": {"color": "#C58B3A"}})
        grafico.add_series({"name": "Postest", "categories": ["Resumen", fila_inicio, 1, fila_inicio + 1, 1], "values": ["Resumen", fila_inicio, 4, fila_inicio + 1, 4], "fill": {"color": "#28786C"}})
        grafico.set_title({"name": dimension})
        grafico.set_legend({"position": "bottom"})
        hoja.insert_chart(2 + indice * 16, 9, grafico, {"x_scale": 1.25, "y_scale": 1.1})

    escribir_tabla(libro.add_worksheet("Normalidad"), analisis["supuestos"], ["Indicador", "Etapa", "n", "W de Shapiro-Wilk", "p", "Lectura"], formatos)
    evidencia_normalidad = []
    nombres_series = {
        "pedidos": "Tiempo de pedidos",
        "consultas": "Tiempo de consulta",
        "produccion": "Tiempo de consolidación",
        "cierres": "Tiempo de cierre",
        "caja": "Diferencia de caja",
    }
    for clave, (valores_pre, valores_post) in analisis["series"].items():
        for etapa, valores in [("Preprueba", valores_pre), ("Posprueba", valores_post)]:
            cuantiles, ordenados = stats.probplot(valores, dist="norm", fit=False)
            for posicion, (z, observado) in enumerate(zip(cuantiles, ordenados), 1):
                evidencia_normalidad.append((nombres_series[clave], etapa, posicion, float(observado), float(z)))
    escribir_tabla(
        libro.add_worksheet("Evidencia normalidad"),
        evidencia_normalidad,
        ["Indicador", "Periodo", "Orden", "Valor observado", "Cuantil normal esperado"],
        formatos,
    )
    escribir_tabla(libro.add_worksheet("Contrastes"), analisis["pruebas"], ["Indicador", "Prueba", "Estadístico", "gl", "p", "Cambio post-pre", "IC 95% inferior", "IC 95% superior", "Tamaño del efecto"], formatos)
    libro.close()


def fuente(tamano, negrita=False):
    rutas = [
        Path("/usr/share/fonts/google-noto-vf/NotoSans[wght].ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    ]
    ruta = next((x for x in rutas if x.exists()), None)
    if not ruta:
        return ImageFont.load_default()
    tipografia = ImageFont.truetype(str(ruta), tamano)
    if negrita and hasattr(tipografia, "set_variation_by_name"):
        try:
            tipografia.set_variation_by_name("Bold")
        except OSError:
            pass
    return tipografia


def grafico_dimension(nombre_archivo, titulo, indicadores):
    ancho, alto = 1600, 680
    imagen = Image.new("RGB", (ancho, alto), "white")
    d = ImageDraw.Draw(imagen)
    verde, dorado, texto, rejilla = "#28786C", "#C58B3A", "#243532", "#D8E1DE"
    d.text((70, 25), titulo, fill=texto, font=fuente(32, True))
    d.text((70, 70), "Preprueba frente a posprueba", fill="#526460", font=fuente(32))
    panel_ancho = 690
    for j, (etiqueta, unidad, antes, despues) in enumerate(indicadores):
        x0 = 90 + j * 760
        y0, y1 = 195, 555
        etiqueta_corta = etiqueta.replace("Tiempo de registro y envío", "Tiempo de pedidos").replace("Pedidos entregados correctamente", "Pedidos correctos").replace("Productos con stock correcto", "Stock correcto").replace("Requerimientos correctos", "Líneas correctas").replace("Tiempo de consolidación", "Tiempo de consolidación").replace("Diferencia absoluta", "Diferencia de caja")
        d.text((x0, 140), etiqueta_corta, fill=texto, font=fuente(35, True))
        maximo = max(antes, despues) * 1.2 or 1
        for k in range(6):
            y = y1 - (y1 - y0) * k / 5
            valor = maximo * k / 5
            d.line((x0, y, x0 + panel_ancho, y), fill=rejilla, width=2)
            d.text((x0 - 78, y - 14), f"{valor:.0f}", fill="#687874", font=fuente(23))
        barra_ancho = 205
        for i, (etapa, valor, color) in enumerate([("Preprueba", antes, dorado), ("Posprueba", despues, verde)]):
            bx = x0 + 105 + i * 310
            by = y1 - (valor / maximo) * (y1 - y0)
            d.rounded_rectangle((bx, by, bx + barra_ancho, y1), radius=12, fill=color)
            formato = f"{valor:.2f}" if valor < 100 else f"{valor:.0f}"
            d.text((bx + barra_ancho / 2, max(by - 32, y0 - 22)), formato, anchor="mm", fill=texto, font=fuente(30, True))
            d.text((bx + barra_ancho / 2, y1 + 31), etapa, anchor="mm", fill=texto, font=fuente(27))
        d.text((x0, 635), f"Unidad: {unidad}", fill="#526460", font=fuente(25))
    imagen.save(CARPETA_FIGURAS / nombre_archivo, dpi=(180, 180))


def grafico_normalidad(nombre_archivo, titulo, paneles, unidad):
    ancho, alto = 1600, 760
    imagen = Image.new("RGB", (ancho, alto), "white")
    d = ImageDraw.Draw(imagen)
    texto, verde, dorado, rejilla = "#243532", "#28786C", "#C58B3A", "#D8E1DE"
    d.text((70, 25), titulo, fill=texto, font=fuente(32, True))
    d.text((70, 70), "Histograma y curva normal", fill="#526460", font=fuente(32))
    for j, (nombre, valores) in enumerate(paneles):
        x0, x1 = 125 + j * 760, 720 + j * 760
        y0, y1 = 235, 620
        valores = np.asarray(valores, float)
        media, de = float(np.mean(valores)), float(np.std(valores, ddof=1))
        prueba = stats.shapiro(valores)
        d.text((x0, 125), nombre, fill=texto, font=fuente(34, True))
        formato = lambda valor, decimales: f"{valor:,.{decimales}f}".replace(",", " ").replace(".", ",")
        resumen = f"n={len(valores)}   Media={formato(media, 2)}   DE={formato(de, 2)}   W={formato(prueba.statistic, 3)}   p={formato(prueba.pvalue, 3)}"
        d.text((x0, 174), resumen, fill="#526460", font=fuente(20))
        xmin, xmax = min(float(valores.min()), media - 3 * de), max(float(valores.max()), media + 3 * de)
        conteos, bordes = np.histogram(valores, bins=7, range=(xmin, xmax))
        ancho_bin = bordes[1] - bordes[0]
        xs = np.linspace(xmin, xmax, 160)
        curva = np.exp(-0.5 * ((xs - media) / de) ** 2) / (de * math.sqrt(2 * math.pi))
        curva = curva * len(valores) * ancho_bin
        ymax = max(float(conteos.max()), float(curva.max()))
        paso_y = max(1, math.ceil(ymax / 4))
        limite_y = paso_y * 4

        def px(x):
            return x0 + (x - xmin) / (xmax - xmin) * (x1 - x0)

        def py(y):
            return y1 - y / limite_y * (y1 - y0)

        for k in range(5):
            valor_y = k * paso_y
            yy = py(valor_y)
            d.line((x0, yy, x1, yy), fill=rejilla, width=2)
            d.text((x0 - 14, yy), str(valor_y), anchor="rm", fill="#526460", font=fuente(20))
        for i, conteo in enumerate(conteos):
            izquierda, derecha = px(float(bordes[i])), px(float(bordes[i + 1]))
            d.rectangle((izquierda + 2, py(float(conteo)), derecha - 2, y1), fill=verde, outline="white", width=2)
            if conteo:
                d.text(((izquierda + derecha) / 2, py(float(conteo)) - 14), str(int(conteo)), anchor="mm", fill=texto, font=fuente(18, True))
        puntos = [(px(float(x)), py(float(y))) for x, y in zip(xs, curva)]
        d.line(puntos, fill=dorado, width=6, joint="curve")
        d.line((x0, y1, x1, y1), fill=texto, width=3)
        d.line((x0, y0, x0, y1), fill=texto, width=3)
        for valor_x in np.linspace(xmin, xmax, 5):
            xx = px(float(valor_x))
            etiqueta_x = f"{valor_x:,.0f}".replace(",", " ")
            d.line((xx, y1, xx, y1 + 8), fill=texto, width=2)
            d.text((xx, y1 + 18), etiqueta_x, anchor="ma", fill="#526460", font=fuente(18))
        d.text(((x0 + x1) / 2, 716), f"Tiempo ({unidad})", anchor="mm", fill=texto, font=fuente(25))
        d.text((x0 - 8, y0 - 14), "Frecuencia", anchor="rs", fill=texto, font=fuente(22))
    imagen.save(CARPETA_FIGURAS / nombre_archivo, dpi=(180, 180))


def generar_figuras(analisis):
    CARPETA_FIGURAS.mkdir(exist_ok=True)
    por_dimension = {}
    for dimension, indicador, unidad, antes, despues in analisis["resumen"]:
        por_dimension.setdefault(dimension, []).append((indicador, unidad, antes, despues))
    archivos = {
        "Pedidos": "pedidos.png",
        "Inventarios": "inventarios.png",
        "Producción": "produccion.png",
        "Cajas": "cajas.png",
    }
    for dimension, indicadores in por_dimension.items():
        grafico_dimension(archivos[dimension], f"Resultados de {dimension.lower()}", indicadores)
    grafico_normalidad(
        "normalidad-pedidos.png",
        "Normalidad del tiempo de pedidos",
        [("Preprueba", analisis["series"]["pedidos"][0]), ("Posprueba", analisis["series"]["pedidos"][1])],
        "s",
    )
    grafico_normalidad(
        "normalidad-consultas.png",
        "Revisión del tiempo de consulta",
        [("Preprueba", analisis["series"]["consultas"][0]), ("Posprueba", analisis["series"]["consultas"][1])],
        "ms",
    )
    grafico_normalidad(
        "normalidad-produccion.png",
        "Normalidad del tiempo de consolidación",
        [("Preprueba", analisis["series"]["produccion"][0]), ("Posprueba", analisis["series"]["produccion"][1])],
        "s",
    )
    grafico_normalidad(
        "normalidad-cierres.png",
        "Normalidad del tiempo de cierre",
        [("Preprueba", analisis["series"]["cierres"][0]), ("Posprueba", analisis["series"]["cierres"][1])],
        "s",
    )


def main():
    pre, post = leer_ficha("PRETEST"), leer_ficha("POSTEST")
    analisis = calcular(pre, post)
    generar_excel(pre, post, analisis)
    generar_figuras(analisis)

    print(f"Base generada: {ARCHIVO_EXCEL.name}")
    print("\nRESULTADOS DESCRIPTIVOS")
    for fila in analisis["resumen"]:
        print(f"{fila[0]} | {fila[1]}: {fila[3]:.3f} -> {fila[4]:.3f} {fila[2]}")
    print("\nNORMALIDAD (SHAPIRO-WILK)")
    for fila in analisis["supuestos"]:
        p = "no evaluable" if fila[4] is None else f"p={fila[4]:.6f}"
        print(f"{fila[0]} {fila[1]}: {p}")
    print(f"Levene pedidos: F={analisis['levene'][0]:.6f}; p={analisis['levene'][1]:.6f}")
    print(f"Levene consultas: F={analisis['levene_consultas'][0]:.6f}; p={analisis['levene_consultas'][1]:.6f}")
    print(f"Levene producción: F={analisis['levene_produccion'][0]:.6f}; p={analisis['levene_produccion'][1]:.6f}")
    print(f"Levene cierres: F={analisis['levene_cierres'][0]:.6f}; p={analisis['levene_cierres'][1]:.6f}")
    print(f"Levene caja: F={analisis['levene_caja'][0]:.6f}; p={analisis['levene_caja'][1]:.6f}")
    print("\nCONTRASTES")
    for fila in analisis["pruebas"]:
        print(f"{fila[0]} | {fila[1]}: estadístico={fila[2]:.6f}; p={fila[4]:.12g}")


if __name__ == "__main__":
    main()

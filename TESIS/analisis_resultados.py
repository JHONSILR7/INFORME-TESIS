"""Análisis estadístico pretest-postest de la gestión operativa (ERP VS).

Lee las fichas finales de INFORME DE TESIS y reproduce los resultados del
capítulo de resultados. Requiere numpy y scipy.
"""

from pathlib import Path
import math
import re

import numpy as np
from scipy import stats

ROOT = Path(__file__).resolve().parent.parent
BASE = ROOT / "INFORME DE TESIS"


def a_segundos(hora):
    h, m, s = map(int, hora.split(":"))
    return h * 3600 + m * 60 + s


def parse_ficha(tag):
    texto = (BASE / f"Ficha-observacion-VD-{tag}.tex").read_text(encoding="utf-8")
    lineas = texto.splitlines()

    pedidos = []
    for linea in lineas:
        if " & PED-" in linea:
            p = [x.strip() for x in linea.replace("\\\\", "").split("&")]
            pedidos.append(
                {
                    "id": p[1],
                    "fecha": p[2],
                    "items": int(p[4]),
                    "duracion": a_segundos(p[6]) - a_segundos(p[5]),
                    "correcto": p[7].replace("\\hline", "").strip() == "Correcta",
                }
            )

    ini_stock = next(i for i, l in enumerate(lineas) if l.startswith("\\bloque{VD-2A. Stock}"))
    ini_consultas = next(i for i, l in enumerate(lineas) if l.startswith("\\bloque{VD-2B. Consultas}"))
    ini_consolidacion = next(
        i for i, l in enumerate(lineas) if l.startswith("\\bloque{VD-3. Consolidación")
    )
    ini_cierres = next(i for i, l in enumerate(lineas) if l.startswith("\\bloque{VD-4. Cierres}"))

    stock = []
    for linea in lineas[ini_stock:ini_consultas]:
        if re.match(r"^\d+ & ", linea):
            p = [x.strip() for x in linea.replace("\\\\", "").split("&")]
            stock.append(
                {
                    "producto": p[1],
                    "registrado": float(p[3]),
                    "fisico": float(p[4].replace("\\hline", "").strip()),
                }
            )

    consultas = []
    for linea in lineas[ini_consultas:ini_consolidacion]:
        if " & CNS-" in linea:
            p = [x.strip() for x in linea.replace("\\\\", "").split("&")]
            consultas.append(
                {
                    "id": p[1],
                    "fecha": p[2],
                    "duracion": a_segundos(p[5]) - a_segundos(p[4]),
                    "resuelta": p[6].replace("\\hline", "").strip() == "Resuelta",
                }
            )

    m = re.search(
        r"Consolidado ID: (CON-\d+).*?Hora inicio: (\d\d:\d\d:\d\d)"
        r"\s*\\qquad Hora fin: (\d\d:\d\d:\d\d)",
        texto,
        re.S,
    )
    consolidado = {
        "id": m.group(1),
        "duracion": a_segundos(m.group(3)) - a_segundos(m.group(2)),
        "correctas": 0,
        "evaluables": 0,
    }
    for linea in lineas[ini_consolidacion:ini_cierres]:
        if re.match(r"^\d+ & ", linea):
            p = [x.strip() for x in linea.replace("\\\\", "").split("&")]
            solicitado = p[3]
            registrado = p[4].replace("\\hline", "").strip()
            consolidado["evaluables"] += 1
            consolidado["correctas"] += int(solicitado == registrado)

    cierres = []
    for linea in lineas[ini_cierres:]:
        if " & CIE-" in linea:
            p = [x.strip() for x in linea.replace("\\\\", "").split("&")]
            esperado = float(p[6].replace(",", "."))
            contado = float(p[7].replace(",", ".").replace("\\hline", "").strip())
            cierres.append(
                {
                    "id": p[1],
                    "duracion": a_segundos(p[5]) - a_segundos(p[4]),
                    "diferencia": abs(esperado - contado),
                }
            )

    return {
        "pedidos": pedidos,
        "stock": stock,
        "consultas": consultas,
        "consolidado": consolidado,
        "cierres": cierres,
    }


def describir(valores):
    x = np.asarray(valores, dtype=float)
    return {
        "n": len(x),
        "media": float(np.mean(x)),
        "de": float(np.std(x, ddof=1)) if len(x) > 1 else None,
        "mediana": float(np.median(x)),
        "min": float(np.min(x)),
        "max": float(np.max(x)),
    }


def wilson(k, n, z=1.959963984540054):
    p = k / n
    den = 1 + z * z / n
    centro = (p + z * z / (2 * n)) / den
    mitad = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / den
    return p, centro - mitad, centro + mitad


def diferencia_proporciones_newcombe(k1, n1, k2, n2):
    p1, l1, u1 = wilson(k1, n1)
    p2, l2, u2 = wilson(k2, n2)
    d = p2 - p1
    lo = d - math.sqrt((p2 - l2) ** 2 + (u1 - p1) ** 2)
    hi = d + math.sqrt((u2 - p2) ** 2 + (p1 - l1) ** 2)
    return d, lo, hi


def welch(x_pre, x_post):
    x_pre = np.asarray(x_pre, dtype=float)
    x_post = np.asarray(x_post, dtype=float)
    prueba = stats.ttest_ind(x_pre, x_post, equal_var=False)
    v1, v2 = np.var(x_pre, ddof=1), np.var(x_post, ddof=1)
    n1, n2 = len(x_pre), len(x_post)
    se2 = v1 / n1 + v2 / n2
    gl = se2**2 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1))
    dif = float(np.mean(x_post) - np.mean(x_pre))
    tcrit = stats.t.ppf(0.975, gl)
    ic = (dif - tcrit * math.sqrt(se2), dif + tcrit * math.sqrt(se2))
    sp = math.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2))
    j = 1 - 3 / (4 * (n1 + n2) - 9)
    g = dif / sp * j
    return {
        "t": float(prueba.statistic),
        "gl": float(gl),
        "p": float(prueba.pvalue),
        "dif": dif,
        "ic": ic,
        "g": float(g),
    }


def mann_whitney(x_post, x_pre):
    x_post = np.asarray(x_post, dtype=float)
    x_pre = np.asarray(x_pre, dtype=float)
    prueba = stats.mannwhitneyu(x_post, x_pre, alternative="two-sided", method="asymptotic")
    u = float(prueba.statistic)
    rb = 2 * u / (len(x_post) * len(x_pre)) - 1
    return {"u": u, "p": float(prueba.pvalue), "rb": float(rb)}


def main():
    pre = parse_ficha("PRETEST")
    post = parse_ficha("POSTEST")

    ped_pre = [x["duracion"] for x in pre["pedidos"]]
    ped_post = [x["duracion"] for x in post["pedidos"]]
    con_pre = [x["duracion"] for x in pre["consultas"]]
    con_post = [x["duracion"] for x in post["consultas"]]
    cie_pre = [x["duracion"] for x in pre["cierres"]]
    cie_post = [x["duracion"] for x in post["cierres"]]
    dif_pre = [x["diferencia"] for x in pre["cierres"]]
    dif_post = [x["diferencia"] for x in post["cierres"]]

    print("=== DESCRIPTIVOS ===")
    for nombre, pre_v, post_v in [
        ("Pedidos (s)", ped_pre, ped_post),
        ("Consultas (s)", con_pre, con_post),
        ("Cierre (s)", cie_pre, cie_post),
        ("Diferencia caja (S/)", dif_pre, dif_post),
    ]:
        print(nombre)
        print("  pre ", describir(pre_v))
        print("  post", describir(post_v))

    print("=== PROPORCIONES ===")
    ped_ok_pre = sum(x["correcto"] for x in pre["pedidos"])
    ped_ok_post = sum(x["correcto"] for x in post["pedidos"])
    stock_pre = [int(x["registrado"] == x["fisico"]) for x in pre["stock"]]
    stock_post = [int(x["registrado"] == x["fisico"]) for x in post["stock"]]
    stock_ok_pre, stock_ok_post = sum(stock_pre), sum(stock_post)
    con_ok_pre, con_ok_post = pre["consolidado"]["correctas"], post["consolidado"]["correctas"]
    print("Pedidos correctos:", ped_ok_pre, "/25", "->", ped_ok_post, "/25")
    print("Stock correcto:", stock_ok_pre, "/20 ->", stock_ok_post, "/20")
    print("Consolidado correcto:", con_ok_pre, "/15 ->", con_ok_post, "/15")
    print("Consolidado duración (s):", pre["consolidado"]["duracion"], "->", post["consolidado"]["duracion"])

    print("=== SUPUESTOS ===")
    for nombre, pre_v, post_v in [
        ("Pedidos", ped_pre, ped_post),
        ("Consultas", con_pre, con_post),
        ("Cierre", cie_pre, cie_post),
        ("Diferencia caja", dif_pre, dif_post),
    ]:
        sw_pre = stats.shapiro(pre_v)
        sw_post = stats.shapiro(post_v) if np.std(post_v) > 0 else None
        lev = (
            stats.levene(pre_v, post_v, center="median")
            if np.std(pre_v) > 0 and np.std(post_v) > 0
            else None
        )
        if sw_post is None:
            texto_post = "post W=NA, p=NA (varianza cero);"
        else:
            texto_post = f"post W={sw_post.statistic:.4f}, p={sw_post.pvalue:.4g};"
        print(
            nombre,
            f"Shapiro pre W={sw_pre.statistic:.4f}, p={sw_pre.pvalue:.4g};",
            texto_post,
            (
                f"Levene F={lev.statistic:.4f}, p={lev.pvalue:.4g}"
                if lev is not None
                else "Levene NA (varianza cero)"
            ),
        )

    print("=== PRUEBAS ===")
    w_ped = welch(ped_pre, ped_post)
    print("Pedidos tiempo Welch:", w_ped)
    print(
        "Pedidos correctos Fisher:",
        stats.fisher_exact(
            [[ped_ok_post, 25 - ped_ok_post], [ped_ok_pre, 25 - ped_ok_pre]],
            alternative="two-sided",
        ),
        "OR post/pre =",
        (ped_ok_post * (25 - ped_ok_pre)) / ((25 - ped_ok_post) * ped_ok_pre),
    )
    print(
        "Pedidos correctos Newcombe (post-pre):",
        diferencia_proporciones_newcombe(ped_ok_pre, 25, ped_ok_post, 25),
    )
    b = sum((p == 0) and (q == 1) for p, q in zip(stock_pre, stock_post))
    c = sum((p == 1) and (q == 0) for p, q in zip(stock_pre, stock_post))
    mcn = stats.binomtest(b, b + c, 0.5, alternative="two-sided") if b + c else None
    print("Stock McNemar exacto: b=", b, "c=", c, "p=", mcn.pvalue if mcn else 1.0)
    print("Consultas Mann-Whitney (post vs pre):", mann_whitney(con_post, con_pre))

    print("=== CAMBIOS ===")
    for nombre, a, b_ in [
        ("Pedidos tiempo", np.mean(ped_pre), np.mean(ped_post)),
        ("Consultas tiempo", np.mean(con_pre), np.mean(con_post)),
        ("Consolidación tiempo", pre["consolidado"]["duracion"], post["consolidado"]["duracion"]),
        ("Cierre tiempo", np.mean(cie_pre), np.mean(cie_post)),
        ("Diferencia caja", np.mean(dif_pre), np.mean(dif_post)),
    ]:
        print(nombre, "dif=", b_ - a, "porcentaje=", (b_ - a) / a * 100)


if __name__ == "__main__":
    main()

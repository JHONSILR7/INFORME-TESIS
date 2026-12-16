from __future__ import annotations

from copy import copy
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


BASE_DIR = Path(__file__).resolve().parent
SOURCE = BASE_DIR / "PRESENTACION_ERP_VS_v1.pptx"
OUTPUT = BASE_DIR / "PRESENTACION_ERP_VS_v2.pptx"

BLUE = RGBColor(20, 76, 166)
LIGHT_BLUE = RGBColor(232, 238, 249)
PALE_BLUE = RGBColor(244, 247, 252)
ORANGE = RGBColor(240, 112, 45)
PALE_ORANGE = RGBColor(255, 238, 229)
DARK = RGBColor(38, 46, 58)
MUTED = RGBColor(101, 110, 123)
WHITE = RGBColor(255, 255, 255)


def remove_shape(shape) -> None:
    element = shape._element
    element.getparent().remove(element)


def replace_text(slide, old: str, new: str) -> bool:
    """Replace text while retaining run-level formatting when possible."""
    replaced = False
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False) or old not in shape.text:
            continue

        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if old in run.text:
                    run.text = run.text.replace(old, new)
                    replaced = True

        if not replaced and old in shape.text:
            shape.text = shape.text.replace(old, new)
            replaced = True
    return replaced


def add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    *,
    size: float,
    color: RGBColor,
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    font_name: str = "Arial",
):
    box = slide.shapes.add_textbox(left, top, width, height)
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = valign
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(0)
    run = paragraph.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def add_card(slide, left, top, width, height, title: str, lines: list[str]) -> None:
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = PALE_BLUE
    card.line.color.rgb = RGBColor(190, 205, 231)
    card.line.width = Pt(1.2)
    card.adjustments[0] = 0.08

    add_textbox(
        slide,
        left + Inches(0.22),
        top + Inches(0.16),
        width - Inches(2.05),
        Inches(0.34),
        title,
        size=17,
        color=BLUE,
        bold=True,
    )

    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        left + width - Inches(1.62),
        top + Inches(0.14),
        Inches(1.40),
        Inches(0.34),
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = PALE_ORANGE
    badge.line.color.rgb = ORANGE
    badge.line.width = Pt(0.9)
    badge.adjustments[0] = 0.18
    badge.text_frame.clear()
    badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    badge.text_frame.margin_left = 0
    badge.text_frame.margin_right = 0
    badge.text_frame.margin_top = 0
    badge.text_frame.margin_bottom = 0
    paragraph = badge.text_frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.add_run()
    run.text = "NO CALCULADO"
    run.font.name = "Arial"
    run.font.size = Pt(9.5)
    run.font.bold = True
    run.font.color.rgb = ORANGE

    body = slide.shapes.add_textbox(
        left + Inches(0.25),
        top + Inches(0.65),
        width - Inches(0.5),
        height - Inches(0.78),
    )
    frame = body.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = f"•  {line}"
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(3)
        paragraph.font.name = "Arial"
        paragraph.font.size = Pt(13.5)
        paragraph.font.color.rgb = DARK


def rebuild_problem_flow(slide) -> None:
    """Replace the contradictory image with the manual pretest flow."""
    pictures = [
        shape
        for shape in slide.shapes
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE and shape.left > Inches(8)
    ]
    if len(pictures) != 1:
        raise RuntimeError(f"Se esperaba un diagrama en la diapositiva 2 y se encontraron {len(pictures)}")
    remove_shape(pictures[0])

    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and shape.text.startswith("Flujo actual del pedido"):
            shape.text_frame.paragraphs[0].runs[0].text = (
                "Situación observada: información separada y consolidación manual."
            )
            break

    add_textbox(
        slide,
        Inches(8.25),
        Inches(1.42),
        Inches(4.35),
        Inches(0.30),
        "Situación observada en el pretest",
        size=13,
        color=BLUE,
        bold=True,
        align=PP_ALIGN.CENTER,
    )

    steps = [
        ("1. Registro del pedido", "La información permanece en registros separados."),
        ("2. Solicitud de producción", "Se envía mediante documentos a las áreas."),
        ("3. Consolidación", "Los datos se reúnen de forma manual."),
        ("4. Caja", "Ventas, cobros y cierres son difíciles de relacionar."),
    ]
    left = Inches(8.45)
    top = Inches(1.86)
    width = Inches(3.95)
    height = Inches(0.78)
    gap = Inches(0.28)

    for index, (title, body) in enumerate(steps):
        step_top = top + index * (height + gap)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, step_top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = PALE_BLUE
        card.line.color.rgb = RGBColor(152, 179, 224)
        card.line.width = Pt(1)
        card.adjustments[0] = 0.08
        frame = card.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        frame.margin_left = Inches(0.16)
        frame.margin_right = Inches(0.16)
        frame.margin_top = Inches(0.05)
        frame.margin_bottom = Inches(0.05)

        title_paragraph = frame.paragraphs[0]
        title_paragraph.space_before = Pt(0)
        title_paragraph.space_after = Pt(1)
        title_run = title_paragraph.add_run()
        title_run.text = title
        title_run.font.name = "Arial"
        title_run.font.size = Pt(10.5)
        title_run.font.bold = True
        title_run.font.color.rgb = BLUE

        body_paragraph = frame.add_paragraph()
        body_paragraph.space_before = Pt(0)
        body_paragraph.space_after = Pt(0)
        body_run = body_paragraph.add_run()
        body_run.text = body
        body_run.font.name = "Arial"
        body_run.font.size = Pt(8.5)
        body_run.font.color.rgb = DARK

        if index < len(steps) - 1:
            arrow = slide.shapes.add_shape(
                MSO_SHAPE.DOWN_ARROW,
                left + width / 2 - Inches(0.10),
                step_top + height + Inches(0.05),
                Inches(0.20),
                Inches(0.17),
            )
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = BLUE
            arrow.line.fill.background()


def rebuild_vi_slide(prs: Presentation, slide) -> None:
    """Turn the first reserved VD page into the single VI-results page."""
    slide_height = prs.slide_height

    # Preserve only the institutional footer and page-number objects.
    for shape in list(slide.shapes):
        if shape.top < int(slide_height * 0.87):
            remove_shape(shape)

    add_textbox(
        slide,
        Inches(0.60),
        Inches(0.30),
        Inches(12.10),
        Inches(0.56),
        "Resultados de la variable independiente",
        size=28,
        color=BLUE,
        bold=True,
    )
    add_textbox(
        slide,
        Inches(0.62),
        Inches(0.92),
        Inches(12.00),
        Inches(0.32),
        "Calidad técnica de ERP VS según ISO/IEC 25010:2023",
        size=14,
        color=MUTED,
    )

    card_width = Inches(5.78)
    card_height = Inches(1.63)
    left_1 = Inches(0.72)
    left_2 = Inches(6.80)
    top_1 = Inches(1.43)
    top_2 = Inches(3.30)

    add_card(
        slide,
        left_1,
        top_1,
        card_width,
        card_height,
        "Adecuación funcional",
        ["Funciones requeridas implementadas", "Pruebas funcionales aprobadas"],
    )
    add_card(
        slide,
        left_2,
        top_1,
        card_width,
        card_height,
        "Eficiencia de desempeño",
        ["Tiempo de respuesta de operaciones", "Solicitudes dentro del tiempo esperado"],
    )
    add_card(
        slide,
        left_1,
        top_2,
        card_width,
        card_height,
        "Fiabilidad",
        ["Transacciones realizadas sin errores", "Comprobantes aceptados por SUNAT"],
    )
    add_card(
        slide,
        left_2,
        top_2,
        card_width,
        card_height,
        "Seguridad",
        ["Permisos por rol aplicados correctamente", "Accesos no autorizados bloqueados"],
    )

    note = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.72),
        Inches(5.22),
        Inches(11.86),
        Inches(1.05),
    )
    note.fill.solid()
    note.fill.fore_color.rgb = LIGHT_BLUE
    note.line.fill.background()
    note.adjustments[0] = 0.06
    note.text_frame.clear()
    note.text_frame.word_wrap = True
    note.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    note.text_frame.margin_left = Inches(0.28)
    note.text_frame.margin_right = Inches(0.28)
    note.text_frame.margin_top = Inches(0.08)
    note.text_frame.margin_bottom = Inches(0.08)
    paragraph = note.text_frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.add_run()
    run.text = (
        "El informe define los ocho indicadores y sus instrumentos, pero no dispone de "
        "una versión evaluada con registros completos. Por ello no se asignan valores "
        "cero ni se presentan metas como resultados."
    )
    run.font.name = "Arial"
    run.font.size = Pt(14.5)
    run.font.bold = True
    run.font.color.rgb = BLUE


def style_design_formula(slide) -> None:
    """Make the source O1-X-O2 notation visible without duplicating it."""
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        if "".join(shape.text.split()) != "O₁XO₂":
            continue
        frame = shape.text_frame
        frame.clear()
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        paragraph = frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER
        run = paragraph.add_run()
        run.text = "O₁       X       O₂"
        run.font.name = "Cambria"
        run.font.size = Pt(30)
        run.font.color.rgb = WHITE
        return

    raise RuntimeError("No se encontró la notación O₁ X O₂ en la diapositiva de diseño")


def set_rich_text(shape, paragraphs, *, vertical_anchor=MSO_ANCHOR.TOP) -> None:
    """Set mixed-format paragraphs: [(segments, space_after_pt), ...]."""
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = vertical_anchor
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    for index, (segments, space_after) in enumerate(paragraphs):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(space_after)
        paragraph.line_spacing = 1.0
        for text, size, bold, color in segments:
            run = paragraph.add_run()
            run.text = text
            run.font.name = "Arial"
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = color


def find_shape(slide, name: str):
    for shape in slide.shapes:
        if shape.name == name:
            return shape
    raise RuntimeError(f"No se encontró la forma '{name}' en la diapositiva")


def improve_he1_slide(slide) -> None:
    """Make HE1's p-value, Welch rationale and H0/H1 decision explicit."""
    stats = find_shape(slide, "Estadísticos HE1")
    stats.top = Inches(2.94)
    stats.height = Inches(1.30)
    set_rich_text(
        stats,
        [
            (
                [
                    ("t de Welch: ", 14, True, BLUE),
                    ("t(29,24) = −22,79", 14, False, DARK),
                ],
                2,
            ),
            (
                [
                    ("Valor p < 0,001", 17, True, BLUE),
                    ("   frente a α = 0,0125", 13, False, DARK),
                ],
                2,
            ),
            ([("Cambio: −101,52 s;  IC 95 % [−110,63; −92,41]", 12, False, DARK)], 4),
            (
                [
                    ("¿Por qué Welch? ", 11.5, True, BLUE),
                    (
                        "Normalidad compatible (p = 0,184 y 0,539); Levene p = 0,001: "
                        "varianzas distintas. Welch no exige varianzas iguales.",
                        11,
                        False,
                        DARK,
                    ),
                ],
                0,
            ),
        ],
    )

    decision_box = find_shape(slide, "Recuadro decisión")
    decision_box.top = Inches(4.34)
    decision_box.height = Inches(0.72)
    decision = find_shape(slide, "Decisión")
    decision.top = Inches(4.34)
    decision.height = Inches(0.72)
    set_rich_text(
        decision,
        [
            (
                [
                    ("Decisión: ", 13, True, BLUE),
                    ("p < 0,001 < α = 0,0125 → se rechaza H₀₁ y se acepta H₁₁ (HE1).", 13, True, BLUE),
                ],
                0,
            )
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    interpretation = find_shape(slide, "Interpretación")
    set_rich_text(
        interpretation,
        [
            (
                [
                    ("Lectura directa: ", 13, True, BLUE),
                    (
                        "el tiempo sí cambió de forma significativa. Los pedidos correctos subieron "
                        "a 24 de 25; Fisher (sí/no, grupos independientes) p = 0,189: sin significancia.",
                        13,
                        False,
                        DARK,
                    ),
                ],
                0,
            )
        ],
    )


def improve_he2_slide(slide) -> None:
    """Make HE2's p-value, Welch rationale and H0/H1 decision explicit."""
    remove_shape(find_shape(slide, "Lectura de las matrices"))

    panel = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(9.78),
        Inches(1.42),
        Inches(3.02),
        Inches(4.18),
    )
    panel.fill.solid()
    panel.fill.fore_color.rgb = PALE_BLUE
    panel.line.color.rgb = RGBColor(152, 179, 224)
    panel.line.width = Pt(1)
    panel.adjustments[0] = 0.06

    body = slide.shapes.add_textbox(
        Inches(9.98),
        Inches(1.60),
        Inches(2.64),
        Inches(3.84),
    )
    set_rich_text(
        body,
        [
            ([("−153 396,00 ms", 13, True, BLUE)], 1),
            ([("99,50 % menos", 11, False, DARK)], 7),
            ([("Prueba: t de Welch", 12, True, BLUE)], 2),
            ([("t(29,00) = −26,31", 11.5, False, DARK)], 2),
            ([("Valor p < 0,001", 16, True, BLUE)], 2),
            ([("α corregido = 0,0125", 11, False, DARK)], 7),
            ([("¿Por qué Welch?", 12, True, BLUE)], 2),
            (
                [
                    (
                        "Normalidad compatible (p = 0,582 y 0,489); Levene p < 0,001: "
                        "varianzas distintas. Welch no exige varianzas iguales.",
                        10.5,
                        False,
                        DARK,
                    )
                ],
                7,
            ),
            (
                [
                    ("Decisión: ", 11.5, True, BLUE),
                    ("p < 0,001 < α = 0,0125 → se rechaza H₀₂ y se acepta H₁₂ (HE2).", 11.5, True, BLUE),
                ],
                7,
            ),
            (
                [
                    ("Secundario: ", 10.5, True, DARK),
                    (
                        "McNemar (mismos 20 productos): stock 75,00 % → 95,00 %; "
                        "p = 0,125, sin significancia.",
                        10.5,
                        False,
                        DARK,
                    ),
                ],
                0,
            ),
        ],
    )

    interpretation = find_shape(slide, "Interpretación")
    set_rich_text(
        interpretation,
        [
            (
                [
                    ("Lectura directa: ", 13, True, BLUE),
                    (
                        "el tiempo sí cambió de forma significativa y se acepta HE2; "
                        "el stock correcto es un indicador secundario y no fue significativo.",
                        13,
                        False,
                        DARK,
                    ),
                ],
                0,
            )
        ],
    )


def set_core_properties(prs: Presentation) -> None:
    properties = prs.core_properties
    authors = "Jhon Danny Silvera Rojas; Juan Salomon Villano Castro"
    properties.title = (
        "Impacto de la plataforma web ERP VS en la gestión operativa de "
        "la empresa Fusión San Roque, Andahuaylas, 2026"
    )
    properties.subject = "Presentación de sustentación de tesis"
    properties.author = authors
    properties.last_modified_by = authors
    properties.keywords = "ERP VS, gestión operativa, Fusión San Roque, tesis"
    properties.language = "es-PE"


def reorder_and_remove(prs: Presentation, keep_order: list[int]) -> None:
    """Apply a one-based slide order and remove all unlisted slide relationships."""
    slide_ids = list(prs.slides._sldIdLst)
    selected = [slide_ids[index - 1] for index in keep_order]
    selected_ids = {id(item) for item in selected}

    for item in slide_ids:
        prs.slides._sldIdLst.remove(item)
    for item in selected:
        prs.slides._sldIdLst.append(item)

    for item in slide_ids:
        if id(item) not in selected_ids:
            prs.part.drop_rel(item.rId)


def renumber_slides(prs: Presentation) -> None:
    threshold = int(prs.slide_height * 0.88)
    for number, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            if shape.top < threshold:
                continue
            if shape.text.strip().isdigit():
                shape.text_frame.paragraphs[0].runs[0].text = str(number)


def main() -> None:
    prs = Presentation(SOURCE)
    if len(prs.slides) != 31:
        raise RuntimeError(f"Se esperaban 31 diapositivas y se encontraron {len(prs.slides)}")

    # Work with original slide indexes before changing their order.
    rebuild_problem_flow(prs.slides[1])
    style_design_formula(prs.slides[7])
    improve_he1_slide(prs.slides[18])
    improve_he2_slide(prs.slides[19])
    for slide in prs.slides:
        replace_text(slide, "recundeado", "recuadrado")

    rebuild_vi_slide(prs, prs.slides[24])

    # Remove use-case and class diagrams, the reserved divider, and two empty VD pages.
    # The rebuilt original slide 25 is moved immediately after the Results divider.
    keep_order = [
        *range(1, 15),
        17,
        18,
        25,
        19,
        20,
        21,
        22,
        23,
        28,
        29,
        30,
        31,
    ]
    reorder_and_remove(prs, keep_order)
    renumber_slides(prs)

    if len(prs.slides) != 26:
        raise RuntimeError(f"La presentación final debe tener 26 diapositivas, no {len(prs.slides)}")

    set_core_properties(prs)
    prs.save(OUTPUT)
    print(f"Generado: {OUTPUT}")
    print(f"Diapositivas: {len(prs.slides)}")
    for index, slide in enumerate(prs.slides, start=1):
        texts = [shape.text.strip() for shape in slide.shapes if getattr(shape, "has_text_frame", False) and shape.text.strip()]
        title = texts[0].replace("\n", " ")[:100] if texts else "(sin título)"
        print(f"{index:02d}: {title}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Genera documentos WORD profesionales con los requerimientos funcionales
de cada rol del ERP San Roque, alineados exactamente con el capítulo 4
del borrador de tesis.
"""

from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

# ─── COLORES ──────────────────────────────────────────────────────
AZUL_TITULO = RGBColor(0x1B, 0x3A, 0x5C)
AZUL_MODULO = RGBColor(0x2C, 0x5F, 0x8A)
NEGRO = RGBColor(0x33, 0x33, 0x33)
GRIS = RGBColor(0x66, 0x66, 0x66)
VERDE = RGBColor(0x2E, 0x7D, 0x32)
NARANJA = RGBColor(0xE6, 0x7E, 0x22)
ROJO = RGBColor(0xC0, 0x39, 0x2B)

def prioridad_color(prio):
    if prio == "Alta":
        return ROJO
    elif prio == "Media":
        return NARANJA
    else:
        return GRIS

# ─── CONFIGURAR ESTILOS ───────────────────────────────────────────

def configurar_documento(doc):
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    style.font.color.rgb = NEGRO
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.line_spacing = 1.15

    for level in range(1, 4):
        hs = doc.styles[f'Heading {level}']
        hs.font.name = 'Calibri'
        hs.font.color.rgb = AZUL_TITULO if level == 1 else AZUL_MODULO
        if level == 1:
            hs.font.size = Pt(20)
            hs.font.bold = True
        elif level == 2:
            hs.font.size = Pt(14)
            hs.font.bold = True
        elif level == 3:
            hs.font.size = Pt(12)
            hs.font.bold = True


def add_paragraph(doc, text, style_name='Normal', bold=False, italic=False, color=None, size=None):
    p = doc.add_paragraph(style=style_name)
    run = p.add_run(text)
    if bold: run.bold = True
    if italic: run.italic = True
    if color: run.font.color.rgb = color
    if size: run.font.size = Pt(size)
    return p

def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Cm(1.5 + level * 1.0)
    r = p.add_run(text)
    r.font.size = Pt(11)
    return p

def add_separator(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run('─' * 60)
    r.font.size = Pt(8)
    r.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)

# ═══════════════════════════════════════════════════════════════════
# DATOS DE LOS REQUERIMIENTOS POR ROL
# Tomado exactamente del capítulo 4 del borrador de tesis.
# ═══════════════════════════════════════════════════════════════════

ROLES = [
    {
        "nombre": "ADMINISTRADOR",
        "casos_uso": [
            "Gestionar sedes",
            "Gestionar pisos y mesas",
            "Gestionar productos e insumos",
            "Gestionar usuarios y empleados",
            "Gestionar compras y proveedores",
            "Gestionar caja y boveda",
            "Configurar parametros y reportes",
        ],
        "modulos": [
            {
                "titulo": "Gestion de Sedes, Pisos y Mesas",
                "items": [
                    ("RF-AD-01", "Gestionar sedes: registrar, editar y desactivar sedes del sistema.", "Alta"),
                    ("RF-AD-02", "Gestionar pisos: registrar, editar y eliminar pisos por sede.", "Alta"),
                    ("RF-AD-03", "Gestionar mesas: registrar, editar, eliminar y configurar mesas por piso y sede.", "Alta"),
                ]
            },
            {
                "titulo": "Gestion de Categorias de Producto e Insumo",
                "items": [
                    ("RF-AD-04", "Gestionar categorias de producto: registrar, editar y eliminar categorias con linea de produccion asociada.", "Alta"),
                    ("RF-AD-05", "Gestionar categorias de insumo: registrar, editar y eliminar categorias para insumos.", "Alta"),
                ]
            },
            {
                "titulo": "Gestion de Productos e Insumos",
                "items": [
                    ("RF-AD-06", "Gestionar productos: registrar, editar, activar/desactivar productos, asignar presentaciones de despacho y vincular productos a sedes.", "Alta"),
                    ("RF-AD-07", "Gestionar insumos: registrar, editar y eliminar insumos con unidad de medida y categoria.", "Alta"),
                ]
            },
            {
                "titulo": "Gestion de Usuarios y Empleados",
                "items": [
                    ("RF-AD-08", "Gestionar usuarios del sistema: registrar, editar, desactivar usuarios y asignar roles por sede.", "Alta"),
                    ("RF-AD-09", "Gestionar empleados: registrar, editar y consultar empleados con datos personales.", "Alta"),
                ]
            },
            {
                "titulo": "Gestion de Caja y Boveda",
                "items": [
                    ("RF-AD-10", "Gestionar proveedores: registrar, editar y eliminar proveedores con RUC y datos de contacto.", "Media"),
                    ("RF-AD-11", "Gestionar cajas: registrar, editar, eliminar y listar puntos de caja por sede.", "Alta"),
                    ("RF-AD-15", "Gestionar boveda: registrar ingresos y egresos de la boveda principal y consultar movimientos.", "Alta"),
                ]
            },
            {
                "titulo": "Gestion de Series, Recetas y Ordenes de Compra",
                "items": [
                    ("RF-AD-12", "Gestionar series de comprobantes: registrar y editar series de numeracion para boletas, facturas y notas de credito por sede.", "Alta"),
                    ("RF-AD-13", "Gestionar recetas: definir insumos y cantidades necesarias para producir cada producto.", "Alta"),
                    ("RF-AD-14", "Gestionar ordenes de compra: registrar, editar, eliminar y consultar ordenes de compra a proveedores.", "Media"),
                ]
            },
            {
                "titulo": "Configuracion y Reportes",
                "items": [
                    ("RF-AD-16", "Configurar parametros del sistema: parametros generales, impresoras y formatos de comprobantes por sede.", "Alta"),
                    ("RF-AD-17", "Consultar reportes consolidados: ventas por sede y periodo, rotacion de inventario, produccion diaria y resumen de caja.", "Alta"),
                    ("RF-AD-18", "Consultar reporte de pedidos: estadisticas generales de pedidos, productos mas vendidos y totales por sede.", "Media"),
                ]
            },
            {
                "titulo": "Utilidades del Sistema",
                "items": [
                    ("RF-AD-19", "Gestionar notificaciones: ver listado de notificaciones del sistema y marcar como leidas.", "Media"),
                    ("RF-AD-20", "Subir imagenes: cargar imagenes al sistema para productos, logos y referencias mediante Cloudinary.", "Media"),
                    ("RF-AD-21", "Ver ubicacion de repartidores: consultar ubicacion en tiempo real e historial de repartidores.", "Baja"),
                ]
            },
        ]
    },
    {
        "nombre": "CAJERO",
        "casos_uso": [
            "Atender pedidos y caja",
            "Facturar y reportar",
        ],
        "modulos": [
            {
                "titulo": "Gestion de Pedidos",
                "items": [
                    ("RF-CA-01", "Crear pedido: registrar pedido seleccionando productos, cantidades, mesa y tipo de entrega.", "Alta"),
                    ("RF-CA-02", "Editar pedido: modificar productos y cantidades de un pedido en estado PENDIENTE o CONFIRMADO.", "Alta"),
                    ("RF-CA-03", "Cambiar estado del pedido: actualizar el estado del pedido en el flujo PENDIENTE-PAGADO o ANULAR.", "Alta"),
                    ("RF-CA-04", "Ver comandas por area: consultar detalles de pedidos agrupados por COCINA, BARRA y VITRINA.", "Alta"),
                    ("RF-CA-05", "Cambiar estado de detalle: marcar productos individuales como EN_PREPARACION, LISTO, ENTREGADO o SIN_STOCK.", "Alta"),
                    ("RF-CA-06", "Listar pedidos: obtener todos los pedidos registrados en su sede.", "Alta"),
                    ("RF-CA-07", "Transferir pedidos entre mesas: mover pedidos de una mesa origen a una mesa destino.", "Media"),
                    ("RF-CA-08", "Gestionar pedidos personalizados: crear, editar y enviar a produccion pedidos especiales con imagenes de referencia.", "Alta"),
                ]
            },
            {
                "titulo": "Sesiones de Caja",
                "items": [
                    ("RF-CA-09", "Abrir sesion de caja: iniciar jornada registrando monto inicial en efectivo.", "Alta"),
                    ("RF-CA-10", "Cerrar sesion de caja: finalizar jornada registrando monto final; el sistema calcula diferencias.", "Alta"),
                    ("RF-CA-11", "Consultar movimientos de caja: ver movimientos de la sesion activa con filtros.", "Alta"),
                    ("RF-CA-12", "Ver totales por metodo de pago: consultar resumen de ingresos agrupados por EFECTIVO, YAPE, PLIN, TARJETA y CREDITO.", "Alta"),
                ]
            },
            {
                "titulo": "Gestion de Clientes, Productos y Mesas",
                "items": [
                    ("RF-CA-13", "Gestionar clientes: registrar cliente rapido, buscar por ID o documento, editar datos.", "Alta"),
                    ("RF-CA-14", "Consultar inventario: ver stock disponible de productos e insumos en su sede.", "Media"),
                    ("RF-CA-15", "Consultar productos: ver catalogo de productos con precios y descripciones.", "Media"),
                    ("RF-CA-16", "Consultar mesas: ver mapa de mesas por piso y liberar mesas.", "Media"),
                ]
            },
            {
                "titulo": "Facturacion Electronica y Reportes",
                "items": [
                    ("RF-CA-17", "Emitir comprobante electronico: generar boleta o factura con envio a SUNAT y recepcion de CDR.", "Alta"),
                    ("RF-CA-18", "Gestionar solicitudes de inventario: crear solicitudes de productos para produccion.", "Media"),
                    ("RF-CA-19", "Recibir notificaciones: alertas de pedidos listos, cambios de estado y nuevas solicitudes.", "Media"),
                ]
            },
        ]
    },
    {
        "nombre": "MESERO",
        "casos_uso": [
            "Gestionar mesas y pedidos",
            "Consultar productos y menu",
        ],
        "modulos": [
            {
                "titulo": "Gestion de Pedidos de Mesa",
                "items": [
                    ("RF-ME-01", "Tomar pedido en mesa: registrar pedido seleccionando productos del menu, asociado a mesa y mesero.", "Alta"),
                    ("RF-ME-02", "Editar pedido de mesa: agregar o quitar productos de un pedido en estado PENDIENTE o CONFIRMADO.", "Alta"),
                    ("RF-ME-03", "Confirmar pedido: cambiar estado a CONFIRMADO para enviar a cocina/barra, o a ENTREGADO cuando se sirve.", "Alta"),
                    ("RF-ME-04", "Ver comandas por area: consultar detalles de pedidos agrupados por COCINA y BARRA.", "Alta"),
                    ("RF-ME-05", "Marcar productos como ENTREGADO: actualizar estado de productos individuales cuando se sirven al cliente.", "Alta"),
                    ("RF-ME-06", "Listar pedidos: ver todos los pedidos de su sede.", "Alta"),
                    ("RF-ME-07", "Ver pedido por mesa: consultar los pedidos activos de una mesa especifica.", "Alta"),
                    ("RF-ME-08", "Transferir pedidos entre mesas: mover pedidos de una mesa a otra cuando el cliente se cambia.", "Media"),
                ]
            },
            {
                "titulo": "Gestion de Mesas",
                "items": [
                    ("RF-ME-09", "Ver mapa de mesas: consultar el estado (LIBRE, OCUPADA, RESERVADA) de todas las mesas del salon.", "Alta"),
                    ("RF-ME-10", "Unir mesas: agrupar dos o mas mesas para atender grupos grandes.", "Media"),
                    ("RF-ME-11", "Separar mesas: desagrupar mesas que estaban unidas.", "Media"),
                    ("RF-ME-12", "Liberar mesa: marcar mesa como disponible despues de que el cliente se retira.", "Alta"),
                ]
            },
            {
                "titulo": "Consultas y Notificaciones",
                "items": [
                    ("RF-ME-13", "Consultar productos y menu: ver catalogo completo con precios, descripcion e imagenes.", "Alta"),
                    ("RF-ME-14", "Recibir notificaciones: alertas de nuevos pedidos QR, pedidos listos para servir y cambios en pedidos.", "Alta"),
                ]
            },
        ]
    },
    {
        "nombre": "ALMACENERO",
        "casos_uso": [
            "Gestionar inventario",
            "Gestionar kardex",
            "Gestionar produccion",
            "Gestionar compras y solicitudes",
        ],
        "modulos": [
            {
                "titulo": "Gestion de Inventario",
                "items": [
                    ("RF-AL-01", "Crear inventario: registrar un producto o insumo en el inventario de su sede con stock inicial.", "Alta"),
                    ("RF-AL-02", "Editar inventario: actualizar stock, precios y otros datos del inventario de su sede.", "Alta"),
                    ("RF-AL-03", "Listar inventario: consultar el inventario con filtros por sede, nombre, tipo y alerta de stock minimo.", "Alta"),
                    ("RF-AL-04", "Ver detalle de inventario: consultar informacion completa de un item de inventario por ID.", "Alta"),
                    ("RF-AL-05", "Porcionar inventario: dividir una unidad de inventario en porciones mas pequenas.", "Media"),
                    ("RF-AL-06", "Registrar entrada de productos: ingresar productos al inventario generando movimiento en el kardex.", "Alta"),
                    ("RF-AL-07", "Registrar salida de productos: egresar productos del inventario generando movimiento en el kardex.", "Alta"),
                ]
            },
            {
                "titulo": "Gestion de Kardex y Movimientos",
                "items": [
                    ("RF-AL-08", "Ver movimientos de kardex: consultar historial con filtros por sede, fechas y tipo de movimiento.", "Alta"),
                    ("RF-AL-09", "Registrar merma de insumo: reportar perdida de insumo especificando cantidad y motivo.", "Alta"),
                    ("RF-AL-10", "Registrar merma de receta completa: reportar perdida de producto terminado descontando insumos automaticamente.", "Alta"),
                    ("RF-AL-11", "Registrar traspaso entre sedes: enviar productos de su sede a otra, generando doble asiento en kardex.", "Alta"),
                    ("RF-AL-12", "Registrar compra directa: ingresar compra de insumo con proveedor, costo y comprobante, actualizando inventario y kardex.", "Alta"),
                ]
            },
            {
                "titulo": "Produccion y Solicitudes",
                "items": [
                    ("RF-AL-13", "Gestionar ordenes de produccion: crear ordenes y cambiar su estado a COMPLETADO.", "Alta"),
                    ("RF-AL-14", "Gestionar solicitudes de inventario: ver solicitudes pendientes de cajeros, aprobar o rechazar y generar ordenes de produccion.", "Alta"),
                    ("RF-AL-15", "Recibir notificaciones: alertas de stock bajo, nuevas solicitudes y cambios en ordenes de produccion.", "Media"),
                ]
            },
        ]
    },
    {
        "nombre": "COCINERO",
        "casos_uso": [
            "Gestionar comandas de cocina",
        ],
        "modulos": [
            {
                "titulo": "Gestion de Comandas de Cocina",
                "items": [
                    ("RF-CO-01", "Ver comandas pendientes: consultar en tiempo real los pedidos de cocina pendientes con tiempo transcurrido.", "Alta"),
                    ("RF-CO-02", "Ver detalle de comanda: consultar productos, cantidades, observaciones y numero de mesa.", "Alta"),
                    ("RF-CO-03", "Iniciar preparacion: marcar un plato como EN_PREPARACION.", "Alta"),
                    ("RF-CO-04", "Marcar plato como LISTO: indicar que el plato esta terminado; el sistema notifica al mesero.", "Alta"),
                    ("RF-CO-05", "Reportar sin stock: marcar producto como SIN_STOCK si faltan insumos; notifica al almacen.", "Alta"),
                    ("RF-CO-06", "Cambiar estado de detalle: actualizar estado de cada plato individualmente.", "Alta"),
                ]
            },
            {
                "titulo": "Mermas, Produccion y Consultas",
                "items": [
                    ("RF-CO-07", "Registrar merma de insumo: reportar perdida de insumo de cocina con cantidad y motivo.", "Alta"),
                    ("RF-CO-08", "Registrar merma de receta: reportar perdida de plato preparado descontando insumos automaticamente.", "Media"),
                    ("RF-CO-09", "Crear orden de produccion: registrar ordenes para preparaciones masivas.", "Alta"),
                    ("RF-CO-10", "Cambiar estado de orden de produccion: actualizar estado a COMPLETADO; el sistema descuenta insumos.", "Alta"),
                    ("RF-CO-11", "Consultar inventario: verificar stock de insumos disponibles en su sede.", "Media"),
                    ("RF-CO-12", "Consultar productos: ver catalogo de productos y sus recetas.", "Media"),
                    ("RF-CO-13", "Recibir notificaciones en tiempo real: nuevos pedidos, cambios de estado y stock bajo de insumos.", "Alta"),
                ]
            },
        ]
    },
    {
        "nombre": "BARRISTA",
        "casos_uso": [
            "Gestionar comandas de barra",
        ],
        "modulos": [
            {
                "titulo": "Gestion de Comandas de Barra",
                "items": [
                    ("RF-BA-01", "Ver comandas de barra pendientes: consultar en tiempo real pedidos de barra con tiempo transcurrido.", "Alta"),
                    ("RF-BA-02", "Ver detalle de comanda: consultar productos, cantidades y observaciones del cliente o mesero.", "Alta"),
                    ("RF-BA-03", "Iniciar preparacion: marcar una bebida como EN_PREPARACION.", "Alta"),
                    ("RF-BA-04", "Marcar bebida como LISTA: indicar que la bebida esta preparada; notifica al mesero.", "Alta"),
                    ("RF-BA-05", "Reportar sin stock: marcar producto como SIN_STOCK si no hay insumos; notifica al almacen.", "Alta"),
                    ("RF-BA-06", "Cambiar estado de detalle: actualizar estado de productos individuales del pedido.", "Alta"),
                ]
            },
            {
                "titulo": "Mermas, Produccion y Consultas",
                "items": [
                    ("RF-BA-07", "Registrar merma de insumo: reportar perdida de insumo de barra con cantidad y motivo.", "Alta"),
                    ("RF-BA-08", "Registrar merma de receta: reportar perdida de bebida preparada descontando insumos automaticamente.", "Media"),
                    ("RF-BA-09", "Crear orden de produccion: registrar ordenes para preparaciones de barra en linea.", "Alta"),
                    ("RF-BA-10", "Cambiar estado de orden de produccion: actualizar estado a COMPLETADO; descuenta insumos automaticamente.", "Alta"),
                    ("RF-BA-11", "Consultar inventario: verificar stock de insumos disponibles en su sede.", "Media"),
                    ("RF-BA-12", "Consultar productos: ver catalogo de productos con precios y descripciones.", "Media"),
                    ("RF-BA-13", "Recibir notificaciones en tiempo real: nuevos pedidos a barra y stock bajo de insumos.", "Alta"),
                ]
            },
        ]
    },
    {
        "nombre": "CLIENTE (MENU PUBLICO)",
        "casos_uso": [
            "Escanear QR y hacer pedido",
        ],
        "modulos": [
            {
                "titulo": "Menu Digital y Pedido desde Mesa",
                "items": [
                    ("RF-CL-01", "Escanear codigo QR de la mesa para acceder al menu digital de la sede.", "Alta"),
                    ("RF-CL-02", "Visualizar menu digital: consultar categorias, productos, imagenes, descripciones y precios sin autenticacion.", "Alta"),
                    ("RF-CL-03", "Realizar pedido desde mesa: identificarse, seleccionar productos, agregar al carrito y confirmar.", "Alta"),
                    ("RF-CL-04", "Personalizar producto al agregarlo al carrito mediante opciones especiales.", "Alta"),
                    ("RF-CL-05", "Autenticarse opcionalmente para acceder al historial de pedidos y datos personales.", "Baja"),
                ]
            },
        ]
    },
    {
        "nombre": "REPARTIDOR",
        "casos_uso": [
            "Trasladar productos",
        ],
        "modulos": [
            {
                "titulo": "Ubicacion en Tiempo Real y Traslados",
                "items": [
                    ("RF-RE-01", "Enviar ubicacion en tiempo real: reportar coordenadas periodicamente durante el traslado de productos entre sedes.", "Alta"),
                    ("RF-RE-02", "Ver mi ubicacion: consultar la ultima ubicacion registrada.", "Media"),
                ]
            },
            {
                "titulo": "Consultas y Notificaciones",
                "items": [
                    ("RF-RE-03", "Consultar productos: ver catalogo de productos para conocer lo que debe trasladar entre sedes.", "Media"),
                    ("RF-RE-04", "Consultar sedes: ver las sedes del sistema para identificar puntos de origen y destino de los traslados.", "Media"),
                    ("RF-RE-05", "Recibir notificaciones: alertas de nuevos traslados asignados, cambios de estado y actualizaciones del sistema.", "Alta"),
                ]
            },
        ]
    },
]

# ═══════════════════════════════════════════════════════════════════
# GENERACIÓN DE DOCUMENTOS
# ═══════════════════════════════════════════════════════════════════

def generar_documento(rol):
    doc = Document()
    configurar_documento(doc)

    # ── TÍTULO ──
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run('REQUERIMIENTOS FUNCIONALES')
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = AZUL_TITULO

    p = doc.add_paragraph()
    r = p.add_run(f'Perfil: {rol["nombre"]}')
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = AZUL_MODULO

    add_separator(doc)

    # ── CASOS DE USO ──
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run('Casos de Uso del Sistema')
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = AZUL_MODULO

    for cu in rol["casos_uso"]:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f'  {cu}')
        r.font.size = Pt(11)
        r.font.color.rgb = NEGRO

    add_separator(doc)

    # ── LEYENDA DE PRIORIDAD ──
    p = doc.add_paragraph()
    r = p.add_run('Leyenda de prioridad: ')
    r.font.size = Pt(10)
    r.font.color.rgb = GRIS
    for label, color in [('Alta', ROJO), ('Media', NARANJA), ('Baja', GRIS)]:
        r = p.add_run(f'● {label}  ')
        r.font.size = Pt(10)
        r.font.color.rgb = color
        r.bold = True

    add_separator(doc)

    # ── MÓDULOS ──
    for i, modulo in enumerate(rol["modulos"], 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(f'{i}. {modulo["titulo"]}')
        r.bold = True
        r.font.size = Pt(14)
        r.font.color.rgb = AZUL_MODULO

        for codigo, descripcion, prioridad in modulo["items"]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(1.5)
            p.paragraph_format.space_after = Pt(3)

            r = p.add_run(f'{codigo} ')
            r.bold = True
            r.font.size = Pt(11)
            r.font.color.rgb = NEGRO

            r = p.add_run(f'[{prioridad}]')
            r.bold = True
            r.font.size = Pt(9)
            r.font.color.rgb = prioridad_color(prioridad)

            r = p.add_run(f'  {descripcion}')
            r.font.size = Pt(11)
            r.font.color.rgb = NEGRO

        add_separator(doc)

    # ── GUARDAR ──
    output_dir = os.path.dirname(os.path.abspath(__file__))
    nombre_archivo = f"REQUERIMIENTOS_{rol['nombre'].replace(' ', '_').replace('(', '').replace(')', '')}.docx"
    filepath = os.path.join(output_dir, nombre_archivo)
    doc.save(filepath)
    total_rf = sum(len(m['items']) for m in rol['modulos'])
    print(f"  -> GENERADO: {nombre_archivo} ({len(rol['casos_uso'])} casos de uso, {len(rol['modulos'])} modulos, {total_rf} RFs)")
    return filepath


def main():
    print("Generando documentos WORD de Requerimientos Funcionales...")
    print("=" * 60)

    total_rf = 0
    total_cu = 0
    for rol in ROLES:
        print(f"  {rol['nombre']}...")
        generar_documento(rol)
        total_rf += sum(len(m['items']) for m in rol['modulos'])
        total_cu += len(rol['casos_uso'])

    print("=" * 60)
    print(f"Listo! {len(ROLES)} documentos generados con {total_cu} casos de uso y {total_rf} requerimientos funcionales en total.")

if __name__ == "__main__":
    main()

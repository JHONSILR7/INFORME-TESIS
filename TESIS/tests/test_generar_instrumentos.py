from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
SHEETS = [
    "Guía", "VI-1A Requisitos", "VI-1B Pruebas", "VI-2 Desempeño",
    "VI-3A Transacciones", "VI-3B Comprobantes", "VI-4 Seguridad",
    "VD-1 Pedidos", "VD-2A Stock", "VD-2B Solicitudes", "VD-2C Movimientos",
    "VD-3A Órdenes", "VD-3B Etapas", "VD-4 Cierres",
]
INDICATORS = [
    "Porcentaje de funciones requeridas que fueron implementadas",
    "Porcentaje de pruebas funcionales aprobadas",
    "Tiempo de respuesta de las operaciones principales",
    "Porcentaje de solicitudes respondidas dentro del tiempo esperado",
    "Porcentaje de transacciones realizadas sin errores",
    "Porcentaje de comprobantes electrónicos aceptados por SUNAT",
    "Porcentaje de permisos por rol aplicados correctamente",
    "Porcentaje de accesos no autorizados bloqueados",
    "Tiempo promedio de atención de pedidos",
    "Porcentaje de pedidos entregados correctamente",
    "Porcentaje de pedidos con problemas",
    "Porcentaje de productos con stock correcto",
    "Porcentaje de solicitudes con falta de stock",
    "Porcentaje de movimientos con registro completo",
    "Porcentaje de órdenes de producción completadas",
    "Porcentaje de órdenes vencidas y pendientes",
    "Porcentaje de etapas completadas en el orden correcto",
    "Diferencia promedio de caja",
    "Porcentaje de cierres sin diferencias",
    "Tiempo promedio de entrega del cierre a tesorería",
]
HEADERS = {
    "VD-1 Pedidos": ["Etapa", "Sede", "Pedido ID", "F/H inicio", "F/H entrega",
        "Estado", "Productos correctos", "Cantidades correctas", "Problema",
        "Evidencia", "Minutos atención", "Entregado correctamente", "Pedido con problema"],
    "VD-2A Stock": ["Etapa", "Sede", "Producto ID", "Unidad", "Stock sistema",
        "Stock físico", "Evidencia", "Stock correcto"],
    "VD-2B Solicitudes": ["Etapa", "Sede", "Solicitud ID", "Producto ID", "Unidad",
        "Cantidad solicitada", "Cantidad disponible al momento", "Evidencia", "Falta de stock"],
    "VD-2C Movimientos": ["Etapa", "Sede", "Movimiento ID",
        "Cantidad registrada", "Fecha registrada", "Motivo/documento", "Evidencia", "Registro completo"],
    "VD-3A Órdenes": ["Etapa", "Sede", "Orden ID", "Fecha de corte", "Fecha requerida",
        "Estado", "Evidencia", "Completada", "Vencida y pendiente"],
    "VD-3B Etapas": ["Etapa", "Sede", "Orden ID", "Etapa de producción", "Posición esperada",
        "Posición registrada", "Orden correcto", "Evidencia"],
    "VD-4 Cierres": ["Etapa", "Sede", "Cierre ID", "Monto esperado (S/)", "Monto declarado (S/)",
        "F/H cierre", "F/H recepción tesorería", "Evidencia", "Diferencia absoluta",
        "Cierre sin diferencia", "Minutos a tesorería"],
}
COMPUTED = {
    "VI-2 Desempeño": ["Tiempo respuesta (s)", "Dentro del tiempo"],
    "VI-3B Comprobantes": ["Aceptado"],
    "VI-4 Seguridad": ["Permiso correcto", "Acceso no autorizado bloqueado"],
    "VD-1 Pedidos": ["Minutos atención", "Entregado correctamente", "Pedido con problema"],
    "VD-2A Stock": ["Stock correcto"],
    "VD-2B Solicitudes": ["Falta de stock"],
    "VD-2C Movimientos": ["Registro completo"],
    "VD-3A Órdenes": ["Completada", "Vencida y pendiente"],
    "VD-3B Etapas": ["Orden correcto"],
    "VD-4 Cierres": ["Diferencia absoluta", "Cierre sin diferencia", "Minutos a tesorería"],
}


def header(sheet):
    values = [cell.value for cell in sheet[4] if cell.value is not None]
    return {value: index + 1 for index, value in enumerate(values)}


def signature(book):
    result = {}
    for sheet in book:
        if sheet.title == "Guía":
            result[sheet.title] = tuple(tuple(cell.value for cell in row) for row in sheet.iter_rows())
            continue
        columns = header(sheet)
        result[sheet.title] = (
            tuple(columns),
            tuple((cell.coordinate, cell.value) for row in sheet.iter_rows() for cell in row if cell.data_type == "f"),
            tuple((str(rule.sqref), rule.formula1) for rule in sheet.data_validations.dataValidation),
        )
    return result


class InstrumentWorkbookTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = Path(tempfile.mkdtemp(prefix="instrumentos-", dir="/tmp/opencode"))
        cls.addClassCleanup(shutil.rmtree, cls.temp)
        shutil.copy2(ROOT / "generar_instrumentos.py", cls.temp)
        subprocess.run([sys.executable, "-B", "generar_instrumentos.py"], cwd=cls.temp, check=True,
                       capture_output=True, text=True)
        cls.generated = openpyxl.load_workbook(cls.temp / "Instrumentos-recoleccion.xlsx", data_only=False)
        cls.addClassCleanup(cls.generated.close)

    def test_exact_sheet_names_and_no_old_blocks(self):
        self.assertEqual(self.generated.sheetnames, SHEETS)
        joined = " ".join(self.generated.sheetnames).lower()
        for obsolete in ["vd-5", "planilla", "merma", "consumo", "consolidación", "lotes"]:
            self.assertNotIn(obsolete, joined)

    def test_exact_twenty_indicators_are_in_guide_and_latex(self):
        guide = "\n".join(str(cell.value) for row in self.generated["Guía"] for cell in row if cell.value)
        tex = (ROOT / "instrumentos-recoleccion.tex").read_text(encoding="utf-8")
        self.assertEqual(len(INDICATORS), 20)
        self.assertEqual(len(re.findall(r"\\indicador\{", tex)), 20)
        for name in INDICATORS:
            with self.subTest(indicator=name):
                self.assertEqual(guide.count(name), 1)
                self.assertEqual(tex.count(name), 1)

    def test_vd_headers_are_minimal_and_exact(self):
        for sheet_name, expected in HEADERS.items():
            with self.subTest(sheet=sheet_name):
                self.assertEqual(list(header(self.generated[sheet_name])), expected)

    def test_vi_uses_version_not_before_after(self):
        for name in SHEETS[1:7]:
            fields = header(self.generated[name])
            self.assertEqual(list(fields)[0], "Versión")
            self.assertNotIn("Etapa", fields)
            self.assertNotIn("Sede", fields)
            self.assertNotIn("Observador", fields)

    def test_unused_fields_are_not_collected(self):
        all_fields = {field for sheet in self.generated.worksheets[1:] for field in header(sheet)}
        for field in ["Observador", "Tipo de problema", "F/H ejecución", "Tipo"]:
            self.assertNotIn(field, all_fields)

    def test_formulas_are_green_and_fill_1000_rows(self):
        for sheet_name, fields in COMPUTED.items():
            sheet = self.generated[sheet_name]
            columns = header(sheet)
            for field in fields:
                with self.subTest(sheet=sheet_name, field=field):
                    first = sheet.cell(5, columns[field])
                    last = sheet.cell(1004, columns[field])
                    self.assertEqual(first.data_type, "f")
                    self.assertEqual(last.data_type, "f")
                    self.assertEqual(first.fill.fgColor.rgb, "FFE2F0D9")

    def test_key_formula_contracts(self):
        cases = [
            ("VI-2 Desempeño", "Tiempo respuesta (s)", "E5>=D5"),
            ("VI-2 Desempeño", "Dentro del tiempo", "H5<=F5"),
            ("VD-1 Pedidos", "Minutos atención", "*1440"),
            ("VD-1 Pedidos", "Minutos atención", "E5>=D5"),
            ("VD-1 Pedidos", "Entregado correctamente", 'F5="Entregado completo"'),
            ("VD-2A Stock", "Stock correcto", "E5=F5"),
            ("VD-2B Solicitudes", "Falta de stock", "G5<F5"),
            ("VD-2C Movimientos", "Registro completo", 'AND(D5="S",E5="S",F5="S")'),
            ("VD-3A Órdenes", "Vencida y pendiente", "D5>E5"),
            ("VD-3B Etapas", "Orden correcto", "E5=F5"),
            ("VD-4 Cierres", "Diferencia absoluta", "ABS(E5-D5)"),
            ("VD-4 Cierres", "Minutos a tesorería", "*1440"),
            ("VD-4 Cierres", "Minutos a tesorería", "G5>=F5"),
        ]
        for sheet_name, field, fragment in cases:
            with self.subTest(sheet=sheet_name, field=field):
                sheet = self.generated[sheet_name]
                self.assertIn(fragment, sheet.cell(5, header(sheet)[field]).value)

        orders = self.generated["VD-3A Órdenes"]
        for field in ["Completada", "Vencida y pendiente"]:
            self.assertIn('F5="Cancelada"', orders.cell(5, header(orders)[field]).value)

    def test_all_sheets_offer_1000_capture_rows(self):
        for sheet in self.generated.worksheets[1:]:
            with self.subTest(sheet=sheet.title):
                self.assertEqual(sheet.auto_filter.ref.split(":")[-1][1:], "1004")

    def test_lists_dates_and_guide(self):
        for sheet in self.generated.worksheets[1:]:
            for rule in sheet.data_validations.dataValidation:
                self.assertEqual(rule.type, "list")
                area = next(iter(rule.sqref))
                self.assertEqual((area.min_row, area.max_row), (5, 1004))
            for field, column in header(sheet).items():
                if ("F/H" in field or field.startswith("Fecha")) and field != "Fecha registrada":
                    self.assertEqual(sheet.cell(5, column).number_format, "dd/mm/yyyy hh:mm:ss")
        guide = "\n".join(str(cell.value) for row in self.generated["Guía"] for cell in row if cell.value)
        for term in ["S = sí", "N = no", "NE = no evaluable", "dd/mm/aaaa hh:mm:ss",
                     "columnas verdes", "observación directa", "promedio", "percentil 95"]:
            self.assertIn(term.lower(), guide.lower())

    def test_published_xlsx_matches_regeneration(self):
        published = openpyxl.load_workbook(ROOT / "Instrumentos-recoleccion.xlsx", data_only=False)
        self.addCleanup(published.close)
        self.assertEqual(signature(published), signature(self.generated))


if __name__ == "__main__":
    unittest.main()

"""Pruebas del importador: python3 herramientas/probar_importador.py"""
import pathlib, sys, tempfile, unittest, zipfile
sys.path.insert(0, str(pathlib.Path(__file__).parent))
import importar_productos as imp

CAB = {2: "Código", 5: "Nombre del Producto", 12: "Laboratorio", 16: "Grupo", 20: "Precio Costo", 24: "Precio Venta", 28: "Existencia", 32: "Registro Sanitario"}
def fila(cod, nom, grupo, precio, stock, reg=""):
    return {k: v for k, v in {2: cod, 5: nom, 12: "LAB X", 16: grupo, 20: 111.0, 25: precio, 29: stock, 32: reg}.items() if v != ""}

class Pruebas(unittest.TestCase):
    def test_numeros(self):
        for v, e in [("12.500,00", 12500), ("12,500.00", 12500), ("$ 12.500", 12500), ("1.250.000", 1250000), (12500.0, 12500), ("950", 950), ("950,50", 950.5), ("", None), ("N/A", None)]:
            self.assertEqual(imp.numero(v), e, v)

    def test_informe(self):
        filas = [{1: "JCDE ORION"}, CAB,
            fila(10.0, "PAÑALES E3", "BEBES", "32.900,00", 40.0), fila("11", "JABON", "ASEO", 4500.0, 2.0),
            CAB,  # segunda página
            fila("12", "MEDICINA A", "MEDICAMENTOS", 8000.0, 5.0, "INVIMA 2015M-0001"), fila("13", "MEDICINA B", "MEDICAMENTOS", 3000.0, "", "INVIMA 2016M-0002"),
            fila("14", "CLONAZEPAM 2MG", "MEDICAMENTOS", 9000.0, 5.0), fila("15", "COSA RARA", "XYZ", 100.0, 1.0),
            fila("16", "SIN PRECIO", "ASEO", 0.0, 1.0), fila("11", "JABON", "ASEO", 4500.0, 2.0), fila("17", "NEGATIVO", "ASEO", 100.0, -4.0),
            fila("18", "OCULTO", "ASEO", 100.0, 1.0, "INVIMA 2019M-0003"), {5: "Total productos", 25: 99999.0}]
        prods, fuera, _ = imp.procesar(filas, {"13"})
        p = {x["c"]: x for x in prods}
        self.assertEqual(set(p), {"10", "11", "12", "13", "17", "18"})
        self.assertEqual((p["10"]["p"], p["10"]["m"], p["10"]["k"]), (32900, 10, "bebe"))
        self.assertEqual((p["11"]["m"], p["11"]["u"]), (2, 1))
        self.assertEqual(p["12"]["f"], 1); self.assertNotIn("f", p["13"]); self.assertEqual(p["13"]["m"], 0)
        self.assertEqual(p["17"]["m"], 0)
        self.assertEqual((p["18"]["k"], p["18"]["f"]), ("medicamentos", 1))  # el registro manda sobre el grupo
        self.assertNotIn("111", str(prods))  # nunca sale el costo
        self.assertEqual({k: len(v) for k, v in fuera.items()}, {"sin precio": 1, "control especial": 1, "sin clasificar": 1, "código repetido": 1})

    def test_sin_encabezado(self):
        with self.assertRaises(SystemExit): imp.procesar([{1: "a", 2: "b", 3: "c", 4: "d"}])

    def test_solo_costo_no_sirve_como_precio(self):
        self.assertIsNone(imp.encabezado({1: "Codigo", 2: "Nombre", 3: "Precio Costo"}))

    def test_xlsx(self):
        with tempfile.TemporaryDirectory() as t:
            r = t + "/a.xlsx"; n = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
            with zipfile.ZipFile(r, "w") as z:
                z.writestr("xl/sharedStrings.xml", f"<sst {n}><si><r><t>Cód</t></r><r><t>igo</t></r></si></sst>")
                z.writestr("xl/worksheets/Sheet1.xml", f'<worksheet {n}><sheetData><row><c r="B1" t="s"><v>0</v></c><c r="AA1"><v>5.5</v></c><c r="AB1"/></row></sheetData></worksheet>')
            self.assertEqual(list(imp.leer_xlsx(r)), [{2: "Código", 27: 5.5}])

unittest.main()

#!/usr/bin/env python3
"""Convierte el informe de productos de JCDE ORION (.xlsx o .csv) en datos/productos.json.

Uso:  python3 herramientas/importar_productos.py INFORME.xlsx [--fecha AAAA-MM-DD] [--salida datos/productos.json]

- No publica costos ni cantidades exactas: solo disponible / pocas unidades / agotado.
- No publica medicamentos de control especial, productos sin precio ni los que no logra clasificar.
- Un medicamento se trata como "con fórmula" salvo que el informe diga venta libre o que su
  código esté en herramientas/venta_libre.txt (un código por línea).
Lee el XML del .xlsx directamente porque los archivos de ORION (Crystal Reports) traen estilos dañados.
"""
import argparse, csv, datetime, json, pathlib, re, sys, unicodedata, zipfile
import xml.etree.ElementTree as ET

AQUI = pathlib.Path(__file__).resolve().parent
POCAS, MAXIMO = 3, 10   # "pocas unidades" hasta 3; máximo 10 de cada producto por pedido

def plano(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    return re.sub(r"\s+", " ", "".join(c for c in s if not unicodedata.combining(c)).lower()).strip()

# campo: patrones del encabezado, del más específico al más general
CAMPOS = {
    "codigo":    [r"^cod(igo)?( interno| producto| articulo)?\.?$", r"^(referencia|plu|ref\.?)$", r"barras"],
    "nombre":    [r"^(nombre|descripcion|producto|articulo)\b"],
    "lab":       [r"laboratorio", r"\bmarca\b", r"fabricante"],
    "grupo":     [r"categoria", r"\bgrupo\b", r"\blinea\b", r"clasificacion", r"familia"],
    "precio":    [r"precio.*(venta|publico|unidad|unitario)", r"^(pvp|p\. ?venta|vr\.? ?venta|valor venta)", r"^precio( 1)?$"],
    "stock":     [r"existencia", r"\bstock\b", r"\bsaldo\b", r"disponible", r"^cant(idad)?\.?$"],
    "registro":  [r"registro|invima|reg\.? ?san"],
    "venta":     [r"(tipo|condicion).*venta", r"formula"],
}
NO_USAR = re.compile(r"costo|compra|proveedor|utilidad|margen")
CONTROL = re.compile(r"\b(alprazolam|bromazepam|clobazam|clonazepam|diazepam|lorazepam|midazolam|triazolam|zolpidem|zopiclona|"
    r"eszopiclona|fenobarbital|primidona|morfina|oxicodona|hidromorfona|hidrocodona|metadona|meperidina|fentanilo|remifentanilo|"
    r"buprenorfina|tapentadol|tramadol|codeina|metilfenidato|ketamina|misoprostol|rivotril|xanax|ativan|ritalina|concerta|tramal)\b|control especial")
GRUPOS = [  # el orden importa
    ("bebe", r"bebe|infantil|panal|tetero|lactancia|maternidad"),
    ("cosmeticos", r"cosmetic|maquillaje|belleza|dermo|capilar"),
    ("helados", r"helado|paleta"),
    ("cargadores", r"cargador|cable|celular|tecnologia|electronic"),
    ("aseo", r"aseo|higiene|cuidado personal|hogar|limpieza|oral"),
    ("medicamentos", r"medic|farma|generic|etico|comercial|otc|venta libre|drog"),
    ("otros", r"dulce|golosina|confite|bebida|alimento|snack|miscelanea|papeleria|accesorio|otros|varios"),
]

def columna(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref)[0]: n = n*26 + ord(ch) - 64
    return n

def leer_xlsx(ruta):
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with zipfile.ZipFile(ruta) as z:
        nombres = z.namelist(); textos = []
        if "xl/sharedStrings.xml" in nombres:
            textos = ["".join(t.text or "" for t in si.iter(ns+"t")) for si in ET.fromstring(z.read("xl/sharedStrings.xml"))]
        for hoja in sorted(n for n in nombres if re.fullmatch(r"xl/worksheets/[^/]+\.xml", n)):
            with z.open(hoja) as f:
                for _, el in ET.iterparse(f):
                    if el.tag != ns+"row": continue
                    fila = {}
                    for c in el.iter(ns+"c"):
                        v = c.find(ns+"v")
                        if c.get("t") == "inlineStr": val = "".join(t.text or "" for t in c.iter(ns+"t"))
                        elif v is None or v.text is None: continue
                        elif c.get("t") == "s": val = textos[int(v.text)]
                        elif c.get("t") == "str": val = v.text
                        else: val = float(v.text)   # número real de Excel
                        if str(val).strip(): fila[columna(c.get("r"))] = val
                    el.clear()
                    if fila: yield fila

def leer_csv(ruta):
    crudo = pathlib.Path(ruta).read_bytes()
    try: txt = crudo.decode("utf-8-sig")
    except UnicodeDecodeError: txt = crudo.decode("cp1252")
    sep = max(";\t,", key=txt[:5000].count)
    for f in csv.reader(txt.splitlines(), delimiter=sep):
        fila = {i: v for i, v in enumerate(f, 1) if v.strip()}
        if fila: yield fila

def encabezado(fila):
    """{campo: columna} si la fila es el encabezado del informe; si no, None."""
    limpio = {c: plano(v).rstrip(":") for c, v in fila.items() if isinstance(v, str)}
    res = {}
    for campo, patrones in CAMPOS.items():
        for p in patrones:
            hit = [c for c, t in limpio.items() if len(t) < 40 and re.search(p, t) and not NO_USAR.search(t) and c not in res.values()]
            if hit: res[campo] = hit[0]; break
    return res if {"codigo", "nombre", "precio"} <= res.keys() else None

def numero(v):
    """12.500,00 · 12,500.00 · $ 12.500 · 12500.0 -> float. None si no es un número."""
    if isinstance(v, (int, float)): return float(v)
    s = re.sub(r"[^\d.,-]", "", str(v or ""))
    if not re.search(r"\d", s): return None
    if "." in s and "," in s:
        dec = max(s.rfind("."), s.rfind(","))
        s = re.sub(r"[.,]", "", s[:dec]) + "." + s[dec+1:]
    elif re.fullmatch(r"-?\d{1,3}([.,]\d{3})+", s): s = re.sub(r"[.,]", "", s)   # separador de miles
    else: s = s.replace(",", ".")
    try: return float(s)
    except ValueError: return None

def texto(v):
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return re.sub(r"\s+", " ", str(v or "")).strip()

def clasificar(d, libres):
    """-> (categoria, requiere_formula) o None si no se puede saber."""
    grupo, reg, venta = plano(d.get("grupo")), plano(d.get("registro")), plano(d.get("venta"))
    es_med = bool(re.search(r"\d{4} ?(m|mbt|pft)-|\bpft\d", reg)) or bool(re.search(r"formula|libre|otc", venta))
    k = next((k for k, p in GRUPOS if re.search(p, grupo)), None)
    if es_med or k == "medicamentos":
        libre = d["codigo"] in libres or bool(re.search(r"libre|otc|sin formula", venta + " " + grupo))
        return "medicamentos", not libre
    return (k, False) if k else None

def procesar(filas, libres=frozenset(), fotos=None):
    fotos = fotos or {}
    cab, vistos, salida = None, set(), []
    fuera = {"sin precio": [], "control especial": [], "sin clasificar": [], "código repetido": []}
    candidatas = []
    for fila in filas:
        nueva = encabezado(fila)
        if nueva:   # ORION repite el encabezado en cada página
            cab, orden = nueva, sorted(fila); continue
        if not cab:
            if len(fila) >= 4 and len(candidatas) < 5: candidatas.append([texto(v) for v in fila.values()])
            continue
        # En los informes, el dato puede quedar unas columnas corrido: se asigna al encabezado más cercano
        d = {}
        for col, v in fila.items():
            h = min(orden, key=lambda o: abs(o - col))
            for campo, c in cab.items():
                if c == h and campo not in d: d[campo] = v
        if "codigo" not in d or "nombre" not in d: continue
        d = {c: (v if c in ("precio", "stock") else texto(v)) for c, v in d.items()}
        if not re.search(r"\d", d["codigo"]): continue
        nombre, precio = d["nombre"], numero(d.get("precio"))
        ficha = f'{d["codigo"]} {nombre}'
        if d["codigo"] in vistos: fuera["código repetido"].append(ficha); continue
        vistos.add(d["codigo"])
        if CONTROL.search(plano(nombre + " " + d.get("grupo", "") + " " + d.get("venta", ""))): fuera["control especial"].append(ficha); continue
        if not precio or precio <= 0: fuera["sin precio"].append(ficha); continue
        clase = clasificar(d, libres)
        if not clase: fuera["sin clasificar"].append(ficha); continue
        # Sin columna de existencias todo sale disponible; con columna, una celda vacía cuenta como agotado
        hay = (numero(d.get("stock")) or 0) if "stock" in cab else MAXIMO
        p = {"c": d["codigo"], "n": nombre, "k": clase[0], "p": round(precio), "m": int(max(0, min(hay, MAXIMO)))}
        if d.get("lab"): p["l"] = d["lab"]
        if 0 < p["m"] <= POCAS: p["u"] = 1
        if d.get("registro"): p["r"] = re.sub(r"(?i)^(reg(istro)?\.? ?(san(itario)?)?\.?:? ?)", "", d["registro"])
        if clase[1]: p["f"] = 1
        if d["codigo"] in fotos: p["i"] = fotos[d["codigo"]]
        salida.append(p)
    if not cab:
        sys.exit("No encontré el encabezado (necesito código, nombre y precio de venta). Filas parecidas:\n" + "\n".join(map(str, candidatas)))
    return salida, fuera, cab

def main():
    a = argparse.ArgumentParser(); a.add_argument("informe"); a.add_argument("--fecha", default=datetime.date.today().isoformat())
    a.add_argument("--salida", default=str(AQUI.parent / "datos/productos.json")); a = a.parse_args()
    datetime.date.fromisoformat(a.fecha)
    lista = AQUI / "venta_libre.txt"
    libres = {l.split("#")[0].strip() for l in lista.read_text("utf-8").splitlines()} - {""} if lista.exists() else set()
    carpeta = AQUI.parent / "img/productos"
    fotos = {f.stem: f.name for f in carpeta.glob("*") if f.suffix.lower() in (".jpg", ".png", ".webp")}
    filas = leer_csv(a.informe) if a.informe.lower().endswith(".csv") else leer_xlsx(a.informe)
    prods, fuera, cab = procesar(filas, libres, fotos)
    if not prods: sys.exit("El informe no dejó ningún producto para publicar.")
    pathlib.Path(a.salida).write_text(json.dumps({"fecha": a.fecha, "productos": prods}, ensure_ascii=False, separators=(",", ":")), "utf-8")
    print(f"{len(prods)} productos publicados · {sum(1 for p in prods if not p['m'])} agotados · {sum(1 for p in prods if p.get('f'))} con fórmula")
    print("Columnas usadas:", ", ".join(cab))
    if "stock" not in cab: print("AVISO: el informe no trae existencias; todo sale como disponible.")
    sin = [p for p in prods if p["k"] == "medicamentos" and not p.get("r")]
    if sin: print(f"AVISO: {len(sin)} medicamentos sin registro sanitario; la Resolución 1896 de 2023 exige mostrarlo.")
    for motivo, l in fuera.items():
        if l: print(f"No publicados, {motivo}: {len(l)}. Ej.: " + " | ".join(l[:5]))

if __name__ == "__main__": main()

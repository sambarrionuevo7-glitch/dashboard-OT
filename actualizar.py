"""Lee el Excel de OT (hoja 'Listado HH') y genera index.html con los datos incluidos.

Uso:   python actualizar.py "PROGRAMA MANTENCION.xlsx"
Si no indicas archivo, usa 'PROGRAMA MANTENCION.xlsx' en esta carpeta.
Requiere:  pip install openpyxl   y el archivo plantilla.html en la misma carpeta.
"""
import collections, datetime, json, os, re, sys

try:
    import openpyxl
except ImportError:
    sys.exit("Falta openpyxl. Ejecuta:  pip install openpyxl")

carpeta = os.path.dirname(os.path.abspath(__file__))
archivo = sys.argv[1] if len(sys.argv) > 1 else "PROGRAMA MANTENCION.xlsx"
if not os.path.exists(archivo):
    sys.exit(f"No encuentro el archivo: {archivo}")
plantilla = os.path.join(carpeta, "plantilla.html")
if not os.path.exists(plantilla):
    sys.exit("Falta plantilla.html en la misma carpeta que actualizar.py")

wb = openpyxl.load_workbook(archivo, read_only=True, data_only=True)
if "Listado HH" not in wb.sheetnames:
    sys.exit("El archivo no tiene la hoja 'Listado HH'.")

PLANTA = {"MECANA", "ELECTRIA", "LUBRICAR", "PREDICT", "EXMECANA", "INSTRUMA"}
MINA = {"MECANICO", "ELECTRIC", "LUBRICAM", "PREDIMIN"}
ULTIMAS = 6   # revisiones con detalle por OT

def tipo(t):
    t = t.lower()
    if re.search(r"\blub", t): return "Lubricación"
    if re.search(r"termo|pred|vibra|ultras|analisis", t): return "Predictivo"
    if re.search(r"ins[pn]|inps", t): return "Inspección"
    if re.search(r"mant|prev|cambio|revis", t): return "Mant. preventiva"
    return "Otra"

def frecuencia(t):
    t = t.lower()
    for k, v in [("semestral", "Semestral"), ("trimestral", "Trimestral"), ("bimensual", "Bimensual"),
                 ("quinc", "Quincenal"), ("mensual", "Mensual"), ("anual", "Anual"), ("sem", "Semanal")]:
        if k in t:
            return v
    return "Sin frecuencia"

def estado(status_sistema):
    # CTEC = finalizada; NOTI o NOPT (sin CTEC) = ejecutada; el resto = sin ejecución
    s = status_sistema or ""
    if "CTEC" in s: return "Finalizada"
    if "NOTI" in s or "NOPT" in s: return "Ejecutada"
    return "Sin ejecución"

def zona(grupo, empl):
    if grupo in MINA: return "MINA"
    if grupo in PLANTA: return "PLANTA"
    return "MINA" if empl == "MINA" else "PLANTA"

def fecha(x):
    return x.strftime("%Y-%m-%d") if hasattr(x, "strftime") else ""

# Posiciones de columna (desde 0), iguales al layout de 'Listado OT':
# 1 Equipo, 3 Denominación (área), 4 Texto breve, 5 Fe.inic.extrema, 13 Status sistema,
# 14 Prioridad, 15 Pto.tbjo.resp. (grupo ejecutor), 22 Emplazamiento, 24 Revisión
conteo = collections.Counter()
detalle = []
for r in wb["Listado HH"].iter_rows(min_row=2, values_only=True):
    if len(r) < 25 or not re.fullmatch(r"SEM\d{4}", str(r[24])):
        continue
    texto, grupo = r[4] or "", r[15] or ""
    z, e = zona(grupo, r[22]), estado(r[13])
    conteo[(r[24], z, grupo or "Sin grupo", tipo(texto), frecuencia(texto), e)] += 1
    detalle.append([r[24], z, str(r[0]), r[1] or "", r[3] or "", texto, grupo, str(r[14] or ""), fecha(r[5]), e, r[13] or ""])

if not conteo:
    sys.exit("No encontré OT con revisión tipo SEM4826 en la hoja Listado HH.")

orden = lambda rev: (rev[5:7], rev[3:5])           # año, semana
revs = sorted({k[0] for k in conteo}, key=orden)
totales = collections.Counter()
for k, n in conteo.items():
    totales[k[0]] += n
grandes = [r for r in revs if totales[r] >= 50]
defecto = grandes[-1] if grandes else revs[-1]
con_lista = revs[-ULTIMAS:]
data = {
    "generado": datetime.date.today().isoformat(),
    "archivo": os.path.basename(archivo),
    "anio": 2000 + int(revs[-1][5:7]),
    "revisiones": revs,
    "defecto": defecto,
    "revConLista": con_lista,
    "resumen": [list(k) + [n] for k, n in sorted(conteo.items())],
    "lista": [d for d in detalle if d[0] in con_lista],
}
txt = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
html = open(plantilla, encoding="utf-8").read().replace("/*__DATA__*/null", txt, 1)
salida = os.path.join(carpeta, "index.html")
with open(salida, "w", encoding="utf-8") as f:
    f.write(html)
print(f"Listo: {sum(conteo.values())} OT, {len(revs)} revisiones, revisión inicial {defecto}. Se escribió {salida}")

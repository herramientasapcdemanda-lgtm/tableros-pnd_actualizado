# -*- coding: utf-8 -*-
"""
Valida la matriz de alineación PND y genera:
  publicado/                -> sitio público que sirve Cloudflare Pages
  visor/                    -> HTML independientes para enviar a otras áreas (privado)
  reportes/                 -> reporte de la última actualización y datos publicados

Si la validación encuentra errores, no escribe nada y termina con error:
los tableros siguen mostrando la versión anterior.
"""
import glob
import json
import os
import re
import subprocess
import sys
import unicodedata
import warnings
from datetime import datetime, timedelta, timezone

warnings.filterwarnings("ignore")
import openpyxl  # noqa: E402

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
P_MATRIZ = os.path.join(RAIZ, "matriz")
P_PLANT = os.path.join(RAIZ, "plantillas")
P_PUB = os.path.join(RAIZ, "publicado")
P_VISOR = os.path.join(RAIZ, "visor")
P_REP = os.path.join(RAIZ, "reportes")
DATOS_PREVIOS = os.path.join(P_REP, "datos_publicados.json")

PERMITIR_ESTRUCTURA = "cambio de estructura"
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
BOGOTA = timezone(timedelta(hours=-5))

errores, avisos, notas = [], [], []


# ---------------------------------------------------------------- utilidades
def nz(s):
    """Igual que nzw() del tablero: sin tildes, minúsculas, solo letras y números."""
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn").lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def txt(v):
    return "" if v is None else str(v).strip()


def nivel(v):
    v = txt(v)
    if v.startswith("Nivel dos"):
        return 2
    if v.startswith("Nivel uno"):
        return 1
    if v.startswith("Nivel cero"):
        return 0
    return None


def col_letra(c):
    s = ""
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def git(*args):
    try:
        return subprocess.run(["git", *args], cwd=RAIZ, capture_output=True, text=True, check=True).stdout.strip()
    except Exception:
        return ""


# ---------------------------------------------------------------- 1. archivo
def elegir_archivo():
    xs = [f for f in glob.glob(os.path.join(P_MATRIZ, "*.xls*"))
          if not os.path.basename(f).startswith("~$") and f.lower().endswith((".xlsx", ".xlsm"))]
    if not xs:
        return None
    if len(xs) == 1:
        return xs[0]

    def fecha(f):
        t = git("log", "-1", "--format=%ct", "--", os.path.relpath(f, RAIZ))
        return int(t) if t.isdigit() else int(os.path.getmtime(f))

    xs.sort(key=fecha, reverse=True)
    avisos.append("Hay %d archivos en la carpeta «matriz». Se usó el más reciente: «%s». "
                  "Borre los anteriores para evitar confusiones." % (len(xs), os.path.basename(xs[0])))
    return xs[0]


# ---------------------------------------------------------------- 2. lectura
def leer(ruta):
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=False)
    if "Matriz" not in wb.sheetnames:
        errores.append("El archivo no tiene la hoja «Matriz». Verifique que subió la matriz de alineación.")
        return None, None
    ws = wb["Matriz"]
    nr, nc = min(ws.max_row, 400), min(ws.max_column, 100)
    M = [[ws.cell(r, c).value for c in range(1, nc + 1)] for r in range(1, nr + 1)]
    hp = wb["Parámetros"] if "Parámetros" in wb.sheetnames else wb["Parametros"] if "Parametros" in wb.sheetnames else None
    if hp is None:
        errores.append("El archivo no tiene la hoja «Parámetros».")
        return M, None
    P = [[hp.cell(r, c).value for c in range(1, 4)] for r in range(1, min(hp.max_row, 40) + 1)]
    # Los valores deben ser JSON (fechas u otros tipos se pasan a texto)
    M = json.loads(json.dumps(M, ensure_ascii=False, default=str))
    P = json.loads(json.dumps(P, ensure_ascii=False, default=str))
    return M, P


# ---------------------------------------------------------------- 3. estructura (igual que parseMatriz del tablero)
def estructura(M):
    def cell(r, c):
        fila = M[r - 1] if 0 <= r - 1 < len(M) else []
        return fila[c - 1] if 0 <= c - 1 < len(fila) else None
    hr = None
    for r in range(1, 21):
        if txt(cell(r, 1)).startswith("Eje / bloque"):
            hr = r
            break
    if hr is None:
        errores.append("No se encontró la fila de encabezados («Eje / bloque») en la hoja «Matriz». "
                       "Puede que se hayan movido o borrado filas.")
        return None
    coops = []
    for c in range(5, len(M[hr - 1]) + 1):
        n = txt(cell(hr, c))
        if n:
            coops.append({"col": c, "name": n, "mod": txt(cell(hr + 1, c))})
    ejes, items, tend = [], [], None
    cur, tema = None, ""
    for r in range(hr + 2, len(M) + 1):
        A, B, C = txt(cell(r, 1)), txt(cell(r, 2)), txt(cell(r, 3))
        if not C and A:
            if re.match(r"^Eje \d", A) or re.match(r"^Misi[oó]n Crecer", A):
                cur = {"idx": len(ejes), "name": A}
                ejes.append(cur)
                tema = ""
            else:
                cur = None
            continue
        if not C:
            continue
        if cur:
            if B:
                tema = B
            items.append({"row": r, "eje": cur["name"], "tema": tema, "name": C})
            continue
        if C.startswith("Tendencia de las operaciones") and tend is None:
            tend = r
    return {"hr": hr, "coops": coops, "ejes": ejes, "items": items, "tend": tend, "cell": cell}


def pesos_mc(P):
    m, on = {}, False
    for row in P or []:
        a = txt(row[0] if row else None)
        b = row[1] if row and len(row) > 1 else None
        if re.match(r"^Peso de cada [ií]tem de la Misi", a, re.I):
            on = True
            continue
        if not on:
            continue
        if not a or re.match(r"^Total", a, re.I):
            break
        try:
            v = b if isinstance(b, (int, float)) else float(str(b).replace(",", "."))
            m[nz(a)] = (a, v)
        except Exception:
            errores.append("Parámetros: el peso de «%s» no es un número (%r)." % (a, b))
    return m


# ---------------------------------------------------------------- 4. validaciones
def validar(M, P, E, previo, mensaje):
    cell = E["cell"]
    if not E["coops"]:
        errores.append("No se encontraron cooperantes en la fila de encabezados. Si los nombres vienen de una fórmula, "
                       "abra el archivo en Excel, guárdelo y vuelva a subirlo.")
    if not E["ejes"] or not E["items"]:
        errores.append("No se encontraron ejes o ítems en la hoja «Matriz».")
        return

    # Nombres repetidos
    vistos = {}
    for k in E["coops"]:
        if k["name"] in vistos:
            errores.append("El cooperante «%s» aparece dos veces (columnas %s y %s)." %
                           (k["name"], col_letra(vistos[k["name"]]), col_letra(k["col"])))
        vistos[k["name"]] = k["col"]

    # Respuestas de los ítems: solo Nivel cero / uno / dos o vacío
    malos = []
    for it in E["items"]:
        for k in E["coops"]:
            v = cell(it["row"], k["col"])
            if txt(v) and nivel(v) is None:
                malos.append("%s · %s (celda %s%d): «%s»" % (k["name"], it["name"], col_letra(k["col"]), it["row"], txt(v)[:60]))
    if malos:
        errores.append("Hay %d respuestas que no son «Nivel cero», «Nivel uno» o «Nivel dos». "
                       "El tablero no las podría leer:\n" % len(malos) + "\n".join("  - " + x for x in malos[:40]) +
                       ("\n  - … y %d más" % (len(malos) - 40) if len(malos) > 40 else ""))

    # Tendencia de las operaciones
    if E["tend"]:
        for k in E["coops"]:
            v = txt(cell(E["tend"], k["col"]))
            if v and not re.match(r"^(Creciente|Estable|Decreciente)", v):
                avisos.append("Tendencia de operaciones de «%s» no reconocida: «%s»." % (k["name"], v[:60]))

    # Modalidad
    for k in E["coops"]:
        if not k["mod"]:
            avisos.append("«%s» no tiene modalidad (Bilateral / Multilateral)." % k["name"])

    # Pesos de la Misión Crecer
    wm = pesos_mc(P)
    mc_items = [it for it in E["items"] if re.match(r"^Misi[oó]n Crecer", it["eje"])]
    if mc_items:
        if not wm:
            errores.append("Parámetros: no se encontró la tabla «Peso de cada ítem de la Misión Crecer».")
        else:
            total = sum(v for _, v in wm.values())
            if abs(total - 100) > 0.001:
                errores.append("Parámetros: los pesos de la Misión Crecer suman %s y deben sumar 100." % round(total, 2))
            for it in mc_items:
                if nz(it["name"]) not in wm:
                    errores.append("El ítem de Misión Crecer «%s» no tiene peso en «Parámetros» (el nombre debe ser "
                                   "igual en las dos hojas). Sin peso, contaría como 0." % it["name"])

    # Comparación con la versión publicada
    if previo:
        Eprev = estructura(previo["M"])
        if Eprev:
            firma = lambda e: [(i["eje"], i["tema"], i["name"]) for i in e["items"]]
            antes, ahora = firma(Eprev), firma(E)
            if antes != ahora:
                sa, sb = set(antes), set(ahora)
                det = ["  - quitado: %s › %s" % (x[0], x[2]) for x in antes if x not in sb][:15] + \
                      ["  - nuevo: %s › %s" % (x[0], x[2]) for x in ahora if x not in sa][:15]
                if not det:
                    det = ["  - el orden de los ítems cambió"]
                txt_ = "Cambió la estructura de ejes, temáticas o ítems frente a la versión publicada:\n" + "\n".join(det)
                if PERMITIR_ESTRUCTURA in (mensaje or "").lower():
                    avisos.append(txt_ + "\n  (Se aceptó porque el mensaje del cambio dice «%s».)" % PERMITIR_ESTRUCTURA)
                else:
                    errores.append(txt_ + "\n  Si el cambio es intencional, vuelva a subir el archivo y escriba "
                                   "«%s» en el mensaje del cambio." % PERMITIR_ESTRUCTURA)
            con_info = lambda e: {k["name"] for k in e["coops"]
                                  if any(nivel(e["cell"](i["row"], k["col"])) is not None for i in e["items"])}
            perdidos = sorted(con_info(Eprev) - con_info(E))
            if perdidos:
                t = "Estos cooperantes tenían respuestas y ahora no aparecen o quedaron vacíos: " + ", ".join(perdidos) + "."
                if PERMITIR_ESTRUCTURA in (mensaje or "").lower():
                    avisos.append(t)
                else:
                    errores.append(t + " Si es intencional, escriba «%s» en el mensaje del cambio." % PERMITIR_ESTRUCTURA)


# ---------------------------------------------------------------- 5. cambios para el reporte
def cambios(previo, M, E):
    if not previo:
        return []
    Ep = estructura(previo["M"])
    if not Ep:
        return []
    ant = {(k["name"], i["name"]): nivel(Ep["cell"](i["row"], k["col"])) for k in Ep["coops"] for i in Ep["items"]}
    out = []
    for k in E["coops"]:
        for i in E["items"]:
            a, b = ant.get((k["name"], i["name"]), "nuevo"), nivel(E["cell"](i["row"], k["col"]))
            if a != "nuevo" and a != b:
                f = lambda x: {None: "vacío", 0: "0 · no priorizado", 1: "1 · interés", 2: "2 · formalizado"}[x]
                out.append((k["name"], i["eje"], i["name"], f(a), f(b)))
    return out


# ---------------------------------------------------------------- 6. HTML
REEMPLAZOS_PUBLICO = [
    # Oculta el panel de carga de Excel
    ("</style>", ".load{display:none!important}</style>"),
    # Arrastrar un archivo a la página no hace nada
    ("document.addEventListener('drop',e=>{e.preventDefault();const f=e.dataTransfer&&e.dataTransfer.files[0];if(f)readFile(f);});",
     "document.addEventListener('drop',e=>{e.preventDefault();});"),
    # No acepta datos externos por la dirección (?datos=...)
    ("if(/^https?:$/.test(location.protocol)){(async()=>{const src=QS.get('datos')",
     "if(false){(async()=>{const src=QS.get('datos')"),
    ("if(window.claude&&typeof window.claude.use==='function'){", "if(false){"),
]


def html(plantilla, seed):
    t = open(os.path.join(P_PLANT, plantilla), encoding="utf-8").read()
    for a, b in REEMPLAZOS_PUBLICO:
        n = t.count(a)
        if n < 1:
            raise SystemExit("La plantilla %s cambió y no se encontró el texto: %s" % (plantilla, a[:60]))
        t = t.replace(a, b, 1)
    j = lambda x: json.dumps(x, ensure_ascii=False).replace("</", "<\\/")
    assert t.count("__SEED__") == 1 and t.count("__PAGESRC__") == 1
    t = t.replace("__SEED__", j(seed), 1).replace("__PAGESRC__", "null", 1)
    # Declara la codificación para que las tildes se vean bien en cualquier servidor o al abrir el archivo
    return '<meta charset="utf-8">\n' + t


def escribir(ruta, contenido):
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    with open(ruta, "w", encoding="utf-8", newline="\n") as f:
        f.write(contenido)


# ---------------------------------------------------------------- principal
def resumen_github(texto):
    p = os.environ.get("GITHUB_STEP_SUMMARY")
    if p:
        with open(p, "a", encoding="utf-8") as f:
            f.write(texto + "\n")


def main():
    mensaje = os.environ.get("MENSAJE_COMMIT", "")
    ruta = elegir_archivo()
    if not ruta:
        t = "No hay ninguna matriz en la carpeta «matriz». No se cambió nada en los tableros."
        print(t)
        resumen_github("### " + t)
        return 0
    nombre = os.path.basename(ruta)
    print("Matriz:", nombre)

    M, P = leer(ruta)
    E = estructura(M) if M else None
    previo = json.load(open(DATOS_PREVIOS, encoding="utf-8")) if os.path.exists(DATOS_PREVIOS) else None
    if E:
        validar(M, P, E, previo, mensaje)

    ahora = datetime.now(BOGOTA)
    cuando = "%d %s %d" % (ahora.day, MESES[ahora.month - 1], ahora.year)

    if errores:
        t = ["## ❌ La matriz no se publicó", "",
             "Archivo: **%s**" % nombre, "",
             "Los tableros siguen mostrando la versión anterior. Corrija lo siguiente en el Excel y vuelva a subirlo:", ""]
        t += ["%d. %s" % (i + 1, e.replace("\n", "\n   ")) for i, e in enumerate(errores)]
        if avisos:
            t += ["", "**Avisos (no impiden publicar):**"] + ["- " + a.replace("\n", "\n  ") for a in avisos]
        salida = "\n".join(t)
        print(salida)
        resumen_github(salida)
        return 1

    seed = {"M": M, "P": P, "file": nombre, "when": cuando}
    escribir(os.path.join(P_PUB, "index.html"), html("tablero_alineacion.html", seed))
    escribir(os.path.join(P_PUB, "mision-crecer", "index.html"), html("tablero_mision_crecer.html", seed))
    escribir(os.path.join(P_PUB, "_headers"),
             "/*\n  X-Robots-Tag: noindex\n  X-Content-Type-Options: nosniff\n  Referrer-Policy: strict-origin-when-cross-origin\n  Cache-Control: no-cache\n")
    escribir(os.path.join(P_PUB, "robots.txt"), "User-agent: *\nDisallow: /\n")

    fecha_arch = ahora.strftime("%Y-%m-%d")
    for viejo in glob.glob(os.path.join(P_VISOR, "*.html")):
        os.remove(viejo)
    escribir(os.path.join(P_VISOR, "Tablero_alineacion_PND_%s.html" % fecha_arch), html("tablero_alineacion.html", seed))
    escribir(os.path.join(P_VISOR, "Tablero_Mision_Crecer_%s.html" % fecha_arch), html("tablero_mision_crecer.html", seed))

    # Reporte
    con_info = [k for k in E["coops"] if any(nivel(E["cell"](i["row"], k["col"])) is not None for i in E["items"])]
    vacios = []
    for k in con_info:
        n = sum(1 for i in E["items"] if nivel(E["cell"](i["row"], k["col"])) is None)
        if n:
            vacios.append("%s (%d)" % (k["name"], n))
    cb = cambios(previo, M, E)
    t = ["## ✅ Tableros actualizados", "",
         "- Archivo: **%s**" % nombre,
         "- Fecha: %s, %s (hora de Colombia)" % (cuando, ahora.strftime("%H:%M")),
         "- Cooperantes con información: **%d** de %d" % (len(con_info), len(E["coops"])),
         "- Ejes y bloques: %d · Ítems: %d" % (len(E["ejes"]), len(E["items"])),
         "- Cooperantes con ítems sin responder: " + (", ".join(vacios) if vacios else "ninguno"), ""]
    if previo:
        if cb:
            t += ["### Respuestas que cambiaron frente a la versión anterior (%d)" % len(cb), "",
                  "| Cooperante | Eje | Ítem | Antes | Ahora |", "|---|---|---|---|---|"]
            t += ["| %s | %s | %s | %s | %s |" % x for x in cb[:300]]
            if len(cb) > 300:
                t.append("\n… y %d cambios más." % (len(cb) - 300))
        else:
            t.append("No cambió ninguna respuesta de los ítems frente a la versión anterior.")
    if avisos:
        t += ["", "### Avisos (no impidieron publicar)"] + ["- " + a.replace("\n", "\n  ") for a in avisos]
    t += ["", "El HTML para otras áreas quedó en la carpeta «visor» del repositorio."]
    salida = "\n".join(t)
    print(salida)
    resumen_github(salida)
    escribir(os.path.join(P_REP, "ultimo_reporte.md"), salida + "\n")
    escribir(DATOS_PREVIOS, json.dumps(seed, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())

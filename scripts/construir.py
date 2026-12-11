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


def html(plantilla, seed, coop=None):
    t = open(os.path.join(P_PLANT, plantilla), encoding="utf-8").read()
    for a, b in REEMPLAZOS_PUBLICO:
        n = t.count(a)
        if n < 1:
            raise SystemExit("La plantilla %s cambió y no se encontró el texto: %s" % (plantilla, a[:60]))
        t = t.replace(a, b, 1)
    j = lambda x: json.dumps(x, ensure_ascii=False).replace("</", "<\\/")
    assert t.count("__SEED__") == 1 and t.count("__PAGESRC__") == 1
    t = t.replace("__SEED__", j(seed), 1).replace("__PAGESRC__", "null", 1)
    if coop:
        t = t.replace("</style>", CSS_COOP + "</style>", 1) + JS_COOP.replace("__COOP__", j(coop))
    # Declara la codificación para que las tildes se vean bien en cualquier servidor o al abrir el archivo
    return '<meta charset="utf-8">\n' + t


def escribir(ruta, contenido):
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    with open(ruta, "w", encoding="utf-8", newline="\n") as f:
        f.write(contenido)



# ---------------------------------------------------------------- páginas por cooperante
P_CONF = os.path.join(RAIZ, "config")
URL_BASE = "https://alineacion-pnd-apc.herramientas-apcdemanda.workers.dev"
# Filas de contexto que sí se muestran al cooperante (el resto de su columna se elimina)
FILAS_VISIBLES = {"Territorios donde se concentra",                   "¿Prioriza el trabajo con el sector privado?", "Mecanismo de cooperación principal",
                  "Otro mecanismo de cooperación (opcional)", "Tipo de actor privado",
                  "¿Cómo entrega sus recursos?", "¿Ha financiado proyectos en Colombia en los últimos 3 años?"}

CSS_COOP = ("#filters,#kpis,#secFind,#secHm,#secIt,.gtag,#secBoard .hctl,#secFicha .head .ctl,#fbar{display:none!important}"
            ".refc{overflow-x:auto}.reft{width:100%;border-collapse:collapse;font-size:14px;margin-top:6px}"
            ".reft th,.reft td{padding:7px 10px;border-bottom:1px solid rgba(127,127,127,.25);text-align:center;vertical-align:middle}"
            ".reft th{font-size:12.5px;font-weight:700}.reft td:first-child,.reft th:first-child{text-align:left}"
            ".reft tr.tot td{font-weight:700}.reft .lv{display:inline-block;padding:2px 8px;border-radius:4px;font-weight:700;font-size:12.5px}"
            ".refnav{margin-top:12px;font-size:14px}.refnav a{font-weight:700}.refnote{font-size:13px;margin-top:8px;opacity:.85}"
            "#princCoop summary{cursor:pointer;list-style:none;display:flex;align-items:center;justify-content:space-between;gap:12px}#princCoop summary::-webkit-details-marker{display:none}"
            "#princCoop summary h2{margin:0}#princCoop summary .sm{font-size:13px;font-weight:700;opacity:.75}#princCoop summary .sm::after{content:' ▾'}#princCoop details[open]>summary .sm::after{content:' ▴'}#princCoop details[open]>summary{margin-bottom:6px}"
            ".reft.mcw{width:auto;min-width:420px}.reft.mcw th{text-align:left}.reft.mcw td{text-align:right;width:70px}"
            ".ftl{margin:8px 0 4px 20px;padding:0;font-size:14px;line-height:1.55}.ftl li{margin:3px 0}"
            ".met{max-width:980px}.met h3{font-size:15px;margin:14px 0 4px}.met p{font-size:14px;line-height:1.55;margin:0 0 6px}")

CSS_NOTA = (".refc{overflow-x:auto}.reft{width:100%;border-collapse:collapse;font-size:14px;margin-top:6px}"
            ".reft th,.reft td{padding:7px 10px;border-bottom:1px solid rgba(127,127,127,.25);vertical-align:middle}"
            ".reft.mcw{width:auto;min-width:420px}.reft.mcw th{text-align:left}.reft.mcw td{text-align:right;width:70px}"
            ".met{max-width:980px}.met h3{font-size:15px;margin:14px 0 4px}.met p{font-size:14px;line-height:1.55;margin:0 0 6px}"
            "#metodoInt summary{cursor:pointer;list-style:none;display:flex;align-items:center;justify-content:space-between;gap:12px}#metodoInt summary::-webkit-details-marker{display:none}"
            "#metodoInt summary h2{margin:0}#metodoInt summary .sm{font-size:13px;font-weight:700;opacity:.75}#metodoInt summary .sm::after{content:' ▾'}#metodoInt details[open]>summary .sm::after{content:' ▴'}#metodoInt details[open]>summary{margin-bottom:6px}")


def con_nota(doc, nota):
    """Agrega la nota metodológica, como desplegable, antes de «Hallazgos principales» del tablero general."""
    cab = '<section class="card col" id="metodoCoop"><div class="head"><div class="t"><h2>Nota metodológica</h2></div></div><div class="met">'
    nota = nota.replace(cab, '<section class="card" id="metodoInt"><details><summary><h2>Nota metodológica</h2><span class="sm">Ver</span></summary><div class="met">', 1)
    nota = nota[:nota.rfind("</section>")] + "</details></section>"
    doc = doc.replace("</style>", CSS_NOTA + "</style>", 1)
    for marca in ('<section class="card col" id="secFind"', '<footer id="foot">'):
        i = doc.find(marca)
        if i >= 0:
            return doc[:i] + nota + doc[i:]
    return doc

JS_COOP = """<script>(function(){var C=__COOP__;
function sel(id){var s=document.getElementById(id);if(!s)return;var o=[].slice.call(s.options).find(function(o){return o.text===C.name});if(o&&s.value!==o.value){s.value=o.value;s.dispatchEvent(new Event('change',{bubbles:true}));}}
var RX=/Incidencia|Declaraciones|Factores|Cambios de prioridades|Oportunidad|Tendencia|Instrumento formal|Nombre y vigencia|Antecedentes/;
function clean(){var fp=document.querySelector('#secFicha .head p');if(fp)fp.textContent=C.tipo==='m'?'Detalle de '+C.name+' por componente de la Misión Crecer.':'Detalle de '+C.name+' por eje y temática.';
 var f=document.getElementById('ficha');if(!f)return;
 f.querySelectorAll('.st').forEach(function(st){var sp=st.querySelector('span');if(sp&&(/Posici|Tendencia/.test(sp.textContent)||(C.tipo==='m'&&/Alineación con el PND/.test(sp.textContent))))st.remove();});
 f.querySelectorAll('dl.ctx dt').forEach(function(dt){if(RX.test(dt.textContent)){var dd=dt.nextElementSibling;if(dd&&dd.tagName==='DD')dd.remove();dt.remove();}});
 f.querySelectorAll('span').forEach(function(sp){if(sp.childElementCount===0&&sp.textContent.indexOf(' · el escritorio ve oportunidad aquí')>=0)sp.textContent=sp.textContent.replace(' · el escritorio ve oportunidad aquí','');});}
function scrub(){var R=/El escritorio[^·]*·\s*/g;var w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT,null);var n;while((n=w.nextNode())){if(/escritorio/i.test(n.nodeValue)){var v=n.nodeValue.replace(R,'');if(/escritorio/i.test(v))v='';if(v!==n.nodeValue)n.nodeValue=v;}}}
function foot(){scrub();var sr=document.getElementById('src');if(sr&&sr.textContent!==C.pie)sr.textContent=C.pie;var ft=document.getElementById('foot');if(ft){[].slice.call(ft.children).forEach(function(d){if(/Sin información diligenciada/.test(d.textContent))d.remove();});ft.querySelectorAll('div').forEach(function(d){if(d.innerHTML.indexOf(' La tendencia se muestra como dato de contexto y no suma puntos.')>=0)d.innerHTML=d.innerHTML.replace(' La tendencia se muestra como dato de contexto y no suma puntos.','');});}
 var bp=document.querySelector('#secBoard .head p');var bt=C.tipo==='m'?'Nivel de priorización de '+C.name+' en cada componente y en cada línea de la Misión Crecer, calculado con sus respuestas (formalizado, interés o no priorizado). Arriba, el nivel de cada componente; debajo, el de cada línea. Haga clic en una línea para ver sus ítems.':'Nivel de priorización de '+C.name+' en cada eje y en cada temática, calculado con el promedio de sus respuestas (formalizado, interés o no priorizado). Arriba, el nivel de cada eje completo; debajo, el de cada temática. Haga clic en una temática para ver sus ítems.';if(bp&&bp.textContent!==bt)bp.textContent=bt;}
function init(){var h=document.querySelector('header.top h1');if(h)h.textContent=C.titulo;document.title=C.titulo;
 if(!document.getElementById('refCoop')){var hd=document.querySelector('header.top');if(hd)hd.insertAdjacentHTML('afterend',C.ref);}
 if(!document.getElementById('princCoop')){var sb=document.getElementById('secBoard')||document.getElementById('refCoop');if(sb)sb.insertAdjacentHTML('afterend',C.pri);}
 sel('bCoop');sel('selCoop');clean();foot();
 var ft=document.getElementById('foot');if(ft&&window.MutationObserver)new MutationObserver(function(){foot();}).observe(ft,{childList:true});var sbx=document.getElementById('secBoard');if(sbx&&window.MutationObserver)new MutationObserver(function(){scrub();}).observe(sbx,{childList:true,subtree:true});var sr=document.getElementById('src');if(sr&&window.MutationObserver)new MutationObserver(function(){foot();}).observe(sr,{childList:true,characterData:true,subtree:true});
 var f=document.getElementById('ficha');if(f&&window.MutationObserver)new MutationObserver(clean).observe(f,{childList:true,subtree:true});}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init);else init();
window.addEventListener('load',function(){sel('bCoop');sel('selCoop');clean();foot();});})();</script>"""

NIVEL_COL = {"Sin priorización": ("#C9CED4", "#16222C"), "Baja": ("#B7DFC2", "#16222C"), "Media": ("#74C08A", "#16222C"),
             "Alta": ("#2E9E5B", "#FFFFFF"), "Muy alta": ("#0D5A33", "#FFFFFF")}


def banda(v):  # v en escala 0-2
    return "Sin priorización" if v <= 0 else "Baja" if v < 0.5 else "Media" if v < 1 else "Alta" if v < 1.5 else "Muy alta"


def f02(v):
    return ("%.2f" % (round(v + 1e-9, 2))).rstrip("0").rstrip(".").replace(".", ",") if v else "0"


def fpc(v):  # v en escala 0-2
    return ("%.1f" % (v * 50)).replace(".", ",") + " %"


def calculos(M, P, E):
    """Promedio por eje (0-2), alineación general y Misión Crecer de cada cooperante con información."""
    import statistics as st
    wm = pesos_mc(P)
    ejes = [e["name"] for e in E["ejes"]]
    ejes7 = [e for e in ejes if re.match(r"^Eje \d", e)]
    mce = [e for e in ejes if re.match(r"^Misi[oó]n Crecer", e)]
    out = {}
    for k in E["coops"]:
        niv = {i["row"]: nivel(E["cell"](i["row"], k["col"])) for i in E["items"]}
        if all(v is None for v in niv.values()):
            continue
        ep, c2, c1 = [], [], []
        for e in ejes7:
            L = [niv[i["row"]] for i in E["items"] if i["eje"] == e and niv[i["row"]] is not None]
            ep.append(st.mean(L) if L else 0)
            c2.append(sum(1 for v in L if v == 2))
            c1.append(sum(1 for v in L if v == 1))
        mc, comp, compw = 0, {}, {}
        if mce:
            acc = {}
            for i in E["items"]:
                if i["eje"] == mce[0]:
                    comp.setdefault(i["tema"], []).append(niv[i["row"]] or 0)
                    w = wm.get(nz(i["name"]), ("", 0))[1]
                    a = acc.setdefault(i["tema"], [0, 0]); a[0] += w * (niv[i["row"]] or 0); a[1] += w
            compw = {k: (a / b if b else 0) for k, (a, b) in acc.items()}
            tot = sum(v for _, v in wm.values()) or 100
            mc = 2 * sum(wm.get(nz(i["name"]), ("", 0))[1] * (niv[i["row"]] or 0) / 2 for i in E["items"] if i["eje"] == mce[0]) / tot
        out[k["name"]] = {"mod": k["mod"], "ep": ep, "gen": st.mean(ep) if ep else 0, "mc": mc, "c2": c2, "c1": c1, "comp": comp, "compw": compw if mce else {}}
    return out, ejes7


NIVEL_TXT = {"Muy alta": "muy alto", "Alta": "alto", "Media": "medio", "Baja": "bajo"}
ORDEN_B = ["Sin priorización", "Baja", "Media", "Alta", "Muy alta"]


def _lista(xs):
    return xs[0] if len(xs) == 1 else ", ".join(xs[:-1]) + " y " + xs[-1]


def _items(n, sing, plur):
    return "%d %s" % (n, sing if n == 1 else plur)


def bloque_principales(nombre, C, ejes7):
    yo = C[nombre]
    b = [banda(v) for v in yo["ep"]]
    pos = [i for i, v in enumerate(yo["ep"]) if v > 0]
    li = []
    if not pos:
        li.append("En este ejercicio no se identificaron ítems priorizados de %s en los ejes del PND." % esc(nombre))
    else:
        top = max(ORDEN_B.index(b[i]) for i in pos)
        sup = [i for i in pos if ORDEN_B.index(b[i]) == top]
        nom = _lista([esc(ejes7[i]) for i in sup])
        conj = "en el " + nom if len(sup) == 1 else "en los ejes " + _lista([esc(ejes7[i].split(".")[0].replace("Eje ", "")) + " (" + esc(ejes7[i].split(". ", 1)[-1]) + ")" for i in sup])
        if ORDEN_B[top] in ("Alta", "Muy alta", "Media"):
            li.append("Las prioridades de %s se concentran %s, con nivel %s." % (esc(nombre), conj, NIVEL_TXT[ORDEN_B[top]]))
        else:
            li.append("Las prioridades identificadas de %s se ubican %s." % (esc(nombre), conj))
        sig = [i for i in pos if ORDEN_B.index(b[i]) == top - 1 and ORDEN_B[top - 1] in ("Media", "Alta")]
        if sig:
            if len(sig) == 1:
                i = sig[0]
                li.append("En el %s presenta un nivel %s." % (esc(ejes7[i]), NIVEL_TXT[b[i]]))
            else:
                li.append("En los ejes %s presenta un nivel %s." % (_lista([esc(ejes7[i].split(".")[0].replace("Eje ", "")) + " (" + esc(ejes7[i].split(". ", 1)[-1]) + ")" for i in sig]), NIVEL_TXT[b[sig[0]]]))
        t2, t1 = sum(yo["c2"]), sum(yo["c1"])
        partes = ([_items(t2, "ítem formalizado", "ítems formalizados")] if t2 else []) + \
                 ([("%d con interés declarado" % t1) if t2 else _items(t1, "ítem con interés declarado", "ítems con interés declarado")] if t1 else [])
        li.append("En total, en los 7 ejes tiene %s." % " y ".join(partes))
    m = yo["mc"]; bm = banda(m)
    if m <= 0:
        li.append("En la Misión Crecer no se identificaron ítems priorizados en este ejercicio.")
    elif bm == "Baja":
        li.append("En la Misión Crecer tiene ítems priorizados (%s de 2; %s)." % (f02(m), fpc(m)))
    else:
        li.append("En la Misión Crecer presenta un nivel %s (%s de 2; %s)." % (NIVEL_TXT[bm], f02(m), fpc(m)))
    nota = ('Estos resultados muestran en qué temas coinciden las prioridades identificadas de %s con las líneas del PND. '
            'Un menor número de ítems priorizados no indica ausencia de cooperación ni de interés en esos temas: significa que no aparecen expresamente '
            'priorizados en la información revisada para este ejercicio.' % esc(nombre))
    return ('<section class="card col" id="princCoop"><details><summary><h2>Principales resultados</h2><span class="sm">Ver</span></summary>'
            '<ul class="ftl">%s</ul><p class="refnote">%s</p></details></section>' % ("".join("<li>%s</li>" % x for x in li), nota))


METODO = (
    '<section class="card col" id="metodoCoop"><div class="head"><div class="t"><h2>Nota metodológica</h2></div></div><div class="met">'
    '<h3>¿Qué es?</h3>'
    '<p>Es un ejercicio de alineación que hizo la Agencia Presidencial de Cooperación Internacional de Colombia (APC-Colombia) para identificar en qué ejes y temáticas del Plan Nacional de Desarrollo (PND) 2026-2030 se concentran las prioridades de cada cooperante bilateral y multilateral. '
    'Los equipos de APC-Colombia que acompañan a cada cooperante diligenciaron una matriz con las posibles prioridades de cada cooperante, según su conocimiento de su trabajo en Colombia.</p>'
    '<h3>¿Para qué sirve?</h3>'
    '<p>Su finalidad es tener una visión común de dónde coinciden las prioridades de cada cooperante con las del país, para orientar el diálogo y la identificación de oportunidades de cooperación. '
    'Es una caracterización de prioridades, no una evaluación del desempeño ni de la calidad de la cooperación.</p>'
    '<h3>¿Cómo se calificó?</h3>'
    '<p>La matriz tiene 7 ejes del PND, cada uno con sus temáticas e ítems, y por aparte los ítems de la Misión Crecer. Cada ítem se calificó así: '
    '<b>2</b> si la prioridad está formalizada (por ejemplo, en una estrategia, programa o acuerdo vigente); <b>1</b> si hay interés declarado; <b>0</b> si no está priorizada.</p>'
    '<h3>¿Cómo se calculan los resultados?</h3>'
    '<p>La nota de cada eje es el promedio de sus ítems, en la misma escala de 0 a 2 de la matriz. El porcentaje es esa nota dividida entre 2 y multiplicada por 100 (por ejemplo, 1 de 2 equivale a 50 %). '
    'La alineación general es el promedio de los 7 ejes. La Misión Crecer se calcula aparte, como un promedio ponderado de sus 11 ítems, y no entra en la alineación general.</p>'
    '<h3>¿Cómo se leen los niveles?</h3>'
    '<p>Sin priorización: 0 · Baja: más de 0 y menos de 0,5 (menos de 25 %) · Media: de 0,5 a menos de 1 (25 % a menos de 50 %) · Alta: de 1 a menos de 1,5 (50 % a menos de 75 %) · Muy alta: 1,5 o más (75 % o más).</p>'
    '<p>Un porcentaje que parece bajo no significa poca cooperación. El PND abarca muchos temas y ningún cooperante trabaja en todos: lo esperado es que cada uno se concentre en algunos ejes. '
    'Por eso conviene leer el resultado junto con los promedios de referencia y mirar en qué ejes y temáticas se concentran las prioridades.</p>'
    '<h3>Resultados preliminares</h3>'
    '<p>Es importante resaltar que los resultados de este ejercicio son preliminares y requieren una validación técnica por parte de los cooperantes. '
    'Por tal motivo, APC-Colombia se encuentra adelantando actualmente el proceso de validación correspondiente, por lo que la información presentada está sujeta a ajustes y precisiones derivadas de dicho ejercicio. '
    'Si al revisar la herramienta considera necesario algún ajuste, comuníquese con su enlace en APC-Colombia.</p>'
    '</div></section>')


def bloque_referencia(nombre, C, ejes7, otro, etiqueta_otro):
    import statistics as st
    yo = C[nombre]
    grupo = [v for v in C.values() if v["mod"] == yo["mod"]]
    gl = "bilaterales" if yo["mod"] == "Bilateral" else "multilaterales"
    prom = lambda L: st.mean(L) if L else 0
    filas = [("Alineación general con el PND", yo["gen"], prom([v["gen"] for v in C.values()]), prom([v["gen"] for v in grupo]), True)]
    for i, e in enumerate(ejes7):
        filas.append((e, yo["ep"][i], prom([v["ep"][i] for v in C.values()]), prom([v["ep"][i] for v in grupo]), False))
    filas.append(("Misión Crecer", yo["mc"], prom([v["mc"] for v in C.values()]), prom([v["mc"] for v in grupo]), True))
    tr = ""
    for n, v, a, g, tot in filas:
        b = banda(v); bg, fg = NIVEL_COL[b]
        tr += ('<tr%s><td>%s</td><td>%s</td><td>%s</td><td><span class="lv" style="background:%s;color:%s">%s</span></td><td>%s</td><td>%s</td></tr>'
               % (' class="tot"' if tot else "", esc(n), f02(v), fpc(v), bg, fg, b, fpc(a), fpc(g)))
    return ('<section class="card col" id="refCoop"><div class="head"><div class="t"><h2>Resultados de %s</h2>'
            '<p>Nota de cada eje en la escala de 0 a 2 de la matriz y su equivalente en porcentaje (nota ÷ 2 × 100), '
            'frente a los promedios de referencia. La alineación general es el promedio de los 7 ejes; la Misión Crecer se calcula aparte, con ítems ponderados.</p></div></div>'
            '<div class="refc"><table class="reft"><thead><tr><th>Componente</th><th>Escala 0 a 2</th><th>Porcentaje</th><th>Nivel</th>'
            '<th>Promedio de los %d cooperantes</th><th>Promedio de los %d %s</th></tr></thead><tbody>%s</tbody></table></div>'
            '<p class="refnote">Resultados preliminares, sujetos a la validación técnica que APC-Colombia adelanta con los cooperantes. Si considera necesario algún ajuste, comuníquese con su enlace en APC-Colombia.</p>'
            '<p class="refnav"><a href="%s">%s →</a></p></section>'
            % (esc(nombre), len(C), len(grupo), gl, tr, otro, etiqueta_otro)) + METODO


def bloque_referencia_mc(nombre, C, otro, etiqueta_otro):
    import statistics as st
    yo = C[nombre]
    grupo = [v for v in C.values() if v["mod"] == yo["mod"]]
    gl = "bilaterales" if yo["mod"] == "Bilateral" else "multilaterales"
    prom = lambda L: st.mean(L) if L else 0
    filas = [("Misión Crecer (resultado total)", yo["mc"], prom([v["mc"] for v in C.values()]), prom([v["mc"] for v in grupo]), True)]
    for k in yo.get("compw", {}):
        filas.append((k, yo["compw"][k], prom([v["compw"].get(k, 0) for v in C.values()]), prom([v["compw"].get(k, 0) for v in grupo]), False))
    tr = ""
    for n, v, a, g, tot in filas:
        b = banda(v); bg, fg = NIVEL_COL[b]
        tr += ('<tr%s><td>%s</td><td>%s</td><td>%s</td><td><span class="lv" style="background:%s;color:%s">%s</span></td><td>%s</td><td>%s</td></tr>'
               % (' class="tot"' if tot else "", esc(n), f02(v), fpc(v), bg, fg, b, fpc(a), fpc(g)))
    return ('<section class="card col" id="refCoop"><div class="head"><div class="t"><h2>Resultados de %s en la Misión Crecer</h2>'
            '<p>Nota de la Misión Crecer y de cada uno de sus componentes en la escala de 0 a 2 de la matriz y su equivalente en porcentaje (nota ÷ 2 × 100), '
            'frente a los promedios de referencia. El resultado total es el promedio ponderado de los ítems de la Misión Crecer; la nota de cada componente es el promedio ponderado de sus ítems.</p></div></div>'
            '<div class="refc"><table class="reft"><thead><tr><th>Componente</th><th>Escala 0 a 2</th><th>Porcentaje</th><th>Nivel</th>'
            '<th>Promedio de los %d cooperantes</th><th>Promedio de los %d %s</th></tr></thead><tbody>%s</tbody></table></div>'
            '<p class="refnote">Resultados preliminares, sujetos a la validación técnica que APC-Colombia adelanta con los cooperantes. Si considera necesario algún ajuste, comuníquese con su enlace en APC-Colombia.</p>'
            '<p class="refnav"><a href="%s">%s →</a></p></section>'
            % (esc(nombre), len(C), len(grupo), gl, tr, otro, etiqueta_otro)) + METODO


def esc(x):
    return str(x).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def slug_base(n):
    n = unicodedata.normalize("NFD", n)
    n = "".join(ch for ch in n if unicodedata.category(ch) != "Mn").lower()
    return re.sub(r"[^a-z0-9]+", "-", n).strip("-")[:28].strip("-")


def enlaces(nombres):
    import secrets
    ruta = os.path.join(P_CONF, "enlaces.json")
    d = json.load(open(ruta, encoding="utf-8")) if os.path.exists(ruta) else {}
    d.setdefault("interno", "interno-" + secrets.token_hex(5))
    co = d.setdefault("cooperantes", {})
    for n in nombres:
        if n not in co:
            co[n] = slug_base(n) + "-" + secrets.token_hex(3)
    escribir(ruta, json.dumps(d, ensure_ascii=False, indent=2) + "\n")
    return d


RX_INTERNO = re.compile(r"escritorio|incidencia|tendencia|factores|oportunidad|cambios de prioridades|declaraciones|instrumento formal|nombre y vigencia|antecedentes", re.I)


def seed_cooperante(M, E, k):
    hr = E["hr"]
    visibles = {hr, hr + 1} | {i["row"] for i in E["items"]}
    for r in range(hr + 2, len(M) + 1):
        if txt(E["cell"](r, 3)) in FILAS_VISIBLES:
            visibles.add(r)
    M2 = []
    for ri, fila in enumerate(M, 1):
        f2 = list(fila)
        for ci in range(4, len(f2)):
            if ci + 1 != k["col"] or (ri >= hr and ri not in visibles):
                f2[ci] = None
        if ri >= hr + 2 and ri not in visibles and RX_INTERNO.search(" ".join(txt(x) for x in f2[:4] if x is not None)):
            f2 = [None] * len(f2)
        M2.append(f2)
    return M2


AVISO = """<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Herramienta de alineación PND 2026–2030 · APC-Colombia</title><meta name="robots" content="noindex">
<style>body{font-family:system-ui,-apple-system,Segoe UI,Arial,sans-serif;margin:0;background:#F4F6F8;color:#16222C}
.c{max-width:620px;margin:12vh auto;background:#fff;border-radius:10px;padding:36px 40px;box-shadow:0 2px 12px rgba(0,0,0,.08)}
.o{font-size:13px;color:#5A6470;margin:0 0 10px}h1{font-size:22px;margin:0 0 16px;color:#0B3A6E}p{line-height:1.55;margin:0 0 12px}</style></head>
<body><div class="c"><p class="o">APC-Colombia · Dirección de Gestión de Demanda de Cooperación Internacional</p>
<h1>Herramienta de alineación con el Plan Nacional de Desarrollo (PND) 2026–2030</h1>
<p>Esta versión de la herramienta fue actualizada.</p>
<p>Para consultar sus resultados, solicite la dirección vigente a su enlace en APC-Colombia.</p>
<p class="o" style="margin:24px 0 0">© __ANIO__ Agencia Presidencial de Cooperación Internacional de Colombia (APC-Colombia). Todos los derechos reservados.</p></div></body></html>
"""


VACIOS = re.compile(r"^(n/?a|no aplica|ninguno|ningurno|no se sabe|no|sin informaci[oó]n.*)?\.?$", re.I)


def fuentes_config():
    ruta = os.path.join(P_CONF, "fuentes.json")
    if os.path.exists(ruta):
        try:
            return json.load(open(ruta, encoding="utf-8")).get("cooperantes", {})
        except Exception as e:
            errores.append("config/fuentes.json no se pudo leer (%s). Se usaron las fuentes de la matriz." % e)
    return {}


def bloque_fuentes(E, k, conf):
    lista = conf.get(k["name"])
    if not lista:  # respaldo: lo que dice la matriz
        cell, filas = E["cell"], {}
        for r in range(E["hr"] + 2, 400):
            c = txt(cell(r, 3))
            if c and c not in filas:
                filas[c] = r
        val = lambda et: re.sub(r"\s+", " ", txt(cell(filas[et], k["col"]))).strip() if et in filas else ""
        lista = []
        nom = val("Nombre y vigencia del instrumento")
        if nom and not VACIOS.match(nom):
            lista.append(nom)
        if val("Antecedentes de trabajo"):
            lista.append("Antecedentes de trabajo del cooperante en Colombia")
    li = "".join("<li>%s</li>" % esc(x) for x in lista)
    return ('<section class="card col" id="fuentesCoop"><div class="head"><div class="t"><h2>Fuentes de información</h2>'
            '<p>Fuentes que se emplearon para identificar las prioridades de %s en este ejercicio.</p></div></div>'
            '<ul class="ftl">%s<li>Departamento Nacional de Planeación (DNP), Bases del Plan Nacional de Desarrollo (PND) 2026–2030, versión del 13 de noviembre de 2026: '
            'siete ejes con sus temáticas y estrategias, y los motores y habilitantes de la Misión Crecer</li></ul>'
            '<p class="refnote">Los ítems y preguntas guía de la matriz son una propuesta de la Dirección de Gestión de Demanda de Cooperación Internacional (DGDCI) de APC-Colombia.</p>'
            '</section>' % (esc(k["name"]), li))


MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]


def bloque_principales_mc(nombre, C):
    import statistics as st
    yo = C[nombre]
    m = yo["mc"]; bm = banda(m); comp = yo.get("comp", {})
    vals = sum(comp.values(), [])
    n2, n1 = sum(1 for v in vals if v == 2), sum(1 for v in vals if v == 1)
    li = []
    if m <= 0:
        li.append("En este ejercicio no se identificaron ítems priorizados de %s en la Misión Crecer." % esc(nombre))
    else:
        if bm == "Baja":
            li.append("En la Misión Crecer, %s tiene ítems priorizados (%s de 2; %s)." % (esc(nombre), f02(m), fpc(m)))
        else:
            li.append("En la Misión Crecer, %s presenta un nivel %s (%s de 2; %s)." % (esc(nombre), NIVEL_TXT[bm], f02(m), fpc(m)))
        pc = dict(yo.get("compw", {}))
        pos = {k: v for k, v in pc.items() if v > 0}
        top = max(ORDEN_B.index(banda(v)) for v in pos.values())
        sup = [k for k, v in pos.items() if ORDEN_B.index(banda(v)) == top]
        verbo = "se concentran" if ORDEN_B[top] in ("Media", "Alta", "Muy alta") else "se ubican"
        li.append("Sus prioridades %s en %s." % (verbo, _lista(["el " + esc(k) for k in sup])))
        otros = [k for k in pos if k not in sup]
        if otros:
            li.append("También tiene ítems priorizados en %s." % _lista(["el " + esc(k) for k in otros]))
        partes = ([_items(n2, "ítem formalizado", "ítems formalizados")] if n2 else []) + \
                 ([("%d con interés declarado" % n1) if n2 else _items(n1, "ítem con interés declarado", "ítems con interés declarado")] if n1 else [])
        li.append("De los %d ítems de la Misión Crecer, tiene %s." % (len(vals), " y ".join(partes)))
    nota = ('Estos resultados muestran en qué componentes de la Misión Crecer coinciden las prioridades identificadas de %s con las del país. '
            'Un menor número de ítems priorizados no indica ausencia de cooperación ni de interés en esos temas: significa que no aparecen expresamente '
            'priorizados en la información revisada para este ejercicio.' % esc(nombre))
    return ('<section class="card col" id="princCoop"><details><summary><h2>Principales resultados</h2><span class="sm">Ver</span></summary>'
            '<ul class="ftl">%s</ul><p class="refnote">%s</p></details></section>' % ("".join("<li>%s</li>" % x for x in li), nota))


def metodo_mc(E, P):
    wm = pesos_mc(P)
    comp, nit = {}, 0
    for i in E["items"]:
        if "Crecer" in i["eje"]:
            nit += 1
            comp[i["tema"]] = comp.get(i["tema"], 0) + wm.get(nz(i["name"]), ("", 0))[1]
    filas = "".join('<tr><th scope="row">%s</th><td>%s</td></tr>' % (esc(k), ("%g" % v).replace(".", ",")) for k, v in comp.items())
    pre = METODO[METODO.index("<h3>Resultados preliminares</h3>"):]
    return ('<section class="card col" id="metodoCoop"><div class="head"><div class="t"><h2>Nota metodológica</h2></div></div><div class="met">'
        '<h3>¿Qué es?</h3>'
        '<p>Es un ejercicio de alineación que hizo la Agencia Presidencial de Cooperación Internacional de Colombia (APC-Colombia) con los cooperantes bilaterales y multilaterales. '
        'Esta página presenta los resultados para la Misión Crecer de las Bases del Plan Nacional de Desarrollo (PND) 2026-2030, que agrupa motores y habilitantes del crecimiento económico. '
        'Los equipos de APC-Colombia que acompañan a cada cooperante diligenciaron una matriz con las posibles prioridades de cada cooperante, según su conocimiento de su trabajo en Colombia.</p>'
        '<h3>¿Para qué sirve?</h3>'
        '<p>Su finalidad es identificar en qué componentes de la Misión Crecer coinciden las prioridades de cada cooperante con las del país, para orientar el diálogo y la identificación de oportunidades de cooperación. '
        'Es una caracterización de prioridades, no una evaluación del desempeño ni de la calidad de la cooperación.</p>'
        '<h3>¿Cómo se calificó?</h3>'
        '<p>La Misión Crecer tiene %d ítems, organizados en %d componentes (motores y habilitantes). Cada ítem se calificó así: '
        '<b>2</b> si la prioridad está formalizada (por ejemplo, en una estrategia, programa o acuerdo vigente); <b>1</b> si hay interés declarado; <b>0</b> si no está priorizada.</p>'
        '<h3>¿Cómo se calcula el resultado?</h3>'
        '<p>A diferencia de los ejes del PND, en la Misión Crecer cada ítem tiene un peso distinto, y los pesos suman 100. '
        'Los pesos se definieron según el nivel de priorización que pueden tener los cooperantes en cada tema: los ítems en los que la cooperación internacional tiene mayor posibilidad de aportar '
        '(como la formalización laboral, la formación para la empleabilidad o las habilidades digitales) tienen más peso que aquellos que dependen principalmente de la inversión y la gestión nacional '
        '(como los macroproyectos de energía, la conexión de regiones con capital extranjero o la simplificación de trámites). '
        'El resultado es el promedio ponderado de las calificaciones de los %d ítems, en la misma escala de 0 a 2 de la matriz. El porcentaje es esa nota dividida entre 2 y multiplicada por 100 '
        '(por ejemplo, 1 de 2 equivale a 50 %%). La Misión Crecer se calcula aparte y no entra en la alineación general con el PND.</p>'
        '<p>Peso de cada componente (suma de los pesos de sus ítems):</p>'
        '<div class="refc"><table class="reft mcw"><tbody>%s</tbody></table></div>'
        '<h3>¿Cómo se leen los niveles?</h3>'
        '<p>Sin priorización: 0 · Baja: más de 0 y menos de 0,5 (menos de 25 %%) · Media: de 0,5 a menos de 1 (25 %% a menos de 50 %%) · Alta: de 1 a menos de 1,5 (50 %% a menos de 75 %%) · Muy alta: 1,5 o más (75 %% o más).</p>'
        '<p>Como los ítems tienen pesos distintos, los de mayor peso cambian más el resultado. Un porcentaje que parece bajo no significa poca cooperación: '
        'la Misión Crecer se enfoca en temas específicos de crecimiento económico y no todos los cooperantes trabajan en ellos. Por eso conviene leer el resultado junto con los promedios de referencia '
        'y mirar en qué componentes se concentran las prioridades.</p>'
        % (nit, len(comp), nit, filas)) + pre


def paginas_cooperantes(M, P, E, seed_base):
    C, ejes7 = calculos(M, P, E)
    d = enlaces(sorted(C))
    co = d["cooperantes"]
    for viejo in glob.glob(os.path.join(P_PUB, "c", "*")):
        import shutil
        shutil.rmtree(viejo, ignore_errors=True)
    filas = []
    conf = fuentes_config()
    hoy = datetime.now(timezone(timedelta(hours=-5)))
    PIE = '© %d Agencia Presidencial de Cooperación Internacional de Colombia (APC-Colombia). Todos los derechos reservados. Resultados preliminares, actualizados el %d de %s de %d.' % (hoy.year, hoy.day, MESES[hoy.month - 1], hoy.year)
    for k in E["coops"]:
        n = k["name"]
        if n not in C:
            continue
        s = dict(seed_base); s["M"] = seed_cooperante(M, E, k)
        base = "/c/%s/" % co[n]
        ref_a = bloque_referencia(n, C, ejes7, base + "mision-crecer/", "Ver resultados en la Misión Crecer")
        ref_m = bloque_referencia_mc(n, C, base, "Ver alineación con el PND por ejes y temáticas")
        fte = bloque_fuentes(E, k, conf)
        pri = bloque_principales(n, C, ejes7)
        ref_a = ref_a.replace(METODO, fte + METODO)
        ref_m = ref_m.replace(METODO, fte + metodo_mc(E, P))
        escribir(os.path.join(P_PUB, "c", co[n], "index.html"),
                 html("tablero_alineacion.html", s, {"name": n, "titulo": "Alineación de %s con el PND 2026–2030" % n, "ref": ref_a, "pri": pri, "pie": PIE, "tipo": "a"}))
        escribir(os.path.join(P_PUB, "c", co[n], "mision-crecer", "index.html"),
                 html("tablero_mision_crecer.html", s, {"name": n, "titulo": "%s en la Misión Crecer del PND 2026–2030" % n, "ref": ref_m, "pri": bloque_principales_mc(n, C), "pie": PIE, "tipo": "m"}))
        filas.append("| %s | %s | %s%s | %s%smision-crecer/ |" % (n, k["mod"], URL_BASE, base, URL_BASE, base))
    t = ["# Enlaces individuales de los cooperantes", "",
         "Cada enlace muestra solo los resultados de ese cooperante. No comparta esta lista fuera de APC-Colombia.", "",
         "Tablero general (solo APC-Colombia): %s/%s/ · Misión Crecer: %s/%s/mision-crecer/" % (URL_BASE, d["interno"], URL_BASE, d["interno"]), "",
         "| Cooperante | Modalidad | Alineación con el PND | Misión Crecer |", "|---|---|---|---|"] + filas
    escribir(os.path.join(P_REP, "links_cooperantes.md"), "\n".join(t) + "\n")
    return d, len(filas)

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
    gen_a, gen_m = html("tablero_alineacion.html", seed), html("tablero_mision_crecer.html", seed)
    gen_a, gen_m = con_nota(gen_a, METODO), con_nota(gen_m, metodo_mc(E, P))
    d_enl, n_coop = paginas_cooperantes(M, P, E, seed)
    escribir(os.path.join(P_PUB, d_enl["interno"], "index.html"), gen_a)
    escribir(os.path.join(P_PUB, d_enl["interno"], "mision-crecer", "index.html"), gen_m)
    ruta_estado = os.path.join(P_CONF, "tablero_general.txt")
    estado = open(ruta_estado, encoding="utf-8").read().strip().lower() if os.path.exists(ruta_estado) else "abierto"
    if estado.startswith("cerrado"):
        escribir(os.path.join(P_PUB, "index.html"), AVISO.replace("__ANIO__", str(datetime.now().year)))
        escribir(os.path.join(P_PUB, "mision-crecer", "index.html"), AVISO.replace("__ANIO__", str(datetime.now().year)))
    else:
        escribir(os.path.join(P_PUB, "index.html"), gen_a)
        escribir(os.path.join(P_PUB, "mision-crecer", "index.html"), gen_m)
    notas.append("Páginas individuales generadas: %d. Tablero general en la dirección principal: %s."
                 % (n_coop, "cerrado (muestra un aviso)" if estado.startswith("cerrado") else "abierto"))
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
    t += [""] + ["- " + n for n in notas]
    t += ["", "El HTML para otras áreas quedó en la carpeta «visor» y los enlaces individuales en «reportes/links_cooperantes.md»."]
    salida = "\n".join(t)
    print(salida)
    resumen_github(salida)
    escribir(os.path.join(P_REP, "ultimo_reporte.md"), salida + "\n")
    escribir(DATOS_PREVIOS, json.dumps(seed, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())

"""Motor del Cambio de Turno Seguro (CTS GPRO). No contiene datos de Antucoya.
Arma el CTS a partir de: entrega de fin de semana (base), CTS JEJ, Assurance ITO y Excel SAP."""
import io, re, unicodedata, datetime as dt
from pptx import Presentation
from pptx.util import Emu, Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.opc.package import Part, XmlPart, _Relationship
from pptx.opc.packuri import PackURI
from pptx.opc.constants import RELATIONSHIP_TYPE as RT, RELATIONSHIP_TARGET_MODE as RTM
from pptx.oxml.ns import qn
from PIL import Image

VERSION = "1.2"
W, H = 12192000, 6858000
C = lambda h: RGBColor.from_string(h)
NAVY, TEAL, GRIS, ROJO, TEXTO, BORDE, VERDE = map(C, "001B44 0E7C86 404040 D22630 1F2D3D DADFE3 1E8449".split())
BLANCO, SUAVE = C("FFFFFF"), C("F3F6F8")
MESES = "enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre".split()


# ------------------------------------------------------------ utilidades
def _norm(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    return " ".join("".join(c for c in s if unicodedata.category(c) != "Mn").lower().split())

def _col(s):
    return " ".join(str(s or "").split())

def _f(iso):
    return dt.date.fromisoformat(str(iso)[:10])

def _recorrer(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from _recorrer(s.shapes)
        else:
            yield s

def _pptx(data, nombre="archivo"):
    try:
        return Presentation(io.BytesIO(bytes(data)))
    except Exception:
        raise ValueError(f"El {nombre} no es un PowerPoint .pptx válido")


# ------------------------------------------------------------ lectura pptx
def _tam(s):
    t = [r.font.size.pt for p in s.text_frame.paragraphs for r in p.runs if r.font.size]
    return max(t) if t else 12

def _titulo_texto(slide):
    txt, cand, imgs = [], [], 0
    for s in _recorrer(slide.shapes):
        if s.shape_type == 13:
            imgs += 1
        if s.has_text_frame:
            t = _col(s.text_frame.text)
            if t:
                txt.append(t)
                if (s.top or 0) < Inches(1.3) and len(t) > 3:
                    cand.append((-_tam(s), s.top or 0, t))
        elif getattr(s, "has_table", False) and s.has_table:
            txt.append(" ".join(_col(c.text) for r in s.table.rows for c in r.cells))
    tit = min(cand)[2] if cand else (max(txt, key=len) if txt else "(sin texto)")
    return tit[:120], " ".join(txt), imgs

def inventario_pptx(data):
    out = []
    for i, s in enumerate(_pptx(data).slides, 1):
        t, x, n = _titulo_texto(s)
        out.append({"n": i, "titulo": t, "texto": x, "imagenes": n})
    return out


# ------------------------------------------------------------ Excel SAP
COLS = {"id": "id del evento", "fecha": "fecha evento", "empresa": "empresa", "clas": "clasificacion",
        "pot": "potencialidad", "titulo": "titulo", "descripcion": "descripcion", "cierre": "cierre evento",
        "riesgo": "riesgo involucrado", "area": "area_geo"}

def _fecha(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = str(v or "").strip()
    m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m: a, b, c = m.groups()
    else:
        m = re.match(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", s)
        if not m: return None
        c, b, a = m.groups()
    try: return dt.date(int(a), int(b), int(c))
    except ValueError: return None

def _sigla(clas, pot):
    c, alto = _norm(clas), "alto" in _norm(pot)
    if "cuasi" in c: return "CAP" if alto else "CBP"
    if "hallazgo" in c: return "HAP" if alto else "HBP"
    if "accidente" in c: return "CAAP" if alto else "ACC"
    return _col(clas) or "S/C"

def leer_sap(data, desde, hasta):
    import openpyxl
    try:
        wb = openpyxl.load_workbook(io.BytesIO(bytes(data)), data_only=True)
    except Exception:
        raise ValueError("El Excel SAP no es un .xlsx válido")
    filas, idx, ini = None, {}, 0
    for ws in wb:
        rows = list(ws.iter_rows(values_only=True))
        for i, r in enumerate(rows[:10]):
            nombres = [_norm(v) for v in r]
            if COLS["id"] in nombres:
                filas, ini = rows, i + 1
                idx = {k: nombres.index(v) for k, v in COLS.items() if v in nombres}
                break
        if filas: break
    falta = [COLS[k] for k in ("id", "fecha", "titulo", "cierre") if k not in idx]
    if falta:
        raise ValueError("Al Excel SAP le faltan columnas: " + ", ".join(falta))
    d, h, ev = _f(desde), _f(hasta), []
    for r in filas[ini:]:
        g = lambda k: r[idx[k]] if k in idx and idx[k] < len(r) else None
        f = _fecha(g("fecha"))
        if g("id") in (None, "") or not f: continue
        try: i = str(int(float(g("id"))))
        except ValueError: i = _col(g("id"))
        ev.append({"id": i, "fecha": f.isoformat(), "empresa": _col(g("empresa")), "sigla": _sigla(g("clas"), g("pot")),
                   "titulo": _col(g("titulo")), "descripcion": _col(g("descripcion")), "riesgo": _col(g("riesgo")),
                   "area": _col(g("area")), "cerrado": _norm(g("cierre")) == "si"})
    if not ev: raise ValueError("El Excel SAP no tiene eventos con fecha")
    ev.sort(key=lambda e: (e["fecha"], e["id"]), reverse=True)
    turno = [e for e in ev if d <= _f(e["fecha"]) <= h]
    pe, ps = {}, {}
    for e in turno:
        pe.setdefault(e["empresa"], {}); pe[e["empresa"]][e["sigla"]] = pe[e["empresa"]].get(e["sigla"], 0) + 1
        ps[e["sigla"]] = ps.get(e["sigla"], 0) + 1
    return {"total_archivo": len(ev), "desde_archivo": ev[-1]["fecha"], "hasta_archivo": ev[0]["fecha"],
            "ids": [e["id"] for e in ev], "turno": turno,
            "todos": [{k: e[k] for k in ("fecha", "empresa", "sigla", "cerrado")} for e in ev], "abiertos": [e for e in ev if not e["cerrado"]],
            "por_empresa": pe, "por_sigla": ps}


# ------------------------------------------------------------ Assurance
def leer_assurance(data):
    prs = _pptx(data, "Assurance")
    focos, filas, todo = {}, [], []
    for sl in prs.slides:
        cajas = [(s.left or 0, (s.top or 0) + (s.height or 0) // 2, _col(s.text_frame.text))
                 for s in _recorrer(sl.shapes) if s.has_text_frame and s.text_frame.text.strip()]
        todo += [c[2] for c in cajas]
        for x, y, t in cajas:
            m = re.match(r"Foco N°\s*(\d+)\s*—\s*([^:]+):", t)
            if m: focos.setdefault(int(m[1]), {"nivel": "", "nombre": ""})["nombre"] = m[2].strip()
            m = re.match(r"FOCO N°\s*(\d+)\s*—\s*(N\d)", t)
            if m: focos.setdefault(int(m[1]), {"nivel": "", "nombre": ""})["nivel"] = m[2]
            m = re.match(r"^Foco (\d+) · (.+?)(?: \(Lám.*\))?$", t)
            if m:
                banda = [c for c in cajas if c[0] > x and abs(c[1] - y) < Inches(.35)]
                filas.append({"foco": int(m[1]), "que": m[2], "resultado": max(banda)[2] if banda else ""})
    t = " | ".join(todo)
    b = lambda rx: (re.search(rx, t, re.I) or [""])[0]
    m = re.search(r"(\d+) verificaciones", t, re.I)
    return {"focos": [{"n": n, **focos[n]} for n in sorted(focos)], "filas": filas,
            "verificaciones": int(m[1]) if m else None, "cubiertos": b(r"\d+ de \d+ focos"),
            "desviaciones": b(r"sin desviaciones|\d+ desviaci\w+"), "periodo": b(r"Verificación en terreno: .*?20\d\d")}


def proponer_pulso(a, turno_txt):
    """Propuesta editable de «¿Qué hicimos para sostener el resultado?» con lo que dice el Assurance."""
    if not a: a = {"focos": [], "filas": [], "verificaciones": None, "cubiertos": "", "desviaciones": ""}
    desv = _norm(a["desviaciones"])
    n = "0" if desv.startswith("sin") else (re.match(r"\d+", desv) or [""])[0]
    return {"subtitulo": f"Gestión de seguridad GPRO | Focos y verificaciones del turno {turno_txt}.",
            "kpis": [{"etiqueta": "FOCOS ASSURANCE VERIFICADOS", "valor": a["cubiertos"].replace(" focos", ""),
                      "nota": " · ".join(f["nombre"].split(" en ")[0] for f in a["focos"])[:90]},
                     {"etiqueta": "VERIFICACIONES EN TERRENO", "valor": str(a["verificaciones"] or ""), "nota": "Informe Assurance ITO"},
                     {"etiqueta": "HALLAZGOS EN LAS VERIFICACIONES", "valor": n, "nota": a["desviaciones"].capitalize()}],
            "paneles": [{"rotulo": "RECIBIMOS", "titulo": "Focos recibidos del turno anterior",
                         "items": [f"{f['nombre']}{' (' + f['nivel'] + ')' if f['nivel'] else ''}" for f in a["focos"]]},
                        {"rotulo": "GESTIONAMOS", "titulo": "Qué hicimos frente a los focos",
                         "items": [f"{x['que']}: {x['resultado']}" for x in a["filas"]]},
                        {"rotulo": "TRANSFERIMOS", "titulo": "Qué debe continuar", "items": []}],
            "cierre": "¿Qué controles verificados debemos mantener en el próximo turno para sostener los resultados sin incidentes?"}


# ------------------------------------------------------------ revisión
def revisar(plan, sap=None):
    r, t = [], plan["turno"]
    ag = lambda n, x: r.append({"nivel": n, "texto": x})
    d, h, c = _f(t["desde"]), _f(t["hasta"]), _f(t["fecha_cts"])
    if h < d: ag("error", "El término del turno es anterior al inicio.")
    if c < h: ag("aviso", "La fecha del CTS es anterior al término del turno.")
    if (c - h).days > 7: ag("aviso", f"La fecha del CTS está {(c - h).days} días después del término del turno: revisa el mes.")
    vistos, textos = {}, {}
    for i, l in enumerate(plan["laminas"], 1):
        k = (l.get("archivo"), l.get("n"))
        if l["tipo"] == "pptx":
            if k in vistos: ag("error", f"La lámina {i} repite la lámina {vistos[k]}.")
            vistos.setdefault(k, i)
        x = _norm(l.get("texto"))
        if len(x) > 200:
            if x in textos and vistos.get(k) == i: ag("error", f"La lámina {i} tiene el mismo texto que la {textos[x]}.")
            textos.setdefault(x, i)
        if sap:
            no = sorted(set(re.findall(r"\b5\d{5}\b", l.get("texto") or "")) - set(sap["ids"]))
            if no: ag("aviso", f"Lámina {i} ({l.get('titulo', '')[:50]}) cita {', '.join(no)}, que no está en el Excel SAP "
                      f"(cubre del {_f(sap['desde_archivo']):%d-%m} al {_f(sap['hasta_archivo']):%d-%m}).")
        if l["tipo"] == "pulso":
            for kp in l["datos"]["kpis"]:
                if "hallazgo" in _norm(kp["etiqueta"]) and re.match(r"[1-9]", kp["valor"].strip()) and re.search(r"sin (observ|desv|hallaz)", _norm(kp["nota"])):
                    ag("error", f"Lámina {i}: dice {kp['valor']} hallazgo(s), pero la nota indica «{kp['nota']}».")
    if sap:
        if _f(sap["hasta_archivo"]) < d: ag("error", "El Excel SAP no tiene eventos del turno: ¿es el archivo correcto?")
        for e in sap["abiertos"][:10]: ag("aviso", f"Evento {e['id']} ({e['empresa']}) sigue abierto en SAP: {e['titulo']}")
    return r


# ------------------------------------------------------------ dibujo
def _layout(prs, *nombres):
    todos = [l for m in prs.slide_masters for l in m.slide_layouts]
    for n in nombres:
        for l in todos:
            if l.name.lower().endswith(n.lower()): return l
    return todos[-1]

def _nueva(prs, *lay):
    s = prs.slides.add_slide(_layout(prs, *lay))
    for ph in list(s.placeholders): ph._element.getparent().remove(ph._element)
    return s

def _txt(sl, x, y, w, h, parrafos, tam=12, color=TEXTO, bold=False, al=PP_ALIGN.LEFT, ancla=MSO_ANCHOR.TOP):
    tf = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    tf.word_wrap = True; tf.vertical_anchor = ancla
    _llenar(tf, parrafos, tam, color, bold, al)
    return tf

def _llenar(tf, parrafos, tam, color, bold=False, al=PP_ALIGN.LEFT, esp=0):
    for i, t in enumerate([parrafos] if isinstance(parrafos, str) else parrafos):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = al; p.space_after = Pt(esp)
        r = p.add_run(); r.text = str(t)
        f = r.font; f.size, f.bold, f.name = Pt(tam), bold, "Arial"; f.color.rgb = color

def _caja(sl, x, y, w, h, relleno=BLANCO, linea=None, forma=MSO_SHAPE.RECTANGLE):
    s = sl.shapes.add_shape(forma, Inches(x), Inches(y), Inches(w), Inches(h))
    if forma == MSO_SHAPE.ROUNDED_RECTANGLE: s.adjustments[0] = .04
    s.fill.solid(); s.fill.fore_color.rgb = relleno; s.shadow.inherit = False
    if linea is None: s.line.fill.background()
    else: s.line.color.rgb = linea; s.line.width = Pt(1)
    return s

def _tabla(sl, x, y, anchos, filas, tam=11, alto=.36, cab=NAVY, colores=None):
    t = sl.shapes.add_table(len(filas), len(anchos), Inches(x), Inches(y), Inches(sum(anchos)), Inches(alto * len(filas))).table
    for j, a in enumerate(anchos): t.columns[j].width = Inches(a)
    for i, f in enumerate(filas):
        t.rows[i].height = Inches(alto)
        for j, v in enumerate(f):
            c = t.cell(i, j); c.margin_left = c.margin_right = Inches(.07); c.margin_top = c.margin_bottom = Inches(.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE; c.fill.solid()
            c.fill.fore_color.rgb = cab if i == 0 else (SUAVE if i % 2 == 0 else BLANCO)
            esp = (colores or {}).get((i, j))
            c.text_frame.word_wrap = True
            _llenar(c.text_frame, str(v), tam, BLANCO if i == 0 else (esp or TEXTO), i == 0 or bool(esp))
    return t

def _imagen(sl, data, x, y, w, h):
    im = Image.open(io.BytesIO(bytes(data))); a, b = im.size
    k = min(w / a, h / b); an, al = a * k, b * k
    sl.shapes.add_picture(io.BytesIO(bytes(data)), Inches(x + (w - an) / 2), Inches(y + (h - al) / 2), Inches(an), Inches(al))

def _entra(items, ancho, alto, mx, mn):
    """Mayor letra (pt) con la que los ítems caben en ancho x alto (pulgadas)."""
    t = mx
    while t > mn:
        cpl = max(8, ancho * 72 / (t * .52))
        lin = sum(-(-(len(i) + 3) // cpl) for i in items)
        if (lin * t * 1.2 + len(items) * 3) / 72 <= alto: break
        t -= .5
    return t

def _largo(d):
    return f"{d.day} de {MESES[d.month - 1]}"

def _portada(prs, plan, arch, l):
    s, t = _nueva(prs, "6_Diseño personalizado", "En blanco"), plan["turno"]
    d, h = _f(t["desde"]), _f(t["hasta"])
    # Portada estándar: foto de fondo con los logos ya puestos (portada.jpg)
    if arch.get("portada"): s.shapes.add_picture(io.BytesIO(bytes(arch["portada"])), 0, 0, prs.slide_width, prs.slide_height)
    else: _caja(s, 0, 0, 13.333, 7.5, GRIS)
    ini = str(d.day) if (d.month, d.year) == (h.month, h.year) else _largo(d) + (f" de {d.year}" if d.year != h.year else "")
    tf = _txt(s, 1.5, 2.65, 10.333, 1.65, ["CAMBIO DE TURNO SEGURO 2.0", f"Semana del {ini} al {_largo(h)} {h.year}", "Antucoya / Gerencia de Proyecto"],
              22, BLANCO, al=PP_ALIGN.CENTER, ancla=MSO_ANCHOR.MIDDLE)
    tf.paragraphs[0].runs[0].font.size = Pt(36); tf.paragraphs[0].runs[0].font.bold = True
    _txt(s, 8.4, 5.2, 4.7, 1.9, [*[f"• {r}" for r in plan.get("roles", [])], "", f"Fecha Cambio de Turno Seguro: {_f(t['fecha_cts']):%d/%m/%Y}."], 14, BLANCO)

def _agenda(prs, plan, arch, l):
    s, a = _nueva(prs, "6_Diseño personalizado", "En blanco"), plan.get("agenda") or {}
    _txt(s, 1.45, .3, 8.9, .6, "Estándar Foro de Desempeño – Cambio de Turno Semanal", 22, TEXTO, True)
    _tabla(s, .6, 1.15, [12.1], [["Objetivo"], [ "Sesión estandarizada y ágil que asegura la planificación semanal de las tareas, con foco en brechas, acciones y compromisos para una producción segura."]], 12, .36, ROJO)
    _tabla(s, .6, 2.15, [3.7, 1], [["Agenda", "Min"], ["Tablero de indicadores SSO / eventos de la semana", "5"], ["Cumplimiento plan CdP", "5"],
           ["Principales desviaciones del turno saliente", "5"], ["Planificación de las tareas de la semana", "10"],
           ["Revisión de compromisos", "5-10"], ["Nuevos compromisos", "5"], ["Duración máxima", "45"]], 12, .48, ROJO)
    _tabla(s, 5.5, 2.15, [1.8, 1.9], [["Rol en FdD", "Participante"], ["Líder", a.get("lider", "")], ["Time keeper", a.get("time", "")],
           ["Presentación y compromisos", a.get("presenta", "")], ["Participantes", a.get("participantes", "Integrantes GPRO")]], 12, .48, ROJO)
    _tabla(s, 9.4, 2.15, [3.3], [["Reglas"], ["Respetar la agenda"], ["Puntualidad"], ["Sin distracciones"], ["Participación"],
           ["No interrumpir ni cambiar de tema"], ["Preparación"]], 12, .48, ROJO)
    _txt(s, 5.5, 4.85, 3.7, 1.2, ["Frecuencia: cada 7 días", "Lugar: " + a.get("lugar", "Sala de reuniones GPRO")], 12)

def _indicadores(prs, plan, arch, l):
    s = _nueva(prs, "6_Diseño personalizado", "En blanco")
    _txt(s, 1.45, .35, 8.9, .6, l["titulo"], 24, TEAL, True)
    _imagen(s, arch[l["clave"]], .4, 1.2, 12.5, 6)

def _imagen_pag(prs, plan, arch, l):
    _imagen(_nueva(prs, "En blanco", "Blank"), arch[l["clave"]], 0, 0, 13.333, 7.5)

def _pulso(prs, plan, arch, l):
    s, d = _nueva(prs, "6_Diseño personalizado", "En blanco"), l["datos"]
    _txt(s, 1.45, .22, 8.9, .3, "GESTIONAMOS · DETECTAMOS · TRANSFERIMOS", 11, TEAL, True)
    _txt(s, 1.45, .48, 8.9, .5, "Seguridad | ¿Qué hicimos para sostener el resultado?", 22, TEXTO, True)
    _txt(s, 1.45, .98, 8.9, .3, d.get("subtitulo", ""), 11)
    for i, k in enumerate(d["kpis"][:3]):
        x = .5 + i * 4.15
        _caja(s, x, 1.38, 4, 1.05, BLANCO, BORDE, MSO_SHAPE.ROUNDED_RECTANGLE)
        _txt(s, x + .1, 1.4, 3.8, .28, k["etiqueta"], 10, TEAL, True)
        _txt(s, x + .1, 1.62, 3.8, .45, k["valor"] or "[DATO FALTANTE]", 20, NAVY, True)
        _txt(s, x + .1, 2.08, 3.8, .3, k["nota"], 9)
    for i, p in enumerate(d["paneles"][:3]):
        x, its = .5 + i * 4.15, [f"{n}. {t}" for n, t in enumerate([z for z in p["items"] if z.strip()], 1)]
        _caja(s, x, 2.55, 4, 3.95, BLANCO, BORDE, MSO_SHAPE.ROUNDED_RECTANGLE)
        _txt(s, x + .1, 2.6, 3.8, .3, p["rotulo"], 12, TEAL, True)
        _txt(s, x + .1, 2.88, 3.8, .3, p["titulo"], 11, TEXTO, True)
        _llenar(_txt(s, x + .1, 3.2, 3.8, 3.2, [], 10), its or ["[DATO FALTANTE]"], _entra(its, 3.55, 3.05, 12, 8), TEXTO, esp=3)
    _txt(s, .5, 6.55, 12, .28, "PREGUNTA DE CIERRE", 10, TEAL, True)
    _txt(s, .5, 6.8, 12, .4, d.get("cierre", ""), 12, TEXTO, True)

def _eventos(prs, plan, arch, l):
    ev = l["eventos"] or [None]; n = 0
    for i in range(0, len(ev), 10):
        s = _nueva(prs, "6_Diseño personalizado", "En blanco"); n += 1
        _txt(s, 1.45, .35, 8.9, .6, l["titulo"], 22, TEAL, True)
        fil, col = [["ID SAP", "Fecha", "Empresa", "Clasif.", "Título", "Riesgo", "Estado"]], {}
        for e in ev[i:i + 10]:
            if e is None: fil.append(["", "", "", "", "Sin eventos en el turno", "", ""]); continue
            fil.append([e["id"], f"{_f(e['fecha']):%d-%m}", e["empresa"], e["sigla"], e["titulo"][:95], e["riesgo"][:45], "Cerrado" if e["cerrado"] else "Abierto"])
            col[(len(fil) - 1, 6)] = VERDE if e["cerrado"] else ROJO
            if e["sigla"] in ("HAP", "CAP", "ACC", "CAAP"): col[(len(fil) - 1, 3)] = ROJO
        _tabla(s, .5, 1.25, [.95, .8, 1.35, .9, 4.8, 2.5, 1.05], fil, 11, .48, colores=col)
        _txt(s, .5, 6.95, 12, .3, f"Fuente: SAP EHS · eventos del {_f(plan['turno']['desde']):%d-%m} al {_f(plan['turno']['hasta']):%d-%m-%Y}", 9)
    return n

def _acciones(prs, plan, arch, l):
    """Focos SSO del turno entrante: una tarjeta por empresa y GPRO como franja inferior."""
    s = _nueva(prs, "En blanco", "Blank")
    lim = [{"titulo": x["titulo"], "items": [i.strip() for i in x["items"] if i.strip()]} for x in l["grupos"]]
    gpro = [x for x in lim if "GPRO" in x["titulo"].upper() and x["items"]]
    emp = [x for x in lim if "GPRO" not in x["titulo"].upper() and x["items"]] or [{"titulo": "Empresas", "items": ["[DATO FALTANTE]"]}]
    c = _caja(s, 0, 0, 13.333, .75, NAVY); _llenar(c.text_frame, "FOCOS SSO | CAMBIO DE TURNO", 22, BLANCO, True)
    alto = 4.45 if gpro else 6.45
    def tarjeta(x, px, py, w, h):
        _caja(s, px, py, w, h, SUAVE, TEAL)
        t = _caja(s, px, py, w, .4, TEAL); _llenar(t.text_frame, x["titulo"], 12, BLANCO, True)
        its = ["• " + z for z in x["items"]]
        _llenar(_txt(s, px + .08, py + .45, w - .16, h - .5, [], 11), its, _entra(its, w - .4, h - .6, 13, 7), TEXTO, esp=2)
    cols = 1 if len(emp) == 1 else 2 if len(emp) <= 4 else 3
    filas = -(-len(emp) // cols); w = (12.53 - .2 * (cols - 1)) / cols; h = (alto - .15 * (filas - 1)) / filas
    for i, x in enumerate(emp): tarjeta(x, .4 + (i % cols) * (w + .2), .9 + (i // cols) * (h + .15), w, h)
    if gpro: tarjeta(gpro[0], .4, 5.5, 12.53, 1.85)

def _cierre_sap(prs, plan, arch, l):
    s = _nueva(prs, "6_Diseño personalizado", "En blanco")
    _txt(s, 1.45, .35, 8.9, .6, "Cierre reportes SAP", 24, TEAL, True)
    ev = l.get("eventos") or []
    if not ev:
        _txt(s, 1, 3, 11, 1, "[DATO FALTANTE] Sube el Excel SAP del año.", 20, ROJO, True); return
    def pct(a, b): return f"{a / b:.0%}" if b else "—"
    tot = len(ev); cer = sum(e["cerrado"] for e in ev)
    pc = [e for e in ev if e["empresa"].upper().startswith(("PUMA", "COX"))]
    jej = [e for e in ev if e["empresa"].upper().replace(".", "").startswith("JEJ")]
    cap = sum(e["sigla"] in ("CAP", "HAP") for e in ev)
    kp = [("EVENTOS REGISTRADOS", str(tot), ""), ("CERRADOS", str(cer), pct(cer, tot)), ("ABIERTOS", str(tot - cer), pct(tot - cer, tot)),
          ("PUMA + COX (CIERRE)", pct(sum(e["cerrado"] for e in pc), len(pc)), f"{len(pc)} reportes"),
          ("J.E.J. (CIERRE)", pct(sum(e["cerrado"] for e in jej), len(jej)), f"{sum(not e['cerrado'] for e in jej)} de {len(jej)} abiertos"),
          ("CAP + HAP", str(cap), pct(cap, tot))]
    for i, (a, b, c) in enumerate(kp):
        px = .5 + i * 2.07
        k = _caja(s, px, 1.15, 1.95, 1.25, SUAVE, TEAL)
        _llenar(k.text_frame, [a, b, c], 10, TEXTO, True, PP_ALIGN.CENTER); k.text_frame.paragraphs[1].runs[0].font.size = Pt(24)
    g = {}
    for e in ev: g.setdefault(e["empresa"] or "Sin empresa", []).append(e)
    orden = sorted(g.items(), key=lambda x: -len(x[1]))
    if len(orden) > 9: orden = orden[:8] + [("Otras", [e for _, v in orden[8:] for e in v])]
    fil = [["Empresa", "Total", "Cerrados", "Abiertos", "% cierre"]]
    for n, v in orden + [("TOTAL", ev)]:
        c = sum(e["cerrado"] for e in v); fil.append([n, str(len(v)), str(c), str(len(v) - c), pct(c, len(v))])
    _tabla(s, .5, 2.65, [4.5, 1.95, 1.95, 1.95, 1.95], fil, 12, .39)
    _txt(s, .5, 6.95, 12, .3, f"Fuente: SAP EHS · eventos del {_f(l['desde']):%d-%m-%Y} al {_f(plan['turno']['corte']):%d-%m-%Y}", 9)

def _passo(prs, plan, arch, l):
    s = _nueva(prs, "6_Diseño personalizado", "En blanco")
    _txt(s, 1.45, .35, 8.9, .6, f"{l['titulo']} (al {_f(plan['turno']['corte']):%d.%m.%Y})", 22, TEAL, True)
    ims = [arch[k] for k in l.get("imagenes", []) if arch.get(k)][:2]
    if not ims: _txt(s, 1, 3, 11, 1, "[DATO FALTANTE] Falta la captura de Power BI PASSO.", 20, ROJO, True)
    w = 12.5 / max(1, len(ims))
    for i, d in enumerate(ims): _imagen(s, d, .4 + i * w, 1.3, w - .1, 5.7)

# ------------------------------------------------------------ importar láminas de otro pptx
OMITIR = {RT.NOTES_SLIDE, RT.COMMENTS, RT.NOTES_MASTER, RT.HANDOUT_MASTER}

class _Importador:
    def __init__(self, prs, data):
        self.dst, self.pkg = prs, prs.part.package
        self.src = _pptx(data, "archivo de láminas"); self.mapa = {}
        self.usados = {str(p.partname) for p in self.pkg.iter_parts()}

    def _uri(self, viejo):
        m = re.match(r"^(.*?)(\d*)(\.[^./]+)$", str(viejo)); n = 1
        while f"{m[1]}{n}{m[3]}" in self.usados: n += 1
        u = f"{m[1]}{n}{m[3]}"; self.usados.add(u)
        return PackURI(u)

    def clonar(self, p):
        if id(p) in self.mapa: return self.mapa[id(p)]
        q = type(p).load(self._uri(p.partname), p.content_type, self.pkg, p.blob)
        self.mapa[id(p)] = q
        solo = None
        if p.content_type.endswith("slideLayout+xml") or p.content_type.endswith("slideMaster+xml"): solo = p
        for rid, r in list(p.rels.items()):
            if r.reltype in OMITIR: continue
            if r.is_external:
                q.rels._rels[rid] = _Relationship(q.partname.baseURI, rid, r.reltype, RTM.EXTERNAL, r.target_ref)
            elif r.reltype == RT.SLIDE and solo is None and not p.partname.startswith("/ppt/slides/"): continue
            elif r.reltype == RT.SLIDE:      # hipervínculo a otra lámina: apunta a sí misma
                q.rels._rels[rid] = _Relationship(q.partname.baseURI, rid, r.reltype, RTM.INTERNAL, q)
            else:
                q.rels._rels[rid] = _Relationship(q.partname.baseURI, rid, r.reltype, RTM.INTERNAL, self.clonar(r.target_part))
        return q

    def lamina(self, n):
        antes = set(self.mapa)
        o = self.src.slides[n - 1].part
        self.mapa.pop(id(o), None)
        q = self.clonar(o)
        for k, p in list(self.mapa.items()):
            if k not in antes and p.content_type.endswith("slideMaster+xml"): self._master(p)
        rid = self.dst.part.relate_to(q, RT.SLIDE)
        self.dst.slides._sldIdLst.add_sldId(rid)

    def _master(self, p):
        ml = self.dst.part._element.find(qn("p:sldMasterIdLst"))
        rid = self.dst.part.relate_to(p, RT.SLIDE_MASTER)
        e = ml.makeelement(qn("p:sldMasterId"), {"id": "0", qn("r:id"): rid}); ml.append(e)

def _renumerar(prs):
    n = 2147483648
    for e in prs.part._element.find(qn("p:sldMasterIdLst")):
        e.set("id", str(n)); n += 1
        m = prs.part.related_part(e.get(qn("r:id")))
        for x in m._element.findall(qn("p:sldLayoutIdLst") + "/" + qn("p:sldLayoutId")): x.set("id", str(n)); n += 1


def generar(plan, archivos):
    if not archivos.get("tfd"): raise ValueError("Falta la entrega de fin de semana (TFD), que es la base del CTS")
    prs = _pptx(archivos["tfd"], "archivo de entrega de fin de semana"); log = []
    if (prs.slide_width, prs.slide_height) != (W, H): log.append("⚠ La entrega de fin de semana no es 16:9 estándar; revisa las posiciones")
    lst = prs.slides._sldIdLst; orig = list(lst); usadas, imp, orden = set(), {}, []
    tfd2 = None
    crea = {"portada": _portada, "agenda": _agenda, "indicadores": _indicadores, "imagen": _imagen_pag, "pulso": _pulso, "eventos": _eventos, "acciones": _acciones, "cierre_sap": _cierre_sap, "passo": _passo}
    for i, l in enumerate(plan["laminas"], 1):
        tit = l.get("titulo") or l["tipo"]; n0 = len(lst)
        try:
            if l["tipo"] == "pptx" and l["archivo"] == "tfd" and l["n"] not in usadas:
                usadas.add(l["n"]); orden.append(orig[l["n"] - 1])
            else:
                if l["tipo"] == "pptx":
                    if l["archivo"] not in imp: imp[l["archivo"]] = _Importador(prs, archivos[l["archivo"]])
                    imp[l["archivo"]].lamina(l["n"])
                else: crea[l["tipo"]](prs, plan, archivos, l)
                orden += list(lst)[n0:]
            log.append(f"✔ Lámina {i}: {tit}")
        except Exception as e:
            for x in list(lst)[n0:]: prs.part.drop_rel(x.rId); lst.remove(x)
            s = _nueva(prs, "En blanco", "Blank"); _txt(s, 1, 3, 11, 1, f"No se pudo incluir: {tit}", 24, ROJO, True)
            orden.append(list(lst)[-1]); log.append(f"⚠ Lámina {i} ({tit}) no se pudo incluir: {type(e).__name__}: {e}")
    for x in orig:
        if x not in orden: prs.part.drop_rel(x.rId)
    for x in list(lst): lst.remove(x)
    for x in orden: lst.append(x)
    # secciones de PowerPoint: citan ids de láminas eliminadas
    ext = prs.part._element.find(qn("p:extLst"))
    if ext is not None: prs.part._element.remove(ext)
    _renumerar(prs)
    cp = prs.core_properties; cp.title = "Cambio de Turno Seguro GPRO"; cp.author = "GPRO"
    b = io.BytesIO(); prs.save(b)
    return b.getvalue(), log


def nombre_archivo(fecha_iso):
    return f"CTS_GPRO_{_f(fecha_iso):%d-%m-%Y}.pptx"

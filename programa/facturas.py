"""Órdenes que Claude ejecuta por el dueño. Ayuda: python programa/facturas.py --help"""
import argparse, base64, contextlib, hashlib, io, json, os, re, sys, tempfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

import documentos as doc
import motor as m
from motor import Aviso, soles

GRUPOS = ("vencidas", "por-vencer", "mes")
MAX_LOTE = 20


def muestra(x):
    print(json.dumps(x, ensure_ascii=False, indent=1, default=str))


def ruta_factura(periodo, codigo):
    return m.FACTURAS / periodo / f"FAC-{periodo}_{codigo}.pdf"


def escribe(ruta: Path, texto: str):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=ruta.parent, suffix=".tmp")
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        f.write(texto)
    os.replace(tmp, ruta)


def leer_envios() -> dict:
    r = m.DATA / "envios.json"
    return json.loads(r.read_text(encoding="utf-8")) if r.is_file() else {}


def buscar(cs, texto):
    t = texto.strip().lower()
    r = [c for c in cs.values() if t in (c["codigo"].lower(), c["dni"])] or [c for c in cs.values() if t in c["nombre"].lower()]
    if not r:
        raise Aviso(f"No encuentro a «{texto}» en clientes.xlsx.")
    if len(r) > 1:
        raise Aviso("Hay varios clientes con ese nombre: " + ", ".join(f"{c['nombre']} ({c['codigo']})" for c in r[:8]) + ". Indique el código.")
    return r[0]


# ---------- Facturas ----------
def emitir(a):
    cs, r = m.clientes(), {}
    for p in m.periodos(a.periodo):
        n = 0
        for c in cs.values():
            ruta = ruta_factura(p, c["codigo"])
            if m.vencimiento(c, p) and not ruta.exists():
                doc.factura(c, p, ruta)
                n += 1
        r[p] = n
    muestra({"facturas_nuevas": r, "nota": "Las que ya existían no se tocaron."})


def sembrar_errores(a):
    """Solo para practicar: deja seis errores conocidos en un mes."""
    p, cs = m.periodos(a.periodo)[0], m.clientes()
    lista = m.DATA / "errores-de-ejemplo.json"
    if lista.exists():
        raise Aviso("Los errores de ejemplo ya se crearon una vez.")
    if a.clientes:
        v = [cs[x] for x in a.clientes.split(",") if x in cs and m.vencimiento(cs[x], p)]
    else:
        v = [c for c in cs.values() if (d := m.vencimiento(c, p)) and m.estado(c, d)[0] == "Vencida" and c["meses_vencidos"] == 1][:6]
    if len(v) < 6:
        raise Aviso("No hay suficientes facturas vencidas ese mes para los ejemplos.")
    R = lambda c: ruta_factura(p, c["codigo"])
    hechos = []
    def pon(c, que, hacer):
        hacer()
        hechos.append({"codigo": c["codigo"], "periodo": p, "error": que})
    pon(v[0], "Total distinto de la mensualidad", lambda: doc.factura(v[0], p, R(v[0]), total=v[0]["precio"] + 2000))
    pon(v[1], "DNI de otra persona", lambda: doc.factura(v[1], p, R(v[1]), dni="99000000"))
    pon(v[2], "IGV mal calculado", lambda: doc.factura(v[2], p, R(v[2]), igv=v[2]["precio"] // 10))
    pon(v[3], "Factura repetida", lambda: doc.factura(v[3], p, R(v[3]).with_name(R(v[3]).stem + "_copia.pdf")))
    pon(v[4], "Nombre de otro cliente", lambda: doc.factura(v[4], p, R(v[4]), nombre="Cliente Equivocado"))
    pon(v[5], "Falta la factura", lambda: R(v[5]).unlink())
    escribe(lista, json.dumps(hechos, ensure_ascii=False, indent=1))
    muestra(hechos)


def _reemite(cs, codigo, periodo):
    """La versión anterior se conserva en Facturas/_reemplazadas."""
    viejas = [r for r in (m.FACTURAS / periodo).glob("*.pdf") if codigo in r.stem or m.leer_factura(r)["codigo"] == codigo] if (m.FACTURAS / periodo).is_dir() else []
    destino = m.FACTURAS / "_reemplazadas" / periodo
    for r in viejas:
        destino.mkdir(parents=True, exist_ok=True)
        n, d = 1, destino / r.name
        while d.exists():
            n, d = n + 1, destino / f"{r.stem}_{n + 1}.pdf"
        r.rename(d)
    if not m.vencimiento(cs[codigo], periodo):
        raise Aviso(f"{codigo} aún no era cliente en {periodo}.")
    doc.factura(cs[codigo], periodo, ruta_factura(periodo, codigo))


def corregir(a):
    cs = m.clientes()
    r = m.revisar(m.periodos(a.periodo), cs)
    pares = {(f["codigo"] if f["codigo"] in cs else f["ruta"].stem.split("_")[1] if "_" in f["ruta"].stem else "", f["periodo"]) for f in r["facturas"] if f["auditoria"] == "CRÍTICO"}
    pares |= {(x["codigo"], x["periodo"]) for x in r["faltantes"]}
    if a.cliente:
        c = buscar(cs, a.cliente)["codigo"]
        pares = {x for x in pares if x[0] == c}
    hechas = [x for x in sorted(pares) if x[0] in cs]
    if a.confirmar:
        for c, p in hechas:
            _reemite(cs, c, p)
    muestra({"corregidas" if a.confirmar else "se_corregirian": [f"{c} {p}" for c, p in hechas],
             "sin_resolver": [f"{c or 'archivo sin código'} {p}" for c, p in sorted(pares) if c not in cs],
             "nota": "Las versiones anteriores quedaron en Facturas/_reemplazadas." if a.confirmar else "No se cambió nada. Agregue --confirmar cuando el dueño lo apruebe."})


# ---------- Revisión ----------
def excel(r, car, ruta):
    k, w = r["kpis"], openpyxl.Workbook()
    def hoja(nombre, cab, filas, anchos, dinero=()):
        s = w.create_sheet(nombre)
        s.append(cab)
        for f in filas:
            s.append(f)
        for x in s[1]:
            x.font, x.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="0F2444")
        for i, an in enumerate(anchos, 1):
            s.column_dimensions[get_column_letter(i)].width = an
        for col in dinero:
            for x in s[get_column_letter(col)][1:]:
                x.number_format = "#,##0.00"
        for fila in s.iter_rows(min_row=2):
            for x in fila:
                if hasattr(x.value, "year"):
                    x.number_format = "dd/mm/yyyy"
        s.freeze_panes, s.auto_filter.ref = "A2", s.dimensions
    w.remove(w.active)
    S = lambda c: c / 100
    hoja("Resumen", ["Indicador", "Valor"], [["Periodo", ", ".join(k["periodos"])], ["Generado", m.hoy()], ["Facturas PDF", k["facturas"]], ["Facturado (S/)", S(k["facturado"])], ["Cobrado (S/)", S(k["cobrado"])],
         ["Por vencer (S/)", S(k["por_vencer"])], ["Vencido (S/)", S(k["vencido"])], ["Clientes con deuda", k["clientes_con_deuda"]], ["Facturas correctas", k["ok"]], ["Por revisar", k["revisar"]], ["Críticas", k["criticas"]], ["Faltantes", k["faltantes"]],
         ["Deuda según clientes.xlsx (S/)", S(car["excel"])], ["Vencido en facturas, todos los meses (S/)", S(car["facturas"])]], [44, 26])
    hoja("Facturas", ["Número", "Código", "Cliente", "Mes", "Vence", "Estado", "Días de mora", "Plan", "Valor de venta", "IGV", "Total PDF", "Mensualidad Excel", "Diferencia", "Revisión", "Motivos", "Archivo"],
         [[f["numero"], f["codigo"], f["nombre"], f["periodo"], f["vence"], f["estado"], f["dias"], f["plan"], S(f["base"] or 0), S(f["igv"] or 0), S(f["total"] or 0), S(f["esperado"]) if f["esperado"] else None,
           S((f["total"] or 0) - f["esperado"]) if f["esperado"] else None, f["auditoria"], "; ".join(f["motivos"]), f["archivo"]] for f in r["facturas"]], [16, 11, 30, 10, 12, 12, 9, 14, 12, 10, 11, 12, 11, 11, 50, 30], range(9, 14))
    por = defaultdict(list)
    for f in r["validas"]:
        por[f["codigo"]].append(f)
    filas = []
    for c, fs in por.items():
        cl, su = r["clientes"][c], lambda e: S(sum(f["total"] for f in fs if f["estado"] == e))
        filas.append([c, cl["nombre"], cl["dni"], cl["correo"], cl["distrito"], cl["plan"], cl["servicio"], len(fs), su("Pagada"), su("Por vencer"), su("Vencida"), max(f["dias"] for f in fs)])
    hoja("Por cliente", ["Código", "Cliente", "DNI", "Correo", "Distrito", "Plan", "Servicio", "Facturas", "Pagado", "Por vencer", "Vencido", "Mora máxima"], sorted(filas, key=lambda f: (-f[10], f[0])), [11, 30, 11, 28, 22, 14, 12, 9, 11, 11, 11, 9], (9, 10, 11))
    hoja("Observaciones", ["Código", "Mes", "Resultado", "Motivo", "Archivo"], [[f["codigo"], f["periodo"], f["auditoria"], "; ".join(f["motivos"]), f["archivo"]] for f in r["facturas"] if f["auditoria"] != "OK"]
         + [[x["codigo"], x["periodo"], "FALTA", "No hay factura", ""] for x in r["faltantes"]], [11, 10, 12, 70, 32])
    hoja("Correos preparados", ["Cliente", "Aviso", "Mes", "Destino", "Modo", "Estado", "Fecha"], [[e["codigo"], e["grupo"], e["periodo"], e["destino"], e["modo"], e["estado"], e["fecha"]] for e in leer_envios().values()], [11, 12, 10, 32, 10, 12, 18])
    ruta.parent.mkdir(parents=True, exist_ok=True)
    try:
        w.save(ruta)
    except PermissionError:
        raise Aviso(f"Cierre {ruta.name} en Excel y repita.") from None


def revisar(a):
    ps, cs = m.periodos(a.periodo), m.clientes()
    r, car = m.revisar(ps, cs), m.cartera(cs)
    if not r["facturas"]:
        raise Aviso(f"No hay facturas de {a.periodo or 'este trimestre'}. Primero use «emitir».")
    nombre = (a.periodo or f"{ps[0][:4]}-Q{(int(ps[0][5:]) - 1) // 3 + 1}").upper()
    carpeta = m.REPORTES / nombre
    excel(r, car, carpeta / f"facturacion-{nombre}.xlsx")
    doc.reporte(r, car, nombre, carpeta / f"reporte-{nombre}.pdf")
    k = r["kpis"]
    muestra({"periodo": nombre, **{x: soles(k[x]) for x in ("facturado", "cobrado", "por_vencer", "vencido", "mora_critica")}, "cobranza": f"{k['cobranza']:.1%}",
             **{x: k[x] for x in ("facturas", "n_vencidas", "clientes_con_deuda", "ok", "revisar", "criticas", "faltantes", "sin_carpeta")},
             "observaciones": [{"cliente": f["codigo"], "mes": f["periodo"], "resultado": f["auditoria"], "motivos": f["motivos"]} for f in r["facturas"] if f["auditoria"] != "OK"][:25],
             "facturas_que_faltan": [f"{x['codigo']} {x['periodo']}" for x in r["faltantes"]][:25],
             "comprobacion_deuda": {"excel": soles(car["excel"]), "facturas": soles(car["facturas"]), "diferencias": [{**d, "excel": soles(d["excel"]), "facturas": soles(d["facturas"])} for d in car["diferencias"][:15]]},
             "archivos": [str(x) for x in sorted(carpeta.iterdir())]})


def cliente(a):
    cs = m.clientes()
    c = buscar(cs, a.quien)
    fs = [f for f in m.revisar(m.periodos("todo"), cs)["facturas"] if f["codigo"] == c["codigo"]]
    muestra({"codigo": c["codigo"], "nombre": c["nombre"], "plan": c["plan"], "mensualidad": soles(c["precio"]), "servicio": c["servicio"], "proximo_vencimiento": m.fecha(c["vence"]), "deuda_excel": soles(c["deuda"]), "correo": c["correo"],
             "facturas": [{"numero": f["numero"], "mes": f["periodo"], "vence": m.fecha(f["vence"]) if f["vence"] else None, "total": soles(f["total"] or 0), "estado": f["estado"], "dias": f["dias"], "revision": f["auditoria"], "motivos": f["motivos"], "archivo": str(f["ruta"])} for f in fs]})


# ---------- Correos ----------
def correos(a):
    ruta = m.DATA / "correos.xlsx"
    if ruta.exists():
        raise Aviso("data/correos.xlsx ya existe y no se reemplaza.")
    w = openpyxl.Workbook()
    s = w.active
    s.title = "Correos"
    s.append(["Código", "Cliente", "Correo"])
    for c in m.clientes().values():
        s.append([c["codigo"], c["nombre"], f"{c['codigo'].lower()}@example.com" if a.ficticios else ""])
    for x, an in zip("ABC", (12, 34, 34)):
        s.column_dimensions[x].width = an
        s[f"{x}1"].font = Font(bold=True)
    s.freeze_panes = "A2"
    ruta.parent.mkdir(parents=True, exist_ok=True)
    w.save(ruta)
    muestra({"creado": str(ruta), "clientes": s.max_row - 1})


def adjunto(ruta: Path) -> dict:
    ruta = ruta.resolve()
    return {"content": f"sha256:{hashlib.sha256(ruta.read_bytes()).hexdigest()}:{ruta.as_posix()}", "filename": ruta.name, "mimeType": "application/pdf"}


def mensaje(cfg, c, grupo, periodo, fs):
    n, lineas = c["nombre"].split()[0], []
    for f in fs:
        lineas.append(f"- {m.nombre_mes(f['periodo']).capitalize()}: {soles(f['total'])}, " + {"Pagada": "pagada", "Por vencer": f"vence el {m.fecha(f['vence'])}", "Vencida": f"venció el {m.fecha(f['vence'])}"}[f["estado"]] + f" (factura {f['numero']})")
    total = sum(f["total"] for f in fs if f["estado"] != "Pagada")
    if grupo == "vencidas":
        asunto = f"{cfg['negocio']}: tiene {len(fs)} {'factura vencida' if len(fs) == 1 else 'facturas vencidas'} por {soles(total)}"
        intro = f"Le escribimos porque su servicio de internet, plan {c['plan']}, tiene un pago pendiente:"
        if c["servicio"].lower() == "suspendido":
            intro = f"Su servicio de internet, plan {c['plan']}, está suspendido por falta de pago:"
    elif grupo == "por-vencer":
        asunto = f"{cfg['negocio']}: su factura de {m.nombre_mes(fs[0]['periodo'])} vence el {m.fecha(fs[0]['vence'])}"
        intro = f"Le recordamos el próximo pago de su servicio de internet, plan {c['plan']}:"
    else:
        asunto = f"{cfg['negocio']}: su factura de {m.nombre_mes(periodo)}"
        intro = f"Le enviamos la factura de su servicio de internet, plan {c['plan']}:"
    pago = ["", f"Total pendiente: {soles(total)}.", cfg["como_pagar"] or "Responda a este correo para coordinar su pago.", "Si ya pagó, ignore este aviso o envíenos su constancia."] if total else ["", "Gracias por su pago."]
    cuerpo = "\n".join([f"Hola, {n}:", "", intro, "", *lineas, *pago, "", "Las facturas adjuntas son muestras sin valor tributario.", "", "Saludos,", cfg["negocio"], *([cfg["contacto"]] if cfg["contacto"] else [])])
    return asunto, cuerpo


def preparar(grupo, periodo, cs, r, solo=None):
    """Todos los correos del grupo, ya redactados, y los clientes que quedan fuera por seguridad."""
    cfg, h = m.config(), m.hoy()
    real = cfg["modo"] == "real"
    por, malas = defaultdict(list), defaultdict(list)
    for f in r["facturas"]:
        (malas if f["auditoria"] == "CRÍTICO" else por)[f["codigo"]].append(f)
    faltan = {(x["codigo"], x["periodo"]) for x in r["faltantes"]}
    toca = {"vencidas": lambda f: f["estado"] == "Vencida", "por-vencer": lambda f: f["estado"] == "Por vencer" and 0 <= (f["vence"] - h).days <= cfg["aviso_dias"], "mes": lambda f: f["periodo"] == periodo}[grupo]
    candidatos = []
    for c in cs.values():
        if solo and c["codigo"] != solo:
            continue
        fs = [f for f in por[c["codigo"]] if toca(f)]
        mal = [f for f in malas[c["codigo"]] if grupo != "mes" or f["periodo"] == periodo]
        falta = [p for (x, p) in faltan if x == c["codigo"] and (d := m.vencimiento(c, p)) and (p == periodo if grupo == "mes" else d < h and d >= c["vence"] if grupo == "vencidas" else False)]
        if fs or mal or falta:
            candidatos.append((c, fs, mal, falta))
    candidatos.sort(key=lambda x: (-sum(f["total"] for f in x[1]), x[0]["codigo"]) if grupo == "vencidas" else (min((f["vence"] for f in x[1]), default=h), x[0]["codigo"]))
    listos, fuera = [], []
    for c, fs, mal, falta in candidatos:
        motivo = "; ".join(mal[0]["motivos"]) if mal else f"Falta la factura de {m.nombre_mes(falta[0])}" if falta else ""
        if not motivo and real and (not m.CORREO.match(c["correo"]) or m.RESERVADOS.search(c["correo"])):
            motivo = "Sin correo real en correos.xlsx"
        if motivo:
            fuera.append({"codigo": c["codigo"], "nombre": c["nombre"], "motivo": motivo})
            continue
        asunto, cuerpo = mensaje(cfg, c, grupo, periodo, fs)
        if not real:
            asunto, cuerpo = f"[PRUEBA {c['codigo']}] {asunto}", f"PRUEBA: en modo real, este correo sería para {c['nombre']} ({c['correo'] or 'sin correo'}).\n\n{cuerpo}"
        listos.append({"clave": f"{cfg['modo']}:{grupo}:{periodo}:{c['codigo']}", "c": c, "fs": fs, "para": c["correo"] if real else cfg["correo_prueba"], "asunto": asunto, "cuerpo": cuerpo})
    return listos, fuera


def ruta_cuenta(c):
    return m.REPORTES / "Estados de cuenta" / f"{m.hoy():%Y-%m}" / f"Estado-de-cuenta_{c['codigo']}.pdf"


def lote(a):
    cfg, cs = m.config(), m.clientes()
    periodo = m.periodos(a.periodo or f"{m.hoy():%Y-%m}")
    if len(periodo) != 1:
        raise Aviso("Indique un solo mes, por ejemplo 2026-12.")
    periodo = periodo[0]
    if cfg["modo"] != "real" and not m.CORREO.match(cfg["correo_prueba"]):
        raise Aviso("Está en modo prueba y falta «correo_prueba»: pregunte al dueño a qué correo suyo deben llegar las pruebas.")
    listos, fuera = preparar(a.grupo, periodo, cs, m.revisar(m.periodos("todo"), cs), buscar(cs, a.cliente)["codigo"] if a.cliente else None)
    env = leer_envios()
    nuevos = [x for x in listos if x["clave"] not in env]
    correos_ = []
    for x in nuevos[:max(0, min(a.cantidad, MAX_LOTE))]:
        adj = [f["ruta"] for f in x["fs"]][-5:]
        if a.grupo == "vencidas":
            adj.insert(0, doc.estado_cuenta(x["c"], x["fs"], ruta_cuenta(x["c"])))
        correos_.append({"clave": x["clave"], "cliente": x["c"]["nombre"], "to": [x["para"]], "subject": x["asunto"], "body": x["cuerpo"], "attachments": [adjunto(y) for y in adj]})
    escribe(m.DATA / "ultimo-lote.json", json.dumps({x["clave"]: {"destino": x["to"][0], "asunto": x["subject"]} for x in correos_}, ensure_ascii=False, indent=1))
    muestra({"modo": cfg["modo"], "grupo": a.grupo, "mes": periodo, "en_este_lote": len(correos_), "quedan_despues": len(nuevos) - len(correos_), "ya_preparados": len(listos) - len(nuevos),
             "omitidos_por_seguridad": len(fuera), "motivos": [f"{x['codigo']}: {x['motivo']}" for x in fuera[:15]], "correos": correos_})


def registrar(a):
    env, f = leer_envios(), m.DATA / "ultimo-lote.json"
    lote_ = json.loads(f.read_text(encoding="utf-8")) if f.is_file() else {}
    if a.clave not in env and a.clave not in lote_:
        raise Aviso(f"«{a.clave}» no está en el último lote.")
    modo, grupo, periodo, codigo = a.clave.split(":")
    e = env.get(a.clave) or {"codigo": codigo, "grupo": grupo, "periodo": periodo, "modo": modo, "destino": lote_[a.clave]["destino"], "asunto": lote_[a.clave]["asunto"]}
    if e.get("estado") == "enviado":
        raise Aviso("Ese correo ya figura como enviado.")
    e["borrador"] = a.borrador or e.get("borrador")
    e.update(estado="enviado" if a.enviado else "borrador", fecha=datetime.now().strftime("%d/%m/%Y %H:%M"))
    env[a.clave] = e
    escribe(m.DATA / "envios.json", json.dumps(env, ensure_ascii=False, indent=1))
    muestra({"registrado": a.clave, "estado": e["estado"]})


def envios(a):
    muestra([{"clave": k, **v} for k, v in leer_envios().items() if not a.estado or v["estado"] == a.estado])


# ---------- Panel ----------
def resumen_envios():
    return [{"k": k, "e": e["estado"], "f": e["fecha"], "id": e.get("borrador"), "para": e["destino"], "s": e.get("asunto", "")} for k, e in leer_envios().items()]


def datos_panel() -> dict:
    """Todo lo que muestra el panel, como {archivo: datos}."""
    cs, cfg = m.clientes(), m.config()
    car = m.cartera(cs)
    r, meses, h = car["revision"], m.periodos("todo"), m.hoy()
    if not meses:
        raise Aviso("Aún no hay facturas. Primero use «emitir».")
    b64 = lambda ruta: base64.b64encode(ruta.read_bytes()).decode()
    grupos = lambda val, clave: sorted(((n, sum(f["total"] for f in g)) for n, g in agrupa(val, clave).items()), key=lambda x: -x[1])

    def agrupa(val, clave):
        g = defaultdict(list)
        for f in val:
            g[cs[f["codigo"]][clave]].append(f)
        return g

    vistas, trimestres = {}, sorted({f"{x[:4]}-Q{(int(x[5:]) - 1) // 3 + 1}" for x in meses}, reverse=True)
    for v in [*trimestres, *reversed(meses), "todo"]:
        ps = [p for p in m.periodos(v) if p in meses]
        x = m.resumir(ps, [f for f in r["facturas"] if f["periodo"] in ps], [f for f in r["faltantes"] if f["periodo"] in ps])
        val = x["validas"]
        ven = [f for f in val if f["estado"] == "Vencida"]
        vistas[v] = {"nombre": "Todos los meses" if v == "todo" else m.nombre_mes(v) if "Q" not in v else f"{MESES_TRIMESTRE[int(v[-1]) - 1]} {v[:4]}", "kpis": {k: y for k, y in x["kpis"].items() if k != "sin_carpeta"},
                     "meses": [[p, *(sum(f["total"] for f in val if f["periodo"] == p and f["estado"] == e) for e in ("Pagada", "Por vencer", "Vencida"))] for p in ps],
                     "planes": grupos(val, "plan"), "distritos": grupos(ven, "distrito")[:6],
                     "antiguedad": [[n, sum(f["total"] for f in ven if lo <= f["dias"] <= hi)] for n, lo, hi in (("1 a 30 días", 1, 30), ("31 a 60 días", 31, 60), ("61 a 90 días", 61, 90), ("Más de 90 días", 91, 9999))]}

    grupo_pdf = lambda nombre: (int(re.search(r"CLI-(\d+)", nombre)[1]) - 1) // 25 if re.search(r"CLI-(\d+)", nombre) else 99
    filas, paquetes = [], defaultdict(dict)
    for f in r["facturas"]:
        g = grupo_pdf(f["archivo"])
        paquetes[g][f"{f['periodo']}/{f['archivo']}"] = base64.b64encode(m.pdf(f["ruta"])[0]).decode()
        c, fila = cs.get(f["codigo"]), {"n": f["numero"], "c": f["codigo"], "p": f["periodo"], "v": f["vence"], "t": f["total"], "b": f["base"], "i": f["igv"], "e": f["estado"], "d": f["dias"], "a": f["archivo"], "g": g}
        if f["auditoria"] != "OK":
            fila.update(r=f["auditoria"], m=f["motivos"])
        if not c or (f["nombre"], f["dni"], f["plan"]) != (c["nombre"], c["dni"], c["plan"]):
            fila.update(nom=f["nombre"], dni=f["dni"], plan=f["plan"])
        filas.append(fila)

    mes, avisos, cuentas = f"{h:%Y-%m}", {}, {}
    for g in GRUPOS:
        listos, fuera = preparar(g, mes, cs, r)
        avisos[g] = {"fuera": fuera, "correos": [{"k": x["clave"], "c": x["c"]["codigo"], "para": x["para"], "s": x["asunto"], "b": x["cuerpo"], "t": sum(f["total"] for f in x["fs"] if f["estado"] != "Pagada"),
                                                  "f": [f"{f['periodo']}/{f['archivo']}" for f in x["fs"]][-5:]} for x in listos]}
        if g == "vencidas":
            for x in listos:
                cuentas[x["c"]["codigo"]] = b64(doc.estado_cuenta(x["c"], x["fs"], ruta_cuenta(x["c"])))

    resumen = {"generado": datetime.now().astimezone().isoformat(timespec="minutes"), "hoy": h, "mes": mes, "config": {k: cfg[k] for k in ("negocio", "contacto", "como_pagar", "direccion", "modo", "correo_prueba", "aviso_dias", "mora_critica_dias")},
               "vistas": vistas, "faltantes": r["faltantes"], "cartera": {k: car[k] for k in ("excel", "facturas", "diferencias")},
               "clientes": [{"c": c["codigo"], "n": c["nombre"], "dni": c["dni"], "dir": c["direccion"], "dis": c["distrito"], "plan": c["plan"], "mb": c["megas"], "pr": c["precio"], "s": c["servicio"], "v": c["vence"], "deuda": c["deuda"], "mail": c["correo"]} for c in cs.values()],
               "envios": resumen_envios()}
    return {"resumen.json": resumen, "facturas.json": filas, "correos.json": avisos, "cuentas.json": cuentas, **{f"pdf-{g:02d}.json": x for g, x in sorted(paquetes.items())}}


def panel(a):
    """Copia para claude.ai: se publica junto a panel/index.html y sirve cuando la computadora no está conectada."""
    archivos, salida, cambiados = datos_panel(), m.RAIZ / "panel" / "datos", []
    for nombre, x in archivos.items():
        ruta = salida / nombre
        if isinstance(x, list):
            t = "[\n" + ",\n".join(json.dumps(y, ensure_ascii=False, separators=(",", ":"), default=str) for y in x) + "\n]"
        else:
            t = "{\n" + ",\n".join(json.dumps(str(k)) + ":" + json.dumps(y, ensure_ascii=False, separators=(",", ":"), default=str) for k, y in x.items()) + "\n}"
        if not ruta.is_file() or ruta.read_text(encoding="utf-8") != t:
            escribe(ruta, t)
            cambiados.append(nombre)
    muestra({"clientes": len(archivos["resumen.json"]["clientes"]), "facturas": len(archivos["facturas.json"]), "publicar": [{"as": f"datos/{n}", "path": (salida / n).resolve().as_posix()} for n in cambiados]})


MESES_TRIMESTRE = ("Enero a marzo", "Abril a junio", "Julio a septiembre", "Octubre a diciembre")
CAMPOS_PANEL = ("negocio", "contacto", "como_pagar", "direccion", "correo_prueba")


def documentos_panel(ruta):
    """Lee lo que devuelve db_list: un JSON o uno por línea. Devuelve {id: datos}."""
    texto, docs = Path(ruta).read_text(encoding="utf-8-sig"), {}
    try:
        bloques = [json.loads(texto)]
    except ValueError:
        bloques = []
        for l in texto.splitlines():
            try:
                bloques.append(json.loads(l))
            except ValueError:
                pass
    while bloques:
        b = bloques.pop(0)
        if isinstance(b, list):
            bloques += b
        elif isinstance(b, dict) and isinstance(b.get("data"), dict) and b.get("id"):
            docs[str(b["id"])] = b["data"]
        elif isinstance(b, dict):
            bloques += [x for x in (b.get("docs"), b.get("documents")) if x]
    return docs


def cumplir(pedidos: dict) -> dict:
    """Cumple los pedidos hechos en el panel. Solo admite los tipos de esta lista."""
    cs, hechos = m.clientes(), {}
    for id_, o in sorted(pedidos.items(), key=lambda x: str(x[1].get("creada"))):
        if o.get("estado") != "pendiente":
            continue
        try:
            if o.get("tipo") == "corregir":
                p = m.periodos(str(o.get("periodo")))
                if len(p) != 1:
                    raise Aviso("Falta el mes.")
                n = 0
                r = m.revisar(p, cs)
                con_error = {x["codigo"] for x in r["faltantes"]} | {f["codigo"] for f in r["facturas"] if f["auditoria"] == "CRÍTICO"} & set(cs)
                for c in ([o["codigo"]] if o.get("codigo") else sorted(con_error)):
                    if c in con_error:
                        _reemite(cs, c, p[0])
                        n += 1
                nota = f"{n} {'factura corregida' if n == 1 else 'facturas corregidas'}" if n else "No había errores que corregir"
            elif o.get("tipo") == "emitir":
                p = str(o.get("periodo"))
                if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", p):
                    raise Aviso("El mes no es válido.")
                n = 0
                for c in cs.values():
                    if m.vencimiento(c, p) and not ruta_factura(p, c["codigo"]).exists():
                        doc.factura(c, p, ruta_factura(p, c["codigo"]))
                        n += 1
                nota = f"{n} facturas nuevas de {m.nombre_mes(p)}"
            elif o.get("tipo") == "configurar":
                cambios = {k: str(v).strip()[:300] for k, v in (o.get("datos") or {}).items() if k in CAMPOS_PANEL}
                for k, v in cambios.items():
                    cambia(k, v)
                nota = f"Datos guardados: {len(cambios)}"
            elif o.get("tipo") == "actualizar":
                nota = "Datos actualizados"
            else:
                raise Aviso("Pedido desconocido.")
            hechos[id_] = {"estado": "hecha", "nota": nota}
        except (Aviso, KeyError, PermissionError) as e:
            hechos[id_] = {"estado": "rechazada", "nota": "Un archivo está abierto en otro programa. Ciérrelo y repita." if isinstance(e, PermissionError) else str(e)}
    return hechos


def aplicar(a):
    muestra(cumplir(documentos_panel(a.archivo)))


def anotar(correos_) -> dict:
    """Trae al registro local los correos creados o enviados desde el panel."""
    env, n = leer_envios(), 0
    for e in correos_:
        k = str(e.get("clave", ""))
        if not re.fullmatch(r"(prueba|real):(vencidas|por-vencer|mes):\d{4}-\d{2}:CLI-\d+", k) or e.get("estado") not in ("borrador", "enviado", "borrado"):
            continue
        if e["estado"] == "borrado":
            if env.get(k, {}).get("estado") == "borrador":
                del env[k]
                n += 1
            continue
        if env.get(k, {}).get("estado") == "enviado" or env.get(k, {}).get("estado") == e["estado"]:
            continue
        modo, grupo, periodo, codigo = k.split(":")
        env[k] = {"codigo": codigo, "grupo": grupo, "periodo": periodo, "modo": modo, "destino": str(e.get("para", "")), "asunto": str(e.get("asunto", "")), "borrador": e.get("borrador"), "estado": e["estado"], "fecha": str(e.get("fecha", ""))}
        n += 1
    if n:
        escribe(m.DATA / "envios.json", json.dumps(env, ensure_ascii=False, indent=1))
    return {"importados": n, "total": len(env)}


def importar(a):
    muestra(anotar(documentos_panel(a.archivo).values()))


# ---------- Ejecución automática en la nube ----------
ERRORES_EJEMPLO = "CLI-0001,CLI-0006,CLI-0008,CLI-0013,CLI-0022,CLI-0028"


def _callado(f, **k):
    """Ejecuta una orden sin mostrar su salida."""
    with contextlib.redirect_stdout(io.StringIO()):
        f(argparse.Namespace(**k))


def nube(a):
    """La nube empieza con una copia limpia del repositorio: crea lo que falta, revisa y prepara los correos. No envía nada."""
    inicio, h = datetime.now(), m.hoy()
    if a.correo:
        cambia("correo_prueba", a.correo.strip())
    cfg = m.config()
    if cfg["modo"] != "prueba":
        raise Aviso("La ejecución automática solo trabaja en modo prueba.")
    if not m.CORREO.match(cfg["correo_prueba"]):
        raise Aviso("Falta el correo del dueño para las pruebas: use --correo.")
    ejemplo = Path(cfg["clientes"]).as_posix() == "ejemplo/clientes.xlsx"
    if a.envios:
        anotar(documentos_panel(a.envios).values())
    if not (m.DATA / "correos.xlsx").exists():
        _callado(correos, ficticios=ejemplo)
    meses = [f"{(h.year * 12 + h.month - 1 - i) // 12}-{(h.month - 1 - i) % 12 + 1:02d}" for i in range(3, -1, -1)]
    for p in meses:
        _callado(emitir, periodo=p)
    if ejemplo and not (m.DATA / "errores-de-ejemplo.json").exists():
        _callado(sembrar_errores, periodo="2026-12" if "2026-12" in meses else meses[-1], clientes=ERRORES_EJEMPLO)
    cs = m.clientes()
    r = m.revisar(m.periodos("todo"), cs)
    listos, fuera = preparar("vencidas", f"{h:%Y-%m}", cs, r)
    salida = io.StringIO()
    with contextlib.redirect_stdout(salida):
        lote(argparse.Namespace(grupo="vencidas", periodo=None, cliente=None, cantidad=a.cantidad))
    l, k = json.loads(salida.getvalue()), r["kpis"]
    con_error = {f["codigo"] for f in r["facturas"] if f["auditoria"] == "CRÍTICO"} | {x["codigo"] for x in r["faltantes"]}
    escribe(m.DATA / "ejecucion.json", json.dumps({
        "id": f"{inicio:%Y%m%d-%H%M%S}", "inicio": inicio.astimezone().isoformat(timespec="seconds"), "hoy": str(h), "meses": meses,
        "facturas": k["facturas"], "con_error": len(con_error), "vencido": k["vencido"], "clientes_con_deuda": k["clientes_con_deuda"],
        "ya_preparados": l["ya_preparados"], "quedan": l["quedan_despues"], "fuera": [{"c": x["codigo"], "n": x["nombre"], "m": x["motivo"]} for x in fuera],
        "lote": [{"clave": x["clave"], "c": x["clave"].split(":")[-1], "n": x["cliente"], "para": x["to"][0], "asunto": x["subject"], "cuerpo": x["body"]} for x in l["correos"]]}, ensure_ascii=False, indent=1))
    muestra({"facturas_revisadas": k["facturas"], "clientes_con_error": len(con_error), "ya_preparados": l["ya_preparados"], "borradores_por_crear": len(l["correos"]), "correos": l["correos"]})


def nube_cierre(a):
    """Compara lo que había que hacer con lo registrado. Devuelve los documentos que van a la base de datos del panel."""
    ruta = m.DATA / "ejecucion.json"
    if not ruta.is_file():
        raise Aviso("No hay una ejecución abierta. Primero use «nube».")
    e, env = json.loads(ruta.read_text(encoding="utf-8")), leer_envios()
    hechos = [x for x in e["lote"] if env.get(x["clave"], {}).get("borrador")]
    faltan = [x["n"] for x in e["lote"] if x not in hechos]
    doc_ = {k: e[k] for k in ("inicio", "hoy", "meses", "facturas", "con_error", "vencido", "clientes_con_deuda", "ya_preparados", "quedan", "fuera")}
    doc_.update(fin=datetime.now().astimezone().isoformat(timespec="seconds"), estado="parcial" if faltan or a.nota else "completa", nota=a.nota.strip()[:500],
                borradores=[{"k": x["clave"], "c": x["c"], "n": x["n"]} for x in hechos], sin_crear=faltan)
    muestra({"ejecuciones": {e["id"]: doc_},
             "envios": {x["clave"]: {"clave": x["clave"], "estado": "borrador", "fecha": env[x["clave"]]["fecha"], "borrador": env[x["clave"]]["borrador"], "para": x["para"], "asunto": x["asunto"], "cuerpo": x["cuerpo"]} for x in hechos}})


def cambia(campo, v):
    cfg = m.config()
    if campo not in cfg:
        raise Aviso(f"No existe «{campo}». Campos: {', '.join(cfg)}.")
    if campo == "correo_prueba" and v and (not m.CORREO.match(v) or m.RESERVADOS.search(v)):
        raise Aviso("Ese correo no es válido.")
    if campo == "negocio" and not v:
        raise Aviso("Escriba el nombre del negocio.")
    if campo == "modo" and v not in ("prueba", "real"):
        raise Aviso("El modo es «prueba» o «real».")
    if isinstance(cfg[campo], (int, float)):
        try:
            v = type(cfg[campo])(v)
        except ValueError:
            raise Aviso(f"«{campo}» debe ser un número.") from None
    cfg[campo] = v
    escribe(m.RAIZ / "config.json", json.dumps(cfg, ensure_ascii=False, indent=2) + "\n")


def configurar(a):
    if a.campo:
        cambia(a.campo, (a.valor or "").strip())
    muestra(m.config())


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Facturación con Claude. El periodo es 2026-12, 2026-Q4 o todo.")
    s = p.add_subparsers(dest="orden", required=True)
    def orden(nombre, f, ayuda, *args):
        x = s.add_parser(nombre, help=ayuda)
        for n, o in args:
            x.add_argument(n, **o)
        x.set_defaults(f=f)
    per, cli = ("--periodo", {}), ("--cliente", {"help": "código, DNI o nombre"})
    orden("revisar", revisar, "compara PDF y Excel, y crea los reportes", per)
    orden("cliente", cliente, "facturas y deuda de un cliente", ("quien", {}))
    orden("emitir", emitir, "crea las facturas que falten de un mes", ("periodo", {}))
    orden("corregir", corregir, "vuelve a emitir las críticas y las que faltan", per, cli, ("--confirmar", {"action": "store_true"}))
    orden("lote", lote, "prepara correos para Gmail", ("grupo", {"choices": GRUPOS}), per, cli, ("--cantidad", {"type": int, "default": 5}))
    orden("registrar", registrar, "anota un borrador creado o enviado", ("clave", {}), ("--borrador", {}), ("--enviado", {"action": "store_true"}))
    orden("envios", envios, "correos ya preparados", ("--estado", {"choices": ("borrador", "enviado")}))
    orden("configurar", configurar, "muestra o cambia un dato", ("campo", {"nargs": "?"}), ("valor", {"nargs": "?"}))
    orden("panel", panel, "prepara los datos del panel")
    orden("aplicar", aplicar, "cumple los pedidos hechos en el panel", ("archivo", {}))
    orden("importar", importar, "trae los correos hechos en el panel", ("archivo", {}))
    orden("correos", correos, "crea data/correos.xlsx", ("--ficticios", {"action": "store_true"}))
    orden("sembrar-errores", sembrar_errores, "errores conocidos para practicar", ("periodo", {}), ("--clientes", {"help": "seis códigos separados por comas"}))
    orden("nube", nube, "ejecución automática: revisa y prepara los correos", ("--correo", {"help": "correo del dueño para las pruebas"}), ("--envios", {"help": "registro leído del panel"}), ("--cantidad", {"type": int, "default": 5}))
    orden("nube-cierre", nube_cierre, "termina la ejecución automática y da el registro para el panel", ("--nota", {"default": ""}))
    a = p.parse_args()
    try:
        a.f(a)
    except Aviso as e:
        print(f"AVISO: {e}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()

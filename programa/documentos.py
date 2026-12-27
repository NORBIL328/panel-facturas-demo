"""Crea los PDF: factura de muestra, estado de cuenta del cliente y reporte para el dueño."""
import io
from collections import defaultdict
from pathlib import Path

from fpdf import FPDF

from motor import config, fecha, hoy, importes, nombre_mes, numero, soles, vencimiento

AZUL, CELESTE, FONDO, BORDE, TEXTO, GRIS, ROJO, VERDE = (15, 36, 68), (22, 119, 200), (242, 246, 252), (205, 215, 230), (30, 38, 48), (95, 108, 125), (176, 42, 32), (20, 110, 60)
PIE = "Muestra sin valor tributario. No reemplaza al comprobante electrónico autorizado por SUNAT."


def _t(x) -> str:
    x = str(x)
    for a, b in (("—", "-"), ("–", "-"), ("“", '"'), ("”", '"'), ("’", "'"), ("≤", "<=")):
        x = x.replace(a, b)
    return x.encode("latin-1", "replace").decode("latin-1")


class Doc(FPDF):
    pie = PIE

    def __init__(self):
        super().__init__("P", "mm", "A4")
        self.set_margins(12, 12, 12)
        self.set_auto_page_break(True, 20)
        self.add_page()

    def footer(self):
        self.set_y(-15)
        self.letra("I", 7.5, GRIS)
        self.cell(0, 4, _t(self.pie), align="C", new_x="LMARGIN", new_y="NEXT")
        self.cell(0, 4, _t(f"Página {self.page_no()}"), align="C")

    def letra(self, estilo="", tam=9.0, color=TEXTO):
        self.set_font("Helvetica", estilo, tam)
        self.set_text_color(*color)

    def en(self, x, y, w, texto, h=5, align="L", fill=False, corta=True):
        self.set_xy(x, y)
        texto = _t(texto)
        while corta and texto and self.get_string_width(texto) > w - 1:
            texto = texto[:-1]
        self.cell(w, h, texto, align=align, fill=fill)

    def cabecera(self, titulo, sub, caja=None):
        cfg = config()
        self.set_fill_color(*AZUL)
        self.rect(0, 0, 210, 34, "F")
        self.letra("B", 16, (255, 255, 255))
        self.en(12, 8, 115 if caja else 186, titulo, 7)
        self.letra("", 9, (210, 224, 242))
        for i, s in enumerate([s for s in sub if s][:3]):
            self.en(12, 15.5 + i * 4.8, 115 if caja else 186, s)
        if caja:
            self.set_fill_color(255, 255, 255)
            self.rect(132, 6, 66, 22, "F")
            self.set_fill_color(*CELESTE)
            self.letra("B", 11, (255, 255, 255))
            self.en(132, 6, 66, caja[0], 9, "C", True)
            self.letra("B", 11.5, AZUL)
            self.en(132, 17, 66, caja[1], 8, "C")

    def tabla(self, cols, filas, alto=6.2, tam=8.2):
        """cols: (título, ancho, alineación). Repite el encabezado al cambiar de página."""
        def cab():
            self.set_x(12)
            self.set_fill_color(*AZUL)
            self.set_draw_color(*BORDE)
            self.letra("B", tam, (255, 255, 255))
            for t, w, a in cols:
                self.cell(w, alto + 0.8, _t(t), border=1, align=a, fill=True)
            self.ln()
        cab()
        for i, f in enumerate(filas):
            if self.get_y() + alto > 277:
                self.add_page()
                cab()
            self.set_x(12)
            self.set_fill_color(*(FONDO if i % 2 == 0 else (255, 255, 255)))
            for (t, w, a), v in zip(cols, f):
                self.letra("", tam, ROJO if str(v).startswith(("Vencida", "CRÍTICO")) else TEXTO)
                v = _t(v)
                while self.get_string_width(v) > w - 2:
                    v = v[:-1]
                self.cell(w, alto, v, border=1, align=a, fill=True)
            self.ln()


def factura(c: dict, periodo: str, ruta: Path, **cambios) -> Path:
    """cambios: solo para sembrar errores de ejemplo y en las pruebas."""
    cfg, vence = config(), vencimiento(c, periodo)
    d = {**c, "numero": numero(c["codigo"], periodo), "vence_factura": vence, "total": c["precio"], **cambios}
    base, igv = importes(d["total"])
    igv = cambios.get("igv", igv)
    p = Doc()
    p.cabecera(cfg["negocio"], [f"RUC {cfg['ruc']}" if cfg["ruc"] else "", cfg["direccion"], cfg["contacto"]], ("FACTURA - MUESTRA", d["numero"]))
    p.set_fill_color(*FONDO)
    p.set_draw_color(*BORDE)
    p.rect(12, 41, 186, 42, "DF")
    p.letra("B", 9.5, CELESTE)
    p.en(16, 44, 90, "DATOS DEL CLIENTE")
    p.en(114, 44, 80, "DATOS DE LA FACTURA")
    izq = [("Cliente:", d["nombre"]), ("DNI:", d["dni"]), ("Código:", d["codigo"]), ("Dirección:", d["direccion"]), ("Distrito:", d["distrito"])]
    der = [("Número:", d["numero"]), ("Periodo:", nombre_mes(periodo)), ("Vence:", fecha(d["vence_factura"])), ("Plan:", d["plan"]), ("Moneda:", "Soles (S/)")]
    for i, (a, b) in enumerate(zip(izq, der)):
        y = 51 + i * 6
        for x, w, (e, v) in ((16, 72, a), (114, 60, b)):
            p.letra("B", 8.5, GRIS)
            p.en(x, y, 22, e)
            p.letra("", 9)
            p.en(x + 22, y, w, v)
    p.set_xy(12, 91)
    p.tabla([("Descripción", 126, "L"), ("Cant.", 18, "C"), ("Importe (S/)", 42, "R")],
            [(f"Servicio de internet, plan {d['plan']}, {d['megas']} Mbps, {nombre_mes(periodo)}", 1, f"{d['total'] / 100:,.2f}")], 10, 9.5)
    y = p.get_y() + 6
    p.set_draw_color(*BORDE)
    for i, (e, v) in enumerate((("Valor de venta:", base), ("IGV:", igv), ("TOTAL:", d["total"]))):
        ultimo = i == 2
        p.set_fill_color(*(AZUL if ultimo else (255, 255, 255)))
        p.letra("B" if ultimo else "", 11 if ultimo else 10, (255, 255, 255) if ultimo else TEXTO)
        p.set_xy(124, y + i * 9)
        p.cell(38, 9, _t(e), border=1, align="R", fill=True)
        p.cell(36, 9, soles(v), border=1, align="R", fill=True)
    p.letra("B", 9, AZUL)
    p.en(12, y, 104, "CÓMO PAGAR")
    p.set_xy(12, y + 6)
    p.letra("", 9)
    p.multi_cell(104, 4.8, _t(cfg["como_pagar"] or "Escríbanos para coordinar su pago."), align="L")
    p.set_title(_t(f"{d['numero']} - {d['codigo']}"))
    ruta.parent.mkdir(parents=True, exist_ok=True)
    p.output(str(ruta))
    return ruta


def estado_cuenta(c: dict, facturas: list[dict], ruta: Path) -> Path:
    """Solo lleva datos de este cliente."""
    cfg = config()
    assert all(f["codigo"] == c["codigo"] for f in facturas)
    p = Doc()
    p.cabecera(cfg["negocio"], ["Estado de cuenta", f"Al {fecha(hoy())}"], ("ESTADO DE CUENTA", c["codigo"]))
    p.letra("B", 13, AZUL)
    p.en(12, 42, 186, c["nombre"], 7)
    p.letra("", 9.5, GRIS)
    p.en(12, 49, 186, f"DNI {c['dni']}  |  Plan {c['plan']}  |  Mensualidad {soles(c['precio'])}  |  Servicio {c['servicio'].lower()}")
    venc = sum(f["total"] for f in facturas if f["estado"] == "Vencida")
    prox = sum(f["total"] for f in facturas if f["estado"] == "Por vencer")
    for i, (e, v, col) in enumerate((("DEUDA VENCIDA", venc, ROJO if venc else VERDE), ("POR VENCER", prox, AZUL), ("TOTAL PENDIENTE", venc + prox, AZUL))):
        x = 12 + i * 63
        p.set_fill_color(*FONDO)
        p.set_draw_color(*BORDE)
        p.rect(x, 59, 60, 20, "DF")
        p.letra("B", 8, GRIS)
        p.en(x + 4, 62, 52, e)
        p.letra("B", 15, col)
        p.en(x + 4, 68, 52, soles(v), 7)
    p.set_xy(12, 87)
    p.tabla([("Periodo", 42, "L"), ("Factura", 36, "C"), ("Vence", 28, "C"), ("Estado", 46, "L"), ("Total", 34, "R")],
            [(nombre_mes(f["periodo"]).capitalize(), f["numero"], fecha(f["vence"]), f["estado"] + (f" hace {f['dias']} días" if f["dias"] > 1 else " hace 1 día" if f["dias"] else ""), soles(f["total"])) for f in facturas], 7.5, 9.5)
    p.ln(6)
    p.letra("B", 9.5, AZUL)
    p.cell(0, 6, _t("CÓMO PAGAR"), new_x="LMARGIN", new_y="NEXT")
    p.letra("", 9.5)
    p.multi_cell(0, 5, _t((cfg["como_pagar"] or "Responda a este correo para coordinar su pago.") + "\nSi ya pagó, ignore este aviso o envíenos su constancia."), align="L")
    ruta.parent.mkdir(parents=True, exist_ok=True)
    p.output(str(ruta))
    return ruta


def _graficos(r: dict) -> bytes:
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure
    AZ, NA, RO = "#2a78d6", "#8fa3bd", "#c4452f"
    fig = Figure(figsize=(9.6, 6.2), dpi=170, layout="constrained")
    fig.get_layout_engine().set(hspace=0.08, wspace=0.06)
    FigureCanvasAgg(fig)
    (a, b), (c, d) = fig.subplots(2, 2)
    val, ps = r["validas"], r["kpis"]["periodos"]
    S = lambda f: sum(x["total"] for x in f) / 100000

    base = [0.0] * len(ps)
    for e, col in (("Pagada", AZ), ("Por vencer", NA), ("Vencida", RO)):
        v = [S([f for f in val if f["periodo"] == p and f["estado"] == e]) for p in ps]
        a.bar(range(len(ps)), v, 0.55, bottom=base, color=col, label=e, edgecolor="white", linewidth=1.5)
        base = [x + y for x, y in zip(base, v)]
    for i, t in enumerate(base):
        a.text(i, t, f"{t:.1f}", ha="center", va="bottom", fontsize=8.5)
    a.set_xticks(range(len(ps)), [nombre_mes(p).split()[0].capitalize() for p in ps])
    a.set_ylim(0, max(base + [1]) * 1.3)
    a.legend(ncols=3, loc="upper left", fontsize=8, frameon=False)
    a.set_title("Facturado por mes (miles de S/)")

    def barras(ax, datos, titulo, color):
        datos = datos[::-1]
        ax.barh(range(len(datos)), [v for _, v in datos], 0.6, color=color)
        ax.set_yticks(range(len(datos)), [n for n, _ in datos])
        ax.set_xlim(0, max([v for _, v in datos] + [0.1]) * 1.18)
        for i, (_, v) in enumerate(datos):
            ax.text(v, i, f" {v:.1f}", va="center", fontsize=8.5)
        ax.set_title(titulo)
        ax.set_xticks([])

    def por(clave, filtro=lambda f: True):
        g = defaultdict(list)
        for f in val:
            if filtro(f):
                g[r["clientes"][f["codigo"]][clave]].append(f)
        return sorted(((n, S(x)) for n, x in g.items()), key=lambda x: -x[1])

    barras(b, por("plan"), "Facturado por plan (miles de S/)", AZ)
    ven = [f for f in val if f["estado"] == "Vencida"]
    barras(c, [(n, S([f for f in ven if lo <= f["dias"] <= hi])) for n, lo, hi in (("1 a 30 días", 1, 30), ("31 a 60 días", 31, 60), ("61 a 90 días", 61, 90), ("Más de 90 días", 91, 9999))], "Vencido por antigüedad (miles de S/)", RO)
    barras(d, por("distrito", lambda f: f["estado"] == "Vencida")[:6], "Los 6 distritos con más deuda (miles)", RO)
    for ax in (a, b, c, d):
        ax.spines[["top", "right"]].set_visible(False)
        ax.title.set_fontsize(10.5)
        ax.title.set_fontweight("bold")
        ax.title.set_position((0, 1))
        ax.title.set_ha("left")
        ax.tick_params(labelsize=8.5, length=0)
    for ax in (b, c, d):
        ax.spines["bottom"].set_visible(False)
    s = io.BytesIO()
    fig.savefig(s, format="png")
    return s.getvalue()


def reporte(r: dict, car: dict, titulo: str, ruta: Path) -> Path:
    """Para el dueño. Lleva datos de todos los clientes: nunca se adjunta a un cliente."""
    k, cfg = r["kpis"], config()
    p = Doc()
    p.pie = f"{cfg['negocio']} | Uso interno: contiene datos de varios clientes. No enviar a clientes."
    p.cabecera(f"Reporte de facturación - {titulo}", [cfg["negocio"], f"Generado el {fecha(hoy())} con clientes.xlsx y {k['facturas']} facturas PDF"])
    fichas = [("FACTURADO", soles(k["facturado"]), f"IGV incluido: {soles(k['igv'])}"), ("COBRADO", soles(k["cobrado"]), f"{k['cobranza']:.1%} de lo facturado"),
              ("VENCIDO", soles(k["vencido"]), f"{k['n_vencidas']} facturas, {k['clientes_con_deuda']} clientes"), ("POR VENCER", soles(k["por_vencer"]), "Aún dentro del plazo"),
              (f"MORA MAYOR A {cfg['mora_critica_dias']} DÍAS", soles(k["mora_critica"]), f"{k['mora_critica'] / k['vencido']:.1%} de lo vencido" if k["vencido"] else "Sin deuda vencida"),
              ("REVISIÓN DE FACTURAS", f"{k['criticas']} críticas", f"{k['revisar']} por revisar, {k['ok']} correctas, {k['faltantes']} faltan")]
    for i, (e, v, s) in enumerate(fichas):
        x, y = 12 + i % 3 * 63, 40 + i // 3 * 24
        p.set_fill_color(*FONDO)
        p.set_draw_color(*BORDE)
        p.rect(x, y, 60, 21, "DF")
        p.letra("B", 7.8, GRIS)
        p.en(x + 3.5, y + 2, 55, e)
        p.letra("B", 14, AZUL)
        p.en(x + 3.5, y + 7.5, 55, v, 6.5)
        p.letra("", 7.8, GRIS)
        p.en(x + 3.5, y + 14.5, 55, s)
    p.image(io.BytesIO(_graficos(r)), 12, 91, 186)
    p.set_xy(12, 216)
    p.letra("B", 11, AZUL)
    p.cell(0, 7, _t("Comprobación de la deuda"), new_x="LMARGIN", new_y="NEXT")
    p.letra("", 9.5)
    dif = car["excel"] - car["facturas"]
    p.multi_cell(0, 5, _t(f"Deuda según clientes.xlsx: {soles(car['excel'])}. Facturas vencidas de todos los meses: {soles(car['facturas'])}. "
                          + ("Coinciden." if not car["diferencias"] else f"Diferencia: {soles(dif)}. Clientes con diferencia: {len(car['diferencias'])}. " + "; ".join(f"{d['codigo']} ({d['motivo'][0].lower() + d['motivo'][1:]})" for d in car["diferencias"][:8]) + ".")), align="L")
    p.add_page()
    malas = [f for f in r["facturas"] if f["auditoria"] != "OK"]
    p.letra("B", 11, AZUL)
    p.cell(0, 8, _t(f"Facturas con observaciones ({len(malas)}) y faltantes ({k['faltantes']})"), new_x="LMARGIN", new_y="NEXT")
    filas = [(f["codigo"] or f["archivo"], f["periodo"], f["auditoria"], "; ".join(f["motivos"])) for f in sorted(malas, key=lambda f: f["auditoria"])[:40]]
    filas += [(x["codigo"], x["periodo"], "FALTA", f"No hay factura de {soles(x['total'])}") for x in r["faltantes"][:20]]
    if filas:
        p.tabla([("Cliente", 22, "L"), ("Mes", 18, "C"), ("Resultado", 22, "C"), ("Motivo", 124, "L")], filas, 6.4, 8.2)
    else:
        p.letra("", 9.5)
        p.cell(0, 6, "Todas las facturas coinciden con el Excel.", new_x="LMARGIN", new_y="NEXT")
    deben = defaultdict(list)
    for f in r["validas"]:
        if f["estado"] == "Vencida":
            deben[f["codigo"]].append(f)
    top = sorted(deben.items(), key=lambda x: (-sum(f["total"] for f in x[1]), x[0]))[:20]
    p.ln(6)
    if p.get_y() > 230:
        p.add_page()
    p.letra("B", 11, AZUL)
    p.cell(0, 8, _t(f"Clientes con más deuda vencida en el periodo ({len(top)} de {len(deben)})"), new_x="LMARGIN", new_y="NEXT")
    p.tabla([("Código", 22, "L"), ("Cliente", 58, "L"), ("Plan", 28, "L"), ("Servicio", 24, "L"), ("Fact.", 12, "C"), ("Días", 14, "C"), ("Vencido", 28, "R")],
            [(c, r["clientes"][c]["nombre"], r["clientes"][c]["plan"], r["clientes"][c]["servicio"], len(f), max(x["dias"] for x in f), soles(sum(x["total"] for x in f))) for c, f in top], 6.2, 8.4)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    p.output(str(ruta))
    return ruta

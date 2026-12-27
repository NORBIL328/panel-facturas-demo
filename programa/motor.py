"""Lee clientes.xlsx y las facturas PDF, las compara y calcula. No usa internet ni modifica clientes.xlsx."""
import calendar, json, os, re, zlib
from collections import defaultdict
from datetime import date, datetime
from functools import lru_cache
from pathlib import Path

import openpyxl

RAIZ = Path(os.environ.get("FACTURAS_RAIZ") or Path(__file__).resolve().parent.parent)
FACTURAS, REPORTES, DATA = RAIZ / "Facturas", RAIZ / "Reportes", RAIZ / "data"
MESES = "enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre".split()
RESERVADOS = re.compile(r"@(.+\.)?(example\.(com|org|net)|[^@]*\.(example|invalid|test|localhost))$", re.I)
CORREO = re.compile(r"^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$")


class Aviso(Exception):
    """Un problema que el dueño puede resolver."""


def hoy() -> date:
    fijo = os.environ.get("FACTURAS_HOY")
    return date.fromisoformat(fijo) if fijo else date.today()


def config() -> dict:
    """config.json es privado y no se sube a GitHub. La primera vez se crea desde config.ejemplo.json."""
    ruta = RAIZ / "config.json"
    if not ruta.is_file():
        ejemplo = RAIZ / "config.ejemplo.json"
        if not ejemplo.is_file():
            raise Aviso("Faltan config.json y config.ejemplo.json.")
        ruta.write_text(ejemplo.read_text(encoding="utf-8"), encoding="utf-8")
    return json.loads(ruta.read_text(encoding="utf-8"))


def soles(centimos: int) -> str:
    return f"{'-' if centimos < 0 else ''}S/ {abs(centimos) / 100:,.2f}"


def fecha(d: date) -> str:
    return d.strftime("%d/%m/%Y")


def nombre_mes(periodo: str) -> str:
    a, m = periodo.split("-")
    return f"{MESES[int(m) - 1]} {a}"


def periodos(texto: str | None) -> list[str]:
    """2026-12, 2026-Q4 o todo. Sin texto: el trimestre de hoy."""
    h = hoy()
    texto = (texto or f"{h.year}-Q{(h.month - 1) // 3 + 1}").upper()
    if texto == "TODO":
        return sorted(p.name for p in FACTURAS.glob("????-??") if p.is_dir())
    if m := re.fullmatch(r"(\d{4})-Q([1-4])", texto):
        fin = int(m[2]) * 3
        return [f"{m[1]}-{x:02d}" for x in range(fin - 2, fin + 1)]
    if re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", texto):
        return [texto]
    raise Aviso(f"No entiendo el periodo «{texto}». Use 2026-12, 2026-Q4 o todo.")


# ---------- Clientes ----------
def _dia(v) -> date | None:
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def clientes() -> dict[str, dict]:
    ruta = (RAIZ / config()["clientes"]).resolve()
    if not ruta.is_file():
        raise Aviso(f"No encuentro el Excel de clientes: {ruta}. Corrija «clientes» en config.json.")
    try:
        libro = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    except PermissionError:
        raise Aviso("No puedo leer clientes.xlsx. Ciérrelo en Excel y repita.") from None
    filas = libro["Clientes"].iter_rows(values_only=True)
    col = {str(n).strip(): i for i, n in enumerate(next(filas)) if n}
    faltan = [c for c in ("Código", "DNI", "Cliente", "Plan", "Mensualidad (S/)", "Fecha de alta", "Próximo vencimiento", "Servicio") if c not in col]
    if faltan:
        raise Aviso(f"A clientes.xlsx le faltan columnas: {', '.join(faltan)}.")
    correos, salida = leer_correos(), {}
    for n, f in enumerate(filas, 2):
        dato = lambda c: f[col[c]] if c in col and col[c] < len(f) else None
        codigo = str(dato("Código") or "").strip()
        if not codigo:
            continue
        alta, vence, precio = _dia(dato("Fecha de alta")), _dia(dato("Próximo vencimiento")), dato("Mensualidad (S/)")
        if not (alta and vence and isinstance(precio, (int, float)) and precio > 0):
            raise Aviso(f"Revise la fila {n} de clientes.xlsx ({codigo}): falta una fecha o la mensualidad.")
        if codigo in salida:
            raise Aviso(f"El código {codigo} está repetido en clientes.xlsx.")
        c = {k: str(dato(t) or "").strip() for k, t in (("dni", "DNI"), ("nombre", "Cliente"), ("distrito", "Distrito"), ("direccion", "Dirección"), ("plan", "Plan"), ("servicio", "Servicio"))}
        c.update(codigo=codigo, precio=round(precio * 100), megas=dato("Velocidad (Mbps)"), alta=alta, vence=vence,
                 ultimo_pago=_dia(dato("Último pago")), correo=str(dato("Correo") or correos.get(codigo) or "").strip())
        # Igual que la columna «Meses vencidos» del Excel.
        h = hoy()
        c["meses_vencidos"] = 0 if vence >= h else (h.year - vence.year) * 12 + h.month - vence.month - (h.day < vence.day) + 1
        c["deuda"] = c["meses_vencidos"] * c["precio"]
        salida[codigo] = c
    libro.close()
    return salida


def leer_correos() -> dict[str, str]:
    ruta = DATA / "correos.xlsx"
    if not ruta.is_file():
        return {}
    libro = openpyxl.load_workbook(ruta, read_only=True)
    r = {str(f[0]).strip(): str(f[2] or "").strip() for f in libro.active.iter_rows(min_row=2, values_only=True) if f[0] and len(f) > 2}
    libro.close()
    return r


def vencimiento(c: dict, periodo: str) -> date | None:
    """El día en que ese cliente paga ese mes. None si aún no era cliente."""
    a, m = map(int, periodo.split("-"))
    if (a, m) < (c["alta"].year, c["alta"].month):
        return None
    if (a, m) == (c["vence"].year, c["vence"].month):
        return c["vence"]
    return date(a, m, min(max(c["alta"].day, c["vence"].day), calendar.monthrange(a, m)[1]))


def estado(c: dict, vence: date) -> tuple[str, int]:
    """Lo dice clientes.xlsx: lo anterior al próximo vencimiento ya está pagado."""
    if vence < c["vence"]:
        return "Pagada", 0
    dias = (hoy() - vence).days
    return ("Vencida", dias) if dias > 0 else ("Por vencer", 0)


def numero(codigo: str, periodo: str) -> str:
    return f"FM01-{periodo[2:4]}{periodo[5:7]}{int(re.sub(r'\D', '', codigo)):04d}"


def importes(total: int) -> tuple[int, int]:
    base = round(total / (1 + config()["igv"]))
    return base, total - base


# ---------- Lectura de PDF ----------
@lru_cache(maxsize=20000)
def _pdf(ruta: str, cambio: int, peso: int) -> tuple[bytes, list[str]]:
    b = Path(ruta).read_bytes()
    return b, _textos(b)


def pdf(ruta: Path) -> tuple[bytes, list[str]]:
    """Contenido y textos de un PDF. Solo lo vuelve a leer si el archivo cambió."""
    s = ruta.stat()
    return _pdf(str(ruta), s.st_mtime_ns, s.st_size)


def _textos(contenido: bytes) -> list[str]:
    salida = []
    for s in re.findall(rb"stream\r?\n(.*?)endstream", contenido, re.S):
        try:
            s = zlib.decompressobj().decompress(s)  # ignora el salto de línea final
        except zlib.error:
            pass
        for t in re.findall(rb"\(((?:\\.|[^\\()])*)\)\s*Tj", s):
            salida.append(re.sub(rb"\\([()\\])", rb"\1", t).decode("latin-1").strip())
    return salida


def _centimos(t: str) -> int | None:
    m = re.search(r"-?[\d,]+\.\d\d", t or "")
    return round(float(m[0].replace(",", "")) * 100) if m else None


def leer_factura(ruta: Path) -> dict:
    t = pdf(ruta)[1]
    tras = lambda e: next((t[i + 1] for i, x in enumerate(t[:-1]) if x == e), "")
    d = {"archivo": ruta.name, "ruta": ruta, "periodo": ruta.parent.name}
    d.update(numero=tras("Número:"), codigo=tras("Código:"), dni=tras("DNI:"), nombre=tras("Cliente:"), plan=tras("Plan:"),
             base=_centimos(tras("Valor de venta:")), igv=_centimos(tras("IGV:")), total=_centimos(tras("TOTAL:")))
    try:
        d["vence"] = datetime.strptime(tras("Vence:"), "%d/%m/%Y").date()
    except ValueError:
        d["vence"] = None
    d["legible"] = bool(d["numero"] and d["codigo"] and d["total"] is not None and d["vence"])
    return d


# ---------- Comparación ----------
def revisar(lista: list[str], cs: dict | None = None) -> dict:
    cs = cs or clientes()
    facturas, vistas = [], defaultdict(list)
    faltan_carpetas = [p for p in lista if not (FACTURAS / p).is_dir()]
    lista = [p for p in lista if p not in faltan_carpetas]
    for p in lista:
        for ruta in sorted((FACTURAS / p).glob("*.pdf")):
            f = leer_factura(ruta)
            facturas.append(f)
            if f["legible"]:
                vistas[(f["codigo"], p)].append(f)
    for f in facturas:
        graves, leves = [], []
        c = cs.get(f["codigo"])
        f.update(estado="", dias=0, esperado=None, repetida=False)
        if not f["legible"]:
            graves.append("No se pudo leer la factura")
        elif not c:
            graves.append(f"El cliente {f['codigo']} no está en clientes.xlsx")
        else:
            debe = vencimiento(c, f["periodo"])
            f["estado"], f["dias"] = estado(c, debe or f["vence"])
            f["esperado"] = c["precio"]
            if f["dni"] != c["dni"]:
                graves.append(f"DNI {f['dni']}; en el Excel es {c['dni']}")
            if f["nombre"] != c["nombre"]:
                graves.append(f"A nombre de {f['nombre']}; en el Excel es {c['nombre']}")
            if f["total"] != c["precio"]:
                # Una factura ya pagada pudo emitirse con el precio anterior.
                (leves if f["estado"] == "Pagada" else graves).append(f"Total {soles(f['total'])}; la mensualidad es {soles(c['precio'])}")
            if f["plan"] != c["plan"]:
                leves.append(f"Plan {f['plan']}; en el Excel es {c['plan']}")
            if f["vence"] != debe:
                leves.append(f"Vence {fecha(f['vence'])}; según el Excel es {fecha(debe) if debe else 'antes del alta'}")
            if f["numero"] != numero(f["codigo"], f["periodo"]):
                leves.append(f"Número {f['numero']}; se esperaba {numero(f['codigo'], f['periodo'])}")
            if len(vistas[(f["codigo"], f["periodo"])]) > 1:
                graves.append("Hay más de una factura del mismo mes")
                f["repetida"] = vistas[(f["codigo"], f["periodo"])][0] is not f
        if f["legible"] and (f["base"], f["igv"]) != importes(f["total"]):
            graves.append(f"Mal calculada: {soles(f['base'] or 0)} + IGV {soles(f['igv'] or 0)} no corresponde a {soles(f['total'])}")
        f["auditoria"] = "CRÍTICO" if graves else "REVISAR" if leves else "OK"
        f["motivos"] = graves + leves
    faltantes = [{"codigo": c["codigo"], "nombre": c["nombre"], "periodo": p, "total": c["precio"]}
                 for p in lista for c in cs.values() if vencimiento(c, p) and vencimiento(c, p) >= c["alta"] and (c["codigo"], p) not in vistas]
    r = resumir(lista, facturas, faltantes)
    r["kpis"]["sin_carpeta"] = faltan_carpetas
    return {**r, "clientes": cs}


def resumir(lista: list[str], facturas: list[dict], faltantes: list[dict]) -> dict:
    # Cada factura cuenta una vez; sin cliente o ilegibles quedan fuera de los totales.
    v = [f for f in facturas if f["estado"] and not f["repetida"]]
    suma = lambda x: sum(f["total"] for f in x)
    est = lambda e: [f for f in v if f["estado"] == e]
    venc = est("Vencida")
    k = {"periodos": lista, "facturas": len(facturas), "facturado": suma(v), "cobrado": suma(est("Pagada")),
         "por_vencer": suma(est("Por vencer")), "vencido": suma(venc), "n_vencidas": len(venc), "clientes_con_deuda": len({f["codigo"] for f in venc}),
         "mora_critica": suma([f for f in venc if f["dias"] > config()["mora_critica_dias"]]), "igv": sum(f["igv"] or 0 for f in v),
         **{a: sum(f["auditoria"] == n for f in facturas) for a, n in (("ok", "OK"), ("revisar", "REVISAR"), ("criticas", "CRÍTICO"))},
         "faltantes": len(faltantes)}
    k["cobranza"] = k["cobrado"] / k["facturado"] if k["facturado"] else 0
    return {"kpis": k, "facturas": facturas, "validas": v, "faltantes": faltantes}


def cartera(cs: dict) -> dict:
    """Comprobación aparte: la deuda del Excel contra las facturas vencidas de todos los meses."""
    r = revisar(periodos("todo"), cs)
    por, vence_hoy = defaultdict(int), defaultdict(int)
    for f in r["validas"]:
        if f["estado"] == "Vencida":
            por[f["codigo"]] += f["total"]
        elif f["estado"] == "Por vencer" and f["vence"] == hoy():
            vence_hoy[f["codigo"]] += f["total"]
    dif = [{"codigo": c["codigo"], "nombre": c["nombre"], "excel": c["deuda"], "facturas": por[c["codigo"]],
            # Con deuda previa, la fórmula del Excel cuenta la factura el mismo día en que vence.
            "motivo": "Una factura vence hoy: el Excel ya la cuenta como deuda" if vence_hoy[c["codigo"]] and por[c["codigo"]] + vence_hoy[c["codigo"]] == c["deuda"] else "Revise sus facturas"} for c in cs.values() if c["deuda"] != por[c["codigo"]]]
    return {"excel": sum(c["deuda"] for c in cs.values()), "facturas": sum(por.values()), "diferencias": dif, "revision": r}

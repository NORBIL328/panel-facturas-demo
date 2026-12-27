"""Lo ejecuta GitHub cada mañana: crea las facturas ficticias al día de hoy, las revisa y renueva la página.
No envía correos ni usa claves. Para probarlo en su computadora:  python automatico.py"""
import calendar, contextlib, io, json, os, shutil, sys, tempfile
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

AQUI, LIMA = Path(__file__).resolve().parent, timezone(timedelta(hours=-5))
AHORA = datetime.now(LIMA)
HOY = date.fromisoformat(os.environ["FACTURAS_HOY"]) if os.environ.get("FACTURAS_HOY") else AHORA.date()
TMP = Path(tempfile.mkdtemp(prefix="facturas-"))
os.environ.update(FACTURAS_RAIZ=str(TMP), FACTURAS_HOY=str(HOY))
sys.path.insert(0, str(AQUI / "programa"))


def excel_al_dia():
    """Mueve las fechas del Excel de ejemplo, hecho en diciembre de 2026, para que la demostración no envejezca."""
    import openpyxl
    n = (HOY.year - 2026) * 12 + HOY.month - 12
    libro = openpyxl.load_workbook(AQUI / "ejemplo" / "clientes.xlsx")
    for fila in libro["Clientes"].iter_rows(min_row=2):
        for c in fila:
            if isinstance(c.value, datetime):
                a, m = divmod(c.value.year * 12 + c.value.month - 1 + n, 12)
                c.value = c.value.replace(year=a, month=m + 1, day=min(c.value.day, calendar.monthrange(a, m + 1)[1]))
    (TMP / "ejemplo").mkdir()
    libro.save(TMP / "ejemplo" / "clientes.xlsx")
    shutil.copy(AQUI / "ejemplo" / "config.json", TMP / "config.json")


def renueva() -> dict:
    excel_al_dia()
    import facturas
    import motor as m
    # Dirección inventada: solo prepara los textos. En la página, cada visitante escribe la suya.
    facturas.cambia("correo_prueba", "demo@panel-ficticio.pe")
    with contextlib.redirect_stdout(io.StringIO()):
        facturas.nube(facturas.argparse.Namespace(correo=None, envios=None, cantidad=1))
        facturas.cambia("correo_prueba", "")
        facturas.panel(None)
    nuevos = TMP / "panel" / "datos"
    r = {n: json.loads((nuevos / f"{n}.json").read_text(encoding="utf-8")) for n in ("resumen", "facturas", "correos")}
    e = json.loads((TMP / "data" / "ejecucion.json").read_text(encoding="utf-8"))
    if len(r["resumen"]["clientes"]) != 60 or len(r["facturas"]) < 200:
        raise RuntimeError("Los datos salieron incompletos.")
    for f in (AQUI / "datos").glob("*.json"):
        if f.name != "ejecuciones.json":
            f.unlink()
    for f in nuevos.glob("*.json"):
        shutil.copy(f, AQUI / "datos" / f.name)
    return {"estado": "completa", "facturas": e["facturas"], "con_error": e["con_error"], "vencido": e["vencido"], "avisos": len(r["correos"]["vencidas"]["correos"])}


def main() -> int:
    ruta = AQUI / "datos" / "ejecuciones.json"
    historial = json.loads(ruta.read_text(encoding="utf-8")) if ruta.is_file() else []
    x = {"inicio": AHORA.isoformat(timespec="seconds"), "origen": "automatica" if os.environ.get("GITHUB_EVENT_NAME") == "schedule" else "manual"}
    try:
        x.update(renueva())
    except Exception as error:
        print(f"{type(error).__name__}: {error}", file=sys.stderr)
        x.update(estado="fallo", nota="El programa no pudo terminar. El detalle está en GitHub, en la pestaña Actions.")
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    ruta.write_text("[\n" + ",\n".join(json.dumps(y, ensure_ascii=False) for y in [x, *historial][:60]) + "\n]\n", encoding="utf-8")
    print(json.dumps(x, ensure_ascii=False))
    return 1 if x["estado"] == "fallo" else 0


if __name__ == "__main__":
    sys.exit(main())

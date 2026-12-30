"""
SEGUIMIENTO ESSILOR - actualiza la base de trabajos y el tablero web con el Excel del proveedor.

  1. Lee la pestaña "Concentrado" de los Operadora*.xlsx que falten por cargar.
  2. Actualiza base_trabajos.sqlite (todos los trabajos, por JOB; reglas en base_trabajos.py).
  3. Genera index.html con los últimos días (45 por omisión) para consulta web.

No sube nada a internet: al terminar puede abrir la página de GitHub para subirlo.
La columna CLIENTE nunca se copia, porque el sitio es público.

Uso: desde el Panel de Control, o  python actualizar_estatus.py
     --config=ruta  --salida=ruta     (pruebas: ni la base ni el index.html reales cambian)
     --importar=carpeta               (al crear la base: también toma los Excel de esa carpeta)
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
import warnings
from collections import Counter
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import load_workbook

import base_trabajos as B

warnings.filterwarnings("ignore", module="openpyxl")

BASE = Path(__file__).resolve().parent
RAIZ = BASE.parent
CONFIG = RAIZ / "config_estatus.json"
TALLERES = RAIZ / "TALLER_CUENTA.xlsx"
PAGINA = BASE / "index.html"
BASE_DATOS = RAIZ / "base_trabajos.sqlite"
COPIAS_BASE = 10
RESPALDOS = RAIZ / "Respaldos"
COPIA_DRIVE = Path("G:/Mi unidad/Automatización/tablero/Estatus_trabajos_por_taller")
URL_SUBIR = "https://github.com/rafamp1/CentroVision/upload/main"
MESES = "ene feb mar abr may jun jul ago sep oct nov dic".split()

# Columna en index.html -> cómo se reconoce en el Excel (sin acentos, en mayúsculas)
COLUMNAS = {
    "CUENTA": r"^CUENTA$",
    "FECHA ENTRADA": r"FECHA ENTRADA",
    "folio taller": r"FOLIO",
    "# PO": r"(^|[^A-Z])P\.?O\.?([^A-Z]|$)|^RX\b",
    "JOB": r"^JOB$",
    "ORDEN": r"^ORDEN$",
    "ESTATUS": r"^ESTATUS$",
    "FECHA TENTATIVA DE TERMINO": r"TENTATIVA",
    "FECHA TERMINO LAB": r"TERMINO LAB|FECHA TERMINO$",
    "GUIAS DE ENVIO": r"GUIA",
}
FECHAS = {"FECHA ENTRADA", "FECHA TENTATIVA DE TERMINO", "FECHA TERMINO LAB"}
TEXTOS = {"folio taller", "# PO", "GUIAS DE ENVIO"}


def log(texto: str = "") -> None:
    print(texto, flush=True)


def argumento(nombre: str) -> str | None:
    prefijo = f"--{nombre}="
    return next((a[len(prefijo):] for a in sys.argv[1:] if a.startswith(prefijo)), None)


def leer_config() -> dict:
    cfg = {"archivo": "", "dias_web": 45, "copiar_drive": False,
           "abrir_pagina": True, "abrir_github": True}
    ruta = Path(argumento("config") or CONFIG)
    if ruta.exists():
        cfg.update(json.loads(ruta.read_text(encoding="utf-8-sig")).get("general", {}))
    return cfg


def sin_acentos(texto) -> str:
    plano = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in plano if not unicodedata.combining(c))


def limpio(encabezado) -> str:
    return re.sub(r"\s+", " ", sin_acentos(encabezado or "")).strip().upper()


def excel_por_cargar(cfg: dict, ultima: str | None) -> list[Path]:
    """El elegido en el panel o, en automático, los que sean más nuevos que la última carga (si la base
    está vacía, todos), del más viejo al más nuevo."""
    if cfg["archivo"]:
        ruta = (RAIZ / cfg["archivo"]).resolve()
        if not ruta.is_file():
            sys.exit(f"No existe el Excel elegido: {ruta}")
        return [ruta]
    carpetas = [Path(argumento("importar"))] if argumento("importar") else []
    # Si el mismo archivo está en las dos carpetas, vale el de la carpeta del proyecto
    por_nombre = {r.name.lower(): r for c in [*carpetas, BASE] for r in c.glob("*.xlsx")
                  if r.name.lower().startswith("operadora")}
    if not por_nombre:
        sys.exit(f"No hay ningún Operadora*.xlsx en {BASE}")
    return sorted((r for r in por_nombre.values() if ultima is None or B.fecha_excel(r) > ultima),
                  key=lambda r: r.stat().st_mtime)


def tiene_concentrado(excel: Path) -> bool:
    libro = load_workbook(excel, read_only=True)
    hojas = [h.strip().lower() for h in libro.sheetnames]
    libro.close()
    return "concentrado" in hojas


def leer_talleres() -> list[dict]:
    libro = load_workbook(TALLERES, read_only=True, data_only=True)
    filas = list(libro.worksheets[0].iter_rows(values_only=True))
    libro.close()
    titulos = [limpio(t) for t in filas[0]]
    if "TALLER" not in titulos or "CUENTA" not in titulos:
        sys.exit(f"{TALLERES.name} debe tener las columnas CUENTA y TALLER.")
    t, c = titulos.index("TALLER"), titulos.index("CUENTA")
    return [{"TALLER": str(f[t]).strip(), "CUENTA": entero(f[c])}
            for f in filas[1:] if f[t] is not None and f[c] is not None]


def entero(valor):
    return int(valor) if isinstance(valor, float) and valor.is_integer() else valor


def a_texto(valor) -> str | None:
    return None if valor is None else (str(entero(valor)).strip() or None)


def a_fecha(valor) -> str | None:
    if isinstance(valor, datetime):
        return valor.strftime("%Y-%m-%d %H:%M")
    if isinstance(valor, date):
        return valor.strftime("%Y-%m-%d 00:00")
    if isinstance(valor, time):          # una hora sin día no es una fecha
        return None
    return a_texto(valor)


def parte(valores: list, cumple) -> float:
    """Qué proporción de los valores no vacíos cumple la condición."""
    return sum(1 for v in valores if cumple(v)) / len(valores) if valores else 0.0


def ubicar_columnas(titulos: list[str], filas: list[tuple], cuentas: set[str]) -> dict[str, int]:
    """Ubica cada dato por su rótulo y lo confirma por su contenido. Si el rótulo cambió, no está o
    no corresponde al contenido, busca entre las columnas restantes la que tenga ese contenido."""
    columnas = [[f[i] for f in filas] for i in range(len(titulos))]
    llenos = [[v for v in c if a_texto(v) is not None] for c in columnas]
    es_fecha = lambda v: isinstance(v, (datetime, date))
    es_numero = lambda v: re.fullmatch(r"\d{5,9}", a_texto(v)) is not None
    es_folio = lambda v: re.fullmatch(r"\d{6,8}\W?(-?\w{1,3})?", a_texto(v)) is not None
    lugar: dict[str, int] = {}

    def concluidos() -> list[bool] | None:
        if "ESTATUS" not in lugar:
            return None
        return [limpio(v) == "CONCLUIDO" for v in columnas[lugar["ESTATUS"]]]

    def llenado(i: int, en_concluidos: bool) -> float:
        """Alto si la columna se llena solo en trabajos concluidos (o solo en los no concluidos)."""
        hechos = concluidos()
        if hechos is None:
            return 0.0
        dentro = [a_texto(v) is not None for v, h in zip(columnas[i], hechos) if h == en_concluidos]
        fuera = [a_texto(v) is not None for v, h in zip(columnas[i], hechos) if h != en_concluidos]
        if not dentro or not fuera or not any(dentro):
            return 0.0
        return 1 - sum(fuera) / len(fuera)

    def igual_a_rx(i: int) -> float:
        """Sin RX, el proveedor repite el folio en # PO: distingue al folio de JOB y ORDEN."""
        if "# PO" not in lugar:
            return 0.0
        pares = [(a_texto(x), a_texto(y)) for x, y in zip(columnas[i], columnas[lugar["# PO"]])]
        return parte([(x, y) for x, y in pares if y and not y.upper().startswith("RX")], lambda t: t[0] == t[1])

    def contenido(nombre: str, i: int) -> float:
        v = llenos[i]
        if nombre == "CUENTA":
            return parte(v, lambda x: a_texto(x) in cuentas)
        if nombre == "ESTATUS":
            texto = parte(v, lambda x: isinstance(x, str) and not re.search(r"\d", x))
            return texto if any(limpio(x) == "CONCLUIDO" for x in v) and len({limpio(x) for x in v}) <= 40 else 0.0
        if nombre == "# PO":
            # Hay reportes con pocos RX; ninguna otra columna los trae
            return min(1.0, 4 * parte(v, lambda x: a_texto(x).upper().startswith("RX")))
        if nombre == "folio taller":
            return parte(v, es_folio)
        if nombre in ("JOB", "ORDEN"):
            return parte(v, es_numero)
        if nombre in FECHAS:
            return parte(v, es_fecha)
        # Guía: mezcla de números y textos como PENDIENTE; nunca nombres de personas
        return parte(v, lambda x: re.search(r"\d|PENDIENTE|TRANSITO|RUTA|ENTREG|RECOG|LOCAL", limpio(x)))

    # 1. Por rótulo, si el contenido lo confirma (o si la columna viene vacía)
    for nombre, patron in COLUMNAS.items():
        for i, titulo in enumerate(titulos):
            if (i not in lugar.values() and titulo and re.search(patron, titulo)
                    and (not llenos[i] or contenido(nombre, i) >= 0.6)):
                lugar[nombre] = i
                break

    # 2. Las que falten, por contenido
    orden = ["CUENTA", "ESTATUS", "# PO", "folio taller", "FECHA ENTRADA", "FECHA TERMINO LAB",
             "FECHA TENTATIVA DE TERMINO", "JOB", "ORDEN", "GUIAS DE ENVIO"]
    habitual = {n: k + (k > 0) for k, n in enumerate(COLUMNAS)}      # CLIENTE va en la segunda columna
    for nombre in (n for n in orden if n not in lugar):
        opciones = []
        for i in range(len(titulos)):
            if i in lugar.values() or not llenos[i]:
                continue
            puntos = contenido(nombre, i)
            extra = 0.0
            if nombre == "folio taller":
                extra = igual_a_rx(i)
            elif nombre == "FECHA ENTRADA":
                puntos = min(puntos, len(llenos[i]) / len(filas))
            elif nombre in ("FECHA TERMINO LAB", "GUIAS DE ENVIO"):
                puntos = min(puntos, llenado(i, True))
            elif nombre == "FECHA TENTATIVA DE TERMINO":
                puntos = min(puntos, llenado(i, False))
            if puntos >= 0.8:
                opciones.append((round(extra, 1), -abs(i - habitual[nombre]), i))
        if opciones:
            i = max(opciones)[2]
            lugar[nombre] = i
            log(f"Aviso: \"{nombre}\" viene con el rótulo \"{titulos[i] or '(sin rótulo)'}\"; "
                "se reconoció por su contenido.")

    faltan = [n for n in COLUMNAS if n not in lugar]
    if faltan:
        sys.exit("No encontré en \"Concentrado\", ni por rótulo ni por contenido: " + ", ".join(faltan)
                 + f"\nEncabezados del archivo: {[t for t in titulos if t]}")
    return lugar


def leer_trabajos(excel: Path, cuentas: set[str]) -> list[dict]:
    try:
        libro = load_workbook(excel, read_only=True, data_only=True)
    except PermissionError:
        sys.exit(f"No se pudo leer {excel.name}: ciérralo en Excel y vuelve a ejecutar.")
    hoja = next((h for h in libro.worksheets if h.title.strip().lower() == "concentrado"), None)
    if hoja is None:
        sys.exit(f"{excel.name} no tiene una pestaña llamada \"Concentrado\".")
    # La hoja trae decenas de miles de renglones vacíos al final
    filas = [f for f in hoja.iter_rows(values_only=True) if any(v is not None for v in f)]
    libro.close()
    if len(filas) < 2:
        sys.exit("La pestaña \"Concentrado\" está vacía.")

    ancho = max(map(len, filas))
    filas = [tuple(f) + (None,) * (ancho - len(f)) for f in filas]
    lugar = ubicar_columnas([limpio(t) for t in filas[0]], filas[1:], cuentas)

    trabajos = []
    for fila in filas[1:]:
        if not re.search(r"\d", a_texto(fila[lugar["JOB"]]) or ""):
            continue
        r = {}
        for nombre in COLUMNAS:
            valor = fila[lugar[nombre]]
            if nombre in FECHAS:
                r[nombre] = a_fecha(valor)
            elif nombre in TEXTOS:
                r[nombre] = a_texto(valor)
            elif nombre == "ESTATUS":
                estatus = limpio(a_texto(valor))
                r[nombre] = {"ANTIREFLEJO": "ANTIRREFLEJO"}.get(estatus, estatus)
            else:
                r[nombre] = entero(valor)
        trabajos.append(r)
    if not trabajos:
        sys.exit("La pestaña \"Concentrado\" no tiene renglones con JOB.")
    return trabajos


def patron_bloque(id_bloque: str) -> re.Pattern:
    return re.compile(rf'(<script id="{id_bloque}" type="application/json">)(.*?)(</script>)', re.S)


def leer_bloque(html: str, id_bloque: str):
    encontrado = patron_bloque(id_bloque).search(html)
    if not encontrado:
        sys.exit(f"{PAGINA.name} no tiene el bloque \"{id_bloque}\"; ¿es la versión correcta del tablero?")
    return json.loads(encontrado.group(2))


def poner_bloque(html: str, id_bloque: str, datos) -> str:
    texto = json.dumps(datos, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    return patron_bloque(id_bloque).sub(lambda m: m.group(1) + texto + m.group(3), html, count=1)


def respaldar(ahora: datetime) -> None:
    RESPALDOS.mkdir(exist_ok=True)
    marca = f"{ahora:%Y-%m-%d %H%M%S}"
    shutil.copy2(PAGINA, RESPALDOS / f"index {marca}.html")
    if BASE_DATOS.exists():
        shutil.copy2(BASE_DATOS, RESPALDOS / f"base_trabajos {marca}.sqlite")
        for vieja in sorted(RESPALDOS.glob("base_trabajos ????-??-?? ??????.sqlite"))[:-COPIAS_BASE]:
            vieja.unlink()
    log(f"Respaldo de la versión anterior: Respaldos ({marca})")


def main() -> None:
    cfg = leer_config()
    salida = Path(argumento("salida") or PAGINA)
    prueba = salida != PAGINA
    html = PAGINA.read_bytes().decode("utf-8")
    for bloque in ("data-jobs", "data-talleres", "data-meta"):
        leer_bloque(html, bloque)
    talleres = leer_talleres()
    cuentas = {str(t["CUENTA"]) for t in talleres}
    ahora = datetime.now()

    # Se trabaja sobre una copia: si algo falla, la base queda como estaba
    temporal_base = BASE_DATOS.with_name("base_trabajos.tmp.sqlite")
    temporal_base.unlink(missing_ok=True)
    if BASE_DATOS.exists():
        shutil.copy2(BASE_DATOS, temporal_base)
    con = B.abrir(temporal_base)
    try:
        inicial = B.ultima(con) is None
        excels = excel_por_cargar(cfg, B.ultima(con))
        if not excels:
            log("No hay Excel nuevo por cargar; se rehace la página con lo guardado.")
        for excel in excels:
            if inicial and not tiene_concentrado(excel):
                log(f"Se omite {excel.name}: no tiene pestaña \"Concentrado\".")
                continue
            fecha = B.fecha_excel(excel)
            log(f"Excel del proveedor: {excel.name}  (modificado {datetime.fromisoformat(fecha):%d/%m/%Y %H:%M})")
            c = B.aplicar(con, leer_trabajos(excel, cuentas), excel.name, fecha)
            log(f"   {c['nuevos']:,} nuevos, {c['actualizados']:,} actualizados ({c['concluidos']:,} se concluyeron), "
                f"{c['sin_cambio']:,} sin cambios")
            if c["reabiertos"]:
                log(f"   AVISO: {len(c['reabiertos'])} vienen abiertos pero ya estaban concluidos; se dejan "
                    f"concluidos: {', '.join(c['reabiertos'][:8])}{'…' if len(c['reabiertos']) > 8 else ''}")
        if B.ultima(con) is None:
            sys.exit("No se cargó ningún Excel.")
        B.completar(con, talleres)
        con.commit()
        dias = int(cfg["dias_web"])
        trabajos = B.para_web(con, dias)
        ultima = B.ultima(con)
        nombre = con.execute("SELECT archivo FROM cargas WHERE fecha_excel = ?", (ultima,)).fetchone()[0]
        total = con.execute("SELECT COUNT(*) FROM trabajos").fetchone()[0]
        situacion = dict(con.execute("SELECT situacion, COUNT(*) FROM trabajos GROUP BY 1").fetchall())
        sin_taller = con.execute("SELECT cuenta, COUNT(*) FROM trabajos WHERE taller LIKE 'Sin taller%' "
                                 "GROUP BY 1 ORDER BY 2 DESC").fetchall()
        con.close()

        hora = f"{ahora.hour % 12 or 12}:{ahora:%M} {'a.m.' if ahora.hour < 12 else 'p.m.'}"
        meta = {"archivo": nombre, "n": len(trabajos), "dias": dias,
                "fecha": f"{ahora.day} {MESES[ahora.month - 1]}, {hora}"}
        html = poner_bloque(html, "data-jobs", trabajos)
        html = poner_bloque(html, "data-talleres", talleres)
        html = poner_bloque(html, "data-meta", meta)

        if not prueba:
            respaldar(ahora)
            os.replace(temporal_base, BASE_DATOS)
        temporal = salida.with_suffix(".tmp")
        temporal.write_bytes(html.encode("utf-8"))
        os.replace(temporal, salida)
    finally:
        con.close()
        temporal_base.unlink(missing_ok=True)

    # ---------- resumen ----------
    log()
    log(f"Base local: {total:,} trabajos   ({', '.join(f'{k}: {n:,}' for k, n in sorted(situacion.items()))})")
    log(f"Página web: {len(trabajos):,} trabajos de los últimos {dias} días")
    for estatus, n in Counter(r["ESTATUS"] for r in trabajos if "VISTO" not in r).most_common():
        log(f"   {estatus or '(sin estatus)':<24}{n:>6,}")
    viejos = sum("VISTO" in r and r["ESTATUS"] not in ("CONCLUIDO", "CANCELADO") for r in trabajos)
    if viejos:
        log(f"   {'Sin actualización':<24}{viejos:>6,}   (abiertos que ya no vienen en el Excel)")
    if sin_taller:
        log("AVISO: cuentas sin taller en TALLER_CUENTA.xlsx: " + ", ".join(f"{c} ({n})" for c, n in sin_taller))

    if cfg["copiar_drive"]:
        if COPIA_DRIVE.is_dir():
            shutil.copy2(salida, COPIA_DRIVE / "index.html")
            log(f"Copia en Drive: {COPIA_DRIVE}")
        else:
            log(f"AVISO: no se copió a Drive, no está disponible {COPIA_DRIVE}")

    log()
    log(f"Listo: {salida}")
    log("Falta publicarlo: sube ese index.html en " + URL_SUBIR)

    if cfg["abrir_pagina"]:
        os.startfile(salida)
    if cfg["abrir_github"]:
        subprocess.Popen(f'explorer /select,"{salida}"')
        os.startfile(URL_SUBIR)


if __name__ == "__main__":
    main()

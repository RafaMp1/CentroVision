"""
Base local de trabajos del laboratorio (SQLite). Un renglón por JOB: cada Excel del proveedor
actualiza los JOB que trae, agrega los nuevos y conserva los que ya no vienen.

Reglas:
  - Un trabajo CONCLUIDO no se reabre, aunque un Excel posterior lo traiga abierto.
  - Un dato vacío o mal capturado ("BUSCAR") no reemplaza a uno bueno.
  - Si cambia el folio, el anterior se guarda en folios_anteriores y también se puede buscar.
  - Un Excel más viejo que lo ya guardado solo agrega trabajos que no existían.
"""

from __future__ import annotations

import re
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path

CAMPOS = {                                   # columna del Excel -> columna de la base
    "CUENTA": "cuenta", "folio taller": "folio", "# PO": "rx", "ORDEN": "orden", "ESTATUS": "estatus",
    "FECHA ENTRADA": "entrada", "FECHA TENTATIVA DE TERMINO": "tentativa",
    "FECHA TERMINO LAB": "termino", "GUIAS DE ENVIO": "guia",
}
ESQUEMA = """
CREATE TABLE IF NOT EXISTS trabajos (
    job TEXT PRIMARY KEY, folio TEXT, rx TEXT, orden TEXT, cuenta TEXT, taller TEXT, estatus TEXT,
    entrada TEXT, tentativa TEXT, termino TEXT, guia TEXT, folios_anteriores TEXT,
    primer_excel TEXT NOT NULL, ultimo_excel TEXT NOT NULL, archivo TEXT NOT NULL, situacion TEXT);
CREATE TABLE IF NOT EXISTS cargas (
    archivo TEXT, fecha_excel TEXT, cargado TEXT, renglones INTEGER, nuevos INTEGER, actualizados INTEGER,
    PRIMARY KEY (archivo, fecha_excel));
"""


def fecha_excel(ruta: Path) -> str:
    return datetime.fromtimestamp(ruta.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")


def abrir(ruta: Path) -> sqlite3.Connection:
    con = sqlite3.connect(ruta)
    con.row_factory = sqlite3.Row
    con.executescript(ESQUEMA)
    return con


def es_folio(v) -> bool:
    return re.fullmatch(r"\d{6,8}\W?(-?\w{1,3})?", v or "") is not None


def es_rx(v) -> bool:
    return (v or "").upper().startswith("RX")


def aplicar(con: sqlite3.Connection, trabajos: list[dict], archivo: str, fecha: str) -> dict:
    """Aplica un Excel a la base. No confirma (commit): lo decide quien llama."""
    cuenta = {"nuevos": 0, "actualizados": 0, "sin_cambio": 0, "reabiertos": [], "concluidos": 0}
    existentes = {r["job"]: dict(r) for r in con.execute("SELECT * FROM trabajos")}
    for t in trabajos:
        nuevo = {c: (None if t[k] is None else str(t[k])) for k, c in CAMPOS.items()}
        job = str(t["JOB"]).strip()
        v = existentes.get(job)
        if v is None:
            r = {**nuevo, "job": job, "folios_anteriores": None, "primer_excel": fecha,
                 "ultimo_excel": fecha, "archivo": archivo}
            cuenta["nuevos"] += 1
        elif fecha < v["ultimo_excel"]:
            continue
        else:
            r = {**v, **{c: x for c, x in nuevo.items() if x not in (None, "")}}
            r["tentativa"] = nuevo["tentativa"]
            if es_folio(v["folio"]) and not es_folio(nuevo["folio"]):
                r["folio"] = v["folio"]
            if es_rx(v["rx"]) and not es_rx(nuevo["rx"]):
                r["rx"] = v["rx"]
            if v["folio"] and r["folio"] != v["folio"] and es_folio(v["folio"]):
                previos = [f for f in (v["folios_anteriores"] or "").split(", ") if f]
                r["folios_anteriores"] = ", ".join(dict.fromkeys([*previos, v["folio"]]))
            if v["estatus"] == "CONCLUIDO" and nuevo["estatus"] != "CONCLUIDO":
                r["estatus"], r["tentativa"] = "CONCLUIDO", v["tentativa"]
                cuenta["reabiertos"].append(r["folio"] or job)
            cuenta["concluidos"] += r["estatus"] == "CONCLUIDO" and v["estatus"] != "CONCLUIDO"
            iguales = all(r[c] == v[c] for c in CAMPOS.values())
            cuenta["sin_cambio" if iguales else "actualizados"] += 1
            r["ultimo_excel"], r["archivo"] = fecha, archivo
        r.pop("taller", None); r.pop("situacion", None)
        columnas = list(r)
        con.execute(f"INSERT INTO trabajos ({', '.join(columnas)}) VALUES ({', '.join('?' * len(columnas))}) "
                    f"ON CONFLICT(job) DO UPDATE SET {', '.join(f'{c}=excluded.{c}' for c in columnas if c != 'job')}",
                    [r[c] for c in columnas])
        existentes[job] = {**r, "taller": None, "situacion": None}
    con.execute("INSERT OR REPLACE INTO cargas VALUES (?, ?, ?, ?, ?, ?)",
                (archivo, fecha, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), len(trabajos),
                 cuenta["nuevos"], cuenta["actualizados"]))
    return cuenta


def ultima(con: sqlite3.Connection) -> str | None:
    return con.execute("SELECT MAX(fecha_excel) FROM cargas").fetchone()[0]


def completar(con: sqlite3.Connection, talleres: list[dict]) -> None:
    """Taller según TALLER_CUENTA.xlsx y situación de cada trabajo respecto al último Excel."""
    con.execute("UPDATE trabajos SET taller = 'Sin taller (cuenta ' || COALESCE(cuenta, '?') || ')'")
    con.executemany("UPDATE trabajos SET taller = ? WHERE cuenta = ?",
                    [(t["TALLER"], str(t["CUENTA"])) for t in talleres])
    con.execute("""UPDATE trabajos SET situacion = CASE
                     WHEN estatus IN ('CONCLUIDO', 'CANCELADO') THEN 'Cerrado'
                     WHEN ultimo_excel = ? THEN 'En proceso'
                     ELSE 'Sin actualización del proveedor' END""", (ultima(con),))


def para_web(con: sqlite3.Connection, dias: int) -> list[dict]:
    """Los del último Excel y los que tuvieron movimiento en los últimos días: la fecha de término si
    están concluidos; si no, la última vez que el proveedor los reportó."""
    corte = ultima(con)
    desde = (datetime.fromisoformat(corte) - timedelta(days=dias)).strftime("%Y-%m-%d")
    filas = con.execute("""SELECT * FROM trabajos WHERE ultimo_excel = ? OR
                           (CASE WHEN estatus = 'CONCLUIDO' THEN COALESCE(termino, ultimo_excel)
                                 ELSE ultimo_excel END) >= ? ORDER BY entrada, job""", (corte, desde))
    numero = lambda x: int(x) if (x or "").isdigit() else x
    salida = []
    for f in filas:
        r = {"CUENTA": numero(f["cuenta"]), "JOB": numero(f["job"])}
        r.update({k: numero(f[c]) if k == "ORDEN" else f[c] for k, c in CAMPOS.items() if k != "CUENTA"})
        if f["ultimo_excel"] != corte:
            r["VISTO"] = f["ultimo_excel"][:10]
        salida.append(r)
    return salida

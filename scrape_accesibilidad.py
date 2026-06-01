"""
Scraper de Accesibilidad de las estaciones del Metro de Santiago.

Recorre todas las estaciones publicadas en https://www.metro.cl/el-viaje/estaciones/
y, leyendo la sección "Accesibilidad" de cada una, cuenta cuántos Accesos,
Ascensores y Escaleras (mecánicas) tiene cada estación, y cuántos de ellos
están disponibles (icono verde / check) o fuera de servicio (icono rojo /
triangulo). Genera un CSV y un XLSX con la tabla resultante.

Uso:
    python scrape_accesibilidad.py [--out accesibilidad_metro] [--delay 0.5]

Requiere:
    pip install -r requirements.txt
"""

from __future__ import annotations

import argparse
import csv
import sys
import time
from dataclasses import dataclass, asdict
from typing import Iterable

import requests
from bs4 import BeautifulSoup, Tag

BASE_URL = "https://www.metro.cl/el-viaje/estaciones/"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0 Safari/537.36"
    )
}

# Secciones que nos interesa contar dentro de la pestaña Accesibilidad.
SECTIONS = ("Accesos", "Ascensores", "Escaleras")


@dataclass
class StationOption:
    code: str
    name: str
    line: str  # ej. "Línea 1"


@dataclass
class StationRow:
    codigo: str
    estacion: str
    linea: str
    accesos_total: int = 0
    accesos_disponibles: int = 0
    accesos_fuera_servicio: int = 0
    ascensores_total: int = 0
    ascensores_disponibles: int = 0
    ascensores_fuera_servicio: int = 0
    escaleras_total: int = 0
    escaleras_disponibles: int = 0
    escaleras_fuera_servicio: int = 0


def fetch(url: str, params: dict | None = None) -> str:
    resp = requests.get(url, params=params, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    # Forzamos utf-8: el server a veces responde latin-1.
    resp.encoding = resp.apparent_encoding or "utf-8"
    return resp.text


def parse_station_options(html: str) -> list[StationOption]:
    """Extrae la lista de estaciones desde el <select id='estacion'>."""
    soup = BeautifulSoup(html, "html.parser")
    select = soup.find("select", {"id": "estacion"})
    if not select:
        raise RuntimeError("No se encontró el selector de estaciones en la página.")

    stations: list[StationOption] = []
    for optgroup in select.find_all("optgroup"):
        line = optgroup.get("label", "").strip()
        for opt in optgroup.find_all("option"):
            code = (opt.get("value") or "").strip()
            name = opt.get_text(strip=True)
            if code and name:
                stations.append(StationOption(code=code, name=name, line=line))
    return stations


def _icon_status(p: Tag) -> str | None:
    """Devuelve 'ok', 'out' o None según las clases de iconos dentro del <p>."""
    classes = " ".join(
        cls for span in p.find_all(["span", "i"]) for cls in span.get("class") or []
    )
    has_green = "font-color-verde" in classes or "fa-check-circle" in classes
    has_red = "font-color-rojo" in classes or "fa-exclamation-triangle" in classes
    if has_red:
        return "out"
    if has_green:
        return "ok"
    return None


def parse_accessibility(html: str) -> dict[str, dict[str, int]]:
    """Parsea la sección Accesibilidad y devuelve conteos por sección.

    Retorna un dict como:
        {"Accesos": {"total": n, "ok": n, "out": n}, ...}
    """
    counts: dict[str, dict[str, int]] = {
        s: {"total": 0, "ok": 0, "out": 0} for s in SECTIONS
    }

    soup = BeautifulSoup(html, "html.parser")
    block = soup.find(id="estaccesibilidad")
    if not block:
        return counts

    current: str | None = None
    # Iteramos los <p> en orden de aparición dentro del bloque.
    for p in block.find_all("p"):
        strong = p.find("strong")
        text = p.get_text(" ", strip=True)

        # Detectamos cabeceras de sección. Las cabeceras tienen <strong>
        # con el texto exacto y normalmente la clase f-size-16. Cuando
        # llegamos a "Simbología" terminamos: lo que sigue es la leyenda.
        if strong:
            heading = strong.get_text(strip=True)
            if heading.startswith("Simbolog"):  # "Simbología"
                break
            if heading in SECTIONS:
                current = heading
                continue
            # Cabeceras como "Disponibilidad y llamado de asistencia" -> stop.
            if "Disponibilidad" in heading and "asistencia" in heading.lower():
                break

        if current is None:
            continue

        status = _icon_status(p)
        if status is None:
            continue

        # Algunos <p> contienen sólo la cabecera con icono (raro) o líneas
        # completamente vacías; exigimos que haya texto adicional al icono.
        if not text or len(text) < 3:
            continue

        counts[current]["total"] += 1
        counts[current][status] += 1

    return counts


def scrape_station(station: StationOption) -> StationRow:
    html = fetch(BASE_URL, params={"estacion": station.code})
    counts = parse_accessibility(html)
    return StationRow(
        codigo=station.code,
        estacion=station.name,
        linea=station.line,
        accesos_total=counts["Accesos"]["total"],
        accesos_disponibles=counts["Accesos"]["ok"],
        accesos_fuera_servicio=counts["Accesos"]["out"],
        ascensores_total=counts["Ascensores"]["total"],
        ascensores_disponibles=counts["Ascensores"]["ok"],
        ascensores_fuera_servicio=counts["Ascensores"]["out"],
        escaleras_total=counts["Escaleras"]["total"],
        escaleras_disponibles=counts["Escaleras"]["ok"],
        escaleras_fuera_servicio=counts["Escaleras"]["out"],
    )


def write_csv(rows: Iterable[StationRow], path: str) -> None:
    rows = list(rows)
    if not rows:
        return
    fieldnames = list(asdict(rows[0]).keys())
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for r in rows:
            writer.writerow(asdict(r))


def write_xlsx(rows: Iterable[StationRow], path: str) -> None:
    try:
        import openpyxl  # type: ignore
    except ImportError:
        print("[aviso] openpyxl no instalado; se omite el .xlsx.", file=sys.stderr)
        return
    rows = list(rows)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Accesibilidad"
    if not rows:
        wb.save(path)
        return
    fieldnames = list(asdict(rows[0]).keys())
    ws.append(fieldnames)
    for r in rows:
        d = asdict(r)
        ws.append([d[k] for k in fieldnames])
    # Anchos razonables.
    for col, name in enumerate(fieldnames, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = max(
            14, len(name) + 2
        )
    wb.save(path)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--out",
        default="accesibilidad_metro",
        help="Prefijo de archivos de salida (genera .csv y .xlsx).",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=0.5,
        help="Segundos a esperar entre requests para no saturar el sitio.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=0,
        help="Limitar a N estaciones (0 = todas). Útil para pruebas.",
    )
    args = parser.parse_args()

    print("Descargando listado de estaciones...")
    index_html = fetch(BASE_URL)
    stations = parse_station_options(index_html)
    print(f"  {len(stations)} estaciones encontradas.")

    if args.limit:
        stations = stations[: args.limit]

    rows: list[StationRow] = []
    for i, st in enumerate(stations, start=1):
        try:
            row = scrape_station(st)
        except Exception as exc:  # noqa: BLE001
            print(
                f"  [{i:3d}/{len(stations)}] {st.code} {st.name} -> ERROR: {exc}",
                file=sys.stderr,
            )
            continue
        rows.append(row)
        print(
            f"  [{i:3d}/{len(stations)}] {st.code:<3} {st.name:<28} {st.line:<10} "
            f"Acc {row.accesos_disponibles}/{row.accesos_total}  "
            f"Asc {row.ascensores_disponibles}/{row.ascensores_total}  "
            f"Esc {row.escaleras_disponibles}/{row.escaleras_total}"
        )
        time.sleep(args.delay)

    csv_path = f"{args.out}.csv"
    xlsx_path = f"{args.out}.xlsx"
    write_csv(rows, csv_path)
    write_xlsx(rows, xlsx_path)
    print(f"\nListo. Archivos generados:\n  - {csv_path}\n  - {xlsx_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""
Automatizacion: Nomina Transparente APF -> Dependencias.xlsx
============================================================
Estrategia recomendada (estable y rapida):
1) Lee sector e institucion desde Excel.
2) Consulta APIs oficiales que usa el frontend:
   - sectores.json
   - obtenerEntes
   - conteoPorInstitucion
3) Escribe el total en la columna 'numero'.

Uso rapido (primer paso / un solo valor):
    python llenar_dependencias.py

Uso para un caso especifico:
    python llenar_dependencias.py --sector "Secretaria de Gobernacion" --institucion "Secretaria de Gobernacion"

Uso masivo (todas las filas pendientes):
    python llenar_dependencias.py --all
"""

from __future__ import annotations

import argparse
import re
import time
import unicodedata
from dataclasses import dataclass
from difflib import SequenceMatcher
from typing import Dict, Iterable, Optional, Tuple

import requests
from openpyxl import load_workbook

# ── Configuracion ──────────────────────────────────────────────────────────────
EXCEL_PATH = r"C:\Users\ivan-\Documents\GitHub\Dependencias\Dependencias.xlsx"

URL_SECTORES = "https://nominatransparente.rhnet.gob.mx/assets/sectores.json"
URL_ENTES = "https://servicios.dkla8prod.buengobierno.gob.mx/entes"
URL_NOMINA = "https://services.buengobierno.gob.mx/nomina/consultas/"

# Llave publica embebida en el frontend del portal.
API_KEY = "vAYBrRwL4dfeYB8uYZ8xSpCuhwbDU2"

TIMEOUT_SEG = 40
PAUSA_SEG = 0.25
GUARDAR_CADA = 5

# Caso inicial solicitado por el usuario.
SECTOR_PRUEBA = "Secretaría de Gobernación"
INSTITUCION_PRUEBA = "Secretaría de Gobernación"
# ──────────────────────────────────────────────────────────────────────────────


QUERY_ENTES_FEDERAL = """
query obtenerEntes($ramo: Int!){
  obtenerEntes(filtro: {
    ramo: $ramo
    nivelGobierno: FEDERAL
  }){
    id
    unidadResponsable
    nombreCorto
    enteDesc
  }
}
"""

QUERY_ENTES_EJECUTIVO = """
query obtenerEntes($ramo: Int!){
  obtenerEntes(filtro: {
    ramo: $ramo
    nivelGobierno: FEDERAL
    poder: EJECUTIVO
  }){
    id
    unidadResponsable
    nombreCorto
    enteDesc
  }
}
"""

QUERY_TOTAL = """
query conteoPorInstitucion($ramo: Int!, $ur: String!, $sn: Boolean!) {
  conteoPorInstitucion(ramo: $ramo, ur: $ur, sn: $sn)
}
"""


# Alias de instituciones con puntuacion al final (comun en Excel).
ALIAS_INSTITUCION = {
    "Secretaría de Gobernación;": "Secretaría de Gobernación",
    "Secretaría de Relaciones Exteriores;": "Secretaría de Relaciones Exteriores",
    "Secretaría de la Defensa Nacional;": "Secretaría de la Defensa Nacional",
    "Secretaría de Marina;": "Secretaría de Marina",
    "Secretaría de Seguridad y Protección Ciudadana;": "Secretaría de Seguridad y Protección Ciudadana",
    "Secretaría de Hacienda y Crédito Público;": "Secretaría de Hacienda y Crédito Público",
    "Secretaría de Bienestar;": "Secretaría de Bienestar",
    "Secretaría de Medio Ambiente y Recursos Naturales;": "Secretaría de Medio Ambiente y Recursos Naturales",
    "Secretaría de Energía;": "Secretaría de Energía",
    "Secretaría de Economía;": "Secretaría de Economía",
    "Secretaría de Agricultura y Desarrollo Rural;": "Secretaría de Agricultura y Desarrollo Rural",
    "Secretaría de Infraestructura, Comunicaciones y Transportes;": "Secretaría de Infraestructura, Comunicaciones y Transportes",
    "Secretaría Anticorrupción y Buen Gobierno;": "Secretaría Anticorrupción y Buen Gobierno",
    "Secretaría de Educación Pública;": "Secretaría de Educación Pública",
    "Secretaría de Ciencia, Humanidades, Tecnología e Innovación;": "Secretaría de Ciencia, Humanidades, Tecnología e Innovación",
    "Secretaría de Salud;": "Secretaría de Salud",
    "Secretaría del Trabajo y Previsión Social;": "Secretaría del Trabajo y Previsión Social",
    "Secretaría de Desarrollo Agrario, Territorial y Urbano;": "Secretaría de Desarrollo Agrario, Territorial y Urbano",
    "Secretaría de Cultura;": "Secretaría de Cultura",
    "Secretaría de Turismo;": "Secretaría de Turismo",
    "Secretaría de las Mujeres,": "Secretaría de las Mujeres",
}

# Algunos sectores en el JSON del portal usan etiquetas historicas.
SECTOR_ALIAS = {
    "Secretaría de Agricultura y Desarrollo Rural": "Secretaría de Agricultura Ganadería Desarrollo Rural",
    "Secretaría de Infraestructura, Comunicaciones y Transportes": "Secretaría de Comunicaciones y Transportes",
    "Secretaría Anticorrupción y Buen Gobierno": "Secretaría de la Función Pública",
    "Secretaría de Ciencia, Humanidades, Tecnología e Innovación": "Consejo Nacional de Humanidades, Ciencias y Tecnologías",
}


def limpiar_texto(texto: object) -> str:
    s = "" if texto is None else str(texto)
    s = s.strip()
    s = re.sub(r"[;,]+$", "", s).strip()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^a-zA-Z0-9\s]", " ", s).lower()
    return re.sub(r"\s+", " ", s).strip()


def normalizar_institucion(nombre: object) -> str:
    base = "" if nombre is None else str(nombre).strip()
    return ALIAS_INSTITUCION.get(base, re.sub(r"[;,]+$", "", base).strip())


def normalizar_sector(nombre: object) -> str:
    base = "" if nombre is None else str(nombre).strip()
    base = re.sub(r"[;,]+$", "", base).strip()
    return SECTOR_ALIAS.get(base, base)


def similitud(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    ratio = SequenceMatcher(None, a, b).ratio()
    wa, wb = set(a.split()), set(b.split())
    token = len(wa & wb) / max(len(wa), len(wb)) if wa and wb else 0.0
    return max(ratio, token)


def es_vacio(valor: object) -> bool:
    return valor is None or str(valor).strip() == ""


@dataclass
class Resolucion:
    ramo: int
    ur: str
    total: int
    sector_match: str
    institucion_match: str


class NominaApiClient:
    def __init__(self):
        self.http = requests.Session()
        self._sectores: Optional[list[dict]] = None
        self._entes_por_ramo: Dict[int, list[dict]] = {}
        self._cache_total: Dict[Tuple[int, str], int] = {}

    def _post(self, url: str, payload: dict, use_key: bool) -> dict:
        headers = {
            "Content-Type": "application/json",
            "Accept": "application/json",
        }
        if use_key:
            headers["apikey"] = API_KEY

        resp = self.http.post(url, headers=headers, json=payload, timeout=TIMEOUT_SEG)
        if resp.status_code != 200:
            raise RuntimeError(f"HTTP {resp.status_code} en {url}: {resp.text[:240]}")

        data = resp.json()
        if "errors" in data:
            raise RuntimeError(f"Error GraphQL: {data['errors']}")
        return data

    def obtener_sectores(self) -> list[dict]:
        if self._sectores is not None:
            return self._sectores

        data = self.http.get(URL_SECTORES, timeout=TIMEOUT_SEG).json()
        items = list(data.values()) if isinstance(data, dict) else list(data)
        self._sectores = items
        return items

    def resolver_ramo(self, sector_nombre: str) -> Tuple[int, str]:
        objetivo = limpiar_texto(normalizar_sector(sector_nombre))
        sectores = self.obtener_sectores()

        exacto = None
        mejor = None
        mejor_score = 0.0

        for s in sectores:
            nombre = str(s.get("name", "")).strip()
            norm = limpiar_texto(nombre)
            if norm == objetivo:
                exacto = (int(s["id"]), nombre)
                break

            sc = similitud(objetivo, norm)
            if sc > mejor_score:
                mejor_score = sc
                mejor = (int(s["id"]), nombre)

        if exacto:
            return exacto
        if mejor and mejor_score >= 0.58:
            return mejor
        raise RuntimeError(f"No se pudo mapear sector: {sector_nombre}")

    def obtener_entes(self, ramo: int) -> list[dict]:
        if ramo in self._entes_por_ramo:
            return self._entes_por_ramo[ramo]

        query = QUERY_ENTES_EJECUTIVO if ramo == 11 else QUERY_ENTES_FEDERAL
        payload = {
            "operationName": "obtenerEntes",
            "query": query,
            "variables": {"ramo": ramo},
        }
        data = self._post(URL_ENTES, payload, use_key=False)
        entes = data["data"]["obtenerEntes"]
        self._entes_por_ramo[ramo] = entes
        return entes

    def resolver_ur(self, ramo: int, institucion_nombre: str) -> Tuple[str, str]:
        objetivo = limpiar_texto(normalizar_institucion(institucion_nombre))
        entes = self.obtener_entes(ramo)

        exacto = None
        mejor = None
        mejor_score = 0.0

        for ent in entes:
            desc = str(ent.get("enteDesc", "")).strip()
            corto = str(ent.get("nombreCorto", "")).strip()
            ur = str(ent.get("unidadResponsable", "")).strip()

            desc_norm = limpiar_texto(desc)
            corto_norm = limpiar_texto(corto)

            if objetivo == desc_norm or (corto_norm and objetivo == corto_norm):
                exacto = (ur, desc)
                break

            sc = max(similitud(objetivo, desc_norm), similitud(objetivo, corto_norm))
            if sc > mejor_score:
                mejor_score = sc
                mejor = (ur, desc)

        if exacto:
            return exacto
        if mejor and mejor_score >= 0.56:
            return mejor
        raise RuntimeError(f"No se pudo mapear institucion '{institucion_nombre}' en ramo {ramo}")

    def obtener_total(self, ramo: int, ur: str) -> int:
        key = (ramo, ur)
        if key in self._cache_total:
            return self._cache_total[key]

        payload = {
            "operationName": "conteoPorInstitucion",
            "query": QUERY_TOTAL,
            "variables": {
                "ramo": int(ramo),
                "ur": str(ur),
                "sn": False,
            },
        }
        data = self._post(URL_NOMINA, payload, use_key=True)
        total = int(data["data"]["conteoPorInstitucion"])
        self._cache_total[key] = total
        return total

    def resolver_total(self, sector: str, institucion: str) -> Resolucion:
        ramo, sector_match = self.resolver_ramo(sector)
        ur, inst_match = self.resolver_ur(ramo, institucion)
        total = self.obtener_total(ramo, ur)
        return Resolucion(ramo=ramo, ur=ur, total=total, sector_match=sector_match, institucion_match=inst_match)


def detectar_columnas(ws) -> Tuple[int, int, int]:
    col_sector = None
    col_inst = None
    col_num = None

    for c in ws[1]:
        if c.value is None:
            continue
        raw = str(c.value)
        val = limpiar_texto(raw)
        if "secretaria" in val or "ramo" in val:
            col_sector = c.column
        elif "categor" in val or "institucion" in val:
            col_inst = c.column
        elif "numero" in val:
            col_num = c.column

    # Fallback para encabezados no estandar (ej. 'Unnamed: 2').
    if col_sector is None:
        col_sector = 1
    if col_inst is None:
        col_inst = 2
    if col_num is None:
        col_num = 3

    return col_sector, col_inst, col_num


def buscar_fila_objetivo(ws, col_sector: int, col_inst: int, col_num: int, sector: str, institucion: str) -> Optional[int]:
    s_obj = limpiar_texto(normalizar_sector(sector))
    i_obj = limpiar_texto(normalizar_institucion(institucion))

    fila_vacia = None
    fila_con_dato = None

    for r in range(2, ws.max_row + 1):
        s_val = ws.cell(row=r, column=col_sector).value
        i_val = ws.cell(row=r, column=col_inst).value
        n_val = ws.cell(row=r, column=col_num).value

        s_ok = limpiar_texto(normalizar_sector(s_val)) == s_obj
        i_ok = limpiar_texto(normalizar_institucion(i_val)) == i_obj
        if not (s_ok and i_ok):
            continue

        if es_vacio(n_val) and fila_vacia is None:
            fila_vacia = r
        if not es_vacio(n_val) and fila_con_dato is None:
            fila_con_dato = r

    return fila_vacia or fila_con_dato


def correr_uno(ws, col_sector: int, col_inst: int, col_num: int, cliente: NominaApiClient, sector: str, institucion: str, escribir: bool) -> bool:
    print(f"\n[ONE] Sector      : {sector}")
    print(f"[ONE] Institucion : {institucion}")

    res = cliente.resolver_total(sector, institucion)
    print(f"[ONE] Mapeado     : sector='{res.sector_match}' | institucion='{res.institucion_match}'")
    print(f"[ONE] Resultado   : {res.total:,}")

    if not escribir:
        print("[ONE] No se escribio al Excel (--no-write).")
        return False

    fila = buscar_fila_objetivo(ws, col_sector, col_inst, col_num, sector, institucion)
    if fila is None:
        print("[ONE] Aviso: no se encontro fila exacta sector+institucion en el Excel. Solo se mostro el total.")
        return False

    ws.cell(row=fila, column=col_num).value = int(res.total)
    print(f"[ONE] Escrito en fila {fila}, columna numero.")
    return True


def correr_todas(ws, path_excel: str, col_sector: int, col_inst: int, col_num: int, cliente: NominaApiClient) -> Tuple[int, int]:
    pendientes = []
    for r in range(2, ws.max_row + 1):
        n_val = ws.cell(row=r, column=col_num).value
        if not es_vacio(n_val):
            continue

        sector = ws.cell(row=r, column=col_sector).value
        institucion = ws.cell(row=r, column=col_inst).value
        if es_vacio(sector) or es_vacio(institucion):
            continue

        pendientes.append((r, str(sector), str(institucion)))

    print(f"\n[ALL] Filas pendientes: {len(pendientes)}")
    ok = 0
    fail = 0

    for i, (fila, sector, institucion) in enumerate(pendientes, 1):
        print(f"[{i:>3}/{len(pendientes)}] fila={fila} -> {institucion[:70]}")
        try:
            res = cliente.resolver_total(sector, institucion)
            ws.cell(row=fila, column=col_num).value = int(res.total)
            ok += 1
            print(f"    [OK] {res.total:,}  (ramo={res.ramo}, ur={res.ur})")
        except Exception as ex:
            fail += 1
            print(f"    [FAIL] {ex}")

        if i % GUARDAR_CADA == 0:
            ws.parent.save(path_excel)
            print(f"    [SAVE] Progreso guardado ({ok} actualizadas)")

        time.sleep(PAUSA_SEG)

    return ok, fail


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Completa columna 'numero' en Excel usando API oficial de Nomina Transparente APF.")
    parser.add_argument("--excel-path", default=EXCEL_PATH, help="Ruta del archivo Excel")
    parser.add_argument("--all", action="store_true", help="Procesa todas las filas con numero vacio")
    parser.add_argument("--sector", help="Sector para modo de una sola consulta")
    parser.add_argument("--institucion", help="Institucion para modo de una sola consulta")
    parser.add_argument("--no-write", action="store_true", help="Solo consulta; no escribe en Excel")
    return parser


def main():
    args = build_parser().parse_args()

    sep = "=" * 74
    print(f"\n{sep}\n  Nomina Transparente APF -> Dependencias.xlsx (API directa)\n{sep}")

    wb = load_workbook(args.excel_path)
    ws = wb.active
    col_sector, col_inst, col_num = detectar_columnas(ws)

    cliente = NominaApiClient()
    hubo_cambios = False

    if args.all:
        ok, fail = correr_todas(ws, args.excel_path, col_sector, col_inst, col_num, cliente)
        if ok > 0 and not args.no_write:
            wb.save(args.excel_path)
            hubo_cambios = True
        print(f"\n[DONE] ALL -> actualizadas={ok}, fallos={fail}")
    else:
        sector = args.sector or SECTOR_PRUEBA
        institucion = args.institucion or INSTITUCION_PRUEBA
        hubo_cambios = correr_uno(
            ws=ws,
            col_sector=col_sector,
            col_inst=col_inst,
            col_num=col_num,
            cliente=cliente,
            sector=sector,
            institucion=institucion,
            escribir=not args.no_write,
        )
        if hubo_cambios:
            wb.save(args.excel_path)
            print("[SAVE] Excel actualizado.")

    print(f"Archivo: {args.excel_path}")
    print(f"{sep}\n")


if __name__ == "__main__":
    main()

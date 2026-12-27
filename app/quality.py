"""Trazabilidad de datos SEACE sin deduplicar ni inferir exhaustividad."""
from collections import Counter
from hashlib import sha256
import json
import re


def canonical(row: dict) -> str:
    """JSON canónico local, preserva tipos y campos; independiente de orden de claves."""
    return json.dumps(row, sort_keys=True, ensure_ascii=False, separators=(",", ":"), allow_nan=False)


def row_fingerprints(rows: list[dict]) -> Counter:
    return Counter(canonical(r) for r in rows)


def multiset_sha256(rows: list[dict]) -> str:
    """Hash de las filas JSON incluyendo su multiplicidad, ajeno al orden de filas."""
    counts = row_fingerprints(rows)
    data = json.dumps(sorted(counts.items()), ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    return sha256(data.encode("utf-8")).hexdigest()


def identity(value):
    # Preserva los valores con 0 y no confunde una cadena vacía con un ID real.
    if value is None or isinstance(value, (dict, list, bool)):
        return ""
    return str(value).strip()


def quality_summary(rows: list[dict]) -> dict:
    counts = row_fingerprints(rows)
    proc = Counter(identity(r.get("idProcedimiento")) for r in rows)
    missing = proc.pop("", 0)
    nom = {identity(r.get("nomenclatura")) for r in rows} - {""}
    item_number_keys = set()
    item_id_keys = set()
    absent_number = absent_id = 0
    for r in rows:
        pid = identity(r.get("idProcedimiento"))
        number = identity(r.get("nroItem"))
        item_id = identity(r.get("idItem"))
        if pid and number:
            item_number_keys.add((pid, number))
        else:
            absent_number += 1
        if pid and item_id:
            item_id_keys.add((pid, item_id))
        else:
            absent_id += 1
    return {
        "filas": len(rows),
        "procedimientos_unicos_por_id": len(proc),
        "nomenclaturas_unicas": len(nom),
        "filas_sin_id_procedimiento": missing,
        "ids_procedimiento_repetidos": sum(n > 1 for n in proc.values()),
        "filas_adicionales_por_id_repetido": sum(n-1 for n in proc.values()),
        "filas_distintas_exactas": len(counts),
        "filas_duplicadas_exactas": len(rows)-len(counts),
        "grupos_duplicados_exactos": sum(n > 1 for n in counts.values()),
        "items_unicos_por_procedimiento_y_numero": len(item_number_keys),
        "filas_sin_clave_procedimiento_numero_item": absent_number,
        "items_unicos_por_procedimiento_y_id_item": len(item_id_keys),
        "filas_sin_clave_procedimiento_id_item": absent_id,
        "sha256_multiconjunto_json": multiset_sha256(rows),
    }


_TOTAL_KEYS = {"total", "totalcount", "totalelements", "totalrecords", "totalregistros", "recordstotal"}
_PAGE_KEYS = {"totalpages", "pagecount", "paginas", "totalpaginas"}
_NEXT_KEYS = {"next", "nextpage", "nextpagetoken", "nextcursor", "continuationtoken", "hasnext", "hasmore", "hasnextpage"}
_HEADER_KEY_MAP = {"x-total-count": "totalcount", "x-total": "total", "x-total-pages": "totalpages", "x-next-page": "nextpage", "x-next-cursor": "nextcursor", "x-has-more": "hasmore",
                   "x-next-page-token":"nextpagetoken","x-continuation-token":"continuationtoken"}
_CONTAINER_KEYS = {"meta", "metadata", "pagination", "paginacion", "page", "paging", "links"}


def _normalized_key(key):
    return re.sub(r"[^a-z0-9]", "", str(key).lower())


def _integer(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, int) and value >= 0:
        return value
    if isinstance(value, str) and re.fullmatch(r"\d{1,12}", value.strip()):
        return int(value)
    return None


def _truthy_next(value):
    if value is None or value is False:
        return False
    if isinstance(value, int):
        return value > 0
    if isinstance(value, str):
        return value.strip().lower() not in ("", "0", "false", "null", "none")
    return bool(value)


def inspect_pagination(payload, headers, status: int, row_count: int) -> dict:
    """Solo señales de paginación observadas. Nunca sigue URLs/cursor no documentados.

    Se expone únicamente el tipo de señal y contadores; ningún cursor/URL/payload
    externo puede llegar al cliente como instrucción.
    """
    totals, indicators, reasons = [], set(), set()

    def observe(key, value, label):
        if key in _TOTAL_KEYS:
            n = _integer(value)
            if n is not None:
                totals.append(n)
                indicators.add(label)
                if n > row_count:
                    reasons.add("total_declarado_mayor_que_filas_recibidas")
        elif key in _PAGE_KEYS:
            n = _integer(value)
            if n is not None:
                indicators.add(label)
                if n > 1:
                    reasons.add("multiples_paginas_declaradas")
        elif key in _NEXT_KEYS:
            indicators.add(label)
            if _truthy_next(value):
                reasons.add("continuacion_declarada")

    def walk(obj, depth=0):
        if not isinstance(obj, dict) or depth > 2:
            return
        for k, v in obj.items():
            key = _normalized_key(k)
            if key in _CONTAINER_KEYS and isinstance(v, dict):
                walk(v, depth+1)
            elif key in _TOTAL_KEYS | _PAGE_KEYS | _NEXT_KEYS:
                observe(key, v, "json:" + key)

    # No se recorre data ni las filas, que pueden incluir campos de negocio homónimos.
    walk(payload)
    for k, v in headers.items():
        key = str(k).lower()
        if key in _HEADER_KEY_MAP:
            observe(_HEADER_KEY_MAP[key], v, "http:" + key)
        elif key == "link":
            indicators.add("http:link")
            if re.search(r'\brel\s*=\s*["\']?next\b', str(v), re.I):
                reasons.add("enlace_next_declarado")
        elif key == "content-range":
            indicators.add("http:content-range")
            match = re.fullmatch(r"\s*[a-zA-Z]+\s+(\d+)-(\d+)/(\d+|\*)\s*", str(v))
            if match:
                first, last, total = match.groups()
                if total != "*":
                    totals.append(int(total))
                    if int(first) != 0 or int(last)+1 < int(total) or int(total) > row_count:
                        reasons.add("rango_http_incompleto")
                else:
                    reasons.add("rango_http_sin_total")
            else:
                reasons.add("rango_http_no_interpretable")
    if status == 206:
        reasons.add("http_206_respuesta_parcial")
    if len(set(totals)) > 1:
        reasons.add("totales_declarados_inconsistentes")
    return {
        "indicadores": sorted(indicators),
        "totales_declarados": sorted(set(totals)),
        "motivos_respuesta_potencialmente_incompleta": sorted(reasons),
        "estado_paginacion": "INDICIOS_DE_RESPUESTA_PARCIAL" if reasons else
            "METADATOS_SIN_CONTINUACION_OBSERVADA" if indicators else "SIN_INDICADORES_DE_PAGINACION",
    }

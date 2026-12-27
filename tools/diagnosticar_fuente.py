#!/usr/bin/env python3
"""Diagnóstico de solo lectura de la fuente pública usada por SEACE Export API 4.1.0.

No modifica Render, el servidor MCP ni SEACE; no requiere credenciales ni pip.
Realiza exactamente una solicitud GET por objeto seleccionado, sin seguir enlaces
ni probar parámetros de paginación no documentados. El informe no incluye los
textos de las oportunidades ni los cuerpos completos de las respuestas.
"""
from __future__ import annotations
import argparse
from collections import Counter
from datetime import date, datetime, timezone
from hashlib import sha256
import json
from pathlib import Path
import re
import sys
import time
from urllib.error import HTTPError, URLError
from urllib.request import Request, HTTPRedirectHandler, build_opener
from zoneinfo import ZoneInfo

BASE = "https://prod4.seace.gob.pe:8086/api/oportunidades/codObjeto/codDepartamento/sintesisProceso/codTipoProceso"
OBJETOS = {"servicios": "65", "obras": "64"}
LIMITE_BYTES = 12 * 1024 * 1024  # límite por respuesta de la versión 4.1.0
CAMPOS_PAGINA = re.compile(
    r"total|count|page|pagin|cursor|next|previous|offset|limit|size|hasmore|hasnext|last|first|records|elements|range|continuation",
    re.I,
)
CABECERAS = {"content-type", "content-length", "content-range", "link", "x-total-count",
             "x-total", "x-total-pages", "x-page", "x-page-size", "x-per-page", "x-next-page",
             "x-pagination", "x-has-more", "x-next-cursor", "x-ratelimit-limit", "retry-after",
             "date", "etag", "last-modified"}

class SinRedirecciones(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None

def fecha(valor) -> date | None:
    texto = str(valor or "").strip()
    for formato, longitud in (("%d/%m/%Y", 10), ("%Y-%m-%d", 10)):
        try:
            return datetime.strptime(texto[:longitud], formato).date()
        except ValueError:
            pass
    return None

def fecha_arg(valor: str) -> date:
    d = fecha(valor)
    if d is None or len(valor) != 10:
        raise argparse.ArgumentTypeError("Fecha inválida. Use DD/MM/AAAA o AAAA-MM-DD.")
    return d

def canon(fila: dict) -> str:
    return json.dumps(fila, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=str)

def clave(valor):
    return str(valor).strip() if valor is not None else ""

def valores_indicadores(obj, ruta="", profundidad=0):
    """Registra únicamente metadatos, nunca recorre listas de registros."""
    if not isinstance(obj, dict) or profundidad > 3:
        return {}
    resultado = {}
    for k, v in obj.items():
        ruta_k = f"{ruta}.{k}" if ruta else k
        if isinstance(v, dict) and k.lower() != "data":
            resultado.update(valores_indicadores(v, ruta_k, profundidad + 1))
        elif CAMPOS_PAGINA.search(k):
            if v is None or isinstance(v, (bool, int, float)):
                resultado[ruta_k] = v
            elif isinstance(v, str):
                resultado[ruta_k] = v[:250]
            elif isinstance(v, list):
                resultado[ruta_k] = {"tipo": "lista", "longitud": len(v)}
    return resultado

def describir(payload, codigo: str, inicio: date, fin: date, hoy: date):
    if isinstance(payload, list):
        items = payload
        estructura = "lista JSON raíz"
        claves_raiz = []
        indicadores = {}
    elif isinstance(payload, dict) and isinstance(payload.get("data"), list):
        items = payload["data"]
        estructura = "objeto JSON con lista data"
        claves_raiz = list(payload)
        indicadores = valores_indicadores(payload)
    else:
        return {"estructura": type(payload).__name__,
                "claves_raiz": list(payload) if isinstance(payload, dict) else [],
                "indicadores_json": valores_indicadores(payload),
                "estado": "esquema_no_compatible_con_backend_4_1_0",
                "exhaustividad": "NO VERIFICADA"}
    filas = [x for x in items if isinstance(x, dict)]
    objetos = Counter(clave(r.get("codObjeto")) or "(vacío)" for r in filas)
    fechas = Counter()
    fechas_objeto = Counter()
    filtro = []
    incompatibles = 0
    for r in filas:
        d = fecha(r.get("fechaConvocatoria"))
        fechas[d.isoformat() if d else "(sin fecha válida)"] += 1
        # Reproduce exactamente el formato que reconoce _parse_seace_date v4.1.0.
        texto = str(r.get("fechaConvocatoria") or "")
        m = re.match(r"^(\d{2})/(\d{2})/(\d{4})", texto)
        d_v41 = fecha(texto[:10]) if m else None
        if d is not None and d_v41 is None and str(r.get("codObjeto", "")) == codigo:
            incompatibles += 1
        if str(r.get("codObjeto", "")) != codigo or d_v41 is None:
            continue
        fechas_objeto[d_v41.isoformat()] += 1
        if inicio <= d_v41 <= fin:
            filtro.append(r)
    fechas_validas = sorted(k for k in fechas if k != "(sin fecha válida)")
    fechas_fin = Counter()
    for r in filas:
        if clave(r.get("codObjeto")) != codigo:
            continue
        d = fecha(r.get("fechaFin"))
        fechas_fin["anterior_a_hoy" if d and d < hoy else
                    "hoy_o_posterior" if d else "sin_fecha_valida"] += 1
    def medidas(registros):
        ids = Counter(clave(r.get("idProcedimiento")) for r in registros)
        nombres = {clave(r.get("nomenclatura")) for r in registros}
        canonicos = [canon(r) for r in registros]
        return {"filas": len(registros), "procedimientos_unicos_por_id": len(ids) - int("" in ids),
                "nomenclaturas_unicas": len(nombres - {""}),
                "filas_sin_id": ids.get("", 0),
                "ids_con_mas_de_una_fila": sum(n > 1 for k, n in ids.items() if k),
                "filas_completamente_duplicadas": len(canonicos) - len(set(canonicos)),
                "sha256_contenido_orden_independiente": sha256(
                    json.dumps(sorted(canonicos), ensure_ascii=False, separators=(",", ":")).encode()).hexdigest()}
    return {"estado": "respuesta_recibida", "estructura": estructura,
            "claves_raiz": claves_raiz, "indicadores_json": indicadores,
            "elementos_brutos": len(items), "elementos_no_objeto_descartados_v41": len(items)-len(filas),
            "supera_limite_default_filas_v41": len(filas) > 10000,
            "origen": medidas(filas), "objetos": dict(sorted(objetos.items())),
            "fecha_convocatoria_min": fechas_validas[0] if fechas_validas else None,
            "fecha_convocatoria_max": fechas_validas[-1] if fechas_validas else None,
            "filas_por_fecha_convocatoria_origen": dict(sorted(fechas.items())),
            "filas_por_fecha_objeto_compatible_v41": dict(sorted(fechas_objeto.items())),
            "filas_objeto_con_fecha_no_reconocida_por_v41": incompatibles,
            "filas_objeto_segun_fechaFin_a_nivel_dia": dict(fechas_fin),
            "filtro_v41": medidas(filtro),
            "exhaustividad": "NO VERIFICADA: contrastar alcance, totales y contrato de paginación del origen"}

def consultar(objeto: str, inicio: date, fin: date, hoy: date, timeout: int):
    codigo = OBJETOS[objeto]
    url = f"{BASE}/{codigo}/0/0/0"
    resultado = {"objeto": objeto, "codigo": codigo, "url": url,
                 "fecha_hora_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
                 "intentos_get": 1}
    print(f"Consultando {objeto} ({codigo})...", flush=True)
    inicio_t = time.monotonic()
    try:
        req = Request(url, headers={"User-Agent": "SEACE-Export-API/4.1.0",
                                    "Accept": "application/json", "Accept-Encoding": "identity"},
                      method="GET")
        with build_opener(SinRedirecciones()).open(req, timeout=timeout) as resp:
            resultado["http_status"] = resp.status
            resultado["cabeceras"] = {k: v[:700] for k, v in resp.headers.items()
                                       if k.lower() in CABECERAS or CAMPOS_PAGINA.search(k) and k.lower().startswith("x-")}
            raw = resp.read(LIMITE_BYTES + 1)
        resultado["bytes_respuesta"] = len(raw)
        if len(raw) > LIMITE_BYTES:
            raise ValueError("Respuesta supera el límite de 12 MiB del backend 4.1.0")
        resultado["sha256_respuesta_json"] = sha256(raw).hexdigest()
        data = json.loads(raw.decode("utf-8-sig"))
        resultado.update(describir(data, codigo, inicio, fin, hoy))
        print(f"  HTTP {resultado['http_status']} | origen: {resultado.get('elementos_brutos', '?')} | filtro: {resultado.get('filtro_v41', {}).get('filas', '?')}", flush=True)
    except HTTPError as e:
        resultado.update(estado="error_http", http_status=e.code, error=str(e.reason),
                         exhaustividad="NO VERIFICADA")
        print(f"  HTTP {e.code}. No se reintenta.", flush=True)
    except (URLError, TimeoutError, OSError, ValueError, UnicodeError) as e:
        resultado.update(estado="error_conexion_o_respuesta", error=str(e),
                         exhaustividad="NO VERIFICADA")
        print(f"  Error: {e}", flush=True)
    resultado["segundos"] = round(time.monotonic()-inicio_t, 2)
    return resultado

def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--objeto", choices=["ambos", *OBJETOS], default="ambos")
    p.add_argument("--inicio", type=fecha_arg, default="24/12/2026")
    p.add_argument("--fin", type=fecha_arg, default="26/12/2026")
    p.add_argument("--timeout", type=int, choices=range(5, 91), default=45, metavar="5-90")
    p.add_argument("--salida", type=Path, default=Path("Diagnostico_SEACE_Paginacion.json"))
    args = p.parse_args()
    if args.inicio > args.fin:
        p.error("La fecha inicial no puede superar a la final.")
    if (args.fin-args.inicio).days >= 31:
        p.error("El rango debe ser de 31 días como máximo.")
    try:
        hoy = datetime.now(ZoneInfo("America/Lima")).date()
    except Exception:
        from datetime import timedelta
        hoy = datetime.now(timezone(timedelta(hours=-5))).date()
    objetos = list(OBJETOS) if args.objeto == "ambos" else [args.objeto]
    reporte = {"version_diagnostico": "1.0", "fecha_local_peru": hoy.isoformat(),
               "inicio_filtro": args.inicio.isoformat(), "fin_filtro": args.fin.isoformat(),
               "metodo": "GET fijo; una respuesta por objeto; sin paginación supuesta; sin escritura",
               "consultas": []}
    for i, objeto in enumerate(objetos):
        if i:
            time.sleep(1)
        reporte["consultas"].append(consultar(objeto, args.inicio, args.fin, hoy, args.timeout))
    args.salida.write_text(json.dumps(reporte, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
    print(f"\nInforme guardado: {args.salida.resolve()}")
    print("Adjunta este JSON para evaluar los indicadores. No certifica todavía exhaustividad.")
    return 0 if all(r["estado"]=="respuesta_recibida" for r in reporte["consultas"]) else 1

if __name__ == "__main__":
    sys.exit(main())

#!/usr/bin/env python3
"""Contraste de cobertura de la fuente SEACE por departamentos (lectura solamente).
Compara dos capturas nacionales con las 25 particiones departamentales.
No supone paginación, no escribe en SEACE ni realiza cambios en MCP.
"""
from __future__ import annotations
import argparse, hashlib, json, re, sys, threading, time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta
from pathlib import Path
from urllib.request import Request, HTTPRedirectHandler, build_opener
from urllib.error import HTTPError, URLError
from typing import Any

BASE="https://prod4.seace.gob.pe:8086/api/oportunidades/codObjeto/codDepartamento/sintesisProceso/codTipoProceso"
OBJETOS={"servicios":"65","obras":"64"}
DEPS=["Amazonas","Áncash","Apurímac","Arequipa","Ayacucho","Cajamarca","Callao","Cusco","Huancavelica","Huánuco","Ica","Junín","La Libertad","Lambayeque","Lima","Loreto","Madre de Dios","Moquegua","Pasco","Piura","Puno","San Martín","Tacna","Tumbes","Ucayali"]
MAX_BYTES=12*1024*1024
STOP=threading.Event()
LOCK=threading.Lock()
PRINTLOCK=threading.Lock()
LAST_START=0.0
def log(msg):
    with PRINTLOCK:
        print(msg,flush=True)
def utc():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")
def canonical(row):
    return json.dumps(row,ensure_ascii=False,sort_keys=True,separators=(",",":"))
def counter(rows):
    return Counter(map(canonical,rows))
def hash_counter(c):
    return hashlib.sha256(json.dumps(sorted(c.items()),ensure_ascii=False,separators=(",",":")).encode()).hexdigest()
def key_part(r,k):
    v=r.get(k)
    return str(v).strip() if v is not None else ""
def ids(rows):
    return set(key_part(r,"idProcedimiento") for r in rows)-{""}
def rows_counter(c):
    return [json.loads(k) for k in c]
def meta(rows):
    c=counter(rows)
    return {"filas":len(rows), "filas_distintas_exactas":len(c),
            "filas_duplicadas_exactas":len(rows)-len(c),
            "ids_unicos":len(ids(rows)), "sha256_filas_multiconjunto":hash_counter(c)}
class DenyRedirect(HTTPRedirectHandler):
    def redirect_request(self,*args,**kwargs):
        return None
def acquire():
    global LAST_START
    with LOCK:
        delay=1.0-(time.monotonic()-LAST_START)
        if delay>0:time.sleep(delay)
        if STOP.is_set():raise RuntimeError("Detenido por respuesta de limitación del origen.")
        LAST_START=time.monotonic()
def fetch(cod, dep, etiqueta):
    url=f"{BASE}/{cod}/{dep}/0/0"
    record={"departamento_codigo":dep,"etiqueta":etiqueta,"url":url,"fecha_utc":utc()}
    if STOP.is_set():
        record["error"]="detenido";return record,None
    start=time.monotonic()
    try:
        acquire()
        req=Request(url,headers={"User-Agent":"SEACE-Export-API/4.1.0","Accept":"application/json","Accept-Encoding":"identity"},method="GET")
        with build_opener(DenyRedirect()).open(req,timeout=25) as resp:
            record["http"]=resp.status
            record["metadatos_paginacion_http"]={k:v[:500] for k,v in resp.headers.items() if k.lower() in {"link","content-range","x-total-count","x-total-pages","x-next-page","x-next-cursor","x-page","x-page-size"}}
            data=resp.read(MAX_BYTES+1)
        if len(data)>MAX_BYTES:raise ValueError("Respuesta excede 12 MiB.")
        payload=json.loads(data.decode("utf-8-sig"))
        if not isinstance(payload,list):raise ValueError("La respuesta no es una lista JSON raíz; no se interpretará como cobertura comprobada.")
        if any(not isinstance(r,dict) for r in payload):raise ValueError("Lista contiene registros que no son objetos JSON.")
        if any(str(r.get("codObjeto",""))!=cod for r in payload):raise ValueError("Se encontraron filas de un objeto diferente al solicitado.")
        record.update(meta(payload))
        record["bytes"]=len(data)
        record["sha256_respuesta"]=hashlib.sha256(data).hexdigest()
        record["segundos"]=round(time.monotonic()-start,2)
        return record,payload
    except HTTPError as exc:
        record["http"]=exc.code
        record["error"]=str(exc.reason)
        if exc.code in (429,403,401):
            STOP.set()
    except (URLError,TimeoutError,OSError,ValueError,RuntimeError,UnicodeError) as exc:
        record["error"]=str(exc)
    record["segundos"]=round(time.monotonic()-start,2)
    return record,None
def resumen_diferencias(c1,c2):
    solo=c1-c2
    datos=rows_counter(solo)
    ident=sorted(ids(datos))
    return {"filas":sum(solo.values()),"filas_distintas":len(solo),"ids_presentes_en_diferencia":ident}
def ejecutar(nombre,cod):
    start, nacional1=fetch(cod,"0","NACIONAL_INICIAL")
    log(f"{nombre}: nacional inicial {start.get('filas','ERROR')} filas.")
    if nacional1 is None:return {"objeto":nombre,"nacional_inicial":start,"estado":"NO VERIFICADO","particiones":[]}
    a=counter(nacional1)
    partes=[]
    union=Counter()
    suma=Counter()
    fallos=0
    ids_particiones=set()
    for i,d in enumerate(DEPS,1):
        info,datos=fetch(cod,f"{i:02d}",d)
        if datos is None:
            fallos+=1
            partes.append(info)
            log(f"{nombre} {i:02d}/25 {d}: error {info.get('http','')} {info.get('error','')}.")
            if STOP.is_set() or fallos>=3:
                break
            continue
        c=counter(datos);union|=c;suma+=c;ids_particiones |= ids(datos)
        info["coincidencia_con_nacional_inicial_filas"]=sum((a&c).values())
        info["filas_exclusivas_frente_nacional_inicial"]=sum((c-a).values())
        partes.append(info)
        log(f"{nombre} {i:02d}/25 {d}: {len(datos)} filas; {info['filas_exclusivas_frente_nacional_inicial']} nuevas frente al nacional.")
    end,nacional2=fetch(cod,"0","NACIONAL_FINAL")
    log(f"{nombre}: nacional final {end.get('filas','ERROR')} filas.")
    b=counter(nacional2) if nacional2 is not None else None
    all_ok=len(partes)==25 and fallos==0 and b is not None
    estable=b is not None and a==b
    cobertura=all_ok and estable and a==union
    inicial_ids=ids(nacional1)
    d={"objeto":nombre,"nacional_inicial":start,"particiones":partes,"nacional_final":end,
       "particiones_ok":sum("filas" in x for x in partes),"particiones_fallidas_o_no_ejecutadas":25-sum("filas" in x for x in partes),
       "suma_filas_particiones":sum(suma.values()),"union_multiconjunto_filas":sum(union.values()),
       "filas_solapadas_entre_particiones":sum((suma-union).values()),
       "union_filas_distintas_exactas":len(union),"union_ids_unicos":len(ids_particiones),
       "sha256_union_multiconjunto":hash_counter(union),
       "nacional_estable_inicio_fin":estable,
       "filas_compartidas_nacional_inicial_y_union":sum((a&union).values()),
       "solo_nacional_inicial":resumen_diferencias(a,union),
       "solo_union_particiones":resumen_diferencias(union,a),
       "ids_solo_nacional_inicial":sorted(inicial_ids-ids_particiones),
       "ids_solo_union_particiones":sorted(ids_particiones-inicial_ids),
       "estado":"COINCIDENCIA_COMPLETA_EN_PARTICIONES_EN_ESTAS_CAPTURAS" if cobertura else "NO_CERTIFICADO",
       "alcance":"Comparación contra particiones geográficas de la misma fuente; no demuestra cobertura del buscador histórico."}
    if b is not None:
        d["cambios_nacional_inicio_fin"]={"filas_solo_inicial":sum((a-b).values()),"filas_solo_final":sum((b-a).values())}
        d["solo_nacional_final_vs_union"]=resumen_diferencias(b,union)
        d["solo_union_vs_nacional_final"]=resumen_diferencias(union,b)
    return d
def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("--objeto",choices=["ambos",*OBJETOS],default="ambos")
    p.add_argument("--salida",type=Path,default=Path("Auditoria_Cobertura_SEACE.json"))
    args=p.parse_args()
    obj=list(OBJETOS) if args.objeto=="ambos" else [args.objeto]
    r={"inicio_utc":utc(),"metodo":"GET nacional (0), departamentos 01 a 25, GET nacional final; unión con máxima multiplicidad por fila JSON canónica; 2 solicitudes concurrentes máximo, intervalo global 1 segundo; sin reintentos","resultados":[]}
    with ThreadPoolExecutor(max_workers=2) as ex:
        fs=[ex.submit(ejecutar,o,OBJETOS[o]) for o in obj]
        for f in fs:
            r["resultados"].append(f.result())
    r["fin_utc"]=utc()
    args.salida.write_text(json.dumps(r,indent=2,ensure_ascii=False)+"\n",encoding="utf-8")
    log(f"Informe guardado: {args.salida.resolve()}")
    return 0
if __name__=="__main__":
    sys.exit(main())

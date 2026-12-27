import io
import json
import unittest
from unittest.mock import patch
from hashlib import sha256
from urllib.error import HTTPError, URLError
from urllib.parse import urlparse
from fastapi import HTTPException
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from app import main
from app.quality import quality_summary, multiset_sha256, inspect_pagination

ROWS=[
    {"idProcedimiento":10,"nomenclatura":"CP-A","codObjeto":"65","fechaConvocatoria":"24/12/2026 08:00:00","nroItem":"1","idItem":None,"detEntidad":"A","sintesisProceso":"=1+1"},
    {"idProcedimiento":10,"nomenclatura":"CP-A","codObjeto":"65","fechaConvocatoria":"24/12/2026 08:00:00","nroItem":"1","idItem":None,"detEntidad":"A","sintesisProceso":"=1+1"},
    {"idProcedimiento":10,"nomenclatura":"CP-A","codObjeto":"65","fechaConvocatoria":"24/12/2026 08:00:00","nroItem":"2","idItem":20,"detEntidad":"A","sintesisProceso":"Otro"},
    {"idProcedimiento":11,"nomenclatura":"CP-B","codObjeto":"65","fechaConvocatoria":"26/12/2026 12:01:00","nroItem":"1","idItem":21,"detEntidad":"B"},
    {"idProcedimiento":12,"nomenclatura":"CP-C","codObjeto":"65","fechaConvocatoria":"23/12/2026 12:00:00","nroItem":"1","detEntidad":"C"},
    {"idProcedimiento":13,"nomenclatura":"CP-D","codObjeto":"64","fechaConvocatoria":"24/12/2026 12:00:00","nroItem":"1","detEntidad":"D"},
    {"idProcedimiento":14,"nomenclatura":"CP-E","codObjeto":"65","fechaConvocatoria":"99/99/2026","nroItem":"1","detEntidad":"E"},
]
ACCEPT={"Accept":"application/json, text/event-stream"}

class Origin(io.BytesIO):
    def __init__(self, data, headers=None, status=200, raw=False):
        super().__init__(data if raw else json.dumps(data,ensure_ascii=False).encode("utf-8"))
        self.headers={"Content-Type":"application/json;charset=UTF-8",**(headers or {})}
        self.status=status

def mock_response(data=ROWS, headers=None, status=200):
    return patch.object(main,"_open_origin",side_effect=lambda req,timeout: Origin(data,headers,status))

def rpc(c,method,params,id=9):
    r=c.post("/mcp",json={"jsonrpc":"2.0","id":id,"method":method,"params":params},headers=ACCEPT)
    assert r.status_code==200,r.text
    return r.json()["result"]

def get_payload(c,**args):
    r=rpc(c,"tools/call",{"name":"exportar_oportunidades","arguments":args})
    assert not r.get("isError"),r
    return json.loads(r["content"][0]["text"])

class QualityTests(unittest.TestCase):
    def test_quality_distinct_measures(self):
        q=quality_summary(ROWS[:4])
        self.assertEqual(q["filas"],4)
        self.assertEqual(q["procedimientos_unicos_por_id"],2)
        self.assertEqual(q["filas_duplicadas_exactas"],1)
        self.assertEqual(q["filas_distintas_exactas"],3)
        self.assertEqual(q["filas_adicionales_por_id_repetido"],2)
        self.assertEqual(q["items_unicos_por_procedimiento_y_numero"],3)
        self.assertEqual(q["items_unicos_por_procedimiento_y_id_item"],2)
        self.assertEqual(q["filas_sin_clave_procedimiento_id_item"],2)
    def test_hash_order_invariant_multiplicity_sensitive(self):
        a=ROWS[:4]
        b=[dict(reversed(list(r.items()))) for r in reversed(a)]
        self.assertEqual(multiset_sha256(a),multiset_sha256(b))
        self.assertNotEqual(multiset_sha256(a),multiset_sha256(a[1:]))
    def test_no_silent_merge_missing_keys(self):
        q=quality_summary([{"idProcedimiento":0,"nroItem":0},{"idProcedimiento":None,"nroItem":1}])
        self.assertEqual(q["procedimientos_unicos_por_id"],1)
        self.assertEqual(q["filas_sin_id_procedimiento"],1)
        self.assertEqual(q["items_unicos_por_procedimiento_y_numero"],1)
        self.assertEqual(q["filas_sin_clave_procedimiento_numero_item"],1)

class SourceTests(unittest.TestCase):
    def test_single_success_request_fixed_url(self):
        with mock_response() as m:
            s=main._fetch_json("65")
        self.assertEqual(m.call_count,1)
        self.assertEqual(m.call_args.args[0].full_url,main.SEACE_BASE+"/65/0/0/0")
        self.assertEqual(s.schema,"LISTA_JSON_RAIZ")
        self.assertEqual(s.rows,ROWS)
        self.assertEqual(s.pagination["estado_paginacion"],"SIN_INDICADORES_DE_PAGINACION")
        self.assertEqual(s.response_sha256,sha256(json.dumps(ROWS,ensure_ascii=False).encode()).hexdigest())
    def test_complete_declared_total_not_certified(self):
        with mock_response({"data":ROWS,"totalElements":len(ROWS),"pagination":{"hasNext":False}}):
            s=main._fetch_json("65")
        self.assertEqual(s.pagination["totales_declarados"],[len(ROWS)])
        self.assertEqual(s.pagination["estado_paginacion"],"METADATOS_SIN_CONTINUACION_OBSERVADA")
    def test_explicit_partial_rejected(self):
        samples=[
            ({"data":ROWS,"total":99},None,200),
            ({"data":ROWS,"pagination":{"hasNext":True}},None,200),
            ({"data":ROWS,"totalPages":2},None,200),
            (ROWS,{"X-Total-Count":"100"},200),
            (ROWS,{"Link":'<https://example.invalid/page2>; rel="next"'},200),
            (ROWS,{"Content-Range":"items 0-6/12"},200),
            (ROWS,None,206),
            ({"data":ROWS,"total":7},{"X-Total-Count":"6"},200),
        ]
        for data,headers,status in samples:
            with self.subTest(data_type=type(data).__name__,headers=headers,status=status):
                with mock_response(data,headers,status) as request:
                    with self.assertRaises(HTTPException) as ex:main._fetch_json("65")
                    self.assertEqual(ex.exception.status_code,502)
                    self.assertEqual(request.call_count,1)
    def test_untrusted_row_fields_are_not_meta(self):
        self.assertEqual(inspect_pagination([{"total":500,"next":"http://not-followed"}],{},200,1)["indicadores"],[])
    def test_invalid_shape_or_non_dict_rejected(self):
        for payload in [{"unexpected":[]},[ROWS[0],None]]:
            with mock_response(payload):
                with self.assertRaises(HTTPException):main._fetch_json("65")
    def test_max_rows_and_bytes_rejected(self):
        with patch.object(main,"MAX_SOURCE_ROWS",1),mock_response(ROWS):
            with self.assertRaises(HTTPException):main._fetch_json("65")
        with patch.object(main,"MAX_SEACE_RESPONSE_BYTES",10),mock_response(ROWS):
            with self.assertRaises(HTTPException):main._fetch_json("65")
    def test_429_not_retried(self):
        with patch.object(main,"_open_origin",side_effect=HTTPError("https://example.invalid",429,"Too many",None,None)) as m:
            with self.assertRaises(HTTPException):main._fetch_json("65")
            self.assertEqual(m.call_count,1)
    def test_transient_retry(self):
        with patch.object(main,"_open_origin",side_effect=[URLError("temporary"),Origin(ROWS)]) as m, patch.object(main.time,"sleep"):
            self.assertEqual(main._fetch_json("65").attempts,2)
            self.assertEqual(m.call_count,2)
    def test_no_unknown_object_url(self):
        with patch.object(main,"_open_origin") as m:
            with self.assertRaises(HTTPException):main._fetch_json("https://example.invalid")
            m.assert_not_called()

class ExportTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ctx=TestClient(main.app,base_url="http://localhost")
        cls.client=cls.ctx.__enter__()

    @classmethod
    def tearDownClass(cls):
        cls.ctx.__exit__(None,None,None)

    def setUp(self):
        main._export_times.clear()
        main._downloads.clear()
    def test_result_counts_hash_sheet_integrity(self):
        with mock_response():
            result=main._export("servicios",[],"24/12/2026","26/12/2026")
        self.assertEqual(result.filtered_count,4)
        self.assertEqual(result.source_count,7)
        self.assertEqual(result.audit["estado_exhaustividad"],"NO_CERTIFICADA")
        self.assertEqual(result.audit["filas_objeto_distinto"],1)
        self.assertEqual(result.audit["filas_fecha_invalida"],1)
        self.assertEqual(result.audit["filas_fuera_de_fechas"],1)
        self.assertEqual(result.audit["filtrado"]["filas_duplicadas_exactas"],1)
        self.assertEqual(result.xlsx_sha256,sha256(result.content).hexdigest())
        w=load_workbook(io.BytesIO(result.content),data_only=False)
        self.assertEqual(w.sheetnames,["Oportunidades","Control"])
        head,*rows=list(w["Oportunidades"].values)
        self.assertEqual(len(rows),4)
        self.assertEqual(rows[0],rows[1])
        self.assertEqual(rows[0][head.index("sintesisProceso")],"'=1+1")
        self.assertFalse(any(c.data_type=="f" for s in w for r in s for c in r))
        kv=dict(list(w["Control"].values)[1:])
        self.assertEqual(kv["Registros descargados"],7)
        self.assertEqual(kv["Registros filtrados"],4)
        self.assertEqual(kv["Filtrado — Filas duplicadas exactas"],1)
        self.assertEqual(kv["Filtrado — SHA256 multiconjunto JSON (preconversión XLSX)"],result.audit["filtrado"]["sha256_multiconjunto_json"])
        w.close()
    def test_exact_dates_range_equivalence(self):
        with mock_response():
            a=main._export("servicios",["24/12/2026","25/12/2026","26/12/2026"],None,None)
            b=main._export("servicios",[],"24/12/2026","26/12/2026")
        self.assertEqual(a.audit["filtrado"],b.audit["filtrado"])
    def test_empty_origins_have_compatible_headers(self):
        with mock_response([]):
            result=main._export("obras",[], "24/12/2026","26/12/2026")
        w=load_workbook(io.BytesIO(result.content),read_only=True)
        headers,*rows=w["Oportunidades"].values
        self.assertEqual(headers,tuple(main.EMPTY_COLUMNS))
        self.assertEqual(rows,[])
        self.assertEqual(result.filtered_count,0)
        w.close()
    def test_invalid_dates_and_not_exceed_caps(self):
        for dates,start,end in [([],None,None),(["31/11/2026"],None,None),([], "26/12/2026","24/12/2026"),(["24/12/2026"],"24/12/2026","26/12/2026")]:
            with self.subTest(dates=dates,start=start,end=end),patch.object(main,"_open_origin") as m:
                with self.assertRaises(HTTPException):main._export("servicios",dates,start,end)
                m.assert_not_called()
        with mock_response(),patch.object(main,"MAX_FILTERED_ROWS",1):
            with self.assertRaises(HTTPException) as e:main._export("servicios",[],"24/12/2026","26/12/2026")
            self.assertEqual(e.exception.status_code,413)
    def test_mcp_legacy_payload_download_and_no_new_tools(self):
        with mock_response():
            c=self.client
            initialized=rpc(c,"initialize",{"protocolVersion":"2025-03-26","capabilities":{},"clientInfo":{"name":"test-compatibility","version":"1.0"}})
            self.assertEqual(initialized["serverInfo"]["name"],"SEACE Export v3")
            tools=rpc(c,"tools/list",{})["tools"]
            self.assertEqual([t["name"] for t in tools],["exportar_oportunidades"])
            self.assertEqual({k:tools[0]["annotations"][k] for k in ("readOnlyHint","destructiveHint","idempotentHint","openWorldHint")},{"readOnlyHint":True,"destructiveHint":False,"idempotentHint":True,"openWorldHint":True})
            self.assertEqual(set(tools[0]["inputSchema"]["properties"]),{"objeto","fechas","inicio","fin"})
            payload=get_payload(c,objeto="servicios",inicio="24/12/2026",fin="26/12/2026")
            self.assertTrue({"ok","objeto","archivo","registros_descargados","registros_filtrados","download_url","expira_en_segundos","single_use"}.issubset(payload))
            self.assertEqual(payload["registros_filtrados"],4)
            self.assertTrue(payload["download_url"].startswith("https://seace-export-api.onrender.com/download/"))
            path=urlparse(payload["download_url"]).path
            dl=c.get(path)
            self.assertEqual(dl.status_code,200)
            self.assertEqual(sha256(dl.content).hexdigest(),payload["sha256_archivo_xlsx"])
            self.assertEqual(c.get(path).status_code,404)
            self.assertEqual(c.get("/health").json()["version"],"4.2.0")
            self.assertEqual(c.get("/v1/export?object=obras&dates=24/12/2026").status_code,404)
    def test_partial_mcp_returns_error_no_download(self):
        with mock_response({"data":ROWS,"total":999}):
            c=self.client
            r=rpc(c,"tools/call",{"name":"exportar_oportunidades","arguments":{"objeto":"servicios","fechas":["24/12/2026"]}})
            self.assertTrue(r.get("isError"))
            self.assertEqual(main._downloads,{})
    def test_direct_export_auth_retained(self):
        with mock_response(),patch.object(main,"ENABLE_DIRECT_EXPORT",True),patch.dict(main.os.environ,{"SEACE_EXPORT_API_KEY":"test-only"}):
            c=self.client
            url="/v1/export?object=servicios&dates=24%2F12%2F2026"
            self.assertEqual(c.get(url).status_code,401)
            r=c.get(url,headers={"X-Api-Key":"test-only"})
            self.assertEqual(r.status_code,200)
            self.assertEqual(r.headers["X-SEACE-Filtered-Count"],"3")
            self.assertEqual(r.headers["X-SEACE-XLSX-SHA256"],sha256(r.content).hexdigest())
            self.assertEqual(r.headers["X-SEACE-Coverage"],"NO_CERTIFICADA")

if __name__=="__main__":unittest.main(verbosity=2)

# CCOSASING — SEACE Export API / MCP v4.2.0

Backend de propósito único para oportunidades públicas vigentes del SEACE.
Se conserva el nombre MCP publicado **SEACE Export v3** y las cuatro
anotaciones de su herramienta. La versión
interna del backend es 4.2.0 y las aplicaciones Desktop Windows/Linux v1.3
conservan su URL y contrato anterior.

## Revisión con GitHub antes del despliegue (27/12/2026)

Rama de producción: main, commit base verificado
66b19d33453a31bd0ee5466ca87db1920c1ed558, repositorio ltmayta/SEACE-Export-API.
Se incorporaron los cambios de producción respecto al ZIP v4.1.0: nombre
MCP "SEACE Export v3" y anotaciones ToolAnnotations (readOnlyHint=True,
destructiveHint=False, idempotentHint=True, openWorldHint=True), con prueba
de initialize y tools/list. No se incluye la importación redundante de Workbook.
Los archivos Dockerfile, requirements.txt, render.yaml, .dockerignore y
tests/test_logic.py coinciden byte por byte con ese commit de producción.
La evidencia smoke_live_result.json corresponde a la prueba de recuperación
de la versión 4.2.0 del 26/12; esta revisión modifica solo compatibilidad
MCP, documentación y prueba del contrato.

## Cambios respecto de v4.1.0

- La consulta ordinaria sigue siendo una solicitud GET nacional exitosa al
  endpoint fijo de oportunidades (65 servicios / 64 obras, departamentos 0).
  Solo se reintentan errores transitorios de conexión/servidor; no se
  reintentan respuestas de denegación o limitación.
- Auditoría en la hoja Control y en un campo JSON MCP adicional `auditoria`:
  hora UTC, HTTP, esquema de respuesta, intentos GET, bytes y hash de respuesta,
  indicadores observados de paginación, filas de origen/filtradas, métricas
  de calidad y razones categorizadas de exclusión.
- Distingue procedimientos únicos por ID, nomenclaturas, filas adicionales
  por ID repetido, grupos/filas exactamente duplicados e ítems por dos
  claves independientes: (idProcedimiento,nroItem) e
  (idProcedimiento,idItem). Registra filas sin clave; no fusiona ambas
  métricas ni infiere un total oficial de ítems.
- No elimina duplicados. Conserva orden y detalle de Oportunidades. El hash
  multiconjunto JSON preserva multiplicidad y tipos; ignora el orden de
  filas y de claves. Se calcula antes de neutralizar texto y escribir XLSX.
- SHA-256 de bytes del XLSX en el JSON MCP y el header REST habilitado, ya
  que ese hash no puede incluirse dentro del mismo archivo sin cambiarlo.
- Rechaza (no entrega un Excel aparentemente completo) ante señales
  explícitas de continuación/total mayor que los registros recibidos,
  rangos HTTP parciales, HTTP 206, totales incompatibles, esquema
  inesperado, filas de estructura inválida o límites superados. El control
  es conservador: no se infiere la unidad de un total genérico ni se
  pretende conocer todos los contratos de paginación posibles.
- Una consulta ordinaria mantiene `estado_exhaustividad=NO_CERTIFICADA`.
  Ausencia de señal de paginación NO equivale a cobertura histórica.
- Si la fuente devuelve cero filas, entrega encabezados compatibles con
  la aplicación v1.3, en vez de un texto que impida generar el análisis.
- No sigue redirecciones desde el origen. Se mantiene el alcance de solo
  lectura y se conserva la protección contra fórmulas Excel de datos no
  confiables. Se quitan caracteres de control que no son válidos en XML y
  se representan objetos/listas de campos inesperados como JSON textual;
  la huella de origen corresponde a la información previa a esa conversión.
- No añade herramientas MCP, credenciales de consulta ni URLs arbitrarias.
  Las descargas siguen siendo aleatorias, de un solo uso y con TTL.

## Contrato MCP (no cambia)

URL: https://seace-export-api.onrender.com/mcp

Única herramienta: `exportar_oportunidades`.

Parámetros:
- objeto: servicios u obras (obligatorio)
- fechas: lista de DD/MM/AAAA o AAAA-MM-DD; alternativa a inicio y fin.
- inicio y fin: rango inclusivo DD/MM/AAAA o AAAA-MM-DD.

La respuesta mantiene las claves anteriores:
`ok, objeto, archivo, registros_descargados, registros_filtrados,
download_url, expira_en_segundos, single_use`.
Las nuevas claves son `version_backend`, `sha256_archivo_xlsx` y `auditoria`.
La salida MCP continúa siendo JSON textual, no se cambia a structured_output.
Las hojas Oportunidades y Control conservan sus nombres y sus datos
preexistentes; los nuevos indicadores se agregan debajo del bloque Control.
El cliente 1.3 no necesita cambios para seguir interpretando las claves
anteriores. Su propia advertencia ante más de 1000 filas seguirá apareciendo:
es independiente de los nuevos controles del backend y no significa que falten
páginas.

## Auditoría geográfica bajo demanda (operador, fuera de la ruta de consulta)

Se conserva la auditoría que validó la unión de 25 códigos departamentales
(01 a 25) frente a las capturas nacionales inicial y final. No se añade un
MCP público de auditoría ni se repite el barrido por cada exportación.

Desde el repositorio, en cualquier PC con Python 3.11+:
  python3 tools/diagnosticar_fuente.py --objeto ambos --inicio 24/12/2026 --fin 26/12/2026
  python3 tools/auditar_cobertura.py --objeto ambos

Los scripts son de lectura y consultan solo el endpoint fijo. El barrido
completo ejecuta 54 GET si todas las peticiones completan, máx. 2 concurrentes
y al menos un segundo entre inicios. Utilizarlo puntualmente, no en bucle.
Los informes JSON no contienen cuerpos de consulta ni claves privadas.
El diagnóstico de fuente reproduce las reglas y el encabezado User-Agent
de la v4.1.0 para facilitar la comparación histórica; la auditoría geográfica
también emplea ese encabezado de referencia. Los datos pueden variar.
No almacena convocatorias ni historial permanente.

## Instalación y pruebas locales

Requiere Python 3.12 (igual que Dockerfile) y las dependencias fijadas en
requirements.txt. No hay nuevos paquetes de producción.

    python3 -m venv .venv
    source .venv/bin/activate
    python -m pip install -r requirements.txt
    python -m pip install httpx==0.28.1  # solo para pruebas locales
    python -m unittest discover -s tests -p 'test_*.py' -v
    uvicorn app.main:app --host 127.0.0.1 --port 8080

En Windows: activar mediante .venv\Scripts\Activate.ps1.
Los tests no realizan consultas reales, aplican respuestas simuladas y prueban
el transporte MCP con TestClient. Se incluye tests/smoke_live_result.json
con la evidencia de dos consultas reales ejecutadas localmente contra SEACE.
Los recuentos de futuras consultas no tienen por qué coincidir con los de esa
captura.

## Despliegue en Render / GitHub — procedimiento de actualización

**No se ha desplegado este paquete en producción.**

1. En Render, abrir el servicio existente SEACE-Export-API y comprobar el
   repositorio, rama y commit actualmente desplegados. El punto de partida
   revisado es el ZIP v4.1.0 recuperado de la biblioteca; su versión figura
   también en los Excel previos, pero no se ha comparado el commit de Render
   directamente. Si el app/main.py del repositorio difiere sustantivamente,
   detenerse y conciliar esa diferencia antes de reemplazar archivos.
2. Guardar referencia del commit o tag anterior (rollback).
3. En la carpeta **app** del repositorio, subir simultáneamente en un solo
   commit **main.py** y el nuevo **quality.py** del paquete. El import de
   quality.py es requerido; no actualizar uno sin el otro. Reemplazar
   README.md y añadir tools/ y tests/ si se desea reproducir las pruebas
   y auditorías. Dockerfile, render.yaml y requirements.txt están presentes
   y no necesitan cambios. El Dockerfile existente copia la carpeta app/.
   No publicar archivos .env, tokens, bytecode, logs privados o el ZIP
   archivo completo dentro del repositorio.
4. Commit sugerido:
   "SEACE backend v4.2.0 - auditoria de calidad y cobertura".
5. Dejar que el servicio existente despliegue ese commit (si Auto-Deploy está
   activado); en otro caso usar el despliegue manual del último commit de
   la rama configurada. No crear otro servicio y no modificar PUBLIC_BASE_URL
   ni los límites/credenciales existentes.
6. Comprobar:
   - https://seace-export-api.onrender.com/health
     Debe mostrar ok=true, version="4.2.0", mcp="/mcp", hardened=true,
     auditoria_control=true.
   - https://seace-export-api.onrender.com/security
     Debe reflejar geographic_audit="manual_cli_only",
     ordinary_export_certifies_completeness=false,
     partial_origin_response_rejected=true.
   - Hacer una consulta Servicios y una Obras en Desktop v1.3. Abrir
     Oportunidades y Control y confirmar los nuevos indicadores.
   - Repetir en la segunda plataforma si se desea certificar producción.
7. Si alguna prueba falla, revertir el commit o redesplegar el último
   commit comprobado v4.1.0 desde Render, evitando versiones mezcladas.

REST directo /v1/export sigue deshabilitado por defecto
(ENABLE_DIRECT_EXPORT=0). Solo puede habilitarse con configuración y
SEACE_EXPORT_API_KEY; no es necesario para las aplicaciones actuales.

## Validación anterior y límites

Conjunto probado el 26/12/2026 (hora Perú): 1026 filas/786 procedimientos
Servicios, 212 filas/193 procedimientos Obras. La auditoría geográfica
v4.1.0 validó las 50 particiones sin diferencias para esa captura.
La v4.2.0 informa los nuevos indicadores y no hace promesas permanentes:
debe mantenerse una auditoría puntual independiente si la fuente cambia.
La cobertura histórica y la instalación en Render quedan pendientes.

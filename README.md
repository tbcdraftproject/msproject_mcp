# MSProject MCP Bridge (`msproject_mcp`)

Servidor **Model Context Protocol (MCP)** para **Microsoft Project** conectado a **Gemini, OpenAI, Anthropic u Ollama** (multi-LLM) y apoyado en un motor de cálculo presupuestario auxiliar en Excel (**`formualizer`** en Rust).

> **Manual para técnicos y planificadores:**
> - Markdown (lectura en GitHub): [`docs/MANUAL_TECNICO_USUARIO.md`](docs/MANUAL_TECNICO_USUARIO.md)
> - HTML imprimible A4 (con botón de impresión): [`docs/MANUAL_TECNICO_USUARIO.html`](docs/MANUAL_TECNICO_USUARIO.html)
> - PDF listo para compartir/imprimir (con capturas reales y casos prácticos): [`docs/MANUAL_TECNICO_USUARIO.pdf`](docs/MANUAL_TECNICO_USUARIO.pdf)

## Arquitectura del Proyecto

```text
msproject_mcp/
├── pyproject.toml
├── README.md
├── data/
│   └── 216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm
├── src/msproject_mcp/
│   ├── __init__.py          # Versión y logging UTF-8 exclusivo a sys.stderr
│   ├── server.py            # Servidor FastMCP ("MSProject_Gemini_Bridge"), tools y resources
│   ├── excel_engine.py      # Motor en memoria con formualizer (cálculo y captura de errores)
│   ├── bc3_parser.py        # Parser nativo FIEBDC-3 (.bc3) con APU, ~M y formualizer
│   ├── cbs_wbs_condenser.py # Condensación CBS -> Elementos de Ejecución (formualizer)
│   ├── proposal_store.py    # Almacén de propuestas editables BC3/Excel -> EE (auditoría, deshacer y alertas)
│   ├── resource_planner.py  # Planificador de recursos (APU .bc3 + banco cuadrillas), tarifas y sobreasignaciones
│   ├── diagnostics.py       # Diagnóstico pasivo de entorno Windows (COM MS Project, Gemini, Excel, .bc3)
│   ├── engineering_rules.py # Criterio ingenieril (LOE, banco rendimientos, DCMA-14)
│   ├── analytics.py         # Modelos Curva S mensual, carga de recursos y exportadores xlsx/csv/md
│   ├── project_adapter.py   # ProjectAdapterProtocol, DesktopCOMAdapter (pywin32) y ProjectOnlineCSOMAdapter
│   ├── inspector.py         # Chat multi-LLM + Propuesta BC3->EE + Inspector web MCP en Python (Starlette, sin Node/uv)
│   ├── llm_providers.py     # Adaptador nativo httpx SSE/tool-calling para OpenAI (ChatGPT), Anthropic (Claude) y Ollama
│   ├── risk_simulator.py    # Simulador cuantitativo de riesgo Monte Carlo / Beta-PERT (P50/P80/P90, JCL y Tornado)
│   └── gemini_client.py     # Cliente google-genai (gemini-3.6-flash), factory multi-LLM, cuotas, fallback y Context Caching
└── tests/
    ├── conftest.py
    ├── test_excel_engine.py
    ├── test_project_adapter.py
    ├── test_reports_and_resources.py
    ├── test_inspector.py
    ├── test_server.py
    └── test_gemini_client.py
```

## Plantilla Presupuestaria Excel Auxiliar

El repositorio incluye el presupuesto real en `data/216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm` (*Prolongación Sur del Metropolitano de Granada, Tramo Churriana de la Vega*) con dos hojas principales:

- **`PEM bc3 sinNegros`**: estructura BC3/Presto con `Código` (col. `A`), `Nat` (`Capítulo`/`Partida`, col. `B`), `Ud` (col. `C`), `Resumen` (col. `D`), `CanPres` (col. `E`), `Pres` (col. `F`), `ImpPres` (col. `G` con fórmulas en cascada hasta `Total R_A_I_Z` en `G1259`) y coeficiente de Costes Indirectos en `H5` (`1.06`).
- **`PBL `** (incluye espacio final; la herramienta también acepta el alias `"PBL"`): añade `Precio con CI` (col. `I`, `=+ROUND(G<r>*$I$5, 2)`) e `Importe con CI` (col. `J`, `=+F<r>*I<r>`), con coeficiente CI en `I5` (`1.06`).

### Reglas de Cálculo en `formualizer`

1. **Coste principal (`coste`)**: devuelve el **importe con Costes Indirectos** (coeficiente `1.06` por defecto) junto con `coste_pem` (sin Costes Indirectos) y `total_proyecto_pem` recalculado en cascada.
2. **Duración en días (`duracion_dias`)**:
   - **Partidas**: calcula `=ROUNDUP(CanPres / (rendimiento_diario * num_equipos), 1)` por rendimiento físico, o `=ROUND(CanPres * dias_laborables_mes / num_equipos, 2)` cuando la unidad (`Ud`) es `"mes"`. También soporta `produccion_diaria_eur` si se solicita explícitamente.
   - **Capítulos**: calcula `=ROUNDUP(Coste_con_CI / (produccion_diaria_eur * num_equipos), 1)` sobre la suma en cascada de `'PEM bc3 sinNegros'` multiplicada por el coeficiente CI.
   - **Modo genérico A1**: permite mutar celdas arbitrarias (`celdas` o claves A1 directas como `F12`) y evaluar fórmulas personalizadas (`formulas_personalizadas`, `celda_duracion`, `celda_coste`).
3. **Captura segura de errores de fórmula**: cualquier `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?` o `#N/A` devuelto por `formualizer` se reporta en JSON con `status: "error"` y `errores_formula` sin romper el proceso MCP.

## Herramientas y Recursos MCP

| Tipo | Identificador | Descripción |
| :--- | :--- | :--- |
| Tool | `calcular_parametros_tarea_excel(hoja, parametros_entrada)` | Muta celdas en memoria, ejecuta `recalc()` con `formualizer` y devuelve `duracion_dias`, `coste` (con CI) y `coste_pem`. |
| Tool | `buscar_presupuesto_excel(hoja=None, texto=None, capitulo=None, naturaleza="todos", nivel_maximo_capitulo=None, limite=50)` | Explora y busca capítulos, subcapítulos o partidas BC3 en el libro Excel con importes PEM y totales con Costes Indirectos. |
| Tool | `analizar_archivo_bc3(ruta_bc3=None, texto=None, capitulo=None, naturaleza="resumen_estructura", incluir_mediciones_y_apu=False, limite=50)` | Lee y sintetiza localmente ficheros nativos FIEBDC-3 (`.bc3`: `~V`, `~K`, `~C`, `~D`, `~M`, `~T`, `~L`) en `UTF-8`/`CP850`/`CP1252` con APU, zonas `~M`/BIM y recálculo PEM/CI en `formualizer`. |
| Tool | `proponer_elementos_ejecucion(ruta_bc3=None, hoja=None, ..., criterio_condensacion="subcapitulos_y_lotes", ...)` | Importa un `.bc3` o Excel y genera una propuesta editable (`propuesta_id`) sin tocar MS Project, con alertas cuestionables y recálculo determinista. |
| Tool | `consultar_propuesta_elementos(propuesta_id=None, listar_propuestas=False, codigo_elemento=None, ...)` | Lista propuestas, filtra EEs, consulta partidas sin asignar o muestra el detalle de un EE con justificación ingenieril y contrafactuales `MAX` vs `SUM`. |
| Tool | `editar_propuesta_elementos(propuesta_id=None, accion=None, operaciones=None, ...)` | Edita atómicamente la propuesta (renombrar, mover partidas, fusionar, dividir, crear, eliminar, ajustar rendimientos/equipos/red, deshacer) con rollback ante errores. |
| Tool | `volcar_propuesta_ms_project(propuesta_id=None, ..., asignar_recursos=True, modo_coste_recursos=None, confirmado=False)` | Vuelca la propuesta revisada a MS Project tras vista previa HITL (`confirmado=False` → `confirmado=True`), creando tareas, vínculos, recursos/cuadrillas y conciliando `FixedCost`/BAC. |
| Tool | `planificar_recursos_propuesta(propuesta_id=None, accion="consultar", ...)` | Extrae recursos del APU `.bc3` o banco ingenieril, edita tarifas/capacidades, detecta sobreasignaciones CPM y resuelve picos (capacidad o nivelación `FC`) con deshacer. |
| Tool | `auditar_propuesta_elementos(propuesta_id=None, duracion_maxima_dias=None, holgura_maxima_dias=44.0)` | Audita la propuesta pre-volcado (DCMA-14, pase CPM de holguras, cobertura BAC, Curva S) y devuelve `sugerencias_aplicables` validadas para aplicar en 1 clic. |
| Tool | `diagnosticar_entorno_ms_project()` | Comprueba de forma pasiva la conexión COM con MS Project (incluyendo conflictos de privilegios `0x80080005`), clave Gemini, Excel/`formualizer`, `.bc3` y entorno Python. |
| Tool | `condensar_elementos_ejecucion_ms_project(hoja=None, ruta_bc3=None, codigo_capitulo=None, ..., criterio_condensacion="subcapitulos", ..., confirmado=False)` | Transforma partidas CBS (Excel o `.bc3`) en Elementos de Ejecución ($E_k$) por subcapítulos, lotes de subcontrata, zonificación o sistemas constructivos con cálculo $D(E_k)$ en `formualizer` (`max`/`sum`), guarda anti-1:1 (>15), trazabilidad `[CBS_TRACE:{...}]` en `Task.Notes` y compuerta HITL (`confirmado=False`). |
| Tool | `importar_capitulo_excel_a_ms_project(hoja=None, codigo_capitulo=None, nombre_capitulo=None, codigos_partidas=None, modo_desglose=None, conservar_subcapitulos=True, ..., confirmado=False)` | Puente Excel BC3 → MS Project: condensa por defecto en subcapítulos (`solo_capitulos`) o importa selecciones acotadas (`<= 15` partidas), bloqueando volcados 1:1 masivos (Regla 1), protegido por Human-in-the-Loop (`confirmado=False`). |
| Tool | `crear_tarea_ms_project(nombre, duracion_dias=None, predecesora_id=None, confirmado=False, coste=None, tipo_tarea="normal", ...)` | Añade una tarea normal, tarea resumen o hito al `ActiveProject` (incluyendo anidamiento en `tarea_resumen_padre_id`, `subtareas` o `subtareas_existentes_ids`). Con `confirmado=False` **no modifica el plan** y exige confirmación explícita (Human-in-the-Loop). |
| Tool | `crear_hito_ms_project(nombre, fecha=None, predecesora_id=None, tarea_resumen_padre_id=None, confirmado=False, coste=None, notas=None)` | Crea un hito (`Milestone=True`, duración `0d`) suelto o dentro de una tarea resumen, protegido por Human-in-the-Loop (`confirmado=False`). |
| Tool | `crear_tarea_resumen_ms_project(nombre, subtareas=None, subtareas_existentes_ids=None, tarea_resumen_padre_id=None, predecesora_id=None, confirmado=False, ...)` | Crea una tarea resumen (capítulo WBS) con subtareas nuevas (normales o hitos) y/o agrupando tareas existentes consecutivas, protegida por Human-in-the-Loop (`confirmado=False`). |
| Tool | `actualizar_avance_tareas_ms_project(tarea_id=None, nombre_tarea=None, porcentaje_completado=None, inicio_real=None, fin_real=None, duracion_restante_dias=None, coste_real=None, actualizaciones=None, aplicar_a_subtareas_si_resumen=True, confirmado=False)` | Registra avance real (`%`, fechas reales, duración restante, coste real) individual o por lote, con expansión opcional a subtareas de un capítulo. Protegida con Human-in-the-Loop (`confirmado=False`). |
| Tool | `modificar_tarea_ms_project(tarea_id=None, nombre_tarea=None, nuevo_nombre=None, duracion_dias=None, convertir_en_hito=None, fecha_inicio=None, fecha_fin=None, coste=None, coste_fijo=None, notas=None, modo_notas="reemplazar", confirmado=False)` | Modifica atributos de tareas existentes (nombre, duración, fechas, costes, notas y conversión a hito) respetando tareas resumen. Protegida con Human-in-the-Loop (`confirmado=False`). |
| Tool | `vincular_tareas_ms_project(predecesora_id=None, sucesora_id=None, tipo_vinculo="FC", retardo_dias=0.0, accion="vincular", vinculos=None, reemplazar_predecesoras_existentes=False, confirmado=False)` | Crea, actualiza o elimina dependencias avanzadas (`FC`/`CC`/`FF`/`CF`) con retardos (`+lag`) o adelantos (`-lead`). Protegida con Human-in-the-Loop (`confirmado=False`). |
| Tool | `asignar_equipos_ms_project(tarea_id=None, nombre_tarea=None, tareas_ids=None, recurso_id=None, nombre_recurso=None, tipo_recurso="trabajo", unidades=1.0, grupo=None, etiqueta_material=None, tarifa_estandar=None, ..., equipos=None, crear_si_no_existe=True, confirmado=False)` | Da de alta recursos faltantes (`Trabajo`, `Material`, `Coste`) con sus tarifas sin disparar errores COM 1101 y los asigna o ajusta en una o varias tareas. Protegida con Human-in-the-Loop (`confirmado=False`). |
| Tool | `generar_informe_estado_proyecto()` | Agrega métricas en Python (total tareas sin resúmenes, completadas, avance ponderado, coste total, ruta crítica y cobertura/trazabilidad CBS) devolviendo un JSON compacto. |
| Tool | `analizar_ruta_critica(umbral_holgura_dias=5.0, capitulo_id=None, incluir_casi_criticas=True, solo_pendientes=False)` | Calcula red CPM, holgura total y libre, tareas casi críticas, cadena conductora paso a paso, equipos asociados con sus costes y desviación frente a la línea base. |
| Tool | `generar_informe_evolucion_produccion_mensual(fecha_inicio=None, fecha_fin=None, capitulo_id=None, incluir_desglose_tareas=False, formato_exportacion="ninguno", ruta_archivo_salida=None)` | Genera la Curva S mensual (`TimeScaleData` o prorrateo laboral) con producción planificada, línea base, valor ganado (EV), coste real (AC), SPI/CPI y exportación opcional a `.xlsx`, `.csv` o `.md`. |
| Tool | `consultar_carga_trabajo_recursos(tipo_recurso="trabajo", solo_sobreasignados=False, grupo=None, escala_temporal="mensual", fecha_inicio=None, fecha_fin=None)` | Consulta ocupación horaria, capacidad disponible, sobreasignaciones y desglose mensual/semanal del equipo y maquinaria. |
| Tool | `consultar_detalle_asignaciones_recurso(recurso_id=None, nombre_recurso=None, escala_temporal="mensual", fecha_inicio=None, fecha_fin=None, solo_tareas_pendientes=False)` | Inspecciona tareas asignadas, trabajo restante y periodos exactos de cuello de botella con tareas concurrentes para un recurso. |
| Tool | `consultar_equipos_y_costes(tarea_id=None, nombre_tarea=None, capitulo_id=None, solo_ruta_critica=False, tipo_recurso="todos", grupo=None, incluir_detalle_por_tarea=True)` | Obtiene los equipos, operarios, maquinaria y materiales asociados a tareas o ruta crítica junto con tarifas, coste de equipos y coste fijo. |
| Resource | `project://presupuesto/estructura` | Recurso estático de solo lectura (`application/json`) con el índice jerárquico de capítulos y subcapítulos BC3 del libro Excel activo. |
| Resource | `project://conocimiento/cbs-wbs-evm` | Base de Conocimiento de Dominio (`application/json`) con los 4 criterios de condensación CBS–WBS, ecuaciones $D(E_k)$, estándar FIEBDC-3, EVM y las 5 Reglas Operativas MCP. |
| Resource | `project://estado/resumen` | Recurso estático de solo lectura (`application/json`) con el resumen ejecutivo del proyecto activo. |
| Resource | `project://ruta-critica/analisis` | Recurso estático de solo lectura (`application/json`) con el análisis CPM de ruta crítica, holguras, equipos asociados y comparativa con línea base. |
| Resource | `project://produccion/mensual` | Recurso estático de solo lectura (`application/json`) con la evolución mensual de producción y Curva S. |
| Resource | `project://recursos/carga` | Recurso estático de solo lectura (`application/json`) con la carga de trabajo y sobreasignación de recursos. |
| Resource | `project://equipos/costes` | Recurso estático de solo lectura (`application/json`) con los equipos asociados y el desglose de sus costes por tarea y totales. |

## Requisitos e Instalación

- **Python 3.10+**
- **uv** o **pip** (`venv`)
- En **Windows** (para automatización COM local): Microsoft Project Desktop instalado (`pywin32` se instala automáticamente mediante marcador de plataforma `sys_platform == 'win32'`).

```bash
# Opción 1: con uv
uv sync
```

O con `pip` tradicional (por ejemplo en PowerShell de Windows):

```powershell
python -m venv .venv
.\.venv\Scripts\pip.exe install -e .
```

## Variables de Entorno

| Variable | Obligatoria | Valor por defecto | Uso |
| :--- | :---: | :--- | :--- |
| `GEMINI_API_KEY` | No* | — | Clave de API de Google Gemini (*necesaria solo si usas modelos Gemini). |
| `GEMINI_MODEL` | No | `gemini-3.6-flash` | Modelo Gemini por defecto (`gemini-3.6-flash`, `gemini-3.8-flash`, `gemini-3.5-flash-lite`, `gemini-2.5-flash-lite`). |
| `OPENAI_API_KEY` | No* | — | Clave de API de OpenAI / ChatGPT (`gpt-4.1`, `gpt-4.1-mini`, `gpt-4o`, `o4-mini`). |
| `OPENAI_BASE_URL` | No | `https://api.openai.com/v1` | Endpoint compatible con OpenAI (proxy corporativo o pasarela). |
| `ANTHROPIC_API_KEY` | No* | — | Clave de API de Anthropic / Claude (`claude-sonnet-4-5`, `claude-haiku-4-5`, `claude-3-7-sonnet-latest`, `claude-3-5-sonnet-latest`). |
| `ANTHROPIC_BASE_URL` | No | `https://api.anthropic.com/v1` | Endpoint alternativo para Anthropic Messages API. |
| `OLLAMA_BASE_URL` | No | `http://127.0.0.1:11434/v1` | URL del servidor local **Ollama** (sin clave API obligatoria). |
| `OLLAMA_MODEL` | No | — | Modelo Ollama por defecto (p. ej. `qwen2.5:14b`). |
| `CUSTOM_LLM_MODELS` | No | — | Lista separada por comas de modelos extra añadidos al desplegable web. |
| `LLM_DEFAULT_MODEL` | No | — | Modelo por defecto global al abrir la app (`gemini-3.6-flash`, `gpt-4.1`, `claude-sonnet-4-5`, `ollama:qwen2.5:14b`, etc.). |
| `MSPROJECT_EXCEL_PATH` | No | `data/216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm` | Ruta alternativa a otro libro `.xlsx` / `.xlsm`. |
| `MSPROJECT_BC3_PATH` | No | — | Ruta opcional por defecto a un presupuesto nativo FIEBDC-3 (`.bc3`). |
| `MSPROJECT_MCP_TRANSPORT` | No | `stdio` | Transporte MCP (`stdio`, `streamable-http` o `sse`). |
| `MSPROJECT_MCP_HOST` | No | `127.0.0.1` | Host cuando se usa `streamable-http`. |
| `MSPROJECT_MCP_PORT` | No | `8000` | Puerto cuando se usa `streamable-http`. |
| `MSPROJECT_ALLOW_DISPATCH_FALLBACK` | No | `1` | Con `0`/`false`, conecta solo a instancias ya abiertas (`GetActiveObject`) sin abrir una nueva vía `Dispatch`. |
| `MSPROJECT_DISABLE_COM` | No | `0` | Con `1`/`true`, deshabilita llamadas COM reales (útil en tests automatizados en Windows). |

## Ejecución del Servidor y Cliente Multi-LLM

### 1. Ejecutar el Servidor MCP (`stdio` por defecto)

```bash
uv run msproject-mcp
# o en Windows sin uv:
.\.venv\Scripts\python.exe -m msproject_mcp.server
```

Para prepararlo en modo HTTP (`streamable-http`, útil para conectores MCP externos como ChatGPT Connectors):

```bash
uv run python -m msproject_mcp.server --transport streamable-http --host 127.0.0.1 --port 8000
```

> **Nota de transporte**: todos los logs del servidor se escriben exclusivamente hacia `sys.stderr` (en UTF-8) para mantener limpio el canal JSON-RPC en `sys.stdout`.

### 2. Ventana Propia de Chat en Lenguaje Natural (Recomendada)

Abre una ventana de escritorio propia en Windows haciendo **doble clic** en `Iniciar_Chat_MSProject.bat`, o desde PowerShell:

```powershell
.\.venv\Scripts\msproject-chat.exe
```

*(O en Linux/macOS / `uv`: `uv run msproject-chat`)*. Incluye:
- Pestaña **💬 Chat en Lenguaje Natural** con **selector multi-LLM nativo en caliente**: **Google Gemini**, **OpenAI (ChatGPT)**, **Anthropic (Claude)** y **Ollama (Local)** sin dependencias extra (`httpx` SSE + tool-calling + razonamiento), configuración en 1 clic desde **`🔑 Clave API`** (con autodetección de Ollama `GET /api/config/ollama-models` y modelos personalizados en `.env`), acciones rápidas, historial continuo intercambiable entre proveedores y confirmación interactiva Human-in-the-Loop antes de modificar Microsoft Project.
- Botón **🩺 Diagnóstico** en cabecera para comprobar en 1 clic MS Project COM (incluyendo conflicto de privilegios Administrador `0x80080005`), claves IA (`GEMINI_API_KEY`, `OPENAI_API_KEY`, `ANTHROPIC_API_KEY`, `OLLAMA_MODEL`), Excel/`formualizer`, `.bc3` y Python.
- Pestaña **📋 Propuesta BC3 → EE** para subir un `.bc3` o **Excel Presto (`.xlsx`/`.xlsm`)** vía drag-and-drop (`POST /api/propuesta/upload-excel`, detección automática de hoja y CI embebido `=1.xx*` / `<calcPr fullPrecision="0"/>`), alternar vistas **`📋 Tabla EE`**, **`📊 Mini-Gantt CPM`**, **`📈 Curva S Mensual`** y **`🪟 Gantt + Curva S`** (filtro **`🔥 Solo críticas`**, holguras, fecha de referencia sincronizada con el volcado y exportaciones **`📥 CSV`**, **`📥 MS Project (.xml)`** vía `GET /api/propuesta/exportar-mspdi` en formato nativo MSPDI `SaveVersion=14` y **`📄 Dashboard (.html)`** vía `GET /api/propuesta/exportar-dashboard` 100% offline), revisar alertas y contrafactuales `MAX`/`SUM`, gestionar **👷 Recursos y Tarifas** (APU `.bc3` + banco de cuadrillas, tarifas, capacidades y nivelación `FC`), lanzar **🤖 Auditar propuesta** o **`🔍 Auditar XML (.xml)`** (`POST /api/propuesta/auditar-xml` en `mspdi_auditor.py`, DCMA-14 + Curva S + dictamen IA sobre cualquier `.xml` MSPDI sin COM), editar Elementos de Ejecución con deshacer y volcar con confirmación HITL.
- **🗓️ Calendarios reales de obra y festivos (`work_calendar.py`)**: perfiles nacionales, las **17 CCAA + Ceuta/Melilla**, traslado opcional de festivos en domingo al lunes, puentes de convenio construcción (`24` y `31` de diciembre), festivos locales editables (`MM-DD[:Nombre]` / `YYYY-MM-DD[:Nombre]`) y jornada de verano (`continua_8h` o `intensiva_7h`). Recalcula fechas reales en el Mini-Gantt, Dashboard HTML y exporta bloques `<Exceptions>` nativos disjuntos (solo L–V) al `.xml` MSPDI (`GET /api/propuesta/calendarios`, `POST /api/propuesta/calendario`).
- **🔀 Escenarios *What-If* y Dashboard ejecutivo offline (`dashboard_exporter.py`)**: clona cualquier propuesta con presets rápidos (*copia exacta*, *+50% / x2 cuadrillas*, *doble turno*, *plazo objetivo*) sin alterar la original (`POST /api/propuesta/clonar`), compara dos escenarios lado a lado (`GET /api/propuesta/comparar`: deltas de plazo, fechas reales, pico de Curva S, horas y DCMA-14 + Curva S superpuesta + cambios en ruta crítica) y descarga un informe **`📄 Dashboard (.html)`** autocontenido sin CDNs externos (modo claro/oscuro, impresión PDF, Mini-Gantt interactivo, Curva S SVG, recursos y DCMA-14).
- **🏦 Banco Corporativo de Rendimientos, Cuadrillas y Tarifas (`corporate_bank.py`)**: 5 plantillas base (*Estándar*, *Obra Hidráulica*, *Urbanización*, *Edificación*, *Carreteras*) + creación, edición, guardado persistente (`data/bancos_empresa/`) e importación/exportación **JSON y CSV** (`/api/bancos`, `/api/bancos/exportar`, `/api/bancos/importar`, `POST /api/propuesta/banco`). Sobreescribe rendimientos físicos, producción diaria, cuadrillas máximas y tarifas horarias con **Deshacer**.
- **🗺️ Asistente Visual de Zonificación / Tramos y Edición Directa en Mini-Gantt**: reparte elementos seleccionados, capítulos u obra productiva completa en tramos/frentes/fases con pesos normalizados (conservando 100 % del BAC y hamacas LOE sin partir) y enlaces `CC+Xd` / `FC` / paralelo por tramo (`POST /api/propuesta/zonificar`). En el **Mini-Gantt CPM** incorpora edición rápida en línea (`Dur`, `Eq.`, `Rel.`, `Pred.`), **modo `🔗 Vincular barras`** clicando origen → destino y **redimensionamiento arrastrando el borde derecho** de las barras.
- **🎲 Simulación de Riesgo Monte Carlo / Beta-PERT (v2.5, `risk_simulator.py`)**: análisis cuantitativo integrado de plazo y coste en Python puro (sin numpy) con distribuciones **Beta-PERT** y **Triangular**, modulación por oficio, tratamiento automático de hamacas LOE, percentiles **P10/P50/P80/P90/P95** proyectados a fechas reales del calendario laboral, reserva de contingencia, **Confianza Conjunta JCL**, **Tornado de Sensibilidad Spearman** (con *swing* P10–P90), detección de amenazas subcríticas (*merge bias*), overrides de 3 puntos por elemento y exportación CSV. Integrado en el modal **`🎲 Riesgo Monte Carlo`**, el Dashboard HTML offline, las herramientas MCP existentes (26/7) y `/api/propuesta/riesgo/{perfiles,configurar,simular}`.
- **⚡ Nivelación Avanzada de Recursos RCPSP con Límite Duro (v2.6, `resource_planner.py`)**: heurística multi-regla (**SSGS serial + PSGS paralelo**) que evalúa **5 reglas de prioridad** (*MINSLK*, *EFT*, *GRPW*, *MAXBAC*, *FCFS*) respetando topes estrictos de cuadrillas simultáneas ($C_r \ge 1$ o fraccionaria), ajusta automáticamente EEs individuales que superen la capacidad máxima (tanto banco de cuadrillas como APU `.bc3` conservando horas y 100 % BAC), protege hamacas `Soporte LOE`, calcula el impacto exacto en fechas reales de calendario y permite vista previa (`simular_rcpsp`) o aplicación atómica con **Deshacer en 1 clic** (`nivelar_rcpsp`) en `planificar_recursos_propuesta`, el modal **`👷 Recursos y Tarifas`** y el Dashboard HTML offline.
- Pestaña **🛠️ Inspector Técnico MCP** con las 26 herramientas y 7 recursos.

#### Despliegue en equipo (Instalador 1 clic y Paquete Portable)

- **`Instalar_Equipo.bat`**: doble clic sin PowerShell; comprueba Python `>= 3.10` (evita el *stub* de Microsoft Store), crea `.venv`, instala dependencias, crea un acceso directo en el Escritorio (`Crear_Acceso_Directo_Escritorio.bat`, compatible con Escritorios redirigidos a OneDrive) y abre la aplicación.
- **`Actualizar_Equipo.bat`**: descarga últimos cambios (`git pull --ff-only origin main` si hay `.git`) y sincroniza dependencias en `.venv`.
- **`.env.example`**: plantilla segura sin claves reales para configurar `GEMINI_API_KEY` y variables opcionales.
- **`Generar_Paquete_Portable.bat`** (`scripts/empaquetar_portable_windows.ps1`): genera en `dist/MSProject_Gemini_Bridge_Portable.zip` un paquete **100 % portable** con Python `win-amd64` embebido y DLLs COM de `pywin32` (sin necesidad de Python, Git ni permisos de Administrador en los PCs del equipo). `Iniciar_Chat_MSProject.bat` detecta automáticamente `python_embed\python.exe` o `.venv\Scripts\python.exe`.
- **`scripts/build_windows_installer.py` + `scripts/installer_windows.nsi`**: constructor multiplataforma (Linux/Windows con `makensis` / NSIS) que genera el **instalador ejecutable gráfico `.exe` en español** (`dist/Instalar_MSProject_Gemini_Bridge_v<ver>_Setup.exe`, instalación por usuario en `%LOCALAPPDATA%` sin UAC), el **`.zip` portable equivalente** y `dist/SHA256SUMS.txt` con validación de cabeceras PE `win-amd64`, `.pth` ASCII sin BOM y privacidad (preserva `.env`, `data\propuestas\`, `data\bc3_imports\` y `data\excel_imports\` al actualizar o desinstalar).

### 3. Modo CLI en Consola (`gemini_client`)

```bash
export GEMINI_API_KEY="tu_clave_de_gemini"
# Consulta única:
uv run python -m msproject_mcp.gemini_client \
  "Genera el informe de evolución de producción mensual y revisa si hay recursos sobreasignados en el plan." \
  --auto-confirm

# O conversación continua en terminal:
uv run python -m msproject_mcp.gemini_client --chat
```

## Pruebas Unitarias y Depuración con Inspector MCP

### Suite automatizada (`pytest`)

Las pruebas ejecutan `formualizer` real contra el archivo `.xlsm`, mockean COM para entornos CI sin Microsoft Project, verifican informes de producción mensual (incluyendo exportación `.xlsx`, `.csv` y `.md`) y carga de trabajo de recursos, prueban el transporte `stdio` extremo a extremo con `ClientSession`, y validan el limitador de cuotas (`15 RPM / 1M TPM`) y `Context Caching` de Gemini:

```bash
uv run pytest -v
# o en Windows con venv:
.\.venv\Scripts\pytest.exe -v
```

### Guía de prueba interactiva con Inspector MCP

#### Opción A (Recomendada en Windows): Ventana Nativa Chat + Inspector en Python

No requiere `uv` ni Node.js 22+; funciona directamente desde el entorno virtual de Python o haciendo doble clic en `Iniciar_Chat_MSProject.bat`:

```powershell
.\.venv\Scripts\msproject-chat.exe
# o bien:
.\.venv\Scripts\msproject-inspector.exe
```

*(O en Linux/macOS / `uv`: `uv run msproject-chat`)*. Se abrirá automáticamente `http://127.0.0.1:8765` en ventana independiente con el **Chat en Lenguaje Natural** y el **Inspector Técnico MCP**.

- **Verborrea en vivo del LLM y herramientas MCP**: activa por defecto mediante el interruptor **`🔊 Verborrear LLM`** en la cabecera del chat (muestra estado pulsante, cronómetro en directo, heartbeat cuando Gemini está pensando/esperando cuota, pensamientos intermedios, texto incremental en streaming y llamadas/resultados MCP en tiempo real).
- **CLI en consola**: ejecuta `.\.venv\Scripts\python.exe -m msproject_mcp.gemini_client --chat` para ver los hitos en `stderr` en tiempo real (o pasa `--quiet` / `-q` para ocultarlos).
- **Logs del servidor MCP desde Claude Desktop en PowerShell**: todas las herramientas `@mcp.tool()` trazan inicio (`▶ [MCP Tool]`), argumentos compactos, duración y resumen exclusivamente en `stderr`:
  ```powershell
  Get-Content "$env:APPDATA\Claude\logs\mcp-server-msproject-bridge.log" -Wait -Tail 30
  ```

#### Opción B: MCP Inspector oficial de npm

- Si usas `uv` y Node.js >= 22:
  ```bash
  uv run mcp dev src/msproject_mcp/server.py
  ```
- Si usas **Node 20** sin `uv` en Windows PowerShell (fijando la versión `@0.15.0` compatible con Node 20):
  ```powershell
  npx.cmd -y @modelcontextprotocol/inspector@0.15.0 .\.venv\Scripts\python.exe -m msproject_mcp.server
  ```

#### Casos de prueba recomendados en el Inspector
En la pestaña **Tools**:
   - Prueba `calcular_parametros_tarea_excel`:
     ```json
     {
       "hoja": "PBL ",
       "parametros_entrada": {
         "codigo": "C301c1a",
         "rendimiento_diario": 10
       }
     }
     ```
   - Prueba `generar_informe_evolucion_produccion_mensual` (exportando opcionalmente a Excel):
     ```json
     {
       "incluir_desglose_tareas": true,
       "formato_exportacion": "xlsx"
     }
     ```
   - Prueba `consultar_carga_trabajo_recursos` para detectar sobreasignaciones:
     ```json
     {
       "tipo_recurso": "trabajo",
       "solo_sobreasignados": false,
       "escala_temporal": "mensual"
     }
     ```
   - Prueba `consultar_detalle_asignaciones_recurso` pasando `recurso_id` o `nombre_recurso` (por ejemplo `"Jefe de Obra"`).
   - Prueba `crear_tarea_ms_project` primero con `confirmado: false` para verificar `pending_confirmation`, y repite con `confirmado: true` para escribir en el `.mpp` activo.
5. En la pestaña **Resources**, inspecciona `project://estado/resumen`, `project://produccion/mensual` y `project://recursos/carga`.

### Latencia y saturación de Gemini

- Tras 2 errores 503 consecutivos el orquestador cambia automáticamente al siguiente modelo de `FALLBACK_GEMINI_MODELS` (`gemini-3.6-flash` → `gemini-3.5-flash-lite` → `gemini-3.8-flash` → `gemini-2.5-flash-lite`, evento `model_fallback`).
- Para modelos `gemini-3*` se envía `thinking_level=LOW` por defecto. Variable `GEMINI_THINKING_LEVEL` = `low|medium|high|minimal|off` (`off` no envía nada). Los `gemini-2.5-*` nunca lo reciben.
- Para reducir tokens sin alterar el contrato del servidor MCP, `GEMINI_COMPACT_TOOLS` (por defecto `1`) elimina metadatos redundantes del esquema JSON para Gemini preservando las reglas de dominio, y `GEMINI_HISTORY_TOOL_MAX_CHARS` (por defecto `2500`) / `GEMINI_MAX_HISTORY_MESSAGES` (por defecto `24`) compactan salidas de herramientas de turnos anteriores en el historial.

### Diagramas de Gantt completos de 200+ líneas (Bloque P0)

- **Condensación multinivel `subcapitulos_y_lotes`:** en `condensar_elementos_ejecucion_ms_project`, combina subcapítulos reales de cualquier profundidad WBS con subdivisión por lotes de oficio (`LOTE-DEM`, `LOTE-TIE`, `LOTE-DRE`, `LOTE-EST`, `LOTE-MET`, `LOTE-FIR`, `LOTE-INS`, `LOTE-URB`, `LOTE-SEG`), calibra la densidad con `objetivo_lineas` (p. ej. `240`) e inserta hitos de fase por capítulo (`incluir_hitos_por_capitulo`).
- **Red constructiva DAG (`modo_red="constructiva"`):** sustituye el encadenamiento lineal por precedencias tecnológicas (`DEM → TIE → DRE → EST → MET → FIR → INS → URB`), frentes en oleadas paralelas (`CC+decalaje_frentes_dias` con relevo `FC` entre cuadrillas) y soporte de aristas tipadas (`CODIGO:FC`, `CODIGO:CC+3d`, `CODIGO:FF-1.5d`).
- **Volcado COM transaccional en bloque:** `DesktopCOMAdapter.import_wbs_tree` suspende `ScreenUpdating` y `Calculation`, abre `OpenUndoTransaction` (deshacer en 1 paso en MS Project), ejecuta `CalculateProject()` al final y revierte todas las tareas creadas si falla alguna inserción o vínculo.


## Criterio ingenieril (LOE, banco de productividad y auditoría DCMA-14)

- **Hamacas LOE**: partidas `ud·mes`, alquileres y soporte (seguridad y salud, residuos, auscultación, supervisión) no inflan la duración física ni la ruta crítica; su BAC se conserva al 100 %. En `PBL ` la red pasa de 4 221,8 d a ~223 d.
- **Banco de productividad** por oficio/unidad (`LOTE-DEM`…`LOTE-URB`) con rendimientos físicos validados contra el precio unitario y cuadrillas automáticas (`duracion_maxima_tajo_dias`, 44 d por defecto).
- **`plazo_objetivo_meses`**: refuerza iterativamente las cuadrillas conductoras; el resultado queda en `supuestos_ingenieriles`.
- Se activa por defecto con `criterio_condensacion="subcapitulos_y_lotes"` o `plazo_objetivo_meses`; `aplicar_criterio_ingenieril=False` restaura el cálculo legado.
- **`auditar_calidad_cronograma_ms_project`** (solo lectura): DCMA 14-Point + secuencia tecnológica invertida, curado de hormigón, LOE en ruta crítica y concentración del flujo de caja. Devuelve `indice_calidad_global` (0-100).
- **Curado, calendario y curva S**: `dias_curado_hormigon` (FC+7d tras hormigón estructural), `factor_climatico_pct` y `turnos_por_dia` ajustan el calendario efectivo; el plan incluye `curva_s_mensual` y `ratio_pico_promedio` en `supuestos_ingenieriles`.

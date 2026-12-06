# MSProject MCP Bridge (`msproject_mcp`)

Servidor **Model Context Protocol (MCP)** para **Microsoft Project** conectado a **Google Gemini** (`gemini-2.0-flash`) y apoyado en un motor de cálculo presupuestario auxiliar en Excel (**`formualizer`** en Rust).

## Arquitectura del Proyecto

```text
msproject_mcp/
├── pyproject.toml
├── README.md
├── data/
│   └── 216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm
├── src/msproject_mcp/
│   ├── __init__.py          # Versión y logging exclusivo a sys.stderr
│   ├── server.py            # Servidor FastMCP ("MSProject_Gemini_Bridge"), tools y resource
│   ├── excel_engine.py      # Motor en memoria con formualizer (cálculo y captura de errores)
│   ├── project_adapter.py   # ProjectAdapterProtocol, DesktopCOMAdapter (pywin32) y ProjectOnlineCSOMAdapter
│   └── gemini_client.py     # Cliente google-genai (gemini-2.0-flash), cuotas 15 RPM/1M TPM y Context Caching
└── tests/
    ├── conftest.py
    ├── test_excel_engine.py
    ├── test_project_adapter.py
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
| Tool | `crear_tarea_ms_project(nombre, duracion_dias, predecesora_id=None, confirmado=False, coste=None)` | Añade la tarea al `ActiveProject` y vincula predecesora (`LinkPredecessors()`). Con `confirmado=False` **no modifica el plan** y exige confirmación explícita (Human-in-the-Loop). |
| Tool | `generar_informe_estado_proyecto()` | Agrega métricas en Python (total tareas sin resúmenes, completadas, avance ponderado, coste total y ruta crítica) devolviendo un JSON compacto. |
| Resource | `project://estado/resumen` | Recurso estático de solo lectura (`application/json`) con el resumen ejecutivo del proyecto activo. |

## Requisitos e Instalación

- **Python 3.11+**
- **uv** (recomendado) o `pip`
- En **Windows** (para automatización COM local): Microsoft Project Desktop instalado (`pywin32` se instala automáticamente mediante marcador de plataforma `sys_platform == 'win32'`).

```bash
# Clonar e instalar dependencias con uv
uv sync
```

O con `pip` tradicional:

```bash
python -m venv .venv
source .venv/bin/activate  # En Windows: .venv\Scripts\activate
pip install -e .
```

## Variables de Entorno

| Variable | Obligatoria | Valor por defecto | Uso |
| :--- | :---: | :--- | :--- |
| `GEMINI_API_KEY` | Sí (para `gemini_client.py`) | — | Clave de API de Google Gemini (`gemini-2.0-flash`). |
| `MSPROJECT_EXCEL_PATH` | No | `data/216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm` | Ruta alternativa a otro libro `.xlsx` / `.xlsm`. |
| `MSPROJECT_MCP_TRANSPORT` | No | `stdio` | Transporte MCP (`stdio`, `streamable-http` o `sse`). |
| `MSPROJECT_MCP_HOST` | No | `127.0.0.1` | Host cuando se usa `streamable-http`. |
| `MSPROJECT_MCP_PORT` | No | `8000` | Puerto cuando se usa `streamable-http`. |

## Ejecución del Servidor y Cliente Gemini

### 1. Ejecutar el Servidor MCP (`stdio` por defecto)

```bash
uv run msproject-mcp
# o bien:
uv run python -m msproject_mcp.server
```

Para prepararlo en modo HTTP (`streamable-http`):

```bash
uv run python -m msproject_mcp.server --transport streamable-http --host 127.0.0.1 --port 8000
```

> **Nota de transporte**: todos los logs del servidor se escriben exclusivamente hacia `sys.stderr` para mantener limpio el canal JSON-RPC en `sys.stdout`.

### 2. Ejecutar el Cliente Orquestador Gemini (`gemini-2.0-flash`)

```bash
export GEMINI_API_KEY="tu_clave_de_gemini"
uv run python -m msproject_mcp.gemini_client \
  "Calcula duración y coste de la partida C301c1a en PBL con rendimiento 10 ud/día y prepara su alta en MS Project." \
  --auto-confirm
```

## Pruebas Unitarias y Depuración con MCP Inspector

### Suite automatizada (`pytest`)

Las pruebas ejecutan `formualizer` real contra el archivo `.xlsm`, mockean COM para entornos CI sin Microsoft Project, verifican el transporte `stdio` extremo a extremo con `ClientSession`, y prueban el limitador de cuotas (`15 RPM / 1M TPM`) y `Context Caching` de Gemini:

```bash
uv run pytest -v
```

### Guía de prueba interactiva con MCP Inspector (`mcp dev`)

1. Asegúrate de tener Node.js disponible (requerido por la UI web de `@modelcontextprotocol/inspector` que invoca `mcp dev`).
2. Lanza el inspector apuntando al servidor:

   ```bash
   uv run mcp dev src/msproject_mcp/server.py
   ```

3. Abre la URL local que imprime MCP Inspector en tu navegador, pulsa **Connect** (transporte `STDIO`).
4. En la pestaña **Tools**:
   - Prueba `calcular_parametros_tarea_excel` con:
     ```json
     {
       "hoja": "PBL ",
       "parametros_entrada": {
         "codigo": "C301c1a",
         "rendimiento_diario": 10
       }
     }
     ```
     Comprueba que devuelve `duracion_dias: 13.5`, `coste: 1772.55` y `coste_pem: 1672.65`.
   - Prueba `crear_tarea_ms_project` primero con `confirmado: false` para verificar la respuesta `pending_confirmation`, y en Windows con MS Project abierto repite con `confirmado: true`.
   - Prueba `generar_informe_estado_proyecto` para obtener el JSON ejecutivo o un error controlado si MS Project no está abierto.
5. En la pestaña **Resources**, selecciona `project://estado/resumen` para validar la lectura directa de solo lectura.

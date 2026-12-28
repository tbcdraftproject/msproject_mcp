# Manual de Uso para Técnicos — MSProject_Gemini_Bridge (v2.6)

Guía operativa para técnicos de obra y planificadores que utilicen **MSProject_Gemini_Bridge** en Windows para transformar presupuestos **FIEBDC-3 (`.bc3`)** o **Excel / Presto «Presupuesto y Mediciones» (`.xlsx`/`.xlsm`)** en cronogramas editables de **Microsoft Project**, exportar/auditar archivos **`.xml` MSPDI** sin COM y gestionar su seguimiento diario con asistencia multi-LLM (**Google Gemini**, **OpenAI / ChatGPT**, **Anthropic / Claude** u **Ollama** local).

---

## 1. Qué es la aplicación y principios de trabajo

**MSProject_Gemini_Bridge** es una aplicación de escritorio web local (`http://127.0.0.1:8765`) que conecta cuatro piezas:

1. **Presupuesto origen**: ficheros nativos FIEBDC-3 (`.bc3`) o libros Excel (`.xlsx` / `.xlsm`, tanto la plantilla `PBL ` como exportaciones **Presto «Presupuesto y Mediciones»** con `CanPres`/`Pres`/`ImpPres`, CI embebido y `fullPrecision="0"`).
2. **Motor de cálculo determinista (`formualizer`)**: evalúa en memoria costes PEM, costes con Costes Indirectos (CI), rendimientos, cuadrillas, duraciones y dependencias sin errores ocultos.
3. **Asistente IA multi-LLM vía MCP**: **Google Gemini**, **OpenAI (ChatGPT)**, **Anthropic (Claude)** u **Ollama** local (sin clave API), además de compatibilidad con clientes MCP externos (`Claude Desktop`, `Cursor`, `VS Code`, `ChatGPT Connectors` por `streamable-http`). Interpreta tus preguntas en lenguaje natural, ejecuta herramientas controladas y te ayuda a cuestionar, ajustar o auditar el cronograma (incluyendo auditoría directa de `.xml` MSPDI sin abrir MS Project).
4. **Microsoft Project Desktop**: recibe y actualiza el plan `.mpp` activo mediante automatización local COM (`pywin32`), o bien importa directamente el **`.xml` MSPDI** generado por la app.

```mermaid
flowchart LR
    A["Archivo .bc3, Excel Presto o .xml"] --> B["Motor Determinista (formualizer / MSPDI)"]
    B --> C["Propuesta Editable (PROP-XXXX)"]
    C --> D["Consulta, Alertas y Edición"]
    D --> C
    D --> E["Vista Previa HITL (confirmado=False) / Exportar .xml"]
    E -->|"Confirmación explícita"| F["MS Project Desktop (.mpp)"]
    F --> G["Seguimiento, CPM, Curva S y DCMA-14"]
```

### Las 3 garantías de seguridad

> [!IMPORTANT]
> **1. Cálculo determinista (la IA no inventa cifras).** Todas las duraciones, importes BAC, rendimientos, holguras, Curvas S e índices DCMA-14 los calcula Python/`formualizer` en tu equipo. Gemini solo interpreta y propone cambios.

> [!IMPORTANT]
> **2. Control Humano Obligatorio (HITL — *Human-in-the-Loop*).** Ninguna herramienta puede crear, modificar, vincular, asignar recursos ni volcar un presupuesto en Microsoft Project sin pasar antes por una vista previa (`confirmado=False`) que muestra un resumen claro con botones **Confirmar** y **Cancelar**.

> [!NOTE]
> **3. Regla 1 (prohibición de mapeo 1:1 masivo) y trazabilidad `[CBS_TRACE]`.** El sistema bloquea automáticamente el volcado de más de 15 partidas sueltas como tareas individuales del Gantt. Obliga a agruparlas en **Elementos de Ejecución** ($E_k$) con trazabilidad `[CBS_TRACE:{...}]` en las Notas de cada tarea en MS Project.

---

## 2. Requisitos, instalación y puesta en marcha en Windows

### Requisitos previos

- **Windows** con **Microsoft Project Desktop** instalado (opcional si solo vas a generar o auditar archivos `.xml` MSPDI).
- **Instalador ejecutable `.exe` o `.zip` portable**: **no** requiere Python, Git ni permisos de Administrador.
- **Instalación desde código fuente**: **Python 3.10+** y **Git**.
- Una clave API de al menos un proveedor (opcional si usas **Ollama** en local):
  - **Google Gemini (`GEMINI_API_KEY`)**: `https://aistudio.google.com/apikey`
  - **OpenAI / ChatGPT (`OPENAI_API_KEY`)**: `https://platform.openai.com/api-keys`
  - **Anthropic / Claude (`ANTHROPIC_API_KEY`)**: `https://console.anthropic.com/settings/keys`
  - **Ollama local**: sin clave API (`http://127.0.0.1:11434/v1`).

### Instalación recomendada para el equipo (Instalador ejecutable `.exe` y `.zip` portable)

- **Instalador gráfico `.exe` (recomendado)**: haz doble clic en **`Instalar_MSProject_Gemini_Bridge_v0.1.0_Setup.exe`**. Se instala por usuario en `%LOCALAPPDATA%\MSProject_Gemini_Bridge` (sin UAC ni Administrador) con Python 3.12 embebido, DLLs COM de `pywin32`, dependencias fijadas y accesos directos en Escritorio y Menú Inicio (incluyendo desinstalador).
  - *Aviso de Windows SmartScreen*: al ser un instalador interno sin firma comercial, si aparece *«Windows protegió su PC»*, pulsa **Más información → Ejecutar de todas formas**.
  - *Actualizaciones seguras*: al ejecutar una nueva versión encima se actualizan `python_embed\` y `src\msproject_mcp\`, **preservando siempre** tu archivo `.env` y las carpetas `data\propuestas\`, `data\bc3_imports\` y `data\excel_imports\`.
- **Paquete portable `.zip`** (si el correo o Teams bloquea `.exe`): descomprime `MSProject_Gemini_Bridge_v0.1.0_Portable_Windows.zip` en `C:\Herramientas\` y abre **`Iniciar_Chat_MSProject.bat`**.
- **Con Python 3.10+ en el puesto (desde repo Git)**: haz doble clic en **`Instalar_Equipo.bat`** (crea `.venv`, instala dependencias, añade el acceso directo con **`Crear_Acceso_Directo_Escritorio.bat`** y arranca la app). Para actualizar usa **`Actualizar_Equipo.bat`**.
- **Generar nuevos paquetes**: el responsable puede usar **`Generar_Paquete_Portable.bat`** en Windows o `python3 scripts/build_windows_installer.py` (con NSIS / `makensis` y `scripts/installer_windows.nsi`) para compilar un nuevo `.exe` y `.zip` con `SHA256SUMS.txt`.
- **Plantilla de entorno**: consulta **`.env.example`** (nunca compartas tu `.env` real).

### Instalación inicial manual (desde código fuente, PowerShell)

```powershell
cd C:\Users\bsevi\msproject_mcp
python -m venv .venv
.\.venv\Scripts\pip.exe install -e .
```

### Actualizar a la última versión (en PowerShell)

```powershell
cd C:\Users\bsevi\msproject_mcp
git pull origin main
```

Si la ventana de la aplicación estaba abierta, ciérrala antes de volver a iniciarla.

### Arranque diario

1. **Abre tu archivo `.mpp` en Microsoft Project** (o un proyecto nuevo en blanco si vas a volcar un presupuesto por COM).
2. Abre el acceso directo **`MSProject Gemini Bridge`** del Escritorio o haz doble clic en **`Iniciar_Chat_MSProject.bat`** (o ejecuta `.\.venv\Scripts\msproject-chat.exe` en PowerShell).
3. Se abrirá automáticamente una ventana independiente apuntando a `http://127.0.0.1:8765`.
4. **Primera configuración del proveedor LLM**: pulsa **`🔑 Clave API`**, elige **`Google Gemini`**, **`OpenAI (ChatGPT)`**, **`Anthropic (Claude)`** u **`Ollama (Local)`**, pega tu clave (o URL base / modelo extra) y pulsa **`Guardar en .env`**. En Ollama puedes pulsar **`🔍 Detectar Ollama`** para descubrir modelos locales sin clave.
5. **Selector multi-LLM en caliente**: el desplegable de la cabecera agrupa modelos de **Google Gemini**, **OpenAI (ChatGPT)** (`gpt-4.1`, `gpt-4.1-mini`, `gpt-4o`, `o4-mini`), **Anthropic (Claude)** (`claude-sonnet-4-5`, `claude-haiku-4-5`, `claude-3-7-sonnet-latest`, `claude-3-5-sonnet-latest`) y **Ollama (Local)** (`ollama:qwen2.5:14b`, etc.). Puedes cambiar de proveedor a mitad de la conversación sin perder el historial ni las confirmaciones HITL; también se reutiliza en **`🤖 Auditar propuesta`** y **`🔍 Auditar XML (.xml)`**.

---

## 3. Las 3 pestañas de la aplicación

En la parte superior verás el estado del servidor (badge **`MCP listo (26 tools · 7 res)`**), el botón **`🩺 Diagnóstico`** (chequeo pasivo en 1 clic de MS Project COM sin lanzar procesos huérfanos, detección de conflicto de privilegios Administrador `0x80080005`, clave Gemini `.env`, Excel/`formualizer`, almacén `.bc3`/propuestas y dependencias Python) y tres pestañas:

| Pestaña | Para qué sirve |
| :--- | :--- |
| **`💬 Chat en Lenguaje Natural`** | Conversar con Gemini para analizar el proyecto, cuestionar una propuesta, pedir informes o preparar cambios en MS Project. Incluye **Acciones rápidas** (chips clicables), historial de sesión, botón **`Nueva conversación`** y el interruptor **`🔊 Verborrear LLM`** (activo por defecto: muestra en tiempo real qué está pensando la IA, qué herramientas MCP ejecuta y cuánto tarda). Cada operación de escritura genera una tarjeta **HITL** con resumen legible, botones **Confirmar y aplicar en MS Project** / **Cancelar** y detalle JSON desplegable. |
| **`📋 Propuesta BC3 → EE`** | Entorno interactivo de trabajo para subir un `.bc3` o **Excel Presto (`.xlsx`/`.xlsm`)**, generar una propuesta de Elementos de Ejecución sin tocar MS Project, alternar entre **`📋 Tabla EE`**, **`📊 Mini-Gantt CPM`**, **`📈 Curva S Mensual`** y **`🪟 Gantt + Curva S`**, revisar sus KPIs y alertas, gestionar **`👷 Recursos y Tarifas`** (APU `.bc3` + banco de cuadrillas, tarifas, capacidades y nivelación), lanzar **`🤖 Auditar propuesta`** o **`🔍 Auditar XML (.xml)`** (auditoría directa DCMA-14 + Curva S de cualquier `.xml` MSPDI sin COM), editar partidas/duraciones/dependencias, exportar **`📥 CSV`** o **`📥 MS Project (.xml)`** y volcar el resultado final con confirmación HITL. |
| **`🛠️ Inspector Técnico MCP`** | Panel para ejecutar manualmente cualquiera de las **26 herramientas** y leer los **7 recursos** directamente por JSON (útil para diagnósticos o consultas precisas **sin consumir tokens de Gemini**). |

![Vista principal Chat en Lenguaje Natural](img/01_chat_principal.png)
*Figura 1. Vista principal `Chat en Lenguaje Natural` con estado Gemini/MCP (`26 tools · 7 res`), botón `🩺 Diagnóstico`, selector de modelo, `Verborrear LLM` y chips de acciones rápidas.*

---

## 4. Flujo completo: de archivo `.bc3` (o Excel) a cronograma en MS Project

Este flujo se realiza en la pestaña **`📋 Propuesta BC3 → EE`** (y puede combinarse en cualquier momento con el **Chat**).

### Paso 1 — Importar el presupuesto y generar la propuesta

1. **Origen de datos**:
   - **Archivo `.bc3` nativo o Excel Presto (`.xlsx`/`.xlsm`)**: pulsa **`📂 Subir .bc3 / Excel`** (o arrastra y suelta el archivo directamente sobre la pestaña *drag & drop*). Admite **`.bc3`**, **`.xlsx`/`.xlsm`** (incluyendo exportaciones **Presto «Presupuesto y Mediciones»** con detección automática de `CanPres`/`Pres`/`ImpPres`, CI embebido `=1.xx*` y `<calcPr fullPrecision="0"/>`), paquetes **`.zip`** y archivos **`.bc3.txt`**. Los `.bc3` se guardan en `data/bc3_imports/` y los Excel subidos en `data/excel_imports/`; al subir un Excel se detecta automáticamente la hoja presupuestaria recomendada y se rellena la lista desplegable `Hoja Excel`.
   - **Libro Excel por defecto**: deja vacío el campo de ruta e indica la hoja en `Hoja Excel` (por defecto `PBL `).
2. **Alcance opcional**: en `Cap. opcional` puedes acotar a un único capítulo (p. ej. `02.02.01`). Si lo dejas vacío, procesa el presupuesto completo.
3. **Criterio de condensación** (`subcapitulos_y_lotes` recomendado):

| Criterio | Cuándo usarlo |
| :--- | :--- |
| `subcapitulos_y_lotes` *(por defecto)* | Gantt completo de obra (200+ líneas): combina la jerarquía real de subcapítulos con subdivisión por lotes de oficio (`LOTE-DEM`…`LOTE-URB`). |
| `subcapitulos` | Agrupa directamente por subcapítulo del presupuesto (estructura más compacta). |
| `lotes_subcontrata` | Agrupa por paquetes de contratación / oficios. |
| `sistemas_constructivos` | Agrupa por sistemas de la obra (movimiento de tierras, drenaje, estructuras, firmes, instalaciones, urbanización). |
| `zonificacion` | Desdobla las partidas por zonas o fases (usando las etiquetas de medición `~M` en `.bc3` si existen). |

4. **Opciones de red y plazo**:
   - **Modo red**: `constructiva` (recomendado: orden tecnológico + frentes escalonados en paralelo con vínculos `CC` y relevos `FC`), `secuencial` (lineal) o `ninguna` (sin vínculos automáticos).
   - **Líneas**: número aproximado de líneas WBS deseadas (p. ej. `240`); si lo dejas vacío (`auto`), se calcula automáticamente.
   - **Plazo (m)**: plazo objetivo en meses; refuerza iterativamente las cuadrillas de las tareas más largas para intentar cumplirlo.
   - **Casilla `Ing.`**: activa por defecto el criterio ingenieril (hamacas LOE, banco de rendimientos y cuadrillas automáticas).
5. Pulsa **`⚡ Generar Propuesta`**. Se creará un borrador persistido con identificador `PROP-0001` (versión `v1`) en `data/propuestas/` **sin modificar MS Project**.

> [!TIP]
> Si ya tienes varias propuestas guardadas, puedes cambiar entre ellas en el desplegable **`Propuesta activa`** o pulsar **`🔄`** para recargar el listado.

---

### Paso 2 — Consultar y cuestionar la propuesta

En la parte superior verás la barra de **KPIs**:

- **Propuesta / Versión**: ID (`PROP-0001`) y número de versión (`v1`, `v2`…) que aumenta con cada edición.
- **Partidas → EE (Ratio)**: cuántas partidas CBS origen se condensan en cuántos Elementos de Ejecución y su factor de reducción.
- **BAC c/CI · Cobertura**: presupuesto total con Costes Indirectos y porcentaje asignado (en verde si cubre el 100 %; en ámbar si faltan partidas por asignar).
- **Plazo Red**: duración total estimada de la red en días laborables y meses.
- **Cuestionamientos**: número de observaciones detectadas y partidas sin asignar (`s/a`).

#### Alertas cuestionables automáticas

Si existen hallazgos, aparecerá el banner desplegable **Cuestionamientos detectados**:

| Tipo de alerta | Severidad | Significado y acción recomendada |
| :--- | :--- | :--- |
| `cobertura_parcial` | alta | Hay partidas sin asignar al 100 % (p. ej. tras eliminar un EE). Reasígnalas a otro EE o crea uno nuevo. |
| `duracion_elevada` | media | El EE supera el umbral de tajo (`duracion_maxima_tajo_dias`, 44 días por defecto). Considera aumentar cuadrillas o dividirlo. |
| `concentracion_coste` | media | Un EE con varias partidas concentra más del 15 % del BAC total. Valora dividirlo por frente, zona o lote. |
| `fallback_produccion_eur` | baja | La partida conductora no tenía rendimiento APU ni entrada en el banco físico y se estimó por ratio económica (`€/día`). Conviene asignar un rendimiento físico real. |
| `hamacas_loe` | info | Contiene partidas de nivel de esfuerzo (alquileres `ud·mes`, vigilancia, seguridad y salud, residuos) que no gobiernan el calendario físico. |

#### Inspeccionar un elemento en detalle

- Usa los filtros de la barra intermedia (`Filtrar código, nombre o partida...`, `Todos los cap.` o la casilla `Solo cuestionables`).
- Pulsa **`🔎`** en cualquier fila (o **`Ver`** dentro del banner de alertas) para abrir su **panel derecho de detalle**, que muestra:
  - **Justificación ingenieril**: fórmula aplicada (`MAX` paralelo vs `SUM` secuencial), % sobre el BAC total y datos exactos de la **partida conductora** (código, resumen, modo de duración, rendimiento y equipos).
  - **Contrafactual**: cuánto duraría ese mismo elemento en **`Paralelo (MAX)`** frente a **`Secuencial (SUM)`**.
  - **Sucesoras**: qué otros elementos dependen de él en la red.
- Pulsa **`💬`** (en la fila, en una alerta o en el detalle) para saltar automáticamente al **Chat** con una pregunta preparada sobre ese EE para debatir posibles mejoras con Gemini.

![Pestaña Propuesta BC3 a EE con detalle e inspección ingenieril](img/02_propuesta_bc3_tabla.png)
*Figura 2. Pestaña `Propuesta BC3 → EE` sobre el capítulo `02.02.01` (Puente sobre el río Dílar): KPIs (`26 → 10 EE`, `7 crít.`), alertas de concentración de coste, tabla filtrable con badges `🔥` y panel de detalle con contrafactual `MAX 41.71d` vs `SUM 51.18d` y fechas CPM `ES → EF`.*

#### Vistas interactivas: Mini-Gantt CPM y Curva S Mensual (100 % offline)

Sobre el panel izquierdo de **`Propuesta BC3 → EE`** dispones de un conmutador de vistas que se recalcula automáticamente en cada edición o `↩️ Deshacer` (tanto con `Ing.` activado como desactivado):

- **`📋 Tabla EE`**: listado editable de Elementos de Ejecución con insignias `🔥` (ruta crítica) y `LOE` (hamaca transversal).
- **`📊 Mini-Gantt CPM`**: cronograma horizontal con barras rojas (ruta crítica, holgura `0 d`), azules (con cola discontinua de **`📏 Holguras`**), violetas discontinuas (`LOE`), resaltado de predecesoras directas (ámbar) y sucesoras directas (verde) al seleccionar un EE, selector de orden (`Orden EDT` / `Orden Inicio (ES)`) y `Zoom 100% / 160% / 240%`. Al hacer clic en cualquier barra se abre el panel derecho de edición con su badge CPM (`ES → EF`).
- **`📈 Curva S Mensual`**: gráfico SVG dual (barras de producción `EUR/mes` con el mes pico en ámbar y tramo `LOE` en violeta + línea media discontinua + curva acumulada `0% → 100%` en verde esmeralda), tabla mensual con barras de progreso y opción **`Aplicar filtros actuales a Curva S`**.
- **`🪟 Gantt + Curva S`**: vista combinada para analizar simultáneamente holguras, ruta crítica y picos de flujo de caja (`>2,5×` promedio).
- **Controles compartidos**: filtro **`🔥 Solo críticas`**, selector de fecha de inicio de referencia **`📅`** (que además pre-rellena `Fecha inicio` en el modal de volcado HITL) y botón **`📥 CSV`** (descarga BOM UTF-8 separada por `;` lista para Excel con cronograma CPM y Curva S mensual).

![Mini-Gantt CPM interactivo sobre el capítulo 02.02.01](img/05_propuesta_gantt_curva_s.png)
*Figura 3. Vista combinada (`🪟 Gantt + Curva S`) mostrando el Mini-Gantt CPM del capítulo `02.02.01`: 7 barras rojas de ruta crítica, 3 azules con cola discontinua de holgura, predecesoras directas marcadas en ámbar y sucesoras en verde.*

![Curva S Mensual e histograma de producción](img/08_propuesta_curva_s.png)
*Figura 4. Vista `📈 Curva S Mensual`: histograma `EUR/mes` (pico M1 en ámbar: `431.182 €`, ratio `1.78× OK`), media mensual discontinua, curva acumulada `0% → 100%` en verde esmeralda y tabla mensual con barras de progreso.*

---

### Paso 3 — Editar la propuesta antes de volcar

Todos los cambios se recalculan al instante con `formualizer`, incrementan la versión y muestran el impacto antes/después en duración, BAC y cobertura:

| Acción | Cómo hacerlo en la pestaña `Propuesta BC3 → EE` |
| :--- | :--- |
| **Renombrar / editar EE** | En el panel derecho modifica `Nombre tarea`, `Relación interna` (`paralelo` MAX o `secuencial` SUM), `Predecesoras` separadas por comas (ej. `EE-01:FC, EE-02:CC+3d, EE-03:FF-1d`), `Equipos EE (override)`, `Duración fija (d)` o `Notas de usuario`, y pulsa **`Guardar cambios EE`**. Usa **`Quitar duración fija`** para volver al cálculo automático. |
| **Dividir un EE** | En la caja **Dividir Elemento**: si marcas casillas de partidas abajo, divide por subconjunto seleccionado; si no marcas ninguna, divide proporcionalmente por el factor (p. ej. `0.5` = 50 % / 50 %). Elige el vínculo entre partes (`FC`, `CC` o `paralelo`) y pulsa **`✂️ Dividir`**. |
| **Mover partidas** | En la tabla **Partidas asignadas**, marca las casillas de las partidas, elige el EE destino, indica opcionalmente el factor (`0..1`; vacío = 100 %) y pulsa **`Mover marcadas`**. Si el EE origen se queda vacío, se elimina automáticamente y se reescriben sus predecesoras. |
| **Ajustar rendimiento o equipos de una partida concreta** | Escribe el nuevo rendimiento o número de equipos en las columnas **`Rend.`** / **`Eq.`** de la partida deseada y pulsa **`Aplicar rend./eq.`**. El ajuste queda vinculado a esa ocurrencia única (`#orden`), sin afectar a partidas homónimas de otros subcapítulos. |
| **Fusionar varios EE** | Marca 2 o más casillas en la tabla principal y pulsa **`🔗 Fusionar seleccionados`**. Une partidas, suma factores si coincide `#orden`, limpia vínculos internos y reescribe las sucesoras externas. |
| **Crear un nuevo EE** | Pulsa **`➕ Nuevo EE`**, introduce el nombre y los códigos de partida (o `#orden`, p. ej. `P001, #5`). Si estaban en otro EE o sin asignar, se agrupan en el nuevo elemento. |
| **Eliminar un EE** | Pulsa **`🗑️`** en la fila. Sus partidas pasan a `sin asignar` (la cobertura baja de 100 % y se puentean las dependencias en la red). |
| **Regenerar red de dependencias** | Cambia el desplegable de modo de red (`constructiva`, `secuencial`, `ninguna`) y pulsa **`🕸️ Regenerar Red`** para recalcular todas las precedencias automáticamente. |
| **Deshacer cambios** | Pulsa **`↩️ Deshacer`** (guarda hasta **20 pasos** previos en la sesión actual). |

> [!NOTE]
> **Códigos repetidos entre subcapítulos.** En presupuestos reales (como `PBL `, donde una partida como `C321b0ac` aparece 49 veces), cada ocurrencia tiene un identificador único `#orden` visible bajo su código. Tanto la interfaz como las herramientas MCP editan por `#orden` para evitar sobreasignaciones falsas.

> [!WARNING]
> **Rollback automático.** Si una edición viola la Regla 1 (p. ej. intentar trocear un capítulo en >15 tareas 1:1 de una sola partida) o provoca sobreasignación presupuestaria (>100 %), la aplicación rechaza el cambio y deja intacta la versión anterior.

También puedes pedir cualquier edición por escrito en el **Chat** (p. ej. *"En la propuesta PROP-0001, divide el elemento X al 50 % con vínculo FC y cambia el rendimiento de la partida #12 a 45 m3/día"*).

#### Planificación de recursos, maquinaria, tarifas y sobreasignaciones (`👷 Recursos y Tarifas`)

Pulsa **`👷 Recursos y Tarifas`** para revisar e intervenir la carga de trabajo antes del volcado a MS Project:

- **Origen híbrido automático**: extrae mano de obra (tipo 1), maquinaria (tipo 2) y materiales opcionales (tipo 3) desde los descompuestos APU del `.bc3`; cuando no hay APU disponible, sintetiza cuadrillas estándar desde el **banco ingenieril de los 9 lotes** (`LOTE-DEM`…`LOTE-URB`).
- **Control económico de tarifas**: edita `Tarifa (€)`, `Cap. Máx. (ud)`, factor global de tarifa y activa/desactiva recursos individuales antes de elegir uno de los **3 modos de coste**:
  - `conciliar_bac` *(por defecto)*: concilia el **100 % del BAC** sumando el coste por tarifas más `FixedCost` residual en MS Project.
  - `solo_horas`: tarifa `0 €` (solo medición de horas/unidades, coste total en `FixedCost`).
  - `coste_recursos`: coste puro calculado exclusivamente por tarifas (`FixedCost = 0 €`).
- **Control de sobreasignaciones CPM**: detecta picos concurrentes reales (evitando falsos positivos en fronteras `FC+0d`) y permite resolverlos en 1 clic ajustando capacidad al pico o **nivelando con vínculos `FC` sin ciclos** (reversible con `↩️ Deshacer`).

![Modal Planificación de Recursos, Tarifas y Sobreasignaciones](img/06_propuesta_recursos_tarifas.png)
*Figura 5. Modal `👷 Planificación de Recursos, Tarifas y Sobreasignaciones` sobre el capítulo `02.02.01`: 12 recursos activos (20 asignaciones, `3 325,1 h`), tarifas editables, capacidades máximas, conciliación `Tarifas / Fijo residual` y cero sobreasignaciones.*

#### Auditoría automática DCMA-14 + IA con cambios en 1 clic (`🤖 Auditar propuesta`)

Pulsa **`🤖 Auditar propuesta`** para ejecutar una revisión técnica previa al volcado:

- Calcula de forma determinista el **Índice de Calidad DCMA-14** (`0–100`), el pase CPM completo, la cobertura BAC y el ratio pico/promedio de la Curva S.
- Si hay `GEMINI_API_KEY` configurada, añade un **Dictamen de Ingeniería IA** (resumen ejecutivo, puntos fuertes y riesgos clave) y sugerencias adicionales. Todas las operaciones sugeridas se validan en seco contra `ProposalStore` para descartar cualquier código inexistente o alucinación.
- Permite aplicar cada propuesta de mejora con **`⚡ Aplicar en 1 clic`** o en lote con **`Aplicar seleccionadas`**, y revertirlas en cualquier momento con **`↩️ Deshacer último cambio`**.

![Modal Auditoría automática de propuesta DCMA-14 más IA](img/07_propuesta_auditoria_ia.png)
*Figura 6. Modal `🤖 Auditoría automática de propuesta (DCMA-14 + IA)`: índice de calidad `63 / 100`, dictamen ejecutivo IA (`gemini-3.6-flash`) y sugerencias validadas aplicables en 1 clic.*

#### Exportación nativa y auditoría directa de MS Project XML (`.xml` MSPDI sin COM)

- **Exportar sin abrir MS Project (`📥 MS Project (.xml)`)**: en la barra de vistas de **Propuesta BC3 → EE**, pulsa **`📥 MS Project (.xml)`** (`GET /api/propuesta/exportar-mspdi`). Genera un archivo **MSPDI** (`SaveVersion=14`, calendario L–V `08:00–13:00` y `14:00–17:00`, vínculos `FC/CC/FF/CF` con retardos, recursos, `<Work>`, `FixedCost` conciliado y notas `[CBS_TRACE]`). En MS Project Desktop basta abrirlo mediante **Archivo → Abrir → Formato XML (\*.xml) → Como un proyecto nuevo** y pulsar **Establecer línea base**.
- **Auditar un `.xml` externo (`🔍 Auditar XML (.xml)`)**: pulsa **`🔍 Auditar XML (.xml)`** (o arrastra un `.xml` directamente sobre la pestaña **Propuesta BC3 → EE**) para lanzar `POST /api/propuesta/auditar-xml` sin necesidad de conexión COM en Windows. Calcula **DCMA-14**, pase CPM ligero (si faltan holguras/críticas), **Curva S mensual**, **ruta crítica**, **principales recursos** y un dictamen opcional con Gemini (con fallback determinista si no hay clave API).
- **Calendarios laborales reales de obra (`🗓️ Calendario`, v2.2)**: configura festivos nacionales, **17 CCAA + Ceuta/Melilla**, traslado opcional de festivos en domingo al lunes, puentes de convenio construcción (`24` y `31` dic), festivos locales (`MM-DD[:Nombre]` o `YYYY-MM-DD[:Nombre]`) y jornada de verano (`continua_8h` o `intensiva_7h`). Actualiza fechas reales en Mini-Gantt, Dashboard HTML y genera `<Exceptions>` MSPDI disjuntas (solo L–V) en `📥 MS Project (.xml)`.
- **Escenarios *What-If* y Dashboard ejecutivo offline (`🔀 Escenarios What-If` y `📄 Dashboard (.html)`, v2.2)**: clona cualquier propuesta con presets (*copia exacta*, *+50% / x2 cuadrillas*, *doble turno*, *plazo objetivo*) para comparar plazo, fechas reales, ruta crítica, pico de Curva S, horas y DCMA-14 lado a lado (`POST /api/propuesta/clonar`, `GET /api/propuesta/comparar`), y descarga un informe HTML5 interactivo **100% autocontenido y offline** (`GET /api/propuesta/exportar-dashboard`, sin CDNs externos, con impresión PDF y modo claro/oscuro).
- **Banco Corporativo de Rendimientos, Cuadrillas y Tarifas (`🏦 Banco Empresa`, v2.3)**: 5 plantillas base (*Estándar*, *Obra Hidráulica*, *Urbanización*, *Edificación*, *Carreteras*) más creación, edición y guardado persistente en `data/bancos_empresa/` con importación/exportación **JSON y CSV** (`/api/bancos`, `/api/bancos/exportar`, `/api/bancos/importar`, `POST /api/propuesta/banco`). Permite sobreescribir rendimientos físicos, producción diaria, cuadrillas máximas y tarifas horarias con **Deshacer**.
- **Zonificación / Tramos y Edición Directa en Mini-Gantt (`🗺️ Zonificar / Tramos`, v2.3)**: reparte elementos seleccionados, capítulos u obra productiva completa en tramos/frentes/fases con pesos normalizados (conservando 100 % del BAC y hamacas LOE intactas) y enlaces automáticos `CC+Xd` / `FC` / paralelo (`POST /api/propuesta/zonificar`). En el Mini-Gantt CPM añade barra de edición rápida (`Dur`, `Eq.`, `Rel.`, `Pred.`), modo **`🔗 Vincular barras`** y **redimensionamiento arrastrando el borde derecho** de cada barra.
- **Simulación de Riesgo Monte Carlo / Beta-PERT (`🎲 Riesgo Monte Carlo`, v2.5)**: motor cuantitativo integrado de plazo y coste (`risk_simulator.py`, Python puro) con perfiles *bajo / medio / alto / personalizado*, distribuciones Beta-PERT y Triangular, hamacas LOE dependientes, percentiles **P50/P80/P90** con fechas reales de calendario, contingencia de presupuesto, confianza conjunta **JCL**, alertas de *merge bias* (amenazas subcríticas), **Tornado de Sensibilidad Spearman**, overrides de 3 puntos por elemento con Deshacer, exportación CSV e integración automática en el Dashboard HTML offline (`/api/propuesta/riesgo/perfiles`, `/api/propuesta/riesgo/configurar`, `/api/propuesta/riesgo/simular`).
- **Nivelación Avanzada de Recursos RCPSP con Límite Duro (`👷 Recursos y Tarifas`, v2.6)**: motor multi-heurístico (**SSGS serial + PSGS paralelo**, 5 reglas de prioridad: *MINSLK*, *EFT*, *GRPW*, *MAXBAC*, *FCFS*) en `resource_planner.py` que respeta topes estrictos de cuadrillas simultáneas, ajusta elementos individuales que exceden capacidad (banco de cuadrillas o APU `.bc3` conservando horas y 100 % BAC), protege hamacas `Soporte LOE`, calcula el impacto exacto en fechas reales de calendario y soporta simulación previa (`simular_rcpsp`) o aplicación atómica con **Deshacer en 1 clic** (`nivelar_rcpsp`), reflejado en el Dashboard HTML offline.

---

### Paso 4 — Volcar la propuesta revisada a Microsoft Project

1. Asegúrate de tener abierto tu `.mpp` destino en Microsoft Project.
2. Pulsa **`🚀 Volcar a MS Project...`**. Se abrirá el modal de **Confirmación HITL**.
3. Opcionalmente indica:
   - **`Fecha inicio (ISO opcional)`** en formato `AAAA-MM-DD` (pre-rellenada automáticamente con la fecha de referencia `📅` elegida en la vista Gantt/Curva S).
   - **`Tarea resumen padre ID`** si quieres colgar la estructura dentro de un capítulo ya existente en el `.mpp`.
   - **`Predecesora ID global`** y **`Tipo vínculo global`** (`FC`, `CC`, `FF`, `CF`).
   - **`Asignar recursos, maquinaria y cuadrillas automáticamente`** (activo por defecto) y **`Modo de coste de recursos`** (`conciliar_bac`, `solo_horas` o `coste_recursos`).
   Si cambias alguno de estos campos, pulsa **`🔄 Recalcular vista previa`**.
4. Revisa el resumen (elementos, ratio, BAC, cobertura %, duración, número de recursos/asignaciones y horas totales) y, si es correcto, pulsa **`✅ Confirmar y Volcar en Microsoft Project`**.
5. El volcado se ejecuta atómicamente dentro de una única **transacción de deshacer** de MS Project (`OpenUndoTransaction`), desactiva `EffortDriven` para no distorsionar duraciones, sanea automáticamente caracteres prohibidos COM `1101` (`[ ] , ;`) en nombres de recursos, reconcilia `FixedCost` al 100 % del BAC tras `CalculateProject()` y permite revertir toda la inserción con un único **`Ctrl+Z`**.

![Modal de confirmación HITL previo al volcado a Microsoft Project](img/03_propuesta_modal_hitl.png)
*Figura 7. Modal de `Confirmación HITL` previo al volcado de `PROP-0001 (v1)` a Microsoft Project: fecha sincronizada, asignación automática de 12 recursos (`20 asignaciones · 3 325,12 h`) y modo `conciliar_bac`.*

---

## 5. Motor de cálculo y criterio ingenieril

### Duración de un Elemento de Ejecución ($E_k$)

- **En paralelo (`MAX`, por defecto)**:
  $$D(E_k) = \max_i d_i$$
- **En serie (`SUM`, secuencial)**:
  $$D(E_k) = \sum_i d_i$$

### Jerarquía de cálculo para cada partida ($d_i$)

El motor aplica el primer nivel disponible en este orden:

1. **Override explícito del técnico**: rendimiento o número de equipos fijado por partida/elemento.
2. **APU del archivo `.bc3`**: horas del recurso crítico (mano de obra o maquinaria en `~D`) respecto a la jornada (`horas_jornada = 8 h`).
3. **Hamacas LOE (con `Ing.` activo)**: partidas `ud·mes`, alquileres (vallas, casetas, semáforos, bombas, grupos) y soporte (seguridad y salud, gestión de residuos, auscultación, control arqueológico/calidad, vigilancia) **no inflan el plazo físico** cuando conviven con partidas productivas; si un EE es 100 % LOE, se acota al horizonte productivo de la red. Su BAC se conserva siempre al 100 %.
4. **Banco de productividad por oficio/unidad (con `Ing.` activo)**:

| Lote | Oficio | Prod. referencia (€/día) | Máx. cuadrillas/frente |
| :--- | :--- | :---: | :---: |
| `LOTE-DEM` | Demolición | 6 000 | 3 |
| `LOTE-TIE` | Movimiento de tierras | 14 000 | 4 |
| `LOTE-DRE` | Drenaje y tuberías | 5 000 | 3 |
| `LOTE-EST` | Estructuras y hormigón | 9 000 | 4 |
| `LOTE-MET` | Estructura metálica | 7 000 | 3 |
| `LOTE-FIR` | Firmes y vía | 16 000 | 3 |
| `LOTE-INS` | Instalaciones y sistemas | 4 500 | 3 |
| `LOTE-SEG` | Seguridad y control | 3 000 | 1 |
| `LOTE-URB` | Urbanización y remates | 4 000 | 3 |

   Si la unidad y palabras clave coinciden con el banco físico (p. ej. hormigón `60 m³/d`, encofrado `55 m²/d`, acero `1 800 kg/d`, terraplén `900 m³/d`, aglomerado `450 t/d`) y su valor diario resulta coherente con la referencia del oficio, aplica rendimiento físico; si no, usa la producción económica de referencia del oficio.
5. **Fallback económico genérico**: `produccion_diaria_eur` (`5 000 €/día` por defecto).

### Ajustes constructivos adicionales

- **Dimensionado automático de cuadrillas**: si una partida supera `duracion_maxima_tajo_dias` (`44` días por defecto), el motor aumenta el número de cuadrillas hasta el tope del lote.
- **Curado de hormigón**: en red constructiva con `Ing.` activo, convierte vínculos `FC` salientes de elementos cuya conductora sea hormigón estructural (`m³`/`m²`) a `FC+7d` (`dias_curado_hormigon`).
- **Clima y turnos**: `factor_climatico_pct` amplía la duración productiva y `turnos_por_dia` (1 a 3) la reduce según capacidad efectiva.
- **Curva S de la propuesta**: incluida en `supuestos_ingenieriles` con `curva_s_mensual` y `ratio_pico_promedio` (avisa si el pico mensual supera 2,5× el promedio en obras de 6 o más meses).

---

## 6. Operación diaria sobre un proyecto abierto (Guía de prompts)

En la pestaña **`💬 Chat en Lenguaje Natural`** puedes copiar o adaptar estos ejemplos:

- **Resumen ejecutivo y ruta crítica**:
  > *"Hazme un resumen ejecutivo del proyecto activo, tareas en ruta crítica y cobertura CBS."*
- **Auditoría de calidad del cronograma (DCMA-14)**:
  > *"Audita la calidad del cronograma activo con las reglas DCMA-14 y coherencia constructiva. ¿Qué puntos debo corregir?"*
- **Análisis CPM y línea base**:
  > *"Analiza la ruta crítica: cadena conductora, holguras, tareas casi críticas (< 5 días) y desviaciones frente a la línea base."*
- **Curva S EVM y exportación a Excel**:
  > *"Genera la evolución de producción mensual exportándola a xlsx e indícame el mes pico, SPI y CPI."*
- **Carga de recursos y cuellos de botella**:
  > *"Consulta la carga de trabajo de los recursos de trabajo y dime quién está sobreasignado y en qué meses."*
- **Crear y asignar equipos a tareas (con HITL)**:
  > *"Crea el recurso Retroexcavadora CAT (grupo Maquinaria, 65 EUR/h) y asígnalo a la tarea ID 3 con 1 unidad."*
  *(Indica siempre el **ID o nombre de la tarea**; si no se indica tarea, el recurso solo se da de alta en la Hoja de Recursos / catálogo.)*
- **Registrar avance real (con HITL)**:
  > *"Marca la tarea ID 5 como completada al 100 % con inicio real 2027-01-12 y fin real 2027-01-25."*
- **Modificar tareas y vínculos avanzados (con HITL)**:
  > *"Modifica la duración de la tarea ID 8 a 14 días y vincúlala con la tarea ID 9 mediante vínculo CC con 3 días de retardo."*
- **Crear resúmenes e hitos (con HITL)**:
  > *"Crea un hito llamado 'Hito: Puesta en marcha' con predecesora ID 22."*

![Pestaña Inspector Técnico MCP con las 26 herramientas y 7 recursos](img/04_inspector_mcp.png)
*Figura 8. Pestaña `Inspector Técnico MCP` mostrando las 26 herramientas (incluidas `planificar_recursos_propuesta`, `auditar_propuesta_elementos` y `diagnosticar_entorno_ms_project`) y los 7 recursos para ejecución JSON directa sin consumir tokens de Gemini.*

---

## 7. Referencia rápida (Herramientas, Recursos y Archivos locales)

### Las 26 herramientas MCP

| Grupo | Herramientas | Tipo |
| :--- | :--- | :---: |
| **Presupuesto Excel / BC3** | `buscar_presupuesto_excel`, `calcular_parametros_tarea_excel`, `analizar_archivo_bc3` | Lectura |
| **Propuesta editable BC3 → EE** | `proponer_elementos_ejecucion`, `consultar_propuesta_elementos`, `editar_propuesta_elementos`, `planificar_recursos_propuesta`, `auditar_propuesta_elementos`, `volcar_propuesta_ms_project` | Borrador / Lectura / HITL en volcado |
| **Condensación / importación directa** | `condensar_elementos_ejecucion_ms_project`, `importar_capitulo_excel_a_ms_project` | HITL |
| **Edición de cronograma y recursos** | `crear_tarea_ms_project`, `crear_hito_ms_project`, `crear_tarea_resumen_ms_project`, `actualizar_avance_tareas_ms_project`, `modificar_tarea_ms_project`, `vincular_tareas_ms_project`, `asignar_equipos_ms_project` | HITL |
| **Informes, auditoría y diagnóstico** | `generar_informe_estado_proyecto`, `analizar_ruta_critica`, `auditar_calidad_cronograma_ms_project`, `generar_informe_evolucion_produccion_mensual`, `consultar_carga_trabajo_recursos`, `consultar_detalle_asignaciones_recurso`, `consultar_equipos_y_costes`, `diagnosticar_entorno_ms_project` | Lectura |

### Los 7 recursos MCP de solo lectura

- `project://presupuesto/estructura` — Índice jerárquico de capítulos y subcapítulos del Excel activo.
- `project://conocimiento/cbs-wbs-evm` — Reglas de integración CBS–WBS, fórmulas y las 5 reglas operativas MCP.
- `project://estado/resumen` — Resumen ejecutivo del proyecto activo.
- `project://ruta-critica/analisis` — Análisis CPM, holguras, cadena conductora y línea base.
- `project://produccion/mensual` — Serie mensual de producción y Curva S.
- `project://recursos/carga` — Ocupación, capacidad y sobreasignaciones.
- `project://equipos/costes` — Equipos asociados, tarifas y costes por tarea.

### Archivos, módulos clave y endpoints web locales

| Ruta | Contenido |
| :--- | :--- |
| `.env` | Clave `GEMINI_API_KEY` y variables locales (no se sube a Git). |
| `data/216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm` | Libro presupuestario Excel de ejemplo incluido. |
| `data/bc3_imports/` | Archivos `.bc3` subidos desde la pestaña `Propuesta BC3 → EE` (local, ignorado en Git). |
| `data/excel_imports/` | Libros Excel Presto (`.xlsx`/`.xlsm`) subidos desde la web (local, ignorado en Git). |
| `data/propuestas/` | Borradores persistidos `PROP-XXXX.json` (local, ignorado en Git). |
| `src/msproject_mcp/mspdi_exporter.py` | Exportador nativo XML MSPDI (`SaveVersion=14`) servido en `GET /api/propuesta/exportar-mspdi` (incluye `<Exceptions>` de calendario). |
| `src/msproject_mcp/mspdi_auditor.py` | Auditor directo de archivos `.xml` MSPDI sin COM (`POST /api/propuesta/auditar-xml`). |
| `src/msproject_mcp/work_calendar.py` | Calendarios laborales reales (España, 17 CCAA, Ceuta/Melilla, convenio 24/31 dic, locales y verano) y `<Exceptions>` disjuntas. |
| `src/msproject_mcp/dashboard_exporter.py` | Exportador de Dashboard HTML5 ejecutivo 100% offline (`GET /api/propuesta/exportar-dashboard`), simple o comparativo What-If. |
| `src/msproject_mcp/corporate_bank.py` | Banco corporativo personalizable de rendimientos, cuadrillas y tarifas con importación/exportación JSON y CSV (`/api/bancos*`). |
| `src/msproject_mcp/risk_simulator.py` | Simulador cuantitativo de riesgo Monte Carlo / Beta-PERT (P50/P80/P90, JCL, amenazas subcríticas y Tornado Spearman). |
| `data/bancos_empresa/` | Plantillas personalizadas de empresa persistidas en JSON (local, ignorado en Git). |
| `scripts/build_windows_installer.py` + `scripts/installer_windows.nsi` | Constructor multiplataforma del instalador `.exe` NSIS en español y `.zip` portable. |

### Variables de entorno opcionales

| Variable | Por defecto | Uso |
| :--- | :--- | :--- |
| `GEMINI_API_KEY` | — | Clave de Google Gemini (obligatoria para el Chat). |
| `GEMINI_MODEL` | `gemini-3.6-flash` | Modelo Gemini inicial. |
| `GEMINI_THINKING_LEVEL` | `low` | Nivel de razonamiento para modelos `gemini-3*` (`low`, `medium`, `high`, `minimal`, `off`). |
| `MSPROJECT_EXCEL_PATH` | `.xlsm` en `data/` | Ruta alternativa a otro presupuesto Excel. |
| `MSPROJECT_BC3_PATH` | — | Ruta opcional por defecto a un `.bc3`. |
| `MSPROJECT_ALLOW_DISPATCH_FALLBACK` | `1` | Con `0`, solo conecta a una instancia ya abierta de MS Project. |

---

## 8. Resolución de problemas frecuentes en Windows

| Síntoma / Error | Causa probable | Solución |
| :--- | :--- | :--- |
| `msproject_not_running` / `0x80080005` | No hay ningún proyecto abierto en MS Project o no coinciden privilegios Administrador. | Pulsa **`🩺 Diagnóstico`** en la cabecera para confirmarlo sin lanzar procesos huérfanos; abre tu `.mpp` y ejecuta ambos (MS Project e `Iniciar_Chat_MSProject.bat`) con el mismo nivel de privilegios. |
| Error COM `1101` al crear recursos desde `.bc3` | Nombres de recursos con caracteres prohibidos (`[ ] , ;`, tabuladores). | Resuelto automáticamente por el saneamiento de nombres durante el volcado atómico; si creas recursos manuales, evita esos caracteres. |
| `No se encontro el entorno virtual .venv\Scripts\python.exe` | Falta crear el entorno virtual. | Ejecuta en PowerShell: `python -m venv .venv` y después `.\.venv\Scripts\pip.exe install -e .`. |
| Error `503 UNAVAILABLE` o `429` de Gemini | Saturación temporal o límite de cuota. | Espera unos segundos o cambia en la cabecera a `gemini-3.5-flash-lite` o `gemini-2.5-flash-lite`. El orquestador ya reintenta y hace fallback automático ante 503. |
| `asignar_equipos_ms_project` no muestra el recurso en el Gantt | No se indicó `tarea_id` / `tareas_ids` / `nombre_tarea` o el recurso quedó solo en la Hoja de Recursos. | Revisa el mensaje verde tras confirmar: si indica `SOLO en el catálogo / Hoja de Recursos`, repite indicando explícitamente el **ID de la tarea** (p. ej. *"asigna X a la tarea ID 3"*). En MS Project, comprueba también la columna **Nombres de los recursos** y la **Hoja de Recursos**. |
| Error de fecha COM al crear tareas/hitos | Formato de fecha no reconocido por la configuración regional. | Usa siempre fechas ISO `AAAA-MM-DD` (p. ej. `2027-08-03`). La aplicación las convierte automáticamente a la hora laboral `08:00` compatible con MS Project en español. |
| `cbs_1to1_mapping_blocked` | Se intentó crear >15 tareas individuales sin agrupar. | Agrupa las partidas en Elementos de Ejecución (`subcapitulos_y_lotes`, `fusionar` o menos particiones) conforme a la Regla 1. |
| `cbs_over_allocation` | La suma de factores de alguna partida supera el 100 %. | Revisa que no hayas asignado la misma partida (`#orden`) a dos EE sumando >1,0 o usa el botón `↩️ Deshacer`. |
| `incomplete_budget_coverage` | Intentaste volcar con `permitir_cobertura_parcial=False` habiendo partidas sin asignar. | Consulta las **Partidas sin asignar** en la pestaña `Propuesta BC3 → EE` y reasígnalas, o permite cobertura parcial si el volcado es intencionadamente parcial. |
| No veo los cambios tras hacer `git pull` | Quedó abierta una ventana antigua del servidor. | Cierra completamente la ventana y consola de `Iniciar_Chat_MSProject.bat` y vuelve a ejecutarla. |
| El botón `↩️ Deshacer` aparece desactivado tras reiniciar | La pila de deshacer vive en memoria durante la sesión activa (el JSON persistido conserva la última versión). | Mantén la ventana abierta mientras haces una serie de ediciones o guarda copias de referencia si vas a comparar escenarios distintos. |

---

## Anexo A — Caso práctico real paso a paso (datos reales de `PBL `)

Resultados verificados ejecutando **MSProject_Gemini_Bridge** sobre el presupuesto real incluido en el repositorio (`data/216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm` — *Prolongación Sur del Metropolitano de Granada, Tramo Churriana de la Vega*).

### A1. Capítulo `02.02.01` — Puente sobre el río Dílar

- **Condensación inicial**: 26 partidas → **10 Elementos de Ejecución** (ratio `2,6x`, 18 nodos WBS).
- **BAC total con CI**: **1 449 827,25 €** (cobertura `100,0 %`).
- **Alertas detectadas en `v1`**: 2 alertas `concentracion_coste` (`02.02.01.01-LOTE-EST` con `22,6 %` del BAC y `02.02.01.02-LOTE-EST` con `31,7 %`, `459 363,33 €`).
- **Inspección de `02.02.01.02-LOTE-EST`** (ver Figura 2): su partida conductora es `C614a0cc` (*Viga doble T de 26 m*, `375 359,73 €`), con contrafactual **41,71 d en paralelo (`MAX`)** frente a **51,18 d en secuencial (`SUM`)**.

| Versión | Edición aplicada | EE | BAC c/CI (€) | Plazo red (d) | Δ plazo |
| :---: | :--- | :---: | :---: | :---: | :---: |
| `v1` | Propuesta inicial (`subcapitulos_y_lotes` + `constructiva` + `Ing.`) | 10 | 1 449 827,25 | 119,39 | — |
| `v2` | **Fusionar** `02.02.01.01-LOTE-TIE` + `LOTE-DRE` (excavación y drenaje) | 9 | 1 449 827,25 | 118,41 | −0,98 d |
| `v3` | **Modificar** `02.02.01.02-LOTE-EST` → 2 cuadrillas + nota de obra (41,71 → 20,85 d) | 9 | 1 449 827,25 | 97,55 | −20,86 d |
| `v4` | **Dividir** `02.02.01.01-LOTE-URB` al 50 % con vínculo `CC` (2 estribos en paralelo) | 10 | 1 449 827,26* | 88,99 | −8,56 d |

*\*La diferencia de 0,01 € en `v4` corresponde al redondeo a céntimos de dos mitades iguales; la cobertura sigue siendo del 100,0 %.*

Reducción total lograda antes de volcar a MS Project: **−30,40 días (−25,5 %)** manteniendo el **100 % del presupuesto**.

### A2. Obra completa `PBL ` — Prolongación Sur del Metropolitano

| Indicador | Valor real | Observación técnica |
| :--- | :---: | :--- |
| Alcance CBS → Elementos de Ejecución | 845 → 198 EE | Ratio de condensación **4,27×** (cumple Regla 1). |
| Árbol WBS volcable a MS Project | 262 nodos | 54 resúmenes + 198 operativas + 10 hitos (capítulo + fin). |
| PEM / BAC total con CI | 22 905 785,49 / 24 276 964,92 € | Cobertura presupuestaria exacta: **100,0 %**. |
| Duración estimada de red constructiva | 230,49 d (10,48 meses) | Frente a 4 221,8 d sin criterio ingenieril. |
| Criterio ingenieril aplicado | 147 físico / 680 oficio EUR | 19 partidas con cuadrillas múltiples · 16 vínculos curado `FC+7d`. |
| Hamacas LOE y alertas | 2 LOE · 7 alertas | Ej.: `07.02 CONTROL ARQUEOLÓGICO` (154 d, acotada al horizonte). |
| Flujo de caja (Curva S) | Pico/prom. = 2,08 | Por debajo del umbral de aviso de 2,5×. |

---

## Anexo B — Cómo preparar e importar un `.bc3` propio de tu empresa

El lector nativo FIEBDC-3 interpreta estos registros estándar en memoria (codificación automática `UTF-8`, `CP850` o `CP1252`):

| Registro | Qué extrae la aplicación |
| :---: | :--- |
| `~V` | Versión del formato, programa emisor, rótulo de obra y juego de caracteres. |
| `~K` | Divisa y porcentaje de Costes Indirectos (CI), GG, BI e IVA. |
| `~C` | Códigos, unidades, resúmenes, precios y naturaleza (Capítulo / Partida / Recurso). |
| `~D` | Jerarquía de capítulos y descompuesto APU (mano de obra / maquinaria para rendimientos). |
| `~M` | Líneas de medición con etiquetas `[ZONA:...]` / parámetros BIM (`OC 1/2025`) para zonificar. |
| `~T` / `~L` | Textos descriptivos largos y pliegos técnicos asociados a cada partida. |

Ejemplo mínimo válido de estructura `.bc3`:

```text
~V|EMPRESA|FIEBDC-3/2024\20122026|Presto|Obra Civil Ejemplo||ANSI|2|
~K|\2\2\3\2\2\2\2\2\EUR|6\13\6\0\21|
~C|OBRA##||Edificio y Urbanización|0|20122026|0|
~C|CAP01#||Cimentación y Estructura|0|20122026|0|
~C|P001|m3|Hormigón armado HA-30 en zapata|0|20122026|0|
~C|MO_OFI|h|Oficial 1ª estructura|24.0|20122026|1|
~C|MT_HOR|m3|Hormigón HA-30 puesto en obra|95.0|20122026|3|
~D|OBRA##|CAP01#\1\1\|
~D|CAP01#|P001\\|
~D|P001|MO_OFI\1\1.5\MT_HOR\1\1.05\|
~M|CAP01#\P001|1|100|0\[ZONA:Zona Norte] Zapata Z1\40\\\\0\[ZONA:Zona Sur] Zapata Z2\60\\\\|
```

> [!WARNING]
> **Checklist antes de subir un `.bc3` de tu empresa:** comprueba que **(1)** tenga extensión `.bc3` y raíz `##`; **(2)** incluya `~K` si quieres que el coeficiente CI no sea `1,00`; **(3)** no sea solo un listado plano sin descompuesto `~D`. Si quieres un caso práctico a medida con un `.bc3` real de tu empresa, compártelo y lo incorporamos aparte (manteniendo fuera de Git cualquier fichero confidencial).

---

## Anexo C — Tarjeta de referencia rápida (Cheat-sheet de obra)

| Bloque | Recordatorio clave |
| :--- | :--- |
| **1. Arranque diario** | Instalador `.exe` (o `Iniciar_Chat_MSProject.bat`, mismos privilegios si usas COM) → `http://127.0.0.1:8765` → **`🩺 Diagnóstico`** si falla COM. |
| **2. Flujo BC3/Excel → Project** | **Propuesta BC3 → EE** → `📂 Subir .bc3 / Excel` (*drag & drop* `.bc3`/`.xlsx`/`.xlsm`/`.zip`) → `⚡ Generar Propuesta` → **`📊 Mini-Gantt CPM`**, **`📈 Curva S`**, **`👷 Recursos y Tarifas`**, **`🤖 Auditar propuesta`** → `📥 CSV` / `📥 MS Project (.xml)` / `🚀 Volcar` (HITL). Para auditar un `.xml` externo sin COM: **`🔍 Auditar XML (.xml)`**. |
| **3. Vínculos y fechas** | `EE-01:FC`, `EE-01:FC+7d` (curado), `EE-02:CC+3d`, `EE-03:FF`, `EE-04:CF`, `EE-05:FC-2d`. Fechas siempre en ISO `AAAA-MM-DD`. |
| **4. Las 5 alertas** | `cobertura_parcial` (alta) · `duracion_elevada` (media, >44 d) · `concentracion_coste` (media, >15 % BAC) · `fallback_produccion_eur` (baja) · `hamacas_loe` (info). |
| **5. Seguridad** | Sin clic en **Confirmar**, MS Project no se modifica. Regla 1 bloquea >15 tareas 1:1. Duplicados se editan por `#orden`. Asignar equipo requiere `tarea_id`/nombre. Un solo `Ctrl+Z` revierte un volcado en MS Project. |
| **6. Comandos PowerShell** | `git pull origin main` · `.\Iniciar_Chat_MSProject.bat` · `.\.venv\Scripts\python.exe -m msproject_mcp.gemini_client --chat` · `.\.venv\Scripts\pytest.exe -q` |
| **7. Otros formatos** | Versión imprimible A4: [`docs/MANUAL_TECNICO_USUARIO.html`](MANUAL_TECNICO_USUARIO.html) · PDF listo para imprimir/compartir: [`docs/MANUAL_TECNICO_USUARIO.pdf`](MANUAL_TECNICO_USUARIO.pdf) |
